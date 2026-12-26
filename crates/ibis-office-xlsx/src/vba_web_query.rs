// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Workbook-scoped HTTP inputs. No request is issued on load, parsing or formula edits.
use ibis_doc_model::query::{QTable, records_from_array};
use std::{cell::RefCell, collections::HashMap, path::Path, time::Duration};

type Responses = HashMap<(usize, String), Vec<u8>>;
thread_local! {
    static CACHE: RefCell<Option<Responses>> = const { RefCell::new(None) };
}

// A preview replays the mutation prefix. Reuse each response during final apply.
pub(super) struct Session(Option<Responses>);
impl Session {
    pub(super) fn start() -> Self {
        Self(CACHE.replace(Some(HashMap::new())))
    }
}
impl Drop for Session {
    fn drop(&mut self) {
        CACHE.set(self.0.take());
    }
}

fn endpoint(text: &str) -> bool {
    let Ok(url) = url::Url::parse(text) else {
        return false;
    };
    url.as_str() == text
        && url.username().is_empty()
        && url.password().is_none()
        && url.fragment().is_none()
        && url.has_host()
        && (url.scheme() == "https"
            || (url.scheme() == "http" && url.host_str() == Some("127.0.0.1")))
}

pub(super) fn approved(book: Option<&Path>, url: &str) -> bool {
    let (Some(path), Some(grant)) = (book, std::env::var_os("IBIS_VBA_QUERY_BOOK")) else {
        return false;
    };
    path.as_os_str() == grant
        && path.is_absolute()
        && path.is_file()
        && path.canonicalize().is_ok_and(|p| {
            #[cfg(windows)]
            let p = std::path::PathBuf::from(p.to_string_lossy().trim_start_matches(r"\\?\"));
            path == p
        })
        && std::env::var("IBIS_VBA_WEB_URL").as_deref() == Ok(url)
        && endpoint(url)
}

// Only operator configuration selects the issuer. Neither a workbook nor
// a resource challenge can change the token endpoint or the audience.
fn oauth_request(
    resource: &str,
    provider: &str,
    setting: impl Fn(&str) -> Option<String>,
) -> Result<(String, String), String> {
    let url = url::Url::parse(resource).map_err(|_| "Invalid resource")?;
    if !endpoint(resource) || url.scheme() != "https" || url.port().is_some() {
        return Err("Expected a secure cloud resource".into());
    }
    let host = url.host_str().ok_or("Missing host")?;
    let required = |key: &str| {
        setting(key)
            .filter(|s| !s.trim().is_empty())
            .ok_or("Missing OAuth configuration")
    };
    let mut form = url::form_urlencoded::Serializer::new(String::new());
    let issuer = match provider {
        "microsoft-graph" | "microsoft-delegated" if host == "graph.microsoft.com" => {
            let tenant = required("TENANT")?;
            if tenant.len() != 36
                || !tenant.bytes().enumerate().all(|(i, b)| {
                    if matches!(i, 8 | 13 | 18 | 23) {
                        b == b'-'
                    } else {
                        b.is_ascii_hexdigit()
                    }
                })
            {
                return Err("Invalid tenant ID".into());
            }
            if provider == "microsoft-delegated" {
                form.append_pair("grant_type", "refresh_token")
                    .append_pair("refresh_token", &required("REFRESH_TOKEN")?);
            } else {
                form.append_pair("grant_type", "client_credentials")
                    .append_pair("scope", "https://graph.microsoft.com/.default");
            }
            format!("https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token")
        }
        "google"
            if matches!(
                host,
                "www.googleapis.com"
                    | "sheets.googleapis.com"
                    | "drive.googleapis.com"
                    | "analyticsdata.googleapis.com"
                    | "bigquery.googleapis.com"
            ) =>
        {
            form.append_pair("grant_type", "refresh_token")
                .append_pair("refresh_token", &required("REFRESH_TOKEN")?);
            "https://oauth2.googleapis.com/token".to_owned()
        }
        _ => return Err("OAuth provider and resource must match".into()),
    };
    form.append_pair("client_id", &required("CLIENT_ID")?);
    if provider != "microsoft-delegated" {
        form.append_pair("client_secret", &required("CLIENT_SECRET")?);
    }
    Ok((issuer, form.finish()))
}

fn access_token(bytes: &[u8]) -> Result<String, String> {
    let v: serde_json::Value =
        serde_json::from_slice(bytes).map_err(|_| "Invalid OAuth response")?;
    if v.get("error").is_some()
        || !v["token_type"]
            .as_str()
            .is_some_and(|s| s.eq_ignore_ascii_case("Bearer"))
        || v.get("expires_in")
            .is_some_and(|s| s.as_u64().unwrap_or_default() == 0)
    {
        return Err("OAuth grant failed".into());
    }
    v["access_token"]
        .as_str()
        .filter(|s| !s.is_empty() && s.bytes().all(|b| b.is_ascii_graphic()))
        .map(str::to_owned)
        .ok_or_else(|| "Invalid bearer token".into())
}

fn token(agent: &ureq::Agent, resource: &str) -> Result<Option<String>, String> {
    let manual = std::env::var_os("IBIS_VBA_WEB_BEARER");
    let Some(provider) = std::env::var_os("IBIS_VBA_OAUTH_PROVIDER") else {
        return manual
            .map(|s| s.into_string().map_err(|_| "Invalid bearer token".into()))
            .transpose();
    };
    if manual.is_some() {
        return Err("Conflicting OAuth configuration".into());
    }
    let (issuer, body) = oauth_request(
        resource,
        provider.to_str().ok_or("Invalid provider")?,
        |name| std::env::var(format!("IBIS_VBA_OAUTH_{name}")).ok(),
    )?;
    let mut reply = agent
        .post(&issuer)
        .header("Content-Type", "application/x-www-form-urlencoded")
        .send(body.as_bytes())
        .map_err(|_| "OAuth token exchange failed")?;
    if reply.status().as_u16() != 200 {
        return Err("OAuth token exchange rejected".into());
    }
    let bytes = reply
        .body_mut()
        .with_config()
        .limit(65536)
        .read_to_vec()
        .map_err(|_| "Invalid OAuth response")?;
    access_token(&bytes).map(Some)
}

fn download(url: &str) -> Result<Vec<u8>, String> {
    let agent = ureq::Agent::config_builder()
        .timeout_global(Some(Duration::from_secs(10)))
        .max_redirects(0)
        .proxy(None)
        .build()
        .new_agent();
    let mut req = agent.get(url).header("Accept", "application/json");
    if let Some(token) = token(&agent, url)? {
        if !url.starts_with("https://")
            || token.is_empty()
            || !token.bytes().all(|b| b.is_ascii_graphic())
        {
            return Err("Expected HTTPS and a valid token".into());
        }
        req = req.header("Authorization", format!("Bearer {token}"));
    }
    let mut response = req.call().map_err(|_| "Web query request failed")?;
    if response.status().as_u16() != 200 {
        return Err("Web query requires HTTP 200 without redirects".into());
    }
    response
        .body_mut()
        .with_config()
        .limit(4 * 1024 * 1024)
        .read_to_vec()
        .map_err(|_| "Invalid or oversized response".into())
}

pub(super) fn fetch(
    book: Option<&Path>,
    url: &str,
    key: Option<&str>,
    index: usize,
) -> Result<QTable, String> {
    if !approved(book, url) {
        return Err("Web query is not approved".into());
    }
    let grants = std::env::var("IBIS_VBA_WEB_PAGES").unwrap_or_default();
    CACHE.with_borrow_mut(|cache| {
        let responses = cache.as_mut().ok_or("Expected a macro session")?;
        if let Some(field) = key {
            let bytes = pages(responses, index, url, field, &grants, download)?;
            records_from_array(&bytes, None)
        } else {
            let bytes = response(responses, index, url, &mut download)?;
            records_from_array(bytes, None)
        }
    })
}

fn response<'a>(
    responses: &'a mut Responses,
    index: usize,
    url: &str,
    load: &mut impl FnMut(&str) -> Result<Vec<u8>, String>,
) -> Result<&'a [u8], String> {
    let id = (index, url.to_owned());
    if !responses.contains_key(&id) {
        if responses.len() >= 4 {
            return Err("Web query request limit".into());
        }
        responses.insert(id.clone(), load(url)?);
    }
    Ok(&responses[&id])
}

// Never forward credentials to another origin. Each continuation must also
// be granted explicitly. Preserve JSON field order and numeric precision.
fn pages(
    responses: &mut Responses,
    index: usize,
    first: &str,
    field: &str,
    grants: &str,
    mut load: impl FnMut(&str) -> Result<Vec<u8>, String>,
) -> Result<Vec<u8>, String> {
    use serde_json::value::RawValue;
    let mut current = url::Url::parse(first).map_err(|_| "Invalid feed URL")?;
    let mut visited = std::collections::HashSet::new();
    let mut out = String::from("[");
    loop {
        if !visited.insert(current.to_string()) {
            return Err("Repeated continuation URL".into());
        }
        let bytes = response(responses, index, current.as_str(), &mut load)?;
        let obj: HashMap<String, &RawValue> =
            serde_json::from_slice(bytes).map_err(|_| "Invalid JSON feed")?;
        let part = obj
            .get(field)
            .and_then(|a| a.get().strip_prefix('['))
            .and_then(|s| s.strip_suffix(']'))
            .ok_or("Expected feed array")?
            .trim();
        if !part.is_empty() {
            if out.len() > 1 {
                out.push(',');
            }
            out.push_str(part);
        }
        let link = if let Some(page) = obj.get("nextPageToken") {
            let token: String =
                serde_json::from_str(page.get()).map_err(|_| "Invalid page token")?;
            if token.is_empty() {
                return Err("Invalid page token".into());
            }
            let mut next = url::Url::parse(first).map_err(|_| "Invalid feed URL")?;
            let params: Vec<_> = next
                .query_pairs()
                .filter(|(k, _)| k != "pageToken")
                .map(|(k, v)| (k.into_owned(), v.into_owned()))
                .collect();
            next.query_pairs_mut()
                .clear()
                .extend_pairs(params)
                .append_pair("pageToken", &token);
            next.to_string()
        } else {
            let Some(next) = ["@odata.nextLink", "odata.nextLink", "@nextLink", "nextLink"]
                .iter()
                .find_map(|name| obj.get(*name))
            else {
                break;
            };
            serde_json::from_str::<String>(next.get()).map_err(|_| "Invalid continuation")?
        };
        let url = current
            .join(&link)
            .map_err(|_| "Invalid continuation URL")?;
        if !endpoint(url.as_str())
            || url.origin() != current.origin()
            || !grants.lines().any(|line| line == url.as_str())
        {
            return Err("Unapproved continuation URL".into());
        }
        current = url;
    }
    out.push(']');
    Ok(out.into_bytes())
}

#[test]
fn granted_pages_are_ordered_and_reused() {
    let mut cache = Responses::new();
    let mut requests = 0;
    for _ in 0..2 {
        let result = pages(
            &mut cache,
            0,
            "https://example.org/a",
            "value",
            "https://example.org/b",
            |url| {
                requests += 1;
                Ok(if url.ends_with("/a") {
                    br#"{"value":[{"Z":1,"A":2}],"@odata.nextLink":"/b"}"#.to_vec()
                } else {
                    br#"{"value":[{"Z":3,"A":4}]}"#.to_vec()
                })
            },
        )
        .unwrap();
        assert_eq!(result, br#"[{"Z":1,"A":2},{"Z":3,"A":4}]"#);
    }
    assert_eq!(requests, 2);
}

#[test]
fn reject_ungranted_cross_origin_and_looping_pages_before_request() {
    for (link, grant) in [
        ("/b", ""),
        ("https://other.org/b", "https://other.org/b"),
        ("/a", "https://example.org/a"),
    ] {
        let mut requests = 0;
        assert!(
            pages(
                &mut Responses::new(),
                0,
                "https://example.org/a",
                "value",
                grant,
                |_| {
                    requests += 1;
                    Ok(format!(r#"{{"value":[],"@odata.nextLink":"{link}"}}"#).into_bytes())
                }
            )
            .is_err()
        );
        assert_eq!(requests, 1);
    }
}

#[test]
fn web_endpoint_requires_https_or_literal_loopback() {
    assert!(endpoint("https://example.org/feed"));
    assert!(endpoint("http://127.0.0.1:9999/sales"));
    for invalid in [
        "https://user:pass@example.org/feed",
        "http://example.org/feed",
        "http://127.1/x",
        "https://example.org/#x",
        "file:///x",
    ] {
        assert!(!endpoint(invalid));
    }
}

#[test]
fn fixed_issuers_and_encoded_oauth_grants() {
    let setting = |name: &str| {
        Some(
            if name == "TENANT" {
                "00000000-0000-0000-0000-000000000001"
            } else {
                "a+b=c&d"
            }
            .to_owned(),
        )
    };
    let (ms, body) = oauth_request(
        "https://graph.microsoft.com/v1.0/users",
        "microsoft-graph",
        setting,
    )
    .unwrap();
    assert_eq!(
        ms,
        "https://login.microsoftonline.com/00000000-0000-0000-0000-000000000001/oauth2/v2.0/token"
    );
    assert!(body.contains("grant_type=client_credentials") && !body.contains("refresh_token"));
    let (g, body) = oauth_request(
        "https://www.googleapis.com/drive/v3/files",
        "google",
        setting,
    )
    .unwrap();
    assert_eq!(g, "https://oauth2.googleapis.com/token");
    assert!(body.contains("refresh_token=a%2Bb%3Dc%26d"));
    for url in [
        "https://www.googleapis.com.evil.example/",
        "https://graph.microsoft.com/",
        "https://www.googleapis.com:8080/",
        "http://127.0.0.1/",
    ] {
        assert!(oauth_request(url, "google", setting).is_err());
    }
    assert!(
        oauth_request("https://graph.microsoft.com/", "microsoft-graph", |_| Some(
            "../common".into()
        ))
        .is_err()
    );
    assert!(oauth_request("https://www.googleapis.com/", "google", |_| None).is_err());
}

#[test]
fn token_errors_never_echo_response() {
    assert_eq!(
        access_token(br#"{"token_type":"bearer","access_token":"test","expires_in":60}"#).unwrap(),
        "test"
    );
    for data in [
        r#"{"error":"secret"}"#,
        r#"{"access_token":"secret","token_type":"Bearer","expires_in":0}"#,
        r#"{"access_token":"secret\r\n","token_type":"Bearer"}"#,
        r#"{"token_type":"basic","access_token":"secret"}"#,
    ] {
        assert!(
            !access_token(data.as_bytes())
                .unwrap_err()
                .contains("secret")
        );
    }
}

#[test]
fn page_token_requires_exact_encoded_continuation() {
    let first = "https://www.googleapis.com/drive/v3/files";
    let grant = "https://www.googleapis.com/drive/v3/files?pageToken=a%2Bb";
    let load = |url: &str| {
        Ok(if url == first {
            br#"{"files":[{"id":"a"}],"nextPageToken":"a+b"}"#.to_vec()
        } else {
            br#"{"files":[{"id":"b"}]}"#.to_vec()
        })
    };
    assert!(pages(&mut Responses::new(), 0, first, "files", "", load).is_err());
    assert_eq!(
        pages(&mut Responses::new(), 0, first, "files", grant, load).unwrap(),
        br#"[{"id":"a"},{"id":"b"}]"#
    );
}

#[test]
fn delegated_grant_does_not_send_application_secret() {
    let (_, body) = oauth_request(
        "https://graph.microsoft.com/v1.0/me/drive/root/children",
        "microsoft-delegated",
        |name| match name {
            "TENANT" => Some("00000000-0000-0000-0000-000000000001".into()),
            "CLIENT_ID" => Some("desktop".into()),
            "REFRESH_TOKEN" => Some("a&b".into()),
            _ => panic!("unexpected setting"),
        },
    )
    .unwrap();
    assert_eq!(
        body,
        "grant_type=refresh_token&refresh_token=a%26b&client_id=desktop"
    );
}

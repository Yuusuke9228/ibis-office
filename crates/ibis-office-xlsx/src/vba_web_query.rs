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

fn download(url: &str) -> Result<Vec<u8>, String> {
    let agent = ureq::Agent::config_builder()
        .timeout_global(Some(Duration::from_secs(10)))
        .max_redirects(0)
        .proxy(None)
        .build()
        .new_agent();
    let mut req = agent.get(url).header("Accept", "application/json");
    if let Ok(token) = std::env::var("IBIS_VBA_WEB_BEARER") {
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
        let Some(next) = ["@odata.nextLink", "odata.nextLink", "@nextLink", "nextLink"]
            .iter()
            .find_map(|name| obj.get(*name))
        else {
            break;
        };
        let link: String = serde_json::from_str(next.get()).map_err(|_| "Invalid continuation")?;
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

// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Workbook-scoped HTTP inputs. No request is issued on load, parsing or formula edits.
use ibis_doc_model::query::{QTable, records_from_array};
use std::{cell::RefCell, collections::HashMap, path::Path, time::Duration};
use zeroize::Zeroizing;

#[path = "vba_microsoft_authority.rs"]
mod microsoft;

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
            let base = microsoft::authority(&tenant, provider == "microsoft-delegated")?;
            if provider == "microsoft-delegated" {
                form.append_pair("grant_type", "refresh_token")
                    .append_pair("refresh_token", &required("REFRESH_TOKEN")?);
            } else {
                form.append_pair("grant_type", "client_credentials")
                    .append_pair("scope", "https://graph.microsoft.com/.default");
            }
            format!("{base}/token")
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

// A desktop launch supplies a single refresh grant. Keep a replacement
// private to this process, and only use it with the exact same request.
// Serialize renewal so two workbooks cannot race to redeem a stale grant.
#[derive(Default)]
struct Rotation {
    current: Option<(Zeroizing<String>, Zeroizing<String>)>,
}

impl Rotation {
    fn exchange(
        &mut self,
        resource: &str,
        provider: &str,
        settings: impl Fn(&str) -> Option<String>,
        send: impl FnOnce(&str, &str) -> Result<Vec<u8>, String>,
    ) -> Result<String, String> {
        let (issuer, initial) = oauth_request(resource, provider, settings)?;
        let initial = Zeroizing::new(initial);
        let key = Zeroizing::new(format!("{provider}\n{issuer}\n{}", initial.as_str()));
        let body = match &self.current {
            Some((previous, token)) if previous == &key => {
                let mut encoded = url::form_urlencoded::Serializer::new(String::new());
                for (name, value) in url::form_urlencoded::parse(initial.as_bytes()) {
                    let field = if name == "refresh_token" {
                        token.as_str()
                    } else {
                        &value
                    };
                    encoded.append_pair(&name, field);
                }
                let body = encoded.finish();
                Zeroizing::new(body)
            }
            _ => initial,
        };
        let bytes = Zeroizing::new(send(&issuer, &body)?);
        let access = access_token(&bytes)?;
        let mut reply: serde_json::Value =
            serde_json::from_slice(&bytes).map_err(|_| "Invalid OAuth response")?;
        if let Some(replacement) = reply.get_mut("refresh_token") {
            let serde_json::Value::String(token) = replacement.take() else {
                return Err("Invalid refresh grant".into());
            };
            let token = Zeroizing::new(token);
            if token.is_empty() || !token.bytes().all(|b| b.is_ascii_graphic()) {
                return Err("Invalid refresh grant".into());
            }
            self.current = Some((key, token));
        }
        Ok(access)
    }
}

fn request_token(agent: &ureq::Agent, issuer: &str, body: &str) -> Result<Vec<u8>, String> {
    let mut reply = agent
        .post(issuer)
        .header("Content-Type", "application/x-www-form-urlencoded")
        .send(body.as_bytes())
        .map_err(|_| "OAuth token exchange failed")?;
    if reply.status().as_u16() != 200 {
        return Err("OAuth token exchange rejected".into());
    }
    reply
        .body_mut()
        .with_config()
        .limit(65536)
        .read_to_vec()
        .map_err(|_| "Invalid OAuth response".into())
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
    let provider = provider.to_str().ok_or("Invalid provider")?;
    let settings = |name: &str| std::env::var(format!("IBIS_VBA_OAUTH_{name}")).ok();
    if matches!(provider, "microsoft-delegated" | "google") {
        static ROTATION: std::sync::Mutex<Rotation> =
            std::sync::Mutex::new(Rotation { current: None });
        return ROTATION
            .lock()
            .map_err(|_| "OAuth renewal unavailable")?
            .exchange(resource, provider, settings, |issuer, body| {
                request_token(agent, issuer, body)
            })
            .map(Some);
    }
    let (issuer, body) = oauth_request(resource, provider, settings)?;
    let bytes = Zeroizing::new(request_token(agent, &issuer, &Zeroizing::new(body))?);
    access_token(&bytes).map(Some)
}

fn download(url: &str) -> Result<Vec<u8>, String> {
    request(url, "application/json")
}

fn request(url: &str, accept: &str) -> Result<Vec<u8>, String> {
    let agent = ureq::Agent::config_builder()
        .timeout_global(Some(Duration::from_secs(10)))
        .max_redirects(0)
        .proxy(None)
        .build()
        .new_agent();
    let mut req = agent.get(url).header("Accept", accept);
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

// Only consult an explicitly granted sibling schema. Never follow
// metadata references, navigation properties, or XML external entities.
fn metadata_target(feed: &str, schema: &str) -> Result<String, String> {
    let url = url::Url::parse(feed).map_err(|_| "Invalid entity URL")?;
    if !endpoint(schema)
        || url
            .join("$metadata")
            .map_err(|_| "Invalid schema URL")?
            .as_str()
            != schema
    {
        return Err("Unexpected metadata URL".into());
    }
    let entity = url.path().rsplit('/').next().unwrap_or_default();
    if entity.is_empty()
        || !entity
            .bytes()
            .all(|c| c.is_ascii_alphanumeric() || c == b'_')
    {
        return Err("Expected a direct entity set".into());
    }
    Ok(entity.to_owned())
}

fn project_entity(input: QTable, schema: &[u8], entity: &str) -> Result<QTable, String> {
    use ibis_calc::CellValue;
    use ibis_doc_model::query::{QColumn, QType};
    const EDM: &str = "http://docs.oasis-open.org/odata/ns/edm";
    let xml = std::str::from_utf8(schema).map_err(|_| "Invalid metadata encoding")?;
    let doc = roxmltree::Document::parse_with_options(
        xml,
        roxmltree::ParsingOptions {
            nodes_limit: 50000,
            ..Default::default()
        },
    )
    .map_err(|_| "Invalid entity schema")?;
    let ty = doc
        .descendants()
        .find(|n| n.has_tag_name((EDM, "EntitySet")) && n.attribute("Name") == Some(entity))
        .and_then(|n| n.attribute("EntityType"))
        .and_then(|s| s.rsplit_once('.'))
        .ok_or("Unknown entity set")?;
    // EDM inheritance can cross schemas in this document. Resolve only
    // local declarations, reject ambiguous, cyclic and unbounded chains.
    let mut definitions = HashMap::new();
    for node in doc
        .descendants()
        .filter(|n| n.has_tag_name((EDM, "EntityType")))
    {
        let ns = node
            .parent()
            .and_then(|p| p.attribute("Namespace"))
            .ok_or("Missing namespace")?;
        let name = node.attribute("Name").ok_or("Unnamed entity")?;
        if definitions.insert((ns, name), node).is_some() {
            return Err("Duplicate entity type".into());
        }
    }
    let mut hierarchy = vec![];
    let mut current = ty;
    loop {
        let node = *definitions.get(&current).ok_or("Unknown entity type")?;
        if hierarchy.contains(&node) || hierarchy.len() >= 64 {
            return Err("Invalid entity hierarchy".into());
        }
        hierarchy.push(node);
        let Some(base) = node.attribute("BaseType") else {
            break;
        };
        current = base.rsplit_once('.').ok_or("Invalid base type")?;
    }
    let mut table = QTable::default();
    let mut fields = Vec::new();
    for prop in hierarchy
        .into_iter()
        .rev()
        .flat_map(|def| def.children())
        .filter(|n| n.has_tag_name((EDM, "Property")))
    {
        let name = prop.attribute("Name").ok_or("Unnamed field")?;
        let kind = match prop.attribute("Type").unwrap_or("Edm.String") {
            "Edm.String" | "Edm.Guid" => QType::Text,
            "Edm.Int16" | "Edm.Int32" | "Edm.Int64" | "Edm.Byte" | "Edm.SByte" => QType::Whole,
            "Edm.Decimal" | "Edm.Double" | "Edm.Single" => QType::Decimal,
            "Edm.Boolean" => QType::Logical,
            "Edm.DateTimeOffset" => QType::DateTime,
            _ => return Err("Unsupported entity field type".into()),
        };
        if fields.len() >= 1024 || table.column_index(name).is_some() {
            return Err("Invalid entity columns".into());
        }
        fields.push((
            input.column_index(name),
            prop.attribute("Nullable") == Some("false"),
        ));
        table.columns.push(QColumn {
            name: name.to_owned(),
            ty: kind,
        });
    }
    if fields.is_empty()
        || fields.len().saturating_mul(input.rows.len()) > 1_000_000
        || input
            .columns
            .iter()
            .any(|c| table.column_index(&c.name).is_none())
    {
        return Err("Entity schema does not match data".into());
    }
    for row in input.rows {
        let mut out = Vec::with_capacity(fields.len());
        for ((index, required), column) in fields.iter().zip(&table.columns) {
            let v = index.and_then(|i| row.get(i)).unwrap_or(&CellValue::Empty);
            out.push(match (&column.ty, v) {
                (QType::Whole | QType::Decimal, CellValue::Empty)
                    if *required && index.is_none() =>
                {
                    CellValue::Number(0.)
                }
                (QType::DateTime, CellValue::Text(t)) => {
                    let dt = chrono::DateTime::parse_from_rfc3339(t)
                        .map_err(|_| "Invalid date-time offset")?;
                    let days = dt.timestamp_millis() as f64 / 86400000.0 + 25569.;
                    CellValue::Number(if days < 61. { days - 1. } else { days })
                }
                _ => v.clone(),
            });
        }
        table.rows.push(out);
    }
    Ok(table)
}

#[test]
fn inherited_properties_precede_derived_fields_and_cycles_are_rejected() {
    let xml = r#"<Schema xmlns="http://docs.oasis-open.org/odata/ns/edm" Namespace="Demo"><EntityType Name="Base"><Property Name="ID" Type="Edm.Int32"/></EntityType><EntityType Name="Item" BaseType="Demo.Base"><Property Name="Label" Type="Edm.String"/></EntityType><EntityContainer><EntitySet Name="Items" EntityType="Demo.Item"/></EntityContainer></Schema>"#;
    let input = records_from_array(br#"[{"Label":"West","ID":3}]"#, None).unwrap();
    let out = project_entity(input.clone(), xml.as_bytes(), "Items").unwrap();
    assert_eq!(out.column_index("ID"), Some(0));
    assert_eq!(out.rows[0][0], ibis_calc::CellValue::Number(3.));
    for base in ["Demo.Item", "Demo.Missing"] {
        let bad = xml.replace("Demo.Base", base);
        assert!(project_entity(input.clone(), bad.as_bytes(), "Items").is_err())
    }
}

#[test]
fn metadata_requires_exact_sibling_and_validates_dates() {
    let source = "https://example.org/v4/Items?$top=1";
    for bad in [
        "https://example.org/$metadata",
        "https://other.org/v4/$metadata",
    ] {
        assert!(metadata_target(source, bad).is_err());
    }
    let name = metadata_target(source, "https://example.org/v4/$metadata").unwrap();
    let schema=br#"<Schema xmlns="http://docs.oasis-open.org/odata/ns/edm" Namespace="Demo"><EntityType Name="Item"><Property Name="Amount" Type="Edm.Int32" Nullable="false"/><Property Name="When" Type="Edm.DateTimeOffset"/></EntityType><EntityContainer><EntitySet Name="Items" EntityType="Demo.Item"/></EntityContainer></Schema>"#;
    let input = records_from_array(br#"[{"When":"1992-01-01T00:00:00Z"}]"#, None).unwrap();
    assert_eq!(
        project_entity(input, schema, &name).unwrap().rows[0],
        vec![
            ibis_calc::CellValue::Number(0.),
            ibis_calc::CellValue::Number(33604.)
        ]
    );
    let bad = records_from_array(br#"[{"When":"invalid"}]"#, None).unwrap();
    assert!(project_entity(bad, schema, &name).is_err());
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
            let table = records_from_array(&bytes, None)?;
            if field == "value"
                && let Ok(metadata) = std::env::var("IBIS_VBA_ODATA_METADATA")
            {
                let entity = metadata_target(url, &metadata)?;
                let schema = response(responses, index, &metadata, &mut |u| {
                    request(u, "application/xml")
                })?;
                return project_entity(table, schema, &entity);
            }
            Ok(table)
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

#[test]
fn personal_drive_refresh_uses_consumers_and_never_app_credentials() {
    let url = "https://graph.microsoft.com/v1.0/me/drive/root";
    let settings = |name: &str| match name {
        "TENANT" => Some("consumers".into()),
        "CLIENT_ID" => Some("test-desktop".into()),
        "REFRESH_TOKEN" => Some("sample".into()),
        _ => panic!("unexpected credential requested"),
    };
    let (issuer, body) = oauth_request(url, "microsoft-delegated", settings).unwrap();
    assert_eq!(
        issuer,
        "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
    );
    assert_eq!(
        body,
        "grant_type=refresh_token&refresh_token=sample&client_id=test-desktop"
    );
    assert!(oauth_request(url, "microsoft-graph", settings).is_err());
}

#[test]
fn rotate_only_after_a_valid_exchange_and_for_the_same_authority() {
    let mut rotation = Rotation::default();
    let mut exchange = |tenant: &str, id: &str, seed: &str, expected: &str, response: &str| {
        rotation.exchange(
            "https://graph.microsoft.com/v1.0/me/drive/root",
            "microsoft-delegated",
            |key| {
                Some(
                    match key {
                        "TENANT" => tenant,
                        "CLIENT_ID" => id,
                        "REFRESH_TOKEN" => seed,
                        _ => panic!(),
                    }
                    .to_string(),
                )
            },
            |_, body| {
                let sent = url::form_urlencoded::parse(body.as_bytes())
                    .find(|(k, _)| k == "refresh_token")
                    .unwrap()
                    .1;
                assert_eq!(sent, expected);
                Ok(response.as_bytes().to_vec())
            },
        )
    };
    let ok = r#"{"access_token":"ok","token_type":"Bearer"}"#;
    let new = r#"{"access_token":"ok","token_type":"Bearer","refresh_token":"next+a&b"}"#;
    assert_eq!(exchange("consumers", "a", "one", "one", new).unwrap(), "ok");
    for bad in [
        r#"{"error":"denied","refresh_token":"bad"}"#,
        r#"{"access_token":"ok","token_type":"Bearer","refresh_token":""}"#,
    ] {
        assert!(exchange("consumers", "a", "one", "next+a&b", bad).is_err());
    }
    exchange("consumers", "b", "one", "one", ok).unwrap();
    exchange("consumers", "a", "two", "two", ok).unwrap();
    exchange(
        "00000000-0000-0000-0000-000000000001",
        "a",
        "one",
        "one",
        ok,
    )
    .unwrap();
    exchange("consumers", "a", "one", "next+a&b", ok).unwrap();
}

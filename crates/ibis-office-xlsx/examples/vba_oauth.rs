// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Explicit desktop bootstrap. Never invoked from the macro interpreter.
#[cfg(not(any(target_os = "macos", target_os = "linux", windows)))]
fn main() {
    panic!("Desktop only")
}

#[cfg(any(target_os = "macos", target_os = "linux", windows))]
fn main() -> Result<(), &'static str> {
    desktop::run()
}

#[cfg(any(target_os = "macos", target_os = "linux", windows))]
mod desktop {
    use base64::{Engine, engine::general_purpose::URL_SAFE_NO_PAD};
    use ring::{
        digest,
        rand::{SecureRandom, SystemRandom},
    };
    use std::{
        env,
        io::{BufRead, BufReader, Read, Write},
        net::TcpListener,
        path::PathBuf,
        process::Command,
        time::{Duration, Instant},
    };
    use url::Url;
    use zeroize::Zeroizing;

    type Result<T> = std::result::Result<T, &'static str>;

    fn random() -> Result<String> {
        let mut bytes = [0; 32];
        SystemRandom::new()
            .fill(&mut bytes)
            .map_err(|_| "Random generator unavailable")?;
        Ok(URL_SAFE_NO_PAD.encode(bytes))
    }

    fn callback(request: &str, state: &str, authority: &str) -> Result<String> {
        let (line, headers) = request.split_once("\r\n").ok_or("Invalid callback")?;
        let path = line
            .strip_prefix("GET /?")
            .and_then(|s| s.strip_suffix(" HTTP/1.1"))
            .ok_or("Expected GET callback")?;
        let mut hosts = headers
            .lines()
            .filter_map(|l| l.split_once(':'))
            .filter(|(k, _)| k.eq_ignore_ascii_case("host"));
        if hosts.next().map(|(_, s)| s.trim()) != Some(authority) || hosts.next().is_some() {
            return Err("Unexpected callback host");
        }
        let params: Vec<_> = url::form_urlencoded::parse(path.as_bytes()).collect();
        let single = |key: &str| {
            let mut values = params.iter().filter(|(k, _)| k == key);
            let (_, v) = values.next()?;
            (!v.is_empty() && values.next().is_none()).then(|| v.to_string())
        };
        if single("state").as_deref() != Some(state) {
            return Err("Invalid callback state");
        }
        if params.iter().any(|(k, _)| k == "error") {
            return Err("Consent denied");
        }
        single("code").ok_or("Missing authorization code")
    }

    fn wait(listener: TcpListener, state: &str) -> Result<String> {
        let authority = listener
            .local_addr()
            .map_err(|_| "Missing listener")?
            .to_string();
        listener
            .set_nonblocking(true)
            .map_err(|_| "Cannot poll browser callback")?;
        let deadline = Instant::now() + Duration::from_secs(180);
        while Instant::now() < deadline {
            let mut stream = match listener.accept() {
                Ok((stream, _)) => stream,
                Err(e) if e.kind() == std::io::ErrorKind::WouldBlock => {
                    std::thread::sleep(Duration::from_millis(50));
                    continue;
                }
                Err(_) => return Err("Cannot receive callback"),
            };
            stream
                .set_nonblocking(false)
                .map_err(|_| "Callback unavailable")?;
            stream
                .set_read_timeout(Some(Duration::from_secs(2)))
                .map_err(|_| "Callback unavailable")?;
            let mut reader = BufReader::new((&stream).take(16384));
            let mut request = String::new();
            while !request.ends_with("\r\n\r\n") && Instant::now() < deadline {
                if !matches!(reader.read_line(&mut request),Ok(n) if n>0) {
                    break;
                }
            }
            if !request.ends_with("\r\n\r\n") {
                continue;
            }
            let result = callback(&request, state, &authority);
            let status = if result.is_ok() {
                "200 OK"
            } else {
                "400 Bad Request"
            };
            let _ = write!(
                stream,
                "HTTP/1.1 {status}\r\nCache-Control: no-store\r\nReferrer-Policy: no-referrer\r\nConnection: close\r\nContent-Type: text/plain\r\n\r\nReturn to the desktop application."
            );
            if result.is_ok() || result == Err("Consent denied") {
                return result;
            }
        }
        Err("Consent timed out")
    }

    fn required(key: &str) -> Result<String> {
        env::var(key)
            .ok()
            .filter(|v| !v.trim().is_empty())
            .ok_or("Missing configuration")
    }

    pub fn run() -> Result<()> {
        let mut args = env::args_os().skip(1);
        let app = PathBuf::from(
            args.next()
                .ok_or("Expected absolute path to the trusted ibisOffice executable")?,
        );
        let verify = app == std::path::Path::new("--verify");
        if args.next().is_some()
            || !verify
                && (!app.is_absolute()
                    || !app.is_file()
                    || !matches!(
                        app.file_name().and_then(|s| s.to_str()),
                        Some("ibisOffice" | "ibisOffice.exe")
                    ))
        {
            return Err("Expected one absolute ibisOffice executable path");
        }
        let book = if verify {
            PathBuf::new()
        } else {
            PathBuf::from(required("IBIS_VBA_QUERY_BOOK")?)
        };
        if !verify && (!book.is_absolute() || !book.is_file() || book.canonicalize().is_err()) {
            return Err("Expected an existing workbook");
        }
        let provider = required("IBIS_VBA_OAUTH_PROVIDER")?;
        // Do not disclose file names, paths or contents in a connectivity check.
        let resource = if verify {
            match provider.as_str() {
                "google" => "https://www.googleapis.com/drive/v3/files/root?fields=id".to_owned(),
                "microsoft-delegated" => {
                    "https://graph.microsoft.com/v1.0/me/drive/root?$select=id".to_owned()
                }
                _ => return Err("Unsupported provider"),
            }
        } else {
            required("IBIS_VBA_WEB_URL")?
        };
        let url = Url::parse(&resource).map_err(|_| "Invalid resource")?;
        if url.as_str() != resource
            || url.scheme() != "https"
            || url.port().is_some()
            || url.username() != ""
            || url.password().is_some()
            || url.fragment().is_some()
        {
            return Err("Expected a canonical HTTPS URL");
        }
        let id = required("IBIS_VBA_OAUTH_CLIENT_ID")?;
        let (authorize, issuer, scope) = match (provider.as_str(), url.host_str()) {
            ("google", Some("www.googleapis.com" | "drive.googleapis.com"))
                if url.path().starts_with("/drive/v3/") =>
            {
                required("IBIS_VBA_OAUTH_CLIENT_SECRET")?;
                (
                    "https://accounts.google.com/o/oauth2/v2/auth".to_owned(),
                    "https://oauth2.googleapis.com/token".to_owned(),
                    "https://www.googleapis.com/auth/drive.metadata.readonly",
                )
            }
            ("microsoft-delegated", Some("graph.microsoft.com"))
                if url.path().starts_with("/v1.0/me/drive/") =>
            {
                let tenant = required("IBIS_VBA_OAUTH_TENANT")?;
                if tenant.len() != 36
                    || !tenant.bytes().enumerate().all(|(i, b)| {
                        if matches!(i, 8 | 13 | 18 | 23) {
                            b == b'-'
                        } else {
                            b.is_ascii_hexdigit()
                        }
                    })
                {
                    return Err("Expected tenant GUID");
                }
                let base = format!("https://login.microsoftonline.com/{tenant}/oauth2/v2.0");
                (
                    format!("{base}/authorize"),
                    format!("{base}/token"),
                    "offline_access https://graph.microsoft.com/Files.Read",
                )
            }
            _ => return Err("Expected a Drive or OneDrive metadata URL for the selected provider"),
        };
        let listener =
            TcpListener::bind("127.0.0.1:0").map_err(|_| "Cannot start loopback callback")?;
        let redirect = format!(
            "http://{}/",
            listener
                .local_addr()
                .map_err(|_| "Cannot read callback port")?
        );
        let state = random()?;
        let verifier = Zeroizing::new(random()?);
        let challenge =
            URL_SAFE_NO_PAD.encode(digest::digest(&digest::SHA256, verifier.as_bytes()));
        let mut auth = Url::parse(&authorize).map_err(|_| "Invalid issuer")?;
        auth.query_pairs_mut()
            .append_pair("response_type", "code")
            .append_pair("client_id", &id)
            .append_pair("redirect_uri", &redirect)
            .append_pair("scope", scope)
            .append_pair("state", &state)
            .append_pair("code_challenge_method", "S256")
            .append_pair("code_challenge", &challenge);
        if provider == "google" {
            auth.query_pairs_mut()
                .append_pair("access_type", "offline")
                .append_pair("prompt", "consent");
        }
        open::that(auth.as_str()).map_err(|_| "Cannot open system browser")?;
        let code = Zeroizing::new(wait(listener, &state)?);
        let mut form = url::form_urlencoded::Serializer::new(String::new());
        form.append_pair("grant_type", "authorization_code")
            .append_pair("client_id", &id)
            .append_pair("redirect_uri", &redirect)
            .append_pair("code", &code)
            .append_pair("code_verifier", &verifier);
        if provider == "google" {
            form.append_pair("client_secret", &required("IBIS_VBA_OAUTH_CLIENT_SECRET")?);
        }
        let body = Zeroizing::new(form.finish());
        let mut response = ureq::Agent::config_builder()
            .max_redirects(0)
            .proxy(None)
            .timeout_global(Some(Duration::from_secs(15)))
            .build()
            .new_agent()
            .post(&issuer)
            .header("Content-Type", "application/x-www-form-urlencoded")
            .send(body.as_bytes())
            .map_err(|_| "Authorization exchange failed")?;
        if response.status().as_u16() != 200 {
            return Err("Issuer refused authorization");
        }
        let bytes = Zeroizing::new(
            response
                .body_mut()
                .with_config()
                .limit(65536)
                .read_to_vec()
                .map_err(|_| "Invalid response")?,
        );
        let data: serde_json::Value =
            serde_json::from_slice(&bytes).map_err(|_| "Invalid response")?;
        let refresh = data["refresh_token"]
            .as_str()
            .filter(|s| !s.is_empty() && s.bytes().all(|b| b.is_ascii_graphic()))
            .ok_or("Missing offline grant")?;
        if data.get("error").is_some() {
            return Err("Issuer rejected grant");
        }
        if verify {
            let mut form = url::form_urlencoded::Serializer::new(String::new());
            form.append_pair("client_id", &id)
                .append_pair("grant_type", "refresh_token")
                .append_pair("refresh_token", refresh);
            if provider == "google" {
                form.append_pair("client_secret", &required("IBIS_VBA_OAUTH_CLIENT_SECRET")?);
            }
            let body = Zeroizing::new(form.finish());
            let agent = ureq::Agent::config_builder()
                .max_redirects(0)
                .proxy(None)
                .timeout_global(Some(Duration::from_secs(15)))
                .build()
                .new_agent();
            let mut renewed = agent
                .post(&issuer)
                .header("Content-Type", "application/x-www-form-urlencoded")
                .send(body.as_bytes())
                .map_err(|_| "OAuth refresh failed")?;
            if renewed.status().as_u16() != 200 {
                return Err("OAuth refresh refused");
            }
            let bytes = Zeroizing::new(
                renewed
                    .body_mut()
                    .with_config()
                    .limit(65536)
                    .read_to_vec()
                    .map_err(|_| "Invalid refresh response")?,
            );
            let token: serde_json::Value =
                serde_json::from_slice(&bytes).map_err(|_| "Invalid refresh response")?;
            if !token["token_type"]
                .as_str()
                .is_some_and(|t| t.eq_ignore_ascii_case("Bearer"))
                || token.get("error").is_some()
            {
                return Err("Invalid token type");
            }
            let bearer = token["access_token"]
                .as_str()
                .filter(|v| !v.is_empty() && v.bytes().all(|b| b.is_ascii_graphic()))
                .ok_or("Invalid access grant")?;
            let mut reply = agent
                .get(&resource)
                .header("Authorization", format!("Bearer {bearer}"))
                .call()
                .map_err(|_| "Drive metadata request failed")?;
            if reply.status().as_u16() != 200 {
                return Err("Drive metadata request rejected");
            }
            let bytes = reply
                .body_mut()
                .with_config()
                .limit(65536)
                .read_to_vec()
                .map_err(|_| "Invalid Drive response")?;
            let metadata: serde_json::Value =
                serde_json::from_slice(&bytes).map_err(|_| "Invalid Drive response")?;
            if !metadata["id"].as_str().is_some_and(|v| !v.is_empty()) {
                return Err("Missing root identifier");
            }
            println!("PASS {provider} PKCE, refresh and read-only root metadata");
            return Ok(());
        }
        let status = Command::new(app)
            .arg(book)
            .env_remove("IBIS_VBA_WEB_BEARER")
            .env("IBIS_VBA_OAUTH_REFRESH_TOKEN", refresh)
            .status()
            .map_err(|_| "Cannot launch ibisOffice")?;
        if !status.success() {
            return Err("ibisOffice exited with an error");
        }
        Ok(())
    }

    #[test]
    fn only_accept_one_code_for_the_matching_request() {
        let parse = |query: &str| {
            callback(
                &format!("GET /?{query} HTTP/1.1\r\nHost: 127.0.0.1:8080\r\n\r\n"),
                "xyz",
                "127.0.0.1:8080",
            )
        };
        assert_eq!(parse("state=xyz&code=a%2Bb").unwrap(), "a+b");
        for query in [
            "code=abc",
            "state=xyz&code=a&code=b",
            "state=xyz&state=xyz&code=a",
            "state=other&code=a",
            "state=xyz&error=access_denied&code=a",
        ] {
            assert!(parse(query).is_err());
        }
        assert!(
            callback(
                "GET /?code=a&state=xyz HTTP/1.1\r\nHost: example.com\r\n\r\n",
                "xyz",
                "127.0.0.1:8080"
            )
            .is_err()
        );
    }

    #[test]
    fn local_listener_ignores_foreign_state() {
        let l = TcpListener::bind("127.0.0.1:0").unwrap();
        let addr = l.local_addr().unwrap();
        let worker = std::thread::spawn(move || wait(l, "good"));
        for state in ["bad", "good"] {
            let mut s = std::net::TcpStream::connect(addr).unwrap();
            write!(
                s,
                "GET /?state={state}&code=ok HTTP/1.1\r\nHost: {addr}\r\n\r\n"
            )
            .unwrap();
            let mut reply = String::new();
            s.read_to_string(&mut reply).unwrap();
            assert!(reply.contains(if state == "good" {
                "200 OK"
            } else {
                "400 Bad Request"
            }));
        }
        assert_eq!(worker.join().unwrap().unwrap(), "ok");
    }
}

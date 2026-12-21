// SPDX-License-Identifier: AGPL-3.0-only

const MAX_URL_LEN: usize = 2048;
const MAX_TEXT_LEN: usize = 32_767;
#[cfg(not(target_family = "wasm"))]
const MAX_RESPONSE_BYTES: usize = MAX_TEXT_LEN * 4 + 3;

pub(super) fn get(url: &str) -> Option<String> {
    let (scheme, location) = url.split_once("://")?;
    if !(scheme.eq_ignore_ascii_case("http") || scheme.eq_ignore_ascii_case("https"))
        || url.encode_utf16().count() > MAX_URL_LEN
        || url.chars().any(char::is_control)
    {
        return None;
    }
    let authority = location.split(['/', '?', '#']).next()?;
    if authority.is_empty() || authority.contains('@') {
        return None;
    }
    get_bytes(url).and_then(decode)
}

#[cfg(not(target_family = "wasm"))]
fn get_bytes(url: &str) -> Option<Vec<u8>> {
    use std::{
        io::Read,
        process::{Command, Stdio},
    };

    let mut curl = Command::new("curl");
    curl.stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::null());
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt as _;
        curl.creation_flags(0x0800_0000); // CREATE_NO_WINDOW
    }
    let mut child = curl
        .args([
            "--disable",
            "--fail",
            "--silent",
            "--location",
            "--max-redirs",
            "5",
            "--connect-timeout",
            "5",
            "--max-time",
            "10",
            "--globoff",
            "--proto",
            "=http,https",
            "--proto-redir",
            "=http,https",
            "--",
        ])
        .arg(url)
        .spawn()
        .ok()?;
    let mut bytes = Vec::new();
    let read = child
        .stdout
        .take()
        .expect("piped curl output")
        .take((MAX_RESPONSE_BYTES + 1) as u64)
        .read_to_end(&mut bytes);
    let within_limit = read.is_ok() && bytes.len() <= MAX_RESPONSE_BYTES;
    if !within_limit {
        let _ = child.kill();
    }
    let completed = child.wait().ok()?.success();
    (within_limit && completed).then_some(bytes)
}

#[cfg(target_family = "wasm")]
fn get_bytes(_: &str) -> Option<Vec<u8>> {
    None
}

fn decode(bytes: Vec<u8>) -> Option<String> {
    let text = if bytes.starts_with(&[0xff, 0xfe]) || bytes.starts_with(&[0xfe, 0xff]) {
        let (chunks, remainder) = bytes[2..].as_chunks::<2>();
        if !remainder.is_empty() {
            return None;
        }
        let unit = if bytes[0] == 0xff {
            u16::from_le_bytes
        } else {
            u16::from_be_bytes
        };
        let utf16: Vec<_> = chunks.iter().copied().map(unit).collect();
        String::from_utf16(&utf16).ok()?
    } else {
        let bytes = bytes.strip_prefix(&[0xef, 0xbb, 0xbf]).unwrap_or(&bytes);
        std::str::from_utf8(bytes).ok()?.to_owned()
    };
    (text.encode_utf16().count() <= MAX_TEXT_LEN).then_some(text)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vba_webservice_checks_url_and_unicode_limits() {
        assert_eq!(get("file:///etc/hosts"), None);
        assert_eq!(get("https://username@localhost"), None);
        assert_eq!(get(&format!("https://host/{}", "x".repeat(2048))), None);
        assert_eq!(decode(vec![0xff, 0xfe, 0x42, 0x30]).as_deref(), Some("あ"));
        assert_eq!(decode(vec![0xfe, 0xff, 0x30, 0x42]).as_deref(), Some("あ"));
        assert_eq!(decode(vec![0xff, 0xfe, 0x41]), None);
        assert_eq!(decode(vec![0xc0]), None);
        assert!(decode("😀".repeat(16_383).into_bytes()).is_some());
        assert_eq!(decode("😀".repeat(16_384).into_bytes()), None);
    }

    #[cfg(any(target_os = "macos", windows))]
    #[test]
    fn vba_webservice_uses_http_get_and_returns_the_server_text() {
        use std::{
            io::{BufRead, BufReader, Write},
            net::TcpListener,
            time::Duration,
        };

        let listener = TcpListener::bind(("127.0.0.1", 0)).unwrap();
        let address = listener.local_addr().unwrap();
        let source = format!(
            r#"
Sub Probe()
    Range("A1").Value2 = "http://{address}/result"
    Debug.Print WorksheetFunction.WebService(Url:=Range("A1"))
    Debug.Print IsError(Application.WebService("http://{address}/missing"))
    On Error Resume Next
    Debug.Print WorksheetFunction.WebService("file:///unused")
    Debug.Print Err.Number
End Sub
"#
        );
        let worker = std::thread::spawn(move || {
            for (path, status, text) in [
                ("/result", "200 OK", "データ"),
                ("/missing", "404 Not Found", ""),
            ] {
                let (mut stream, _) = listener.accept().unwrap();
                stream
                    .set_read_timeout(Some(Duration::from_secs(3)))
                    .unwrap();
                let mut request = String::new();
                let mut reader = BufReader::new(&stream);
                reader.read_line(&mut request).unwrap();
                assert_eq!(request.trim_end(), format!("GET {path} HTTP/1.1"));
                loop {
                    request.clear();
                    reader.read_line(&mut request).unwrap();
                    if request.trim().is_empty() {
                        break;
                    }
                }
                write!(
                    stream,
                    "HTTP/1.1 {status}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{text}",
                    text.len()
                )
                .unwrap();
            }
        });
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result =
            super::super::run_workbook_macro(&mut document, sheet, &source, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["データ", "True", "1004"]);
        worker.join().unwrap();
    }
}

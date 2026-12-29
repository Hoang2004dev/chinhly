use super::*;
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::net::TcpListener;

const OK: &str = "HTTP/1.1 200 OK\r\nContent-Length: 11\r\n\r\n{\"ok\":true}";
const UNAVAILABLE: &str = "HTTP/1.1 503 Unavailable\r\nRetry-After: 0\r\nContent-Length: 0\r\n\r\n";
const TRUNCATED: &str = "HTTP/1.1 200 OK\r\nContent-Length: 11\r\n\r\n{\"ok\":";

// Return a good response on the second connection. An unexpected retry on a
// mutation would therefore show up as a false success. No Google credentials.
fn exchange(path: &str, first: &'static str) -> Result<Value, String> {
    tokio::runtime::Builder::new_current_thread()
        .enable_all()
        .build()
        .unwrap()
        .block_on(async {
            let listener = TcpListener::bind("127.0.0.1:0").await.unwrap();
            let url = format!("http://{}/book{path}", listener.local_addr().unwrap());
            let end: &[u8] = if path.is_empty() {
                b"\r\n\r\n"
            } else {
                b"\r\n\r\n{}"
            };
            let server = tokio::spawn(async move {
                for response in [first, OK] {
                    let (mut socket, _) = listener.accept().await.unwrap();
                    let mut buf = [0; 2048];
                    let mut len = 0;
                    loop {
                        let n = socket.read(&mut buf[len..]).await.unwrap();
                        assert_ne!(n, 0);
                        len += n;
                        if buf[..len].ends_with(end) {
                            break;
                        }
                    }
                    if response.is_empty() {
                        // Keep the first connection open until the client times out.
                        let _ = socket.read(&mut buf).await;
                    } else {
                        socket.write_all(response.as_bytes()).await.unwrap();
                    }
                }
            });
            let api = GoogleSheetsApi {
                auth: Arc::new(GoogleAuthManager::new("unused".into())),
                http: reqwest::Client::builder().no_proxy().build().unwrap(),
                drive_unavailable: AtomicBool::new(false),
            };
            let req = if path.is_empty() {
                api.http.get(url)
            } else {
                api.http.post(url).json(&json!({}))
            };
            let req = req.timeout(Duration::from_millis(500));
            let result = api.send_with_retry(req, "mock".into(), true).await;
            server.abort();
            result
        })
}

#[test]
fn a_stalled_get_has_time_to_retry() {
    for limits in [SHEET_READ, DRIVE_PROBE] {
        assert!(limits.total >= 2 * limits.attempt + Duration::from_secs(1));
    }
    assert_eq!(exchange("", "").unwrap(), json!({"ok": true}));
}

#[test]
fn catalog_reads_recover_after_server_errors_and_interrupted_bodies() {
    let quota = "HTTP/1.1 429 Too Many Requests\r\nRetry-After: 0\r\nContent-Length: 0\r\n\r\n";
    for response in [UNAVAILABLE, TRUNCATED, quota] {
        assert_eq!(
            exchange(":getByDataFilter?fields=sheets", response).unwrap(),
            json!({"ok": true})
        );
    }
}

#[test]
fn uncertain_writes_and_rejected_reads_are_not_replayed() {
    for response in [UNAVAILABLE, TRUNCATED] {
        assert!(exchange(":batchUpdate", response)
            .unwrap_err()
            .starts_with("NETWORK:"));
    }
    let denied = "HTTP/1.1 403 Forbidden\r\nContent-Length: 0\r\n\r\n";
    assert!(exchange(":getByDataFilter", denied)
        .unwrap_err()
        .starts_with("PERMISSION:"));
}

#[test]
fn idempotent_cell_value_writes_recover_after_transient_server_errors() {
    for response in [UNAVAILABLE, TRUNCATED] {
        assert_eq!(
            exchange("/values:batchUpdate", response).unwrap(),
            json!({"ok": true})
        );
    }
}

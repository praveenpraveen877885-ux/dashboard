use std::env;
use std::fs;
use std::io::{Read, Write};
use std::net::{TcpListener, TcpStream};
use std::path::Path;
use std::thread;

fn content_type(path: &str) -> &'static str {
    if path.ends_with(".html") {
        "text/html; charset=utf-8"
    } else if path.ends_with(".css") {
        "text/css; charset=utf-8"
    } else if path.ends_with(".js") {
        "application/javascript; charset=utf-8"
    } else if path.ends_with(".json") {
        "application/json; charset=utf-8"
    } else if path.ends_with(".xlsx") {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    } else if path.ends_with(".svg") {
        "image/svg+xml"
    } else {
        "application/octet-stream"
    }
}

fn send_response(stream: &mut TcpStream, status: &str, ctype: &str, body: &[u8]) {
    let header = format!(
        "HTTP/1.1 {status}\r\nContent-Type: {ctype}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
        body.len()
    );
    let _ = stream.write_all(header.as_bytes());
    let _ = stream.write_all(body);
    let _ = stream.flush();
}

fn handle_client(mut stream: TcpStream) {
    let mut buf = [0u8; 4096];
    let n = match stream.read(&mut buf) {
        Ok(n) if n > 0 => n,
        _ => return,
    };

    let req = String::from_utf8_lossy(&buf[..n]);
    let first_line = req.lines().next().unwrap_or("");
    let mut parts = first_line.split_whitespace();
    let method = parts.next().unwrap_or("GET");
    let raw_target = parts.next().unwrap_or("/");
    let clean_path = raw_target.split('?').next().unwrap_or("/");

    if method != "GET" && method != "HEAD" {
        send_response(&mut stream, "404 Not Found", "text/plain; charset=utf-8", b"Not Found");
        return;
    }

    if clean_path == "/healthz" {
        send_response(&mut stream, "200 OK", "text/plain; charset=utf-8", b"ok");
        return;
    }

    let rel = if clean_path == "/" {
        "index.html"
    } else {
        clean_path.trim_start_matches('/')
    };

    if rel.contains("..") || rel.starts_with("api/") {
        send_response(&mut stream, "404 Not Found", "text/plain; charset=utf-8", b"Not Found");
        return;
    }

    let file_path = Path::new(rel);
    if file_path.is_file() {
        if let Ok(bytes) = fs::read(file_path) {
            let body = if method == "HEAD" { &[][..] } else { &bytes[..] };
            send_response(&mut stream, "200 OK", content_type(rel), body);
            return;
        }
    }

    send_response(&mut stream, "404 Not Found", "text/plain; charset=utf-8", b"Not Found");
}

fn main() {
    let port = env::var("PORT").unwrap_or_else(|_| "10000".to_string());
    let addr = format!("0.0.0.0:{port}");
    let listener = TcpListener::bind(&addr).expect("Failed to bind port");
    println!("Dashboard server listening on http://{addr}");

    for stream in listener.incoming() {
        if let Ok(stream) = stream {
            thread::spawn(move || handle_client(stream));
        }
    }
}

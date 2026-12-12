//! The window is a web page, served to this computer only.
//!
//! The server listens on 127.0.0.1 and answers only requests that carry a
//! random key in their address, so neither other computers nor other web pages
//! can reach it. It ends by itself when the window is closed.

use std::io::{BufRead, BufReader, Read, Take, Write};
use std::net::{Ipv4Addr, TcpListener, TcpStream};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicUsize, Ordering::SeqCst};
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::Duration;

use serde_json::{Value, json};
use wordsplitter_core::{Error, Result, sample};

use crate::files::Job;
use crate::{Cancel, desktop, log, settings};

/// The interface: page, styles, script, languages and the core as WebAssembly.
pub const PAGE: &str = include_str!(concat!(env!("OUT_DIR"), "/WordSplitter.html"));
/// The page contains this text once. The server puts its settings there.
const NATIVE: &str = "/*native*/null";
const MAX_REQUEST: u64 = 1 << 20;
/// A page that reloads is away for a moment. Only a longer absence is an end.
const AWAY: Duration = Duration::from_secs(5);
const FIRST_VISIT: Duration = Duration::from_secs(300);

#[derive(Default)]
struct App {
    job: Mutex<Option<Job>>,
    cancel: Mutex<Cancel>,
    /// Pages that are open right now, and how many were ever opened.
    open: AtomicUsize,
    visits: AtomicUsize,
}

/// Serves the window until it is closed.
pub fn run(window: bool) -> std::io::Result<()> {
    let listener = TcpListener::bind((Ipv4Addr::LOCALHOST, 0))?;
    let host = listener.local_addr()?.to_string();
    let path = format!("/{}/", random_key());
    let url = format!("http://{host}{path}");
    log!("Listening on {host}");
    println!("WordSplitter: {url}");
    if !window || !desktop::open_window(&url) {
        println!("Open this address in a browser on this computer.");
    }
    let app = Arc::new(App::default());
    leave_after(&app, FIRST_VISIT);
    for stream in listener.incoming() {
        let (Ok(stream), app, host, path) = (stream, app.clone(), host.clone(), path.clone())
        else {
            continue;
        };
        thread::spawn(move || {
            let _ = converse(stream, &app, &host, &path);
        });
    }
    Ok(())
}

/// 128 random bits. Every `RandomState` gets its keys from the system.
fn random_key() -> String {
    use std::hash::{BuildHasher, RandomState};
    (0..2)
        .map(|_| format!("{:016x}", RandomState::new().hash_one(0)))
        .collect()
}

/// Ends the program unless a page is open when the time is up.
fn leave_after(app: &Arc<App>, time: Duration) {
    let (app, visits) = (app.clone(), app.visits.load(SeqCst));
    thread::spawn(move || {
        thread::sleep(time);
        if app.open.load(SeqCst) == 0 && app.visits.load(SeqCst) == visits {
            app.cancel.lock().unwrap().set();
            drop(app.job.lock()); // a save that has begun is finished first
            crate::leave(0);
        }
    });
}

type Reader = Take<BufReader<TcpStream>>;

/// Answers requests until the browser closes the connection. The server never
/// closes first: Chrome on Windows may then lose the end of a long answer.
fn converse(mut stream: TcpStream, app: &Arc<App>, host: &str, path: &str) -> std::io::Result<()> {
    let mut reader = BufReader::new(stream.try_clone()?).take(0);
    loop {
        reader.set_limit(MAX_REQUEST);
        let mut line = String::new();
        if reader.read_line(&mut line)? == 0 {
            return Ok(());
        }
        answer(&line, &mut reader, &mut stream, app, host, path)?;
    }
}

fn answer(
    line: &str,
    reader: &mut Reader,
    stream: &mut TcpStream,
    app: &Arc<App>,
    host: &str,
    path: &str,
) -> std::io::Result<()> {
    let mut words = line.split(' ');
    let (method, target) = (words.next().unwrap_or(""), words.next().unwrap_or(""));
    let (mut length, mut host_matches) = (0, false);
    loop {
        let mut header = String::new();
        if reader.read_line(&mut header)? == 0 || header.trim().is_empty() {
            break;
        }
        let (name, value) = header.split_once(':').unwrap_or_default();
        match name.to_ascii_lowercase().as_str() {
            "content-length" => length = value.trim().parse().unwrap_or(0),
            "host" => host_matches = value.trim() == host,
            _ => {}
        }
    }
    let Some(route) = target.strip_prefix(path).filter(|_| host_matches) else {
        return reply(stream, "404 Not Found", "text/plain", b"");
    };
    match (method, route) {
        ("GET", "") => {
            // "<" cannot end the script element early when it is written so.
            let native = settings::load().to_string().replace('<', "\\u003c");
            reply(
                stream,
                "200 OK",
                "text/html; charset=utf-8",
                PAGE.replacen(NATIVE, &native, 1).as_bytes(),
            )
        }
        ("GET", "alive") => {
            app.visits.fetch_add(1, SeqCst);
            app.open.fetch_add(1, SeqCst);
            let head = "HTTP/1.1 200 OK\r\nContent-Type: text/event-stream\r\nCache-Control: no-store\r\n\r\n:\n\n";
            let mut rest = [0; 16];
            // This waits without any timer until the page goes away.
            let _ = stream
                .write_all(head.as_bytes())
                .and_then(|()| reader.read(&mut rest));
            app.open.fetch_sub(1, SeqCst);
            leave_after(app, AWAY);
            stream.shutdown(std::net::Shutdown::Both)
        }
        ("POST", operation) => {
            let mut body = vec![0; length.min(MAX_REQUEST as usize)];
            reader.read_exact(&mut body)?;
            let request: Value = serde_json::from_slice(&body).unwrap_or_default();
            let result = perform(app, operation, &request).unwrap_or_else(|error| {
                log!("{operation} failed: {error}");
                json!({ "error": error.to_json() })
            });
            reply(
                stream,
                "200 OK",
                "application/json",
                result.to_string().as_bytes(),
            )
        }
        _ => reply(stream, "404 Not Found", "text/plain", b""),
    }
}

fn reply(stream: &mut TcpStream, status: &str, kind: &str, body: &[u8]) -> std::io::Result<()> {
    let head = format!(
        "HTTP/1.1 {status}\r\nContent-Type: {kind}\r\nContent-Length: {}\r\nCache-Control: no-store\r\n\
         X-Content-Type-Options: nosniff\r\nReferrer-Policy: no-referrer\r\n\r\n",
        body.len()
    );
    stream.write_all(head.as_bytes())?;
    stream.write_all(body)
}

/// Answers are `{"ok": …}`, `{"error": …}` or `{"cancelled": true}`.
fn perform(app: &App, operation: &str, request: &Value) -> Result<Value> {
    let text = |name: &str| request[name].as_str().unwrap_or_default();
    let folder = Some(Path::new(text("folder"))).filter(|f| !f.as_os_str().is_empty());
    let picked = |picked: desktop::Picked| match picked {
        Ok(path) => Ok(json!({ "ok": path.map(|p| p.to_string_lossy().into_owned()) })),
        Err(why) => {
            log!("No file dialog: {why}");
            Ok(json!({ "unavailable": true }))
        }
    };
    match operation {
        "pick_file" => picked(desktop::pick_file(text("title"), text("kind"), folder)),
        "pick_folder" => picked(desktop::pick_folder(text("title"), folder)),
        "open" => {
            let cancel = Cancel::default();
            *app.cancel.lock().unwrap() = cancel.clone();
            let mut job = app.job.lock().unwrap_or_else(|broken| broken.into_inner());
            *job = None;
            *job = Job::open(Path::new(text("path")), &cancel)?;
            Ok(job.as_ref().map_or(
                json!({ "cancelled": true }),
                |job| json!({ "ok": job.describe() }),
            ))
        }
        "cancel" => {
            app.cancel.lock().unwrap().set();
            Ok(json!({ "ok": null }))
        }
        "split" => {
            let mut guard = app.job.lock().unwrap_or_else(|broken| broken.into_inner());
            let job = guard.as_mut().ok_or_else(|| Error::new("err.no_file"))?;
            let result = job.split(request)?;
            Ok(json!({ "ok": result }))
        }
        "sample" => create_sample(request, settings::sample_folders())
            .map(|path| json!({ "ok": path.to_string_lossy() })),
        "show" => {
            desktop::show(Path::new(text("path")));
            Ok(json!({ "ok": null }))
        }
        "settings" => {
            settings::save(request);
            Ok(json!({ "ok": null }))
        }
        _ => Err(Error::new("err.unexpected").detail(format!("unknown operation {operation:?}"))),
    }
}

/// Writes the practice document to the first folder that takes it. A document
/// that is already there may have been edited, so it is never replaced.
fn create_sample(request: &Value, folders: Vec<PathBuf>) -> Result<PathBuf> {
    let name = request["name"].as_str().unwrap_or("WordSplitter sample");
    let bytes = sample::build(request);
    let mut last = None;
    for folder in folders {
        for number in 1..100 {
            let suffix = if number == 1 {
                String::new()
            } else {
                format!(" ({number})")
            };
            let path = folder.join(format!("{name}{suffix}.docx"));
            if std::fs::read(&path).is_ok_and(|old| old == bytes) {
                return Ok(path);
            }
            let written = std::fs::create_dir_all(&folder)
                .and_then(|()| std::fs::File::create_new(&path))
                .and_then(|mut file| file.write_all(&bytes));
            match written {
                Ok(()) => return Ok(path),
                Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => {
                    last = Some(error)
                }
                Err(error) => {
                    last = Some(error);
                    break; // the next number would fail as well
                }
            }
        }
    }
    let error = Error::new("err.sample_failed");
    Err(last.map_or(error.clone(), |why| error.detail(why)))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_edited_sample_is_never_replaced() {
        let folder = std::env::temp_dir().join(format!("ws-sample-{}", crate::files::unique()));
        let request = json!({ "name": "Sample", "title": "T" });
        let make = || create_sample(&request, vec![folder.clone()]).unwrap();
        let first = make();
        assert_eq!(make(), first); // unchanged, so it can be used again
        std::fs::write(&first, "my own work").unwrap();
        assert_eq!(make(), folder.join("Sample (2).docx"));
        assert_eq!(std::fs::read(&first).unwrap(), b"my own work");
        std::fs::remove_dir_all(folder).unwrap();
    }
}

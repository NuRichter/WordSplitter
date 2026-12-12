//! The bridge to JavaScript: plain functions over shared memory, no bindings
//! generator. JavaScript fills the buffer returned by `input`, calls `open` or
//! `call`, and reads the JSON answer from `output`.

use std::cell::RefCell;

use serde_json::{Value, json};

use crate::{Docx, Error, Result, rules, sample};

#[derive(Default)]
struct State {
    input: Vec<u8>,
    output: Vec<u8>,
    document: Option<Docx>,
    /// File 1, File 2, and the practice document.
    files: [Vec<u8>; 3],
}

thread_local!(static STATE: RefCell<State> = RefCell::default());

fn with<T>(f: impl FnOnce(&mut State) -> T) -> T {
    STATE.with_borrow_mut(f)
}

#[unsafe(no_mangle)]
pub extern "C" fn input(len: usize) -> *mut u8 {
    with(|s| {
        s.input = vec![0; len];
        s.input.as_mut_ptr()
    })
}

#[unsafe(no_mangle)]
pub extern "C" fn output() -> *const u8 {
    with(|s| s.output.as_ptr())
}

#[unsafe(no_mangle)]
pub extern "C" fn output_len() -> usize {
    with(|s| s.output.len())
}

#[unsafe(no_mangle)]
pub extern "C" fn file(index: usize) -> *const u8 {
    with(|s| s.files[index].as_ptr())
}

#[unsafe(no_mangle)]
pub extern "C" fn file_len(index: usize) -> usize {
    with(|s| s.files[index].len())
}

/// Takes the input buffer as a document.
#[unsafe(no_mangle)]
pub extern "C" fn open() {
    with(|s| {
        s.files = Default::default();
        s.document = None;
        let result = Docx::open(std::mem::take(&mut s.input), false).map(|doc| {
            let info = doc.describe();
            s.document = Some(doc);
            info
        });
        s.reply(result);
    });
}

/// Takes the input buffer as a JSON request.
#[unsafe(no_mangle)]
pub extern "C" fn call() {
    with(|s| {
        let request: Value =
            serde_json::from_slice(&std::mem::take(&mut s.input)).unwrap_or_default();
        let result = s.run(&request);
        s.reply(result);
    });
}

impl State {
    fn reply(&mut self, result: Result<Value>) {
        let reply = match result {
            Ok(value) => json!({ "ok": value }),
            Err(error) => json!({ "error": error.to_json() }),
        };
        self.output = reply.to_string().into_bytes();
    }

    fn run(&mut self, request: &Value) -> Result<Value> {
        let text = |name: &str| request[name].as_str().unwrap_or_default();
        let number = |name: &str| request[name].as_u64().unwrap_or_default() as usize;
        match text("op") {
            "page" => Ok(json!(rules::split_page(
                text("a"),
                text("b"),
                number("total")
            )?)),
            "names" => Ok(json!(rules::file_names(text("one"), text("two"))?)),
            "split" => {
                let document = self
                    .document
                    .as_mut()
                    .ok_or_else(|| Error::new("err.no_file"))?;
                let split = document.split(number("page"))?;
                let [one, two] = split.files;
                self.files = [one, two, Vec::new()];
                Ok(json!({ "notes": split.notes }))
            }
            "sample" => {
                self.files[2] = sample::build(request);
                Ok(json!({ "a": sample::LAST, "b": sample::LAST + 1 }))
            }
            other => {
                Err(Error::new("err.unexpected").detail(format!("unknown operation {other:?}")))
            }
        }
    }
}

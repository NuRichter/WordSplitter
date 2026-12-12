//! WordSplitter core: splits a .docx at a page boundary.
//!
//! Pure Rust without a single operating system call. The same code runs in the
//! desktop program and, compiled to WebAssembly, inside any browser.

mod cut;
mod error;
mod layout;
mod package;
mod pages;
pub mod rules;
pub mod sample;
#[cfg(target_arch = "wasm32")]
mod wasm;
mod xml;

pub use error::{Error, Result};
pub use package::{Docx, Split};
pub use pages::MARK;

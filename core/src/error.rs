//! Language neutral errors.
//!
//! An error carries a translation key and named parameters instead of a
//! finished sentence. The interface renders it in the language of the user.

use serde_json::{Map, Value, json};

#[derive(Debug, Clone, PartialEq)]
pub struct Error {
    pub key: &'static str,
    pub params: Map<String, Value>,
    /// Technical text for support. Never translated.
    pub detail: Option<String>,
}

pub type Result<T> = std::result::Result<T, Error>;

impl Error {
    pub fn new(key: &'static str) -> Self {
        Error {
            key,
            params: Map::new(),
            detail: None,
        }
    }

    pub fn with(mut self, name: &str, value: impl Into<Value>) -> Self {
        self.params.insert(name.into(), value.into());
        self
    }

    pub fn detail(mut self, text: impl std::fmt::Display) -> Self {
        self.detail = Some(text.to_string());
        self
    }

    pub fn to_json(&self) -> Value {
        json!({ "key": self.key, "params": self.params, "detail": self.detail })
    }
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter) -> std::fmt::Result {
        write!(f, "{}", self.key)?;
        if !self.params.is_empty() {
            write!(f, " {}", Value::Object(self.params.clone()))?;
        }
        if let Some(detail) = &self.detail {
            write!(f, " | {detail}")?;
        }
        Ok(())
    }
}

impl std::error::Error for Error {}

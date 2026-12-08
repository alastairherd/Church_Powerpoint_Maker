use crate::{textproc, Scripture};
use anyhow::{anyhow, Context};
use reqwest::header::{HeaderMap, HeaderValue, AUTHORIZATION};
use reqwest::Client;
use serde::Deserialize;

#[derive(Clone)]
pub struct EsvClient {
    client: Client,
    api_key: String,
}

impl EsvClient {
    pub fn new(api_key: impl Into<String>) -> anyhow::Result<Self> {
        let api_key = api_key.into();
        if api_key.trim().is_empty() {
            return Err(anyhow!("ESV_API_KEY is required"));
        }
        Ok(Self {
            client: Client::new(),
            api_key,
        })
    }

    pub async fn passage(&self, reference: &str) -> anyhow::Result<Scripture> {
        let mut headers = HeaderMap::new();
        headers.insert(
            AUTHORIZATION,
            HeaderValue::from_str(&format!("Token {}", self.api_key))
                .context("build ESV authorization header")?,
        );

        let response = self
            .client
            .get("https://api.esv.org/v3/passage/text/")
            .headers(headers)
            .query(&passage_query(reference))
            .send()
            .await
            .context("request ESV passage")?;

        if response.status() == reqwest::StatusCode::UNAUTHORIZED {
            return Err(anyhow!("ESV API rejected the configured API key"));
        }
        if !response.status().is_success() {
            return Err(anyhow!("ESV API returned {}", response.status()));
        }

        let body: EsvResponse = response.json().await.context("parse ESV response")?;
        let text = body
            .text()
            .ok_or_else(|| anyhow!("ESV API returned no passages for {reference}"))?;
        Ok(Scripture {
            reference: reference.to_string(),
            text: textproc::british_spellings(&text),
        })
    }
}

fn passage_query(reference: &str) -> [(&str, &str); 6] {
    [
        ("q", reference),
        ("include-headings", "false"),
        ("include-footnotes", "false"),
        ("include-verse-numbers", "false"),
        ("include-short-copyright", "false"),
        ("include-passage-references", "false"),
    ]
}

#[derive(Debug, Deserialize)]
struct EsvResponse {
    passages: Vec<String>,
}

impl EsvResponse {
    /// A multi-part reference comes back as several passages; keep all of them.
    fn text(&self) -> Option<String> {
        let passages = self
            .passages
            .iter()
            .map(|passage| passage.trim())
            .filter(|passage| !passage.is_empty())
            .collect::<Vec<_>>();
        (!passages.is_empty()).then(|| passages.join("\n\n"))
    }
}

#[cfg(test)]
mod tests {
    use super::{passage_query, EsvResponse};

    #[test]
    fn requests_esv_text_without_verse_numbers() {
        let query = passage_query("Psalm 96:2");
        assert!(query.contains(&("include-verse-numbers", "false")));
        assert!(!query.contains(&("include-verse-numbers", "true")));
    }

    #[test]
    fn keeps_every_returned_passage() {
        let response = EsvResponse {
            passages: vec!["First passage.".into(), "Second passage.".into()],
        };
        assert_eq!(
            response.text().as_deref(),
            Some("First passage.\n\nSecond passage.")
        );

        let blank = EsvResponse {
            passages: vec!["  ".into()],
        };
        assert_eq!(blank.text(), None);
    }
}

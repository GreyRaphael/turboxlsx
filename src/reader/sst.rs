//! High-speed sharedStrings.xml parser storing all strings in a single contiguous Arena.

use crate::reader::metadata::{find_attr, parse_u32, tag_local_name};
use crate::util::xml_escape::unescape_xml;
use memchr::memchr;

#[derive(Default)]
pub struct SharedStrings {
    data: String,
    spans: Vec<(u32, u32)>,
}

impl SharedStrings {
    #[inline]
    pub fn len(&self) -> usize {
        self.spans.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.spans.is_empty()
    }

    #[inline]
    pub fn get(&self, idx: usize) -> Option<&str> {
        let &(start, len) = self.spans.get(idx)?;
        let s = start as usize;
        Some(&self.data[s..s + len as usize])
    }
}

/// Parse `xl/sharedStrings.xml` into a single contiguous `SharedStrings` arena.
/// Supports plain `<si><t>...</t></si>`, rich text `<si><r><t>...</t></r></si>`,
/// and skips `<rPh>...</rPh>` phonetic runs.
pub fn parse_shared_strings(xml: &[u8]) -> SharedStrings {
    let mut data = String::with_capacity(xml.len() / 2);
    let mut spans = Vec::new();
    let mut pos = 0;

    // Peek <sst uniqueCount="..."> for capacity preallocation
    if let Some(lt) = memchr(b'<', xml) {
        let mut scan = lt;
        while let Some(rel) = memchr(b'<', &xml[scan..]) {
            let s = scan + rel + 1;
            let Some(gt) = memchr(b'>', &xml[s..]) else {
                break;
            };
            let tag = &xml[s..s + gt];
            scan = s + gt + 1;
            if tag_local_name(tag) == b"sst" {
                if let Some(uc) = find_attr(tag, b"uniqueCount").and_then(parse_u32) {
                    spans.reserve(uc as usize);
                }
                pos = scan;
                break;
            }
        }
    }

    let mut in_si = false;
    let mut in_rph = false;
    let mut si_start = 0usize;

    while let Some(lt) = memchr(b'<', &xml[pos..]) {
        let start = pos + lt + 1;
        let Some(gt) = memchr(b'>', &xml[start..]) else {
            break;
        };
        let tag = &xml[start..start + gt];
        pos = start + gt + 1;

        if tag.starts_with(b"/") {
            let name = tag_local_name(&tag[1..]);
            if name == b"si" && in_si {
                let len = (data.len() - si_start) as u32;
                spans.push((si_start as u32, len));
                in_si = false;
            } else if name == b"rPh" {
                in_rph = false;
            }
            continue;
        }

        let name = tag_local_name(tag);
        if name == b"si" {
            if tag.ends_with(b"/") {
                spans.push((data.len() as u32, 0));
            } else {
                in_si = true;
                in_rph = false;
                si_start = data.len();
            }
        } else if name == b"rPh" && in_si {
            if !tag.ends_with(b"/") {
                in_rph = true;
            }
        } else if name == b"t" && in_si && !in_rph && !tag.ends_with(b"/") {
            // Read text until next `<` (always `</t>`)
            let text_start = pos;
            let Some(next_lt) = memchr(b'<', &xml[text_start..]) else {
                break;
            };
            let raw = &xml[text_start..text_start + next_lt];
            if !raw.is_empty() {
                let decoded = unescape_xml(raw);
                data.push_str(&decoded);
            }
            pos = text_start + next_lt;
        }
    }

    SharedStrings { data, spans }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_parse_shared_strings() {
        let xml = br#"<?xml version="1.0"?><sst uniqueCount="4"><si><t>Hello</t></si><si><t>a &amp; b</t></si><si><r><t>rich </t></r><r><t>text</t></r><rPh><t>skip</t></rPh></si><si><t/></si></sst>"#;
        let sst = parse_shared_strings(xml);
        assert_eq!(sst.len(), 4);
        assert_eq!(sst.get(0), Some("Hello"));
        assert_eq!(sst.get(1), Some("a & b"));
        assert_eq!(sst.get(2), Some("rich text"));
        assert_eq!(sst.get(3), Some(""));
    }
}

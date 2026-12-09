use memchr::{memchr, memchr3};
use std::borrow::Cow;

/// Returns true if the string needs `xml:space="preserve"` on `<t>`.
#[inline]
pub fn needs_preserve_space(s: &str) -> bool {
    let bytes = s.as_bytes();
    if bytes.is_empty() {
        return false;
    }
    let first = bytes[0];
    let last = bytes[bytes.len() - 1];
    first.is_ascii_whitespace()
        || last.is_ascii_whitespace()
        || memchr3(b'\n', b'\r', b'\t', bytes).is_some()
}

/// Fast XML text escaping directly into a byte buffer.
/// Strips XML 1.0 invalid control characters (`< 0x20` other than `\t`, `\n`, `\r`).
#[inline]
pub fn write_xml_text_escaped(out: &mut Vec<u8>, s: &str) {
    let bytes = s.as_bytes();
    // Fast path: scan for the common special chars `<`, `>`, `&` and control chars < 0x20.
    // Check if any byte needs escaping or filtering.
    let mut last = 0;
    let mut i = 0;
    while i < bytes.len() {
        let b = bytes[i];
        if b >= 0x20 && b != b'<' && b != b'>' && b != b'&' {
            i += 1;
            continue;
        }
        if b == b'\t' || b == b'\n' || b == b'\r' {
            i += 1;
            continue;
        }
        if last < i {
            out.extend_from_slice(&bytes[last..i]);
        }
        match b {
            b'&' => out.extend_from_slice(b"&amp;"),
            b'<' => out.extend_from_slice(b"&lt;"),
            b'>' => out.extend_from_slice(b"&gt;"),
            _ => {} // drop XML 1.0 illegal control char
        }
        i += 1;
        last = i;
    }
    if last < bytes.len() {
        out.extend_from_slice(&bytes[last..]);
    }
}

/// Escape an XML attribute value (also escapes `"` and `'`).
#[inline]
pub fn write_xml_attr_escaped(out: &mut Vec<u8>, s: &str) {
    let bytes = s.as_bytes();
    let mut last = 0;
    for (i, &b) in bytes.iter().enumerate() {
        let repl: &[u8] = match b {
            b'&' => b"&amp;",
            b'<' => b"&lt;",
            b'>' => b"&gt;",
            b'"' => b"&quot;",
            b'\'' => b"&apos;",
            _ if b < 0x20 && !matches!(b, b'\t' | b'\n' | b'\r') => b"",
            _ => continue,
        };
        if last < i {
            out.extend_from_slice(&bytes[last..i]);
        }
        out.extend_from_slice(repl);
        last = i + 1;
    }
    if last < bytes.len() {
        out.extend_from_slice(&bytes[last..]);
    }
}

/// Unescape XML entities (`&amp;`, `&lt;`, `&gt;`, `&quot;`, `&apos;`, `&#...;`, `&#x...;`)
/// and Excel `_xHHHH_` escapes. Zero allocation on the common fast path.
#[inline]
pub fn unescape_xml<'a>(raw: &'a [u8]) -> Cow<'a, str> {
    let has_amp = memchr(b'&', raw).is_some();
    let has_excel_esc = raw.len() >= 7 && memchr(b'_', raw).is_some() && has_excel_escape(raw);

    if !has_amp && !has_excel_esc {
        return String::from_utf8_lossy(raw);
    }

    let mut out = Vec::with_capacity(raw.len());
    let mut i = 0;
    while i < raw.len() {
        if raw[i] == b'&' {
            if let Some(semi_rel) = memchr(b';', &raw[i + 1..raw.len().min(i + 12)]) {
                let entity = &raw[i + 1..i + 1 + semi_rel];
                if let Some(decoded) = decode_entity(entity) {
                    let mut buf = [0u8; 4];
                    out.extend_from_slice(decoded.encode_utf8(&mut buf).as_bytes());
                    i += semi_rel + 2;
                    continue;
                }
            }
        } else if has_excel_esc && raw[i] == b'_' && i + 6 < raw.len() && raw[i + 1] == b'x' && raw[i + 6] == b'_' {
            if let Some(code) = parse_hex4(&raw[i + 2..i + 6]) {
                if let Some(ch) = char::from_u32(code) {
                    let mut buf = [0u8; 4];
                    out.extend_from_slice(ch.encode_utf8(&mut buf).as_bytes());
                    i += 7;
                    continue;
                }
            }
        }
        out.push(raw[i]);
        i += 1;
    }
    Cow::Owned(String::from_utf8(out).unwrap_or_else(|e| String::from_utf8_lossy(e.as_bytes()).into_owned()))
}

#[inline]
fn has_excel_escape(raw: &[u8]) -> bool {
    let mut i = 0;
    while let Some(pos) = memchr(b'_', &raw[i..]) {
        let idx = i + pos;
        if idx + 6 < raw.len() && raw[idx + 1] == b'x' && raw[idx + 6] == b'_' && parse_hex4(&raw[idx + 2..idx + 6]).is_some() {
            return true;
        }
        i = idx + 1;
    }
    false
}

#[inline]
fn decode_entity(entity: &[u8]) -> Option<char> {
    match entity {
        b"amp" => Some('&'),
        b"lt" => Some('<'),
        b"gt" => Some('>'),
        b"quot" => Some('"'),
        b"apos" => Some('\''),
        _ if entity.starts_with(b"#x") || entity.starts_with(b"#X") => {
            let hex = std::str::from_utf8(&entity[2..]).ok()?;
            u32::from_str_radix(hex, 16).ok().and_then(char::from_u32)
        }
        _ if entity.starts_with(b"#") => {
            let dec = std::str::from_utf8(&entity[1..]).ok()?;
            dec.parse::<u32>().ok().and_then(char::from_u32)
        }
        _ => None,
    }
}

#[inline]
fn parse_hex4(bytes: &[u8]) -> Option<u32> {
    let mut val = 0u32;
    for &b in bytes {
        let d = match b {
            b'0'..=b'9' => (b - b'0') as u32,
            b'a'..=b'f' => (b - b'a') as u32 + 10,
            b'A'..=b'F' => (b - b'A') as u32 + 10,
            _ => return None,
        };
        val = (val << 4) | d;
    }
    Some(val)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_escape_and_unescape() {
        let mut buf = Vec::new();
        write_xml_text_escaped(&mut buf, "a < b & c > d\x00\x07\nok");
        assert_eq!(std::str::from_utf8(&buf).unwrap(), "a &lt; b &amp; c &gt; d\nok");

        assert_eq!(unescape_xml(b"hello world"), "hello world");
        assert_eq!(unescape_xml(b"a &lt; b &amp; &#65; &#x42;"), "a < b & A B");
        assert_eq!(unescape_xml(b"line1_x000D_\nline2"), "line1\r\nline2");
    }
}

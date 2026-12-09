//! Lightweight byte-level XML metadata parsers for workbook, rels, and styles.

use crate::error::{Result, TurboError};
use crate::util::date::{is_builtin_date_numfmt, is_date_format_code};
use crate::util::xml_escape::unescape_xml;
use ahash::AHashMap;
use memchr::{memchr, memchr2};

#[derive(Debug, Clone)]
pub struct SheetInfo {
    pub name: String,
    pub path: String,
    pub state: String,
}

#[derive(Debug, Clone)]
pub struct WorkbookMeta {
    pub sheets: Vec<SheetInfo>,
    pub is_1904: bool,
    pub sst_path: Option<String>,
    pub styles_path: Option<String>,
    pub defined_names: Vec<(String, String)>,
}

/// Extract an attribute value (unquoted raw slice) from an XML opening tag slice (between `<` and `>`).
#[inline]
pub fn find_attr<'a>(tag: &'a [u8], attr_name: &[u8]) -> Option<&'a [u8]> {
    let mut i = 0;
    // Skip tag name
    while i < tag.len() && !tag[i].is_ascii_whitespace() {
        i += 1;
    }
    while i < tag.len() {
        while i < tag.len() && tag[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag.len() || tag[i] == b'/' || tag[i] == b'>' {
            break;
        }
        let name_start = i;
        while i < tag.len() && tag[i] != b'=' && !tag[i].is_ascii_whitespace() && tag[i] != b'>' {
            i += 1;
        }
        let name = &tag[name_start..i];
        while i < tag.len() && tag[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag.len() || tag[i] != b'=' {
            continue;
        }
        i += 1;
        while i < tag.len() && tag[i].is_ascii_whitespace() {
            i += 1;
        }
        if i >= tag.len() {
            break;
        }
        let quote = tag[i];
        if quote != b'"' && quote != b'\'' {
            continue;
        }
        i += 1;
        let val_start = i;
        let Some(end_rel) = memchr(quote, &tag[val_start..]) else {
            break;
        };
        let val = &tag[val_start..val_start + end_rel];
        i = val_start + end_rel + 1;
        if name == attr_name {
            return Some(val);
        }
    }
    None
}

/// Return the local name of an XML tag (stripping optional namespace prefix like `x:sheet` -> `sheet`).
#[inline]
pub fn tag_local_name(tag: &[u8]) -> &[u8] {
    let mut end = 0;
    while end < tag.len() && !tag[end].is_ascii_whitespace() && tag[end] != b'/' && tag[end] != b'>' {
        end += 1;
    }
    let full = &tag[..end];
    match memchr(b':', full) {
        Some(colon) => &full[colon + 1..],
        None => full,
    }
}

/// Resolve an OOXML relationship target relative to `xl/`.
fn resolve_xl_target(target: &str) -> String {
    let t = target.replace('\\', "/");
    if let Some(stripped) = t.strip_prefix('/') {
        stripped.to_owned()
    } else if t.starts_with("xl/") {
        t
    } else if let Some(stripped) = t.strip_prefix("../") {
        stripped.to_owned()
    } else {
        format!("xl/{t}")
    }
}

pub fn parse_workbook_meta(workbook_xml: &[u8], rels_xml: Option<&[u8]>) -> Result<WorkbookMeta> {
    let mut rel_targets: AHashMap<String, String> = AHashMap::new();
    let mut sst_path: Option<String> = None;
    let mut styles_path: Option<String> = None;

    if let Some(rels) = rels_xml {
        let mut pos = 0;
        while let Some(lt) = memchr(b'<', &rels[pos..]) {
            let start = pos + lt + 1;
            let Some(gt) = memchr(b'>', &rels[start..]) else {
                break;
            };
            let tag = &rels[start..start + gt];
            pos = start + gt + 1;

            if tag_local_name(tag) == b"Relationship" {
                if let (Some(id), Some(target)) = (find_attr(tag, b"Id"), find_attr(tag, b"Target")) {
                    let id_str = unescape_xml(id).into_owned();
                    let resolved = resolve_xl_target(&unescape_xml(target));
                    if let Some(ty) = find_attr(tag, b"Type") {
                        if ty.ends_with(b"/sharedStrings") {
                            sst_path = Some(resolved.clone());
                        } else if ty.ends_with(b"/styles") {
                            styles_path = Some(resolved.clone());
                        }
                    }
                    rel_targets.insert(id_str, resolved);
                }
            }
        }
    }

    let mut is_1904 = false;
    let mut sheets = Vec::new();
    let mut defined_names = Vec::new();
    let mut pos = 0;

    while let Some(lt) = memchr(b'<', &workbook_xml[pos..]) {
        let start = pos + lt + 1;
        let Some(gt) = memchr(b'>', &workbook_xml[start..]) else {
            break;
        };
        let tag = &workbook_xml[start..start + gt];
        pos = start + gt + 1;

        if tag.starts_with(b"/") {
            continue;
        }

        match tag_local_name(tag) {
            b"workbookPr" => {
                if let Some(v) = find_attr(tag, b"date1904") {
                    is_1904 = v == b"1" || v.eq_ignore_ascii_case(b"true");
                }
            }
            b"sheet" => {
                let Some(name_raw) = find_attr(tag, b"name") else {
                    continue;
                };
                let name = unescape_xml(name_raw).into_owned();
                let state = find_attr(tag, b"state")
                    .map(|b| unescape_xml(b).into_owned())
                    .unwrap_or_else(|| "visible".to_owned());
                let rid = find_attr(tag, b"r:id")
                    .or_else(|| find_attr(tag, b"id"))
                    .map(|b| unescape_xml(b).into_owned());
                let path = rid
                    .as_deref()
                    .and_then(|id| rel_targets.get(id).cloned())
                    .unwrap_or_else(|| format!("xl/worksheets/sheet{}.xml", sheets.len() + 1));
                sheets.push(SheetInfo { name, path, state });
            }
            b"definedName" if !tag.ends_with(b"/") => {
                if let Some(name_raw) = find_attr(tag, b"name") {
                    if let Some(next_lt) = memchr(b'<', &workbook_xml[pos..]) {
                        let val_raw = &workbook_xml[pos..pos + next_lt];
                        defined_names.push((
                            unescape_xml(name_raw).into_owned(),
                            unescape_xml(val_raw).into_owned(),
                        ));
                        pos += next_lt;
                    }
                }
            }
            _ => {}
        }
    }

    if sheets.is_empty() {
        return Err(TurboError::value("No worksheets found in workbook.xml"));
    }

    Ok(WorkbookMeta {
        sheets,
        is_1904,
        sst_path,
        styles_path,
        defined_names,
    })
}

/// Parse `styles.xml` into a compact bitset mapping `cellXfs` index (`s="..."`) -> `is_date`.
pub fn parse_date_styles(styles_xml: &[u8]) -> Vec<bool> {
    let mut custom_dates: AHashMap<u32, bool> = AHashMap::new();
    let mut cell_xfs: Vec<bool> = Vec::new();
    let mut in_cell_xfs = false;
    let mut pos = 0;

    while let Some(lt) = memchr(b'<', &styles_xml[pos..]) {
        let start = pos + lt + 1;
        let Some(gt) = memchr(b'>', &styles_xml[start..]) else {
            break;
        };
        let tag = &styles_xml[start..start + gt];
        pos = start + gt + 1;

        if tag.starts_with(b"/") {
            if tag_local_name(&tag[1..]) == b"cellXfs" {
                in_cell_xfs = false;
            }
            continue;
        }

        match tag_local_name(tag) {
            b"numFmt" => {
                if let (Some(id_b), Some(code_b)) =
                    (find_attr(tag, b"numFmtId"), find_attr(tag, b"formatCode"))
                {
                    if let Some(id) = parse_u32(id_b) {
                        let code = unescape_xml(code_b);
                        custom_dates.insert(id, is_date_format_code(&code));
                    }
                }
            }
            b"cellXfs" => {
                if !tag.ends_with(b"/") {
                    in_cell_xfs = true;
                }
            }
            b"xf" if in_cell_xfs => {
                let is_date = find_attr(tag, b"numFmtId")
                    .and_then(parse_u32)
                    .is_some_and(|id| {
                        is_builtin_date_numfmt(id)
                            || custom_dates.get(&id).copied().unwrap_or(false)
                    });
                cell_xfs.push(is_date);
            }
            _ => {}
        }
    }

    cell_xfs
}

#[inline]
pub fn parse_u32(bytes: &[u8]) -> Option<u32> {
    if bytes.is_empty() {
        return None;
    }
    let mut v: u32 = 0;
    for &b in bytes {
        if !b.is_ascii_digit() {
            return None;
        }
        v = v.checked_mul(10)?.checked_add((b - b'0') as u32)?;
    }
    Some(v)
}

/// Parse an optional `<dimension ref="A1:D100"/>` to estimate `(max_rows, max_cols)`.
pub fn parse_dimension_hint(tag: &[u8]) -> Option<(usize, usize)> {
    let ref_val = find_attr(tag, b"ref")?;
    let end_part = match memchr(b':', ref_val) {
        Some(colon) => &ref_val[colon + 1..],
        None => ref_val,
    };
    let (r, c) = crate::util::cell_ref::parse_cell_ref(end_part)?;
    Some((r + 1, c + 1))
}

/// Helper to skip whitespace bytes in an XML slice.
#[inline]
pub fn trim_ascii(bytes: &[u8]) -> &[u8] {
    let mut start = 0;
    let mut end = bytes.len();
    while start < end && bytes[start].is_ascii_whitespace() {
        start += 1;
    }
    while end > start && bytes[end - 1].is_ascii_whitespace() {
        end -= 1;
    }
    &bytes[start..end]
}

/// Fast check whether an XML number slice looks like a plain integer (no `.`, `e`, `E`).
#[inline]
pub fn try_parse_i64(bytes: &[u8]) -> Option<i64> {
    let s = trim_ascii(bytes);
    if s.is_empty() || memchr2(b'.', b'e', s).is_some() || memchr(b'E', s).is_some() {
        return None;
    }
    let (neg, digits) = match s[0] {
        b'-' => (true, &s[1..]),
        b'+' => (false, &s[1..]),
        _ => (false, s),
    };
    if digits.is_empty() || digits.len() > 19 {
        return None;
    }
    let mut acc: u64 = 0;
    for &b in digits {
        if !b.is_ascii_digit() {
            return None;
        }
        acc = acc.checked_mul(10)?.checked_add((b - b'0') as u64)?;
    }
    if neg {
        if acc == (i64::MAX as u64) + 1 {
            Some(i64::MIN)
        } else if acc <= i64::MAX as u64 {
            Some(-(acc as i64))
        } else {
            None
        }
    } else {
        i64::try_from(acc).ok()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_parse_workbook_and_styles() {
        let wb = br#"<workbook><workbookPr date1904="1"/><sheets><sheet name="A &amp; B" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
        let rels = br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
        let meta = parse_workbook_meta(wb, Some(rels)).unwrap();
        assert!(meta.is_1904);
        assert_eq!(meta.sheets.len(), 1);
        assert_eq!(meta.sheets[0].name, "A & B");
        assert_eq!(meta.sheets[0].path, "xl/worksheets/sheet1.xml");

        let styles = br#"<styleSheet><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/></cellXfs></styleSheet>"#;
        assert_eq!(parse_date_styles(styles), vec![false, true, true]);
    }

    #[test]
    fn test_try_parse_i64() {
        assert_eq!(try_parse_i64(b"42"), Some(42));
        assert_eq!(try_parse_i64(b"-9223372036854775808"), Some(i64::MIN));
        assert_eq!(try_parse_i64(b"3.14"), None);
        assert_eq!(try_parse_i64(b"1e5"), None);
    }
}

use crate::util::xml_escape::{needs_preserve_space, write_xml_attr_escaped, write_xml_text_escaped};

pub fn build_content_types(sheet_count: usize, has_shared_strings: bool) -> Vec<u8> {
    let mut out = Vec::with_capacity(512 + sheet_count * 128);
    out.extend_from_slice(
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>"#,
    );
    if has_shared_strings {
        out.extend_from_slice(
            br#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#,
        );
    }
    let mut int_buf = itoa::Buffer::new();
    for i in 1..=sheet_count {
        out.extend_from_slice(br#"<Override PartName="/xl/worksheets/sheet"#);
        out.extend_from_slice(int_buf.format(i).as_bytes());
        out.extend_from_slice(
            br#".xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
        );
    }
    out.extend_from_slice(b"</Types>");
    out
}

pub fn build_root_rels() -> &'static [u8] {
    br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
}

pub fn build_styles() -> &'static [u8] {
    // s="0": General, s="1": yyyy-mm-dd (date), s="2": yyyy-mm-dd hh:mm:ss (datetime)
    br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd hh:mm:ss"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
}

pub fn build_workbook(sheets: &[(&str, bool)]) -> Vec<u8> {
    let mut out = Vec::with_capacity(256 + sheets.len() * 64);
    out.extend_from_slice(
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>"#,
    );
    let mut int_buf = itoa::Buffer::new();
    for (idx, &(name, hidden)) in sheets.iter().enumerate() {
        let id = int_buf.format(idx + 1);
        out.extend_from_slice(br#"<sheet name=""#);
        write_xml_attr_escaped(&mut out, name);
        out.extend_from_slice(br#"" sheetId=""#);
        out.extend_from_slice(id.as_bytes());
        if hidden {
            out.extend_from_slice(br#"" state="hidden"#);
        }
        out.extend_from_slice(br#"" r:id="rId"#);
        out.extend_from_slice(id.as_bytes());
        out.extend_from_slice(br#""/>"#);
    }
    out.extend_from_slice(b"</sheets></workbook>");
    out
}

pub fn build_workbook_rels(sheet_count: usize, has_shared_strings: bool) -> Vec<u8> {
    let mut out = Vec::with_capacity(384 + sheet_count * 128);
    out.extend_from_slice(
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    let mut int_buf = itoa::Buffer::new();
    for i in 1..=sheet_count {
        let id = int_buf.format(i);
        out.extend_from_slice(br#"<Relationship Id="rId"#);
        out.extend_from_slice(id.as_bytes());
        out.extend_from_slice(
            br#"" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet"#,
        );
        out.extend_from_slice(id.as_bytes());
        out.extend_from_slice(br#".xml"/>"#);
    }
    let style_rid = sheet_count + 1;
    out.extend_from_slice(br#"<Relationship Id="rId"#);
    out.extend_from_slice(int_buf.format(style_rid).as_bytes());
    out.extend_from_slice(
        br#"" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
    );
    if has_shared_strings {
        out.extend_from_slice(br#"<Relationship Id="rId"#);
        out.extend_from_slice(int_buf.format(sheet_count + 2).as_bytes());
        out.extend_from_slice(
            br#"" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>"#,
        );
    }
    out.extend_from_slice(b"</Relationships>");
    out
}

pub fn build_shared_strings(strings: &[String], total_count: usize) -> Vec<u8> {
    let est: usize = strings.iter().map(|s| s.len() + 24).sum();
    let mut out = Vec::with_capacity(256 + est);
    let mut int_buf = itoa::Buffer::new();
    out.extend_from_slice(
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count=""#,
    );
    out.extend_from_slice(int_buf.format(total_count).as_bytes());
    out.extend_from_slice(br#"" uniqueCount=""#);
    out.extend_from_slice(int_buf.format(strings.len()).as_bytes());
    out.extend_from_slice(br#"">"#);
    for s in strings {
        if needs_preserve_space(s) {
            out.extend_from_slice(br#"<si><t xml:space="preserve">"#);
        } else {
            out.extend_from_slice(b"<si><t>");
        }
        write_xml_text_escaped(&mut out, s);
        out.extend_from_slice(b"</t></si>");
    }
    out.extend_from_slice(b"</sst>");
    out
}

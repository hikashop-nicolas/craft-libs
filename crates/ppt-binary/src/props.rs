//! Document properties in the `\u{5}SummaryInformation` and `\u{5}DocumentSummaryInformation`
//! property sets ([MS-OLEPS] 2.21, 2.25; [MS-OSHARED] 2.3.3.2), and the document's hyperlink list
//! (`_PID_HLINKS`, [MS-OSHARED] 2.3.3.1.21) that other readers resolve slide links through.
//! Damaged property sets cost the properties, never the presentation.

use craft_cfb::CompoundFile;
use craft_pptx::{Presentation, Properties};

pub(crate) const SUMMARY_STREAM: &str = "\u{5}SummaryInformation";
pub(crate) const DOC_SUMMARY_STREAM: &str = "\u{5}DocumentSummaryInformation";

/// FMTIDs as stored (little-endian GUID fields).
const SUMMARY: [u8; 16] = [0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10, 0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3, 0xD9];
const DOC_SUMMARY: [u8; 16] = [0x02, 0xD5, 0xCD, 0xD5, 0x9C, 0x2E, 0x1B, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2B, 0x2C, 0xF9, 0xAE];
const USER_DEFINED: [u8; 16] = [0x05, 0xD5, 0xCD, 0xD5, 0x9C, 0x2E, 0x1B, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2B, 0x2C, 0xF9, 0xAE];

const VT_I2: u32 = 2;
const VT_I4: u32 = 3;
const VT_LPSTR: u32 = 30;
const VT_LPWSTR: u32 = 31;
const VT_FILETIME: u32 = 64;
const VT_BLOB: u32 = 65;

/// Property ids: the code page, then SummaryInformation's ([MS-OLEPS] 2.25.1) and
/// DocumentSummaryInformation's ([MS-OSHARED] 2.3.3.2.2.1).
const CODEPAGE: u32 = 1;
const TITLE: u32 = 2;
const SUBJECT: u32 = 3;
const AUTHOR: u32 = 4;
const KEYWORDS: u32 = 5;
const COMMENTS: u32 = 6;
const LAST_AUTHOR: u32 = 8;
const REVISION: u32 = 9;
const CREATED: u32 = 12;
const SAVED: u32 = 13;
const APP_NAME: u32 = 18;
const CATEGORY: u32 = 2;
const SLIDE_COUNT: u32 = 7;
const NOTE_COUNT: u32 = 8;
const HIDDEN_COUNT: u32 = 9;
const COMPANY: u32 = 15;
/// The user-defined set's dictionary, and the id the hyperlink list is named under there.
const DICTIONARY: u32 = 0;
const GUID: u32 = 2;
const HLINKS: u32 = 3;

/// The program named as the file's writer.
const APPLICATION: &str = "craft-ppt-binary";
const MAX_STREAM: u64 = 2 << 20;
const MAX_STRING: usize = 64 << 10;
const MAX_PROPERTIES: usize = 4096;
/// 100 ns FILETIME ticks from 1601 to 1970.
const EPOCH: i64 = 116_444_736_000_000_000;

fn u32_at(b: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(b.get(at..at.checked_add(4)?)?.try_into().ok()?))
}

/// One property set: its bytes and (id, offset) table.
struct Set<'a> {
    data: &'a [u8],
    table: Vec<(u32, usize)>,
}

impl<'a> Set<'a> {
    /// A value's bytes, ending where the next one starts so a forged length can't read into it.
    fn value(&self, id: u32) -> Option<&'a [u8]> {
        let start = self.table.iter().find(|(i, _)| *i == id)?.1;
        let end = self.table.iter().map(|(_, o)| *o).filter(|o| *o > start).min().unwrap_or(self.data.len());
        self.data.get(start..end)
    }

    fn codepage(&self) -> u16 {
        self.value(CODEPAGE)
            .filter(|v| matches!(u32_at(v, 0), Some(VT_I2 | VT_I4)))
            .and_then(|v| Some(u16::from_le_bytes(v.get(4..6)?.try_into().ok()?)))
            .filter(|cp| *cp != 0)
            .unwrap_or(1252)
    }

    fn text(&self, id: u32) -> String {
        self.value(id).and_then(|v| text(v, self.codepage())).unwrap_or_default()
    }

    fn time(&self, id: u32) -> String {
        self.value(id).and_then(filetime_iso).unwrap_or_default()
    }
}

/// The property sets of a property set stream, by FMTID.
fn sets(b: &[u8]) -> Vec<([u8; 16], Set<'_>)> {
    let mut out = Vec::new();
    if b.get(..2) != Some(&[0xFE, 0xFF][..]) {
        return out;
    }
    let n = u32_at(b, 24).unwrap_or(0).min(2) as usize;
    for i in 0..n {
        let at = 28 + i * 20;
        let (Some(fmtid), Some(offset)) = (b.get(at..at + 16).and_then(|f| <[u8; 16]>::try_from(f).ok()), u32_at(b, at + 16)) else { break };
        let offset = offset as usize;
        let Some(data) = u32_at(b, offset).and_then(|size| b.get(offset..offset.checked_add(size as usize)?)) else { continue };
        let count = u32_at(data, 4).unwrap_or(0) as usize;
        if count > MAX_PROPERTIES {
            continue;
        }
        let table_end = 8 + count * 8;
        let table = (0..count)
            .filter_map(|k| Some((u32_at(data, 8 + k * 8)?, u32_at(data, 12 + k * 8)? as usize)))
            .filter(|(_, o)| *o >= table_end && o.is_multiple_of(4))
            .collect();
        out.push((fmtid, Set { data, table }));
    }
    out
}

/// A `VT_LPSTR` (in the set's code page) or `VT_LPWSTR` value.
fn text(v: &[u8], codepage: u16) -> Option<String> {
    let count = u32_at(v, 4)? as usize;
    let (size, wide) = match u32_at(v, 0)? {
        VT_LPSTR => (count, codepage == 1200),
        VT_LPWSTR => (count.checked_mul(2)?, true),
        _ => return None,
    };
    if size > MAX_STRING {
        return None;
    }
    let bytes = v.get(8..8 + size)?;
    if wide {
        let units = bytes.as_chunks::<2>().0.iter().map(|c| u16::from_le_bytes(*c)).take_while(|u| *u != 0);
        return Some(char::decode_utf16(units).map(|c| c.unwrap_or(char::REPLACEMENT_CHARACTER)).collect());
    }
    let bytes = bytes.split(|b| *b == 0).next().unwrap_or_default();
    if codepage == 65001 {
        return Some(String::from_utf8_lossy(bytes).into_owned());
    }
    // DOS code pages keep their control characters below 0x80, not the OEM display glyphs.
    let dos = craft_codepage::dos_upper(codepage);
    Some(
        bytes
            .iter()
            .map(|&b| match dos {
                Some(t) if b >= 0x80 => t[usize::from(b - 0x80)],
                Some(_) => char::from(b),
                None => craft_codepage::code_page_byte(codepage, b),
            })
            .collect(),
    )
}

/// A `VT_FILETIME` value as `YYYY-MM-DDTHH:MM:SSZ`; none for zero or a time chrono can't hold.
fn filetime_iso(v: &[u8]) -> Option<String> {
    if u32_at(v, 0)? != VT_FILETIME {
        return None;
    }
    let ft = u64::from(u32_at(v, 4)?) | u64::from(u32_at(v, 8)?) << 32;
    if ft == 0 {
        return None;
    }
    let secs = (i64::try_from(ft).ok()? - EPOCH).div_euclid(10_000_000);
    let t = chrono::DateTime::from_timestamp(secs, 0)?;
    Some(t.format("%Y-%m-%dT%H:%M:%SZ").to_string()).filter(|s| s.len() == 20)
}

/// The document properties the file's property sets hold.
pub(crate) fn read(file: &CompoundFile<'_>) -> Properties {
    let mut p = Properties::default();
    let stream = |name| file.read_path_capped(name, MAX_STREAM).unwrap_or_default();
    let summary = stream(SUMMARY_STREAM);
    if let Some((_, s)) = sets(&summary).into_iter().find(|(f, _)| *f == SUMMARY) {
        p.title = s.text(TITLE);
        p.subject = s.text(SUBJECT);
        p.author = s.text(AUTHOR);
        p.keywords = s.text(KEYWORDS);
        p.comments = s.text(COMMENTS);
        p.last_modified_by = s.text(LAST_AUTHOR);
        p.revision = s.text(REVISION).trim().parse().unwrap_or_default();
        p.created = s.time(CREATED);
        p.modified = s.time(SAVED);
    }
    let doc = stream(DOC_SUMMARY_STREAM);
    if let Some((_, s)) = sets(&doc).into_iter().find(|(f, _)| *f == DOC_SUMMARY) {
        p.category = s.text(CATEGORY);
        p.company = s.text(COMPANY);
    }
    p
}

/// A FILETIME from an ISO 8601 date or date and time (UTC unless it names an offset).
fn filetime(iso: &str) -> Option<u64> {
    let iso = iso.trim();
    let t = chrono::DateTime::parse_from_rfc3339(iso)
        .map(|t| t.timestamp())
        .ok()
        .or_else(|| chrono::NaiveDateTime::parse_from_str(iso.trim_end_matches('Z'), "%Y-%m-%dT%H:%M:%S%.f").ok().map(|t| t.and_utc().timestamp()))
        .or_else(|| chrono::NaiveDate::parse_from_str(iso, "%Y-%m-%d").ok()?.and_hms_opt(0, 0, 0).map(|t| t.and_utc().timestamp()))?;
    u64::try_from(t.checked_mul(10_000_000)?.checked_add(EPOCH)?).ok()
}

fn pad4(v: &mut Vec<u8>) {
    while !v.len().is_multiple_of(4) {
        v.push(0);
    }
}

fn int(vt: u32, n: i32) -> Vec<u8> {
    let mut v = vt.to_le_bytes().to_vec();
    v.extend_from_slice(&n.to_le_bytes());
    v
}

/// A `VT_LPSTR` in code page 1252, or 1200 when `wide`.
fn lpstr(s: &str, wide: bool) -> Vec<u8> {
    let s: String = s.chars().take(MAX_STRING / 2 - 1).collect();
    let mut bytes = if wide { s.encode_utf16().flat_map(u16::to_le_bytes).collect() } else { cp1252(&s).unwrap_or_default() };
    bytes.extend_from_slice(if wide { &[0, 0][..] } else { &[0][..] });
    let mut v = VT_LPSTR.to_le_bytes().to_vec();
    v.extend_from_slice(&(bytes.len() as u32).to_le_bytes());
    v.extend_from_slice(&bytes);
    pad4(&mut v);
    v
}

fn lpwstr(s: &str) -> Vec<u8> {
    let units: Vec<u16> = s.encode_utf16().take(MAX_STRING / 2 - 1).chain([0]).collect();
    let mut v = VT_LPWSTR.to_le_bytes().to_vec();
    v.extend_from_slice(&(units.len() as u32).to_le_bytes());
    v.extend(units.iter().flat_map(|u| u.to_le_bytes()));
    pad4(&mut v);
    v
}

/// The text of `s` in code page 1252, when every character has a printable byte there.
fn cp1252(s: &str) -> Option<Vec<u8>> {
    s.chars().map(|c| (0u8..=255).find(|&b| craft_codepage::cp1252(b) == c && (b >= 0x20 || matches!(c, '\t' | '\n' | '\r')))).collect()
}

/// A property set: size, count, (id, offset) pairs, then the values.
fn set(props: &[(u32, Vec<u8>)]) -> Vec<u8> {
    let table = 8 + props.len() * 8;
    let (mut index, mut values) = (Vec::new(), Vec::new());
    for (id, v) in props {
        index.extend_from_slice(&id.to_le_bytes());
        index.extend_from_slice(&((table + values.len()) as u32).to_le_bytes());
        values.extend_from_slice(v);
    }
    let mut out = ((table + values.len()) as u32).to_le_bytes().to_vec();
    out.extend_from_slice(&(props.len() as u32).to_le_bytes());
    out.extend(index);
    out.extend(values);
    out
}

/// A property set stream holding `sets`.
fn stream(sets: &[([u8; 16], Vec<u8>)]) -> Vec<u8> {
    let mut out = vec![0xFE, 0xFF, 0, 0];
    out.extend_from_slice(&0x0002_0006u32.to_le_bytes()); // Windows 6.2
    out.extend_from_slice(&[0; 16]);
    out.extend_from_slice(&(sets.len() as u32).to_le_bytes());
    let mut at = 28 + 20 * sets.len();
    for (fmtid, s) in sets {
        out.extend_from_slice(fmtid);
        out.extend_from_slice(&(at as u32).to_le_bytes());
        at += s.len();
    }
    for (_, s) in sets {
        out.extend_from_slice(s);
    }
    out
}

/// String properties and the code page they're written in: 1252 when they all fit it, else 1200.
fn strings(list: &[(u32, &str)]) -> Vec<(u32, Vec<u8>)> {
    let wide = list.iter().any(|(_, s)| cp1252(s).is_none());
    let mut out = vec![(CODEPAGE, int(VT_I2, if wide { 1200 } else { 1252 }))];
    out.extend(list.iter().filter(|(_, s)| !s.is_empty()).map(|(id, s)| (*id, lpstr(s, wide))));
    out
}

/// The SummaryInformation stream.
pub(crate) fn summary(p: &Presentation) -> Vec<u8> {
    let pr = &p.props;
    let revision = if pr.revision > 0 { pr.revision.to_string() } else { String::new() };
    let mut props = strings(&[
        (TITLE, &pr.title),
        (SUBJECT, &pr.subject),
        (AUTHOR, &pr.author),
        (KEYWORDS, &pr.keywords),
        (COMMENTS, &pr.comments),
        (LAST_AUTHOR, &pr.last_modified_by),
        (REVISION, &revision),
        (APP_NAME, APPLICATION),
    ]);
    for (id, iso) in [(CREATED, &pr.created), (SAVED, &pr.modified)] {
        if let Some(ft) = filetime(iso) {
            let mut v = VT_FILETIME.to_le_bytes().to_vec();
            v.extend_from_slice(&ft.to_le_bytes());
            props.push((id, v));
        }
    }
    props.sort_by_key(|(id, _)| *id);
    stream(&[(SUMMARY, set(&props))])
}

/// The DocumentSummaryInformation stream: category, company and the slide counts, then the
/// hyperlink list (target, location) when there are links, in `ExHyperlink` id order, under the
/// document identifier `id`.
pub(crate) fn doc_summary(p: &Presentation, links: &[(String, String)], id: [u8; 16]) -> Vec<u8> {
    let count = |n: usize| int(VT_I4, i32::try_from(n).unwrap_or(i32::MAX));
    let mut props = strings(&[(CATEGORY, &p.props.category), (COMPANY, &p.props.company)]);
    props.push((SLIDE_COUNT, count(p.slides.len())));
    props.push((NOTE_COUNT, count(p.slides.iter().filter(|s| !s.notes.is_empty() || s.has_notes_slide).count())));
    props.push((HIDDEN_COUNT, count(p.slides.iter().filter(|s| s.hidden).count())));
    props.sort_by_key(|(id, _)| *id);
    let mut sets = vec![(DOC_SUMMARY, set(&props))];
    if !links.is_empty() {
        sets.push((USER_DEFINED, set(&user_defined(links, id))));
    }
    stream(&sets)
}

/// The user-defined set naming and holding `_PID_HLINKS`: one `VtHyperlink` per link with the
/// hash, app, object and info values PowerPoint writes there (7, 6, 0, 7). A `_PID_GUID` goes
/// before it, as in PowerPoint's and LibreOffice's files: without it LibreOffice drops the last link.
fn user_defined(links: &[(String, String)], id: [u8; 16]) -> Vec<(u32, Vec<u8>)> {
    let mut dict = 2u32.to_le_bytes().to_vec();
    for (id, name) in [(GUID, &b"_PID_GUID\0"[..]), (HLINKS, &b"_PID_HLINKS\0"[..])] {
        dict.extend_from_slice(&id.to_le_bytes());
        dict.extend_from_slice(&(name.len() as u32).to_le_bytes());
        dict.extend_from_slice(name);
    }
    pad4(&mut dict);
    let h = |r: std::ops::Range<usize>| id[r].iter().map(|b| format!("{b:02X}")).collect::<String>();
    let guid = format!("{{{}-{}-{}-{}-{}}}", h(0..4), h(4..6), h(6..8), h(8..10), h(10..16));
    let blob = |b: Vec<u8>| {
        let mut v = VT_BLOB.to_le_bytes().to_vec();
        v.extend_from_slice(&(b.len() as u32).to_le_bytes());
        v.extend(b);
        pad4(&mut v);
        v
    };
    let mut list = ((links.len() * 6) as u32).to_le_bytes().to_vec();
    for (target, location) in links {
        for n in [7, 6, 0, 7] {
            list.extend(int(VT_I4, n));
        }
        list.extend(lpwstr(target));
        list.extend(lpwstr(location));
    }
    vec![
        (DICTIONARY, dict),
        (CODEPAGE, int(VT_I2, 1252)),
        (GUID, blob(guid.encode_utf16().chain([0]).flat_map(u16::to_le_bytes).collect())),
        (HLINKS, blob(list)),
    ]
}

/// What `doc_summary_for_tests` finds.
#[cfg(test)]
pub(crate) type DocSummary = (Vec<(String, String)>, Option<u32>, Option<u32>, bool);

/// The `_PID_HLINKS` list (target, location), the slide and hidden-slide counts and whether a
/// `_PID_GUID` comes first, of a DocumentSummaryInformation stream, for the writer's tests.
#[cfg(test)]
pub(crate) fn doc_summary_for_tests(b: &[u8]) -> DocSummary {
    let all = sets(b);
    let int = |id| all.iter().find(|(f, _)| *f == DOC_SUMMARY)?.1.value(id).and_then(|v| u32_at(v, 4));
    let mut links = Vec::new();
    if let Some(v) = all.iter().find(|(f, _)| *f == USER_DEFINED).and_then(|(_, s)| s.value(HLINKS)) {
        let read = |at: usize| -> Option<(String, usize)> {
            let s = text(v.get(at..)?, 1200)?;
            Some((s, (at + 8 + (u32_at(v, at + 4)? as usize) * 2).next_multiple_of(4)))
        };
        let mut at = 12;
        for _ in 0..u32_at(v, 8).unwrap_or(0) / 6 {
            let Some(((t, a), (l, b))) = read(at + 32).and_then(|(t, a)| Some(((t, a), read(a)?))) else { break };
            let _ = a;
            links.push((t, l));
            at = b;
        }
    }
    let user = all.iter().find(|(f, _)| *f == USER_DEFINED).map(|(_, s)| s);
    let offset = |id| user.and_then(|s| s.table.iter().find(|(i, _)| *i == id)).map(|(_, o)| *o);
    let guid_first = matches!((offset(GUID), offset(HLINKS)), (Some(g), Some(h)) if g < h);
    (links, int(SLIDE_COUNT), int(HIDDEN_COUNT), guid_first)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A title in code page `cp` as stored, read back through the summary set.
    fn title(cp: u16, bytes: &[u8]) -> String {
        let mut v = VT_LPSTR.to_le_bytes().to_vec();
        v.extend_from_slice(&(bytes.len() as u32 + 1).to_le_bytes());
        v.extend_from_slice(bytes);
        v.push(0);
        pad4(&mut v);
        let b = stream(&[(SUMMARY, set(&[(CODEPAGE, int(VT_I2, i32::from(cp))), (TITLE, v)]))]);
        sets(&b).into_iter().find(|(f, _)| *f == SUMMARY).unwrap().1.text(TITLE)
    }

    /// A missing code page is Windows-1252, and DOS code pages decode their upper half.
    #[test]
    fn eight_bit_titles_follow_the_set_code_page() {
        assert_eq!(title(0, b"Caf\xe9 \x80"), "Caf\u{e9} \u{20ac}");
        assert_eq!(title(437, b"Caf\x82"), "Caf\u{e9}");
        assert_eq!(title(65001, "\u{4f5c}".as_bytes()), "\u{4f5c}");
    }
}

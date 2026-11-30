use crate::biff::{unicode, word};
use anyhow::{bail, ensure, Context, Result};
use std::collections::{BTreeMap, BTreeSet};
use std::io::{self, Cursor, Read, Seek};
use std::path::Path;

pub const XLS_STORAGE: &str = "/_VBA_PROJECT_CUR";
pub const CONTENT_TYPE: &str = "application/vnd.ms-office.vbaProject";
pub const WORKBOOK_TYPE: &str = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
pub const REL_TYPE: &str = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const DOCUMENT_SUMMARY: &str = "/\x05DocumentSummaryInformation";
const DOCUMENT_SUMMARY_FMTID: &[u8] =
    b"\x02\xd5\xcd\xd5\x9c\x2e\x1b\x10\x93\x97\x08\x00\x2b\x2c\xf9\xae";

pub fn code_name(data: &[u8]) -> Result<String> {
    ensure!(data.len() >= 3 && data[2] <= 1, "invalid VBA CodeName");
    let len = usize::from(word(data));
    ensure!(
        len <= 31 && data.len() == 3 + len * (usize::from(data[2]) + 1),
        "invalid VBA CodeName length"
    );
    unicode(&data[3..], len, data[2])
}

pub fn verify_document_modules<'a, F: Read + Seek>(
    source: &mut cfb::CompoundFile<F>,
    host_names: impl Iterator<Item = &'a str>,
) -> Result<()> {
    let root = Path::new(XLS_STORAGE);
    let mut project = Vec::new();
    source
        .open_stream(root.join("PROJECT"))?
        .read_to_end(&mut project)?;
    let map_path = root.join("PROJECTwm");
    let mut name_map = Vec::new();
    if source.is_stream(&map_path) {
        source.open_stream(map_path)?.read_to_end(&mut name_map)?;
    }
    let document_names = document_modules(&project, &name_map)?;
    let mut expected = BTreeSet::new();
    for name in host_names {
        ensure!(
            !name.is_empty() && expected.insert(name.to_uppercase()),
            "UNSUPPORTED: missing or duplicate VBA host CodeName"
        );
    }
    ensure!(
        document_names == expected,
        "UNSUPPORTED: VBA document modules do not match workbook and worksheet CodeNames"
    );
    Ok(())
}

fn document_modules(project: &[u8], name_map: &[u8]) -> Result<BTreeSet<String>> {
    let mut documents = BTreeSet::new();
    let mut unicode_names = None;
    for line in project.split(|byte| *byte == b'\n') {
        let line = line.strip_suffix(b"\r").unwrap_or(line);
        if line.is_empty() {
            break;
        }
        let Some(declaration) = line.strip_prefix(b"Document=") else {
            continue;
        };
        let separator = declaration
            .iter()
            .position(|byte| *byte == b'/')
            .context("invalid VBA document module declaration")?;
        let name = &declaration[..separator];
        let version = &declaration[separator + 1..];
        ensure!(
            !name.is_empty()
                && version.len() == 10
                && version.starts_with(b"&H")
                && version[2..].iter().all(u8::is_ascii_hexdigit),
            "invalid VBA document module declaration"
        );
        let unicode = if name.is_ascii() {
            std::str::from_utf8(name)?
        } else {
            if unicode_names.is_none() {
                unicode_names = Some(project_name_map(name_map)?);
            }
            unicode_names
                .as_ref()
                .and_then(|names| names.get(name))
                .map(String::as_str)
                .context("UNSUPPORTED: VBA document module has no Unicode name mapping")?
        };
        ensure!(
            documents.insert(unicode.to_uppercase()),
            "duplicate VBA document module"
        );
    }
    Ok(documents)
}

fn project_name_map(bytes: &[u8]) -> Result<BTreeMap<&[u8], String>> {
    let mut bytes = bytes
        .strip_suffix(&[0, 0])
        .context("invalid PROJECTwm terminator")?;
    let mut names = BTreeMap::new();
    while !bytes.is_empty() {
        let end = bytes
            .iter()
            .position(|byte| *byte == 0)
            .context("unterminated PROJECTwm name")?;
        let name = &bytes[..end];
        ensure!(!name.is_empty(), "empty PROJECTwm name");
        bytes = &bytes[end + 1..];
        let mut unicode = Vec::new();
        loop {
            let unit = bytes
                .get(..2)
                .context("unterminated PROJECTwm Unicode name")?;
            bytes = &bytes[2..];
            let unit = word(unit);
            if unit == 0 {
                break;
            }
            unicode.push(unit);
        }
        ensure!(
            !unicode.is_empty() && names.insert(name, String::from_utf16(&unicode)?).is_none(),
            "empty or duplicate PROJECTwm mapping"
        );
    }
    Ok(names)
}

pub fn check_sheet_object(data: &[u8]) -> Result<()> {
    ensure!(
        data.starts_with(&[0x15, 0, 0x12, 0]) && data.len() >= 22,
        "invalid BIFF8 Obj header"
    );
    let object_type = word(&data[4..]);
    let auxiliary = word(&data[8..]) & 0x0100 != 0;
    ensure!(
        !matches!(object_type, 0x0007 | 0x000b..=0x0013) && (object_type != 0x0014 || auxiliary),
        "UNSUPPORTED: worksheet form controls require control-aware conversion"
    );
    let mut tail = &data[22..];
    while !tail.is_empty() {
        let header = tail.get(..4).context("truncated BIFF8 Obj subrecord")?;
        let size = usize::from(word(&header[2..]));
        match word(header) {
            0x0004 if size != 0 && object_type != 8 => {
                bail!("UNSUPPORTED: worksheet object has a macro binding")
            }
            0x000e | 0x0014 if size != 0 => {
                bail!("UNSUPPORTED: worksheet object has a form control link")
            }
            // FtLbsData comes last, and its length field describes continuation.
            0x0013 => break,
            _ => {}
        }
        tail = tail
            .get(4 + size..)
            .context("truncated BIFF8 Obj subrecord body")?;
    }
    Ok(())
}

pub(super) fn picture_macro(data: &[u8]) -> Result<Option<&[u8]>> {
    ensure!(
        data.len() >= 26 && data[..6] == [0x15, 0, 0x12, 0, 8, 0] && data[10..22] == [0; 12],
        "unsupported linked or embedded OLE picture object"
    );
    let picture = &data[22..];
    ensure!(
        picture.len() >= 16 && picture[..4] == [0x07, 0, 2, 0] && picture[6..10] == [0x08, 0, 2, 0],
        "unsupported picture object subrecords: missing FtCf or FtPioGrbit"
    );
    let flags = word(&picture[10..12]);
    // MS-XLS fAutoPict preserves the picture aspect ratio across views. The
    // explicit DrawingML anchor retains the same ratio; Excel 16.0 SaveAs does
    // not emit a separate OOXML lock for this flag. Other FtPioGrbit behavior
    // remains unsupported until it has an equivalent mapping.
    ensure!(
        flags & !0x0001 == 0,
        "UNSUPPORTED: picture object has unsupported FtPioGrbit flags {flags:#06x}"
    );
    let tail = &picture[12..];
    if tail == [0; 4] {
        return Ok(None);
    }
    ensure!(
        tail.len() == 20 && tail[..4] == [4, 0, 12, 0] && tail[16..] == [0; 4],
        "unsupported picture object subrecords"
    );
    ensure!(
        tail[4..6] == [5, 0] && matches!(tail[10], 0x23 | 0x43 | 0x63),
        "unsupported picture macro formula (expected one local PtgName)"
    );
    Ok(Some(&tail[11..15]))
}

pub(super) fn has_signature_property<F: Read + Seek>(
    source: &mut cfb::CompoundFile<F>,
) -> Result<bool> {
    if !source.is_stream(DOCUMENT_SUMMARY) {
        return Ok(false);
    }
    let mut metadata = Vec::new();
    source
        .open_stream(DOCUMENT_SUMMARY)?
        .read_to_end(&mut metadata)?;
    contains_vba_signature(&metadata).context("read XLS VBA signature metadata")
}

/// Re-root the source VBA storage in an OOXML vbaProject.bin container.
/// The converter copies project streams without decoding or running modules.
pub fn copy_project<F: Read + Seek>(source: &mut cfb::CompoundFile<F>) -> Result<Vec<u8>> {
    let root = Path::new(XLS_STORAGE);
    ensure!(source.is_storage(root), "missing BIFF8 VBA storage");
    for path in ["PROJECT", "VBA/dir", "VBA/_VBA_PROJECT"] {
        ensure!(
            source.is_stream(root.join(path)),
            "incomplete VBA project storage"
        );
    }
    let mut project = source.walk_storage(root)?;
    let project_entry = project.next().context("missing VBA storage entry")?;
    // CFB lookups ignore case, but Path::strip_prefix compares the actual spelling.
    let actual_root = project_entry.path().to_owned();
    let entries = std::iter::once(project_entry)
        .chain(project)
        .map(|entry| {
            let relative = entry
                .path()
                .strip_prefix(&actual_root)
                .context("VBA storage traversal escaped its root")?;
            let vba_stream = entry.is_stream()
                && relative
                    .parent()
                    .is_some_and(|parent| parent.as_os_str().eq_ignore_ascii_case("VBA"));
            ensure!(
                vba_stream
                    || !entry
                        .name()
                        .to_ascii_lowercase()
                        .contains("digitalsignature"),
                "UNSUPPORTED: ambiguous signature object inside the VBA project storage"
            );
            Ok((
                entry.path().to_owned(),
                Path::new("/").join(relative),
                entry.is_storage(),
                *entry.clsid(),
                entry.state_bits(),
            ))
        })
        .collect::<Result<Vec<_>>>()?;
    let mut output =
        cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
    for (source_path, destination, storage, clsid, state_bits) in entries {
        if storage {
            if destination != Path::new("/") {
                output.create_storage_all(&destination)?;
            }
            output.set_storage_clsid(&destination, clsid)?;
        } else {
            io::copy(
                &mut source.open_stream(&source_path)?,
                &mut output.create_stream(&destination)?,
            )?;
        }
        output.set_state_bits(&destination, state_bits)?;
    }
    output.flush()?;
    Ok(output.into_inner().into_inner())
}

fn contains_vba_signature(bytes: &[u8]) -> Result<bool> {
    ensure!(
        bytes.starts_with(&[0xfe, 0xff]),
        "invalid OLE property set byte order"
    );
    let read_u32 = |bytes: &[u8], offset: usize| -> Result<usize> {
        let field = bytes
            .get(offset..)
            .and_then(|tail| tail.get(..4))
            .context("truncated OLE property set")?;
        Ok(usize::try_from(u32::from_le_bytes(field.try_into()?))?)
    };
    let count = read_u32(bytes, 24)?;
    ensure!(matches!(count, 1 | 2), "invalid OLE property set count");
    let mut found = false;
    for index in 0..count {
        let offset = 28 + 20 * index;
        let fmtid = bytes
            .get(offset..offset + 16)
            .context("missing property set format")?;
        if fmtid != DOCUMENT_SUMMARY_FMTID {
            continue;
        }
        ensure!(!found, "duplicate document summary property set");
        found = true;
        let section = bytes
            .get(read_u32(bytes, offset + 16)?..)
            .context("invalid document summary offset")?;
        let section = section
            .get(..read_u32(section, 0)?)
            .context("truncated document summary set")?;
        let count = read_u32(section, 4)?;
        ensure!(
            count <= (section.len() - 8) / 8,
            "invalid document summary property count"
        );
        for index in 0..count {
            if read_u32(section, 8 + index * 8)? == 0x18 {
                return Ok(true);
            }
        }
    }
    ensure!(found, "missing document summary property set");
    Ok(false)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{ooxml_links::PackageLinks, package};
    use rust_xlsxwriter::Workbook;
    use std::collections::BTreeMap;
    use std::io::Write;
    use zip::ZipArchive;

    #[test]
    fn static_picture_requires_standard_picture_subrecords() -> Result<()> {
        let mut object = vec![0; 22];
        object[..6].copy_from_slice(&[0x15, 0, 0x12, 0, 8, 0]);
        object.extend_from_slice(&[7, 0, 2, 0, 0xff, 0xff, 8, 0, 2, 0, 0, 0]);
        object.extend_from_slice(&[0; 4]);
        assert_eq!(picture_macro(&object)?, None);

        let mut missing_picture_format = object.clone();
        missing_picture_format[22] = 0;
        assert!(picture_macro(&missing_picture_format)
            .unwrap_err()
            .to_string()
            .contains("FtCf or FtPioGrbit"));

        let mut auto_aspect_picture = object.clone();
        auto_aspect_picture[32] = 1;
        assert_eq!(picture_macro(&auto_aspect_picture)?, None);

        let mut linked_picture = object;
        linked_picture[32] = 2;
        assert!(picture_macro(&linked_picture)
            .unwrap_err()
            .to_string()
            .contains("unsupported FtPioGrbit flags"));
        Ok(())
    }

    #[test]
    fn extended_conversion_preserves_vba_and_refuses_plain_xlsx() -> Result<()> {
        use crate::biff::{write_fixture_formats, write_record};

        let mut workbook = Vec::new();
        let mut bof = [0; 16];
        bof[..4].copy_from_slice(&[0, 6, 5, 0]);
        write_record(&mut workbook, 0x0809, &bof)?;
        write_fixture_formats(&mut workbook, 0)?;
        write_record(&mut workbook, 0x00d3, &[])?;
        write_record(&mut workbook, 0x01ba, b"\x0c\0\0ThisWorkbook")?;
        write_record(&mut workbook, 0x009c, &16_u16.to_le_bytes())?;
        write_record(&mut workbook, 0x009a, b"\x03\0\0Ops")?;
        let macro_name = |workbook: &mut Vec<u8>, name: &[u8], flags: u16| -> Result<()> {
            let mut body = vec![0; 15];
            body[..2].copy_from_slice(&flags.to_le_bytes());
            body[3] = u8::try_from(name.len())?;
            body.extend_from_slice(name);
            write_record(workbook, 0x0018, &body)
        };
        macro_name(&mut workbook, b"LegacyProc", 0x000c)?;
        // A truncated extended binding must not stop conversion or cause the
        // name to be assigned a different category.
        write_record(&mut workbook, 0x0899, &[0x99, 0x08])?;
        macro_name(&mut workbook, b"OrdinaryUdf", 0x000c | (17 << 6))?;
        let bound_sheet_offset = workbook.len() + 4;
        write_record(&mut workbook, 0x0085, b"\0\0\0\0\0\0\x04\0Data")?;
        write_record(&mut workbook, 0x000a, &[])?;
        let sheet_start = u32::try_from(workbook.len())?;
        workbook[bound_sheet_offset..bound_sheet_offset + 4]
            .copy_from_slice(&sheet_start.to_le_bytes());
        bof[2] = 0x10;
        write_record(&mut workbook, 0x0809, &bof)?;
        write_record(&mut workbook, 0x01ba, b"\x06\0\0Sheet1")?;
        let mut cell = [0; 14];
        cell[6..].copy_from_slice(&42_f64.to_le_bytes());
        write_record(&mut workbook, 0x0203, &cell)?;
        let mut control = [0; 26];
        control[..8].copy_from_slice(&[0x15, 0, 0x12, 0, 7, 0, 1, 0]);
        write_record(&mut workbook, 0x005d, &control)?;
        write_record(&mut workbook, 0x000a, &[])?;

        let mut source =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        source.create_stream("/Workbook")?.write_all(&workbook)?;
        let root = Path::new(XLS_STORAGE);
        source.create_storage_all(root.join("VBA"))?;
        // Known-byte stand-ins exercise package transport. They are never loaded as VBA.
        let project: [(&str, &[u8]); 4] = [
            (
                "PROJECT",
                b"Document=ThisWorkbook/&H00000000\r\nDocument=Sheet1/&H00000000\r\n",
            ),
            ("VBA/dir", b"directory"),
            ("VBA/_VBA_PROJECT", b"project header"),
            ("VBA/Sheet1", b"module bytes"),
        ];
        for (name, bytes) in project {
            source.create_stream(root.join(name))?.write_all(bytes)?;
        }
        source.create_stream("/Ctls")?.write_all(b"test control")?;
        source.create_storage("/ObjectPool")?;
        source
            .create_stream("/ObjectPool/example")?
            .write_all(b"test embedded object")?;
        source
            .create_stream("/_signatures")?
            .write_all(b"test signature")?;
        let mut summary = vec![0; 28];
        summary[..2].copy_from_slice(&[0xfe, 0xff]);
        summary[24] = 1;
        summary.extend(DOCUMENT_SUMMARY_FMTID);
        summary.extend(48_u32.to_le_bytes());
        // Size, property count, PIDDSI_DIGSIG, offset, VT_BLOB, zero blob length.
        for field in [24_u32, 1, 0x18, 16, 0x41, 0] {
            summary.extend(field.to_le_bytes());
        }
        source
            .create_stream(DOCUMENT_SUMMARY)?
            .write_all(&summary)?;
        assert_eq!(crate::biff::output_extension(&mut source)?, "xlsm");
        source.flush()?;
        let source = source.into_inner().into_inner();
        let input = Path::new("source.xls");
        for (extended, expected) in [(true, "expected .xlsm"), (false, "不能保留宏")] {
            assert!(format!(
                "{:#}",
                crate::convert(&source, input, Path::new("output.xlsx"), extended).unwrap_err()
            )
            .contains(expected));
        }

        let (output, notices) = crate::convert(&source, input, Path::new("output.xlsm"), true)?;
        for expected in [
            "文档签名未迁移",
            "VBA 项目签名未迁移",
            "ActiveX 控件未迁移",
            "嵌入或链接对象存储未迁移",
            "form controls",
            "部分 VBA 函数分类未迁移",
            "BIFF 名称序号：1",
        ] {
            assert!(
                notices.iter().any(|notice| notice.contains(expected)),
                "{notices:?}"
            );
        }
        let mut archive = ZipArchive::new(Cursor::new(output.as_slice()))?;
        assert!(!archive.file_names().any(|part| {
            part.to_ascii_lowercase().contains("signature") || part.starts_with("xl/activeX/")
        }));
        for (part, expected) in [
            ("[Content_Types].xml", WORKBOOK_TYPE),
            ("xl/_rels/workbook.xml.rels", REL_TYPE),
            ("xl/workbook.xml", "codeName=\"ThisWorkbook\""),
            ("xl/worksheets/sheet1.xml", "codeName=\"Sheet1\""),
        ] {
            let mut xml = String::new();
            archive.by_name(part)?.read_to_string(&mut xml)?;
            assert!(xml.contains(expected), "{part} is missing {expected}");
        }
        let mut workbook_xml = String::new();
        archive
            .by_name("xl/workbook.xml")?
            .read_to_string(&mut workbook_xml)?;
        let doc = roxmltree::Document::parse(&workbook_xml)?;
        let macro_names: std::collections::BTreeMap<_, _> = doc
            .descendants()
            .filter(|node| node.has_tag_name("definedName"))
            .map(|node| {
                (
                    node.attribute("name").unwrap(),
                    node.attribute("functionGroupId"),
                )
            })
            .collect();
        assert_eq!(macro_names.get("LegacyProc"), Some(&None));
        assert_eq!(macro_names.get("OrdinaryUdf"), Some(&Some("17")));
        let mut embedded = Vec::new();
        archive
            .by_name("xl/vbaProject.bin")?
            .read_to_end(&mut embedded)?;
        let mut embedded = cfb::CompoundFile::open(Cursor::new(embedded))?;
        assert!(!embedded.is_stream(DOCUMENT_SUMMARY));
        for (name, bytes) in project {
            let mut actual = Vec::new();
            embedded
                .open_stream(Path::new("/").join(name))?
                .read_to_end(&mut actual)?;
            assert_eq!(actual, bytes);
        }
        use calamine::{Reader, Xlsx};
        let mut book = Xlsx::new(Cursor::new(output.as_slice()))?;
        assert_eq!(book.sheet_names(), ["Data"]);
        assert_eq!(
            book.worksheet_range("Data")?.get_value((0, 0)),
            Some(&calamine::Data::Float(42.0))
        );
        for delete_storage in [true, false] {
            let mut damaged = cfb::CompoundFile::open(Cursor::new(source.clone()))?;
            if delete_storage {
                damaged.remove_storage_all(XLS_STORAGE)?;
            } else {
                damaged
                    .create_stream(root.join("PROJECT"))?
                    .write_all(b"Document=OtherWorkbook/&H00000000\r\n")?;
            }
            assert_eq!(crate::biff::output_extension(&mut damaged)?, "xlsm");
            damaged.flush()?;
            let damaged = damaged.into_inner().into_inner();
            let (fallback, notices) =
                crate::convert(&damaged, input, Path::new("fallback.xlsm"), true)?;
            assert!(
                notices
                    .iter()
                    .any(|notice| notice.contains("XLSM 副本不含 VBA 项目")),
                "{notices:?}"
            );
            let mut archive = ZipArchive::new(Cursor::new(fallback.as_slice()))?;
            assert!(!archive.file_names().any(|part| part == "xl/vbaProject.bin"));
            for (part, forbidden) in [
                ("xl/_rels/workbook.xml.rels", REL_TYPE),
                ("xl/workbook.xml", "LegacyProc"),
                ("xl/worksheets/sheet1.xml", "codeName="),
            ] {
                let mut xml = String::new();
                archive.by_name(part)?.read_to_string(&mut xml)?;
                assert!(!xml.contains(forbidden), "{part} contains {forbidden}");
            }
            let mut types = String::new();
            archive
                .by_name("[Content_Types].xml")?
                .read_to_string(&mut types)?;
            assert!(types.contains(WORKBOOK_TYPE));
            let mut book = Xlsx::new(Cursor::new(fallback.as_slice()))?;
            assert_eq!(
                book.worksheet_range("Data")?.get_value((0, 0)),
                Some(&calamine::Data::Float(42.0))
            );
        }
        Ok(())
    }

    #[test]
    fn vba_document_modules_match_host_codes_including_unicode_names() -> Result<()> {
        let mut source =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        let root = Path::new(XLS_STORAGE);
        source.create_storage(root)?;
        source.create_stream(root.join("PROJECT"))?.write_all(
            b"ID=\"{}\"\r\nDocument=ThisWorkbook/&H00000000\r\nDocument=\xb1\xed/&H00000000\r\nModule=Helper\r\n\r\n[Workspace]\r\n",
        )?;
        let mut name_map = vec![0xb1, 0xed, 0];
        name_map.extend("表".encode_utf16().flat_map(u16::to_le_bytes));
        name_map.extend([0, 0, 0, 0]);
        source
            .create_stream(root.join("PROJECTwm"))?
            .write_all(&name_map)?;
        verify_document_modules(&mut source, ["THISWORKBOOK", "表"].into_iter())?;
        for names in [
            ["ThisWorkbook", "Replacement"],
            ["ThisWorkbook", "thisworkbook"],
        ] {
            assert!(verify_document_modules(&mut source, names.into_iter()).is_err());
        }
        assert!(document_modules(b"Document=\xb1\xed/&H00000000\r\n", &[]).is_err());
        Ok(())
    }

    #[test]
    fn worksheet_automation_cannot_be_silently_dropped() -> Result<()> {
        let mut object = vec![0; 22];
        object[0..6].copy_from_slice(&[0x15, 0, 0x12, 0, 2, 0]);
        object.extend([0, 0, 0, 0]);
        check_sheet_object(&object)?;
        object.truncate(22);
        object.extend([4, 0, 2, 0, 0, 0, 0, 0]);
        assert!(check_sheet_object(&object)
            .unwrap_err()
            .to_string()
            .contains("macro binding"));
        object[4] = 7;
        assert!(check_sheet_object(&object)
            .unwrap_err()
            .to_string()
            .contains("form controls"));
        object[4] = 0x14;
        object[9] = 1;
        object.truncate(22);
        object.extend([0x13, 0, 0xee, 0x1f]);
        check_sheet_object(&object)?;
        Ok(())
    }

    #[test]
    fn vba_storage_is_rerooted_without_altering_streams_or_copying_workbook() -> Result<()> {
        let mut source =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        let root = Path::new("/_vba_Project_CUR");
        source.create_storage_all(root.join("VbA"))?;
        source
            .create_stream("/Workbook")?
            .write_all(b"sheet data")?;
        let expected: [(&str, &[u8]); 5] = [
            ("PROJECT", b"test project"),
            ("PROJECTwm", b"module names"),
            ("VbA/dir", b"directory bytes"),
            ("VbA/_VBA_PROJECT", b"project header"),
            ("VbA/DigitalSignature", b"module bytes"),
        ];
        for (name, bytes) in expected {
            source.create_stream(root.join(name))?.write_all(bytes)?;
        }
        let mut copied = cfb::CompoundFile::open(Cursor::new(copy_project(&mut source)?))?;
        assert!(!copied.is_stream("/Workbook"));
        assert!(!copied.is_storage(XLS_STORAGE));
        for (name, bytes) in expected {
            let mut actual = Vec::new();
            copied
                .open_stream(Path::new("/").join(name))?
                .read_to_end(&mut actual)?;
            assert_eq!(actual, bytes);
        }
        source
            .create_stream(root.join("DigitalSignature"))?
            .write_all(b"unknown project entry")?;
        assert!(copy_project(&mut source)
            .unwrap_err()
            .to_string()
            .contains("ambiguous signature object"));
        Ok(())
    }

    #[test]
    fn project_part_type_relationship_and_code_names_agree() -> Result<()> {
        let mut workbook = Workbook::new();
        workbook.set_vba_name("OriginalWorkbook")?;
        workbook.add_worksheet().set_vba_name("OriginalSheet")?;
        workbook
            .add_worksheet()
            .set_vba_name("ActiveSheetModule")?
            .set_active(true);
        let project: &[u8] = b"project bytes";
        let output = package::patch(
            &workbook.save_to_buffer()?,
            BTreeMap::new(),
            &[],
            &[],
            &PackageLinks::default(),
            &[],
            true,
            Some(project),
            &Default::default(),
            &Default::default(),
            Some(1),
            false,
            &Default::default(),
            Default::default(),
            &mut Vec::new(),
        )?;
        let mut output = ZipArchive::new(Cursor::new(output))?;
        let mut actual = Vec::new();
        output
            .by_name("xl/vbaProject.bin")?
            .read_to_end(&mut actual)?;
        assert_eq!(actual, project);
        for (part, marker) in [
            ("[Content_Types].xml", WORKBOOK_TYPE),
            ("xl/_rels/workbook.xml.rels", REL_TYPE),
            ("xl/workbook.xml", "codeName=\"OriginalWorkbook\""),
            ("xl/workbook.xml", "activeTab=\"1\""),
            ("xl/workbook.xml", "firstSheet=\"1\""),
            ("xl/worksheets/sheet1.xml", "codeName=\"OriginalSheet\""),
            ("xl/worksheets/sheet2.xml", "codeName=\"ActiveSheetModule\""),
        ] {
            let mut xml = String::new();
            output.by_name(part)?.read_to_string(&mut xml)?;
            assert!(xml.contains(marker), "{part} is missing {marker}");
        }
        Ok(())
    }
}

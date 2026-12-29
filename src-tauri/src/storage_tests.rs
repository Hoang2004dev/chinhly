use super::*;
use std::io::{Cursor, Write};
use tempfile::tempdir;
use zip::{write::SimpleFileOptions, ZipWriter};

fn book(value: &str, vba: Option<&[u8]>, missing_sheet: bool) -> Vec<u8> {
    let sheet = format!("<worksheet><sheetData><row r='1'><c r='A1'><v>{value}</v></c></row></sheetData></worksheet>");
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    for (name, content) in [
        ("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'/>"),
        ("_rels/.rels", "<Relationships/>"),
        ("xl/workbook.xml", "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><sheets><sheet name='Sheet' r:id='s1'/></sheets></workbook>"),
        ("xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='s1' Target='worksheets/sheet1.xml'/></Relationships>"),
        ("xl/worksheets/sheet1.xml", &sheet)
    ] {
        if missing_sheet && name.ends_with("sheet1.xml") { continue; }
        zip.start_file(name, options).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    if let Some(content) = vba {
        zip.start_file("xl/vbaProject.bin", options).unwrap();
        zip.write_all(content).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn save_atomically_keeps_verified_backup_and_unicode_path() {
    let dir = tempdir().unwrap();
    let path = dir.path().join("Mục lục.xlsx");
    let initial = book("2", None, false);
    let edited = book("3", None, false);
    fs::write(&path, &initial).unwrap();
    let (name, backup) = save(&path, digest(&initial), &path, false, &edited).unwrap();
    assert_eq!(name, "Mục lục.xlsx");
    assert_eq!(fs::read(backup.unwrap()).unwrap(), initial);
    assert_eq!(fs::read(&path).unwrap(), edited);
}

#[test]
fn copy_does_not_change_source_and_cannot_alias_original() {
    let dir = tempdir().unwrap();
    let path = dir.path().join("a.xlsm");
    let copy = dir.path().join("b.xlsm");
    let original = book("1", Some(b"VBA"), false);
    let edited = book("2", Some(b"VBA"), false);
    fs::write(&path, &original).unwrap();
    let (_, backup) = save(&path, digest(&original), &copy, true, &edited).unwrap();
    assert!(backup.is_none());
    assert_eq!(fs::read(copy).unwrap(), edited);
    assert_eq!(fs::read(&path).unwrap(), original);
    assert!(save(&path, digest(&original), &path, true, &edited).is_err());
    assert!(save(
        &path,
        digest(&original),
        &dir.path().join("b.xlsx"),
        true,
        &edited
    )
    .is_err());
}

#[test]
fn corrupt_xml_missing_rel_and_modified_vba_leave_original_intact() {
    let dir = tempdir().unwrap();
    let path = dir.path().join("old.xlsm");
    let old = book("1", Some(b"macros"), false);
    fs::write(&path, &old).unwrap();
    for altered in [
        book("2", None, false),
        book("2", Some(b"oops"), false),
        book("<x>", Some(b"macros"), false),
        book("2", Some(b"macros"), true),
        b"broken".to_vec(),
    ] {
        assert!(save(&path, digest(&old), &path, false, &altered).is_err());
        assert_eq!(fs::read(&path).unwrap(), old);
    }
}

#[test]
fn external_edits_and_excel_owner_block_writes() {
    let dir = tempdir().unwrap();
    let path = dir.path().join("a.xlsx");
    let expected = book("1", None, false);
    let actual = book("2", None, false);
    fs::write(&path, &actual).unwrap();
    assert!(save(&path, digest(&expected), &path, false, &expected).is_err());
    fs::write(dir.path().join("~$a.xlsx"), b"x").unwrap();
    assert!(save(&path, digest(&actual), &path, false, &expected).is_err());
    assert_eq!(fs::read(path).unwrap(), actual);
}

#[test]
fn backup_failure_recovers_valid_staged_workbook() {
    let dir = tempdir().unwrap();
    let path = dir.path().join("a.xlsx");
    let old = book("1", None, false);
    let edited = book("2", None, false);
    fs::write(&path, &old).unwrap();
    fs::write(dir.path().join(".doi_chieu_backup"), b"blocked").unwrap();
    let message = save(&path, digest(&old), &path, false, &edited).unwrap_err();
    assert!(message.contains(".doi_chieu_recovery"));
    let recovered = fs::read_dir(dir.path().join(".doi_chieu_recovery"))
        .unwrap()
        .next()
        .unwrap()
        .unwrap();
    assert_eq!(fs::read(recovered.path()).unwrap(), edited);
    assert_eq!(fs::read(path).unwrap(), old);
}

#[test]
fn opens_and_saves_the_supplied_v45_example_with_independent_copy() {
    let old = include_bytes!("../../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx");
    let dir = tempdir().unwrap();
    let source = dir.path().join("nguồn.xlsx");
    let target = dir.path().join("bản sao.xlsx");
    fs::write(&source, old).unwrap();
    save(&source, digest(old), &target, true, old).unwrap();
    assert_eq!(&fs::read(target).unwrap()[..], &old[..]);
}

#[test]
fn native_save_accepts_only_plain_note_moves_removal_or_addition() {
    let vml = r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">
        <v:shapetype id="_202"/><v:shape id="note1" type="#_202">
        <x:ClientData ObjectType="Note"><x:Anchor>1,5,4,3,4,7,9,2</x:Anchor><x:Row>3</x:Row>
        <x:Column>2</x:Column></x:ClientData></v:shape></xml>"##;
    let shifted = vml
        .replace(">3</x:Row>", ">4</x:Row>")
        .replace("1,5,4,3,4,7,9,2", "1,5,5,3,4,7,10,2");
    assert!(verify_note_vml(vml, Some(&shifted)));
    assert!(verify_note_vml(vml, None));
    // Inserting a column moves the note sideways.
    assert!(verify_note_vml(
        vml,
        Some(
            &vml.replace(">2</x:Column>", ">3</x:Column>")
                .replace("1,5,4,3,4,7,9,2", "2,5,4,3,5,7,9,2")
        )
    ));
    // A quick note adds a shape next to the notes already saved in the file.
    let added = |id: &str, kind: &str| {
        format!(
            r##"<v:shape id="{id}" type="#_x0000_t202" fillcolor="#ffffe1"><v:fill color2="#ffffe1"/>
            <v:textbox><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="{kind}"><x:MoveWithCells/>
            <x:SizeWithCells/><x:Anchor>2, 15, 4, 10, 4, 15, 8, 4</x:Anchor><x:AutoFill>False</x:AutoFill>
            <x:Row>5</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>"##
        )
    };
    let with = |shape: String| vml.replace("</xml>", &shape);
    assert!(verify_note_vml(vml, Some(&with(added("_x0000_s1026", "Note")))));
    assert!(!verify_note_vml(vml, Some(&with(added("_x0000_s1026", "Button")))));
    assert!(!verify_note_vml(vml, Some(&with(added("payload", "Note")))));
    for changed in [
        shifted.replace("note1", "note2"),
        shifted.replace(">2</x:Column>", ">16384</x:Column>"),
        shifted.replace("1,5,5,3,4,7,10,2", "16384,5,5,3,4,7,10,2"),
        shifted.replace("ObjectType=\"Note\"", "ObjectType=\"Button\""),
        shifted.replace("</v:shape>", "<v:imagedata src=\"payload\"/></v:shape>"),
        shifted.replace("<v:shape id=", "<v:shape fillcolor=\"red\" id="),
        shifted.replace("id=\"_202\"", "id=\"altered\""),
    ] {
        assert!(!verify_note_vml(vml, Some(&changed)));
    }
    for original in [
        vml.replace("ObjectType=\"Note\"", "ObjectType=\"Button\""),
        vml.replace("</v:shape>", "<v:imagedata/></v:shape>"),
        vml.replace("</xml>", "<v:rect/></xml>"),
    ] {
        assert!(!verify_note_vml(&original, None));
    }
}

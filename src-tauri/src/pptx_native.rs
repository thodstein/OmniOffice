use quick_xml::events::Event;
use quick_xml::Reader;
use serde::{Deserialize, Serialize};
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeSlidePayload {
    pub title: String,
    pub subtitle: String,
    pub body: String,
}

fn escape_xml(input: &str) -> String {
    let mut out = String::with_capacity(input.len() + 16);
    for ch in input.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(ch),
        }
    }
    out
}

/// Streaming low-RAM OpenXML .pptx generator written in pure Rust.
pub fn build_pptx_bytes(slides: &[NativeSlidePayload]) -> Result<Vec<u8>, String> {
    let fallback = vec![NativeSlidePayload {
        title: "Презентация OmniOffice".to_string(),
        subtitle: "Windows + Android (Rust)".to_string(),
        body: String::new(),
    }];
    let safe_slides = if slides.is_empty() { &fallback } else { slides };

    let mut cursor = Cursor::new(Vec::new());
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    {
        let mut zip = ZipWriter::new(&mut cursor);

        let mut slide_overrides = String::new();
        let mut sld_id_list = String::new();
        let mut pres_rels = String::new();

        for idx in 0..safe_slides.len() {
            slide_overrides.push_str(&format!(
                "  <Override PartName=\"/ppt/slides/slide{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>\n",
                idx + 1
            ));
            sld_id_list.push_str(&format!(
                "    <p:sldId id=\"{}\" r:id=\"rId{}\"/>\n",
                256 + idx,
                idx + 1
            ));
            pres_rels.push_str(&format!(
                "  <Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slides/slide{}.xml\"/>\n",
                idx + 1,
                idx + 1
            ));
        }

        zip.start_file("[Content_Types].xml", options)
            .map_err(|e| e.to_string())?;
        let ct_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
{slide_overrides}</Types>"#
        );
        zip.write_all(ct_xml.as_bytes()).map_err(|e| e.to_string())?;

        zip.start_file("_rels/.rels", options)
            .map_err(|e| e.to_string())?;
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"#,
        )
        .map_err(|e| e.to_string())?;

        zip.start_file("ppt/presentation.xml", options)
            .map_err(|e| e.to_string())?;
        let pres_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
{sld_id_list}  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"#
        );
        zip.write_all(pres_xml.as_bytes()).map_err(|e| e.to_string())?;

        zip.start_file("ppt/_rels/presentation.xml.rels", options)
            .map_err(|e| e.to_string())?;
        let rels_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
{pres_rels}</Relationships>"#
        );
        zip.write_all(rels_xml.as_bytes()).map_err(|e| e.to_string())?;

        for (idx, sl) in safe_slides.iter().enumerate() {
            let mut body_paras = String::new();
            for line in sl.body.lines() {
                body_paras.push_str(&format!(
                    "<a:p><a:r><a:rPr lang=\"ru-RU\" sz=\"1800\"/><a:t>{}</a:t></a:r></a:p>",
                    escape_xml(line)
                ));
            }
            if body_paras.is_empty() {
                body_paras.push_str("<a:p><a:endParaRPr lang=\"ru-RU\"/></a:p>");
            }

            zip.start_file(format!("ppt/slides/slide{}.xml", idx + 1), options)
                .map_err(|e| e.to_string())?;
            let slide_xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="571500"/><a:ext cx="10820400" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ru-RU" sz="3200" b="1"/><a:t>{}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Subtitle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="1750000"/><a:ext cx="10820400" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ru-RU" sz="1600"/><a:t>{}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="2500000"/><a:ext cx="10820400" cy="3700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>{body_paras}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>"#,
                escape_xml(&sl.title),
                escape_xml(&sl.subtitle)
            );
            zip.write_all(slide_xml.as_bytes()).map_err(|e| e.to_string())?;
        }

        zip.finish().map_err(|e| e.to_string())?;
    }

    Ok(cursor.into_inner())
}

/// Streaming low-RAM OpenXML .pptx parser written in pure Rust.
/// Reads sorted `ppt/slides/slideN.xml` entries and extracts `<a:t>` paragraphs into slides.
pub fn parse_pptx_bytes(bytes: &[u8]) -> Result<Vec<NativeSlidePayload>, String> {
    let cursor = Cursor::new(bytes);
    let mut archive = ZipArchive::new(cursor)
        .map_err(|e| format!("Некорректный OpenXML-архив .pptx: {e}"))?;

    let mut slide_entries: Vec<(usize, String)> = Vec::new();
    for i in 0..archive.len() {
        let name = match archive.by_index(i) {
            Ok(f) => f.name().to_string(),
            Err(_) => continue,
        };
        if let Some(rest) = name.strip_prefix("ppt/slides/slide") {
            if let Some(num_str) = rest.strip_suffix(".xml") {
                if let Ok(num) = num_str.parse::<usize>() {
                    slide_entries.push((num, name));
                }
            }
        }
    }
    slide_entries.sort_by_key(|(num, _)| *num);

    let mut slides = Vec::with_capacity(slide_entries.len());
    for (idx, (_, path)) in slide_entries.into_iter().enumerate() {
        let mut entry = archive
            .by_name(&path)
            .map_err(|e| format!("Не удалось открыть {path}: {e}"))?;
        let mut xml = String::new();
        entry
            .read_to_string(&mut xml)
            .map_err(|e| format!("Ошибка чтения {path}: {e}"))?;

        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let mut in_para = false;
        let mut in_text = false;
        let mut current_para = String::new();
        let mut paragraphs: Vec<String> = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) => {
                    let local = e.local_name();
                    if local.as_ref() == b"p" {
                        in_para = true;
                        current_para.clear();
                    } else if local.as_ref() == b"t" && in_para {
                        in_text = true;
                    }
                }
                Ok(Event::Text(e)) if in_text => {
                    if let Ok(decoded) = e.unescape() {
                        current_para.push_str(&decoded);
                    }
                }
                Ok(Event::End(e)) => {
                    let local = e.local_name();
                    if local.as_ref() == b"t" {
                        in_text = false;
                    } else if local.as_ref() == b"p" {
                        let trimmed = current_para.trim().to_string();
                        if !trimmed.is_empty() {
                            paragraphs.push(trimmed);
                        }
                        current_para.clear();
                        in_para = false;
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("Ошибка XML в {path}: {e}")),
                _ => {}
            }
            buf.clear();
        }

        let title = paragraphs
            .first()
            .cloned()
            .unwrap_or_else(|| format!("Слайд {}", idx + 1));
        let subtitle = if paragraphs.len() > 2 {
            paragraphs[1].clone()
        } else {
            String::new()
        };
        let body = if paragraphs.len() > 2 {
            paragraphs[2..].join("\n")
        } else if paragraphs.len() == 2 {
            paragraphs[1].clone()
        } else {
            String::new()
        };

        slides.push(NativeSlidePayload {
            title,
            subtitle,
            body,
        });
    }

    Ok(slides)
}


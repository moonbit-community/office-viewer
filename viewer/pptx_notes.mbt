///|
#derive(Eq, Debug)
pub(all) struct SlideNotes {
  page : Int32
  text : String
}

///|
pub extend SlideNotes with Eq::{equal, not_equal}

///|
pub extend SlideNotes with Debug::{to_repr}

///|
fn xml_local_name(name : String) -> String {
  let after_brace = match name.rev_split_once("}") {
    Some((_, local_name)) => local_name.to_owned()
    None => name
  }
  match after_brace.rev_split_once(":") {
    Some((_, local_name)) => local_name.to_owned()
    None => after_brace
  }
}

///|
fn xml_attr_local(element : @xml.XmlElement, key : String) -> String? {
  match element.attributes.get(key) {
    Some(value) => Some(value)
    None => {
      for name, value in element.attributes {
        if xml_local_name(name) == key {
          return Some(value)
        }
      }
      None
    }
  }
}

///|
fn xml_descendants_local(
  root : @xml.XmlElement,
  local_name : String,
) -> Array[@xml.XmlElement] {
  let out : Array[@xml.XmlElement] = []
  fn walk(node : @xml.XmlElement) {
    for child in node.children {
      match child {
        @xml.XmlElement(elem) => {
          if xml_local_name(elem.name) == local_name {
            out.push(elem)
          }
          walk(elem)
        }
        @xml.XmlText(_) => ()
      }
    }
  }

  walk(root)
  out
}

///|
fn notes_shape_ignored(shape : @xml.XmlElement) -> Bool {
  for ph in xml_descendants_local(shape, "ph") {
    match xml_attr_local(ph, "type") {
      Some("sldNum")
      | Some("sldImg")
      | Some("hdr")
      | Some("ftr")
      | Some("dt") => return true
      _ => ()
    }
  }
  false
}

///|
fn extract_paragraph_text(paragraph : @xml.XmlElement) -> String {
  let out = StringBuilder()
  fn walk(node : @xml.XmlElement) {
    for child in node.children {
      match child {
        @xml.XmlElement(elem) => {
          let local_name = xml_local_name(elem.name)
          if local_name == "t" {
            let text = elem.text() catch { _ => "" }
            out.write_string(text)
          } else if local_name == "br" {
            out.write_char('\n')
          } else if local_name == "tab" {
            out.write_char('\t')
          } else {
            walk(elem)
          }
        }
        @xml.XmlText(_) => ()
      }
    }
  }

  walk(paragraph)
  out.to_string().trim().to_owned()
}

///|
fn parse_notes_slide_xml(xml_text : String) -> String {
  let root = @xml.read_xml_string(xml_text) catch { _ => return "" }
  let paragraphs : Array[String] = []
  for shape in xml_descendants_local(root, "sp") {
    if notes_shape_ignored(shape) {
      continue
    }
    for paragraph in xml_descendants_local(shape, "p") {
      let text = extract_paragraph_text(paragraph)
      if !text.is_empty() {
        paragraphs.push(text)
      }
    }
  }
  paragraphs.join("\n")
}

///|
fn zip_entry_lookup(
  entries : Map[String, BytesView],
  part_name : String,
) -> BytesView? {
  let trimmed = match part_name.strip_prefix("/") {
    Some(rest) => rest.to_owned()
    None => part_name
  }
  entries.get(trimmed.to_lower())
}

///|
fn decode_utf8_lossy(bytes : BytesView) -> String {
  @utf8.decode_lossy(bytes)
}

///|
fn part_directory(part : String) -> String {
  match part.rev_find("/") {
    Some(slash) => part[:slash].to_owned()
    None => ""
  }
}

///|
fn resolve_notes_part_for_slide(
  entries : Map[String, BytesView],
  slide_part : String,
) -> String? {
  let normalized = match slide_part.strip_prefix("/") {
    Some(rest) => rest.to_owned()
    None => slide_part
  }
  let rels_part = @opc.relationships_part_name_for_source(normalized)
  guard zip_entry_lookup(entries, rels_part) is Some(rels_bytes) else {
    return None
  }
  let root = @xml.read_xml_string(decode_utf8_lossy(rels_bytes)) catch {
    _ => return None
  }
  let base_dir = part_directory(normalized)
  for rel in xml_descendants_local(root, "Relationship") {
    let rel_type = xml_attr_local(rel, "Type").unwrap_or("")
    if !rel_type.has_suffix("/notesSlide") {
      continue
    }
    if xml_attr_local(rel, "TargetMode") == Some("External") {
      continue
    }
    guard xml_attr_local(rel, "Target") is Some(target) else { continue }
    if @opc.resolve_part_target(base_dir, target) is Some(resolved) {
      return Some(resolved)
    }
  }
  None
}

///|
fn index_zip_entries(bytes : Bytes) -> Map[String, BytesView]? {
  let archive = @zip.read(bytes.exact_view()) catch { _ => return None }
  let map : Map[String, BytesView] = Map([])
  for entry in archive.entries() {
    let name = entry.name()
    let trimmed = match name.strip_prefix("/") {
      Some(rest) => rest.to_owned()
      None => name
    }
    if archive.get(name) is Some(data) {
      map[trimmed.to_lower()] = data
    }
  }
  Some(map)
}

///|
fn extract_pptx_notes_from_parts(
  bytes : Bytes,
  slide_parts : Array[String],
) -> Array[SlideNotes] {
  guard index_zip_entries(bytes) is Some(entries) else { return [] }
  let notes : Array[SlideNotes] = []
  for index, slide_part in slide_parts {
    guard resolve_notes_part_for_slide(entries, slide_part) is Some(notes_part) else {
      continue
    }
    guard zip_entry_lookup(entries, notes_part) is Some(notes_bytes) else {
      continue
    }
    let text = parse_notes_slide_xml(decode_utf8_lossy(notes_bytes))
    if !text.is_empty() {
      notes.push({ page: index + 1, text, })
    }
  }
  notes
}

///|
fn pptx_slide_parts_from_archive(
  entries : Map[String, BytesView],
) -> Array[String] {
  guard zip_entry_lookup(entries, "ppt/presentation.xml") is Some(pres_bytes) &&
    zip_entry_lookup(entries, "ppt/_rels/presentation.xml.rels")
    is Some(rels_bytes) else {
    return []
  }
  let pres = @xml.read_xml_string(decode_utf8_lossy(pres_bytes)) catch {
    _ => return []
  }
  let rels = @xml.read_xml_string(decode_utf8_lossy(rels_bytes)) catch {
    _ => return []
  }
  let targets : Map[String, String] = Map([])
  for rel in xml_descendants_local(rels, "Relationship") {
    if xml_attr_local(rel, "Id") is Some(id) &&
      xml_attr_local(rel, "Target") is Some(target) &&
      @opc.resolve_part_target("ppt", target) is Some(resolved) {
      targets[id] = resolved
    }
  }
  let parts : Array[String] = []
  for sld_id in xml_descendants_local(pres, "sldId") {
    let mut rid : String? = sld_id.attributes.get("r:id")
    if rid is None {
      for name, value in sld_id.attributes {
        if name.has_suffix("}id") || name.has_suffix(":id") {
          rid = Some(value)
          break
        }
      }
    }
    if rid is Some(rid) && targets.get(rid) is Some(part) {
      parts.push(part)
    }
  }
  parts
}

///|
/// Extract non-empty speaker notes (1-based slide page -> notes text) from a
/// PPTX package without requiring slide font rendering.
pub fn extract_pptx_notes(bytes : Bytes) -> Array[SlideNotes] {
  guard index_zip_entries(bytes) is Some(entries) else { return [] }
  let parts = pptx_slide_parts_from_archive(entries)
  extract_pptx_notes_from_parts(bytes, parts)
}

///|
fn pptx_notes_script(notes : Array[SlideNotes]) -> String {
  let slides : Array[Json] = []
  for item in notes {
    slides.push(
      Json::object({
        "page": Json::number(item.page.to_double(), repr=item.page.to_string()),
        "text": Json::string(item.text),
      }),
    )
  }
  let payload = Json::object({ "slides": Json::array(slides) })
    .stringify()
    .split("<")
    .join("\\u003c")
  "<script type=\"application/json\" class=\"office-pptx-notes\">" +
  payload +
  "</script>"
}

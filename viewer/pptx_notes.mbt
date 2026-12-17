///|
#derive(Eq)
pub(all) struct SlideNotes {
  page : Int32
  text : String
}

///|
pub extend SlideNotes with Eq::{equal, not_equal}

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
const MAX_PPTX_XML_DEPTH : Int32 = 128

///|
const MAX_PPTX_PACKAGE_BYTES : Int32 = 128 * 1024 * 1024

///|
const MAX_PPTX_ARCHIVE_ENTRIES : UInt64 = 8192UL

///|
const MAX_PPTX_DIRECTORY_BYTES : UInt64 = 16UL * 1024UL * 1024UL

///|
const MAX_PPTX_NOTES_ENTRY_BYTES : UInt64 = 8UL * 1024UL * 1024UL

///|
const MAX_PPTX_NOTES_TOTAL_BYTES : Int64 = 32L * 1024L * 1024L

///|
fn xml_descendants_local(
  root : @xml.XmlElement,
  local_name : String,
) -> Array[@xml.XmlElement] {
  let out : Array[@xml.XmlElement] = []
  fn walk(node : @xml.XmlElement, depth : Int32) {
    if depth >= MAX_PPTX_XML_DEPTH {
      return
    }
    for child in node.children {
      match child {
        @xml.XmlElement(elem) => {
          if xml_local_name(elem.name) == local_name {
            out.push(elem)
          }
          walk(elem, depth + 1)
        }
        @xml.XmlText(_) => ()
      }
    }
  }

  walk(root, 0)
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
  fn walk(node : @xml.XmlElement, depth : Int32) {
    if depth >= MAX_PPTX_XML_DEPTH {
      return
    }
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
            walk(elem, depth + 1)
          }
        }
        @xml.XmlText(_) => ()
      }
    }
  }

  walk(paragraph, 0)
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
priv struct PptxZipIndex {
  bytes : Bytes
  directory : @zip.Directory
  indices : Map[String, Int32]
  cache : Map[String, Bytes]
  mut total_decoded : Int64
}

///|
fn normalize_zip_part_key(part_name : String) -> String {
  let trimmed = match part_name.strip_prefix("/") {
    Some(rest) => rest.to_owned()
    None => part_name
  }
  trimmed.to_lower()
}

///|
fn slice_zip_range(bytes : Bytes, range : @zip.ReadRange) -> BytesView? {
  let length = range.length()
  let offset_u64 = range.offset()
  let total_u64 = bytes.length().to_uint64()
  if length < 0 || offset_u64 > total_u64 {
    return None
  }
  let end_u64 = offset_u64 + length.to_uint64()
  if end_u64 < offset_u64 || end_u64 > total_u64 {
    return None
  }
  let offset = offset_u64.to_int()
  Some(bytes[offset:offset + length])
}

///|
/// Open only the ZIP central directory so notes extraction never inflates
/// unrelated media, slides, or embedded fonts.
fn open_pptx_zip_index(bytes : Bytes) -> PptxZipIndex? {
  if bytes.length() > MAX_PPTX_PACKAGE_BYTES {
    return None
  }
  let reader = @zip.DirectoryReader(
    bytes.length().to_uint64(),
    limits=@zip.DirectoryLimits(
      max_directory_bytes=MAX_PPTX_DIRECTORY_BYTES,
      max_entries=MAX_PPTX_ARCHIVE_ENTRIES,
    ),
  )
  let directory = try {
    for input = (b"" : BytesView) {
      match reader.advance(input) {
        NeedRead(range) =>
          match slice_zip_range(bytes, range) {
            Some(chunk) => continue chunk
            None => return None
          }
        Done(directory) => break directory
      }
    }
  } catch {
    _ => return None
  }
  let indices : Map[String, Int32] = Map([])
  for index, entry in directory.entries() {
    if !entry.is_directory() {
      indices[normalize_zip_part_key(entry.name())] = index
    }
  }
  Some({ bytes, directory, indices, cache: Map([]), total_decoded: 0L, })
}

///|
fn PptxZipIndex::read_part(
  self : PptxZipIndex,
  part_name : String,
) -> BytesView? {
  let key = normalize_zip_part_key(part_name)
  if self.cache.get(key) is Some(cached) {
    return Some(cached[:])
  }
  guard self.indices.get(key) is Some(entry_index) else { return None }
  let remaining = MAX_PPTX_NOTES_TOTAL_BYTES - self.total_decoded
  if remaining <= 0L {
    return None
  }
  let remaining_u64 = remaining.reinterpret_as_uint64()
  let entry_limit = if remaining_u64 < MAX_PPTX_NOTES_ENTRY_BYTES {
    remaining_u64
  } else {
    MAX_PPTX_NOTES_ENTRY_BYTES
  }
  let entry = self.directory.entries()[entry_index]
  if entry.uncompressed_size() > entry_limit {
    return None
  }
  let reader = self.directory.open_entry(
    entry_index,
    limits=@zip.EntryReadLimits(max_output_bytes=entry_limit),
  ) catch {
    _ => return None
  }
  let storage = FixedArray::make(8192, b'\x00')
  let output = storage.mut_view(start=0, end=8192)
  let decoded : Array[Byte] = []
  let ok = try {
    for input = (b"" : BytesView) {
      let status = reader.step(input, output)
      let produced = reader.last_produced()
      if produced > 0 {
        let next_total = self.total_decoded + produced.to_int64()
        if next_total > MAX_PPTX_NOTES_TOTAL_BYTES {
          break false
        }
        self.total_decoded = next_total
        for i in 0..<produced {
          decoded.push(output[i])
        }
      }
      match status {
        NeedRead(range) =>
          match slice_zip_range(self.bytes, range) {
            Some(chunk) => continue chunk
            None => break false
          }
        NeedMoreOutput => continue b""
        Done => break true
      }
    }
  } catch {
    _ => false
  }
  if !ok {
    return None
  }
  let result = Bytes::from_array(decoded)
  self.cache[key] = result
  Some(result[:])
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
  archive : PptxZipIndex,
  slide_part : String,
) -> String? {
  let normalized = match slide_part.strip_prefix("/") {
    Some(rest) => rest.to_owned()
    None => slide_part
  }
  let rels_part = @opc.relationships_part_name_for_source(normalized)
  guard archive.read_part(rels_part) is Some(rels_bytes) else { return None }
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
fn extract_pptx_notes_from_index(
  archive : PptxZipIndex,
  slide_parts : Array[String],
) -> Array[SlideNotes] {
  let notes : Array[SlideNotes] = []
  for index, slide_part in slide_parts {
    guard resolve_notes_part_for_slide(archive, slide_part) is Some(notes_part) else {
      continue
    }
    guard archive.read_part(notes_part) is Some(notes_bytes) else { continue }
    let text = parse_notes_slide_xml(decode_utf8_lossy(notes_bytes))
    if !text.is_empty() {
      notes.push({ page: index + 1, text, })
    }
  }
  notes
}

///|
fn extract_pptx_notes_from_parts(
  bytes : Bytes,
  slide_parts : Array[String],
) -> Array[SlideNotes] {
  guard open_pptx_zip_index(bytes) is Some(archive) else { return [] }
  extract_pptx_notes_from_index(archive, slide_parts)
}

///|
fn pptx_slide_parts_from_archive(archive : PptxZipIndex) -> Array[String] {
  guard archive.read_part("ppt/presentation.xml") is Some(pres_bytes) &&
    archive.read_part("ppt/_rels/presentation.xml.rels") is Some(rels_bytes) else {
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
  guard open_pptx_zip_index(bytes) is Some(archive) else { return [] }
  let parts = pptx_slide_parts_from_archive(archive)
  extract_pptx_notes_from_index(archive, parts)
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

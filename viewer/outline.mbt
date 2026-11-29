///|
#derive(Eq, Debug)
pub(all) struct WordOutlineEntry {
  title : String
  level : Int32
  selector : String
  path : String
}

///|
pub extend WordOutlineEntry with Eq::{equal, not_equal}

///|
pub extend WordOutlineEntry with Debug::{to_repr}

///|
fn parse_heading_level_label(raw : String) -> Int32? {
  let lower = raw.trim().to_owned().to_lower()
  if lower == "title" || lower == "标题" {
    return Some(1)
  }
  for prefix in ["heading ", "heading", "标题 ", "标题"] {
    if lower.strip_prefix(prefix) is Some(rest) {
      let digits = rest.trim()
      if digits.length() == 1 {
        let level = @string.parse_int(digits) catch { _ => return None }
        if level >= 1 && level <= 6 {
          return Some(level)
        }
      }
    }
  }
  None
}

///|
fn word_heading_level(properties : @document.ParagraphProperties) -> Int32? {
  match properties.style_name.bind(parse_heading_level_label) {
    Some(level) => Some(level)
    None => properties.style_id.bind(parse_heading_level_label)
  }
}

///|
fn normalize_outline_title(raw : String) -> String {
  let out = StringBuilder()
  let mut space = false
  for ch in raw.trim().to_owned() {
    if ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n' {
      space = true
    } else {
      if space {
        out.write_char(' ')
      }
      out.write_char(ch)
      space = false
    }
  }
  out.to_string()
}

///|
fn word_outline_entries(
  annotated : @reader.DocxAnnotatedResult,
) -> Array[WordOutlineEntry] {
  let document = annotated.result().document
  let anchor_index = Some(
    @reader.docx_paragraph_anchor_index(
      annotated,
      annotated.main_story_source(),
    ),
  ) catch {
    _ => None
  }
  let entries : Array[WordOutlineEntry] = []
  for pair in direct_body_paragraphs(document) {
    let (paragraph, ordinal) = pair
    guard paragraph is @document.DocumentElement::Paragraph(properties~, ..) &&
      word_heading_level(properties) is Some(level) else {
      continue
    }
    let title = normalize_outline_title(paragraph.to_raw_text())
    if title.is_empty() {
      continue
    }
    let path = "p[\{ordinal}]"
    let anchor = anchor_index.bind(index => index.anchor_at(path))
    let (selector, _, _) = source_selector(path, anchor)
    entries.push({ title, level, selector, path, })
  }
  entries
}

///|
fn word_outline_script(entries : Array[WordOutlineEntry]) -> String {
  let items : Array[Json] = []
  for entry in entries {
    items.push(
      Json::object({
        "title": Json::string(entry.title),
        "level": Json::number(
          entry.level.to_double(),
          repr=entry.level.to_string(),
        ),
        "selector": Json::string(entry.selector),
        "path": Json::string(entry.path),
      }),
    )
  }
  let payload = Json::object({ "items": Json::array(items) })
    .stringify()
    .split("<")
    .join("\\u003c")
  "<script type=\"application/json\" class=\"office-outline-metadata\">" +
  payload +
  "</script>"
}

///|
/// Extract document headings (Title and Heading 1-6) with canonical body
/// paragraph selectors from a DOCX package.
pub fn extract_word_outline(bytes : Bytes) -> Array[WordOutlineEntry] {
  let annotated = @docx2html.read_docx_annotated(bytes) catch { _ => return [] }
  word_outline_entries(annotated)
}

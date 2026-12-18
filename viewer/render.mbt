///|
#derive(Eq)
pub(all) enum DocumentKind {
  Word
  Excel
  PowerPoint
  Pdf
}

///|
pub extend DocumentKind with Eq::{equal, not_equal}

///|
/// The renderer output consumed by both the standalone shell and OpenSeek.
/// `file` is owned by the host. The standalone demo uses a mock path; an
/// embedded host should pass the real path used by `office.mbt`.
#derive(Eq)
pub(all) struct RenderedDocument {
  kind : DocumentKind
  name : String
  file : String
  surface_html : String
  item_count : Int32
  warning : String
  annotations : Json
}

///|
pub extend RenderedDocument with Eq::{equal, not_equal}

///|
pub fn document_kind(name : String) -> DocumentKind? {
  let lower = name.to_lower()
  if lower.has_suffix(".docx") {
    Some(Word)
  } else if lower.has_suffix(".xlsx") {
    Some(Excel)
  } else if lower.has_suffix(".pptx") {
    Some(PowerPoint)
  } else if lower.has_suffix(".pdf") {
    Some(Pdf)
  } else {
    None
  }
}

///|
/// Extract the body while preserving the renderer's generated style block.
/// `xlsx2html` returns a complete HTML document; a host surface only needs its
/// body fragment because the host owns the page shell and stylesheet.
fn extract_html_body(document : String) -> String {
  let style = match (document.find("<style>"), document.find("</style>")) {
    (Some(start), Some(end)) => document[start:end + 8].to_owned()
    _ => ""
  }
  match (document.find("<body>"), document.find("</body>")) {
    (Some(start), Some(end)) => style + document[start + 6:end].to_owned()
    _ => style + document
  }
}

///|
/// Keep formulas alongside the rendered result so the browser formula bar can
/// show the source expression without changing the HTML emitted by
/// `mbtexcel/xlsx2html`.
fn excel_freeze_metadata(workbook : @xlsx.Workbook) -> String raise {
  let sheets : Map[String, Json] = Map([])
  for name in workbook.get_sheet_list() {
    let panes = workbook.get_panes(name)
    sheets[name] = Json::object({
      "rows": json_number(
        if panes.freeze && panes.y_split > 0 {
          panes.y_split
        } else {
          0
        },
      ),
      "columns": json_number(
        if panes.freeze && panes.x_split > 0 {
          panes.x_split
        } else {
          0
        },
      ),
    })
  }
  Json::object({ "sheets": Json::object(sheets) })
  .stringify()
  .split("<")
  .join("\\u003c")
}

///|
fn excel_formula_metadata(
  workbook : @xlsx.Workbook,
  max_rows : Int32,
  max_cols : Int32,
) -> String raise {
  let sheets : Array[(String, Json)] = []
  for name in workbook.get_sheet_list() {
    let formulas : Map[String, Json] = Map([])
    match workbook.sheet(name) {
      Some(worksheet) => {
        let max_row = if worksheet.max_row() > max_rows {
          max_rows
        } else {
          worksheet.max_row()
        }
        let max_col = if worksheet.max_col() > max_cols {
          max_cols
        } else {
          worksheet.max_col()
        }
        if max_row > 0 && max_col > 0 {
          for row in 1..<=max_row {
            for col in 1..<=max_col {
              let cell = @mbtexcel.coordinates_to_cell_name(col, row)
              match workbook.get_cell_formula(name, cell) {
                Some(formula) => formulas[cell] = Json::string(formula)
                None => ()
              }
            }
          }
        }
      }
      None => ()
    }
    if formulas.length() > 0 {
      sheets.push((name, Json::object(formulas)))
    }
  }
  // A formula is workbook input. Escaping `<` keeps a hostile `</script>`
  // sequence inside the JSON data block instead of ending the script element.
  Json::object({ "sheets": Json::object(Map(sheets)) })
  .stringify()
  .split("<")
  .join("\\u003c")
}

///|
fn is_formula_ident_char(ch : Char) -> Bool {
  (ch >= 'A' && ch <= 'Z') ||
  (ch >= 'a' && ch <= 'z') ||
  (ch >= '0' && ch <= '9') ||
  ch == '_' ||
  ch == '.' ||
  ch == '\\' ||
  ch.to_int() >= 0x80
}

///|
fn formula_might_spill(formula : String, defined_names : Set[String]) -> Bool {
  if formula.is_empty() {
    return false
  }
  let upper = formula.to_upper()
  if upper.contains("{") || upper.contains("#") {
    return true
  }
  for
    name in [
      "TRANSPOSE(", "MUNIT(", "SEQUENCE(", "RANDARRAY(", "MINVERSE(", "MMULT(", "TREND(",
      "GROWTH(", "XLOOKUP(", "TEXTSPLIT(", "FREQUENCY(", "MODE.MULT(", "ANCHORARRAY(",
      "INDIRECT(", "SORT(", "SORTBY(", "UNIQUE(", "FILTER(", "TAKE(", "DROP(", "CHOOSECOLS(",
      "CHOOSEROWS(", "HSTACK(", "VSTACK(", "EXPAND(", "WRAPROWS(", "WRAPCOLS(", "TOCOL(",
      "TOROW(",
    ] {
    if upper.contains(name) {
      return true
    }
  }
  // A range operator `:` outside any function call (e.g. `A1:A3*2`) or a
  // defined name whose target is a multi-cell range/expression can also spill.
  let check_defined = !defined_names.is_empty()
  let mut func_depth = 0
  let mut in_string = false
  let mut prev_ident = false
  let mut token = StringBuilder()
  let paren_is_func : Array[Bool] = []
  for ch in upper {
    if ch == '"' {
      if check_defined && prev_ident {
        if defined_names.contains(token.to_string()) {
          return true
        }
        token = StringBuilder()
      }
      in_string = !in_string
      prev_ident = false
      continue
    }
    if in_string {
      continue
    }
    if is_formula_ident_char(ch) {
      if check_defined {
        token.write_char(ch)
      }
      prev_ident = true
      continue
    }
    if check_defined && prev_ident {
      if defined_names.contains(token.to_string()) {
        return true
      }
      token = StringBuilder()
    }
    if ch == '(' {
      paren_is_func.push(prev_ident)
      if prev_ident {
        func_depth += 1
      }
      prev_ident = false
    } else if ch == ')' {
      if paren_is_func.pop() is Some(true) && func_depth > 0 {
        func_depth -= 1
      }
      prev_ident = false
    } else if ch == ':' && func_depth == 0 {
      return true
    } else {
      prev_ident = false
    }
  }
  if check_defined && prev_ident && defined_names.contains(token.to_string()) {
    return true
  }
  false
}

///|
/// Materialize evaluated formula results into typed workbook cells for the
/// preview so number formats and charts receive typed numbers while text
/// formulas (`TEXT(...)`, `LEFT(...)`) stay typed strings (preserving leading
/// zeros and >15-digit IDs). Array/data-table formulas and dynamic-array spill
/// anchors are preserved untouched so spilled cells keep their formula source,
/// and cells with authoritative Excel cached values are never overwritten with
/// evaluator errors (such as `#NAME?` for unsupported functions).
/// Evaluation runs across the entire workbook before any in-place mutation so
/// shared-formula followers never lose their master before evaluating.
fn normalize_formula_values_for_preview(
  workbook : @xlsx.Workbook,
) -> Unit raise {
  let defined_names : Set[String] = Set([])
  for dn in workbook.defined_names() {
    if !dn.name.is_empty() {
      defined_names.insert(dn.name.to_upper())
    }
  }
  let updates : Array[(String, String, @xlsx.CellValue, Bool, UInt32?)] = []
  let kept_shared_masters : Map[(String, UInt32), Bool] = Map([])
  for name in workbook.get_sheet_list() {
    match workbook.sheet(name) {
      Some(worksheet) => {
        let present_cells : Set[(Int32, Int32)] = Set([])
        for cell in worksheet.cells {
          present_cells.insert((cell.row, cell.col))
        }
        for cell in worksheet.cells {
          guard cell.formula is Some(formula) else { continue }
          if cell.formula_type is Some(@xlsx.Array | @xlsx.DataTable) {
            continue
          }
          let is_shared = cell.formula_type is Some(@xlsx.Shared)
          if !is_shared && cell.formula_ref is Some(_) {
            continue
          }
          if !is_shared && formula_might_spill(formula, defined_names) {
            let spills_down = !present_cells.contains((cell.row + 1, cell.col)) &&
              (workbook.calc_cell_typed_rc(name, cell.row + 1, cell.col) catch {
                _ => None
              })
              is Some(_)
            let spills_right = !spills_down &&
              !present_cells.contains((cell.row, cell.col + 1)) &&
              (workbook.calc_cell_typed_rc(name, cell.row, cell.col + 1) catch {
                _ => None
              })
              is Some(_)
            if spills_down || spills_right {
              continue
            }
          }
          let is_shared_master = is_shared && formula != ""
          let evaluated = workbook.calc_cell_typed(name, cell.reference) catch {
            _ => None
          }
          match evaluated {
            Some(@xlsx.Numeric(number)) if number.is_nan() || number.is_inf() =>
              if is_shared && cell.formula_shared_index is Some(si) {
                kept_shared_masters[(name, si)] = true
              }
            Some(@xlsx.Error(_)) if cell.formula_value_present =>
              if is_shared && cell.formula_shared_index is Some(si) {
                kept_shared_masters[(name, si)] = true
              }
            Some(
              @xlsx.Numeric(_)
              | @xlsx.String(_)
              | @xlsx.Bool(_)
              | @xlsx.Error(_) as value,
            ) =>
              updates.push(
                (
                  name,
                  cell.reference,
                  value,
                  is_shared_master,
                  cell.formula_shared_index,
                ),
              )
            None =>
              if is_shared && cell.formula_shared_index is Some(si) {
                kept_shared_masters[(name, si)] = true
              }
          }
        }
      }
      None => ()
    }
  }
  for update in updates {
    let (name, reference, value, is_shared_master, shared_index) = update
    if is_shared_master &&
      shared_index is Some(si) &&
      kept_shared_masters.contains((name, si)) {
      continue
    }
    if workbook.sheet(name) is Some(worksheet) {
      worksheet.set_cell_value(reference, value)
    }
  }
}

///|
/// Convert the OOXML EMU size used by drawing anchors into CSS pixels. Excel
/// uses 9,525 EMU per CSS pixel for worksheet drawings.
fn emu_to_px(value : Int32) -> Int32 {
  if value <= 0 {
    1
  } else {
    let pixels = value.to_double() / 9525.0
    let rounded = (pixels + 0.5).to_int()
    if rounded < 1 {
      1
    } else {
      rounded
    }
  }
}

///|
fn excel_json_int(value : Int32) -> Json {
  Json::number(value.to_double(), repr=value.to_string())
}

///|
/// Describe sheet drawings for the browser-side anchor layout. The object
/// order follows xlsx2html's output: pictures first, then charts.
fn excel_object_metadata(workbook : @xlsx.Workbook) -> String raise {
  let sheets : Array[(String, Json)] = []
  for name in workbook.get_sheet_list() {
    let objects : Array[Json] = []
    match workbook.sheet(name) {
      Some(worksheet) => {
        for cell in workbook.get_picture_cells(name) {
          for image in workbook.get_pictures(name, cell) {
            objects.push(
              Json::object({
                "kind": Json::string("image"),
                "anchor": Json::string(cell),
                "offset_x": excel_json_int(image.offset_x),
                "offset_y": excel_json_int(image.offset_y),
                "width_emu": excel_json_int(image.width_emu),
                "height_emu": excel_json_int(image.height_emu),
                "width_px": excel_json_int(emu_to_px(image.width_emu)),
                "height_px": excel_json_int(emu_to_px(image.height_emu)),
              }),
            )
          }
        }
        for chart in worksheet.charts() {
          objects.push(
            Json::object({
              "kind": Json::string("chart"),
              "anchor": Json::string(chart.reference),
              "offset_x": excel_json_int(chart.offset_x),
              "offset_y": excel_json_int(chart.offset_y),
              "width_emu": excel_json_int(chart.width_emu),
              "height_emu": excel_json_int(chart.height_emu),
              "width_px": excel_json_int(emu_to_px(chart.width_emu)),
              "height_px": excel_json_int(emu_to_px(chart.height_emu)),
            }),
          )
        }
      }
      None => ()
    }
    if objects.length() > 0 {
      sheets.push((name, Json::array(objects)))
    }
  }
  Json::object({ "sheets": Json::object(Map(sheets)) })
  .stringify()
  .split("<")
  .join("\\u003c")
}

///|
/// Replace one upstream unsupported-chart placeholder inside the owning
/// worksheet section. Scoping to `<section data-sheet="...">` prevents a chart
/// on a later sheet from overwriting an identically anchored placeholder on an
/// earlier sheet.
fn replace_chart_placeholder(
  document : String,
  sheet_name : String,
  anchor : String,
  replacement : String,
) -> String {
  let section_marker = "<section data-sheet=\"" +
    @xlsx2html.escape_html_attribute(sheet_name) +
    "\""
  guard document.find(section_marker) is Some(section_start) else {
    return document
  }
  let attrs_start = section_start + section_marker.length()
  guard document[attrs_start:].find(">") is Some(tag_end) else {
    return document
  }
  let body_start = attrs_start + tag_end + 1
  guard document[body_start:].find("</section>") is Some(section_len) else {
    return document
  }
  let section_body = document[body_start:body_start + section_len]
  let marker = "<figure class=\"chart-placeholder\" data-anchor=\"" +
    @xlsx2html.escape_html_attribute(anchor) +
    "\">"
  match section_body.find(marker) {
    Some(relative_start) => {
      let start = body_start + relative_start
      match section_body[relative_start:].find("</figure>") {
        Some(end_offset) => {
          let end = start + end_offset + "</figure>".length()
          document[0:start].to_owned() + replacement + document[end:].to_owned()
        }
        None => document
      }
    }
    None => document
  }
}

///|
fn render_excel_document(
  workbook : @xlsx.Workbook,
  title : String,
  max_rows : Int32,
  max_cols : Int32,
) -> String raise {
  let mut rendered = @xlsx2html.render_workbook(
    workbook,
    title~,
    max_rows~,
    max_cols~,
    include_images=true,
    calc=true,
  )
  for worksheet in workbook.sheets() {
    let sheet_name = worksheet.name()
    for chart in worksheet.charts() {
      let kinds = @inspect.chart_kinds(chart.xml)
      // xlsx2html already draws single bar/line/pie charts. Composite plots
      // and area plots need the viewer renderer so they are not left as a
      // labeled placeholder.
      if kinds.length() > 1 || kinds.contains("areaChart") {
        match viewer_chart_figure(workbook, chart.xml, chart.reference) {
          Some(figure) =>
            rendered = replace_chart_placeholder(
              rendered,
              sheet_name,
              chart.reference,
              figure,
            )
          None => ()
        }
      }
    }
  }
  rendered
}

///|
/// Keep page boundaries as DOM elements so native browser text selection can
/// report the physical page containing each selected fragment.
fn word_surface(pages : Array[String]) -> String {
  let output = StringBuilder()
  output.write_string("<div class=\"word-pages\">")
  for index, page in pages {
    output.write_string(
      "<article class=\"word-page\" data-page=\"\{index + 1}\">",
    )
    output.write_string(page)
    output.write_string("</article>")
  }
  output.write_string("</div>")
  output.to_string()
}

///|
fn bytes_contains_pattern(haystack : Bytes, needle : Bytes) -> Bool {
  let hlen = haystack.length()
  let nlen = needle.length()
  if nlen == 0 || hlen < nlen {
    return false
  }
  let first = needle[0]
  let limit = hlen - nlen
  for i in 0..<=limit {
    if haystack[i] != first {
      continue
    }
    let mut matched = true
    for j in 1..<nlen {
      if haystack[i + j] != needle[j] {
        matched = false
        break
      }
    }
    if matched {
      return true
    }
  }
  false
}

///|
/// Detect password-protected OOXML packages wrapped in an OLE2/CFBF container
/// (`EncryptionInfo` / `EncryptedPackage` UTF-16LE directory entries).
fn is_encrypted_ooxml(bytes : Bytes) -> Bool {
  if bytes.length() < 8 {
    return false
  }
  let is_cfbf = bytes[0] == b'\xD0' &&
    bytes[1] == b'\xCF' &&
    bytes[2] == b'\x11' &&
    bytes[3] == b'\xE0' &&
    bytes[4] == b'\xA1' &&
    bytes[5] == b'\xB1' &&
    bytes[6] == b'\x1A' &&
    bytes[7] == b'\xE1'
  if !is_cfbf {
    return false
  }
  // UTF-16LE "EncryptedPackage" and "EncryptionInfo"
  let encrypted_package = b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e\x00"
  let encryption_info = b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00i\x00o\x00n\x00I\x00n\x00f\x00o\x00"
  bytes_contains_pattern(bytes, encrypted_package) ||
  bytes_contains_pattern(bytes, encryption_info)
}

///|
/// Hoist embedded `@font-face` `<style>` blocks out of individual PPTX slide
/// SVGs so each embedded font payload is emitted only once per deck rather
/// than repeated on every slide and cloned into every thumbnail.
fn extract_pptx_font_face_styles(
  svg : String,
  seen : Map[String, Bool],
  collected : Array[String],
) -> String {
  let output = StringBuilder()
  let mut cursor = 0
  let mut stripped = false
  while cursor < svg.length() {
    let tail = svg[cursor:]
    match tail.find("<style>") {
      None => {
        if !stripped {
          return svg
        }
        output.write_view(tail)
        cursor = svg.length()
      }
      Some(rel_open) => {
        let open_pos = cursor + rel_open
        let content_start = open_pos + 7
        match svg[content_start:].find("</style>") {
          None => {
            if !stripped {
              return svg
            }
            output.write_view(tail)
            cursor = svg.length()
          }
          Some(rel_close) => {
            let close_pos = content_start + rel_close
            let after_close = close_pos + 8
            let inner = svg[content_start:close_pos].trim().to_owned()
            if inner.has_prefix("@font-face{") &&
              !inner.contains("<") &&
              !inner.to_lower().contains("</style") {
              stripped = true
              output.write_view(svg[cursor:open_pos])
              if !seen.contains(inner) {
                seen[inner] = true
                collected.push(inner)
              }
              cursor = if after_close < svg.length() && svg[after_close] == '\n' {
                after_close + 1
              } else {
                after_close
              }
            } else {
              output.write_view(svg[cursor:after_close])
              cursor = after_close
            }
          }
        }
      }
    }
  }
  output.to_string()
}

///|
/// Render one Office package with the same layout engines used by the
/// standalone demo. This function has no browser or OpenSeek state, so an
/// embedded JS frontend can call it after its native host supplies bytes.
pub fn render_document(
  name : String,
  file : String,
  bytes : Bytes,
  max_rows~ : Int32 = 1000,
  max_cols~ : Int32 = 256,
  fonts? : @fonts.FontRegistry,
  font_fallbacks~ : Map[String, Array[String]] = {},
) -> Result[RenderedDocument, String] {
  if max_rows < 1 || max_cols < 1 {
    return Err("Initial preview bounds must be positive.")
  }
  let kind = match document_kind(name) {
    Some(kind) => kind
    None =>
      return Err("Only .docx, .xlsx, .pptx, and .pdf files are supported.")
  }
  if kind != Pdf && is_encrypted_ooxml(bytes) {
    return Err(
      "EncryptedDocument: This document is password-protected and cannot be previewed.",
    )
  }
  try {
    match kind {
      Word => {
        let document = @docx.read_docx(bytes)
        let model = @paginate.paginate(
          document.blocks,
          section=document.section,
          furniture=document.furniture,
        )
        let rendered_pages = @svg.render_pages(model)
        let annotated = Some(@docx2html.read_docx_annotated(bytes)) catch {
          _ => None
        }
        let annotations = match annotated {
          Some(value) => word_annotations(name, file, value)
          None =>
            annotation_envelope(
              name,
              file,
              "docx",
              [],
              Json::object({ "completeness": Json::string("unavailable") }),
              [
                "The annotated Word reader failed. Comments are unavailable; this is not evidence that the document has no comments.",
              ],
            )
        }
        let index = match annotated {
          Some(value) => build_word_source_index_annotated(value)
          None => None
        }
        let annotations = bind_annotation_snapshot(annotations, bytes)
        let pages = match index {
          Some(index) => {
            let furniture = document.furniture
            // Running headers and footers are appended after body items.
            // Source paragraph matching must only consume the body model.
            let body_model = if furniture.header.is_empty() &&
              furniture.footer.is_empty() &&
              furniture.first_header.is_empty() &&
              furniture.first_footer.is_empty() &&
              furniture.even_header.is_empty() &&
              furniture.even_footer.is_empty() {
              model
            } else {
              @paginate.paginate(document.blocks, section=document.section)
            }
            decorate_word_pages(rendered_pages, body_model, index)
          }
          None => rendered_pages
        }
        let outline_entries = match annotated {
          Some(value) => word_outline_entries(value)
          None => []
        }
        Ok({
          kind,
          name,
          file,
          surface_html: render_warning_html(document.unsupported) +
          word_surface(pages) +
          annotations_script(annotations) +
          word_outline_script(outline_entries),
          annotations,
          item_count: pages.length(),
          warning: preview_limitation_warning(document.unsupported),
        })
      }
      Excel => {
        let workbook = @mbtexcel.read(bytes.exact_view())
        let lazy_grid = needs_virtual_excel(workbook, max_rows, max_cols)
        let annotations = bind_annotation_snapshot(
          excel_annotations(
            name,
            file,
            workbook,
            max_rows=if lazy_grid { 1048576 } else { max_rows },
            max_cols=if lazy_grid { 16384 } else { max_cols },
          ),
          bytes,
        )
        let model = if lazy_grid {
          virtual_excel_model(workbook)
        } else {
          Json::null()
        }
        let formula_metadata = if lazy_grid {
          "{}"
        } else {
          excel_formula_metadata(workbook, max_rows, max_cols)
        }
        let freeze_metadata = excel_freeze_metadata(workbook)
        let object_metadata = excel_object_metadata(workbook)
        if !lazy_grid {
          normalize_formula_values_for_preview(workbook)
        }
        let rendered = render_excel_document(
          workbook,
          name,
          if lazy_grid {
            1
          } else {
            max_rows
          },
          if lazy_grid {
            1
          } else {
            max_cols
          },
        )
        Ok({
          kind,
          name,
          file,
          surface_html: "<div class=\"sheet-document\">" +
          (if lazy_grid {
            virtual_excel_shell(rendered, model)
          } else {
            extract_html_body(rendered)
          }) +
          "<script type=\"application/json\" class=\"office-formula-metadata\">" +
          formula_metadata +
          "</script>" +
          "<script type=\"application/json\" class=\"office-freeze-metadata\">" +
          freeze_metadata +
          "</script>" +
          "<script type=\"application/json\" class=\"office-object-metadata\">" +
          object_metadata +
          "</script>" +
          annotations_script(annotations) +
          "</div>",
          annotations,
          item_count: workbook.get_sheet_list().length(),
          warning: "Excel cells are read-only. Formula results are normalized in the rendering copy when office.mbt can evaluate them; drawing anchors retain their source cell, offsets, and dimensions for browser layout. Cell addresses are derived from the rendered table coordinates and use the canonical office.xlsx selector shape.",
        })
      }
      PowerPoint => {
        let layout = @pptx.layout_presentation(
          bytes,
          fonts?,
          font_fallbacks~,
          allow_bundled_fallbacks=true,
          skip_unsupported=true,
        )
        let limitations = layout.unsupported.map(finding => finding.to_string())
        let annotations = bind_annotation_snapshot(
          annotation_envelope(
            name,
            file,
            "pptx",
            [],
            Json::object({ "completeness": Json::string("unavailable") }),
            ["PowerPoint comments are not projected."],
          ),
          bytes,
        )
        let substitutions = if layout.font_substitutions.is_empty() {
          ""
        } else {
          "Font substitutions: " + layout.font_substitutions.join("; ")
        }
        let output = StringBuilder()
        output.write_string(render_warning_html(limitations))
        if !substitutions.is_empty() {
          output.write_string(
            "<details class=\"office-font-substitutions\" style=\"margin:0 0 12px;padding:8px 12px;border:1px solid var(--office-warning-border,#e6c577);background:var(--office-warning-bg,#fff9ed);color:var(--office-warning-fg,#6e4c17);border-radius:6px;font:12px/1.5 system-ui,sans-serif;overflow-wrap:anywhere\"><summary style=\"cursor:pointer;font-weight:600\">Font substitutions (\{layout.font_substitutions.length()})</summary><div style=\"margin-top:6px\">",
          )
          output.write_string(@xlsx2html.escape_html(substitutions))
          output.write_string("</div></details>")
        }
        output.write_string("<div class=\"word-pages pptx-pages\">")
        let seen_fonts : Map[String, Bool] = Map([])
        let font_rules : Array[String] = []
        let slide_svgs : Array[String] = []
        for index in 0..<layout.slide_parts.length() {
          let raw_svg = @svg.render_page(
            layout.model,
            index,
            fonts=layout.fonts,
          )
          slide_svgs.push(
            extract_pptx_font_face_styles(raw_svg, seen_fonts, font_rules),
          )
        }
        if !font_rules.is_empty() {
          // Keep the hoisted `<style>` inside an inert `<svg>` so HTML5 parses
          // it in foreign-content DATA state (matching `@svg.render_page`) and
          // decodes XML entities such as `&amp;` in embedded font family names.
          output.write_string(
            "<svg class=\"office-pptx-fonts\" aria-hidden=\"true\" width=\"0\" height=\"0\" style=\"position:absolute;width:0;height:0;overflow:hidden\"><style>",
          )
          output.write_string(font_rules.join("\n"))
          output.write_string("</style></svg>")
        }
        for index, part in layout.slide_parts {
          output.write_string(
            "<article class=\"word-page pptx-slide\" data-page=\"\{index + 1}\" data-slide-part=\"",
          )
          output.write_string(@xlsx2html.escape_html_attribute(part))
          output.write_string("\">")
          output.write_string(slide_svgs[index])
          output.write_string("</article>")
        }
        output.write_string("</div>")
        let slide_notes = extract_pptx_notes_from_parts(
          bytes,
          layout.slide_parts,
        )
        output.write_string(pptx_notes_script(slide_notes))
        Ok({
          kind,
          name,
          file,
          surface_html: output.to_string(),
          item_count: layout.model.pages.length(),
          warning: [preview_limitation_warning(limitations), substitutions]
          .filter(part => !part.is_empty())
          .join(". "),
          annotations,
        })
      }
      Pdf =>
        Err(
          "PDF rendering is asynchronous; mount pdf_surface_html() and use load_pdf_command().",
        )
    }
  } catch {
    error => {
      let message = error.to_string()
      let lower = message.to_lower()
      let is_encryption_error = lower.contains("encrypted") ||
        lower.contains("password-protected") ||
        lower.contains("password required") ||
        lower.contains("unsupported encryption") ||
        lower.contains("wrong password") ||
        lower.contains("incorrect password")
      if !message.has_prefix("EncryptedDocument:") && is_encryption_error {
        Err("EncryptedDocument: " + message)
      } else {
        Err(message)
      }
    }
  }
}

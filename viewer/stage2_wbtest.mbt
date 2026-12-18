///|
test "virtual Excel resolves theme and indexed colors using workbook context" {
  let workbook = @mbtexcel.new_workbook()
  ignore(workbook.add_sheet("ThemeSheet"))
  let theme_style = workbook.new_style(
    @xlsx.Style::with_fill(@xlsx.Style::new(), @xlsx.Fill::solid_theme(4)),
  )
  let indexed_style = workbook.new_style(
    @xlsx.Style::with_fill(@xlsx.Style::new(), @xlsx.Fill::solid_indexed(10)),
  )
  workbook.set_cell_str("ThemeSheet", "A1", "Theme")
  workbook.set_cell_style("ThemeSheet", "A1", theme_style)
  workbook.set_cell_str("ThemeSheet", "B1200", "Indexed")
  workbook.set_cell_style("ThemeSheet", "B1200", indexed_style)
  let bytes = @mbtexcel.write(workbook)
  match render_document("theme.xlsx", "/theme.xlsx", bytes) {
    Ok(rendered) => {
      assert_true(rendered.surface_html.contains("office-virtual-table"))
      let model = fidelity_json_script(
        rendered.surface_html,
        "office-virtual-workbook",
      )
      let styles = annotation_test_field(model, "styles")
      let theme_css = match
        annotation_test_field(styles, theme_style.to_string()) {
        String(value) => value
        _ => ""
      }
      let indexed_css = match
        annotation_test_field(styles, indexed_style.to_string()) {
        String(value) => value
        _ => ""
      }
      assert_true(theme_css.contains("background-color:#"))
      assert_true(indexed_css.contains("background-color:#"))
    }
    Err(message) => fail(message)
  }
}

///|
test "formula preview normalization preserves text formulas with leading zeros and long IDs" {
  let workbook = @mbtexcel.new_workbook()
  ignore(workbook.add_sheet("Codes"))
  workbook.set_cell_int("Codes", "A1", 123)
  workbook.set_cell_formula("Codes", "A2", "TEXT(A1,\"00000\")")
  workbook.set_cell_formula("Codes", "A3", "LEFT(\"00123-ABC\",5)")
  workbook.set_cell_formula("Codes", "A4", "\"123456789012345678\"")
  workbook.set_cell_formula("Codes", "A5", "A1*2")
  let bytes = @mbtexcel.write(workbook)
  match render_document("codes.xlsx", "/codes.xlsx", bytes) {
    Ok(rendered) => {
      assert_true(rendered.surface_html.contains(">00123</td>"))
      assert_true(rendered.surface_html.contains(">123456789012345678</td>"))
      assert_true(rendered.surface_html.contains(">246</td>"))
    }
    Err(message) => fail(message)
  }
  match
    render_document("codes.xlsx", "/codes.xlsx", bytes, max_rows=2, max_cols=2) {
    Ok(rendered) => {
      let model = fidelity_json_script(
        rendered.surface_html,
        "office-virtual-workbook",
      )
      let sheet = annotation_test_field(
        annotation_test_field(model, "sheets"),
        "Codes",
      )
      let cells = json_array(Some(annotation_test_field(sheet, "cells")))
      assert_true(
        cells.any(cell => {
          cell is Array([Number(2, ..), Number(1, ..), String("00123"), ..])
        }),
      )
      assert_true(
        cells.any(cell => {
          cell is Array([Number(3, ..), Number(1, ..), String("00123"), ..])
        }),
      )
      assert_true(
        cells.any(cell => {
          cell
          is Array(
            [Number(4, ..), Number(1, ..), String("123456789012345678"), ..],
          )
        }),
      )
      assert_true(
        cells.any(cell => {
          cell is Array([Number(5, ..), Number(1, ..), String("246"), ..])
        }),
      )
    }
    Err(message) => fail(message)
  }
}

///|
test "chart placeholder replacement stays scoped to the owning worksheet section" {
  let html = "<section data-sheet=\"First\"><figure class=\"chart-placeholder\" data-anchor=\"A1\">first</figure></section>" +
    "<section data-sheet=\"Second\" data-freeze-rows=\"1\"><figure class=\"chart-placeholder\" data-anchor=\"A1\">second</figure></section>"
  let updated = replace_chart_placeholder(
    html, "Second", "A1", "<figure class=\"chart viewer-combo-chart\">combo</figure>",
  )
  assert_true(
    updated.contains(
      "<section data-sheet=\"First\"><figure class=\"chart-placeholder\" data-anchor=\"A1\">first</figure></section>",
    ),
  )
  assert_true(
    updated.contains(
      "<section data-sheet=\"Second\" data-freeze-rows=\"1\"><figure class=\"chart viewer-combo-chart\">combo</figure></section>",
    ),
  )
}

///|
test "chart range extraction caps full-column references and category series at 256 points" {
  guard viewer_range_cells("Sheet1!A1:A1048576") is Some((sheet, cells)) else {
    fail("expected bounded range cells")
  }
  assert_eq(sheet, "Sheet1")
  assert_eq(cells.length(), 256)
  assert_eq(cells[0], "A1")
  assert_eq(cells[255], "A256")
  guard viewer_range_cells("Sheet1!B2:Z500", limit=1) is Some((_, single)) else {
    fail("expected single range cell")
  }
  assert_eq(single, ["B2"])
  let workbook = @mbtexcel.new_workbook()
  ignore(workbook.add_sheet("Data"))
  for row in 1..<=300 {
    workbook.set_cell_str("Data", "A\{row}", "Cat-\{row}")
    workbook.set_cell_int("Data", "B\{row}", row)
  }
  let xml = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart><c:plotArea><c:areaChart><c:ser><c:cat><c:strRef><c:f>Data!$A$1:$A$300</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$1:$B$300</c:f></c:numRef></c:val></c:ser></c:areaChart></c:plotArea></c:chart></c:chartSpace>"
  let series = viewer_chart_series(workbook, xml)
  assert_eq(series.length(), 1)
  assert_eq(series[0].values.length(), 256)
  assert_eq(series[0].categories.length(), 256)
}

///|
test "encrypted OOXML documents return a recognizable EncryptedDocument error" {
  let secure_xlsx = @demos.demo_secure_bytes()
  match render_document("secret.xlsx", "/secret.xlsx", secure_xlsx) {
    Err(message) => assert_true(message.has_prefix("EncryptedDocument:"))
    Ok(_) => fail("encrypted workbook must not render without a password")
  }
  let synthetic_encrypted = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1" +
    b"\x00\x00\x00\x00" +
    b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e\x00"
  for name in ["locked.docx", "locked.pptx"] {
    match render_document(name, "/" + name, synthetic_encrypted) {
      Err(message) => assert_true(message.has_prefix("EncryptedDocument:"))
      Ok(_) => fail("encrypted OOXML must return EncryptedDocument error")
    }
  }
  let legacy_cfbf = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1\x00\x00\x00\x00WordDocument"
  assert_false(is_encrypted_ooxml(legacy_cfbf))
}

///|
test "PPTX embedded font-face rules are deduplicated once per deck while preserving other styles" {
  let seen : Map[String, Bool] = Map([])
  let collected : Array[String] = []
  let font_a = "@font-face{font-family:'DeckSans';font-weight:normal;font-style:normal;src:url(data:font/otf;base64,AAAA)}"
  let font_b = "@font-face{font-family:'DeckBold';font-weight:bold;font-style:normal;src:url(data:font/otf;base64,BBBB)}"
  let slide1 = "<svg><style>" +
    font_a +
    "</style>\n<style>.keep{fill:red}</style><text>Slide 1</text></svg>"
  let slide2 = "<svg><style>" +
    font_a +
    "</style>\n<style>" +
    font_b +
    "</style>\n<text>Slide 2</text></svg>"
  let slide3 = "<svg><style>" + font_b + "</style><text>Slide 3</text></svg>"
  let out1 = extract_pptx_font_face_styles(slide1, seen, collected)
  let out2 = extract_pptx_font_face_styles(slide2, seen, collected)
  let out3 = extract_pptx_font_face_styles(slide3, seen, collected)
  assert_eq(collected, [font_a, font_b])
  assert_false(out1.contains("@font-face"))
  assert_true(out1.contains("<style>.keep{fill:red}</style>"))
  assert_false(out2.contains("@font-face"))
  assert_false(out3.contains("@font-face"))
  assert_true(out3.contains("<text>Slide 3</text>"))
  // Defense-in-depth: a rule containing `<` or case-insensitive `</STYLE>`
  // must not be hoisted out of its SVG context.
  let seen_unsafe : Map[String, Bool] = Map([])
  let collected_unsafe : Array[String] = []
  let hostile = "<svg><style>@font-face{font-family:'x</STYLE><img src=x>'}</style></svg>"
  let untouched = extract_pptx_font_face_styles(
    hostile, seen_unsafe, collected_unsafe,
  )
  assert_eq(collected_unsafe, [])
  assert_eq(untouched, hostile)
}

///|
test "shared formula normalization preserves followers before updating master cells" {
  let workbook = @mbtexcel.new_workbook()
  ignore(workbook.add_sheet("Shared"))
  workbook.set_cell_int("Shared", "A1", 10)
  workbook.set_cell_int("Shared", "A2", 20)
  workbook.set_cell_int("Shared", "A3", 30)
  workbook.set_cell_formula_opts(
    "Shared",
    "B1",
    "A1*2",
    opts=@xlsx.FormulaOpts::shared("B1:B3"),
  )
  workbook.set_cell_formula("Shared", "C1", "SUM(B1:B3)")
  let bytes = @mbtexcel.write(workbook)
  match render_document("shared.xlsx", "/shared.xlsx", bytes) {
    Ok(rendered) => {
      assert_true(rendered.surface_html.contains(">20</td>"))
      assert_true(rendered.surface_html.contains(">40</td>"))
      assert_true(rendered.surface_html.contains(">60</td>"))
      assert_true(rendered.surface_html.contains(">120</td>"))
    }
    Err(message) => fail(message)
  }
}

///|
test "PPTX notes extraction reads only directory and notes XML without inflating unrelated media" {
  let archive = @zip.read_all(pptx_with_notes_fixture())
  // Insert an invalidly large media entry that exceeds the notes entry limit;
  // selective directory reading must skip it and still extract slide 1 notes.
  archive.insert(
    "ppt/media/unrelated.bin",
    Bytes::make(128 * 1024, b'\x41'),
    compression=Store,
  )
  let notes = extract_pptx_notes(@zip.write(archive))
  assert_true(
    notes ==
    [
      {
        page: 1,
        text: "Introduce the Q3 roadmap.\nHighlight retention gains.",
      },
    ],
  )
  // An oversized notes XML entry exceeding MAX_PPTX_NOTES_ENTRY_BYTES is
  // safely skipped rather than causing unbounded inflation.
  let bomb_archive = @zip.read_all(pptx_with_notes_fixture())
  let oversized_notes = "<p:notes xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>" +
    String::make(9 * 1024 * 1024, 'A') +
    "</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"
  ignore(
    bomb_archive.replace(
      "ppt/notesSlides/notesSlide1.xml",
      @utf8.encode(oversized_notes),
    ),
  )
  assert_true(extract_pptx_notes(@zip.write(bomb_archive)) == [])
}

///|
test "Word SVG text decoration uses zero-copy slicing accurately across fragments" {
  let svg = "<svg><text x=\"10\">Alpha</text><text x=\"20\">Beta 😀</text><text x=\"30\">Gamma</text></svg>"
  let source : WordVisualSource = {
    path: "p[1]",
    selector: "/docx/body/p[1]",
    part: "word/document.xml",
    stability: "snapshot-relative",
    para_id: None,
    paragraph_anchor_status: "missing",
    actionable: true,
    reason: "",
    start_utf16: 0,
    end_utf16: 5,
    runs: ["p[1]/r[1]"],
  }
  let decorated = decorate_svg_text(svg, [Some(source), None, Some(source)])
  assert_true(
    decorated.contains(
      "<text data-comment-part=\"word/document.xml\" data-comment-path=\"p[1]\" data-source-id=\"docx\"",
    ),
  )
  assert_true(
    decorated.contains(">Alpha</text><text x=\"20\">Beta 😀</text>"),
  )
  assert_true(decorated.contains("x=\"30\">Gamma</text></svg>"))
}

///|
test "layout limitation banner is collapsed by default and uses CSS custom properties" {
  let html = render_warning_html([
    "limitation A", "limitation B", "limitation A",
  ])
  assert_true(html.has_prefix("<details class=\"office-render-warning\""))
  assert_false(html.contains("role=\"status\""))
  assert_false(html.contains("<details class=\"office-render-warning\" open"))
  assert_true(
    html.contains("This preview has layout limitations (3)</summary>"),
  )
  assert_true(html.contains("var(--office-warning-bg,"))
  assert_true(html.contains("var(--office-warning-fg,"))
  assert_true(html.contains("var(--office-warning-border,"))
  assert_true(html.contains("<li>limitation A (2)</li>"))
  assert_true(html.contains("<li>limitation B (1)</li>"))
  guard render_document("slides.pptx", "/demo/slides.pptx", pptx_fixture())
    is Ok(rendered) else {
    fail("expected PPTX fixture to render")
  }
  assert_true(
    rendered.surface_html.contains("class=\"office-font-substitutions\""),
  )
  assert_true(rendered.surface_html.contains("var(--office-warning-bg,"))
}

///|
test "formula preview normalization preserves dynamic array spills and normalizes mixed shared groups" {
  let workbook = @mbtexcel.new_workbook()
  ignore(workbook.add_sheet("Formulas"))
  // Dynamic array spill formula in A1 must keep its formula so A2 and A3 spill.
  workbook.set_cell_formula("Formulas", "A1", "SEQUENCE(3)")
  // Explicit array formula must also be preserved.
  workbook.set_cell_int("Formulas", "B1", 2)
  workbook.set_cell_int("Formulas", "B2", 3)
  workbook.set_cell_formula_opts(
    "Formulas",
    "C1",
    "B1:B2*10",
    opts=@xlsx.FormulaOpts::array("C1:C2"),
  )
  // Mixed numeric/string shared formula group: master E1 evaluates numeric with
  // currency format while follower E2 evaluates to a leading-zero text string.
  let currency_style = workbook.new_style(
    @xlsx.Style::excelize_custom_num_fmt("$#,##0.00"),
  )
  workbook.set_cell_int("Formulas", "D1", 5)
  workbook.set_cell_int("Formulas", "D2", 0)
  workbook.set_cell_str("Formulas", "D3", "row3")
  workbook.set_cell_formula_opts(
    "Formulas",
    "E1",
    "IF(D1>0,D1*10,\"00042\")",
    opts=@xlsx.FormulaOpts::shared("E1:E2"),
  )
  workbook.set_cell_style("Formulas", "E1", currency_style)
  workbook.set_cell_style("Formulas", "E2", currency_style)
  let bytes = @mbtexcel.write(workbook)
  // Verify normalize_formula_values_for_preview preserves spill & array sources directly.
  let wb_check = @mbtexcel.read(bytes.exact_view())
  normalize_formula_values_for_preview(wb_check)
  // Dynamic-array spill anchor A1 and explicit Array formula C1 must retain their formulas.
  guard wb_check.sheet("Formulas") is Some(sheet_check) else {
    fail("expected Formulas sheet")
  }
  assert_true(
    sheet_check.get_cell_formula_info_rc(1, 1).bind(info => Some(info.formula)) ==
    Some("SEQUENCE(3)"),
  )
  assert_true(
    sheet_check.get_cell_formula_info_rc(1, 3).bind(info => Some(info.formula)) ==
    Some("B1:B2*10"),
  )
  for
    (ref_, expected) in [
      ("A1", "1"),
      ("A2", "2"),
      ("A3", "3"),
      ("C1", "20"),
      ("E1", "50"),
      ("E2", "00042"),
    ] {
    let actual = wb_check.calc_cell_typed("Formulas", ref_) catch {
      _ => fail("calc_cell_typed(\{ref_}) raised")
    }
    match (actual, expected) {
      (Some(@xlsx.Numeric(n)), "1") => assert_eq(n, 1.0)
      (Some(@xlsx.Numeric(n)), "2") => assert_eq(n, 2.0)
      (Some(@xlsx.Numeric(n)), "3") => assert_eq(n, 3.0)
      (Some(@xlsx.Numeric(n)), "20") => assert_eq(n, 20.0)
      (Some(@xlsx.Numeric(n)), "50") => assert_eq(n, 50.0)
      (Some(@xlsx.String(s)), "00042") => assert_eq(s, "00042")
      _ => fail("unexpected calc_cell_typed(\{ref_}) != \{expected}")
    }
  }
  match render_document("formulas.xlsx", "/formulas.xlsx", bytes) {
    Ok(rendered) => {
      // Spill cells A1=1, A2=2, A3=3 and array anchor C1=20 render.
      assert_true(rendered.surface_html.contains(">1</td>"))
      assert_true(rendered.surface_html.contains(">2</td>"))
      assert_true(rendered.surface_html.contains(">3</td>"))
      assert_true(rendered.surface_html.contains(">20</td>"))
      // Mixed shared group formats numeric master E1 as currency AND preserves leading-zero string E2.
      assert_true(rendered.surface_html.contains(">$50.00</td>"))
      assert_true(rendered.surface_html.contains(">00042</td>"))
    }
    Err(message) => fail(message)
  }

  // Unsupported Excel functions with authoritative cached <v> values must NOT
  // be overwritten with #NAME?, and defined-name dynamic-array spills must stay intact.
  let wb_cached = @mbtexcel.new_workbook()
  ignore(wb_cached.add_sheet("Cached"))
  let curr = wb_cached.new_style(
    @xlsx.Style::excelize_custom_num_fmt("$#,##0.00"),
  )
  wb_cached.set_cell_int("Cached", "A1", 10)
  wb_cached.set_cell_int("Cached", "A2", 20)
  wb_cached.set_cell_formula_opts(
    "Cached",
    "B1",
    "GETPIVOTDATA(\"Sales\",A1)",
    value="1234.5",
  )
  wb_cached.set_cell_style("Cached", "B1", curr)
  wb_cached.set_defined_name(
    @xlsx.DefinedName::new("SalesRange", "Cached!$A$1:$A$2"),
  )
  wb_cached.set_cell_formula("Cached", "C1", "SalesRange")
  let cached_bytes = @mbtexcel.write(wb_cached)
  let wb_norm = @mbtexcel.read(cached_bytes.exact_view())
  normalize_formula_values_for_preview(wb_norm)
  guard wb_norm.sheet("Cached") is Some(cached_sheet) else {
    fail("expected Cached sheet")
  }
  // B1 keeps its cached value ("1234.5") and original formula instead of being overwritten with #NAME?.
  assert_true(
    cached_sheet.get_cell_formula_info_rc(1, 2).bind(info => Some(info.formula)) ==
    Some("GETPIVOTDATA(\"Sales\",A1)"),
  )
  assert_true(
    cached_sheet.get_cell_value_raw("B1") is Some(@xlsx.Numeric(1234.5)) ||
    cached_sheet.get_cell_value_raw("B1") is Some(@xlsx.String("1234.5")),
  )
  // C1 (=SalesRange) keeps its formula so C2 spills 20.
  assert_true(
    cached_sheet.get_cell_formula_info_rc(1, 3).bind(info => Some(info.formula)) ==
    Some("SalesRange"),
  )
  assert_true(
    wb_norm.calc_cell_typed("Cached", "C2") is Some(@xlsx.Numeric(20.0)),
  )
}

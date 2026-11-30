///|
fn docx_with_headings_fixture() -> Bytes raise {
  let archive = @zip.Archive::Archive()
  archive.insert(
    "[Content_Types].xml",
    @utf8.encode(
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>",
    ),
  )
  archive.insert(
    "_rels/.rels",
    @utf8.encode(
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>",
    ),
  )
  archive.insert(
    "word/_rels/document.xml.rels",
    @utf8.encode(
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>",
    ),
  )
  archive.insert(
    "word/styles.xml",
    @utf8.encode(
      "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:style w:type=\"paragraph\" w:styleId=\"Title\"><w:name w:val=\"Title\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/></w:style></w:styles>",
    ),
  )
  archive.insert(
    "word/document.xml",
    @utf8.encode(
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:pStyle w:val=\"Title\"/></w:pPr><w:r><w:t>Quarterly Report</w:t></w:r></w:p><w:p><w:r><w:t>Body text ignored by outline.</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>1. Revenue</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"Heading2\"/></w:pPr><w:r><w:t>1.1 Regional Breakdown</w:t></w:r></w:p></w:body></w:document>",
    ),
  )
  @zip.write(archive)
}

///|
fn pptx_with_notes_fixture() -> Bytes raise {
  let base = pptx_fixture()
  let archive = @zip.read_all(base)
  ignore(
    archive.replace(
      "ppt/slides/_rels/slide1.xml.rels",
      @utf8.encode(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"image\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/checker.png\"/><Relationship Id=\"notes\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide\" Target=\"../notesSlides/notesSlide1.xml\"/></Relationships>",
      ),
    ),
  )
  ignore(
    archive.replace(
      "ppt/slides/_rels/slide2.xml.rels",
      @utf8.encode(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"image\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/checker.png\"/><Relationship Id=\"notes\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide\" Target=\"../notesSlides/notesSlide2.xml\"/></Relationships>",
      ),
    ),
  )
  archive.insert(
    "ppt/notesSlides/notesSlide1.xml",
    @utf8.encode(
      "<p:notes xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Slide Number\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"sldNum\"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>1</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Notes\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"body\"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>Introduce the Q3 roadmap.</a:t></a:r></a:p><a:p><a:r><a:t>Highlight retention gains.</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>",
    ),
  )
  // Slide 2 only has a slide number placeholder and no speaker note text.
  archive.insert(
    "ppt/notesSlides/notesSlide2.xml",
    @utf8.encode(
      "<p:notes xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Slide Number\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"sldNum\"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>2</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>",
    ),
  )
  @zip.write(archive)
}

///|
test "Word outline extracts Title and Heading levels with canonical selectors" {
  let bytes = docx_with_headings_fixture()
  let entries = extract_word_outline(bytes)
  assert_true(
    entries ==
    [
      {
        title: "Quarterly Report",
        level: 1,
        selector: "/docx/body/p[1]",
        path: "p[1]",
      },
      {
        title: "1. Revenue",
        level: 1,
        selector: "/docx/body/p[3]",
        path: "p[3]",
      },
      {
        title: "1.1 Regional Breakdown",
        level: 2,
        selector: "/docx/body/p[4]",
        path: "p[4]",
      },
    ],
  )
  guard render_document("report.docx", "/demo/report.docx", bytes)
    is Ok(rendered) else {
    fail("expected Word fixture to render")
  }
  assert_true(rendered.surface_html.contains("office-outline-metadata"))
  assert_true(rendered.surface_html.contains("1.1 Regional Breakdown"))
}

///|
test "PowerPoint speaker notes skip slide-number placeholders and embed notes metadata" {
  let bytes = pptx_with_notes_fixture()
  let notes = extract_pptx_notes(bytes)
  assert_true(
    notes ==
    [
      {
        page: 1,
        text: "Introduce the Q3 roadmap.\nHighlight retention gains.",
      },
    ],
  )
  guard render_document("slides.pptx", "/demo/slides.pptx", bytes)
    is Ok(rendered) else {
    fail("expected PPTX fixture with notes to render")
  }
  assert_true(rendered.surface_html.contains("office-pptx-notes"))
  assert_true(rendered.surface_html.contains("Introduce the Q3 roadmap."))
}

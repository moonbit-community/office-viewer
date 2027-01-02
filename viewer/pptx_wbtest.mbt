///|
/// `slide2_extra` is spliced into the second slide's shape tree.
fn pptx_fixture(slide2_extra~ : String = "") -> Bytes raise {
  let archive = @zip.Archive::Archive()
  archive.insert(
    "[Content_Types].xml",
    @utf8.encode(
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/><Override PartName=\"/ppt/presentation.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml\"/><Override PartName=\"/ppt/slides/slide1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/><Override PartName=\"/ppt/slides/slide2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/></Types>",
    ),
  )
  archive.insert(
    "_rels/.rels",
    @utf8.encode(
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"main\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"ppt/presentation.xml\"/></Relationships>",
    ),
  )
  archive.insert(
    "ppt/presentation.xml",
    @utf8.encode(
      "<p:presentation xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><p:sldIdLst><p:sldId id=\"256\" r:id=\"first\"/><p:sldId id=\"257\" r:id=\"second\"/></p:sldIdLst><p:sldSz cx=\"9144000\" cy=\"5143500\"/></p:presentation>",
    ),
  )
  archive.insert(
    "ppt/_rels/presentation.xml.rels",
    @utf8.encode(
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"first\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slides/slide1.xml\"/><Relationship Id=\"second\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slides/slide2.xml\"/></Relationships>",
    ),
  )
  archive.insert(
    "ppt/slides/slide1.xml",
    @utf8.encode(
      "<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"142F55\"/></a:solidFill></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Text 2\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"571500\" y=\"571500\"/><a:ext cx=\"7874000\" cy=\"889000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"3600\"><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:latin typeface=\"Arial\"/></a:rPr><a:t>PPTX preview</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Text 3\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"571500\" y=\"1714500\"/><a:ext cx=\"7747000\" cy=\"762000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"2000\"><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:latin typeface=\"Arial\"/></a:rPr><a:t>Read-only slides. Selectable text.</a:t></a:r></a:p></p:txBody></p:sp><p:pic><p:nvPicPr><p:cNvPr id=\"5\" name=\"Synthetic checkerboard\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"image\"/><a:srcRect l=\"10000\" r=\"10000\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"571500\" y=\"2857500\"/><a:ext cx=\"3429000\" cy=\"1206500\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:ln w=\"19050\"><a:solidFill><a:srgbClr val=\"55B6A4\"/></a:solidFill></a:ln></p:spPr></p:pic></p:spTree></p:cSld></p:sld>",
    ),
  )
  archive.insert(
    "ppt/slides/slide2.xml",
    @utf8.encode(
      "<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"F1F5F9\"/></a:solidFill></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Text 2\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"571500\" y=\"571500\"/><a:ext cx=\"7874000\" cy=\"889000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"3200\"><a:solidFill><a:srgbClr val=\"142F55\"/></a:solidFill><a:latin typeface=\"Arial\"/></a:rPr><a:t>Second slide</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Text 3\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"571500\" y=\"1651000\"/><a:ext cx=\"7747000\" cy=\"762000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"2000\"><a:solidFill><a:srgbClr val=\"142F55\"/></a:solidFill><a:latin typeface=\"Arial\"/></a:rPr><a:t>Search, zoom and page navigation</a:t></a:r></a:p></p:txBody></p:sp><p:pic><p:nvPicPr><p:cNvPr id=\"5\" name=\"Synthetic checkerboard\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"image\"/><a:srcRect l=\"10000\" r=\"10000\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"4635500\" y=\"2857500\"/><a:ext cx=\"3810000\" cy=\"1397000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:ln w=\"19050\"><a:solidFill><a:srgbClr val=\"55B6A4\"/></a:solidFill></a:ln></p:spPr></p:pic>" +
      slide2_extra +
      "</p:spTree></p:cSld></p:sld>",
    ),
  )
  archive.insert(
    "ppt/slides/_rels/slide1.xml.rels",
    @utf8.encode(
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"image\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/checker.png\"/></Relationships>",
    ),
  )
  archive.insert(
    "ppt/slides/_rels/slide2.xml.rels",
    @utf8.encode(
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"image\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/checker.png\"/></Relationships>",
    ),
  )
  archive.insert(
    "ppt/media/checker.png", b"\x89\x50\x4e\x47\x0d\x0a\x1a\x0a\x00\x00\x00\x0d\x49\x48\x44\x52\x00\x00\x00\x50\x00\x00\x00\x28\x08\x02\x00\x00\x00\xe6\x02\xea\x56\x00\x00\x00\x6d\x49\x44\x41\x54\x78\x9c\xed\xcf\xb1\x09\x80\x50\x10\x44\xc1\x5f\x9b\x3d\x58\x98\x45\x58\x8e\xfd\x18\xfe\xd0\xc8\xcb\x0e\x6e\x61\x60\xd3\x85\x37\xeb\x7d\xce\x62\xc7\x7d\x15\x4b\xfc\xae\xc4\x68\x60\x60\x60\xe0\xa8\x68\x60\x60\xe0\x0f\x3c\x33\xab\xef\x0b\x9c\x10\x0d\x0c\x0c\x0c\x1c\x15\x0d\x0c\x5c\x80\x67\x66\xf5\x7d\x81\x13\xa2\x81\x81\x81\x81\xa3\xa2\x81\x81\x0b\xf0\xcc\xac\xbe\x2f\x70\x42\x34\x30\x30\x30\x70\x54\x34\x30\xf0\xff\x36\x7c\x4a\x51\xcb\x93\xab\x6b\xfa\x00\x00\x00\x00\x49\x45\x4e\x44\xae\x42\x60\x82",
  )
  @zip.write(archive)
}

///|
test "PowerPoint slides retain text, page boundaries and independent clips" {
  let original = pptx_fixture()
  let result = render_document("slides.PPTX", "/demo/slides.pptx", original)
  guard result is Ok(document) else {
    fail("could not render synthetic slides")
  }
  assert_true(document.kind is PowerPoint)
  assert_eq(document.item_count, 2)
  assert_true(document.surface_html.contains("PPTX preview"))
  assert_true(document.surface_html.contains("Second slide"))
  assert_true(document.surface_html.contains("data-page=\"2\""))
  assert_true(document.surface_html.contains("page1-c1"))
  assert_true(document.surface_html.contains("page2-c1"))
  assert_true(document.warning.contains("Arial"))
  assert_true(document.surface_html.contains("office-font-substitutions"))
  assert_true(document.surface_html.contains("Font substitutions (1)"))
  assert_true(
    document.surface_html.contains(@xlsx2html.escape_html(document.warning)),
  )
  assert_eq(original, pptx_fixture())
}

///|
test "PowerPoint previews preserve the Office Math integral operator" {
  // In the Typst export from #22, reading only m:t drops the operator in m:chr.
  let equation =
    #|<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    #|<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">
    #|<p:sp><p:nvSpPr><p:cNvPr id="7" name="Integral"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
    #|<p:spPr><a:xfrm><a:off x="571500" y="2857500"/><a:ext cx="4914000" cy="1286410"/></a:xfrm></p:spPr>
    #|<p:txBody><a:bodyPr/><a:p><a14:m xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
    #|<m:oMathPara><m:oMath><m:nary>
    #|<m:naryPr><m:chr m:val="∬"/><m:supHide m:val="1"/></m:naryPr>
    #|<m:sub><m:sSup><m:e><m:r><m:t>ℝ</m:t></m:r></m:e>
    #|<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:sub>
    #|<m:sup/><m:e><m:r><m:t>f</m:t></m:r></m:e>
    #|</m:nary></m:oMath></m:oMathPara></a14:m></a:p></p:txBody></p:sp>
    #|</mc:Choice><mc:Fallback/></mc:AlternateContent>
  guard render_document(
      "integral.pptx",
      "/demo/integral.pptx",
      pptx_fixture(slide2_extra=equation),
    )
    is Ok(document) else {
    fail("could not preview the PowerPoint equation")
  }
  assert_true(document.surface_html.contains("ℝ"))
  assert_true(document.surface_html.contains("∬"))
}

///|
test "PowerPoint previews keep highlighted text over a fading shape" {
  let shape =
    #|<p:sp><p:nvSpPr><p:cNvPr id="7" name="Label"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
    #|<p:spPr><a:xfrm><a:off x="571500" y="2857500"/><a:ext cx="3200400" cy="914400"/></a:xfrm>
    #|<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    #|<a:gradFill><a:gsLst>
    #|<a:gs pos="0"><a:srgbClr val="B08443"/></a:gs>
    #|<a:gs pos="100000"><a:srgbClr val="49687E"><a:alpha val="25000"/></a:srgbClr></a:gs>
    #|</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>
    #|</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1400">
    #|<a:highlight><a:srgbClr val="E0E7E4"/></a:highlight><a:latin typeface="Arial"/>
    #|</a:rPr><a:t>Focus</a:t></a:r></a:p></p:txBody></p:sp>
  guard render_document(
      "paint.pptx",
      "/demo/paint.pptx",
      pptx_fixture(slide2_extra=shape),
    )
    is Ok(document) else {
    fail("could not preview the painted PowerPoint shape")
  }
  let html = document.surface_html
  assert_true(html.contains("Focus"))
  assert_true(html.contains("fill=\"#e0e7e4\""))
  assert_true(html.contains("<radialGradient"))
  assert_true(html.contains("stop-opacity=\"0.25\""))
  assert_false(document.warning.contains("Preview limitation"))
}

///|
test "PowerPoint previews draw strikethrough in a justified paragraph" {
  // Like #22, only one run in the paragraph is struck through.
  let shape =
    #|<p:sp><p:nvSpPr><p:cNvPr id="7" name="Paragraph"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
    #|<p:spPr><a:xfrm><a:off x="571500" y="2857500"/><a:ext cx="2286000" cy="1270000"/></a:xfrm><a:noFill/></p:spPr>
    #|<p:txBody><a:bodyPr/><a:p><a:pPr algn="just"/>
    #|<a:r><a:rPr sz="1520" strike="sngStrike"><a:solidFill><a:srgbClr val="282522"/></a:solidFill>
    #|<a:latin typeface="Arial"/></a:rPr><a:t>Deleted</a:t></a:r>
    #|<a:r><a:rPr sz="1520"><a:latin typeface="Arial"/></a:rPr><a:t> and retained text on two lines</a:t></a:r>
    #|</a:p></p:txBody></p:sp>
  guard render_document(
      "strike.pptx",
      "/demo/strike.pptx",
      pptx_fixture(slide2_extra=shape),
    )
    is Ok(document) else {
    fail("could not preview the PowerPoint paragraph")
  }
  let html = document.surface_html
  assert_true(html.contains("Deleted"))
  assert_true(html.contains("retained"))
  assert_true(html.contains("stroke=\"#282522\""))
  assert_false(document.warning.contains("Preview limitation"))
}

///|
test "PowerPoint slides render around unsupported shapes and list them" {
  let table = "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"7\" name=\"Table 7\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"571500\" y=\"2857500\"/><a:ext cx=\"3429000\" cy=\"1206500\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl/></a:graphicData></a:graphic></p:graphicFrame>"
  let capitals = "<p:sp><p:nvSpPr><p:cNvPr id=\"8\" name=\"Text 8\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"571500\" y=\"4318000\"/><a:ext cx=\"7747000\" cy=\"508000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"1800\" cap=\"all\" u=\"dbl\"><a:latin typeface=\"Arial\"/></a:rPr><a:t>Kept in capitals</a:t></a:r></a:p></p:txBody></p:sp>"
  let result = render_document(
    "slides.pptx",
    "/demo/slides.pptx",
    pptx_fixture(slide2_extra=table + capitals),
  )
  guard result is Ok(document) else {
    fail("an unsupported shape must not fail the whole deck")
  }
  assert_eq(document.item_count, 2)
  assert_true(document.surface_html.contains("Second slide"))
  assert_true(document.surface_html.contains("KEPT IN CAPITALS"))
  assert_false(document.surface_html.contains("capitalisation transform"))
  let omitted = "slide 2, omitted: unimplemented table in /ppt/slides/slide2.xml, object 7"
  let approximated = "slide 2, approximated: underline style in /ppt/slides/slide2.xml"
  for limitation in [omitted, approximated] {
    assert_true(
      document.surface_html.contains(
        "<li>" + @xlsx2html.escape_html(limitation) + " (1)</li>",
      ),
    )
    assert_true(
      document.surface_html.contains("\"feature\":\"" + limitation + "\""),
    )
  }
  assert_true(document.surface_html.contains("\"complete\":false"))
  assert_true(
    document.warning.has_prefix(
      "Preview limitation: " +
      omitted +
      " (additional limitations listed in the preview). ",
    ),
  )
  assert_true(document.warning.contains("Font substitutions: "))
}

///|
test "PowerPoint slides without unsupported shapes show no limitations" {
  guard render_document("slides.pptx", "/demo/slides.pptx", pptx_fixture())
    is Ok(document) else {
    fail("could not render synthetic slides")
  }
  assert_false(document.surface_html.contains("office-render-warning"))
  assert_false(document.surface_html.contains("office-render-diagnostics"))
  assert_false(document.warning.contains("Preview limitation"))
}

///|
test "PowerPoint slides render connectors, rounded cards, bundled symbols and approximate unmapped glyphs" {
  let connector = "<p:cxnSp><p:nvCxnSpPr><p:cNvPr id=\"10\" name=\"Divider\"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x=\"571500\" y=\"2540000\"/><a:ext cx=\"7747000\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom><a:ln w=\"19050\"><a:solidFill><a:srgbClr val=\"EC4899\"/></a:solidFill></a:ln></p:spPr></p:cxnSp>"
  let card = "<p:sp><p:nvSpPr><p:cNvPr id=\"11\" name=\"Card\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"571500\" y=\"2857500\"/><a:ext cx=\"3429000\" cy=\"1016000\"/></a:xfrm><a:prstGeom prst=\"roundRect\"><a:avLst><a:gd name=\"adj\" fmla=\"val 15000\"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val=\"162033\"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"1600\"><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:latin typeface=\"Carlito\"/></a:rPr><a:t>✓ Fast ⇒ ⚡︎</a:t></a:r></a:p></p:txBody></p:sp>"
  guard render_document(
      "typst-slide.pptx",
      "/demo/typst-slide.pptx",
      pptx_fixture(slide2_extra=connector + card),
    )
    is Ok(document) else {
    fail(
      "connectors, rounded shapes and unmapped glyphs must render in preview mode",
    )
  }
  assert_eq(document.item_count, 2)
  assert_true(document.surface_html.contains("✓"))
  assert_true(document.surface_html.contains("⇒"))
  assert_true(document.surface_html.contains("⚡"))
  assert_false(document.surface_html.contains("\u{FE0E}"))
  assert_true(document.surface_html.contains("missing glyph U+26a1"))
}

///|
// The banner is part of the reusable surface so embedded hosts cannot
// accidentally hide incomplete previews by omitting the standalone inspector.
fn render_warning_html(warnings : Array[String]) -> String {
  if warnings.is_empty() {
    return ""
  }
  let counts : Map[String, Int32] = Map([])
  let ordered : Array[String] = []
  for warning in warnings {
    if !counts.contains(warning) {
      ordered.push(warning)
    }
    counts[warning] = counts.get(warning).unwrap_or(0) + 1
  }
  let output = StringBuilder()
  output.write_string(
    "<details class=\"office-render-warning\" role=\"status\" style=\"padding:8px 12px;margin:0 0 12px;border:1px solid var(--office-warning-border,#d4a535);background:var(--office-warning-bg,#fff8df);color:var(--office-warning-fg,#634d16);border-radius:6px;font:12px/1.5 system-ui,sans-serif;overflow-wrap:anywhere\"><summary style=\"cursor:pointer;font-weight:600\">This preview has layout limitations (\{warnings.length()})</summary><ul style=\"margin:8px 0 0;padding-left:20px\">",
  )
  let entries : Array[Json] = []
  for index, warning in ordered {
    if index >= 64 {
      break
    }
    let count = counts[warning]
    output.write_string(
      "<li>" +
      @xlsx2html.escape_html(warning) +
      " (" +
      count.to_string() +
      ")</li>",
    )
    entries.push(
      Json::object({
        "feature": Json::string(warning),
        "count": json_number(count),
      }),
    )
  }
  if ordered.length() > 64 {
    output.write_string("<li>Additional limitations are present.</li>")
  }
  output.write_string("</ul></details>")
  let diagnostics = Json::object({
      "schema": Json::string("office.render.diagnostics.v1"),
      "complete": Json::boolean(false),
      "items": Json::array(entries),
      "truncated": Json::boolean(ordered.length() > 64),
    })
    .stringify()
    .split("<")
    .join("\\u003c")
  output.write_string(
    "<script type=\"application/json\" class=\"office-render-diagnostics\">" +
    diagnostics +
    "</script>",
  )
  output.to_string()
}

///|
/// The one-line summary that accompanies `render_warning_html`: the first
/// limitation, with a pointer to the full list when there are more.
fn preview_limitation_warning(warnings : Array[String]) -> String {
  if warnings.is_empty() {
    return ""
  }
  "Preview limitation: " +
  warnings[0] +
  (if warnings.length() > 1 {
    " (additional limitations listed in the preview)"
  } else {
    ""
  })
}

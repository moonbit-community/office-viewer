///|
priv struct StrokeHairline {
  path : @dom.Element
  dx : Double
  dy : Double
  length : Double
  authored : Double
  mut local_perp_factor : Double
  mut crisp : Bool
  mut initialized : Bool
  mut last_width : String
  mut crisp_applied : Bool
}

///|
priv struct SlideStrokeGroup {
  svg : @dom.Element
  paths : Array[StrokeHairline]
  mut last_svg_scale : Double
  mut last_ratio : Double
}

///|
priv struct PresentationStrokes {
  host : @dom.Element
  scope : @dom.Element
  groups : Array[SlideStrokeGroup]
}

///|
let presentation_strokes_cache : Map[String, PresentationStrokes] = Map([])

///|
fn parse_stroke_point(text : String) -> Array[Double] {
  text
  .trim()
  .split(" ")
  .filter(value => !value.is_empty())
  .map(value => browser_number(value.to_owned()))
  .collect()
}

///|
fn collect_presentation_strokes(
  host : @dom.Element,
  scope : @dom.Element,
) -> PresentationStrokes {
  let groups : Array[SlideStrokeGroup] = []
  for svg in all(host, ".pptx-slide svg") {
    let paths : Array[StrokeHairline] = []
    for path in all(svg, "path[stroke-width]") {
      if attr(path, "fill") != "none" || attr(path, "vector-effect") != "" {
        continue
      }
      let halves : Array[String] = attr(path, "d")
        .split("L")
        .map(part => part.to_owned())
        .collect()
      guard halves is [start, end] && start.has_prefix("M") else { continue }
      let first = parse_stroke_point(start[1:].to_owned())
      let last = parse_stroke_point(end)
      guard first is [x1, y1] && last is [x2, y2] else { continue }
      let dx = x2 - x1
      let dy = y2 - y1
      let length = (dx * dx + dy * dy).sqrt()
      let authored = numeric_attr(path, "stroke-width")
      guard length > 0.0 && authored > 0.0 && finite(length) && finite(authored) else {
        continue
      }
      paths.push({
        path,
        dx,
        dy,
        length,
        authored,
        local_perp_factor: 0.0,
        crisp: false,
        initialized: false,
        last_width: "",
        crisp_applied: false,
      })
    }
    if !paths.is_empty() {
      groups.push({ svg, paths, last_svg_scale: -1.0, last_ratio: -1.0, })
    }
  }
  { host, scope, groups, }
}

///|
fn get_presentation_strokes(host : @dom.Element) -> PresentationStrokes? {
  guard host.query_selector(".pptx-slide") is Some(_) else { return None }
  let scope = host.query_selector(".pptx-pages").unwrap_or(host)
  let id = attr(host, "id")
  if id != "" {
    if presentation_strokes_cache.get(id) is Some(cached) &&
      same(cached.host, host) &&
      same(cached.scope, scope) {
      return Some(cached)
    }
    let built = collect_presentation_strokes(host, scope)
    presentation_strokes_cache[id] = built
    Some(built)
  } else {
    Some(collect_presentation_strokes(host, scope))
  }
}

///|
/// A screen preview uses the same minimum-device-pixel stroke adjustment as
/// PDF viewers. Preserve the authored width in the SVG attribute so exports
/// and future zoom levels can always recover it.
///
/// Separate all `getScreenCTM()` reads into phase 1 and all inline style writes
/// into phase 2 so resizing or zooming never interleaves layout reads and style
/// writes across hundreds of paths.
fn adjust_presentation_strokes(host : @dom.Element) -> Unit {
  guard get_presentation_strokes(host) is Some(cache) &&
    !cache.groups.is_empty() else {
    return
  }
  let ratio = display_pixel_ratio()
  // Phase 1: read-only CTM measurements (at most one layout pass for the deck).
  let pending : Array[(SlideStrokeGroup, Double)] = []
  for group in cache.groups {
    guard svg_screen_matrix(group.svg).to_option() is Some(svg_matrix) else {
      continue
    }
    let sa : Double = svg_matrix.get_with_string("a")
    let sb : Double = svg_matrix.get_with_string("b")
    let sc : Double = svg_matrix.get_with_string("c")
    let sd : Double = svg_matrix.get_with_string("d")
    let svg_scale = (sa * sd - sb * sc).abs().sqrt()
    guard svg_scale > 0.0 && finite(svg_scale) else { continue }
    let mut needs_init = false
    for hairline in group.paths {
      if !hairline.initialized {
        needs_init = true
        guard svg_screen_matrix(hairline.path).to_option() is Some(matrix) else {
          continue
        }
        let a : Double = matrix.get_with_string("a")
        let b : Double = matrix.get_with_string("b")
        let c : Double = matrix.get_with_string("c")
        let d : Double = matrix.get_with_string("d")
        let screen_x = a * hairline.dx + c * hairline.dy
        let screen_y = b * hairline.dx + d * hairline.dy
        let screen_length = (screen_x * screen_x + screen_y * screen_y).sqrt()
        guard screen_length > 0.0 && finite(screen_length) else { continue }
        // Perpendicular stroke scale under rotation, flips and nonuniform groups.
        let perp = (a * d - b * c).abs() * hairline.length / screen_length
        let local_factor = perp / svg_scale
        guard local_factor > 0.0 && finite(local_factor) else { continue }
        hairline.local_perp_factor = local_factor
        hairline.crisp = screen_x.abs() < 1.0e-8 || screen_y.abs() < 1.0e-8
        hairline.initialized = true
      }
    }
    if needs_init ||
      (group.last_svg_scale - svg_scale).abs() > 1.0e-9 ||
      (group.last_ratio - ratio).abs() > 1.0e-9 {
      pending.push((group, svg_scale))
    }
  }
  // Phase 2: write-only style updates for changed stroke widths.
  for entry in pending {
    let (group, svg_scale) = entry
    group.last_svg_scale = svg_scale
    group.last_ratio = ratio
    for hairline in group.paths {
      guard hairline.initialized else { continue }
      let scale = hairline.local_perp_factor * svg_scale * ratio
      guard scale > 0.0 && finite(scale) else { continue }
      let adjusted = if hairline.authored * scale < 1.0 {
        1.0 / scale
      } else {
        hairline.authored
      }
      let next_width = adjusted.to_string() + "px"
      if hairline.last_width != next_width {
        style(hairline.path, "stroke-width", next_width)
        hairline.last_width = next_width
      }
      if hairline.crisp && !hairline.crisp_applied {
        style(hairline.path, "shape-rendering", "crispEdges")
        hairline.crisp_applied = true
      }
    }
  }
}

///|
fn prepare_presentation_strokes(host : @dom.Element) -> Unit {
  if host.query_selector(".pptx-slide") is None {
    call_hook(host, "__officeViewerStrokesCleanup")
    return
  }
  let scope = host.query_selector(".pptx-pages").unwrap_or(host)
  if attr(scope, "data-office-strokes-prepared") == "true" &&
    get_callback(host, "__officeViewerStrokesCleanup").to_option() is Some(_) {
    return
  }
  call_hook(host, "__officeViewerStrokesCleanup")
  adjust_presentation_strokes(host)
  scope.set_attribute("data-office-strokes-prepared", "true")
  let id = attr(host, "id")
  let mut resize_frame : Double? = None
  let schedule = () => {
    if resize_frame is None {
      resize_frame = Some(
        @dom.window().request_animation_frame(_ => {
          resize_frame = None
          if host.get_is_connected() &&
            !get_boolean(host, "__officePinchActive") {
            adjust_presentation_strokes(host)
          }
        }),
      )
    }
  }
  let stop = observe_resize(host, schedule)
  let target = @dom.window().as_event_target()
  let resize = fn(_ : @dom.Event) { schedule() }
  target.add_event_listener_with_options("resize", resize, capture=false)
  set_callback(host, "__officeViewerStrokesCleanup", () => {
    if resize_frame is Some(frame) {
      @dom.window().cancel_animation_frame(frame)
      resize_frame = None
    }
    stop()
    if id != "" {
      presentation_strokes_cache.remove(id)
    }
    scope.remove_attribute("data-office-strokes-prepared")
    host.remove_property("__officeViewerStrokesCleanup")
    target.remove_event_listener_with_options("resize", resize, capture=false)
  })
}

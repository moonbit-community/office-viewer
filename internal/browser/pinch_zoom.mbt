///|
const PinchCommitDelayMs : Int32 = 120

///|
priv struct HiddenPage {
  page : @dom.Element
  prev_content_visibility : String
  prev_width : String
  prev_height : String
}

///|
priv struct PinchPreview {
  target : @dom.Element
  scroller : @dom.Element
  base_zoom : Double
  origin_left : Double
  origin_top : Double
  origin_x : Double
  origin_y : Double
  hidden_pages : Array[HiddenPage]
  mut scale : Double
  mut tx : Double
  mut ty : Double
  mut preview_zoom : Double
  mut reported_zoom : Int32?
}

///|
priv struct PinchZoom {
  host : @dom.Element
  kind : String
  on_zoom : (Int32) -> Unit
  mut alive : Bool
  mut frame : Double?
  mut commit_timer : Int32?
  mut preview : PinchPreview?
  mut target : Double?
  mut observed : Double?
  mut touch_start_dist : Double?
  mut touch_start_zoom : Double?
  mut x : Double
  mut y : Double
}

///|
let pinch_sessions : Map[String, PinchZoom] = Map([])

///|
fn PinchZoom::committed_current(self : PinchZoom) -> Double? {
  if self.kind == "pdf" {
    pdf_current_zoom(self.host).to_option()
  } else {
    let raw = inline_style(self.host, "--office-zoom")
    let zoom = if raw != "" {
      browser_number(raw)
    } else {
      browser_number(computed_style(self.host, "--office-zoom"))
    }
    Some(if zoom > 0.0 { zoom * 100.0 } else { 100.0 })
  }
}

///|
fn PinchZoom::current(self : PinchZoom) -> Double? {
  match self.preview {
    Some(preview) => Some(preview.preview_zoom)
    None => self.committed_current()
  }
}

///|
fn PinchZoom::clear_commit_timer(self : PinchZoom) -> Unit {
  if self.commit_timer is Some(timer) {
    clear_timeout(timer)
    self.commit_timer = None
  }
}

///|
fn restore_inline_style(
  node : @dom.Element,
  name : String,
  previous : String,
) -> Unit {
  if previous == "" {
    remove_style(node, name)
  } else {
    style(node, name, previous)
  }
}

///|
fn PinchZoom::clear_preview_styles(preview : PinchPreview) -> Unit {
  remove_style(preview.target, "transform")
  remove_style(preview.target, "transform-origin")
  remove_style(preview.target, "will-change")
  for item in preview.hidden_pages {
    restore_inline_style(
      item.page,
      "content-visibility",
      item.prev_content_visibility,
    )
    restore_inline_style(item.page, "width", item.prev_width)
    restore_inline_style(item.page, "height", item.prev_height)
  }
}

///|
fn PinchZoom::cancel_preview(self : PinchZoom) -> Unit {
  self.clear_commit_timer()
  if self.frame is Some(frame) {
    @dom.window().cancel_animation_frame(frame)
    self.frame = None
  }
  if self.preview is Some(preview) {
    PinchZoom::clear_preview_styles(preview)
    self.preview = None
  }
  set_boolean(self.host, "__officePinchActive", false)
}

///|
fn cancel_active_pinch(host : @dom.Element) -> Unit {
  let id = attr(host, "id")
  if id != "" &&
    pinch_sessions.get(id) is Some(runtime) &&
    same(runtime.host, host) {
    runtime.cancel_preview()
    runtime.target = None
    runtime.observed = None
  }
}

///|
/// Called by `set_surface_zoom` when an external zoom update arrives. Returns
/// true if the update is simply the host echoing our own leading-edge pinch
/// report and should be ignored so the GPU preview stays undisturbed.
fn handle_external_surface_zoom(host : @dom.Element, zoom : Double) -> Bool {
  let id = attr(host, "id")
  guard id != "" &&
    pinch_sessions.get(id) is Some(runtime) &&
    same(runtime.host, host) &&
    runtime.preview is Some(preview) else {
    return false
  }
  if preview.reported_zoom is Some(reported) &&
    (zoom * 100.0 - reported.to_double()).abs() < 0.51 {
    return true
  }
  runtime.cancel_preview()
  runtime.target = None
  runtime.observed = None
  false
}

///|
fn PinchZoom::start_preview(
  self : PinchZoom,
  base_zoom : Double,
) -> PinchPreview? {
  let pair = if self.kind == "pdf" {
    match
      (
        pdf_viewer_element(self.host).to_option(),
        self.host.query_selector(".pdf-container"),
      ) {
      (Some(viewer), Some(container)) => Some((viewer, container))
      _ => None
    }
  } else if self.kind == "word" || self.kind == "pptx" {
    match self.host.query_selector(".word-pages") {
      Some(pages) => Some((pages, zoom_scroller(self.host)))
      None => None
    }
  } else {
    None
  }
  guard pair is Some((target, scroller)) else { return None }
  let rect = target.get_bounding_client_rect()
  let scroller_rect = scroller.get_bounding_client_rect()
  // Blink re-runs SVG text layout on every ancestor transform scale change.
  // Temporarily skipping far off-screen slides/pages keeps pinch layout O(visible)
  // while preserving each card's exact dimensions and paper background.
  let hidden_pages : Array[HiddenPage] = []
  if self.kind == "word" || self.kind == "pptx" {
    let pages = all(self.host, ".word-page, .pptx-slide")
    if pages.length() > 4 {
      let margin = (scroller_rect.get_height() * 0.5).max(300.0)
      let min_y = scroller_rect.get_top() - margin
      let max_y = scroller_rect.get_bottom() + margin
      let to_hide : Array[(HiddenPage, Double, Double)] = []
      for page in pages {
        let pr = page.get_bounding_client_rect()
        if pr.get_bottom() < min_y || pr.get_top() > max_y {
          let ow = width(page)
          let oh = height(page)
          if ow > 0.0 && oh > 0.0 {
            to_hide.push(
              (
                {
                  page,
                  prev_content_visibility: inline_style(
                    page, "content-visibility",
                  ),
                  prev_width: inline_style(page, "width"),
                  prev_height: inline_style(page, "height"),
                },
                ow,
                oh,
              ),
            )
          }
        }
      }
      for entry in to_hide {
        let (item, ow, oh) = entry
        px(item.page, "width", ow)
        px(item.page, "height", oh)
        style(item.page, "content-visibility", "hidden")
        hidden_pages.push(item)
      }
    }
  }
  let origin_x = self.x - rect.get_left()
  let origin_y = self.y - rect.get_top()
  style(target, "transform-origin", "\{origin_x}px \{origin_y}px")
  style(target, "will-change", "transform")
  set_boolean(self.host, "__officePinchActive", true)
  let preview : PinchPreview = {
    target,
    scroller,
    base_zoom,
    origin_left: rect.get_left(),
    origin_top: rect.get_top(),
    origin_x,
    origin_y,
    hidden_pages,
    scale: 1.0,
    tx: 0.0,
    ty: 0.0,
    preview_zoom: base_zoom,
    reported_zoom: None,
  }
  self.preview = Some(preview)
  Some(preview)
}

///|
fn PinchZoom::schedule_commit(self : PinchZoom) -> Unit {
  self.clear_commit_timer()
  self.commit_timer = Some(
    set_timeout(
      () => {
        self.commit_timer = None
        self.commit()
      },
      PinchCommitDelayMs,
    ),
  )
}

///|
fn PinchZoom::apply_direct_excel(
  self : PinchZoom,
  current : Double,
  zoom : Int32,
) -> Unit {
  let sheet = self.host.query_selector(".sheet-document")
  let anchor = self.host
    .query_selector("section:not([hidden]) table")
    .otherwise(() => sheet)
  let scroller = self.host
    .query_selector("section:not([hidden]) .office-sheet-viewport")
    .unwrap_or(zoom_scroller(sheet.unwrap_or(self.host)))
  let before = anchor.map(page => page.get_bounding_client_rect())
  apply_surface_zoom_direct(self.host, zoom.to_double() / 100.0)
  if anchor is Some(anchor) && before is Some(before) {
    let after = anchor.get_bounding_client_rect()
    let ratio = zoom.to_double() / current
    let css_zoom = zoom.to_double() / 100.0
    let css_zoom = if css_zoom > 0.0 { css_zoom } else { 1.0 }
    scroller.set_scroll_left(
      scroller.get_scroll_left() +
      (after.get_left() + (self.x - before.get_left()) * ratio - self.x) /
      css_zoom,
    )
    scroller.set_scroll_top(
      scroller.get_scroll_top() +
      (after.get_top() + (self.y - before.get_top()) * ratio - self.y) /
      css_zoom,
    )
  }
  self.observed = Some(zoom.to_double())
  (self.on_zoom)(zoom)
}

///|
fn PinchZoom::apply(self : PinchZoom) -> Unit {
  self.frame = None
  guard self.alive &&
    self.host.get_is_connected() &&
    self.target is Some(target) else {
    return
  }
  let zoom = target.round().to_int()
  let preview = match self.preview {
    Some(existing) => Some(existing)
    None =>
      match self.committed_current() {
        Some(current) => {
          if (zoom.to_double() - current).abs() < 0.01 {
            return
          }
          if self.kind == "excel" {
            self.apply_direct_excel(current, zoom)
            return
          }
          match self.start_preview(current) {
            Some(created) => Some(created)
            None => {
              if self.kind == "pdf" {
                pdf_zoom_at(self.host, zoom, self.x, self.y)
              } else {
                apply_surface_zoom_direct(self.host, zoom.to_double() / 100.0)
              }
              self.observed = Some(zoom.to_double())
              (self.on_zoom)(zoom)
              return
            }
          }
        }
        None => return
      }
  }
  guard preview is Some(preview) else { return }
  let next_scale = target / preview.base_zoom
  if next_scale > 0.0 && (next_scale - preview.scale).abs() >= 1.0e-5 {
    let ratio = next_scale / preview.scale
    let pivot_x = preview.origin_left + preview.origin_x + preview.tx
    let pivot_y = preview.origin_top + preview.origin_y + preview.ty
    let dx = self.x - pivot_x
    let dy = self.y - pivot_y
    preview.tx = preview.tx + dx * (1.0 - ratio)
    preview.ty = preview.ty + dy * (1.0 - ratio)
    preview.scale = next_scale
    preview.preview_zoom = target
    style(
      preview.target,
      "transform",
      "translate3d(\{preview.tx}px, \{preview.ty}px, 0) scale(\{preview.scale})",
    )
  }
  self.observed = Some(preview.preview_zoom)
  // For Word/PPTX wheel pinches, emit a single leading-edge notification so
  // host fit-width disables immediately and single-notch interactions update
  // the toolbar without waiting for settle; frames 2..N stay pure GPU.
  if (self.kind == "word" || self.kind == "pptx") &&
    self.touch_start_dist is None &&
    preview.reported_zoom is None {
    preview.reported_zoom = Some(zoom)
    (self.on_zoom)(zoom)
  }
}

///|
fn PinchZoom::commit(self : PinchZoom) -> Unit {
  self.clear_commit_timer()
  if self.frame is Some(frame) {
    @dom.window().cancel_animation_frame(frame)
    self.frame = None
  }
  guard self.alive && self.host.get_is_connected() else {
    self.cancel_preview()
    return
  }
  guard self.preview is Some(preview) else {
    // Handle a touch gesture whose touchend arrived before the first rAF.
    if self.target is Some(target) && self.committed_current() is Some(current) {
      let zoom = target.round().to_int()
      if (zoom.to_double() - current).abs() >= 0.01 {
        if self.kind == "pdf" {
          pdf_zoom_at(self.host, zoom, self.x, self.y)
          self.observed = Some(zoom.to_double())
          self.target = Some(zoom.to_double())
          (self.on_zoom)(zoom)
        } else if self.kind == "excel" {
          self.apply_direct_excel(current, zoom)
        } else if self.start_preview(current) is Some(_) {
          self.apply()
          self.commit()
        }
      }
    }
    return
  }
  let zoom = self.target.unwrap_or(preview.preview_zoom).round().to_int()
  self.preview = None
  set_boolean(self.host, "__officePinchActive", false)
  if self.kind == "pdf" {
    pdf_commit_zoom(
      self.host,
      preview.target,
      preview.scroller,
      zoom,
      self.x,
      self.y,
    )
    self.observed = Some(zoom.to_double())
    self.target = Some(zoom.to_double())
    (self.on_zoom)(zoom)
    return
  }
  // Word / PPTX: capture the visual position of the anchored page before
  // clearing the GPU transform, then commit CSS zoom and align scroll cleanly.
  let pages = all(self.host, ".word-page, .pptx-slide")
  let anchor = pages
    .filter(page => {
      let rect = page.get_bounding_client_rect()
      rect.get_top() <= self.y && rect.get_bottom() >= self.y
    })
    .get(0)
    .otherwise(() => pages.get(0))
  let before = anchor.map(page => page.get_bounding_client_rect())
  let (fx, fy) = match before {
    Some(rect) if rect.get_width() > 0.0 && rect.get_height() > 0.0 =>
      (
        (self.x - rect.get_left()) / rect.get_width(),
        (self.y - rect.get_top()) / rect.get_height(),
      )
    _ => (0.5, 0.5)
  }
  PinchZoom::clear_preview_styles(preview)
  apply_surface_zoom_direct(self.host, zoom.to_double() / 100.0)
  if anchor is Some(anchor) && before is Some(_) {
    let after = anchor.get_bounding_client_rect()
    let css_zoom = browser_number(computed_style(preview.scroller, "zoom"))
    let css_zoom = if css_zoom > 0.0 { css_zoom } else { 1.0 }
    preview.scroller.set_scroll_left(
      preview.scroller.get_scroll_left() +
      (after.get_left() + fx * after.get_width() - self.x) / css_zoom,
    )
    preview.scroller.set_scroll_top(
      preview.scroller.get_scroll_top() +
      (after.get_top() + fy * after.get_height() - self.y) / css_zoom,
    )
  }
  self.observed = Some(zoom.to_double())
  self.target = Some(zoom.to_double())
  if preview.reported_zoom != Some(zoom) {
    (self.on_zoom)(zoom)
  }
}

///|
fn zoom_scroller(host : @dom.Element) -> @dom.Element {
  for node = Some(host)
      node is Some(element)
      node = element.get_parent_element() {
    let overflow = computed_style(element, "overflow-x") +
      computed_style(element, "overflow-y")
    if overflow.contains("auto") || overflow.contains("scroll") {
      return element
    }
  }
  host
}

///|
pub fn install_pinch_zoom(
  id : String,
  kind : String,
  minimum : Int32,
  maximum : Int32,
  on_zoom : (Int32) -> Unit,
) -> Unit {
  guard @dom.document().get_element_by_id(id).to_option() is Some(host) else {
    return
  }
  call_hook(host, "__officeViewerZoomCleanup")
  let min_zoom = Int32::min(minimum, maximum)
  let max_zoom = Int32::max(minimum, maximum)
  let runtime : PinchZoom = {
    host,
    kind,
    on_zoom,
    alive: true,
    frame: None,
    commit_timer: None,
    preview: None,
    target: None,
    observed: None,
    touch_start_dist: None,
    touch_start_zoom: None,
    x: 0.0,
    y: 0.0,
  }
  pinch_sessions[id] = runtime
  let schedule_apply = () => {
    if runtime.frame is None {
      runtime.frame = Some(
        @dom.window().request_animation_frame(_ => runtime.apply()),
      )
    }
  }
  let wheel = fn(event : @dom.Event) {
    guard event.to_wheel_event() is Some(wheel) &&
      wheel.get_ctrl_key() &&
      runtime.alive &&
      runtime.current() is Some(current) else {
      return
    }
    event.prevent_default()
    event.stop_propagation()
    if runtime.target is None ||
      runtime.observed
      .map(value => (value - current).abs() > 0.01)
      .unwrap_or(true) {
      runtime.target = Some(current)
    }
    let unit = match wheel.get_delta_mode() {
      1 => 16.0
      2 => host.get_client_height()
      _ => 1.0
    }
    let delta = (wheel.get_delta_y() * unit).clamp(min=-100.0, max=100.0)
    runtime.target = Some(
      (runtime.target.unwrap_or(current) * @math.exp(-delta / 100.0)).clamp(
        min=min_zoom.to_double(),
        max=max_zoom.to_double(),
      ),
    )
    runtime.observed = Some(current)
    runtime.x = wheel.get_client_x()
    runtime.y = wheel.get_client_y()
    schedule_apply()
    if runtime.kind != "excel" {
      runtime.schedule_commit()
    }
  }
  let touch_start = fn(event : @dom.Event) {
    if !runtime.alive {
      return
    }
    match touch_pair_metrics(event).to_option() {
      Some(metrics) if metrics.length() == 3 &&
        finite(metrics[0]) &&
        metrics[0] > 1.0 =>
        if runtime.current() is Some(current) {
          event.prevent_default()
          runtime.clear_commit_timer()
          runtime.touch_start_dist = Some(metrics[0])
          runtime.touch_start_zoom = Some(current)
          runtime.target = Some(current)
          runtime.observed = Some(current)
          runtime.x = metrics[1]
          runtime.y = metrics[2]
        }
      _ => {
        runtime.touch_start_dist = None
        runtime.touch_start_zoom = None
      }
    }
  }
  let touch_move = fn(event : @dom.Event) {
    guard runtime.alive &&
      touch_pair_metrics(event).to_option() is Some(metrics) &&
      metrics.length() == 3 else {
      return
    }
    event.prevent_default()
    event.stop_propagation()
    guard finite(metrics[0]) && metrics[0] > 1.0 else { return }
    match (runtime.touch_start_dist, runtime.touch_start_zoom) {
      (Some(start_dist), Some(start_zoom)) if start_dist > 1.0 => {
        let ratio = metrics[0] / start_dist
        runtime.target = Some(
          (start_zoom * ratio).clamp(
            min=min_zoom.to_double(),
            max=max_zoom.to_double(),
          ),
        )
        runtime.x = metrics[1]
        runtime.y = metrics[2]
        schedule_apply()
      }
      _ =>
        // Lazily seed on 3->2 finger transition so continuing a two-finger
        // pinch smoothly zooms without letting browser page zoom take over.
        if runtime.current() is Some(current) {
          runtime.touch_start_dist = Some(metrics[0])
          runtime.touch_start_zoom = Some(current)
          runtime.target = Some(current)
          runtime.observed = Some(current)
          runtime.x = metrics[1]
          runtime.y = metrics[2]
        }
    }
  }
  let touch_end = fn(_event : @dom.Event) {
    let had_touch = runtime.touch_start_dist is Some(_)
    runtime.touch_start_dist = None
    runtime.touch_start_zoom = None
    if had_touch && (runtime.preview is Some(_) || runtime.frame is Some(_)) {
      runtime.commit()
    }
  }
  host.add_event_listener_with_options("wheel", wheel, passive=false)
  host.add_event_listener_with_options("touchstart", touch_start, passive=false)
  host.add_event_listener_with_options("touchmove", touch_move, passive=false)
  host.add_event_listener_with_options("touchend", touch_end, passive=true)
  host.add_event_listener_with_options("touchcancel", touch_end, passive=true)
  set_callback(host, "__officePinchCancel", () => {
    runtime.cancel_preview()
    runtime.target = None
    runtime.observed = None
  })
  set_callback(host, "__officeViewerZoomCleanup", () => {
    runtime.alive = false
    runtime.cancel_preview()
    host.remove_event_listener("wheel", wheel)
    host.remove_event_listener("touchstart", touch_start)
    host.remove_event_listener("touchmove", touch_move)
    host.remove_event_listener("touchend", touch_end)
    host.remove_event_listener("touchcancel", touch_end)
    if pinch_sessions.get(id) is Some(current) && same(current.host, host) {
      pinch_sessions.remove(id)
    }
    host.remove_property("__officePinchCancel")
    host.remove_property("__officeViewerZoomCleanup")
  })
}

///|
test "sparse sheet axes preserve explicit dimensions and exact boundaries" {
  let axis = sheet_axis(1048576, 26.0, Json([[2, 40, -1], [1000000, 100, 5]]))
  assert_eq(axis.offset(1), 26.0)
  assert_eq(axis.offset(2), 66.0)
  assert_eq(axis.index_at(25.9), 1)
  assert_eq(axis.index_at(26.0), 2)
  assert_eq(axis.index_at(65.9), 2)
  assert_eq(axis.index_at(66.0), 3)
  assert_eq(axis.styles.get(2), None)
  assert_eq(axis.styles.get(1000000), Some(5))
  assert_eq(axis.index_at(axis.offset(1048576) - 0.1), 1048576)
}

///|
test "compressed scrollbar reaches both endpoints of the full Excel row axis" {
  let axis = sheet_axis(1048576, 26.0, Json::null())
  let view = 600.0
  let last = axis.offset(axis.count) + 26.0 - view
  assert_eq(lazy_scroll(axis, 26.0, view, 0.0), 0.0)
  assert_eq(lazy_scroll(axis, 26.0, view, 8000000.0 - view), last)
  let target = axis.offset(1000000)
  let scroll = lazy_position(axis, 26.0, view, target)
  let resolved = lazy_scroll(axis, 26.0, view, scroll)
  assert_true((resolved - target).abs() < 0.001)
}

///|
test "sparse sheet axes clamp tiny dimensions, deduplicate indices, and bound lazy window size" {
  let axis = sheet_axis(
    10000,
    26.0,
    Json([[2, 1, -1], [2, 3, -1], [5, 0, -1], [6, 40, 2]]),
  )
  // Row 1 = 26, Row 2 = 12 (clamped from 3, deduplicated), Row 3 = 26, Row 4 = 26, Row 5 = 12, Row 6 = 40
  assert_eq(axis.offset(1), 26.0)
  assert_eq(axis.offset(2), 38.0)
  assert_eq(axis.offset(5), 102.0)
  assert_eq(axis.offset(6), 142.0)
  assert_eq(axis.styles.get(6), Some(2))
  let window = lazy_indices(axis, 0.0, 100000.0, 2)
  assert_true(window.length() <= MAX_LAZY_WINDOW_INDICES)
  assert_eq(window[0], 1)
  assert_eq(window[1], 2)
  // Negative frozen count and empty/negative axis counts must stay bounded and positive.
  let neg_frozen = lazy_indices(axis, 0.0, 500.0, -5)
  assert_true(neg_frozen.length() <= MAX_LAZY_WINDOW_INDICES)
  assert_true(neg_frozen.all(i => i >= 1))
  let empty_axis = sheet_axis(-3, 26.0, Json::null())
  assert_eq(lazy_indices(empty_axis, 0.0, 500.0, 2), [])
}

///|
test "implicit 2D merge interval tree resolves tall merges and cross-boundary overlaps" {
  let merges : Array[CellBounds] = [
    { row: 1, col: 1, row_end: 1000000, col_end: 1, },
    { row: 1, col: 2, row_end: 4, col_end: 4, },
  ]
  for row in 10..<=2009 {
    merges.push({ row, col: 3, row_end: row, col_end: 5, })
  }
  merges.sort_by((a, b) => {
    if a.row == b.row {
      a.col - b.col
    } else {
      a.row - b.row
    }
  })
  let tree = build_merge_tree(merges)
  assert_true(
    query_merge_point(merges, tree, 0, merges.length(), 500000, 1)
    is Some({ row: 1, col: 1, row_end: 1000000, col_end: 1, }),
  )
  assert_true(
    query_merge_point(merges, tree, 0, merges.length(), 1500, 4)
    is Some({ row: 1500, col: 3, row_end: 1500, col_end: 5, }),
  )
  assert_true(
    query_merge_point(merges, tree, 0, merges.length(), 1500, 6) is None,
  )
  let overlapping : Array[CellBounds] = []
  query_merge_overlaps(
    merges,
    tree,
    0,
    merges.length(),
    { row: 3, col: 3, row_end: 11, col_end: 4, },
    overlapping,
  )
  assert_eq(overlapping.length(), 3)
  assert_true(overlapping[0] is { row: 1, col: 2, row_end: 4, col_end: 4, })
  assert_true(overlapping[1] is { row: 10, col: 3, row_end: 10, col_end: 5, })
  assert_true(overlapping[2] is { row: 11, col: 3, row_end: 11, col_end: 5, })
}

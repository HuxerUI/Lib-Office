#include <huxerui/office/view.h>

#include <huxerui/huxerui.h>

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <numeric>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace huxerui::office {

namespace {

using namespace huxerui;

std::string FormatPct(float zoom) {
  return std::to_string(static_cast<int>(std::llround(zoom * 100.0F))) + "%";
}

std::string FormatNumShort(double v) {
  char buf[64];
  if (std::fabs(v - std::round(v)) < 1e-9 && std::fabs(v) < 1e12) {
    std::snprintf(buf, sizeof(buf), "%.0f", v);
  } else {
    std::snprintf(buf, sizeof(buf), "%.2f", v);
  }
  return buf;
}

View RenderWordTable(const OfficeTable& table, const ColorScheme& colors, float zoom) {
  Views rows_v;
  const std::size_t row_limit = std::min<std::size_t>(table.rows.size(), 200);
  for (std::size_t r = 0; r < row_limit; ++r) {
    const auto& row = table.rows[r];
    Views cells_v;
    for (const auto& cell : row.cells) {
      const std::string text = cell.is_merged_continuation ? std::string{} : cell.PlainText();
      const bool hdr = row.is_header_row || r == 0 || cell.is_header;
      cells_v.Add(
          Text(text)
              .Style(TextStyle{
                  Font::System(13.0F * zoom).WithWeight(hdr ? FontWeight::SemiBold : FontWeight::Regular),
                  colors.on_surface})
              .With(
                  Frame{.min_width = 110.0F * zoom, .max_width = 260.0F * zoom},
                  Padding(6.0F * zoom),
                  Background(hdr ? colors.surface_container_highest : colors.surface),
                  Border(colors.outline, 1.0F)));
    }
    rows_v.Add(Row { std::move(cells_v) });
  }
  return ScrollView(Column { std::move(rows_v) })
      .ScrollAxis(Axis::Horizontal)
      .With(CornerRadius(4.0F));
}

View RenderWordParagraph(const OfficeParagraph& p,
                         const ColorScheme& colors,
                         float zoom,
                         bool show_tracked,
                         bool is_selected,
                         bool is_search_hit) {
  float base = 14.0F;
  FontWeight weight = FontWeight::Regular;
  if (p.heading_level == 1) { base = 24.0F; weight = FontWeight::Bold; }
  else if (p.heading_level == 2) { base = 19.0F; weight = FontWeight::SemiBold; }
  else if (p.heading_level == 3) { base = 16.0F; weight = FontWeight::SemiBold; }
  else if (p.heading_level >= 4) { base = 15.0F; weight = FontWeight::Medium; }

  std::string display;
  if (p.list.has_value()) {
    display.append(static_cast<std::size_t>(p.list->level) * 2, ' ');
    display.append(p.list->is_ordered ? "1. " : "• ");
  }
  for (const auto& r : p.runs) {
    if (r.is_deletion) {
      if (show_tracked) display.append("[-").append(r.text).append("-]");
    } else if (r.is_insertion && show_tracked) {
      display.append("[+").append(r.text).append("+]");
    } else {
      display.append(r.text);
    }
  }
  for (const auto& m : p.math_expressions) {
    if (!display.empty()) display.push_back(' ');
    display.append("[Math: ").append(m).append("]");
  }

  const Color bg = is_search_hit
                       ? Color::Rgb(255, 243, 196)
                       : (is_selected ? colors.primary_container : Color::Transparent());

  return Text(display)
      .Style(TextStyle{Font::System(base * zoom).WithWeight(weight), colors.on_surface})
      .With(
          Padding(6.0F),
          Background(bg),
          CornerRadius(4.0F));
}

} // namespace

[[huxerui::composable]]
huxerui::View WordOutlineView(OfficeController controller) {
  const auto& colors = UseTheme().colors;
  const auto outline = controller.WordOutline();
  const std::size_t selected = controller.SelectedBlockIndex();

  Views items;
  items.Add(Text("Document Outline", TextRole::Title)
                .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), colors.on_surface}));
  items.Add(Divider());

  if (outline.empty()) {
    items.Add(Text("No headings in document.")
                  .Style(TextStyle{Font::System(12.0F), colors.on_surface_variant}));
  } else {
    for (const auto& h : outline) {
      const bool active = (h.block_index == selected);
      const std::string indent(static_cast<std::size_t>(std::max<std::uint32_t>(1, h.level) - 1) * 2, ' ');
      items.Add(
          Button(indent + h.title)
              .OnClick([controller, idx = h.block_index] {
                controller.SelectBlock(idx);
              })
              .With(Background(active ? colors.primary_container : Color::Transparent()),
                    CornerRadius(4.0F)));
    }
  }

  return ScrollView(
      Column { std::move(items) }
          .With(Spacing(4.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .With(Frame{.width = 210.0F}, Background(colors.surface_container_low), ScrollBar());
}

[[huxerui::composable]]
huxerui::View WordCanvasView(OfficeController controller, WordViewOptions options) {
  const auto& colors = UseTheme().colors;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->Word()) {
    return Column { Text("No Word document loaded.") }.With(Padding(24.0F), Grow());
  }

  const WordDocument& word = *doc->Word();
  const float zoom = controller.Zoom();
  const bool page_mode = (controller.WordMode() == WordLayoutMode::PageLayout);
  const bool show_tracked = controller.ShowTrackedChanges();
  const std::size_t sel_block = controller.SelectedBlockIndex();
  const auto matches = controller.SearchMatches();

  auto edit_buf = UseState(TextEditingValue::FromText(""));
  auto edit_block_key = UseState<std::size_t>(static_cast<std::size_t>(-1));
  auto edit_rev_key = UseState<std::uint64_t>(0);

  // Sync active paragraph editor when selection or revision changes
  const std::uint64_t rev = controller.Revision();
  if (options.editable && sel_block < word.blocks.size() &&
      word.blocks[sel_block].kind == BlockKind::Paragraph &&
      (edit_block_key != sel_block || edit_rev_key != rev)) {
    edit_buf = TextEditingValue::FromText(word.blocks[sel_block].paragraph.PlainText());
    edit_block_key = sel_block;
    edit_rev_key = rev;
  }

  // Build owned snapshots for VirtualList (builder executes after WordCanvasView returns)
  std::vector<std::size_t> indices(word.blocks.size());
  std::iota(indices.begin(), indices.end(), 0);

  auto blocks = std::make_shared<std::vector<DocumentBlock>>(word.blocks);
  auto hit_blocks = std::make_shared<std::unordered_set<std::size_t>>();
  hit_blocks->reserve(matches.size());
  for (const auto& m : matches) {
    hit_blocks->insert(m.block_index);
  }

  View block_list = VirtualList(
      indices,
      [blocks, hit_blocks, colors, zoom, show_tracked, sel_block, page_mode, options, controller](
          std::size_t idx) -> View {
        const auto& blk = (*blocks)[idx];
        const bool is_hit = hit_blocks->contains(idx);
        View content = Divider();
        if (blk.kind == BlockKind::Paragraph) {
          if (options.editable) {
            content = Row {
              RenderWordParagraph(blk.paragraph, colors, zoom, show_tracked, idx == sel_block, is_hit)
                  .With(Grow()),
              Button(idx == sel_block ? "Editing" : "Edit").OnClick([controller, idx] {
                controller.SelectBlock(idx);
              }),
            }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center));
          } else {
            content = RenderWordParagraph(blk.paragraph, colors, zoom, show_tracked, idx == sel_block, is_hit);
          }
        } else if (blk.kind == BlockKind::Table) {
          content = RenderWordTable(blk.table, colors, zoom);
        } else if (blk.kind == BlockKind::TextBox) {
          Views tb;
          for (const auto& p : blk.textbox_paragraphs) {
            tb.Add(RenderWordParagraph(p, colors, zoom, show_tracked, false, false));
          }
          content = Column { std::move(tb) }
                        .With(Spacing(4.0F), Padding(10.0F), Background(colors.surface_container_low),
                              Border(colors.outline, 1.0F), CornerRadius(6.0F));
        } else if (blk.kind == BlockKind::PageBreak) {
          content = Row {
            Divider().With(Grow()),
            Text("Page Break").Style(TextStyle{Font::System(11.0F), colors.on_surface_variant}),
            Divider().With(Grow()),
          }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center));
        }

        if (page_mode) {
          return Row {
            Spacer(),
            Column { content }.With(
                Frame{.width = options.page_width * zoom},
                Padding(18.0F * zoom),
                Background(colors.surface),
                Border(colors.outline, 1.0F)),
            Spacer(),
          }.Key(idx);
        }
        return Column { content }.With(Padding(8.0F)).Key(idx);
      }).EstimatedItemExtent(56.0F).With(Grow(), ScrollBar());

  Views root;
  // Live paragraph editor bar (WPS inline block editing + add paragraph / heading)
  if (options.editable) {
    root.Add(
        Row {
          Text("Block #" + std::to_string(sel_block + 1))
              .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), colors.primary}),
          TextField(edit_buf)
              .Placeholder("Edit selected paragraph text and press Enter...")
              .OnChanged([edit_buf](const TextEditingValue& v) { edit_buf = v; })
              .OnSubmitted([controller, sel_block, edit_buf] {
                controller.EditParagraphText(sel_block, edit_buf->text);
              })
              .With(Grow()),
          Button("Apply").OnClick([controller, sel_block, edit_buf] {
            controller.EditParagraphText(sel_block, edit_buf->text);
          }),
          Button("+ Para").OnClick([controller] {
            controller.AddParagraph("New paragraph text", 0);
          }),
          Button("+ H2").OnClick([controller] {
            controller.AddParagraph("New Section Heading", 2);
          }),
        }.With(
            Spacing(8.0F),
            Padding(8.0F),
            Background(colors.surface_container_low),
            Border(colors.outline, 1.0F),
            CrossAlign(CrossAxisAlignment::Center)));
  }

  root.Add(
      Column { block_list }
          .With(Grow(), Background(page_mode ? colors.surface_container_highest : colors.surface)));

  return Column { std::move(root) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View SpreadsheetFormulaBar(OfficeController controller, bool editable) {
  const auto& colors = UseTheme().colors;
  const CellSelection sel = controller.ActiveCellSelection();
  const std::string addr = sel.Address();
  const std::string formula_text = controller.ActiveFormulaBarText();
  const std::uint64_t rev = controller.Revision();

  auto input_val = UseState(TextEditingValue::FromText(formula_text));
  auto synced_addr = UseState(std::string(addr));
  auto synced_rev = UseState(std::uint64_t{rev});

  const std::string& prev_addr = synced_addr;
  if (prev_addr != addr || synced_rev != rev) {
    input_val = TextEditingValue::FromText(formula_text);
    synced_addr = addr;
    synced_rev = rev;
  }

  return Row {
    Text(addr)
        .Style(TextStyle{Font::Monospace(13.0F).WithWeight(FontWeight::Bold), colors.primary})
        .With(Frame{.width = 72.0F}, Padding(6.0F), Background(colors.surface),
              Border(colors.outline, 1.0F), CornerRadius(4.0F)),
    Text("fx").Style(TextStyle{Font::Monospace(13.0F).WithWeight(FontWeight::SemiBold), colors.on_surface_variant}),
    TextField(input_val)
        .Placeholder("Enter value or formula (e.g. =SUM(B2:B10), =B2*1.15)...")
        .OnChanged([input_val](const TextEditingValue& v) { input_val = v; })
        .OnSubmitted([controller, input_val] {
          controller.CommitFormulaBar(input_val->text);
        })
        .With(Grow(), Enabled{editable}),
    Button("Commit").OnClick([controller, input_val] {
      controller.CommitFormulaBar(input_val->text);
    }).With(Enabled{editable}),
    Button("+ Row").OnClick([controller] {
      controller.InsertRowAtSelection();
    }).With(Enabled{editable}),
  }.With(
      Spacing(8.0F),
      Padding(6.0F),
      Background(colors.surface_container_low),
      Border(colors.outline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View SpreadsheetGridView(OfficeController controller, SpreadsheetViewOptions options) {
  const auto& colors = UseTheme().colors;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->WorkbookData() || doc->WorkbookData()->sheets.empty()) {
    return Column { Text("No workbook loaded.") }.With(Padding(24.0F), Grow());
  }

  const auto& sheets = doc->WorkbookData()->sheets;
  const std::size_t s_idx = std::min(controller.ActiveSheetIndex(), sheets.size() - 1);
  const Worksheet& ws = sheets[s_idx];
  const float zoom = controller.Zoom();
  const CellSelection sel = controller.ActiveCellSelection();
  const bool gridlines = controller.ShowGridLines();

  const std::uint32_t total_rows = std::max(options.min_display_rows, ws.max_row + 10);
  const std::uint32_t total_cols = std::min<std::uint32_t>(
      std::max(options.min_display_cols, ws.max_col + 2), 32);

  // Build owned snapshot and O(1) lookup table row_index -> vector offset for virtualized rendering
  auto rows_snapshot = std::make_shared<std::vector<SheetRow>>(ws.rows);
  auto row_lookup = std::make_shared<std::unordered_map<std::uint32_t, std::size_t>>();
  row_lookup->reserve(rows_snapshot->size());
  for (std::size_t i = 0; i < rows_snapshot->size(); ++i) {
    (*row_lookup)[(*rows_snapshot)[i].row_index] = i;
  }

  const float col_w = options.default_col_width * zoom;
  const float row_h = options.row_height * zoom;
  const float rh_w = options.row_header_width * zoom;
  const Color border_col = gridlines ? colors.outline : Color::Transparent();

  // Column header bar (A, B, C, ...)
  Views col_headers;
  col_headers.Add(
      Text("")
          .With(Frame{.width = rh_w, .height = row_h},
                Background(colors.surface_container_highest), Border(colors.outline, 1.0F)));
  for (std::uint32_t c = 1; c <= total_cols; ++c) {
    const bool col_active = (c == sel.anchor_col);
    col_headers.Add(
        Text(CellAddress::ColumnToLetters(c))
            .Align(TextAlign::Center)
            .Style(TextStyle{Font::System(12.0F * zoom).WithWeight(FontWeight::SemiBold),
                             col_active ? colors.primary : colors.on_surface_variant})
            .With(Frame{.width = col_w, .height = row_h},
                  Padding(4.0F),
                  Background(col_active ? colors.primary_container : colors.surface_container_highest),
                  Border(colors.outline, 1.0F)));
  }

  std::vector<std::uint32_t> row_numbers(total_rows);
  std::iota(row_numbers.begin(), row_numbers.end(), 1);

  View virtual_rows = VirtualList(
      row_numbers,
      [rows_snapshot, row_lookup, sel, total_cols, colors, zoom, col_w, row_h, rh_w, border_col, controller](
          std::uint32_t rnum) -> View {
        const SheetRow* row_ptr = nullptr;
        if (auto it = row_lookup->find(rnum); it != row_lookup->end()) {
          row_ptr = &(*rows_snapshot)[it->second];
        }

        Views cells;
        const bool row_active = (rnum == sel.anchor_row);
        cells.Add(
            Text(std::to_string(rnum))
                .Align(TextAlign::Center)
                .Style(TextStyle{Font::System(12.0F * zoom).WithWeight(FontWeight::Medium),
                                 row_active ? colors.primary : colors.on_surface_variant})
                .With(Frame{.width = rh_w, .height = row_h},
                      Padding(4.0F),
                      Background(row_active ? colors.primary_container : colors.surface_container_highest),
                      Border(colors.outline, 1.0F)));

        for (std::uint32_t c = 1; c <= total_cols; ++c) {
          std::string text;
          bool is_numeric = false;
          bool is_error = false;
          if (row_ptr) {
            for (const auto& cell : row_ptr->cells) {
              if (cell.col == c) {
                text = std::string(cell.DisplayText());
                is_numeric = cell.numeric_value.has_value();
                is_error = (cell.type == CellValueType::Error);
                break;
              }
            }
          }
          const bool selected = (rnum == sel.anchor_row && c == sel.anchor_col);
          const Color cell_bg = selected ? colors.primary_container
                                         : (rnum == 1 ? colors.surface_container_low : colors.surface);
          const Color fg = is_error ? colors.error : colors.on_surface;

          cells.Add(
              Button(text.empty() ? " " : text)
                  .OnClick([controller, rnum, c] {
                    controller.SelectCell(rnum, c);
                  })
                  .With(Frame{.width = col_w, .height = row_h},
                        Background(cell_bg),
                        Border(selected ? colors.primary : border_col, selected ? 2.0F : 1.0F)));
          (void)is_numeric;
          (void)fg;
        }

        return Row { std::move(cells) }.Key(rnum);
      }).ItemExtent(row_h).With(Grow(), ScrollBar());

  return ScrollView(
      Column {
        Row { std::move(col_headers) },
        virtual_rows,
      }.With(Frame{.width = rh_w + col_w * static_cast<float>(total_cols)}, Grow()))
      .ScrollAxis(Axis::Horizontal)
      .With(Grow());
}

[[huxerui::composable]]
huxerui::View SpreadsheetTabBar(OfficeController controller, bool allow_add) {
  const auto& colors = UseTheme().colors;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->WorkbookData()) return Row {};

  const auto& sheets = doc->WorkbookData()->sheets;
  const std::size_t active = controller.ActiveSheetIndex();

  Views tabs;
  for (std::size_t i = 0; i < sheets.size(); ++i) {
    const std::string label =
        sheets[i].name + (sheets[i].visibility != SheetVisibility::Visible ? " (Hidden)" : "");
    tabs.Add(Chip(label, i == active).OnChanged([controller, i](bool) {
      controller.SetActiveSheet(i);
    }));
  }
  if (allow_add) {
    tabs.Add(Button("+ Sheet").OnClick([controller] {
      controller.AddSheet({});
    }));
  }
  return Row { std::move(tabs) }
      .With(Spacing(6.0F), Padding(6.0F), Background(colors.surface_container_low),
            Border(colors.outline, 1.0F), CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View SlideThumbnailListView(OfficeController controller, bool editable) {
  const auto& colors = UseTheme().colors;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData()) return Column {};

  const auto& slides = doc->PresentationData()->slides;
  const std::size_t active = controller.ActiveSlideIndex();

  Views thumbs;
  if (editable) {
    thumbs.Add(
        Row {
          Button("+ Slide").OnClick([controller] { controller.AddSlide(); }),
          Button("↑").OnClick([controller] { controller.MoveActiveSlide(-1); }),
          Button("↓").OnClick([controller] { controller.MoveActiveSlide(1); }),
          Button("×").OnClick([controller] { controller.DeleteActiveSlide(); })
              .With(Enabled{slides.size() > 1}),
        }.With(Spacing(4.0F)));
    thumbs.Add(Divider());
  }

  for (std::size_t i = 0; i < slides.size(); ++i) {
    const auto& sl = slides[i];
    const bool selected = (i == active);
    const std::string title = sl.title.empty() ? ("Slide " + std::to_string(sl.index)) : sl.title;
    thumbs.Add(
        Column {
          Text(std::to_string(sl.index) + (sl.hidden ? " (Hidden)" : ""))
              .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), colors.on_surface_variant}),
          Button(title)
              .OnClick([controller, i] { controller.SetActiveSlide(i); })
              .With(Frame{.min_height = 68.0F},
                    Background(selected ? colors.primary_container : colors.surface),
                    Border(selected ? colors.primary : colors.outline, selected ? 2.0F : 1.0F),
                    CornerRadius(6.0F)),
        }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch)));
  }

  return ScrollView(
      Column { std::move(thumbs) }
          .With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .With(Frame{.width = 210.0F}, Background(colors.surface_container_low), ScrollBar());
}

[[huxerui::composable]]
huxerui::View SlideStageView(OfficeController controller, bool editable) {
  const auto& colors = UseTheme().colors;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) {
    return Column { Text("No slides in presentation.") }.With(Padding(24.0F), Grow());
  }

  const auto& pres = *doc->PresentationData();
  const std::size_t idx = std::min(controller.ActiveSlideIndex(), pres.slides.size() - 1);
  const Slide& slide = pres.slides[idx];
  const float zoom = controller.Zoom();
  const std::uint64_t rev = controller.Revision();

  std::string body_joined;
  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::Body || el.kind == SlideElementKind::TextBox) {
      if (!body_joined.empty()) body_joined.push_back('\n');
      body_joined.append(el.PlainText());
    }
  }

  auto title_val = UseState(TextEditingValue::FromText(slide.title));
  auto body_val = UseState(TextEditingValue::FromText(body_joined));
  auto synced_idx = UseState(std::size_t{idx});
  auto synced_rev = UseState(std::uint64_t{rev});

  if (synced_idx != idx || synced_rev != rev) {
    title_val = TextEditingValue::FromText(slide.title);
    body_val = TextEditingValue::FromText(body_joined);
    synced_idx = idx;
    synced_rev = rev;
  }

  Views stage_items;
  if (editable) {
    stage_items.Add(
        TextField(title_val)
            .Label("Slide Title")
            .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
            .OnSubmitted([controller, title_val] { controller.EditActiveSlideTitle(title_val->text); }));
    stage_items.Add(
        TextField(body_val)
            .Label("Slide Body")
            .LineLimits(TextFieldLineLimits::MultiLine(4, 10))
            .OnChanged([body_val](const TextEditingValue& v) { body_val = v; }));
    stage_items.Add(
        Row {
          Spacer(),
          Button("Apply Slide Edits").OnClick([controller, title_val, body_val] {
            controller.EditActiveSlideTitle(title_val->text);
            controller.EditActiveSlideBody(body_val->text);
          }),
        });
  } else {
    stage_items.Add(
        Text(slide.title).Style(TextStyle{Font::System(26.0F * zoom).WithWeight(FontWeight::Bold), colors.on_surface}));
    stage_items.Add(Divider());
    stage_items.Add(Text(body_joined).Style(TextStyle{Font::System(16.0F * zoom), colors.on_surface}));
  }

  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::Table && el.table) {
      stage_items.Add(RenderWordTable(*el.table, colors, zoom));
    }
  }

  const float stage_w = std::clamp(static_cast<float>(pres.slide_width_pt) * 0.78F * zoom, 420.0F, 1280.0F);
  const float stage_h = std::clamp(static_cast<float>(pres.slide_height_pt) * 0.78F * zoom, 280.0F, 760.0F);

  return ScrollView(
      Row {
        Spacer(),
        Column { std::move(stage_items) }.With(
            Frame{.width = stage_w, .min_height = stage_h},
            Spacing(12.0F),
            Padding(24.0F),
            Background(colors.surface),
            Border(colors.outline, 1.5F),
            CornerRadius(8.0F),
            CrossAlign(CrossAxisAlignment::Stretch)),
        Spacer(),
      }.With(Padding(24.0F)))
      .With(Grow(), Background(colors.surface_container_highest), ScrollBar());
}

[[huxerui::composable]]
huxerui::View SlideNotesView(OfficeController controller, bool editable) {
  const auto& colors = UseTheme().colors;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) return Row {};

  const std::size_t idx =
      std::min(controller.ActiveSlideIndex(), doc->PresentationData()->slides.size() - 1);
  const std::string notes = doc->PresentationData()->slides[idx].NotesText();
  const std::uint64_t rev = controller.Revision();

  auto notes_val = UseState(TextEditingValue::FromText(notes));
  auto synced_idx = UseState(std::size_t{idx});
  auto synced_rev = UseState(std::uint64_t{rev});

  if (synced_idx != idx || synced_rev != rev) {
    notes_val = TextEditingValue::FromText(notes);
    synced_idx = idx;
    synced_rev = rev;
  }

  return Row {
    Text("Speaker Notes")
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), colors.on_surface_variant}),
    TextField(notes_val)
        .Placeholder("Click to add speaker notes...")
        .OnChanged([notes_val](const TextEditingValue& v) { notes_val = v; })
        .OnSubmitted([controller, notes_val] { controller.EditActiveSlideNotes(notes_val->text); })
        .With(Grow(), Enabled{editable}),
    Button("Save Notes").OnClick([controller, notes_val] {
      controller.EditActiveSlideNotes(notes_val->text);
    }).With(Enabled{editable}),
  }.With(
      Spacing(8.0F),
      Padding(8.0F),
      Background(colors.surface_container_low),
      Border(colors.outline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeSearchBar(OfficeController controller) {
  const auto& colors = UseTheme().colors;
  auto query = UseState(TextEditingValue::FromText(controller.SearchQuery()));
  const auto matches = controller.SearchMatches();
  const std::size_t active = controller.ActiveSearchMatchIndex();

  const std::string badge =
      matches.empty() ? "0 matches"
                      : (std::to_string(active + 1) + " / " + std::to_string(matches.size()));

  return Row {
    TextField(query)
        .Placeholder("Find in document...")
        .OnChanged([controller, query](const TextEditingValue& v) {
          query = v;
          controller.SetSearchQuery(v.text);
        })
        .OnSubmitted([controller] { controller.NextSearchMatch(); })
        .With(Frame{.width = 240.0F}),
    Text(badge).Style(TextStyle{Font::System(12.0F), colors.on_surface_variant}),
    Button("Prev").OnClick([controller] { controller.PrevSearchMatch(); }).With(Enabled{!matches.empty()}),
    Button("Next").OnClick([controller] { controller.NextSearchMatch(); }).With(Enabled{!matches.empty()}),
    Button("Clear").OnClick([controller, query] {
      query = TextEditingValue::FromText("");
      controller.SetSearchQuery({});
    }).With(Enabled{!query->text.empty()}),
  }.With(
      Spacing(6.0F),
      Padding(6.0F),
      Background(colors.surface_container_low),
      Border(colors.outline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeStatusBar(OfficeController controller) {
  const auto& colors = UseTheme().colors;
  const DocumentStats st = controller.Stats();
  const DocumentFormat fmt = controller.Format();

  std::string left_info = std::string(FormatName(fmt)) +
                          (controller.IsDirty() ? " (Modified)" : " (Saved)");
  std::string mid_info;
  if (fmt == DocumentFormat::Docx) {
    mid_info = std::to_string(st.paragraph_count) + " paragraphs · " +
               std::to_string(st.table_count) + " tables · " + std::to_string(st.word_count) + " words";
  } else if (fmt == DocumentFormat::Xlsx) {
    const auto m = controller.ActiveSelectionMetrics();
    mid_info = std::to_string(st.sheet_count) + " sheets · " + std::to_string(st.cell_count) + " cells";
    if (m.numeric_count > 0) {
      mid_info += " · SUM=" + FormatNumShort(m.sum) + " AVG=" + FormatNumShort(m.average) +
                  " COUNT=" + std::to_string(m.numeric_count);
    }
  } else if (fmt == DocumentFormat::Pptx) {
    mid_info = "Slide " + std::to_string(controller.ActiveSlideIndex() + 1) + " / " +
               std::to_string(st.slide_count);
  }

  return Row {
    Text(left_info).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), colors.primary}),
    Text(mid_info).Style(TextStyle{Font::System(12.0F), colors.on_surface_variant}),
    Spacer(),
    Button("-").OnClick([controller] { controller.ZoomOut(); }),
    Text(FormatPct(controller.Zoom()))
        .Style(TextStyle{Font::Monospace(12.0F), colors.on_surface}),
    Button("+").OnClick([controller] { controller.ZoomIn(); }),
    Button("100%").OnClick([controller] { controller.ResetZoom(); }),
  }.With(
      Spacing(8.0F),
      Padding(6.0F),
      Background(colors.surface_container_highest),
      Border(colors.outline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeInspectorView(OfficeController controller) {
  const auto& colors = UseTheme().colors;
  auto tab = UseState<std::size_t>(0);
  const OfficeDocument* doc = controller.Document();

  Views body;
  if (!doc) {
    body.Add(Text("No document selected."));
  } else if (tab == 0) {
    // Info + Comments + Tracked changes
    const auto& meta = doc->Metadata();
    body.Add(Text("Title: " + (meta.title.empty() ? "-" : meta.title))
                 .Style(TextStyle{Font::System(13.0F), colors.on_surface}));
    body.Add(Text("Author: " + (meta.creator.empty() ? "-" : meta.creator))
                 .Style(TextStyle{Font::System(12.0F), colors.on_surface_variant}));
    body.Add(Text("Producer: " + std::string(ProducerName(doc->Producer().producer)))
                 .Style(TextStyle{Font::System(12.0F), colors.on_surface_variant}));
    body.Add(Divider());
    if (const WordDocument* w = doc->Word()) {
      if (!w->tracked_changes.empty()) {
        body.Add(Text("Tracked Changes (" + std::to_string(w->tracked_changes.size()) + ")")
                     .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), colors.primary}));
        body.Add(
            Row {
              Button("Accept All").OnClick([controller] { controller.AcceptAllTrackedChanges(); }),
              Button("Reject All").OnClick([controller] { controller.RejectAllTrackedChanges(); }),
            }.With(Spacing(6.0F)));
      }
      if (!w->comments.empty()) {
        body.Add(Text("Comments (" + std::to_string(w->comments.size()) + ")")
                     .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), colors.on_surface}));
        for (const auto& c : w->comments) {
          body.Add(
              Column {
                Text(c.author.empty() ? "Reviewer" : c.author)
                    .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), colors.primary}),
                Text(c.text).Style(TextStyle{Font::System(12.0F), colors.on_surface}),
              }.With(Padding(8.0F), Background(colors.surface), Border(colors.outline, 1.0F),
                     CornerRadius(6.0F)));
        }
      }
    }
  } else if (tab == 1) {
    body.Add(
        Text(controller.ExportMarkdown({.include_frontmatter = true}))
            .Style(TextStyle{Font::Monospace(12.0F), colors.on_surface}));
  } else if (tab == 2) {
    const auto chunks = controller.BuildLlmChunks({.max_chars = 1200});
    body.Add(
        Text(DocumentChunker::ToJson(chunks, true))
            .Style(TextStyle{Font::Monospace(11.5F), colors.on_surface}));
  } else {
    body.Add(
        Text(controller.ExportJson({.pretty = true}))
            .Style(TextStyle{Font::Monospace(11.5F), colors.on_surface}));
  }

  return Column {
    Row {
      Chip("Info", tab == 0).OnChanged([tab](bool) { tab = 0; }),
      Chip("MD", tab == 1).OnChanged([tab](bool) { tab = 1; }),
      Chip("LLM", tab == 2).OnChanged([tab](bool) { tab = 2; }),
      Chip("JSON", tab == 3).OnChanged([tab](bool) { tab = 3; }),
    }.With(Spacing(4.0F), Padding(8.0F)),
    Divider(),
    ScrollView(
        Column { std::move(body) }
            .With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), ScrollBar()),
  }.With(Frame{.width = 300.0F}, Background(colors.surface_container_low),
         Border(colors.outline, 1.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View OfficeView(OfficeController controller, OfficeViewOptions options) {
  const DocumentFormat fmt = controller.Format();
  if (fmt == DocumentFormat::Docx) {
    return WordCanvasView(controller, options.word);
  }
  if (fmt == DocumentFormat::Xlsx) {
    return Column {
      SpreadsheetFormulaBar(controller, options.spreadsheet.editable),
      SpreadsheetGridView(controller, options.spreadsheet),
      SpreadsheetTabBar(controller, options.spreadsheet.editable),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }
  if (fmt == DocumentFormat::Pptx) {
    Views center;
    center.Add(SlideStageView(controller, options.presentation.editable));
    if (options.presentation.show_notes && controller.ShowSpeakerNotes()) {
      center.Add(SlideNotesView(controller, options.presentation.editable));
    }
    Views body;
    if (options.presentation.show_thumbnails) {
      body.Add(SlideThumbnailListView(controller, options.presentation.editable));
    }
    body.Add(Column { std::move(center) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
    return Row { std::move(body) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }
  return Column {
    Text("Open or create a Word (.docx), Spreadsheet (.xlsx), or Presentation (.pptx) document.")
  }.With(Padding(24.0F), Grow());
}

} // namespace huxerui::office

# Tool Profiles & TDQS Consolidation Map

This document describes the **tool exposure profiles** and the **tool consolidation** introduced to improve the Glama TDQS score (Tool Description Quality Score).

## Why

The Glama evaluation (`https://glama.ai/mcp/servers/az-coder-123/excel-mcp`) scored the server **TDQS 2.3/5 (C)**:

| Sub-score | Before | Problem |
|-----------|--------|---------|
| Disambiguation | 2/5 | Heavy functional overlap — 5 generic formatting tools, 6 duplicate-handling tools, 4 near-synonym formula tools, multiple currency formats |
| Tool Count | 1/5 | 129 tools vastly exceeds the ~15-tool usability norm |
| Naming Consistency | 4/5 | `excel_vlookup`, `excel_index_match`, `excel_health_check` deviated from `verb_noun` |
| Completeness | 4/5 | Missing: remove data validation, list conditional formatting rules |

## The two levers

### 1. Consolidation (129 → 103 tools)

Overlapping tools were merged into single well-parameterized tools:

| Canonical tool | Replaces | How |
|----------------|----------|-----|
| `excel_format_cells` | `excel_set_cell_format`, `excel_set_range_format` | startCell + optional endCell |
| `excel_set_font_style` | + `excel_set_font_name_size`, `excel_set_font_color` | flat params (fontName, fontSize, fontColor) |
| `excel_set_alignment` | + `excel_center_text` | horizontal:"center" + vertical:"middle" |
| `excel_set_border` | + `excel_apply_all_borders`, `excel_apply_outline_border` | `preset`: all / outline / custom |
| `excel_set_fill` | `excel_set_background_color`, `excel_set_gradient_fill` | `fillType`: solid / gradient |
| `excel_set_number_format` | `excel_apply_currency_format`, `excel_apply_percentage_format`, `excel_apply_date_format`, `excel_show_zeros_instead_of_empty` | presets + custom format codes |
| `excel_accounting_format` | `excel_vnd_currency_format`, `excel_negative_red_format` | `currencySymbol` (e.g. "₫"), `showNegativeInRed` |
| `excel_apply_table_style` / `excel_format_worksheet` | `excel_apply_header_style`, `excel_apply_title_style` | covered by presets |
| `excel_manage_duplicates` | `excel_find_duplicates`, `excel_count_unique_values`, `excel_highlight_duplicates`, `excel_get_duplicate_info`, `excel_get_unique_values`, `excel_remove_duplicates` | `action`: find/count/highlight/info/unique/remove |
| `excel_apply_lookup` | `excel_vlookup`, `excel_index_match` | `lookupType`: vlookup / indexMatch |
| `excel_analyze_formula` | + `excel_explain_formula` | `includeExplanation` (default true) |
| `excel_trace_references` | `excel_get_dependencies`, `excel_trace_precedents`, `excel_trace_dependents` | `direction`: precedents/dependents/both |
| `excel_audit_formulas` | + `excel_check_circular` | audit now includes the circular-reference scan |
| `excel_add_conditional_format` | `excel_add_data_bar`, `excel_add_color_scale`, `excel_add_icon_set` | `ruleType`: dataBar/colorScale/iconSet (+ color params) |

Renames for naming consistency: `excel_health_check` → `excel_check_server_health`, `excel_calculate_formula` → `excel_recalculate_formulas`.

Completeness additions: `excel_remove_data_validation`, `excel_list_conditional_formats`.

### 2. Tool profiles (`MCP_TOOL_PROFILE`)

The registry stays at 103 tools, but only the active profile is **advertised** via MCP `tools/list`:

| Profile | Advertised | Contents |
|---------|-----------|----------|
| `minimal` *(default)* | 23 | health, full workbook & worksheet CRUD (open/create/save/close, list/add/rename/delete sheets), insert/delete rows, read/write/sort, format_cells, column stats, filter, duplicates, CSV I/O, add_chart |
| `standard` | ~72 | everything above + worksheets, formatting, charts, conditional formats (including list), comments/validation (including remove), pivot, analysis, accounting essentials |
| `full` | all 103 | + protection suite, corporate finance (NPV/IRR/depreciation/tax/aging/amortization), formula auditing, layout extras |

## Backward compatibility

- **Legacy aliases** — old names (`excel_vlookup`, `excel_find_duplicates`, `excel_add_data_bar`, `excel_center_text`, …) still execute with identical behavior through `LEGACY_TOOL_ALIASES` in `src/tools/tool-profiles.ts`. They are simply not advertised anymore.
- **Retired tools** — tools that cannot be aliased 1:1 (`excel_vnd_currency_format`, `excel_apply_header_style`, …) return an actionable error naming their replacement (see `RETIRED_TOOL_SUGGESTIONS`).
- **Flat params fix** — `excel_set_font_style` / `excel_set_alignment` / `excel_set_border` previously advertised flat parameters but their handlers expected an `options` object (so schema-conformant calls failed). Handlers now read the advertised flat parameters.

## Verifying locally

```bash
# default (minimal) — advertises 23 core tools
npm start

# broad coverage (~72 tools)
MCP_TOOL_PROFILE=standard npm start

# all 103 tools
MCP_TOOL_PROFILE=full npm start
```

Profile integrity is covered by `tests/tool-profiles.test.ts` (membership validity, nesting, alias execution, naming conventions).

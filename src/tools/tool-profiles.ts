/**
 * Tool Profiles - curated tool exposure sets for MCP clients
 * Single Responsibility: decide which tools are advertised via MCP ListTools
 * and translate legacy (consolidated) tool names to their canonical targets.
 *
 * Rationale (Glama TDQS "Tool Count 1/5"): a flat list of 100+ tools is
 * unusable for LLM agents. The full registry stays executable, but only the
 * active profile is advertised. Configure via MCP_TOOL_PROFILE:
 *   - minimal  (20 tools, default): lean everyday read/write/format/analyze set
 *   - standard (~72 tools): broad coverage minus niche suites
 *   - full     (all 103 tools): finance suite, protection, formula auditing, etc.
 */

import { ToolDefinition, ToolProfile } from '../types/index.js';
import { TOOL_DEFINITIONS } from './definitions/index.js';

/** Environment variable used to select the active profile. */
export const TOOL_PROFILE_ENV_VAR = 'MCP_TOOL_PROFILE';

export const DEFAULT_TOOL_PROFILE: ToolProfile = 'minimal';

/**
 * Minimal profile (default): the lean 23-tool set covering full workbook and
 * worksheet CRUD, row insertion/deletion, cell/range read/write/sort,
 * general-purpose formatting, analysis, duplicates, CSV I/O, and charting with
 * zero overlapping wrappers (aligned with Glama TDQS norms).
 */
const MINIMAL_TOOLS: ReadonlySet<string> = new Set([
  'excel_check_server_health',
  'excel_open_workbook',
  'excel_create_workbook',
  'excel_save_workbook',
  'excel_close_workbook',
  'excel_list_worksheets',
  'excel_add_worksheet',
  'excel_rename_worksheet',
  'excel_delete_worksheet',
  'excel_insert_rows',
  'excel_delete_rows',
  'excel_read_cell',
  'excel_read_range',
  'excel_write_cell',
  'excel_write_batch',
  'excel_sort_range',
  'excel_format_cells',
  'excel_get_column_stats',
  'excel_filter_data',
  'excel_manage_duplicates',
  'excel_import_csv',
  'excel_export_csv',
  'excel_add_chart',
]);

/**
 * Profile-scoped description overrides for `minimal` so advertised tools never
 * reference sibling tools that are only advertised in `standard` or `full`.
 */
export const MINIMAL_DESCRIPTION_OVERRIDES: Readonly<Record<string, string>> = {
  excel_read_cell:
    'Read a single cell\'s value and data type (string, number, boolean, date, formula, or error) without modifying the sheet. For a rectangular block of cells use excel_read_range.',
  excel_add_worksheet:
    'Add a new blank worksheet with the given name to an opened workbook in memory. Fails if a sheet with that name already exists; call excel_list_worksheets first to inspect existing names.',
  excel_insert_rows:
    'Insert one or more blank rows above startRow, shifting existing rows downward in memory. Counterpart: excel_delete_rows.',
  excel_format_cells:
    'Apply style attributes (font, fill, border, alignment, wrapText, numberFormat) to one cell or a rectangular range in memory. Omit endCell to format only startCell.',
  excel_add_chart:
    'Insert a chart (column, bar, line, pie, doughnut, area, scatter, or radar) visualizing a rectangular data range, anchored at targetCell in memory.',
  excel_get_column_stats:
    'Compute read-only statistics for one column: count, sum, min, max, mean, median, and standard deviation (ignoring empty and non-numeric cells). To filter rows by conditions use excel_filter_data.',
  excel_filter_data:
    'Query rows in a range matching column/operator/value conditions and return matching rows read-only without modifying the sheet. To reorder rows in place use excel_sort_range.',
};

/**
 * Standard profile (default): full breadth across every domain while leaving
 * niche/one-off suites (protection, corporate finance, formula auditing,
 * layout extras) to the `full` profile.
 */
const STANDARD_TOOLS: ReadonlySet<string> = new Set([
  // System
  'excel_check_server_health',
  // Workbook lifecycle
  'excel_open_workbook',
  'excel_create_workbook',
  'excel_save_workbook',
  'excel_close_workbook',
  'excel_export_worksheet_to_new_file',
  'excel_get_workbook_context',
  // Cells & ranges
  'excel_read_cell',
  'excel_read_range',
  'excel_write_cell',
  'excel_write_batch',
  'excel_get_cell_info',
  'excel_copy_range',
  'excel_find_replace',
  'excel_sort_range',
  'excel_recalculate_formulas',
  // Worksheets & structure
  'excel_list_worksheets',
  'excel_add_worksheet',
  'excel_delete_worksheet',
  'excel_rename_worksheet',
  'excel_insert_rows',
  'excel_delete_rows',
  'excel_merge_cells',
  'excel_unmerge_cells',
  'excel_add_table',
  'excel_add_filter',
  'excel_remove_filter',
  // Formatting
  'excel_format_cells',
  'excel_format_worksheet',
  'excel_batch_format',
  'excel_set_font_style',
  'excel_set_alignment',
  'excel_set_border',
  'excel_set_fill',
  'excel_set_number_format',
  'excel_apply_table_style',
  'excel_auto_fit_columns',
  'excel_set_column_width',
  'excel_set_row_height',
  'excel_freeze_panes',
  // Comments, hyperlinks & validation
  'excel_add_comment',
  'excel_remove_comment',
  'excel_add_hyperlink',
  'excel_add_data_validation',
  'excel_remove_data_validation',
  // Charts
  'excel_add_chart',
  'excel_update_chart',
  'excel_delete_chart',
  'excel_list_charts',
  // Conditional formatting
  'excel_add_conditional_format',
  'excel_remove_conditional_format',
  'excel_list_conditional_formats',
  // Data utilities
  'excel_manage_duplicates',
  'excel_apply_lookup',
  'excel_import_csv',
  'excel_export_csv',
  'excel_create_pivot_table',
  // Analysis
  'excel_get_column_stats',
  'excel_filter_data',
  'excel_group_aggregate',
  'excel_profile_data',
  'excel_search',
  'excel_compare_ranges',
  // Accounting essentials
  'excel_financial_sum',
  'excel_financial_average',
  'excel_running_total',
  'excel_accounting_format',
  'excel_period_comparison',
  'excel_variance_analysis',
  'excel_check_balance',
  // Formula essentials
  'excel_list_formulas',
  'excel_analyze_formula',
]);

const PROFILE_SETS: Record<ToolProfile, ReadonlySet<string> | null> = {
  minimal: MINIMAL_TOOLS,
  standard: STANDARD_TOOLS,
  full: null, // null = advertise everything
};

/**
 * Legacy tool-name aliases kept executable (but not advertised) so existing
 * clients keep working after the TDQS consolidation. Each entry maps the old
 * name to the canonical tool plus any argument patch required to reproduce
 * the old behavior exactly.
 */
export const LEGACY_TOOL_ALIASES: Readonly<
  Record<string, { target: string; args?: Record<string, unknown> }>
> = {
  // Naming-consistency renames
  excel_health_check: { target: 'excel_check_server_health' },
  excel_calculate_formula: { target: 'excel_recalculate_formulas' },
  // Formatting consolidation
  excel_set_cell_format: { target: 'excel_format_cells' },
  excel_set_range_format: { target: 'excel_format_cells' },
  excel_center_text: {
    target: 'excel_set_alignment',
    args: { horizontal: 'center', vertical: 'middle' },
  },
  excel_set_font_name_size: { target: 'excel_set_font_style' },
  excel_set_font_color: { target: 'excel_set_font_style' },
  excel_apply_all_borders: { target: 'excel_set_border', args: { preset: 'all' } },
  excel_apply_outline_border: { target: 'excel_set_border', args: { preset: 'outline' } },
  excel_set_background_color: { target: 'excel_set_fill', args: { fillType: 'solid' } },
  excel_set_gradient_fill: { target: 'excel_set_fill', args: { fillType: 'gradient' } },
  // Duplicate-handling consolidation
  excel_find_duplicates: { target: 'excel_manage_duplicates', args: { action: 'find' } },
  excel_count_unique_values: { target: 'excel_manage_duplicates', args: { action: 'count' } },
  excel_highlight_duplicates: { target: 'excel_manage_duplicates', args: { action: 'highlight' } },
  excel_get_duplicate_info: { target: 'excel_manage_duplicates', args: { action: 'info' } },
  excel_get_unique_values: { target: 'excel_manage_duplicates', args: { action: 'unique' } },
  excel_remove_duplicates: { target: 'excel_manage_duplicates', args: { action: 'remove' } },
  // Lookup consolidation
  excel_vlookup: { target: 'excel_apply_lookup', args: { lookupType: 'vlookup' } },
  excel_index_match: { target: 'excel_apply_lookup', args: { lookupType: 'indexMatch' } },
  // Formula-analysis consolidation
  excel_explain_formula: { target: 'excel_analyze_formula', args: { includeExplanation: true } },
  excel_get_dependencies: { target: 'excel_trace_references', args: { direction: 'both' } },
  excel_trace_precedents: { target: 'excel_trace_references', args: { direction: 'precedents' } },
  excel_trace_dependents: { target: 'excel_trace_references', args: { direction: 'dependents' } },
  excel_check_circular: { target: 'excel_audit_formulas' },
  // Conditional-formatting consolidation
  excel_add_data_bar: { target: 'excel_add_conditional_format', args: { ruleType: 'dataBar' } },
  excel_add_color_scale: { target: 'excel_add_conditional_format', args: { ruleType: 'colorScale' } },
  excel_add_icon_set: { target: 'excel_add_conditional_format', args: { ruleType: 'iconSet' } },
};

/**
 * Retired tools whose behavior cannot be reproduced by a pure alias.
 * Calling them returns a helpful error pointing at the replacement.
 */
export const RETIRED_TOOL_SUGGESTIONS: Readonly<Record<string, string>> = {
  excel_apply_header_style:
    'It was consolidated into excel_apply_table_style (header + banded rows) or excel_format_worksheet (whole-sheet styling).',
  excel_apply_title_style:
    'It was consolidated into excel_format_worksheet (titleStyle option).',
  excel_apply_currency_format:
    'Use excel_accounting_format with currencySymbol (e.g. "$", "€", "₫") or excel_set_number_format with a custom format code.',
  excel_apply_percentage_format:
    'Use excel_set_number_format with format "percentage" (or a custom code such as "0.0%").',
  excel_apply_date_format:
    'Use excel_set_number_format with format "date" (or a custom code such as "yyyy-mm-dd").',
  excel_vnd_currency_format:
    'Use excel_accounting_format with currencySymbol "₫".',
  excel_negative_red_format:
    'Use excel_accounting_format with showNegativeInRed: true.',
  excel_show_zeros_instead_of_empty:
    'Use excel_set_number_format with a custom code such as "#,##0.00;-#,##0.00;0".',
};

/** Parse a profile name, falling back to the default for unknown values. */
export function resolveToolProfile(value?: string): ToolProfile {
  if (value === 'minimal' || value === 'standard' || value === 'full') {
    return value;
  }
  return DEFAULT_TOOL_PROFILE;
}

/** Read the active profile from the environment (or default). */
export function getToolProfileFromEnv(env: NodeJS.ProcessEnv = process.env): ToolProfile {
  return resolveToolProfile(env[TOOL_PROFILE_ENV_VAR]?.trim().toLowerCase());
}

/**
 * Return the definitions advertised for a profile, preserving registry order.
 * Never throws: unknown profile names fall back to `full`.
 */
export function getActiveToolDefinitions(profile: ToolProfile = getToolProfileFromEnv()): ToolDefinition[] {
  const allowed = PROFILE_SETS[profile] ?? null;
  if (!allowed) {
    return [...TOOL_DEFINITIONS];
  }
  const filtered = TOOL_DEFINITIONS.filter((tool) => allowed.has(tool.name));
  if (profile === 'minimal') {
    return filtered.map((tool) =>
      MINIMAL_DESCRIPTION_OVERRIDES[tool.name]
        ? { ...tool, description: MINIMAL_DESCRIPTION_OVERRIDES[tool.name] }
        : tool
    );
  }
  return filtered;
}

/** Number of tools advertised by a profile. */
export function getActiveToolCount(profile: ToolProfile = getToolProfileFromEnv()): number {
  return getActiveToolDefinitions(profile).length;
}

/** Profile metadata useful for health reporting and tests. */
export function getToolProfileInfo(profile: ToolProfile = getToolProfileFromEnv()): {
  profile: ToolProfile;
  advertisedToolCount: number;
  totalToolCount: number;
} {
  return {
    profile,
    advertisedToolCount: getActiveToolCount(profile),
    totalToolCount: TOOL_DEFINITIONS.length,
  };
}

/**
 * Validate profile membership integrity: every listed name must exist in the
 * registry, and minimal must be a subset of standard. Exposed for tests and
 * startup diagnostics.
 */
export function validateToolProfiles(): Array<string> {
  const errors: string[] = [];
  const known = new Set(TOOL_DEFINITIONS.map((tool) => tool.name));
  for (const [profileName, set] of Object.entries(PROFILE_SETS)) {
    if (!set) continue;
    for (const name of set) {
      if (!known.has(name)) {
        errors.push(`Profile "${profileName}" references unknown tool "${name}"`);
      }
    }
  }
  for (const name of MINIMAL_TOOLS) {
    if (!STANDARD_TOOLS.has(name)) {
      errors.push(`Minimal tool "${name}" is missing from the standard profile`);
    }
  }
  return errors;
}




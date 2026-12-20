/**
 * Advanced Data Tool Definitions
 * Single Responsibility: Data utilities — duplicates, lookup formulas, CSV transfer, pivot tables
 *
 * TDQS consolidation note: six duplicate/unique-value tools were merged into
 * excel_manage_duplicates (action param), and the VLOOKUP / INDEX+MATCH writers
 * were merged into excel_apply_lookup (lookupType param).
 */

import { ToolDefinition } from '../../types/index.js';

export const ADVANCED_DATA_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_manage_duplicates',
    description:
      'Detect, inspect, highlight, or remove duplicate values — one tool for the whole duplicate workflow. action "find" lists duplicate values and their cell addresses in a range; "count" returns unique/duplicate totals; "highlight" colors duplicate cells; "info" gives per-value row numbers for one column; "unique" lists the distinct values of one column; "remove" deletes duplicate rows (keeping first occurrences). Read-only actions: find/count/info/unique.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      {
        name: 'action',
        type: 'string',
        description: 'Duplicate operation: find, count, highlight, info, unique, remove',
        required: true,
        enum: ['find', 'count', 'highlight', 'info', 'unique', 'remove'],
      },
      {
        name: 'startCell',
        type: 'string',
        description: 'Range start (required for find/count/highlight/remove)',
        required: false,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end (required for find/count/highlight/remove)',
        required: false,
      },
      {
        name: 'column',
        type: 'string',
        description: 'Column letter (required for info; also accepted by unique)',
        required: false,
      },
      {
        name: 'columnLetter',
        type: 'string',
        description: 'Column letter (alias of column, used by unique)',
        required: false,
      },
      { name: 'hasHeader', type: 'boolean', description: 'unique action: skip the first row (default: true)', required: false },
      { name: 'color', type: 'string', description: 'highlight action: fill ARGB hex (default: FFFF0000)', required: false },
      {
        name: 'columns',
        type: 'array',
        description: 'remove action: 1-based column indexes to compare (default: all columns)',
        required: false,
        items: {
          name: 'columnIndex',
          type: 'number',
          description: '1-based column index',
          required: true,
        },
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_apply_lookup',
    description:
      'Write a lookup formula into a cell. lookupType "vlookup" writes VLOOKUP(lookupValue, tableArray, colIndex, rangeLookup) — simple vertical search by column position; "indexMatch" writes INDEX(returnRange, MATCH(lookupValue, lookupRange, 0)) — more flexible, works in any direction. To look up a value without writing a formula, use excel_search or excel_filter_data.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'targetCell', type: 'string', description: 'Cell that receives the formula (e.g. D5)', required: true },
      {
        name: 'lookupType',
        type: 'string',
        description: 'Formula style',
        required: true,
        enum: ['vlookup', 'indexMatch'],
      },
      { name: 'lookupValue', type: 'string', description: 'Value to search for', required: true },
      { name: 'tableArray', type: 'string', description: 'vlookup: search table range (e.g. A1:B10)', required: false },
      { name: 'colIndex', type: 'number', description: 'vlookup: return column index within tableArray (1-based)', required: false },
      { name: 'rangeLookup', type: 'boolean', description: 'vlookup: approximate match (default: false)', required: false },
      { name: 'returnRange', type: 'string', description: 'indexMatch: range to return from (e.g. B1:B10)', required: false },
      { name: 'lookupRange', type: 'string', description: 'indexMatch: range to search in (e.g. A1:A10)', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_import_csv',
    description:
      'Parse raw CSV text and write rows into a worksheet starting at startCell (numeric strings are coerced; overwrites existing cells in the target footprint in memory). Counterpart: excel_export_csv.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'csvContent', type: 'string', description: 'Raw CSV text', required: true },
      { name: 'startCell', type: 'string', description: 'Import start cell (e.g. A1)', required: true },
      { name: 'delimiter', type: 'string', description: 'Field delimiter (default: ,)', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_export_csv',
    description:
      'Serialize a worksheet range to CSV text and return the string (read-only; does not write a file to disk). Counterpart: excel_import_csv.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Range start', required: true },
      { name: 'endCell', type: 'string', description: 'Range end', required: true },
      { name: 'delimiter', type: 'string', description: 'Field delimiter (default: ,)', required: false },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_create_pivot_table',
    description:
      'Summarize a data range into a pivot-style table on a target worksheet: group by rowFields (and columnFields) and aggregate valueFields (sum). For quick in-place aggregation without a new sheet use excel_group_aggregate.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'sourceWorksheet', type: 'string', description: 'Worksheet holding the source data', required: true },
      { name: 'sourceStartCell', type: 'string', description: 'Source range start', required: true },
      { name: 'sourceEndCell', type: 'string', description: 'Source range end', required: true },
      { name: 'targetWorksheet', type: 'string', description: 'Worksheet to receive the pivot table', required: true },
      { name: 'targetCell', type: 'string', description: 'Placement cell on the target sheet (e.g. A1)', required: true },
      {
        name: 'rowFields',
        type: 'array',
        description: 'Column names to group by (rows)',
        required: false,
        items: { name: 'fieldName', type: 'string', description: 'Source column name', required: true },
      },
      {
        name: 'columnFields',
        type: 'array',
        description: 'Column names to pivot across (columns)',
        required: false,
        items: { name: 'fieldName', type: 'string', description: 'Source column name', required: true },
      },
      {
        name: 'valueFields',
        type: 'array',
        description: 'Numeric column names to aggregate (summed)',
        required: false,
        items: { name: 'fieldName', type: 'string', description: 'Source column name', required: true },
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_text_to_columns',
    description:
      'Split one cell\'s delimited text (e.g. "a-b-c") across several columns to its right — Excel\'s Text-to-Columns for a single cell. For splitting by a formula pattern use excel_flash_fill.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'sourceCell', type: 'string', description: 'Cell containing the text to split', required: true },
      { name: 'targetCell', type: 'string', description: 'First cell of the split output', required: true },
      { name: 'delimiter', type: 'string', description: 'Split delimiter (e.g. - or ,)', required: true },
      { name: 'numberOfColumns', type: 'number', description: 'Number of columns to produce', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_flash_fill',
    description:
      'Fill a target range by inferring a transformation from example source→target pairs (e.g. extract first name). For simple delimited splits use excel_text_to_columns.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'sourceRange', type: 'string', description: 'Range with examples, source and target columns (e.g. B1:C3)', required: true },
      { name: 'targetRange', type: 'string', description: 'Range to fill with inferred values (e.g. D1:D3)', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_split_data_to_worksheets',
    description:
      'Split one data worksheet into several worksheets, one per distinct value of a column (e.g. one sheet per region), optionally mapping values to sheet names. For a read-only grouped summary use excel_group_aggregate.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'sourceWorksheet', type: 'string', description: 'Worksheet holding the data', required: true },
      { name: 'columnLetter', type: 'string', description: 'Column whose values split the data', required: true },
      {
        name: 'sheetNames',
        type: 'object',
        description: 'Optional value → sheet-name mapping',
        required: false,
        additionalProperties: { type: 'string', description: 'Target worksheet name for this distinct value' },
      },
      { name: 'includeHeader', type: 'boolean', description: 'Copy header row into each new sheet (default: true)', required: false },
    ],
    requiredPermissions: ['write'],
  },
];

/**
 * Cell Tool Definitions
 * Single Responsibility: Cell and range data operations
 */

import { ToolDefinition } from '../../types/index.js';

export const CELL_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_read_cell',
    description: 'Read a single cell\'s value (with its type: string/number/boolean/date/formula/error). For a multi-cell block use excel_read_range; for type + formula metadata only use excel_get_cell_info.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'cellAddress',
        type: 'string',
        description: 'Cell address (e.g., A1)',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_read_range',
    description: 'Read all values in a rectangular range as a 2D array. For one cell use excel_read_cell.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'startCell',
        type: 'string',
        description: 'Range start cell (e.g., A1)',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end cell (e.g., C10)',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_write_cell',
    description: 'Write a value into one cell — plain text, number, boolean, or a formula string starting with "=". For many cells at once use excel_write_batch.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'cellAddress',
        type: 'string',
        description: 'Cell address (e.g., A1)',
        required: true,
      },
      {
        name: 'value',
        type: 'string',
        description: 'Value (string, number, or formula with =)',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_write_batch',
    description: 'Write many cells in one call (array of {cellAddress, value}). Faster than repeated excel_write_cell calls.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'data',
        type: 'array',
        description: 'Array of {cellAddress, value}',
        required: true,
        items: {
          name: 'item',
          type: 'object',
          description: 'Cell data item',
          required: true,
          properties: {
            cellAddress: { type: 'string', description: 'Cell address' },
            value: { type: 'string', description: 'Cell value' }
          }
        }
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_get_cell_info',
    description: 'Inspect one cell\'s metadata: value type and the underlying formula (if any). For the value itself use excel_read_cell.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'cellAddress',
        type: 'string',
        description: 'Cell address (e.g., A1)',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_copy_range',
    description: 'Copy a cell range (values and formatting) to another location, optionally on a different worksheet. To duplicate a whole sheet use excel_copy_worksheet.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Source worksheet name',
        required: true,
      },
      {
        name: 'sourceStart',
        type: 'string',
        description: 'Source range start (e.g., A1)',
        required: true,
      },
      {
        name: 'sourceEnd',
        type: 'string',
        description: 'Source range end (e.g., C10)',
        required: true,
      },
      {
        name: 'targetStart',
        type: 'string',
        description: 'Target start cell (e.g., E1)',
        required: true,
      },
      {
        name: 'targetWorksheet',
        type: 'string',
        description: 'Target worksheet (optional)',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_find_replace',
    description: 'Replace text across a worksheet (optionally case-sensitive and/or whole-cell). To locate values without changing them use excel_search.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'findText',
        type: 'string',
        description: 'Text to find',
        required: true,
      },
      {
        name: 'replaceText',
        type: 'string',
        description: 'Replacement text',
        required: true,
      },
      {
        name: 'matchCase',
        type: 'boolean',
        description: 'Case sensitive',
        required: false,
      },
      {
        name: 'matchEntireCell',
        type: 'boolean',
        description: 'Match entire cell',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_sort_range',
    description: 'Sort a rectangular range in place by one column (1-based index), ascending or descending. Modifies cell order in memory until saved; to query rows without altering the sheet use excel_filter_data.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'startCell',
        type: 'string',
        description: 'Range start (e.g., A1)',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end (e.g., D100)',
        required: true,
      },
      {
        name: 'sortColumn',
        type: 'number',
        description: 'Column number (1-based)',
        required: true,
      },
      {
        name: 'ascending',
        type: 'boolean',
        description: 'Ascending (true) or descending',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_get_named_ranges',
    description: 'List the workbook\'s named ranges with their definitions. Create names with excel_add_named_range.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_add_named_range',
    description: 'Define a named range — a readable alias for a cell range, usable in formulas. List existing names with excel_get_named_ranges.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'name',
        type: 'string',
        description: 'Range name',
        required: true,
      },
      {
        name: 'startCell',
        type: 'string',
        description: 'Range start (e.g., A1)',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end (e.g., D10)',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_recalculate_formulas',
    description: 'Recalculate every formula in the workbook and return the updated results. Call it after writing formulas (excel_write_cell / excel_write_batch) to refresh cached values.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
];
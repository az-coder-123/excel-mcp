/**
 * Worksheet Tool Definitions
 * Single Responsibility: Worksheet and structure operations
 */

import { ToolDefinition } from '../../types/index.js';

export const WORKSHEET_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_list_worksheets',
    description: 'List all worksheets of an opened workbook with names, dimensions, and visibility. Call it before operating on a sheet if the names are unknown.',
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
    name: 'excel_add_worksheet',
    description: 'Add a new blank worksheet with the given name to an opened workbook. Fails if a sheet with that name already exists; to duplicate an existing sheet with its data use excel_copy_worksheet.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheetName',
        type: 'string',
        description: 'New worksheet name',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_delete_worksheet',
    description: 'Permanently delete a worksheet and all its data from the opened workbook (destructive; cannot be undone once saved). Use excel_list_worksheets first to confirm the exact sheet name.',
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
        description: 'Worksheet to delete',
        required: true,
      },
    ],
    requiredPermissions: ['delete'],
  },
  {
    name: 'excel_rename_worksheet',
    description:
      'Rename an existing worksheet. Formulas and named ranges referencing the old name update automatically in Excel.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'oldName',
        type: 'string',
        description: 'Current name',
        required: true,
      },
      {
        name: 'newName',
        type: 'string',
        description: 'New name',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_copy_worksheet',
    description: 'Duplicate a worksheet (all data and formatting) under a new name in the same workbook. To export it as a separate file use excel_export_worksheet_to_new_file.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'sourceWorksheet',
        type: 'string',
        description: 'Source worksheet',
        required: true,
      },
      {
        name: 'targetName',
        type: 'string',
        description: 'Copy name',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_insert_rows',
    description: 'Insert one or more blank rows above startRow, shifting existing rows downward in memory. Counterpart: excel_delete_rows; for columns use excel_insert_columns.',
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
        name: 'startRow',
        type: 'number',
        description: 'Start row (1-based)',
        required: true,
      },
      {
        name: 'count',
        type: 'number',
        description: 'Number of rows',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_insert_columns',
    description: 'Insert one or more blank columns to the left of startColumn, shifting existing columns right in memory. Counterpart: excel_delete_columns; for rows use excel_insert_rows.',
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
        name: 'startColumn',
        type: 'string',
        description: 'Start column (A, B, C...)',
        required: true,
      },
      {
        name: 'count',
        type: 'number',
        description: 'Number of columns',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_delete_rows',
    description: 'Delete one or more rows starting at startRow and shift rows below upward (destructive; removes all cell values in those rows). Counterpart: excel_insert_rows.',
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
        name: 'startRow',
        type: 'number',
        description: 'Start row (1-based)',
        required: true,
      },
      {
        name: 'count',
        type: 'number',
        description: 'Number of rows',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_delete_columns',
    description: 'Delete one or more columns starting at startColumn and shift columns to the right leftward (destructive; removes all cell values in those columns). Counterpart: excel_insert_columns.',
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
        name: 'startColumn',
        type: 'string',
        description: 'Start column (A, B, C...)',
        required: true,
      },
      {
        name: 'count',
        type: 'number',
        description: 'Number of columns',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_merge_cells',
    description: 'Merge a rectangular range into a single cell, keeping only the top-left cell value and discarding values in all other cells of the range (destructive). Counterpart: excel_unmerge_cells.',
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
        description: 'Range end (e.g., C3)',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_unmerge_cells',
    description: 'Split a previously merged cell range back into individual cells (only the top-left cell retains its value). Counterpart: excel_merge_cells.',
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
        description: 'Cell in merged range',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_add_table',
    description: 'Create a real Excel table object over a range (adds filter buttons and structured references). For visual banding only use excel_apply_table_style.',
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
        description: 'Table start (e.g., A1)',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Table end (e.g., D10)',
        required: true,
      },
      {
        name: 'tableName',
        type: 'string',
        description: 'Table name',
        required: true,
      },
      {
        name: 'style',
        type: 'string',
        description: 'Table style',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_add_filter',
    description: 'Add auto-filter dropdown buttons to a range header. To query rows by conditions instead use excel_filter_data.',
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
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_remove_filter',
    description: 'Remove the auto-filter dropdown buttons from a worksheet without deleting any row data. Counterpart: excel_add_filter.',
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
    ],
    requiredPermissions: ['write'],
  },
];
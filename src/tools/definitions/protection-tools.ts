/**
 * Protection Tool Definitions
 * Single Responsibility: Worksheet and workbook protection
 */

import { ToolDefinition } from '../../types/index.js';

export const PROTECTION_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_protect_worksheet',
    description: 'Protect a worksheet against edits, optionally with a password and selection allowances. Unlock editable cells first with excel_protect_cells.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'password',
        type: 'string',
        description: 'Password',
        required: false,
      },
      {
        name: 'allowSelectLockedCells',
        type: 'boolean',
        description: 'Allow select locked',
        required: false,
      },
      {
        name: 'allowSelectUnlockedCells',
        type: 'boolean',
        description: 'Allow select unlocked',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_unprotect_worksheet',
    description: 'Remove worksheet protection so locked cells can be edited again (requires the original password if one was set). Counterpart: excel_protect_worksheet.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'password',
        type: 'string',
        description: 'Password',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_protect_cells',
    description: 'Set the locked/unlocked flag on a cell range — locked cells become read-only once the sheet is protected.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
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
        description: 'Range start',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end',
        required: true,
      },
      {
        name: 'locked',
        type: 'boolean',
        description: 'Lock (true/false)',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_protect_workbook',
    description: 'Protect workbook structure (adding/deleting sheets) with a password. Note: not supported by the ExcelJS engine — returns an honest error.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'password',
        type: 'string',
        description: 'Password',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_unprotect_workbook',
    description: 'Remove workbook structure protection (not supported by the ExcelJS engine — returns an honest error). Counterpart: excel_protect_workbook.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'password',
        type: 'string',
        description: 'Password',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
];
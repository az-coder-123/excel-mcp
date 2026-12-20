/**
 * Conditional Formatting Tool Definitions
 * Single Responsibility: Conditional formatting rules
 *
 * TDQS consolidation note: the dedicated data-bar / color-scale / icon-set
 * tools were merged into excel_add_conditional_format via ruleType.
 */

import { ToolDefinition } from '../../types/index.js';

export const CONDITIONAL_FORMATTING_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_add_conditional_format',
    description:
      'Add a conditional formatting rule that styles cells automatically based on their values. ruleType picks the behavior: cellValue (compare with operator/formula1), containsText, blanks, errors, dataBar (in-cell bar, set color), colorScale (min/mid/maxColor), or iconSet (iconSet name). Unlike excel_set_fill, the styling reacts to cell values. To inspect existing rules use excel_list_conditional_formats; to delete use excel_remove_conditional_format.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Range start (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'Range end (e.g. A10)', required: true },
      {
        name: 'ruleType',
        type: 'string',
        description: 'Rule behavior',
        required: true,
        enum: ['cellValue', 'colorScale', 'dataBar', 'iconSet', 'containsText', 'blanks', 'errors'],
      },
      {
        name: 'operator',
        type: 'string',
        description: 'Comparison (cellValue rules only)',
        required: false,
        enum: ['equal', 'notEqual', 'greaterThan', 'lessThan', 'between', 'notBetween', 'greaterThanOrEqual', 'lessThanOrEqual'],
      },
      { name: 'formula1', type: 'string', description: 'First value/formula (cellValue: threshold; containsText: the text)', required: false },
      { name: 'formula2', type: 'string', description: 'Second value (between/notBetween only)', required: false },
      {
        name: 'format',
        type: 'object',
        description: 'Style applied when the rule matches (cellValue/containsText/blanks/errors rules)',
        required: false,
        properties: {
          backgroundColor: { type: 'string', description: 'Fill ARGB hex' },
          fontColor: { type: 'string', description: 'Font ARGB hex' },
          bold: { type: 'boolean' },
          italic: { type: 'boolean' },
        },
      },
      { name: 'color', type: 'string', description: 'dataBar rules: bar color ARGB hex', required: false },
      { name: 'minColor', type: 'string', description: 'colorScale rules: minimum-value ARGB hex', required: false },
      { name: 'midColor', type: 'string', description: 'colorScale rules: midpoint ARGB hex (optional)', required: false },
      { name: 'maxColor', type: 'string', description: 'colorScale rules: maximum-value ARGB hex', required: false },
      {
        name: 'iconSet',
        type: 'string',
        description: 'iconSet rules: icon set name',
        required: false,
        enum: ['3Arrows', '3TrafficLights', '4Arrows', '4TrafficLights', '5Arrows', '5Rating'],
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_remove_conditional_format',
    description:
      'Remove conditional formatting rules attached to a specific range. Counterpart of excel_add_conditional_format.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Range start (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'Range end (e.g. A10)', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_list_conditional_formats',
    description:
      'List all conditional formatting rules currently defined on a worksheet: each rule\'s range and type. Use it to inspect a sheet before adding or removing rules with excel_add_conditional_format / excel_remove_conditional_format.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
    ],
    requiredPermissions: ['read'],
  },
];

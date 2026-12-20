/**
 * Formatting Tool Definitions
 * Single Responsibility: Cell and range formatting operations
 *
 * TDQS consolidation note: the previous 26 single-attribute tools were merged
 * into 14 well-parameterized tools so each has a distinct, unambiguous purpose.
 */

import { ToolDefinition } from '../../types/index.js';

export const FORMATTING_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_format_cells',
    description:
      'Apply multiple style attributes at once (font, fill, border, alignment, number format) to one cell or a rectangular range. This is the general-purpose styling tool — prefer it whenever several styles change together. For several different ranges in one call use excel_batch_format; to style an entire report sheet (title, header, data, columns) use excel_format_worksheet.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Target cell (e.g. A1) or range start; cellAddress is accepted as an alias', required: true },
      { name: 'endCell', type: 'string', description: 'Range end (e.g. C10). Omit to format only startCell', required: false },
      {
        name: 'format',
        type: 'object',
        description: 'Style attributes to apply (include only the ones you want to change)',
        required: true,
        properties: {
          bold: { type: 'boolean' },
          italic: { type: 'boolean' },
          underline: { type: 'boolean' },
          fontSize: { type: 'number' },
          fontColor: { type: 'string', description: 'ARGB hex (e.g. FF000000)' },
          backgroundColor: { type: 'string', description: 'ARGB hex' },
          borderColor: { type: 'string', description: 'ARGB hex' },
          borderStyle: { type: 'string', description: 'thin/medium/thick/double' },
          horizontalAlignment: { type: 'string', description: 'left/center/right' },
          verticalAlignment: { type: 'string', description: 'top/middle/bottom' },
          wrapText: { type: 'boolean' },
          numberFormat: { type: 'string', description: 'Excel format code' },
        },
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_font_style',
    description:
      'Set font attributes (bold, italic, underline, strikethrough, font name, size, color) on a cell or range. Use this for text-only styling; when fill/border/alignment change too, prefer excel_format_cells so everything lands in one call.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Start cell (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'End cell (optional)', required: false },
      { name: 'bold', type: 'boolean', description: 'Bold text', required: false },
      { name: 'italic', type: 'boolean', description: 'Italic text', required: false },
      {
        name: 'underline',
        type: 'string',
        description: 'Underline style: true, double, singleAccounting, doubleAccounting',
        required: false,
      },
      { name: 'strikethrough', type: 'boolean', description: 'Strikethrough text', required: false },
      { name: 'fontName', type: 'string', description: 'Font family (e.g. Arial, Calibri)', required: false },
      { name: 'fontSize', type: 'number', description: 'Font size in points', required: false },
      { name: 'fontColor', type: 'string', description: 'Font color ARGB hex (e.g. FF000000)', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_alignment',
    description:
      'Set text alignment and orientation on a cell or range: horizontal, vertical, wrap, shrink-to-fit, indent, rotation. To center text pass horizontal:"center" and vertical:"middle". For alignment combined with other styles use excel_format_cells.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Start cell (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'End cell (optional)', required: false },
      {
        name: 'horizontal',
        type: 'string',
        description: 'Horizontal alignment',
        required: false,
        enum: ['left', 'center', 'right', 'fill', 'justify', 'distributed'],
      },
      {
        name: 'vertical',
        type: 'string',
        description: 'Vertical alignment',
        required: false,
        enum: ['top', 'middle', 'bottom', 'justify', 'distributed'],
      },
      { name: 'wrapText', type: 'boolean', description: 'Wrap text within cells', required: false },
      { name: 'shrinkToFit', type: 'boolean', description: 'Shrink text to fit cells', required: false },
      { name: 'indent', type: 'number', description: 'Indent level (0-255)', required: false },
      { name: 'textRotation', type: 'number', description: 'Rotation angle (0-180)', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_border',
    description:
      'Apply borders to a cell or range. preset:"all" outlines every cell edge; preset:"outline" draws only the outer box around the range; preset:"custom" (or omitting preset while setting edge flags) draws only the edges you enable. For a full banded table look prefer excel_apply_table_style.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Start cell (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'End cell (optional)', required: false },
      {
        name: 'preset',
        type: 'string',
        description: 'Border preset: all (every edge), outline (outer box only), custom (use edge flags)',
        required: false,
        enum: ['all', 'outline', 'custom'],
      },
      {
        name: 'borderStyle',
        type: 'string',
        description: 'Line style (default: thin)',
        required: false,
        enum: ['thin', 'medium', 'thick', 'double', 'dotted', 'dashed'],
      },
      { name: 'borderColor', type: 'string', description: 'ARGB hex (default: FF000000)', required: false },
      { name: 'top', type: 'boolean', description: 'custom preset: draw top edge', required: false },
      { name: 'bottom', type: 'boolean', description: 'custom preset: draw bottom edge', required: false },
      { name: 'left', type: 'boolean', description: 'custom preset: draw left edge', required: false },
      { name: 'right', type: 'boolean', description: 'custom preset: draw right edge', required: false },
      { name: 'diagonal', type: 'boolean', description: 'custom preset: draw diagonal', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_fill',
    description:
      'Apply a solid background color or a two-color gradient to a cell or range. fillType:"solid" uses color; fillType:"gradient" blends color1 → color2 along gradientType (horizontal/vertical/diagonal). To color cells based on their values use excel_add_conditional_format instead.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Start cell (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'End cell (optional)', required: false },
      {
        name: 'fillType',
        type: 'string',
        description: 'solid (default) or gradient',
        required: false,
        enum: ['solid', 'gradient'],
      },
      { name: 'color', type: 'string', description: 'Solid fill ARGB hex (e.g. FFFF0000)', required: false },
      { name: 'color1', type: 'string', description: 'Gradient start ARGB hex', required: false },
      { name: 'color2', type: 'string', description: 'Gradient end ARGB hex', required: false },
      {
        name: 'gradientType',
        type: 'string',
        description: 'Gradient direction: horizontal (default), vertical, diagonal',
        required: false,
        enum: ['horizontal', 'vertical', 'diagonal'],
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_number_format',
    description:
      'Control how numeric values are displayed: apply a quick preset (currency, percentage, number, date, time) or a custom Excel format code such as "#,##0.00", "0.0%", "yyyy-mm-dd", or "#,##0.00;-#,##0.00;0" (zeros shown). For accounting-style currency with negative-number display options use excel_accounting_format.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Start cell (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'End cell (optional)', required: false },
      {
        name: 'format',
        type: 'string',
        description: 'Preset name (currency/percentage/number/date/time) or a custom Excel format code',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_apply_table_style',
    description:
      'Apply a banded-row table look to a rectangular data range: bold header row with background color plus alternating row shading. Visual styling only — to create a real Excel table object (filters, structured references) use excel_add_table; to style a whole report sheet at once use excel_format_worksheet.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Table start (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'Table end (e.g. D10)', required: true },
      {
        name: 'headerBackgroundColor',
        type: 'string',
        description: 'Header row background ARGB hex (default: FFD3D3D3)',
        required: false,
      },
      {
        name: 'headerFontColor',
        type: 'string',
        description: 'Header row font ARGB hex (default: FF000000)',
        required: false,
      },
      {
        name: 'alternateRowColor',
        type: 'string',
        description: 'Banded row background ARGB hex (default: FFF9F9F9)',
        required: false,
      },
      { name: 'hasHeader', type: 'boolean', description: 'First row is a header (default: true)', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_rich_text',
    description:
      'Write rich text into a cell: several text segments, each with its own formatting (bold, italic, underline, color, size, font) inside one cell. For uniform cell styling use excel_format_cells or excel_set_font_style.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Cell address (e.g. A1)', required: true },
      {
        name: 'richText',
        type: 'array',
        description: 'Ordered text segments, each with its own formatting',
        required: true,
        items: {
          name: 'segment',
          type: 'object',
          description: 'One formatted text segment',
          required: true,
          properties: {
            text: { type: 'string', description: 'Segment text' },
            bold: { type: 'boolean' },
            italic: { type: 'boolean' },
            underline: { type: 'boolean' },
            fontColor: { type: 'string', description: 'ARGB hex' },
            fontSize: { type: 'number', description: 'Points' },
            fontName: { type: 'string', description: 'Font family' },
          },
        },
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_auto_fit_columns',
    description:
      'Auto-size column widths to fit their content, optionally limited to a span of columns. For an explicit width on one column use excel_set_column_width.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startColumn', type: 'string', description: 'First column letter (e.g. A). Default: all', required: false },
      { name: 'endColumn', type: 'string', description: 'Last column letter (e.g. Z). Default: all', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_column_width',
    description:
      'Set an explicit width for one column. To size columns from their content use excel_auto_fit_columns.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'column', type: 'string', description: 'Column letter (e.g. A)', required: true },
      { name: 'width', type: 'number', description: 'Column width', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_row_height',
    description:
      'Set the height of a single row in points. Column sizing lives in excel_set_column_width / excel_auto_fit_columns.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'row', type: 'number', description: 'Row number (1-based)', required: true },
      { name: 'height', type: 'number', description: 'Row height in points', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_freeze_panes',
    description:
      'Freeze rows and columns above/left of a cell so headers stay visible while scrolling (e.g. B2 freezes row 1 and column A).',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Freeze at this cell (e.g. B2)', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_set_print_area',
    description:
      'Restrict printing to a cell range (Page Layout → Print Area). For print-page headers/footers use excel_add_header_footer.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Area start (e.g. A1)', required: true },
      { name: 'endCell', type: 'string', description: 'Area end (e.g. G50)', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_add_header_footer',
    description:
      'Set the printed page header/footer text (supports Excel codes like &[Page], &[Date], &[Tab]). This is for print layout only — to style an in-sheet header row use excel_apply_table_style or excel_format_worksheet.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'header', type: 'string', description: 'Page header text (use &[Page], &[Date], etc.)', required: false },
      { name: 'footer', type: 'string', description: 'Page footer text', required: false },
    ],
    requiredPermissions: ['write'],
  },
];

/**
 * Formatting Handlers
 * Single Responsibility: Cell and range formatting operations
 *
 * TDQS consolidation: merged handlers for format_cells, set_font_style,
 * set_alignment, set_border, set_fill. All parameters are flat (matching the
 * advertised MCP schemas — fixes the former schema/handler mismatch).
 */

import { OperationResult } from '../../types/index.js';
import { ExcelService } from '../../services/excel-service.js';
import { BaseHandler } from './base-handler.js';

export class FormattingHandlers extends BaseHandler {
  constructor(excelService: ExcelService) {
    super(excelService);
  }

  /** Merge of set_cell_format + set_range_format: one cell or a range. */
  async handleFormatCells(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell') ?? this.getStringArg(args, 'cellAddress');
    const endCell = this.getStringArg(args, 'endCell');
    const format = this.getObjectArg(args, 'format');

    if (!filename || !worksheet || !startCell || !format) {
      return { success: false, error: 'Missing required parameters: filename, worksheet, startCell, format' };
    }

    return endCell
      ? this.excelService.setRangeFormat(filename, worksheet, startCell, endCell, format)
      : this.excelService.setCellFormat(filename, worksheet, startCell, format);
  }

  /** Merge of font style + font name/size + font color. */
  async handleSetFontStyle(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');

    if (!filename || !worksheet || !startCell) {
      return { success: false, error: 'Missing required parameters' };
    }

    const styleOptions: {
      bold?: boolean;
      italic?: boolean;
      underline?: boolean | string;
      strikethrough?: boolean;
    } = {};

    const bold = this.getBooleanArg(args, 'bold');
    const italic = this.getBooleanArg(args, 'italic');
    const underlineRaw = this.getStringArg(args, 'underline');
    const strikethrough = this.getBooleanArg(args, 'strikethrough');

    if (bold !== undefined) styleOptions.bold = bold;
    if (italic !== undefined) styleOptions.italic = italic;
    if (underlineRaw !== undefined) {
      styleOptions.underline =
        underlineRaw === 'true' ? true : underlineRaw === 'false' ? false : underlineRaw;
    }
    if (strikethrough !== undefined) styleOptions.strikethrough = strikethrough;

    const fontName = this.getStringArg(args, 'fontName');
    const fontSize = this.getNumberArg(args, 'fontSize');
    // `color` is accepted as a legacy alias of fontColor (old excel_set_font_color).
    const fontColor = this.getStringArg(args, 'fontColor') ?? this.getStringArg(args, 'color');

    if (
      Object.keys(styleOptions).length === 0 &&
      fontName === undefined &&
      fontSize === undefined &&
      fontColor === undefined
    ) {
      return { success: false, error: 'Provide at least one font attribute to change' };
    }

    if (Object.keys(styleOptions).length > 0) {
      const styleResult = await this.excelService.setFontStyle(filename, worksheet, startCell, endCell, styleOptions);
      if (!styleResult.success) {
        return styleResult;
      }
    }
    if (fontName !== undefined || fontSize !== undefined) {
      const nameSizeResult = await this.excelService.setFontNameSize(filename, worksheet, startCell, endCell, fontName, fontSize);
      if (!nameSizeResult.success) {
        return nameSizeResult;
      }
    }
    if (fontColor !== undefined) {
      const colorResult = await this.excelService.setFontColor(filename, worksheet, startCell, endCell, fontColor);
      if (!colorResult.success) {
        return colorResult;
      }
    }

    return { success: true };
  }

  /** Merge of alignment + center_text (center = horizontal:center, vertical:middle). */
  async handleSetAlignment(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');

    if (!filename || !worksheet || !startCell) {
      return { success: false, error: 'Missing required parameters' };
    }

    const options: {
      horizontal?: string;
      vertical?: string;
      wrapText?: boolean;
      shrinkToFit?: boolean;
      indent?: number;
      textRotation?: number;
    } = {};

    const horizontal = this.getStringArg(args, 'horizontal');
    const vertical = this.getStringArg(args, 'vertical');
    const wrapText = this.getBooleanArg(args, 'wrapText');
    const shrinkToFit = this.getBooleanArg(args, 'shrinkToFit');
    const indent = this.getNumberArg(args, 'indent');
    const textRotation = this.getNumberArg(args, 'textRotation');

    if (horizontal !== undefined) options.horizontal = horizontal;
    if (vertical !== undefined) options.vertical = vertical;
    if (wrapText !== undefined) options.wrapText = wrapText;
    if (shrinkToFit !== undefined) options.shrinkToFit = shrinkToFit;
    if (indent !== undefined) options.indent = indent;
    if (textRotation !== undefined) options.textRotation = textRotation;

    if (Object.keys(options).length === 0) {
      return { success: false, error: 'Provide at least one alignment attribute to change' };
    }

    return this.excelService.setAlignment(filename, worksheet, startCell, endCell, options);
  }

  /** Merge of set_border + apply_all_borders + apply_outline_border (preset param). */
  async handleSetBorder(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');
    const borderStyle = this.getStringArg(args, 'borderStyle') ?? 'thin';
    const borderColor = this.getStringArg(args, 'borderColor') ?? 'FF000000';

    if (!filename || !worksheet || !startCell) {
      return { success: false, error: 'Missing required parameters' };
    }

    const edgeFlags = {
      top: this.getBooleanArg(args, 'top'),
      bottom: this.getBooleanArg(args, 'bottom'),
      left: this.getBooleanArg(args, 'left'),
      right: this.getBooleanArg(args, 'right'),
      diagonal: this.getBooleanArg(args, 'diagonal'),
    };
    const hasEdgeFlag = Object.values(edgeFlags).some((flag) => flag !== undefined);

    const preset = this.getStringArg(args, 'preset') ?? (hasEdgeFlag ? 'custom' : 'all');

    if (preset === 'all') {
      return this.excelService.applyAllBorders(filename, worksheet, startCell, endCell, borderStyle, borderColor);
    }
    if (preset === 'outline') {
      return this.excelService.applyOutlineBorder(filename, worksheet, startCell, endCell, borderStyle, borderColor);
    }
    return this.excelService.setBorder(filename, worksheet, startCell, endCell, {
      borderStyle,
      borderColor,
      ...edgeFlags,
    });
  }

  /** Merge of set_background_color + set_gradient_fill (fillType param). */
  async handleSetFill(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');
    const fillType = this.getStringArg(args, 'fillType') ?? 'solid';

    if (!filename || !worksheet || !startCell) {
      return { success: false, error: 'Missing required parameters' };
    }

    if (fillType === 'gradient') {
      const color1 = this.getStringArg(args, 'color1') ?? this.getStringArg(args, 'color');
      const color2 = this.getStringArg(args, 'color2');
      if (!color1 || !color2) {
        return { success: false, error: 'Gradient fill requires color1 (or color) and color2' };
      }
      return this.excelService.setGradientFill(
        filename,
        worksheet,
        startCell,
        endCell,
        color1,
        color2,
        this.getStringArg(args, 'gradientType') ?? 'horizontal'
      );
    }

    const color = this.getStringArg(args, 'color') ?? this.getStringArg(args, 'color1');
    if (!color) {
      return { success: false, error: 'Solid fill requires color' };
    }
    return this.excelService.setBackgroundColor(filename, worksheet, startCell, endCell, color);
  }

  async handleSetNumberFormat(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');
    const format = this.getStringArg(args, 'format');

    if (!filename || !worksheet || !startCell || !format) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.setNumberFormat(filename, worksheet, startCell, endCell, format);
  }

  async handleApplyTableStyle(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');
    const headerBackgroundColor = this.getStringArg(args, 'headerBackgroundColor') || 'FFD3D3D3';
    const headerFontColor = this.getStringArg(args, 'headerFontColor') || 'FF000000';
    const alternateRowColor = this.getStringArg(args, 'alternateRowColor') || 'FFF9F9F9';
    const hasHeader = this.getBooleanArg(args, 'hasHeader') ?? true;

    if (!filename || !worksheet || !startCell || !endCell) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.applyTableStyle(
      filename,
      worksheet,
      startCell,
      endCell,
      headerBackgroundColor,
      headerFontColor,
      alternateRowColor,
      hasHeader
    );
  }

  async handleSetRichText(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const cellAddress = this.getStringArg(args, 'cellAddress');
    const richText = this.getArrayArg(args, 'richText') as Array<{
      text: string;
      bold?: boolean;
      italic?: boolean;
      underline?: boolean;
      fontColor?: string;
      fontSize?: number;
      fontName?: string;
    }> | undefined;

    if (!filename || !worksheet || !cellAddress || !richText) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.setRichText(filename, worksheet, cellAddress, richText);
  }

  async handleAutoFitColumns(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');

    if (!filename || !worksheet) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.autoFitColumns(
      filename,
      worksheet,
      this.getStringArg(args, 'startColumn'),
      this.getStringArg(args, 'endColumn')
    );
  }

  async handleSetColumnWidth(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const column = this.getStringArg(args, 'column');
    const width = this.getNumberArg(args, 'width');

    if (!filename || !worksheet || !column || width === undefined) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.setColumnWidth(filename, worksheet, column, width);
  }

  async handleSetRowHeight(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const row = this.getNumberArg(args, 'row');
    const height = this.getNumberArg(args, 'height');

    if (!filename || !worksheet || row === undefined || height === undefined) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.setRowHeight(filename, worksheet, row, height);
  }

  async handleFreezePanes(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const cellAddress = this.getStringArg(args, 'cellAddress');

    if (!filename || !worksheet || !cellAddress) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.freezePanes(filename, worksheet, cellAddress);
  }

  async handleSetPrintArea(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');

    if (!filename || !worksheet || !startCell || !endCell) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.setPrintArea(filename, worksheet, startCell, endCell);
  }

  async handleAddHeaderFooter(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');

    if (!filename || !worksheet) {
      return { success: false, error: 'Missing required parameters' };
    }

    return this.excelService.addHeaderFooter(
      filename,
      worksheet,
      this.getStringArg(args, 'header'),
      this.getStringArg(args, 'footer')
    );
  }
}

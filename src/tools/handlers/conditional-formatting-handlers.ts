/**
 * Conditional Formatting Handlers
 * Single Responsibility: Conditional formatting tool handlers
 *
 * TDQS consolidation: data-bar / color-scale / icon-set rules are routed
 * through handleAddConditionalFormat based on ruleType.
 */

import { OperationResult } from '../../types/index.js';
import { ExcelService } from '../../services/excel-service.js';
import { BaseHandler } from './base-handler.js';

export class ConditionalFormattingHandlers extends BaseHandler {
  constructor(excelService: ExcelService) {
    super(excelService);
  }

  async handleAddConditionalFormat(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');
    const ruleType = this.getStringArg(args, 'ruleType');
    if (!filename || !worksheet || !startCell || !endCell || !ruleType) {
      return { success: false, error: 'Missing required parameters' };
    }

    // Visual rule types route to their dedicated service implementations.
    if (ruleType === 'dataBar') {
      return this.excelService.addDataBar(
        filename,
        worksheet,
        startCell,
        endCell,
        this.getStringArg(args, 'color')
      );
    }
    if (ruleType === 'colorScale') {
      return this.excelService.addColorScale(
        filename,
        worksheet,
        startCell,
        endCell,
        this.getStringArg(args, 'minColor'),
        this.getStringArg(args, 'midColor'),
        this.getStringArg(args, 'maxColor')
      );
    }
    if (ruleType === 'iconSet') {
      return this.excelService.addIconSet(
        filename,
        worksheet,
        startCell,
        endCell,
        this.getStringArg(args, 'iconSet') ?? '3Arrows'
      );
    }

    return this.excelService.addConditionalFormat(filename, worksheet, startCell, endCell, {
      ruleType,
      operator: this.getStringArg(args, 'operator'),
      formula1: this.getStringArg(args, 'formula1'),
      formula2: this.getStringArg(args, 'formula2'),
      format: this.getObjectArg(args, 'format'),
    });
  }

  async handleRemoveConditionalFormat(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    const startCell = this.getStringArg(args, 'startCell');
    const endCell = this.getStringArg(args, 'endCell');
    if (!filename || !worksheet || !startCell || !endCell) {
      return { success: false, error: 'Missing required parameters' };
    }
    return this.excelService.removeConditionalFormat(filename, worksheet, startCell, endCell);
  }

  async handleListConditionalFormats(args: Record<string, unknown>): Promise<OperationResult> {
    const filename = this.getStringArg(args, 'filename');
    const worksheet = this.getStringArg(args, 'worksheet');
    if (!filename || !worksheet) {
      return { success: false, error: 'Missing required parameters' };
    }
    return this.excelService.listConditionalFormats(filename, worksheet);
  }
}

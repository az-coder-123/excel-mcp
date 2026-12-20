/**
 * Tool Handler - Processes MCP tool calls
 * Single Responsibility: Delegates to specialized handler modules
 */

import { PermissionChecker } from '../security/permission-checker.js';
import { ExcelService } from '../services/excel-service.js';
import { OperationResult } from '../types/index.js';
import { Logger } from '../utils/logger.js';
import {
  AccountingHandlers,
  AdvancedAccountingHandlers,
  AdvancedDataHandlers,
  AnalysisHandlers,
  CellHandlers,
  ChartHandlers,
  CommentDataHandlers,
  ConditionalFormattingHandlers,
  ExtendedFormattingHandlers,
  FormattingHandlers,
  FormulaAnalysisHandlers,
  ProtectionHandlers,
  SystemHandlers,
  WorkbookHandlers,
  WorksheetHandlers
} from './handlers/index.js';
import { getToolDefinition } from './tool-definitions.js';
import { validateToolArgs } from './input-validator.js';
import { LEGACY_TOOL_ALIASES, RETIRED_TOOL_SUGGESTIONS } from './tool-profiles.js';

export class ToolHandler {
  private permissionChecker: PermissionChecker;
  private logger: Logger;
  private workbookHandlers: WorkbookHandlers;
  private cellHandlers: CellHandlers;
  private worksheetHandlers: WorksheetHandlers;
  private formattingHandlers: FormattingHandlers;
  private extendedFormattingHandlers: ExtendedFormattingHandlers;
  private commentDataHandlers: CommentDataHandlers;
  private advancedDataHandlers: AdvancedDataHandlers;
  private analysisHandlers: AnalysisHandlers;
  private accountingHandlers: AccountingHandlers;
  private advancedAccountingHandlers: AdvancedAccountingHandlers;
  private formulaAnalysisHandlers: FormulaAnalysisHandlers;
  private systemHandlers: SystemHandlers;
  private chartHandlers: ChartHandlers;
  private conditionalFormattingHandlers: ConditionalFormattingHandlers;
  private protectionHandlers: ProtectionHandlers;

  constructor(
    excelService: ExcelService,
    permissionChecker: PermissionChecker,
    logger: Logger
  ) {
    this.permissionChecker = permissionChecker;
    this.logger = logger;
    this.workbookHandlers = new WorkbookHandlers(excelService);
    this.cellHandlers = new CellHandlers(excelService);
    this.worksheetHandlers = new WorksheetHandlers(excelService);
    this.formattingHandlers = new FormattingHandlers(excelService);
    this.extendedFormattingHandlers = new ExtendedFormattingHandlers(excelService);
    this.commentDataHandlers = new CommentDataHandlers(excelService);
    this.advancedDataHandlers = new AdvancedDataHandlers(excelService);
    this.analysisHandlers = new AnalysisHandlers(excelService.getActiveWorkbooks());
    this.accountingHandlers = new AccountingHandlers(excelService.getAccounting());
    this.advancedAccountingHandlers = new AdvancedAccountingHandlers(excelService.getAdvancedAccounting());
    this.formulaAnalysisHandlers = new FormulaAnalysisHandlers(excelService.getFormulaAnalyzer());
    this.systemHandlers = new SystemHandlers(excelService, permissionChecker, logger);
    this.chartHandlers = new ChartHandlers(excelService);
    this.conditionalFormattingHandlers = new ConditionalFormattingHandlers(excelService);
    this.protectionHandlers = new ProtectionHandlers(excelService);
  }

  /**
   * Execute a tool call
   */
  public async executeTool(
    requestedToolName: string,
    requestedArgs: Record<string, unknown>
  ): Promise<OperationResult> {
    this.logger.info(`Executing tool: ${requestedToolName}`, { args: requestedArgs });

    // Resolve legacy (consolidated) tool names to their canonical targets
    let toolName = requestedToolName;
    let args = requestedArgs;
    const alias = LEGACY_TOOL_ALIASES[toolName];
    if (alias) {
      toolName = alias.target;
      args = { ...args, ...(alias.args ?? {}) };
      this.logger.debug(`Resolved legacy tool ${requestedToolName} → ${toolName}`);
    }

    // Validate tool exists
    const toolDef = getToolDefinition(toolName);
    if (!toolDef) {
      const suggestion = RETIRED_TOOL_SUGGESTIONS[requestedToolName];
      return {
        success: false,
        error: suggestion
          ? `Unknown tool: ${requestedToolName}. ${suggestion}`
          : `Unknown tool: ${toolName}`,
      };
    }

    // Validate permissions
    for (const permission of toolDef.requiredPermissions) {
      const permResult = this.permissionChecker.hasPermission(permission);
      if (!permResult.success) {
        return permResult;
      }
    }

    // Runtime input validation via Zod (audit Finding 2.1, Phase 3 C2)
    const validation = validateToolArgs(toolDef, args);
    if (!validation.success) {
      this.logger.warn(`Validation failed for ${toolName}: ${validation.error}`);
      return { success: false, error: validation.error };
    }

    // Execute tool by delegating to appropriate handler
    try {
      switch (toolName) {
        // Workbook operations
        case 'excel_open_workbook':
          return await this.workbookHandlers.handleOpenWorkbook(args);
        case 'excel_create_workbook':
          return await this.workbookHandlers.handleCreateWorkbook(args);
        case 'excel_save_workbook':
          return await this.workbookHandlers.handleSaveWorkbook(args);
        case 'excel_close_workbook':
          return await this.workbookHandlers.handleCloseWorkbook(args);
        case 'excel_export_worksheet_to_new_file':
          return await this.workbookHandlers.handleExportWorksheetToNewFile(args);
        case 'excel_get_workbook_context':
          return await this.workbookHandlers.handleGetWorkbookContext(args);

        // Cell operations
        case 'excel_read_cell':
          return await this.cellHandlers.handleReadCell(args);
        case 'excel_read_range':
          return await this.cellHandlers.handleReadRange(args);
        case 'excel_write_cell':
          return await this.cellHandlers.handleWriteCell(args);
        case 'excel_write_batch':
          return await this.cellHandlers.handleWriteBatch(args);
        case 'excel_get_cell_info':
          return await this.cellHandlers.handleGetCellInfo(args);
        case 'excel_copy_range':
          return await this.cellHandlers.handleCopyRange(args);
        case 'excel_find_replace':
          return await this.cellHandlers.handleFindReplace(args);
        case 'excel_sort_range':
          return await this.cellHandlers.handleSortRange(args);
        case 'excel_get_named_ranges':
          return await this.cellHandlers.handleGetNamedRanges(args);
        case 'excel_add_named_range':
          return await this.cellHandlers.handleAddNamedRange(args);
        case 'excel_recalculate_formulas':
          return await this.cellHandlers.handleCalculateFormula(args);

        // Worksheet operations
        case 'excel_list_worksheets':
          return await this.worksheetHandlers.handleListWorksheets(args);
        case 'excel_add_worksheet':
          return await this.worksheetHandlers.handleAddWorksheet(args);
        case 'excel_delete_worksheet':
          return await this.worksheetHandlers.handleDeleteWorksheet(args);
        case 'excel_rename_worksheet':
          return await this.worksheetHandlers.handleRenameWorksheet(args);
        case 'excel_copy_worksheet':
          return await this.worksheetHandlers.handleCopyWorksheet(args);
        case 'excel_insert_rows':
          return await this.worksheetHandlers.handleInsertRows(args);
        case 'excel_insert_columns':
          return await this.worksheetHandlers.handleInsertColumns(args);
        case 'excel_delete_rows':
          return await this.worksheetHandlers.handleDeleteRows(args);
        case 'excel_delete_columns':
          return await this.worksheetHandlers.handleDeleteColumns(args);
        case 'excel_merge_cells':
          return await this.worksheetHandlers.handleMergeCells(args);
        case 'excel_unmerge_cells':
          return await this.worksheetHandlers.handleUnmergeCells(args);
        case 'excel_add_table':
          return await this.worksheetHandlers.handleAddTable(args);
        case 'excel_add_filter':
          return await this.worksheetHandlers.handleAddFilter(args);
        case 'excel_remove_filter':
          return await this.worksheetHandlers.handleRemoveFilter(args);

        // Formatting operations
        case 'excel_format_cells':
          return await this.formattingHandlers.handleFormatCells(args);
        case 'excel_auto_fit_columns':
          return await this.formattingHandlers.handleAutoFitColumns(args);
        case 'excel_set_column_width':
          return await this.formattingHandlers.handleSetColumnWidth(args);
        case 'excel_set_row_height':
          return await this.formattingHandlers.handleSetRowHeight(args);
        case 'excel_freeze_panes':
          return await this.formattingHandlers.handleFreezePanes(args);
        case 'excel_set_print_area':
          return await this.formattingHandlers.handleSetPrintArea(args);
        case 'excel_add_header_footer':
          return await this.formattingHandlers.handleAddHeaderFooter(args);
        case 'excel_set_font_style':
          return await this.formattingHandlers.handleSetFontStyle(args);
        case 'excel_set_alignment':
          return await this.formattingHandlers.handleSetAlignment(args);
        case 'excel_set_border':
          return await this.formattingHandlers.handleSetBorder(args);
        case 'excel_set_fill':
          return await this.formattingHandlers.handleSetFill(args);
        case 'excel_set_number_format':
          return await this.formattingHandlers.handleSetNumberFormat(args);
        case 'excel_apply_table_style':
          return await this.formattingHandlers.handleApplyTableStyle(args);
        case 'excel_set_rich_text':
          return await this.formattingHandlers.handleSetRichText(args);

        // Extended formatting operations
        case 'excel_format_worksheet':
          return await this.extendedFormattingHandlers.handleFormatWorksheet(args);
        case 'excel_batch_format':
          return await this.extendedFormattingHandlers.handleBatchFormat(args);

        // Comment and data operations
        case 'excel_add_comment':
          return await this.commentDataHandlers.handleAddComment(args);
        case 'excel_remove_comment':
          return await this.commentDataHandlers.handleRemoveComment(args);
        case 'excel_add_hyperlink':
          return await this.commentDataHandlers.handleAddHyperlink(args);
        case 'excel_add_data_validation':
          return await this.commentDataHandlers.handleAddDataValidation(args);
        case 'excel_remove_data_validation':
          return await this.commentDataHandlers.handleRemoveDataValidation(args);

        // Advanced data operations
        case 'excel_manage_duplicates':
          return await this.advancedDataHandlers.handleManageDuplicates(args);
        case 'excel_apply_lookup':
          return await this.advancedDataHandlers.handleApplyLookup(args);
        case 'excel_split_data_to_worksheets':
          return await this.advancedDataHandlers.handleSplitDataToWorksheets(args);

        // Analysis operations
        case 'excel_get_column_stats':
          return await this.analysisHandlers.getColumnStats(
            args.filename as string,
            args.worksheet as string,
            args.column as string,
            args.hasHeader as boolean ?? true
          );
        case 'excel_filter_data':
          return await this.analysisHandlers.filterData(
            args.filename as string,
            args.worksheet as string,
            args.startCell as string,
            args.endCell as string,
            args.filters as any[],
            args.hasHeader as boolean ?? true
          );
        case 'excel_group_aggregate':
          return await this.analysisHandlers.groupAggregate(
            args.filename as string,
            args.worksheet as string,
            args.startCell as string,
            args.endCell as string,
            args.groupByColumn as string,
            args.aggregateColumn as string,
            args.operation as string,
            args.hasHeader as boolean ?? true
          );
        case 'excel_profile_data':
          return await this.analysisHandlers.profileData(
            args.filename as string,
            args.worksheet as string,
            args.startCell as string,
            args.endCell as string,
            args.hasHeader as boolean ?? true
          );
        case 'excel_search':
          return await this.analysisHandlers.search(
            args.filename as string,
            args.worksheet as string,
            args.searchQuery as string,
            args.searchType as string ?? 'contains',
            args.columnRange as string ?? '',
            args.matchCase as boolean ?? false,
            args.maxResults as number ?? 100
          );
        case 'excel_compare_ranges':
          return await this.analysisHandlers.compareRanges(
            args.filename as string,
            args.worksheet1 as string,
            args.range1Start as string,
            args.range1End as string,
            args.worksheet2 as string ?? '',
            args.range2Start as string,
            args.range2End as string,
            args.compareType as string ?? 'values'
          );

        // Accounting operations
        case 'excel_financial_sum':
          return await this.accountingHandlers.financialSum(args);
        case 'excel_financial_average':
          return await this.accountingHandlers.financialAverage(args);
        case 'excel_running_total':
          return await this.accountingHandlers.runningTotal(args);
        case 'excel_percentage_of_total':
          return await this.accountingHandlers.percentageOfTotal(args);
        case 'excel_year_to_date':
          return await this.accountingHandlers.yearToDate(args);
        case 'excel_accounting_format':
          return await this.accountingHandlers.accountingFormat(args);
        case 'excel_period_comparison':
          return await this.accountingHandlers.periodComparison(args);
        case 'excel_variance_analysis':
          return await this.accountingHandlers.varianceAnalysis(args);
        case 'excel_check_balance':
          return await this.accountingHandlers.checkBalance(args);
        case 'excel_find_anomalies':
          return await this.accountingHandlers.findAnomalies(args);

        // Advanced Accounting operations
        case 'excel_calculate_npv':
          return await this.advancedAccountingHandlers.calculateNPV(args);
        case 'excel_calculate_irr':
          return await this.advancedAccountingHandlers.calculateIRR(args);
        case 'excel_calculate_financial_ratio':
          return await this.advancedAccountingHandlers.calculateFinancialRatio(args);
        case 'excel_create_amortization_schedule':
          return await this.advancedAccountingHandlers.createAmortizationSchedule(args);
        case 'excel_create_aging_report':
          return await this.advancedAccountingHandlers.createAgingReport(args);
        case 'excel_calculate_tax':
          return await this.advancedAccountingHandlers.calculateTax(args);
        case 'excel_convert_currency':
          return await this.advancedAccountingHandlers.convertCurrency(args);
        case 'excel_calculate_depreciation':
          return await this.advancedAccountingHandlers.calculateDepreciation(args);
        case 'excel_calculate_progressive_tax':
          return await this.advancedAccountingHandlers.calculateProgressiveTax(args);
        case 'excel_calculate_xirr':
          return await this.advancedAccountingHandlers.calculateXIRR(args);

        // Formula Analysis operations
        case 'excel_list_formulas':
          return await this.formulaAnalysisHandlers.handleListFormulas(
            args as { filename: string; worksheet: string }
          );
        case 'excel_analyze_formula':
          return await this.formulaAnalysisHandlers.handleAnalyzeFormula(
            args as { filename: string; worksheet: string; cellAddress: string; includeExplanation?: boolean }
          );
        case 'excel_trace_references':
          return await this.formulaAnalysisHandlers.handleTraceReferences(
            args as { filename: string; worksheet: string; cellAddress: string; direction?: string }
          );
        case 'excel_audit_formulas':
          return await this.formulaAnalysisHandlers.handleAuditFormulas(
            args as { filename: string; worksheet: string }
          );

        // Chart operations (previously-undispatched)
        case 'excel_add_chart':
          return await this.chartHandlers.handleAddChart(args);
        case 'excel_update_chart':
          return await this.chartHandlers.handleUpdateChart(args);
        case 'excel_delete_chart':
          return await this.chartHandlers.handleDeleteChart(args);
        case 'excel_list_charts':
          return await this.chartHandlers.handleListCharts(args);

        // Conditional formatting operations (previously-undispatched)
        case 'excel_add_conditional_format':
          return await this.conditionalFormattingHandlers.handleAddConditionalFormat(args);
        case 'excel_remove_conditional_format':
          return await this.conditionalFormattingHandlers.handleRemoveConditionalFormat(args);
        case 'excel_list_conditional_formats':
          return await this.conditionalFormattingHandlers.handleListConditionalFormats(args);

        // Protection operations (previously-undispatched)
        case 'excel_protect_worksheet':
          return await this.protectionHandlers.handleProtectWorksheet(args);
        case 'excel_unprotect_worksheet':
          return await this.protectionHandlers.handleUnprotectWorksheet(args);
        case 'excel_protect_cells':
          return await this.protectionHandlers.handleProtectCells(args);
        case 'excel_protect_workbook':
          return await this.protectionHandlers.handleProtectWorkbook(args);
        case 'excel_unprotect_workbook':
          return await this.protectionHandlers.handleUnprotectWorkbook(args);

        // Data utility operations (previously-undispatched)
        case 'excel_import_csv':
          return await this.advancedDataHandlers.handleImportCsv(args);
        case 'excel_export_csv':
          return await this.advancedDataHandlers.handleExportCsv(args);
        case 'excel_text_to_columns':
          return await this.advancedDataHandlers.handleTextToColumns(args);
        case 'excel_flash_fill':
          return await this.advancedDataHandlers.handleFlashFill(args);
        case 'excel_create_pivot_table':
          return await this.advancedDataHandlers.handleCreatePivotTable(args);

        // System operations
        case 'excel_check_server_health':
          return await this.systemHandlers.healthCheck();

        default:
          return {
            success: false,
            error: `Tool not implemented: ${toolName}`,
          };
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(`Tool execution failed: ${message}`);
      return { success: false, error: message };
    }
  }
}
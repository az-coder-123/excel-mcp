# Excel MCP Server

A Model Context Protocol (MCP) server for Excel operations with enterprise-grade security and clean architecture. Seamlessly integrates with GitHub Copilot, Cline, and other MCP-compatible tools in VS Code.

## Features

- **Complete Excel Operations**: Read, write, and manipulate Excel files (.xlsx, .xls)
- **Clean Architecture**: Follows Single Responsibility Principle for maintainability
- **Enterprise Security**: Robust permission system with path restrictions and access control
- **VS Code Integration**: Works seamlessly with GitHub Copilot and Cline
- **TypeScript**: Full type safety with modern ES2022+ features
- **Zero Deprecated Dependencies**: Uses only current, actively maintained libraries

## Quick Start

### Installation

```bash
# Clone the repository
git clone https://github.com/az-coder-123/excel-mcp.git
cd excel-mcp

# Install dependencies
npm install

# Build the project
npm run build

# Copy example environment file
cp .env.example .env
```

### 📌 Pre-configured for Cline

The server is already configured and connected to Cline! See the [detailed setup guide](docs/SETUP_GUIDE.md) to learn:

✅ **Current status**: Connected and working normally
- Server running: `node dist/index.js`
- Cline configuration: `.cline/mcp_servers.json`
- Configuration file is ready to use

**Read now**: [docs/SETUP_GUIDE.md](docs/SETUP_GUIDE.md) for usage instructions

### Configuration

Edit `.env` file to customize permissions:

```env
# Restrict access to specific directories
MCP_ALLOWED_PATHS=/home/user/documents,/workspace

# Block sensitive system directories
MCP_DENIED_PATHS=/etc/*,/sys/*,C:\Windows\*

# Set maximum file size (50MB default)
MCP_MAX_FILE_SIZE=52428800
```

### Tool Profiles (context-size control)

The server ships **103 tools**, but advertising all of them to an LLM wastes context and hurts tool selection. Choose how many are advertised via `MCP_TOOL_PROFILE`:

| Profile | Advertised tools | Use when |
|---------|-----------------|----------|
| `minimal` *(default)* | 23 | Lean agents covering full workbook & worksheet CRUD, row insert/delete, read/write/sort, formatting, analysis, CSV I/O, and charting with zero overlapping tools |
| `standard` | ~72 | Broad coverage minus niche suites (protection, corporate finance, formula auditing) |
| `full` | all 103 | You need the complete finance/protection/audit toolkits |

```env
# minimal | standard | full   (default: minimal)
MCP_TOOL_PROFILE=minimal
```

> **Backward compatibility:** all 103 tools remain *executable* in every profile — the profile only controls what is advertised in `tools/list`. Legacy tool names (`excel_vlookup`, `excel_find_duplicates`, `excel_add_data_bar`, …) still execute via a built-in alias map, and retired tools return an error pointing at their replacement. See [docs/TOOL_PROFILES.md](docs/TOOL_PROFILES.md) for the consolidation map.

### VS Code Integration

This server works seamlessly with MCP-compatible tools in VS Code. See the dedicated setup guides for detailed configuration instructions:

- **[Google Antigravity Setup](docs/ANTIGRAVITY_SETUP.md)** — Configuration for Google Antigravity IDE and `agy` CLI.
- **[GitHub Copilot Setup](docs/GITHUB_COPILOT_SETUP.md)** — Configuration for GitHub Copilot Chat in VS Code.
- **[Cline Setup](docs/CLINE_SETUP.md)** — Configuration for the Cline extension in VS Code.

## Available Tools

For detailed parameter references, see the [Tools Reference](docs/tools/README.md). The tables below list the full registry (`full` profile); the default `minimal` profile advertises the 23 core tools — see [Tool Profiles](#tool-profiles-context-size-control).

### System

| Tool | Description |
|------|-------------|
| `excel_check_server_health` | Check server health, dependencies, and configuration |

### Workbook Operations

| Tool | Description |
|------|-------------|
| `excel_open_workbook` | Open an Excel file for operations |
| `excel_create_workbook` | Create a new Excel workbook |
| `excel_save_workbook` | Save the workbook to disk |
| `excel_close_workbook` | Close an opened workbook |
| `excel_get_workbook_context` | Get workbook context and state |
| `excel_export_worksheet_to_new_file` | Export worksheet to a new Excel file |

### Worksheet Operations → [Detailed docs](docs/tools/worksheet-operations.md)

| Tool | Description |
|------|-------------|
| `excel_list_worksheets` | List all worksheets in a workbook |
| `excel_add_worksheet` | Add a new worksheet |
| `excel_delete_worksheet` | Delete a worksheet |
| `excel_rename_worksheet` | Rename a worksheet |
| `excel_copy_worksheet` | Copy a worksheet |
| `excel_insert_rows` | Insert rows at position |
| `excel_delete_rows` | Delete rows from position |
| `excel_insert_columns` | Insert columns at letter |
| `excel_delete_columns` | Delete columns from letter |
| `excel_merge_cells` | Merge a cell range |
| `excel_unmerge_cells` | Unmerge cells |
| `excel_add_table` | Add real Excel table (filters + structured refs) |
| `excel_add_filter` | Add auto-filter to range |
| `excel_remove_filter` | Remove auto-filter |

### Cell Operations → [Detailed docs](docs/tools/cell-operations.md)

| Tool | Description |
|------|-------------|
| `excel_read_cell` | Read a single cell value |
| `excel_read_range` | Read multiple cells |
| `excel_write_cell` | Write a value to a cell |
| `excel_write_batch` | Write multiple cells at once |
| `excel_get_cell_info` | Get detailed cell information (type, formula) |
| `excel_copy_range` | Copy a cell range to another location |
| `excel_find_replace` | Find and replace text |
| `excel_sort_range` | Sort a range ascending/descending |
| `excel_get_named_ranges` | List defined named ranges |
| `excel_add_named_range` | Create a new named range |
| `excel_recalculate_formulas` | Recalculate all formulas in the workbook |

### Formatting & Styles → [Detailed docs](docs/tools/README.md#2-formatting--layout)

| Tool | Category | Docs |
|------|----------|------|
| `excel_format_cells` | Multi-attribute styling (font/fill/border/alignment/number format) | [→](docs/tools/style-presets.md) |
| `excel_set_font_style` | Font, size, color, bold/italic/underline | [→](docs/tools/font-and-text.md) |
| `excel_set_rich_text` | Font & Text | [→](docs/tools/font-and-text.md) |
| `excel_set_alignment` | Alignment (incl. centering) | [→](docs/tools/alignment.md) |
| `excel_set_border` | Borders — preset: all / outline / custom | [→](docs/tools/borders.md) |
| `excel_set_fill` | Solid or gradient fill | [→](docs/tools/colors.md) |
| `excel_set_number_format` | Number formats — presets or custom codes | [→](docs/tools/number-formats.md) |
| `excel_apply_table_style` | Style Presets (header + banded rows) | [→](docs/tools/style-presets.md) |
| `excel_auto_fit_columns` | Layout & Dimensions | [→](docs/tools/layout-and-validation.md) |
| `excel_set_column_width` | Layout & Dimensions | [→](docs/tools/layout-and-validation.md) |
| `excel_set_row_height` | Layout & Dimensions | [→](docs/tools/layout-and-validation.md) |
| `excel_freeze_panes` | Layout & Dimensions | [→](docs/tools/layout-and-validation.md) |
| `excel_set_print_area` | Layout & Dimensions | [→](docs/tools/layout-and-validation.md) |
| `excel_add_header_footer` | Layout & Dimensions | [→](docs/tools/layout-and-validation.md) |
| `excel_add_comment` | Notes & Links | [→](docs/tools/layout-and-validation.md) |
| `excel_remove_comment` | Notes & Links | [→](docs/tools/layout-and-validation.md) |
| `excel_add_hyperlink` | Notes & Links | [→](docs/tools/layout-and-validation.md) |
| `excel_add_data_validation` | Validation | [→](docs/tools/layout-and-validation.md) |
| `excel_remove_data_validation` | Validation | [→](docs/tools/layout-and-validation.md) |
| `excel_format_worksheet` | Batch Formatting (whole-sheet report styling) | [→](docs/tools/layout-and-validation.md) |
| `excel_batch_format` | Batch Formatting (multi-range operations) | [→](docs/tools/layout-and-validation.md) |

### Data Utilities & Analytics → [Detailed docs](docs/tools/data-utilities.md)

| Tool | Category | Docs |
|------|----------|------|
| `excel_import_csv` | CSV Transfer | [→](docs/tools/data-utilities.md) |
| `excel_export_csv` | CSV Transfer | [→](docs/tools/data-utilities.md) |
| `excel_manage_duplicates` | Duplicates — find/count/highlight/info/unique/remove | [→](docs/tools/data-utilities.md) |
| `excel_apply_lookup` | Lookups — VLOOKUP or INDEX/MATCH formulas | [→](docs/tools/data-utilities.md) |
| `excel_text_to_columns` | Transformations | [→](docs/tools/data-utilities.md) |
| `excel_flash_fill` | Transformations | [→](docs/tools/data-utilities.md) |
| `excel_split_data_to_worksheets` | Transformations | [→](docs/tools/data-utilities.md) |
| `excel_create_pivot_table` | Pivot Tables | [→](docs/tools/data-utilities.md) |
| `excel_get_column_stats` | Analytics | [→](docs/tools/data-utilities.md) |
| `excel_filter_data` | Analytics | [→](docs/tools/data-utilities.md) |
| `excel_group_aggregate` | Analytics | [→](docs/tools/data-utilities.md) |
| `excel_profile_data` | Analytics | [→](docs/tools/data-utilities.md) |
| `excel_search` | Search | [→](docs/tools/data-utilities.md) |
| `excel_compare_ranges` | Range Comparison | [→](docs/tools/data-utilities.md) |

### Visualizations & Protection → [Charts](docs/tools/charts-and-visuals.md) | [Protection](docs/tools/protection.md)

| Tool | Category | Docs |
|------|----------|------|
| `excel_add_chart` | Charts | [→](docs/tools/charts-and-visuals.md) |
| `excel_update_chart` | Charts | [→](docs/tools/charts-and-visuals.md) |
| `excel_delete_chart` | Charts | [→](docs/tools/charts-and-visuals.md) |
| `excel_list_charts` | Charts | [→](docs/tools/charts-and-visuals.md) |
| `excel_add_conditional_format` | Conditional Formats (incl. data bars, color scales, icon sets via ruleType) | [→](docs/tools/charts-and-visuals.md) |
| `excel_remove_conditional_format` | Conditional Formats | [→](docs/tools/charts-and-visuals.md) |
| `excel_list_conditional_formats` | Conditional Formats | [→](docs/tools/charts-and-visuals.md) |
| `excel_protect_worksheet` | Protection | [→](docs/tools/protection.md) |
| `excel_unprotect_worksheet` | Protection | [→](docs/tools/protection.md) |
| `excel_protect_cells` | Protection | [→](docs/tools/protection.md) |
| `excel_protect_workbook` | Protection | [→](docs/tools/protection.md) |
| `excel_unprotect_workbook` | Protection | [→](docs/tools/protection.md) |

### Formula Engineering & Auditing → [Detailed docs](docs/tools/formula-analysis.md)

| Tool | Category | Docs |
|------|----------|------|
| `excel_list_formulas` | Inventory | [→](docs/tools/formula-analysis.md) |
| `excel_analyze_formula` | Structure + plain-language explanation | [→](docs/tools/formula-analysis.md) |
| `excel_trace_references` | Precedent/dependent tracing (direction param) | [→](docs/tools/formula-analysis.md) |
| `excel_audit_formulas` | Worksheet audit incl. circular-reference scan | [→](docs/tools/formula-analysis.md) |

### Accounting & Finance → [Detailed docs](docs/tools/README.md#6-accounting--corporate-finance)

| Tool | Category | Docs |
|------|----------|------|
| `excel_financial_sum` | Financial Calculations | [→](docs/tools/financial-calculations.md) |
| `excel_financial_average` | Financial Calculations | [→](docs/tools/financial-calculations.md) |
| `excel_running_total` | Financial Calculations | [→](docs/tools/financial-calculations.md) |
| `excel_percentage_of_total` | Financial Calculations | [→](docs/tools/financial-calculations.md) |
| `excel_year_to_date` | Financial Calculations | [→](docs/tools/financial-calculations.md) |
| `excel_accounting_format` | Accounting Formats (any currency incl. VND via currencySymbol "₫"; negative red/parens) | [→](docs/tools/accounting-formats.md) |
| `excel_period_comparison` | Financial Analysis | [→](docs/tools/financial-analysis.md) |
| `excel_variance_analysis` | Financial Analysis | [→](docs/tools/financial-analysis.md) |
| `excel_check_balance` | Financial Analysis | [→](docs/tools/financial-analysis.md) |
| `excel_find_anomalies` | Financial Analysis | [→](docs/tools/financial-analysis.md) |
| `excel_calculate_npv` | Investment Analysis | [→](docs/tools/investment-analysis.md) |
| `excel_calculate_irr` | Investment Analysis | [→](docs/tools/investment-analysis.md) |
| `excel_calculate_xirr` | Investment Analysis | [→](docs/tools/investment-analysis.md) |
| `excel_calculate_financial_ratio` | Investment Analysis | [→](docs/tools/investment-analysis.md) |
| `excel_create_amortization_schedule` | Loan & Debt | [→](docs/tools/loan-and-debt.md) |
| `excel_create_aging_report` | Loan & Debt | [→](docs/tools/loan-and-debt.md) |
| `excel_calculate_tax` | Tax & Currency | [→](docs/tools/tax-and-currency.md) |
| `excel_calculate_progressive_tax` | Tax & Currency | [→](docs/tools/tax-and-currency.md) |
| `excel_convert_currency` | Tax & Currency | [→](docs/tools/tax-and-currency.md) |
| `excel_calculate_depreciation` | Asset Depreciation | [→](docs/tools/depreciation.md) |

### Usage Examples & Reference

- [Examples](docs/tools/examples.md) — Practical usage examples for all tool groups
- [Reference](docs/tools/reference.md) — Color codes, border styles, font names, AARRGGBB format

## Security Features

### Permission Levels

- **read**: Read-only access to Excel files
- **write**: Create and modify Excel files
- **delete**: Delete worksheets and clear data
- **admin**: Full administrative access

### Path Restrictions

Configure allowed and denied paths using wildcards:

```env
# Allow only specific directories
MCP_ALLOWED_PATHS=/workspace/*,/home/user/documents/*

# Block sensitive system paths
MCP_DENIED_PATHS=/etc/*,/sys/*,/proc/*,C:\Windows\*
```

### File Size Limits

Prevent processing of excessively large files:

```env
MCP_MAX_FILE_SIZE=52428800  # 50MB
```

### Extension Whitelist

Only process specific file types (configured by default):

- `.xlsx` - Excel Workbook
- `.xls` - Excel 97-2003 Workbook
- `.xlsm` - Excel Macro-Enabled Workbook
- `.xlsb` - Excel Binary Workbook

## Architecture

```
excel-mcp/
├── src/
│   ├── index.ts                 # Application entry point
│   ├── types/
│   │   └── index.ts            # Type definitions
│   ├── security/
│   │   └── permission-checker.ts # Access control
│   ├── services/
│   │   └── excel-service.ts    # Excel operations
│   ├── tools/
│   │   ├── tool-definitions.ts # Tool schemas
│   │   └── tool-handler.ts     # Tool execution
│   ├── server/
│   │   └── excel-mcp-server.ts # MCP server core
│   └── utils/
│       └── logger.ts           # Logging utility
├── docs/
│   ├── AI_WORKFLOW.md          # AI agent SOP & collaboration guidelines
│   ├── ARCHITECTURE.md         # Architecture details
│   ├── API.md                  # API reference
│   ├── SECURITY.md             # Security guide
│   └── TROUBLESHOOTING.md      # Common issues
└── dist/                       # Compiled JavaScript
```

### Design Principles

1. **Single Responsibility**: Each class/module has one clear purpose
2. **Dependency Injection**: Components are loosely coupled
3. **Type Safety**: Full TypeScript coverage with strict mode
4. **Error Handling**: Comprehensive error catching and reporting
5. **Security First**: Permission checks before all operations

## Development

### Scripts

```bash
# Development with hot reload
npm run dev

# Build for production
npm run build

# Run tests
npm test

# Lint code
npm run lint

# Format code
npm run format

# Clean build artifacts
npm run clean
```

### Project Structure

- `src/` - TypeScript source files
- `dist/` - Compiled JavaScript output
- `docs/` - Documentation
- `package.json` - Dependencies and scripts
- `tsconfig.json` - TypeScript configuration

## Environment Variables

| Variable | Description | Default |
|----------|-------------|---------|
| `MCP_SERVER_NAME` | Server identifier | `excel-mcp` |
| `MCP_SERVER_VERSION` | Server version | `1.0.0` |
| `MCP_LOG_LEVEL` | Logging verbosity | `info` |
| `MCP_ALLOWED_PATHS` | Comma-separated allowed paths | All paths |
| `MCP_DENIED_PATHS` | Comma-separated denied paths | System paths |
| `MCP_MAX_FILE_SIZE` | Maximum file size in bytes | `52428800` (50MB) |

## Troubleshooting

### Common Issues

**"Permission denied" errors**
- Check your `MCP_ALLOWED_PATHS` configuration
- Ensure the file isn't in a denied path
- Verify you have the required permission level

**"Workbook not opened" errors**
- Call `excel_open_workbook` before other operations
- Check that the file path is correct
- Ensure the file isn't corrupted

**TypeScript compilation errors**
- Run `npm install` to ensure all dependencies are installed
- Check Node.js version (requires >= 18.0.0)

For more troubleshooting help, see [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md).

## License

MIT License - see [LICENSE](LICENSE) file for details.

## Contributing

Contributions are welcome! Please read our contributing guidelines and code of conduct.

## Support

- GitHub Issues: [Report bugs](https://github.com/az-coder-123/excel-mcp/issues)
- Documentation: [Full docs](docs/)
- Tools Reference: [Tools index](docs/tools/README.md)

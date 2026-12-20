# Security Policy

## Supported Versions

| Version | Supported |
| ------- | --------- |
| 1.x     | Yes       |

## Security Architecture

Excel MCP Server enforces defense-in-depth filesystem security through `PermissionChecker`:

- **Default-deny path containment**: `MCP_ALLOWED_PATHS` defaults to the current working directory (`process.cwd()`).
- **Denied system paths**: Sensitive OS directories (`/etc/*`, `/sys/*`, `/proc/*`, `C:\Windows\*`, `C:\Program Files\*`) are blocked with higher priority than allow rules.
- **File size limits**: Enforces `MCP_MAX_FILE_SIZE` (default 50 MB).
- **Extension allowlist**: Only `.xlsx`, `.xls`, `.xlsm`, and `.xlsb` are permitted.
- **No external network access**: All tools run locally (`openWorldHint: false`) and expose explicit MCP `readOnlyHint` / `destructiveHint` annotations.

For full configuration details, see [docs/SECURITY.md](docs/SECURITY.md).

## Reporting a Vulnerability

If you discover a security vulnerability, please **do not** open a public issue. Instead, report it privately via [GitHub Security Advisories](https://github.com/az-coder-123/excel-mcp/security/advisories/new) with reproduction steps and impact details. We will acknowledge receipt within 72 hours.

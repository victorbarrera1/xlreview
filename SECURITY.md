# Security policy

## Supported versions

Only the latest release of xlreview gets security fixes.

## What xlreview does with your files

xlreview only reads the workbooks you give it, with openpyxl, and never runs macros, never
evaluates formulas and never connects to the network. `xlreview git-setup` writes git
configuration and a `.gitattributes` file and nothing else. The MCP server reads the paths
an agent passes to it and never writes files.

## Reporting a vulnerability

Please do not open a public issue. Use GitHub's private vulnerability reporting
(**Security > Report a vulnerability** on the repository) and include a workbook or steps
that show the problem. You will get an answer within a week.

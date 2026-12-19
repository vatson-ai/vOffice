# Security

## Report a vulnerability

Please report security problems privately through GitHub:
[open a security advisory](https://github.com/vatson-ai/vOffice/security/advisories/new).
Do not open a public issue.

Tell us the package and version, what an attacker can do, and the smallest
input that shows it (a spec, a file, or a tool call). We aim to reply within
five working days and agree a disclosure date with you. We credit reporters in the
advisory unless you ask us not to.

## Supported versions

The latest published minor version of each package gets security fixes.

## Scope

In scope:

- Reading untrusted files with `@vatsonai/office-read` or the `read_text`
  tool: zip bombs, size caps that can be passed, crashes, reading outside the
  given path, hidden content that is not marked.
- Specs that make the compilers write a file that runs code when opened
  (formulas in CSV, external links, macros), fetch from the network, or write
  outside the sandbox `office/` folder (eve) or the out folder (MCP, AI SDK).
- The MCP server: `read_text` reading outside the allowed folders, the HTTP
  transport answering without the bearer token, or to a page on another
  host name (DNS rebinding).
- The child processes the packages start (LibreOffice, IronCalc): arguments
  built from input, temp files left behind.
- Secrets or telemetry: any value read from the environment other than
  `OFFICE_SOFFICE_PATH` and `OFFICE_PDFTOPPM_PATH`, any network request.

Out of scope:

- Bugs in LibreOffice, Poppler, eve or a model provider. Please report those
  to their maintainers.
- A model that follows instructions found in a file. `read_text` marks file
  content and hidden parts to lower this risk; it cannot remove it. Gate tools
  with side effects on approval.
- Content a model writes into a file (wrong figures, invented facts).

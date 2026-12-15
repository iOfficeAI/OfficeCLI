# officecli

CLI for reading and writing Office documents (`.docx`, `.xlsx`, `.pptx`) via a
document DOM API.

```bash
npm install -g @officecli/officecli
# or run without installing:
npx @officecli/officecli --help
```

The native binary for your platform (macOS / Linux / Windows, x64 / arm64)
arrives as a per-platform package that npm selects for you — see
[Installing without network access](#installing-without-network-access). If
that package is unavailable, it is downloaded instead from the official release
mirror (`d.officecli.ai`, with GitHub Releases as a fallback) and verified
against its published `SHA256SUMS`. macOS builds are Developer ID signed and
notarized.

## Usage

```bash
officecli create report.docx
officecli add report.docx /body --type paragraph --prop text="Hello"
officecli get report.docx '/body/p[1]'
officecli --help
```

## Notes

- Supported platforms: macOS (arm64/x64), Linux glibc & musl/Alpine
  (arm64/x64), Windows (arm64/x64).
- Set `OFFICECLI_SKIP_BINARY_DOWNLOAD=1` to skip the download during
  `npm install` (the binary is then fetched on first run).

## Installing without network access

The binary is also published as one package per platform —
`@officecli/officecli-darwin-arm64`, `@officecli/officecli-linux-x64-musl`,
`@officecli/officecli-win32-arm64` and the rest. They are listed as
`optionalDependencies`, so npm installs the one that matches the machine and
skips the others, and when it is present nothing is downloaded at install or at
first run.

This matters where `d.officecli.ai` and GitHub are unreachable but a registry
mirror is not: point npm at the mirror, or install the platform package from a
tarball first, and the CLI works with no other network access.

```bash
# a registry that carries both, or a pre-staged tarball beside the package
npm install -g @officecli/officecli @officecli/officecli-linux-x64
npm install -g @officecli/officecli ./officecli-linux-x64-1.0.163.tgz
```
- Source, issues and full docs:
  <https://github.com/iOfficeAI/OfficeCLI>

Licensed under Apache-2.0.

# 🗃️ Source control and generated files

[![Text: LF in Git](https://img.shields.io/badge/Text-LF_in_Git-0969da?style=flat-square)](#-verify-a-checkout)
[![VBA: CRLF checkout](https://img.shields.io/badge/VBA-CRLF_checkout-217346?style=flat-square)](#-verify-a-checkout)

These rules implement issue #5 for the selected Excel/VBA architecture. The
tracked source remains text first; a workbook is a host artifact, not the
canonical calculation source.

- Git stores text with LF. Exported `.bas`, `.cls` and `.frm` files check out
  with CRLF for Windows desktop Excel. `.frx` companions, Office packages and
  Registry Editor exports (`.reg`, UTF-16 by default) are binary, so Git never
  converts their line endings (#235). Documentation, configuration, Python and JavaScript check out
  with LF. `.editorconfig` guides editors; `.gitattributes` controls Git.
- No VBA encoding conversion is configured. A supported-host round trip of
  the ASCII sources passed on 2026-12-11 (#14, #15): the modules exported
  back equal the commit's files. The
  ASCII-only repository convention in [VBA house style](VBA_HOUSE_STYLE.md)
  is a source-authoring rule, not a validated VBE encoding or code-page claim.
- Ignore generated workbooks, reports, caches, secrets and workstation files.
  Keep exported source, fixtures and repository configuration trackable.
  The approved macro-free template, `src/workbook/LCR_Template.xlsx` (#179),
  has one exact rooted negation rule in `.gitignore` and one entry with its
  SHA-256 in `.github/binary-allowlist.json`; no generic exception. Its
  component manifest is `tools/vba-projects.json` (#14), which the
  `vba-manifest` gate keeps equal to the tracked components.
- Create `src/`, `tests/` and `templates/` only with meaningful content,
  following [the proposed layout](REPOSITORY_STRUCTURE.md).

## 🧪 Verify a checkout

From a fresh checkout at the exact candidate commit:

```sh
git status --short
git ls-files --eol
git check-attr text eol -- src/core/CORE_Engine.bas
git check-ignore -v -- test-results/sample.json scratch.xlsm
git diff --check
```

The first command should be empty. A VBA module, such as
`src/core/CORE_Engine.bas`, should show `i/lf` and `w/crlf` on Windows;
repository Markdown should show LF in both locations.
Check generated outputs using `git check-ignore`; source and fixtures should
remain visible. Never run `git add -f` on an ignored workbook without an
explicit reviewed entry in `.github/binary-allowlist.json`: the `binaries`
gate rejects any other tracked binary outside `docs/methodology/sources/`,
except a UserForm `.frx` beside its `.frm`.

For a new `.gitattributes` policy, inspect `git add --renormalize .` and
`git diff --cached --check` before committing a separate mechanical change.
Whitespace gates must read index/commit bytes (for example `git show HEAD:path`),
not flag the CRLF working-tree bytes imposed by `eol=crlf`. Both a clean
checkout and an unchanged export/import round trip are needed before claiming
supported host behavior. The host round trip is recorded in #14 and #15.

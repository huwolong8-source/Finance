# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this repo is

A marketplace of Claude Cowork/Claude Code **plugins** for financial services professionals. There is no application code, build, lint, or test suite — every plugin is file-based (Markdown + JSON): skills, slash commands, hooks, and MCP connector definitions. "Development" means editing these files directly; changes take effect immediately with no build step.

## Repository layout

```
├── .claude-plugin/marketplace.json   # Registers every plugin (name, source path, description)
├── financial-analysis/               # Core plugin — install first, provides shared MCP connectors
├── investment-banking/               # Add-on plugin
├── equity-research/                  # Add-on plugin
├── private-equity/                   # Add-on plugin
├── wealth-management/                # Add-on plugin
├── partner-built/lseg/                # Partner plugin (LSEG data/analytics)
├── partner-built/spglobal/            # Partner plugin (S&P Global data/analytics)
└── claude-in-office/                  # Office add-in deployment/setup plugin (not finance workflow)
```

`financial-analysis` is the required core plugin — it centralizes all MCP data connectors (Daloopa, Morningstar, S&P Global, FactSet, Moody's, MT Newswires, Aiera, LSEG, PitchBook, Chronograph, Egnyte) in its `.mcp.json`. The function-specific add-on plugins (investment-banking, equity-research, private-equity, wealth-management) have no `.mcp.json` of their own — they rely on financial-analysis being installed alongside them.

## Plugin structure

Every plugin follows the same layout, registered via `marketplace.json` -> `source` path:

```
plugin-name/
├── .claude-plugin/plugin.json   # Manifest: name, version, description, author
├── .mcp.json                    # MCP server connections (only in financial-analysis and partner-built plugins)
├── commands/*.md                # Slash commands, invoked as /command-name (frontmatter: description, argument-hint)
├── hooks/hooks.json             # Event-driven automation (currently empty `[]` in most plugins)
├── skills/<skill-name>/SKILL.md # Domain knowledge Claude loads automatically when relevant
│   ├── references/              # Supporting reference docs a skill can pull in
│   ├── scripts/                 # Helper scripts (e.g. Python) a skill's workflow shells out to
│   └── assets/                  # Templates (e.g. PPT layouts) a skill uses as a starting point
└── .claude/*.local.md(.example) # Gitignored user/firm-specific customization (name, sector focus, templates)
```

Commands are thin orchestrators: they typically describe a multi-step workflow and explicitly tell Claude to load one or more skills in sequence (e.g. `/dcf` loads `comps-analysis` first, then `dcf-model`, passing comps output as DCF input). Read the command file to see which skills it composes and in what order before modifying either.

## Key conventions inside skills

- **Excel-producing skills (DCF, comps, LBO, 3-statement models) are formula-first, non-negotiable**: every derived cell must be a live Excel formula (`ws["D20"] = "=D19*(1+$B$8)"`), never a Python-computed value written as a number. Only raw historicals, assumption drivers, and current market data may be hardcoded.
- These skills distinguish two runtime environments and require different APIs:
  - **Office JS** (running inside Excel as an Office Add-in): use `range.formulas`, `range.format.*`; never `range.values` for derived cells. Watch the merged-cell pitfall — set the value on the single top-left cell *before* calling `.merge()`, never after.
  - **Standalone .xlsx generation** (no live Excel session): use Python/`openpyxl`, then run the skill's `scripts/recalc.py` (or equivalent) before delivery.
- Modeling skills instruct Claude to build and confirm step-by-step with the user (raw inputs → projections → FCF → WACC → terminal value → sensitivity) rather than generating the full model in one shot, so assumption errors are caught before they propagate downstream.
- Sensitivity tables use an odd number of rows/columns (5×5 or 7×7) with the base case as the exact center cell, as a built-in correctness check.
- `dcf-model` has a `requirements.txt` (openpyxl, requests) and `TROUBLESHOOTING.md` — check both when debugging that skill's generated models.

## Customizing plugins for a firm

Firm-specific customization lives in gitignored `.claude/*.local.md` files (copy from the checked-in `*.local.md.example` template) — these carry things like analyst name, sector focus, and deal parameters, and should never be committed with real firm/personal data. PPT branding templates are taught via the `/ppt-template` command rather than hand-edited.

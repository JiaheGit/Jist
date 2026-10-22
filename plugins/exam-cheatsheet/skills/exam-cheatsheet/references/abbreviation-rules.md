# Two-Tier Abbreviation Rules (`abbreviation-rules.md`)

## Tier 1: Universal Lossless Symbols (Applied Automatically in Pass 1)
These symbols and phrase tightenings require no user confirmation because every student immediately understands them:
- `"It is important to note that "` -> `""`
- `"due to the fact that"` -> `"because"`
- `"in order to"` -> `"to"`
- `"with respect to"` -> `"w.r.t."`
- `"as well as"` -> `"&"`
- `"and/or"` -> `"/"`
- `"for example"` -> `"e.g."`
- `"that is to say"` -> `"i.e."`
- `"versus"` -> `"vs."`
- `"approximately"` -> `"≈"` (not `~`, which is the subscript marker)
- `"greater than"` / `"less than"` -> `">"` / `"<"` only when a number follows (`"no less than"` and `"less than ideal"` are left alone)

## Tier 2: Course-Specific Abbreviations (Requires Interactive User Approval)
Course-specific acronyms must be presented in a candidate table during `cheatsheet-estimate` / `cheatsheet-condense` so the user can approve or customize them before `condense` is executed:
- **Standard Domain Acronyms (`DEFAULT_TIER2_ABBRS`)**:
  - `Supply Chain Management -> SCM`
  - `Supply Chain Risk Management -> SCRM`
  - `Supply Chain -> SC`
  - `Economic Order Quantity -> EOQ`
  - `Revenue Management -> RM`
  - `Logistics Network Design -> LND`
  - `Demand Forecasting -> DF`
  - `Greater Bay Area -> GBA`
  - `Moving Averages -> MA`
  - `Weighted Moving Averages -> WMA`
  - `Exponential Smoothing -> ES`
  - `Mean Absolute Deviation -> MAD`
  - `Mean Squared Error -> MSE`
  - `Mean Absolute Percent Error -> MAPE`
  - `Tracking Signal -> TS`
  - `Critical Ratio -> CR`
  - `Baltic Dry Index -> BDI`
  - `Stock Keeping Unit -> SKU`
- **Acronyms the draft already defines** (`Online Analytical Processing (OLAP)`) are discovered automatically by `estimate` and listed with `"source": "defined_in_draft"`; the built-in list above is supply-chain specific and simply finds nothing in other courses.
- **Never leave an acronym undefined**: if an approved term is never defined in the draft, `condense` keeps its first occurrence as `Full Term (ABBR)` and abbreviates the rest.
- **Avoid Cryptic Word Clippings by Default**:
  - Do NOT automatically clip ordinary English words into awkward fragments (`Low Price -> Low Pric`, `experiments -> expment`, `logistics -> lgsts`, `decision -> deci`, `description -> desc`, `negative -> neg`, `end-to-end -> end-to-e`) unless the user specifically requests them.

## Two-Way Parenthetical Definition Protection (`apply_abbreviations_to_md`)
When applying Tier-2 abbreviations, `scripts/build.py` uses **2-phase longest-first definition shielding**:
1. **Phase 1 (Shield Definitions)**: Before any replacement runs, all forward parenthetical definitions (`Full Term (ABBR)`, `Full Term (++ABBR++)`, `Full Term (***ABBR***)`) AND reverse parenthetical definitions (`ABBR (Full Term)`, `++**3PL**++ (Third-Party Logistics)`) across all dictionary entries are shielded with temporary tokens (`\x00DEF_i\x00`).
2. **Phase 2 (Shield Replaced Tokens)**: Standalone occurrences of `Full Term` outside definitions are replaced longest-first (`Supply Chain Management -> SCM` before `Supply Chain -> SC`) and immediately shielded (`\x00REP_j\x00`) so shorter overlapping phrases (`Supply Chain -> SC`, `Moving Averages -> MA`) never corrupt longer terms (`Supply Chain Management (SCM)` or `Weighted Moving Averages (++WMA++)`).

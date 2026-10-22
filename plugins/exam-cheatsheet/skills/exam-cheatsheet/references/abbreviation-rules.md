# Two-Tier Abbreviation Rules

## Tier 1: Lossless phrase tightening (automatic in Pass 1)
Every reader understands these immediately, so no confirmation is needed:
- Filler removed: `It is important to note that`, `It should be noted that`, `Please note that`, `As a matter of fact,` (the next word is re-capitalised)
- `due to the fact that` → `because`; `in order to` → `to`; `with respect to` → `w.r.t.`
- `as well as` → `&`; `and/or` → `/`; `for example` → `e.g.`; `that is to say` → `i.e.`; `versus` → `vs.`
- `approximately` → `≈` (never `~`, which is the subscript marker)
- `greater than` / `less than` → `>` / `<` **only before a number** (`no less than 3`, `less than ideal` stay unchanged)

## Tier 2: Course abbreviations (always user-approved)
`estimate` lists candidates in `tier2_abbreviation_candidates`; the user approves a subset, which goes into `abbr.json`.

**Where candidates come from**
1. **`"source": "defined_in_draft"`**: acronyms the user's own notes define as `Full Term (ABBR)`, e.g. `Entity Relationship Diagram (ERD)`, `Research and Development (R&D)`, `Capital Asset Pricing Model (CAPM)`. The initials must match exactly (stopwords like *of/and/the* are skipped), so irregular acronyms such as `Online Analytical Processing (OLAP)` or ones with digits (`3NF`) are not proposed; suggest them yourself if useful.
2. **`"source": "default_list"`**: a small built-in list (`DEFAULT_TIER2_ABBRS` in `scripts/build.py`) left over from a supply-chain course (`Supply Chain Management → SCM`, `Economic Order Quantity → EOQ`, `Stock Keeping Unit → SKU`, …). It only fires when those exact phrases appear.
3. **Your own suggestions**: long terms that repeat 3+ times and have a standard acronym in that field (`Deoxyribonucleic Acid → DNA`, `Gross Domestic Product → GDP`). Present them in the same table for approval.

**Rules**
- **Never leave an acronym undefined.** If an approved term is never defined in the draft, `condense` keeps its first use as `Full Term (ABBR)` and abbreviates later uses.
- **No word clippings** (`experiments → expment`, `description → desc`, `negative → neg`) unless the user explicitly asks for them. Abbreviations must be real, recognisable acronyms or symbols.
- Apply with `condense --abbr-json abbr.json` (approved pairs only). `--apply-default-tier2` applies the whole built-in list and is only for a user who approved all of it.

## Definition protection (`apply_abbreviations_to_md`)
1. **Shield definitions first.** Both `Full Term (ABBR)` and `ABBR (Full Term)`, including formatted forms such as `Full Term (++ABBR++)` or `++**ABBR**++ (Full Term)`, are protected before any replacement.
2. **Replace longest terms first.** `Mean Squared Error → MSE` runs before a shorter rule like `Squared Error → SE` could touch it, and each replacement is shielded immediately so shorter rules never corrupt longer ones.

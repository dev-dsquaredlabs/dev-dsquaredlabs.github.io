# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Context

CFPB (Consumer Financial Protection Bureau) dashboard — a digital health/data platform. Currently pre-code: contains design spec and source data only.

**Source files:**
- `Design/verdana-health-design-system-DESIGN (1).md` — full design system spec
- `Data/cfpb_data.xlsx` — source dataset

## Skills — invoke before any task

ALWAYS check for and invoke relevant `superpowers` skills before responding. Even 1% chance = invoke it.

| Skill | When |
|---|---|
| `superpowers:test-driven-development` | writing features or fixing bugs |
| `superpowers:systematic-debugging` | diagnosing errors or unexpected behavior |
| `superpowers:brainstorming` | design decisions, architecture choices |
| `superpowers:writing-plans` | complex multi-step tasks |
| `superpowers:executing-plans` | executing an existing plan |
| `superpowers:subagent-driven-development` | tasks benefiting from parallel agents |
| `superpowers:finishing-a-development-branch` | before marking work done |
| `superpowers:verification-before-completion` | verifying correctness |
| `superpowers:requesting-code-review` / `superpowers:receiving-code-review` | code reviews |
| `superpowers:using-git-worktrees` | isolated branch work |
| `superpowers:using-superpowers` | unsure which skill applies |

## Design System: Verdana Health

All UI must follow the Verdana Health design system.

### Color Tokens
| Token | Hex | Use |
|-------|-----|-----|
| Primary Navy | `#0F172A` | Primary actions, headers |
| Secondary Slate | `#64748B` | Secondary text, borders |
| Tertiary Sage | `#059669` | Links, CTAs, interactive highlights |
| Background | `#F8FAFC` | Page background |
| Surface | `#FFFFFF` | Card backgrounds |
| Success | `#22C55E` | Healthy range, confirmed |
| Warning | `#EAB308` | Pending, caution |
| Error | `#EF4444` | Critical, out of range |
| Info | `#0EA5E9` | Informational |

### Typography
- Headlines: **Plus Jakarta Sans**
- Body: **DM Sans**
- Numeric data / lab values: **Fira Code** (monospace, for tabular alignment)

### Spacing
Base unit 8px. Scale: xs=4, sm=8, md=16, lg=24, xl=32, 2xl=48, 3xl=64.

### Key Design Rules
- Sage green (`#059669`) reserved for interactive elements and positive states only — not decorative
- Use 8px border-radius consistently on cards, buttons, inputs
- No heavy shadows — use diffused elevation system (see design doc for exact shadow values)
- Status chips: uppercase labels, 0.5px letter-spacing, 12px/500 font
- Lab results and numeric vitals must use Fira Code for alignment
- Prefer progressive disclosure over dense data layouts

### Component States
- Disabled: 0.4 opacity, `cursor: not-allowed`, all hover/focus suppressed
- Input focus ring: 3px `#0F172A18`
- Input error ring: 3px `#EF444418`

## Architecture Notes

No framework chosen yet. When building:
- Design tokens should be implemented as CSS custom properties or a Tailwind theme extension matching the values above
- The data source is `Data/cfpb_data.xlsx` — will need parsing (xlsx/SheetJS or server-side equivalent)

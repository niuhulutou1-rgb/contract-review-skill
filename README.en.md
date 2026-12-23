# Contract Review Skill

A Chinese commercial contract review and delivery skill for lawyers, in-house counsel, and legal teams. Its review checklists are synthesized from He Li's *Guide to Contract Drafting & Review: Three Perspectives and Four Steps (5th Ed.)* and Zhang Haiyan's *Contract Review Thinking System and Practical Skills (2nd Ed.)*, covering **22 common Chinese commercial contract types**, a 6-step practice SOP, and Python OOXML scripts that output a Track-Changes reviewed `.docx`, a clean signing-ready `.docx`, and a formatted Risk Memo — plus a post-edit consistency check.

> The goal is not generic text commentary, but turning intake checks, three-layer review, minimal redlining, 3-file Word delivery, and final-draft consistency checking into one repeatable workflow.

## Problems Addressed

- **Surface edits that miss structural defects**: Fixing phrasing while missing required corporate resolutions, "effective upon registration" issues, or invalid arbitration clauses.
- **Over-editing counterparty drafts**: Rewriting harmless text creates unnecessary negotiation friction; silent deletions hinder partner review.
- **Formatting loss & AI traces**: Copy-pasting chat replies breaks Word layout; AI clichés and tool metadata weaken deliverables.
- **Unverified entity facts**: Skipping registration, credit code, authorization, and litigation checks or guessing missing details.
- **Post-edit final-draft errors**: After human edits are returned, skipped risk-memo numbers, broken cross-references, and missed related clauses frequently occur.

## Coverage: 22 Chinese Commercial Contract Types

Organized into 5 groups and loaded on demand ([references/contracts/INDEX.md](./references/contracts/INDEX.md)):

- **Transactions & Assets (4)**: Sales, Lease, Financial Lease, Gift
- **Financing & Credit (3)**: Loan, Guarantee/Security, Debt Assignment
- **Services & Construction (7)**: Entrustment, Carriage, Work-for-Hire, Intermediary, Advertising, Consulting Service, Construction
- **Corporate, Investment & Cooperation (5)**: Capital Contribution, Equity Transfer, Nominee Shareholding, Partnership, Investment Promotion
- **Ancillary & Lifecycle (3)**: NDA/Confidentiality, Supplemental Agreement, Termination Agreement

Each guide includes transaction structure positioning, opposing-party stance comparison, a clause checklist, common pitfalls, minimal-edit comment angles, and related-clause cross-checks.

## 6-Step Workflow

1. **Standardized Naming & Isolated Folder** (`01-原合同` to `05-沟通记录`, standardized filenames for original, reviewed, clean, and risk memo `.docx`)
2. **Pre-Review Fact Check** (entity registration/credit code/address/legal rep, signatory authorization & litigation/enforcement status, drafting party stance, deadline — mark unverified items for manual check, never fabricate)
3. **Three-Layer Review + Contract-Type Routing** (transaction structure → contract form → clauses & wording)
4. **Minimal Redlining & Comments** (native Track Changes `<w:ins>`/`<w:del>`, no silent deletion, Reason/Risk/Suggestion comments, consistent wording, clean author/metadata without AI clichés)
5. **3-File Delivery & Standard Message** (reviewed DOCX, clean DOCX, risk memo DOCX)
6. **Human-Edited Return Check & Rebuild** (`audit_final_package.py` checks risk-memo numbering, clause numbering, cross-references & clause shifts, related clauses, draft-note residue, placeholders, and AI traces on the accepted text, then rebuilds the final 3 files)

## Installation & Verification

```bash
git clone https://github.com/niuhulutou1-rgb/contract-review-skill.git
cd contract-review-skill
pip3 install -r requirements.txt
python3 tests/test_pipeline.py
```

Link into your Agent Skills directory:

```bash
ln -s "$(pwd)" ~/.gemini/config/skills/contract-review-skill
ln -s "$(pwd)" ~/.agents/skills/contract-review-skill
```

## Key Files

- [README.md](./README.md) — Full Chinese documentation
- [SKILL.md](./SKILL.md) — Execution entry point, review rules, and 6-step workflow
- [references/contracts/INDEX.md](./references/contracts/INDEX.md) — Index for all 22 contract guides
- [scripts/README.md](./scripts/README.md) — Documentation for the 6 DOCX and audit scripts
- [examples/sample-outputs/](./examples/sample-outputs/) — Sample anonymized outputs and audit report
- [tests/test_pipeline.py](./tests/test_pipeline.py) — End-to-end automated tests

## License & Notes

Released under the [MIT License](./LICENSE). Review rules were organized using [book-to-skill](https://github.com/virgiliojr94/book-to-skill) and rewritten as original checklists without verbatim book excerpts. For legal workflow assistance only — not formal legal advice.

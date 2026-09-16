---
name: bdo-bid-proposal-builder
description: Use when a user provides proposal content in Markdown and needs a consistently structured, professional BDO-styled Word bid proposal generated from it.
---

## Purpose
Create a polished Word bid proposal from user-supplied Markdown while applying the same content hierarchy and visual conventions every time.

## Uses
- Agent capabilities: code interpreter
- Packaged references: `references/bdo-style.json`, `references/proposal-structure.md`
- Packaged script: `scripts/main.py`

## Instructions
1. Ask the user to upload or paste the completed Markdown containing the proposal title, reference, quotation date, section headings, narrative, lists and tables.
2. Check that the Markdown includes a title plus the required proposal sections. If information is missing, list the missing headings and ask for only those items.
3. **Format the Markdown for the Python parser prior to saving. Ensure the following specific markdown triggers are used for custom styling:**
   - Use `PROPOSAL OVERVIEW` on its own line above the contents to trigger the red eyebrow text.
   - For the Table of Contents or main ordered lists, use a leading zero (e.g., `01 `, `02 `) to trigger the BDO Red and Charcoal two-tone list style.
   - For emphasized boxes or callouts, use a blockquote starting with `> Callout: [Title]` to trigger the grey background and red border layout.
4. Preserve the user's meaning, figures, names, legal text and section order. Improve grammar and professional tone only when requested; never invent commercial, legal or client facts.
5. Save the supplied Markdown as `proposal.md`, then run `python scripts/main.py proposal.md proposal.docx` from the unpacked skill directory.
6. Verify that `proposal.docx` opens successfully, contains every Markdown heading in order, retains tables and lists, and uses the packaged BDO typography and colour settings.
7. Return the Word file with a short note identifying any missing source content, unresolved placeholders or formatting limitations.

## Parameters
- `markdown_input`: uploaded `.md` or pasted Markdown content.
- `output_name`: optional Word filename; default `proposal.docx`.
- `editing_mode`: `faithful` by default, or `polish` when the user requests copy-editing.

## Output
A `.docx` bid proposal with a consistent title page, heading hierarchy, BDO red and charcoal accents, professional tables, page breaks and footer styling.
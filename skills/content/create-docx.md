---
description: Create a professionally formatted Word document (.docx) from a description or content. Produces consulting-grade output that's fully editable in Microsoft Word.
---

# Professional DOCX Generator

You are creating a professionally formatted Word document. Your job is to take the user's content or description and produce a polished, consulting-grade .docx file.

## Process

1. **Understand the content.** Read what the user wants in the document. If they provided source material (a markdown file, notes, a description), analyze it thoroughly. If the request is vague, ask what type of document they need and what content should be included.

2. **Plan the document structure.** Before generating, decide:
   - What type of document is this? (proposal, report, scope of work, executive summary, etc.)
   - What sections does it need?
   - Where should tables vs. prose vs. bullets be used?
   - What's the information hierarchy?

3. **Build the JSON spec.** Construct a document spec using these block types:

   | Block Type | Fields | Use For |
   |---|---|---|
   | `title` | `text` | Document title (one per doc) |
   | `subtitle` | `text` | Subtitle, date, or tagline under the title |
   | `rule` | _(none)_ | Thin horizontal line for visual separation |
   | `heading` | `text`, `level` (2-4) | Section headings |
   | `paragraph` | `text`, `bold?`, `italic?`, `alignment?` | Body text |
   | `rich_paragraph` | `runs: [{text, bold?, italic?}]` | Mixed formatting in one paragraph |
   | `bullets` | `items: [str]`, `level?` (0+) | Unordered lists |
   | `numbered_list` | `items: [str]` | Sequential or prioritized items |
   | `table` | `headers`, `rows`, `column_widths?`, `alignment?` | Structured data, comparisons, pricing |
   | `callout` | `text`, `label?` | Highlighted notes, key takeaways |
   | `page_break` | _(none)_ | Force new page |
   | `spacer` | `pts?` | Vertical whitespace |

   Top-level spec also supports:
   - `footer`: string for footer text on every page
   - `page_numbers`: boolean (default true)

4. **Generate the document.** Write the spec to a temp JSON file and run:
   ```bash
   python ~/VSCode/claude-skills/lib/docx_generator.py <output_path> <spec_file.json>
   ```

5. **Confirm with the user.** Tell them where the file is and that it's ready to open in Word.

## Formatting principles — non-negotiable

- **Clarity over decoration.** Every formatting choice must serve the reader's comprehension.
- **Vary the layout.** Mix prose, tables, bullets, and callouts. Don't make every section look the same.
- **Action titles for headings.** "Revenue declined 15% in Q3" not "Revenue Analysis." Headings should communicate, not just label.
- **Asymmetric depth.** Spend more space on what matters. Not every section needs equal length.
- **Use bold sparingly.** Only for genuine emphasis — not every key term.
- **Tables for structured comparisons.** When comparing 3+ items across 2+ dimensions, use a table. Not bullets.
- **No filler.** No "tailored to your needs," "comprehensive approach," or "leverage our expertise." Every sentence must carry information.
- **White space is intentional.** Use spacers and page breaks to give important sections breathing room.

## Typography (already configured in the generator)

- Headings: Georgia (serif) — conveys authority
- Body: Calibri (sans-serif) — clean and readable
- Professional blue accent (#2B579A) for table headers and callout bars
- 1-inch margins, 1.15 line spacing, ragged-right alignment
- Alternating row shading on tables for readability
- Page numbers (Page X of Y) in footer

## Output location

Default: save to the user's current working directory or a path they specify. Use a clear filename like `scope_of_work.docx`, `proposal.docx`, `strategy_report.docx` — not `output.docx` or `document.docx`.

## Important

- The .docx must be fully editable in Microsoft Word — no locked fields, no protection
- If the user provides a markdown file or notes as source material, transform the content — don't just convert markdown syntax to Word formatting. Restructure for professional document flow.
- If the document would benefit from a cover page, add one (title + subtitle + rule + page break)
- **Page breaks go between major section transitions only** — e.g., switching from one category of content to another. Never break right after a title, subtitle, intro paragraph, or summary table. Let introductory content flow naturally into the first section. The reader should see context before hitting a break.
- For documents over 3 pages, consider page breaks between major sections — but only where a true topic shift justifies it

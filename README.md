# Match Document Styles

A Google Apps Script that cleans pasted text in Google Docs and matches it to your document’s named styles.

Paste from Grammarly, Claude, Notion, a .docx, or anywhere else — headings and body text will snap to your document’s styles in one click.

## What it does

Paste from Grammarly, Claude, Notion, a .docx, or any other source and run **Match document styles** — headings and body text snap to your document’s named styles instantly.

**Match document styles**
Matches all headings and body text to your document’s named styles. Cleans font, size, color, and paragraph style overrides from any paste source. Use this when you want a clean slate.

**Match document styles (keep formatting)**
Same as above, but preserves intentional bold, italic, and strikethrough on normal paragraphs. Use this when your pasted content has formatting you want to keep.

Both options work on a selection or the whole document, including inside tables.

Markdown headings and inline formatting (`**bold**`, `*italic*`, `~~strikethrough~~`) are also converted as part of the process — but this is a bonus, not the main event.

## Menu options

**Format tools → Match document styles**
Cleans everything — strips all inline formatting overrides and matches the document’s named styles.

**Format tools → Match document styles (keep formatting)**
Cleans styles but preserves intentional bold, italic, and strikethrough on normal paragraphs.

## How to install

This script needs to be added to each Google Doc you want to use it in.

Open your Google Doc
Go to **Extensions → Apps Script**
Delete any existing code
Paste the contents of `Code.gs` into the editor
Save with Cmd+S (Mac) or Ctrl+S (Windows)
Close the Apps Script tab and reload your Google Doc
A **Format tools** menu will appear in the menu bar

You'll be asked to authorize the script the first time you run it. This is normal — the script only reads and writes to the current document.

## Known limitations

Bold and italic on pasted headings are stripped (they come in as paste artifacts and can't be reliably distinguished from intentional formatting)
Lists, links, and code blocks are not converted
The script must be installed in each document separately

## Licence

MIT

https://github.com/user-attachments/assets/5fc18c34-2f0e-4398-90e9-a32d2d9759b3

function onOpen() {
  DocumentApp.getUi()
    .createMenu('Format tools')
    .addItem('Match document styles', 'matchDocumentStyles')
    .addItem('Match document styles (keep formatting)', 'matchDocumentStylesKeepFormatting')
    .addToUi();
}

function matchDocumentStyles() {
  runMatch(false);
}

function matchDocumentStylesKeepFormatting() {
  runMatch(true);
}

function runMatch(keepFormatting) {
  const doc = DocumentApp.getActiveDocument();
  const selection = doc.getSelection();
  const body = doc.getBody();

  let paragraphs = [];

  if (selection) {
    for (const rangeEl of selection.getRangeElements()) {
      paragraphs.push(...getParagraphsFromElement(rangeEl.getElement()));
    }
  } else {
    paragraphs.push(...getParagraphsFromElement(body));
  }

  paragraphs = [...new Set(paragraphs)];

  const { converted, cleanedHeadings, cleanedNormal, cleanedInline } = processParagraphs(paragraphs, keepFormatting);
  const scope = selection ? 'in selection' : 'in document';

  DocumentApp.getUi().alert(
    `Done — matched ${converted} markdown heading${converted !== 1 ? 's' : ''}, ${cleanedHeadings} heading${cleanedHeadings !== 1 ? 's' : ''}, ${cleanedNormal} normal paragraph${cleanedNormal !== 1 ? 's' : ''}, and ${cleanedInline} inline style${cleanedInline !== 1 ? 's' : ''} ${scope}.`
  );
}

function getParagraphsFromElement(element) {
  const paragraphs = [];
  const type = element.getType();

  if (type === DocumentApp.ElementType.PARAGRAPH) {
    paragraphs.push(element.asParagraph());
    return paragraphs;
  }

  let parent = element.getParent();
  while (parent) {
    if (parent.getType && parent.getType() === DocumentApp.ElementType.PARAGRAPH) {
      paragraphs.push(parent.asParagraph());
      return paragraphs;
    }
    parent = parent.getParent ? parent.getParent() : null;
  }

  if (element.getNumChildren) {
    for (let i = 0; i < element.getNumChildren(); i++) {
      paragraphs.push(...getParagraphsFromElement(element.getChild(i)));
    }
  }

  return paragraphs;
}

function processParagraphs(paragraphs, keepFormatting) {
  const headingTypes = [
    DocumentApp.ParagraphHeading.HEADING1,
    DocumentApp.ParagraphHeading.HEADING2,
    DocumentApp.ParagraphHeading.HEADING3,
    DocumentApp.ParagraphHeading.HEADING4,
    DocumentApp.ParagraphHeading.HEADING5,
    DocumentApp.ParagraphHeading.HEADING6,
  ];

  const markdownHeadingMap = {
    '######': DocumentApp.ParagraphHeading.HEADING6,
    '#####': DocumentApp.ParagraphHeading.HEADING5,
    '####': DocumentApp.ParagraphHeading.HEADING4,
    '###': DocumentApp.ParagraphHeading.HEADING3,
    '##': DocumentApp.ParagraphHeading.HEADING2,
    '#': DocumentApp.ParagraphHeading.HEADING1,
  };

  let converted = 0;
  let cleanedHeadings = 0;
  let cleanedNormal = 0;
  let cleanedInline = 0;

  for (const para of paragraphs) {
    let text = para.getText();

    // Step 1: convert markdown headings
    for (const [prefix, headingType] of Object.entries(markdownHeadingMap)) {
      if (text.startsWith(prefix) && !text.startsWith(prefix + '#')) {
        const newText = text.slice(prefix.length).trimStart();
        para.setText(newText);
        para.setHeading(headingType);
        converted++;
        text = newText;
        break;
      }
    }

    const isHeading = headingTypes.includes(para.getHeading());
    const paraLength = para.getText().length;
    if (paraLength === 0) continue;

    // Step 2: if keeping formatting on normal paragraphs, save it first
    let savedFormats = [];
    if (keepFormatting && !isHeading) {
      const textEl = para.editAsText();
      const indices = textEl.getTextAttributeIndices();
      for (let k = 0; k < indices.length; k++) {
        const start = indices[k];
        const end = k + 1 < indices.length ? indices[k + 1] - 1 : paraLength - 1;
        savedFormats.push({
          start,
          end,
          bold: textEl.isBold(start),
          italic: textEl.isItalic(start),
          strike: textEl.isStrikethrough(start),
        });
      }
    }

    // Step 3: clean inline style overrides
    for (let j = 0; j < para.getNumChildren(); j++) {
      const el = para.getChild(j);
      if (el.getType() !== DocumentApp.ElementType.TEXT) continue;
      const textEl = el.asText();
      const indices = textEl.getTextAttributeIndices();

      for (let k = 0; k < indices.length; k++) {
        const start = indices[k];
        const end = k + 1 < indices.length ? indices[k + 1] - 1 : textEl.getText().length - 1;

        textEl.setFontFamily(start, end, null);
        textEl.setFontSize(start, end, null);
        textEl.setForegroundColor(start, end, null);
        textEl.setBold(start, end, null);
        textEl.setItalic(start, end, null);
        textEl.setStrikethrough(start, end, false);
      }
    }

    // Step 4: reset paragraph style
    if (isHeading) {
      para.setHeading(para.getHeading());
      cleanedHeadings++;
    } else {
      para.setHeading(DocumentApp.ParagraphHeading.NORMAL);
      cleanedNormal++;
    }

    // Step 5: reapply saved formatting if keeping
    if (keepFormatting && !isHeading && savedFormats.length > 0) {
      const textEl = para.editAsText();
      for (const f of savedFormats) {
        if (f.bold) { textEl.setBold(f.start, f.end, true); cleanedInline++; }
        if (f.italic) { textEl.setItalic(f.start, f.end, true); cleanedInline++; }
        if (f.strike) { textEl.setStrikethrough(f.start, f.end, true); cleanedInline++; }
      }
    }

    // Step 6: convert inline markdown last so formatting survives
    const inlineCount = applyInlineMarkdown(para);
    cleanedInline += inlineCount;
  }

  return { converted, cleanedHeadings, cleanedNormal, cleanedInline };
}

function applyInlineMarkdown(para) {
  const patterns = [
    { regex: /\*\*\*(.*?)\*\*\*/g, bold: true, italic: true, strike: false },
    { regex: /\*\*(.*?)\*\*/g, bold: true, italic: false, strike: false },
    { regex: /\*(.*?)\*/g, bold: false, italic: true, strike: false },
    { regex: /~~(.*?)~~/g, bold: false, italic: false, strike: true },
  ];

  let count = 0;

  for (const { regex, bold, italic, strike } of patterns) {
    const matches = [];
    let match;
    const text = para.getText();
    regex.lastIndex = 0;

    while ((match = regex.exec(text)) !== null) {
      matches.push({
        start: match.index,
        end: match.index + match[0].length - 1,
        inner: match[1],
        markerLen: (match[0].length - match[1].length) / 2,
      });
    }

    matches.reverse();

    for (const m of matches) {
      const textEl = para.editAsText();
      textEl.deleteText(m.end - m.markerLen + 1, m.end);
      textEl.deleteText(m.start, m.start + m.markerLen - 1);

      const newEnd = m.start + m.inner.length - 1;
      if (bold) textEl.setBold(m.start, newEnd, true);
      if (italic) textEl.setItalic(m.start, newEnd, true);
      if (strike) textEl.setStrikethrough(m.start, newEnd, true);

      count++;
    }
  }

  return count;
}
const ZWSP = "\u200B";
const KHMER_RE = /[\u1780-\u17FF\u19E0-\u19FF]/;
const segmenter = new Intl.Segmenter("km", { granularity: "word" });

function isKhmerWord(seg) {
  return seg && seg.isWordLike && KHMER_RE.test(seg.segment);
}

/** ដាក់ ZWSP រវាងពាក្យខ្មែរ (idempotent: លុប ZWSP ចាស់ មុនដាក់ថ្មី) */
function fixKhmerText(text) {
  const clean = text.replace(/\u200B/g, "");
  if (!KHMER_RE.test(clean)) return clean;
  const segs = [...segmenter.segment(clean)];
  let out = "";

  for (let i = 0; i < segs.length; i++) {
    const prev = segs[i - 1];
    const cur = segs[i];
    const next = segs[i + 1];

    if (!cur.isWordLike && cur.segment.trim() === "" &&
        isKhmerWord(prev) && isKhmerWord(next)) {
      out += ZWSP;
      continue;
    }

    if (isKhmerWord(cur) && isKhmerWord(prev)) {
      out += ZWSP;
    }

    out += cur.segment;
  }
  return out;
}

function removeZWSP(text) {
  return text.replace(/\u200B/g, "");
}

/**
 * ទាញយកកថាខណ្ឌតាម scope
 * scope = "selection" → កថាខណ្ឌដែលជ្រើស (បើគ្មានជ្រើស ទៅ document)
 * scope = "document"  → ឯកសារទាំងមូល
 * onlyJustified = true → យកតែកថាខណ្ឌដែលកំណត់ជា Justify
 */
async function getParagraphs(context, scope, onlyJustified) {
  let paras;

  if (scope === "selection") {
    paras = context.document.getSelection().paragraphs;
    paras.load("items/text,items/alignment");
    await context.sync();
    if (paras.items.length === 0) scope = "document";
  }

  if (scope === "document") {
    paras = context.document.body.paragraphs;
    paras.load("items/text,items/alignment");
    await context.sync();
  }

  return paras.items.filter(p => !onlyJustified || p.alignment === "Justified");
}

/** អនុវត្ត transform លើកថាខណ្ឌ ជាបាច់ៗ (200) ត្រឡប់ចំនួនកថាខណ្ឌដែលបានផ្លាស់ប្តូរ */
async function runTransform(transform, scope = "document", onlyJustified = false) {
  const BATCH = 200;

  return Word.run(async (context) => {
    const targets = await getParagraphs(context, scope, onlyJustified);
    let changed = 0;

    for (let start = 0; start < targets.length; start += BATCH) {
      const end = Math.min(start + BATCH, targets.length);
      for (let i = start; i < end; i++) {
        const p = targets[i];
        const newText = transform(p.text);
        if (newText !== p.text) {
          p.insertText(newText, "Replace");
          changed++;
        }
      }
      await context.sync();
    }
    return changed;
  });
}

/** ផ្លាស់ប្តូរ Font លើកថាខណ្ឌដែលមានអក្សរខ្មែរ */
async function applyKhmerFont(fontName, scope = "document", onlyJustified = false) {
  const BATCH = 200;

  return Word.run(async (context) => {
    const targets = await getParagraphs(context, scope, onlyJustified);
    let changed = 0;

    for (let start = 0; start < targets.length; start += BATCH) {
      const end = Math.min(start + BATCH, targets.length);
      for (let i = start; i < end; i++) {
        const p = targets[i];
        if (KHMER_RE.test(p.text)) {
          p.font.name = fontName;
          changed++;
        }
      }
      await context.sync();
    }
    return changed;
  });
}

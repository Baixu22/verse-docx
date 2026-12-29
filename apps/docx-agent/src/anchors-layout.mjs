export function normalizeText(text) {
  return String(text ?? '')
    .replace(/[\r\n\u0007\u000b]+/gu, ' ')
    .replace(/[\u00a0\u3000]+/gu, ' ')
    .replace(/\s+/gu, ' ')
    .trim();
}

export function isDrawingPlaceholder(text) {
  const value = String(text ?? '').replace(/[\s\u0000\u0001\u0007\u000b\uFFFC]/gu, '');
  return value.length === 0 || /^[/\\]$/u.test(value);
}

/**
 * Parse a caption label without assuming a chapter numbering scheme.
 * Compound labels such as 3-1 and 2.4 remain available as numberText.
 */
export function parseCaptionText(text) {
  const value = normalizeText(text);
  const match = /^(图|表|Figure|Table|Fig\.?|Tab\.?)\s*((?:[A-Z]\s*[-.]\s*)?[0-9]+(?:\s*[-.]\s*[0-9]+)*)(?:\s|[：:.)）]|$)/iu.exec(value);
  if (!match) return;
  const prefix = match[1].replace(/\.$/u, '');
  const numberText = match[2].replace(/\s+/gu, '');
  return {
    prefix,
    numberText,
    number: /^\d+$/u.test(numberText) ? Number(numberText) : undefined,
    kind: /^(?:图|Figure|Fig)$/iu.test(prefix) ? 'figure' : 'table',
  };
}

export function attachAnchors(manifest, mapped) {
  const byParagraph = new Map(mapped.map((item) => [item.paragraphIndex, item]));
  const captions = [];
  for (const item of mapped) {
    const parsed = parseCaptionText(item.text);
    if (!parsed) continue;
    captions.push({
      ...parsed,
      text: item.text,
      nodeId: item.nodeId,
      paragraphIndex: item.paragraphIndex,
      page: item.page,
      leftPt: item.leftPt,
      topPt: item.topPt,
      imageCandidates: [],
    });
  }
  const images = manifest.images ?? [];
  const choices = new Map();
  for (const image of images) {
    const anchor = byParagraph.get(image.paragraphIndex);
    if (anchor) image.anchorNodeId = anchor.nodeId;
    image.anchorParagraphIndex = image.paragraphIndex;
    image.anchorPage = image.page;
    const adjacent = captions.filter((c) => c.kind === 'figure' &&
      Math.abs(c.paragraphIndex - image.paragraphIndex) === 1);
    choices.set(image, adjacent);
    image.captionMatch = adjacent.length ? 'ambiguous' : 'unmapped';
  }
  // Resolve forced pairs first. A single caption cannot serve two pictures.
  while (choices.size) {
    const singletons = [...choices].filter(([, options]) => options.length === 1);
    const forced = singletons.filter(([, [c]]) => singletons.filter(([, [other]]) => c === other).length === 1);
    if (!forced.length) break;
    for (const [image, [caption]] of forced) {
      choices.delete(image);
      image.captionNodeId = caption.nodeId;
      image.captionText = caption.text;
      image.captionPage = caption.page;
      image.captionDistance = caption.paragraphIndex - image.paragraphIndex;
      image.captionMatch = 'unique';
      image.samePage = Number.isInteger(image.page) && Number.isInteger(caption.page) ? image.page === caption.page : undefined;
      if (image.samePage && image.kind === 'inline' && Number.isFinite(image.topPt) &&
          Number.isFinite(caption.topPt) && Number.isFinite(image.heightPt) && image.heightPt > 0)
        image.captionBelow = caption.topPt >= image.topPt + image.heightPt - 1;
      caption.imageCandidates.push(image.index);
      for (const [other, options] of choices) choices.set(other, options.filter((candidate) => candidate !== caption));
    }
  }
  return captions;
}

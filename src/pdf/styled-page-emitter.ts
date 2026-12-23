// Emit phase: LaidOutDocument → PDF objects (ISO 32000).
//
// The counterpart of layoutStyledDocument (the seam of ir-design §7 /
// oop-design §4.1). Input is the laid-out document plus the output-side
// EmitOptions only — fonts and images embed first (the object order the
// pre-split renderer produced), then pages replay their PageItems, then the
// catalog assembles OutputIntent/XMP/struct-tree/attachments as required.

import { unzlibSync } from 'fflate';
import type { BorderStyle, DocumentInfo, ImageCrop } from '@/core/document-model';
import type { ResourceId } from '@/core/ir';
import type { EmbeddedFont } from '@/pdf/cid-font';
import type { PdfDict, PdfRef, PdfValue } from '@/pdf/objects';
import type {
  BorderItem,
  FillItem,
  FontResource,
  ImageItem,
  ImageResource,
  ImageToken,
  LaidOutDocument,
  LaidOutPage,
  Line,
  MathToken,
  PageItem,
  ShapeItem,
  TextLineItem,
  TextToken,
} from '@/layout/page-doc';
import type {
  LaidOutPdfDocument,
  OutlineMark,
  PdfAProfile,
  SectionRenderCtx,
  StyledRenderOptions,
} from '@/layout/styled-layout';
import type { PathBox, VectorShape } from '@/core/vector';
import type { TextSweep } from '@/layout/text-sweep';
import type { BuildOptions, PdfDocument } from '@/pdf/writer';
import type { PdfEncryptOptions } from '@/pdf/encryption';
import type { PlacedScreen } from '@/pdf/dot-screen';
import { pt } from '@/core/ir';
import { preparePdfEncryption } from '@/pdf/encryption';
import {
  clipBounds,
  metafileItems,
  pageItemBounds,
  pageLayers,
  paintPlan,
  tokenStretch,
} from '@/layout/page-doc';
import { formCheckBoxShapes } from '@/layout/form-check-box';
import { A4_HEIGHT, A4_WIDTH } from '@/layout/styled-layout';
import {
  BORDER_DASHES,
  computeJustifyExtra,
  italicShear,
  lineReorders,
  lineVisualOrder,
  ruleDashPhase,
  settableInOneMatrix,
  washVeil,
} from '@/layout/line-paint';
import { textSweeps } from '@/layout/text-sweep';
import { emitClipPath, emitVectorShape } from '@/pdf/vector-graphics';
import { buildGradientAlphaMask, buildGradientPattern } from '@/pdf/shading';
import { reverseByCodePoint } from '@/core/bidi';
import { mirroredCharacter } from '@/core/bidi/char-types';
import { gradientBoxOf } from '@/core/drawingml/gradient-axis';
import { warpDrop, warpGlyphRun, warpLetters } from '@/core/drawingml/text-warp';
import { iriToUri, sanitizeHref } from '@/core/links';
import { languageTag } from '@/core/language-tag';
import { embedTtfFont } from '@/pdf/cid-font';
import { embedAssociatedFile } from '@/pdf/embedded-file';
import { buildSrgbIccProfile } from '@/pdf/icc-profile';
import { addImage } from '@/pdf/image-xobject';
import { blendHex } from '@/core/drawingml/flat-fill';
import { DotScreens } from '@/pdf/dot-screen';
import { ShadowDrawings } from '@/pdf/shadow-drawing';
import { pictureShadow } from '@/core/drawingml/shape-render';
import { flattenTransparency } from '@/pdf/flat-transparency';
import { gradientField } from '@/pdf/page-ground';
import { dict, name, ref, stream, textString, unicodeString } from '@/pdf/objects';
import { addSignaturePlaceholder } from '@/pdf/signature';
import { buildXmpPacket } from '@/pdf/xmp';
import { createFigure } from '@/pdf/struct-tree';
import { washPictures } from '@/pdf/washed-pictures';
import { runBackgroundHex } from '@/core/style-cascade';
import {
  isHeavyUnderline,
  isWavyUnderline,
  ruleAlphas,
  underlineDash,
  underlineWaveHalves,
  wordPlainUnderline,
  wordUnderlineDash,
} from '@/core/underline-pattern';

const encoder = new TextEncoder();

/**
 * The veil operators for a washed picture, to follow its own `/Im Do`: the
 * placement matrix maps the unit square onto the picture as drawn, so the wash
 * covers exactly it — cropped, rotated and flipped along with it.
 */
function washItems(
  wash: { readonly gain: number; readonly black: number } | undefined,
  alphaStateNames: ReadonlyMap<number, string> | undefined,
): Array<string> {
  const veil = washVeil(wash);
  if (!veil) return [];
  const g = formatNumber(veil.grey);
  const state =
    veil.alpha < 1 ? alphaStateNames?.get(Math.round(veil.alpha * 1000) / 1000) : undefined;
  return [...(state === undefined ? [] : [`/${state} gs`]), `${g} ${g} ${g} rg`, '0 0 1 1 re', 'f'];
}

// The emit phase sees only the laid-out document plus these output-side
// options — never the layout options (oop-design §4.1: the seam must not leak).
type EmitOptions = Pick<
  StyledRenderOptions,
  'attachments' | 'info' | 'language' | 'losses' | 'outline' | 'pdfUA' | 'signaturePlaceholder'
>;

/**
 * The emit phase: turn a laid-out document into PDF objects (ISO 32000) and
 * serialize it. The counterpart of `layoutStyledDocument` (the seam of
 * ir-design §7 / oop-design §4.1); it sees only the laid-out document plus the
 * output-side options, never the layout options. Fonts and images embed first
 * (the object order the pre-split renderer produced), pages replay their
 * `PageItem`s, then the catalog assembles the OutputIntent / XMP / struct-tree /
 * attachments as required.
 *
 * @returns The serialized PDF bytes.
 */
export function emitStyledPdf(
  laid: LaidOutPdfDocument,
  options: EmitOptions,
  doc: PdfDocument,
): Uint8Array {
  const a = assembleStyledPdf(laid, options, doc);
  return doc.build(a.catalogRef, a.infoRef, a.buildOptions);
}

/**
 * The encrypted build (ISO 32000 §7.6): assemble as usual, encrypt every
 * collected object with the derived file key, then add the (plaintext)
 * `/Encrypt` dictionary and emit with a file `/ID`. Asynchronous because
 * WebCrypto is.
 *
 * @param encrypt The encryption parameters (handler revision, permissions,
 *                passwords) used to prepare the file key and `/Encrypt` dict.
 * @returns The serialized, encrypted PDF bytes.
 */
export async function emitStyledPdfEncrypted(
  laid: LaidOutPdfDocument,
  options: EmitOptions,
  doc: PdfDocument,
  encrypt: PdfEncryptOptions,
): Promise<Uint8Array> {
  const a = assembleStyledPdf(laid, options, doc);
  const prepared = await preparePdfEncryption(encrypt);
  await doc.encryptAll(prepared.fileKey);
  const encryptRef = doc.add(prepared.encryptDict);
  return doc.build(a.catalogRef, a.infoRef, {
    ...a.buildOptions,
    id: true,
    encrypt: encryptRef,
  });
}

function assembleStyledPdf(
  laidOut: LaidOutPdfDocument,
  options: EmitOptions,
  doc: PdfDocument,
): { catalogRef: PdfRef; infoRef: PdfRef | undefined; buildOptions: BuildOptions } {
  const isPdfA1 = laidOut.pdf.pdfaProfile?.part === 1;
  // PDF/A (ISO 19005-2 §6.2.4.4) wants each ink of such a space described.
  const laid = isPdfA1
    ? flattenTransparency(washPictures(laidOut, options.losses, true, true), options.losses)
    : washPictures(laidOut, options.losses, laidOut.pdf.pdfaProfile !== undefined);
  const { pages: renderedPages } = laid;
  // The PDF-only companion (oop-design A13): logical structure, fallback page
  // geometry, PDF/A apparatus. The PageDoc proper stays writer-neutral.
  const { structBuilder, sectionCtxs, pdfaProfile, tagged } = laid.pdf;
  // CM2b — native /Text (sticky-note) annotations for comments, only for
  // interactive output: archival (PDF/A) and tagged output forbid / would need
  // extra conformance for them, and already carry the content via the marker.
  const commentNotes = !pdfaProfile && !structBuilder ? laid.pdf.commentNotes : undefined;
  // PDF/UA-1 (Matterhorn 06-003/07-001): the document MUST carry a title and
  // viewers must display it — synthesize one when the source has none.
  const docInfo =
    options.pdfUA && !options.info?.title
      ? { ...options.info, title: 'Untitled document' }
      : options.info;

  // Create the font/image PDF objects first — the same object order the
  // pre-split renderer produced (fonts, then images, then pages).
  const embeddedFonts = embedFontResources(doc, laid, pdfaProfile, options.pdfUA === true);
  const ownCodes = new Map<string, OwnCodes>();
  for (const [variant, res] of laid.fontResources) {
    const font = embeddedFonts.get(variant);
    if (font)
      ownCodes.set(res.resourceName, { mirrored: font.mirrorCids, missing: font.missingCid });
  }
  const embeddedImages = embedImageResources(doc, laid);

  const pagesDict: PdfDict = dict({ Type: name('Pages'), Count: 0, Kids: [] });
  const pagesRef = doc.add(pagesDict);
  // First page's dict object, kept mutable so a signature widget can be added to
  // its /Annots after the catalog is assembled (merging with link annotations
  // when the first page carries both).
  let firstPageDict: PdfDict | undefined;
  let firstPageAnnots: Array<PdfValue> | undefined;
  // Scalar /StructParent keys for link annotations sit above the page indices
  // (pages use 0..N-1 as their /StructParents keys).
  let annotParentCount = 0;
  const fontResourceDict = buildFontResourceDict(laid.fontResources, embeddedFonts);
  const xobjectResourceDict = buildXObjectResourceDict(laid.imageResources, embeddedImages);
  // A duotone's soft mask draws the picture inside its own form, so it needs
  // the XObject by the name the page knows it under.
  const imageRefByName = new Map<string, PdfRef>();
  for (const [resourceId, res] of laid.imageResources) {
    const r = embeddedImages.get(resourceId);
    if (r) imageRefByName.set(res.resourceName, r);
  }
  // EP16b — gradient-fill shapes become shading patterns, in PDF/A too: their
  // DeviceRGB is the OutputIntent's (ISO 19005-1 §6.2.3.3). The map is keyed by
  // VectorShape identity, which the per-page paintPlan preserves.
  const gradientNames = new Map<VectorShape, string>();
  const gradientMaskNames = new Map<VectorShape, string>();
  const patternEntries: Record<string, PdfValue> = {};
  const extGStateEntries: Record<string, PdfValue> = {};
  for (const page of renderedPages) {
    const ph = page.height;
    const plan = paintPlan(page.commands);
    const shapesNeedingPatterns = [
      ...plan.shapes,
      ...[...plan.behind, ...plan.pictures.flat(), ...plan.ordered.flat()].filter(
        (i) => i.type === 'shape',
      ),
    ];
    for (const item of shapesNeedingPatterns) {
      const gradient = item.shape.fillGradient;
      // One that lets something through is painted as dots in PDF/A-1.
      if (!gradient || (isPdfA1 && isSeeThrough(item.shape))) continue;
      const bbox = gradientBoxOf(item.shape);
      if (!bbox) continue;
      // The emitted CTM is the stored top-left transform conjugated with the
      // page flip (the same matrix emitVectorShape builds); the pattern
      // /Matrix must match it so the shading maps onto the painted path.
      const t = item.shape.transform;
      const ctm = [t[0], -t[1], t[2], -t[3], t[4], ph - t[5]] as const;
      const nm = `Sh${gradientNames.size}`;
      patternEntries[nm] = ref(buildGradientPattern(doc, gradient, bbox, ctm, t).id);
      gradientNames.set(item.shape, nm);
      // §11.6.5.2 — a gradient whose stops fade out is painted through a
      // luminosity mask of the same sweep (see buildGradientAlphaMask).
      const mask = buildGradientAlphaMask(doc, gradient, bbox, ctm, t);
      if (mask) {
        const gs = `GSm${gradientMaskNames.size}`;
        gradientMaskNames.set(item.shape, gs);
        extGStateEntries[gs] = dict({
          SMask: dict({ S: name('Luminosity'), G: ref(mask.id), BC: [0] }),
        });
      }
    }
  }
  // §20.1.8.23 `a:duotone` — the picture is not painted at all: it becomes a
  // LUMINOSITY soft mask (ISO 32000-1 §11.6.5.2) through which the light colour
  // is laid over the dark one, which is exactly the two-tone map the spec
  // states — shadow where the picture is black, highlight where it is white.
  // That needs no pixels, which matters: every duotone in the corpus is a JPEG,
  // and recolouring one would mean decoding it.
  const duotoneStates = new Map<string, string>();
  const wantDuotone = (item: ImageItem, pageHeight: number): string | undefined => {
    if (!item.duotone || item.imageResourceName === '') return undefined;
    // The mask form draws the picture where the page does, so a picture drawn
    // twice in two places needs two of them.
    const key = duotoneKey(item);
    const known = duotoneStates.get(key);
    if (known !== undefined) return known;
    // The mask form draws the picture alone, and its luminosity is the picture's.
    // The group blends in RGB: Apple's PDF engine paints no picture in a grey one.
    const imageRef = imageRefByName.get(item.imageResourceName);
    if (!imageRef) return undefined;
    const form = doc.add(
      stream(
        {
          Type: name('XObject'),
          Subtype: name('Form'),
          BBox: turnedBox(item, pageHeight),
          Group: dict({ S: name('Transparency'), CS: name('DeviceRGB') }),
          Resources: dict({ XObject: dict({ [item.imageResourceName]: ref(imageRef.id) }) }),
        },
        encoder.encode(
          [
            'q',
            ...placeImageItem(item, pageHeight - item.y - item.height),
            `/${item.imageResourceName} Do`,
            'Q',
          ].join(' '),
        ),
      ),
    );
    const nm = `GSd${duotoneStates.size}`;
    duotoneStates.set(key, nm);
    extGStateEntries[nm] = dict({
      SMask: dict({ S: name('Luminosity'), G: ref(form.id), BC: [0] }),
    });
    return nm;
  };

  // What lets something through is drawn in a constant alpha, an /ExtGState of
  // its own (ISO 32000-1 §11.6.4.4), one for each alpha there is.
  const alphaStateNames = new Map<number, string>();
  const textAlphaNames = new Map<number, string>();
  const wantAlpha = (alpha: number | undefined): void => {
    // PDF/A-1 has no opacity: what is left see-through there is drawn as dots.
    if (alpha === undefined || alpha >= 1 || isPdfA1) return;
    const key = Math.round(alpha * 1000) / 1000;
    if (alphaStateNames.has(key)) return;
    const nm = `GSa${alphaStateNames.size}`;
    alphaStateNames.set(key, nm);
    extGStateEntries[nm] = dict({ ca: key, CA: key });
  };
  // Letters that let the page through do so in their fill alone: the line round
  // them has an opacity of its own. Solid ones beside them need a state too.
  const wantTextAlpha = (item: TextLineItem): void => {
    for (const alpha of textAlphas(item)) {
      for (const key of [Math.round(alpha * 1000) / 1000, 1]) {
        if (textAlphaNames.has(key)) continue;
        const nm = `GSt${textAlphaNames.size}`;
        textAlphaNames.set(key, nm);
        extGStateEntries[nm] = dict({ ca: key });
      }
    }
    // The lines under and through them are strokes as well as fills.
    for (const tok of item.line.tokens) {
      if (!isDecorated(tok)) continue;
      const { under, through } = ruleAlphas(tok.resolvedRun);
      wantAlpha(under);
      wantAlpha(through);
    }
  };
  for (const page of renderedPages) {
    const plan = paintPlan(page.commands);
    for (const item of plan.shapes) {
      wantAlpha(item.shape.fillAlpha);
      wantAlpha(item.shape.stroke?.alpha);
    }
    for (const img of plan.images) {
      wantAlpha(washVeil(img.wash)?.alpha);
      wantAlpha(img.alpha);
      wantDuotone(img, page.height);
    }
    // The runs that paint in their own order carry the same needs.
    for (const item of [...plan.behind, ...plan.pictures.flat(), ...plan.ordered.flat()]) {
      if (item.type === 'image') {
        wantAlpha(washVeil(item.wash)?.alpha);
        wantAlpha(item.alpha);
        wantDuotone(item, page.height);
      }
      if (item.type === 'shape') {
        wantAlpha(item.shape.fillAlpha);
        wantAlpha(item.shape.stroke?.alpha);
      }
      if (item.type === 'line') wantTextAlpha(item);
    }
    for (const line of plan.lines) {
      wantTextAlpha(line);
      for (const tok of line.line.tokens) {
        if (tok.kind !== 'image') continue;
        wantAlpha(washVeil(tok.wash)?.alpha);
        wantAlpha(tok.alpha);
      }
    }
  }
  const resourcesDict = dict({
    Font: fontResourceDict,
    ...(xobjectResourceDict ? { XObject: xobjectResourceDict } : {}),
    ...(Object.keys(patternEntries).length > 0 ? { Pattern: dict(patternEntries) } : {}),
    ...(Object.keys(extGStateEntries).length > 0 ? { ExtGState: dict(extGStateEntries) } : {}),
  });

  const pageXObjects = xobjectResourceDict ?? new Map<string, PdfValue>();
  const register = (resourceName: string, xobject: PdfRef): void => {
    pageXObjects.set(resourceName, ref(xobject.id));
    resourcesDict.set('XObject', pageXObjects);
  };
  // §20.1.8.33 — a sweep of colours under letters is a shading pattern as a
  // shape's is, one for each line, registered as the line is drawn.
  const sweepPattern = ({ gradient, box, placed }: TextSweep, pageHeight: number): string => {
    const [a, b, c, d, x, y] = placed;
    const ctm = [a, -b, c, -d, x, pageHeight - y] as const;
    const nm = `Sh${Object.keys(patternEntries).length}`;
    patternEntries[nm] = ref(buildGradientPattern(doc, gradient, box, ctm, placed).id);
    resourcesDict.set('Pattern', dict(patternEntries));
    return nm;
  };
  const screens = isPdfA1 ? new DotScreens(doc, register) : undefined;
  const shadows = new ShadowDrawings({
    doc,
    register,
    alphaState: (alpha) => {
      wantAlpha(alpha);
      resourcesDict.set('ExtGState', dict(extGStateEntries));
      return alphaStateNames.get(Math.round(alpha * 1000) / 1000)!;
    },
    maskOf: (resourceName) => {
      // The pictures as they were laid out: a wash may have replaced one.
      const prepared = [...laidOut.imageResources.values()].find(
        (res) => res.resourceName === resourceName,
      )?.prepared;
      if (!prepared?.smaskData) return undefined;
      const { widthPx, heightPx, smaskData } = prepared;
      return { widthPx, heightPx, alpha: unzlibSync(smaskData) };
    },
    smooth: pdfaProfile === undefined,
    ...(screens ? { screens } : {}),
  });

  // PDF/A: build the sRGB ICC stream once — reused by the catalog OutputIntent
  // and, for PDF/A-2/3, the page transparency-group blend colour space.
  let pdfaIccRef: PdfRef | undefined;
  let transparencyGroup: PdfDict | undefined;
  if (pdfaProfile) {
    pdfaIccRef = doc.add(stream({ N: 3, Alternate: name('DeviceRGB') }, buildSrgbIccProfile()));
    if (pdfaProfile.part >= 2) {
      // PDF/A-2/3 §6.2.4.3 — a page that uses transparency (here, a soft-masked
      // image) must carry a transparency group with a device-independent blend
      // colour space; reuse the OutputIntent's ICCBased sRGB.
      transparencyGroup = dict({
        S: name('Transparency'),
        CS: [name('ICCBased'), ref(pdfaIccRef.id)],
      });
    }
  }

  const pageRefs: Array<PdfRef> = [];
  // Internal-link targets actually referenced by some annotation — only these
  // get a /Names /Dests entry (unreferenced bookmarks would be dead weight).
  const referencedAnchors = new Set<string>();
  renderedPages.forEach((page, pageIndex) => {
    let pageTagging: PageTagging | undefined;
    if (structBuilder) {
      const builder = structBuilder;
      pageTagging = {
        next: 0,
        assigned: false,
        record: (structId, mcid) => builder.addMcref(structId, pageIndex, mcid),
        tagFor: (structId) => builder.node(structId).type,
        pictureIn: (structId, altText) =>
          createFigure(builder, altText, 'Image', builder.node(structId)),
      };
    }
    const { content: contentBytes, links } = emitPageLayers(
      page,
      pageTagging,
      gradientNames,
      alphaStateNames,
      textAlphaNames,
      wantDuotone,
      gradientMaskNames,
      ownCodes,
      screens,
      shadows,
      sweepPattern,
    );
    const contentsRef = doc.add(stream({}, contentBytes));
    const pageEntries: Record<string, PdfValue> = {
      Type: name('Page'),
      Parent: ref(pagesRef.id),
      MediaBox: [0, 0, page.width, page.height],
      Resources: resourcesDict,
      Contents: ref(contentsRef.id),
    };
    if (links.length > 0) {
      // ISO 32000-1 §12.5.6.5 Link annotation + §12.6.4.7 URI action. The
      // schemes were allowlisted at collection time (core/links). /F 4 sets
      // the Print flag (PDF/A §6.3.3 requires it on every annotation). In
      // tagged mode each annotation hangs off a Link StructElem under the
      // owning line's node via OBJR + a scalar /StructParent entry
      // (§14.7.4.4, Matterhorn 28-011); an artifact line's link (header/
      // footer) gets no annotation — there is no structure to attach it to.
      const annots: Array<PdfValue> = [];
      for (const l of links) {
        if (structBuilder && l.structId === undefined) continue;
        const entries: Record<string, PdfValue> = {
          Type: name('Annot'),
          Subtype: name('Link'),
          Rect: [l.rect[0], l.rect[1], l.rect[2], l.rect[3]],
          Border: [0, 0, 0],
          F: 4,
          // §12.6.4: URI action for external targets; a GoTo with a string
          // destination (resolved via /Names /Dests) for internal ones.
          // §12.6.4.7 wants the URI in 7-bit ASCII: a viewer reads the string's
          // bytes as single characters, so raw UTF-8 sent PDFKit to
          // "/wiki/%C3%92%C2%9A…" for "/wiki/Қазақ" — map the IRI first.
          A:
            l.href !== undefined
              ? dict({ S: name('URI'), URI: iriToUri(l.href) })
              : dict({ S: name('GoTo'), D: l.anchor ?? '' }),
          // ISO 14289-1 §7.18.5 — alternate description: the link's visible
          // text, falling back to its target. /Contents is a text string
          // (ISO 32000-1 Table 164): written as a bare JS string it went out as
          // UTF-8 bytes, and macOS PDFKit read "Қазақ тілі 中文" back as
          // "ÒıÐ°Ð·Ð°Òł Ñ‡ÑŒÐ»ÑŒ ä¸ æŒ⁄" (PDFDocEncoding, as §7.9.2.2 says to).
          Contents: textString(l.text !== '' ? l.text : (l.href ?? l.anchor ?? '')),
        };
        if (l.anchor !== undefined) referencedAnchors.add(l.anchor);
        if (structBuilder && l.structId !== undefined) {
          entries['StructParent'] = renderedPages.length + annotParentCount;
        }
        const annotRef = doc.add(dict(entries));
        if (structBuilder && l.structId !== undefined) {
          const linkNode = structBuilder.create('Link', structBuilder.node(l.structId));
          linkNode.objrs.push({ annotRef, pageIndex });
          structBuilder.addAnnotParent(renderedPages.length + annotParentCount, linkNode.id);
          annotParentCount++;
        }
        annots.push(ref(annotRef.id));
        // CM2b — a native /Text sticky note at the comment marker, carrying the
        // comment's author and text for an interactive pop-up (ISO 32000-1
        // §12.5.6.4). Gated to non-PDF/A, non-tagged output via `commentNotes`.
        // The body (/Contents) and the author (/T, Table 170) are text strings
        // like the link's, so a Cyrillic reviewer's name reaches the pop-up as
        // written, not as PDFKit's "ÓŸÐ»Ð¸Ñ‘ Ð¡ÓŽÑ•Ñ†ÐµÐ½Ð¾Ð²Ð°" for "Әлия Сәрсенова".
        const note = l.anchor !== undefined ? commentNotes?.get(l.anchor) : undefined;
        if (note) {
          const textAnnot = doc.add(
            dict({
              Type: name('Annot'),
              Subtype: name('Text'),
              Name: name('Comment'),
              Rect: [l.rect[0], l.rect[1], l.rect[2], l.rect[3]],
              F: 28, // Print + NoZoom + NoRotate — a fixed-size note icon
              Contents: textString(note.contents),
              ...(note.author !== undefined ? { T: textString(note.author) } : {}),
            }),
          );
          annots.push(ref(textAnnot.id));
        }
      }
      if (annots.length > 0) {
        pageEntries['Annots'] = annots;
        if (pageIndex === 0) firstPageAnnots = annots;
      }
    }
    if (transparencyGroup) pageEntries['Group'] = transparencyGroup;
    if (pageTagging?.assigned) {
      // §14.7.4.4 — this page's key into /ParentTree; §14.8.4.2 — structure tab
      // order so AT navigates in logical, not geometric, order.
      pageEntries['StructParents'] = pageIndex;
      pageEntries['Tabs'] = name('S');
    }
    const pageDictObj = dict(pageEntries);
    if (firstPageDict === undefined) firstPageDict = pageDictObj;
    pageRefs.push(doc.add(pageDictObj));
  });

  if (pageRefs.length === 0) {
    // Always emit at least one page (fallback geometry: first section's dims
    // or A4 if no sections at all).
    const fallback = sectionCtxs[0] ?? defaultPageCtx();
    const contentsRef = doc.add(stream({}, new Uint8Array(0)));
    const fallbackDict = dict({
      Type: name('Page'),
      Parent: ref(pagesRef.id),
      MediaBox: [0, 0, fallback.pageWidth, fallback.pageHeight],
      Resources: resourcesDict,
      Contents: ref(contentsRef.id),
      ...(transparencyGroup ? { Group: transparencyGroup } : {}),
    });
    firstPageDict = fallbackDict;
    pageRefs.push(doc.add(fallbackDict));
  }

  pagesDict.set('Count', pageRefs.length);
  pagesDict.set('Kids', pageRefs);

  const namesTreeEntries: Record<string, PdfValue> = {};
  const catalogEntries: Record<string, PdfValue> = {
    Type: name('Catalog'),
    Pages: ref(pagesRef.id),
  };
  if (pdfaProfile) {
    // OutputIntent with the embedded sRGB ICC profile (PDF/A §6.2.2). The same
    // ICC stream (pdfaIccRef, built above) backs any page transparency group.
    const outputIntentRef = doc.add(
      dict({
        Type: name('OutputIntent'),
        S: name('GTS_PDFA1'),
        OutputConditionIdentifier: 'sRGB',
        Info: 'sRGB IEC61966-2.1',
        DestOutputProfile: ref(pdfaIccRef!.id),
      }),
    );
    catalogEntries['OutputIntents'] = [ref(outputIntentRef.id)];
  }
  if (pdfaProfile || options.pdfUA) {
    // Document-level XMP metadata carrying the PDF/A (§6.7) and/or PDF/UA
    // (ISO 14289-1 §5) identifiers.
    const xmpRef = doc.add(
      stream(
        { Type: name('Metadata'), Subtype: name('XML') },
        buildXmpPacket(xmpFromInfo(docInfo, pdfaProfile, options.pdfUA === true)),
      ),
    );
    catalogEntries['Metadata'] = ref(xmpRef.id);
  }
  if (tagged && structBuilder) {
    // Logical structure (§14.8): emit the tree now that every page ref exists,
    // then point the catalog at it and mark the document as tagged.
    const structRootRef = structBuilder.emit(doc, pageRefs, isPdfA1 ? { maxArray: 8191 } : {});
    catalogEntries['MarkInfo'] = dict({ Marked: true });
    catalogEntries['StructTreeRoot'] = ref(structRootRef.id);
    // §14.9.2 — document natural language (from the docx default, else en-US).
    catalogEntries['Lang'] = languageTag(options.language) ?? 'en-US';
    // DisplayDocTitle — AT should announce the document title, not the file name
    // (Matterhorn 06-003 / PDF/UA). Only meaningful when a title is present.
    if (docInfo?.title) {
      catalogEntries['ViewerPreferences'] = dict({ DisplayDocTitle: true });
    }
  }
  // Associated files (§7.11 / PDF/A-3 §6.8) — allowed for plain PDF and PDF/A-3
  // only; PDF/A-1/2 forbid arbitrary embedded files, so skip them there.
  if (options.attachments?.length && (!pdfaProfile || pdfaProfile.part === 3)) {
    const embedded = options.attachments.map((file) => ({
      file,
      ref: embedAssociatedFile(doc, file),
    }));
    catalogEntries['AF'] = embedded.map((e) => ref(e.ref.id));
    // /Names /EmbeddedFiles name tree, keyed by file name (sorted → deterministic).
    const sorted = [...embedded].sort((a, b) =>
      a.file.name < b.file.name ? -1 : a.file.name > b.file.name ? 1 : 0,
    );
    const names: Array<PdfValue> = [];
    for (const e of sorted) names.push(e.file.name, ref(e.ref.id));
    const embeddedFilesRef = doc.add(dict({ Names: names }));
    namesTreeEntries['EmbeddedFiles'] = ref(embeddedFilesRef.id);
  }

  // ISO 32000-1 §12.3.2.3 string destinations: /Names /Dests maps each
  // referenced bookmark name to an explicit [page /FitH] destination (sorted →
  // byte determinism). Unresolvable anchors (no such bookmark) simply have no
  // entry — viewers treat the GoTo as a no-op.
  const bookmarkDests = laid.pdf.bookmarks;
  const destNames = [...referencedAnchors]
    .filter((n) => bookmarkDests.has(n))
    .sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
  if (destNames.length > 0) {
    const names: Array<PdfValue> = [];
    for (const destName of destNames) {
      const pos = bookmarkDests.get(destName)!;
      const pageRef = pageRefs[pos.pageIdx];
      if (!pageRef) continue;
      // /FitH: jump to the line's top, fit the page width — no null args
      // (PdfValue has no null; /XYZ would need them).
      names.push(destName, [ref(pageRef.id), name('FitH'), pos.yTopPt]);
    }
    const destsRef = doc.add(dict({ Names: names }));
    namesTreeEntries['Dests'] = ref(destsRef.id);
  }
  if (Object.keys(namesTreeEntries).length > 0) {
    catalogEntries['Names'] = dict(namesTreeEntries);
  }
  // ISO 32000-1 §12.3.3 — the document outline, from the headings the layout
  // met (absent when the caller asked for none).
  const outlineSettings = typeof options.outline === 'object' ? options.outline : {};
  // Tagged, an item names the element of its heading too (Table 153 /SE): the
  // tree above is written, so each element has its reference by now.
  const structRefOf =
    tagged && structBuilder ? (id: number) => structBuilder.elementRef(id) : undefined;
  const outlinesRef =
    options.outline !== false && laid.pdf.outline
      ? buildOutline(doc, laid.pdf.outline, pageRefs, outlineSettings.maxLevel, structRefOf)
      : undefined;
  if (outlinesRef) {
    catalogEntries['Outlines'] = ref(outlinesRef.id);
    // §7.7.2 Table 28 — show the panel with the document only when asked:
    // the default, UseNone, leaves it to the viewer (and to the reader).
    if (outlineSettings.openPanel === true) catalogEntries['PageMode'] = name('UseOutlines');
  }
  // Digital signature placeholder (§12.8): an invisible /Sig widget on page 1,
  // an /AcroForm in the catalog, and a signature dict with placeholder
  // ByteRange/Contents that signPdf() fills. The unsigned placeholder is emitted
  // here; the crypto happens afterwards (async) so the writer stays sync.
  if (options.signaturePlaceholder && firstPageDict) {
    const { fieldRef, acroForm } = addSignaturePlaceholder(
      doc,
      options.signaturePlaceholder,
      pageRefs[0]!,
    );
    if (firstPageAnnots) firstPageAnnots.push(ref(fieldRef.id));
    else firstPageDict.set('Annots', [ref(fieldRef.id)]);
    catalogEntries['AcroForm'] = acroForm;
  }

  const catalogRef = doc.add(dict(catalogEntries));
  const infoRef = buildInfoDict(doc, docInfo);
  return {
    catalogRef,
    infoRef,
    buildOptions: {
      ...(pdfaProfile ? { version: pdfaProfile.version, id: true } : {}),
    },
  };
}

/** One outline item while the tree is built: its mark, its dictionary, its children. */
interface OutlineNode {
  readonly mark: OutlineMark;
  readonly dict: PdfDict;
  readonly ref: PdfRef;
  readonly kids: Array<OutlineNode>;
}

/** §17.3.1.20 — nine outline levels, the most a heading can carry. */
const MAX_OUTLINE_LEVEL = 9;

/**
 * Emit the document outline (ISO 32000-1 §12.3.3): the outline dictionary
 * (Table 152) over one item dictionary (Table 153) per mark, nested the way
 * LibreOffice nests its export — an item hangs under the nearest item before
 * it of a SHALLOWER level, so a Heading 3 straight after a Heading 1 is that
 * heading's child, and a Heading 2 before any Heading 1 stands at the top.
 *
 * Every item is open, as LibreOffice writes them, unless the document says
 * otherwise (a source PDF's bookmark that stood closed): an open item's
 * `/Count` is the number of descendants it shows, a closed one's the number it
 * would show, negative; the outline's own `/Count` is the number of items in
 * view. A leaf has no `/Count` — Table 153 asks for one only of an item with
 * descendants.
 *
 * An item that opens a URI (a source PDF's bookmark, `OutlineMark.uri`) gets
 * a URI action instead of a destination — see {@link outlineTarget}.
 *
 * Each destination is `[page /XYZ left top 0]` (Table 151): the heading's
 * first line at the top of the window, the column's left edge at its left,
 * and the zoom — 0, "the same meaning as a null value" — left as the reader
 * has it. LibreOffice writes the same form; the `/FitH` of the document's own
 * links would change the reader's zoom at every click in the panel.
 *
 * @param doc      The document the objects are added to.
 * @param marks    The outline's items in document order.
 * @param pageRefs The page objects, by 0-based page index.
 * In tagged output an item also names its heading's structure element, `/SE`
 * (PDF 1.3, Table 153): what an assistive technology reads at the item, where
 * `/Dest` is only the place it shows. An item whose mark has no element — the
 * document states it, or the output is not tagged — has none.
 *
 * @param doc      The document the objects are added to.
 * @param marks    The outline's items in document order.
 * @param pageRefs The page objects, by 0-based page index.
 * @param maxLevel The deepest level kept, 1–9 (default 9).
 * @param structRefOf The written element of a structure node, when tagging.
 * @returns The outline dictionary's reference, or `undefined` when no item is left.
 */
function buildOutline(
  doc: PdfDocument,
  marks: ReadonlyArray<OutlineMark>,
  pageRefs: ReadonlyArray<PdfRef>,
  maxLevel: number = MAX_OUTLINE_LEVEL,
  structRefOf?: (structId: number) => PdfRef | undefined,
): PdfRef | undefined {
  const deepest = Number.isFinite(maxLevel)
    ? Math.max(1, Math.min(MAX_OUTLINE_LEVEL, Math.floor(maxLevel)))
    : MAX_OUTLINE_LEVEL;
  const kept = marks.filter(
    (m) => m.level <= deepest && (m.uri !== undefined || pageRefs[m.pageIdx] !== undefined),
  );
  if (kept.length === 0) return undefined;
  const rootDict = dict({ Type: name('Outlines') });
  const rootRef = doc.add(rootDict);
  const top: Array<OutlineNode> = [];
  const open: Array<OutlineNode> = [];
  for (const mark of kept) {
    while (open.length > 0 && open[open.length - 1]!.mark.level >= mark.level) open.pop();
    const parent = open[open.length - 1];
    const itemDict = dict({
      Title: textString(mark.title),
      Parent: ref(parent ? parent.ref.id : rootRef.id),
      ...outlineTarget(mark, pageRefs),
    });
    const se = mark.structId !== undefined ? structRefOf?.(mark.structId) : undefined;
    if (se) itemDict.set('SE', ref(se.id));
    const node: OutlineNode = { mark, dict: itemDict, ref: doc.add(itemDict), kids: [] };
    (parent ? parent.kids : top).push(node);
    open.push(node);
  }
  // Chain one level's items and hang them off their owner; the number of items
  // this makes visible comes back for the owner's /Count.
  const hang = (owner: PdfDict, kids: ReadonlyArray<OutlineNode>): number => {
    owner.set('First', ref(kids[0]!.ref.id));
    owner.set('Last', ref(kids[kids.length - 1]!.ref.id));
    let visible = 0;
    kids.forEach((kid, i) => {
      if (i > 0) kid.dict.set('Prev', ref(kids[i - 1]!.ref.id));
      if (i < kids.length - 1) kid.dict.set('Next', ref(kids[i + 1]!.ref.id));
      visible++;
      if (kid.kids.length > 0) {
        const below = hang(kid.dict, kid.kids);
        const open = kid.mark.open !== false;
        kid.dict.set('Count', open ? below : -below);
        if (open) visible += below;
      }
    });
    return visible;
  };
  rootDict.set('Count', hang(rootDict, top));
  return rootRef;
}

/**
 * Where an outline item takes the reader (ISO 32000-1 §12.3.3 Table 153, which
 * allows `/Dest` or `/A`, never both): the destination of its mark's place, or,
 * for a mark that opens a URI, a URI action (§12.6.4.7). The URI is mapped to
 * the 7-bit ASCII Table 206 asks for and passes the scheme allowlist a link's
 * does; one the allowlist refuses leaves the item where it stands, doing
 * nothing — Table 153 asks for neither entry. PDF/A permits the action, as it
 * does on the document's links: ISO 19005-1 §6.6.1 and ISO 19005-2/-3 §6.5.1
 * forbid Launch, JavaScript and the like, and veraPDF's profiles test for the
 * set left, URI among it.
 *
 * @param mark     The item's mark.
 * @param pageRefs The page objects, by 0-based page index.
 * @returns The item dictionary's `/Dest` or `/A` entry; none for a refused URI.
 */
function outlineTarget(
  mark: OutlineMark,
  pageRefs: ReadonlyArray<PdfRef>,
): Record<string, PdfValue> {
  if (mark.uri !== undefined) {
    const safe = sanitizeHref(mark.uri);
    return safe !== undefined ? { A: dict({ S: name('URI'), URI: iriToUri(safe) }) } : {};
  }
  const round = (v: number): number => Math.round(v * 100) / 100;
  return {
    Dest: [
      ref(pageRefs[mark.pageIdx]!.id),
      name('XYZ'),
      round(mark.xLeftPt),
      round(mark.yTopPt),
      0,
    ],
  };
}

const DEFAULT_PRODUCER = 'Ream';

function xmpFromInfo(
  info: DocumentInfo | undefined,
  p: PdfAProfile | undefined,
  pdfUA = false,
): Parameters<typeof buildXmpPacket>[0] {
  return {
    ...(p
      ? {
          pdfaPart: String(p.part) as '1' | '2' | '3',
          pdfaConformance: p.level.toUpperCase() as 'A' | 'B' | 'U',
        }
      : {}),
    ...(pdfUA ? { pdfuaPart: '1' as const } : {}),
    producer: info?.producer ?? DEFAULT_PRODUCER,
    ...(info?.title ? { title: info.title } : {}),
    ...(info?.author ? { author: info.author } : {}),
    ...(info?.subject ? { subject: info.subject } : {}),
    ...(info?.keywords ? { keywords: info.keywords } : {}),
    ...(info?.creator ? { creator: info.creator } : {}),
    ...(info?.creationDate ? { createDate: info.creationDate } : {}),
    ...(info?.modificationDate ? { modifyDate: info.modificationDate } : {}),
  };
}

function buildInfoDict(doc: PdfDocument, info: DocumentInfo | undefined): PdfRef | undefined {
  const merged: DocumentInfo = {
    ...info,
    producer: info?.producer ?? DEFAULT_PRODUCER,
  };
  const entries: Record<string, PdfValue> = {};
  if (merged.title) entries['Title'] = unicodeString(merged.title);
  if (merged.author) entries['Author'] = unicodeString(merged.author);
  if (merged.subject) entries['Subject'] = unicodeString(merged.subject);
  if (merged.keywords) entries['Keywords'] = unicodeString(merged.keywords);
  if (merged.creator) entries['Creator'] = unicodeString(merged.creator);
  // Producer always emitted (defaulted above).
  entries['Producer'] = unicodeString(merged.producer!);
  if (merged.creationDate) entries['CreationDate'] = formatPdfDate(merged.creationDate);
  if (merged.modificationDate) entries['ModDate'] = formatPdfDate(merged.modificationDate);
  return doc.add(dict(entries));
}

// ISO 32000-1 §7.9.4 — PDF date string `D:YYYYMMDDHHmmSSOHH'mm'` where O is
// +/-/Z. We always emit UTC ("Z") so the formatter stays deterministic and
// the output is timezone-independent.
function formatPdfDate(d: Date): string {
  const pad = (n: number, w = 2) => String(n).padStart(w, '0');
  const yyyy = pad(d.getUTCFullYear(), 4);
  const MM = pad(d.getUTCMonth() + 1);
  const DD = pad(d.getUTCDate());
  const hh = pad(d.getUTCHours());
  const mm = pad(d.getUTCMinutes());
  const ss = pad(d.getUTCSeconds());
  return `D:${yyyy}${MM}${DD}${hh}${mm}${ss}Z`;
}

function defaultPageCtx(): SectionRenderCtx {
  return {
    index: 0,
    endIndex: 0,
    properties: { headers: [], footers: [] },
    pageWidth: A4_WIDTH,
    pageHeight: A4_HEIGHT,
    marginLeft: 72,
    marginTop: 72,
    marginBottom: 72,
    contentWidth: A4_WIDTH - 144,
    pageContentHeight: A4_HEIGHT - 144,
    headerSet: { default: { commands: [] }, first: { commands: [] }, even: { commands: [] } },
    footerSet: { default: { commands: [] }, first: { commands: [] }, even: { commands: [] } },
    titlePg: false,
    evenAndOddHeaders: false,
    continuous: false,
  };
}

// Emit-phase counterpart: embed the probed images in collection order.
function embedImageResources(doc: PdfDocument, laid: LaidOutDocument): Map<ResourceId, PdfRef> {
  const out = new Map<ResourceId, PdfRef>();
  for (const [resourceId, res] of laid.imageResources) {
    // A metafile has no raster of its own: the layout has already turned it
    // into primitives, and there is nothing here to embed.
    if (!res.prepared) continue;
    out.set(resourceId, addImage(doc, res.prepared).ref);
  }
  return out;
}

// Emit-phase counterpart: create the PDF font objects (subset to the collected
// glyphs) for every laid-out font resource, in collection order — keeping the
// object numbering identical to the pre-split renderer.
function embedFontResources(
  doc: PdfDocument,
  laid: LaidOutDocument,
  pdfaProfile: PdfAProfile | undefined,
  pdfUA: boolean,
): Map<string, EmbeddedFont> {
  // PDF/A-1 requires a /CIDSet; PDF/A-2/3 and non-PDF/A omit it.
  const cidSet = pdfaProfile?.part === 1;
  const mirrored = mirroredByFace(laid);
  const apart = glyphsDrawnApart(laid);
  const out = new Map<string, EmbeddedFont>();
  for (const [variant, res] of laid.fontResources) {
    // A resource nothing draws from carries no glyphs and needs no program.
    if (res.gids.size === 0) continue;
    const usedGids = apart.has(res.resourceName)
      ? new Set([...res.gids, ...apart.get(res.resourceName)!])
      : res.gids;
    out.set(
      variant,
      embedTtfFont(doc, res.parsed, {
        usedGids,
        cidSet,
        ...(res.glyphText ? { glyphText: res.glyphText } : {}),
        ...(res.glyphChars ? { glyphChars: res.glyphChars } : {}),
        // A face of boxes is Word's drawing of a missing glyph: blank in
        // Word's PDFs, though Arimo's and SymbolMT's glyph is a box.
        ...(res.boxes === true ? { blankNotdef: true } : {}),
        ...(mirrored.has(res.resourceName) ? { mirrored: mirrored.get(res.resourceName)! } : {}),
        // ISO 14289-1 §7.21.8 — and PDF/UA has PDF/A-2's rule.
        ...((pdfaProfile || pdfUA) && usedGids.has(0) ? { nameMissing: true } : {}),
      }),
    );
  }
  return out;
}

/**
 * The glyphs a face draws that the walk over the runs did not foresee. It takes
 * a run's ligatures as whole words make them, and two things take a ligature
 * apart later: a word cut to fit its line, and a warped line, whose letters are
 * set one by one. Left out of the subset, the letter drew nothing.
 */
function glyphsDrawnApart(laid: LaidOutDocument): Map<string, Set<number>> {
  const out = new Map<string, Set<number>>();
  const reserve = (font: FontResource, gids: ReadonlyArray<number>): void => {
    for (const gid of gids) {
      if (font.gids.has(gid)) continue;
      let set = out.get(font.resourceName);
      if (!set) out.set(font.resourceName, (set = new Set()));
      set.add(gid);
    }
  };
  for (const page of laid.pages) {
    for (const c of page.commands) {
      if (c.type !== 'line') continue;
      for (const tok of c.line.tokens) {
        if (tok.kind !== 'text') continue;
        const { font, text } = tok;
        if (c.warp && !font.measure.clustered(text)) {
          reserve(
            font,
            [...text].flatMap((ch) => font.measure.glyphRun(ch).gids),
          );
        } else if (tok.isPiece) {
          const rtl = tok.bidiLevel % 2 !== 0;
          reserve(font, (rtl ? font.measure.glyphRunRtl : font.measure.glyphRun)(text).gids);
        }
      }
    }
  }
  return out;
}

/**
 * The characters each face draws mirrored (UAX #9 L4): those Unicode gives a
 * mirror, in a token set right to left — which the font object needs codes
 * for before a page is drawn (see `embedTtfFont`'s `mirrored`).
 */
function mirroredByFace(laid: LaidOutDocument): Map<string, Set<number>> {
  const out = new Map<string, Set<number>>();
  for (const page of laid.pages) {
    for (const c of page.commands) {
      if (c.type !== 'line') continue;
      for (const tok of c.line.tokens) {
        if (tok.kind !== 'text' || tok.bidiLevel % 2 === 0) continue;
        for (const ch of tok.text) {
          const cp = ch.codePointAt(0)!;
          if (mirroredCharacter(cp) === undefined) continue;
          let set = out.get(tok.font.resourceName);
          if (!set) out.set(tok.font.resourceName, (set = new Set()));
          set.add(cp);
        }
      }
    }
  }
  return out;
}

function buildFontResourceDict(
  resources: ReadonlyMap<string, FontResource>,
  embedded: ReadonlyMap<string, EmbeddedFont>,
): PdfDict {
  const entries: Record<string, PdfRef> = {};
  for (const [variant, res] of resources) {
    const emb = embedded.get(variant);
    if (emb) entries[res.resourceName] = ref(emb.fontRef.id);
  }
  return dict(entries);
}

/** The path of a ground: its box, or its outline where it is not the whole of that. */
function fillPath(f: FillItem, H: number): string {
  if (!f.outline) {
    return `${formatNumber(f.x)} ${formatNumber(H - f.y - f.height)} ${formatNumber(f.width)} ${formatNumber(f.height)} re`;
  }
  const corners = f.outline.map((p) => `${formatNumber(p.x)} ${formatNumber(H - p.y)}`);
  return `${corners.join(' l ').replace(' l ', ' m ')} l h`;
}

/**
 * The operators that paint one picture: normally the XObject itself, but for a
 * §20.1.8.23 duotone the two colours it is recoloured between, composited
 * through the picture's own luminosity (`state` is that soft-mask ExtGState).
 *
 * @param item  The image to paint.
 * @param yUp   Its bottom edge in the page's y-up frame.
 * @param state The duotone's soft-mask state name, when it has one.
 * @returns The operators, without the surrounding `q`/`Q`.
 */
function paintImageBody(item: ImageItem, yUp: number, state: string | undefined): Array<string> {
  if (state === undefined || !item.duotone) {
    return [...placeImageItem(item, yUp), `/${item.imageResourceName} Do`];
  }
  const [sr, sg, sb] = hexToRgb01(item.duotone.shadowHex);
  const [hr, hg, hb] = hexToRgb01(item.duotone.highlightHex);
  // The box as it stands turned.
  const box = placeImageItem({ ...item, crop: undefined }, yUp);
  return [
    // The dark end everywhere…
    `${formatNumber(sr)} ${formatNumber(sg)} ${formatNumber(sb)} rg`,
    'q',
    ...box,
    '0 0 1 1 re',
    'f',
    'Q',
    // …and the light end wherever the picture is light. What masks it lies as the
    // page does (ISO 32000-1 §11.6.5.2), so its state is set before the box is.
    `/${state} gs`,
    `${formatNumber(hr)} ${formatNumber(hg)} ${formatNumber(hb)} rg`,
    ...box,
    '0 0 1 1 re',
    'f',
  ];
}

/** What tells one picture painted in two tones from another. */
const duotoneKey = (item: ImageItem): string =>
  [
    item.imageResourceName,
    ...[item.x, item.y, item.width, item.height].map((v) => Math.round(v * 100)),
    JSON.stringify([item.crop, item.rotationDeg, item.flipH, item.flipV]),
  ].join('|');

/** The box round a picture as it stands turned, in the page's y-up frame. */
function turnedBox(item: ImageItem, pageHeight: number): [number, number, number, number] {
  const { x0, y0, x1, y1 } = pageItemBounds(item);
  return [x0, pageHeight - y1, x1, pageHeight - y0];
}

/** {@link placeImage} for an item of the page. */
const placeImageItem = (
  item: Omit<ImageItem, 'crop'> & { readonly crop?: ImageCrop | undefined },
  yUp: number,
): Array<string> =>
  placeImage(
    item.x,
    yUp,
    item.width,
    item.height,
    item.crop,
    item.rotationDeg,
    item.flipH,
    item.flipV,
  );

function buildXObjectResourceDict(
  resources: ReadonlyMap<ResourceId, ImageResource>,
  embedded: ReadonlyMap<ResourceId, PdfRef>,
): PdfDict | undefined {
  if (embedded.size === 0) return undefined;
  const entries: Record<string, PdfRef> = {};
  for (const [resourceId, res] of resources) {
    const r = embedded.get(resourceId);
    if (r) entries[res.resourceName] = ref(r.id);
  }
  return dict(entries);
}

// Emit a run of same-typed draw commands (the image or shape pass), opening one
// marked-content sequence per contiguous group with the same owner: a structId
// → its struct type (Figure) with a fresh MCID; a pagination artifact; or a bare
// layout artifact. `body(cmd)` emits each command's own operators. In non-tagged
// mode it just emits the bodies — byte-identical to before tagging existed.
function emitTaggedRuns<T extends PageItem>(
  out: Array<string>,
  cmds: ReadonlyArray<T>,
  tagging: PageTagging | undefined,
  body: (cmd: T) => void,
): void {
  if (!tagging) {
    for (const c of cmds) body(c);
    return;
  }
  let openKey: string | null = null;
  const close = () => {
    if (openKey !== null) {
      out.push('EMC');
      openKey = null;
    }
  };
  for (const c of cmds) {
    const key =
      c.structId !== undefined ? `f${c.structId}` : c.artifact === 'pagination' ? 'p' : 'a';
    if (key !== openKey) {
      close();
      if (c.structId !== undefined) {
        const mcid = tagging.next++;
        tagging.assigned = true;
        tagging.record(c.structId, mcid);
        out.push(`/${tagging.tagFor(c.structId)} <</MCID ${mcid}>> BDC`);
      } else if (c.artifact === 'pagination') {
        out.push('/Artifact <</Type /Pagination>> BDC');
      } else {
        out.push('/Artifact BMC');
      }
      openKey = key;
    }
    body(c);
  }
  close();
}

interface LinkRegion {
  // Exactly one of the two targets: an external URL (sanitized) or the name
  // of a bookmark in this document (GoTo destination).
  readonly href?: string;
  readonly anchor?: string;
  // The link's visible text — the annotation's /Contents alternate
  // description (ISO 14289-1 §7.18.5; AT reads it aloud).
  readonly text: string;
  readonly rect: readonly [number, number, number, number]; // PDF y-up
  // The owning line's structure node (tagged mode) — the annotation hangs off
  // a Link element under it. Undefined for artifact lines (headers/footers).
  readonly structId?: number;
}

/** The link region of a drawing that leads somewhere, on a page of this height. */
function drawingRegion(item: PageItem, pageHeight: number): LinkRegion | undefined {
  const { link, structId, window } = item;
  if (!link) return undefined;
  const { href, anchor } = link.target;
  const safe = href !== undefined ? sanitizeHref(href) : undefined;
  if (safe === undefined && anchor === undefined) return undefined;
  const box = clipBounds(link.box);
  // A page shows a part of a sheet's drawing at times, and only that is clicked.
  const seen = window ? clipBounds(window) : box;
  const [x0, y0] = [Math.max(box.x0, seen.x0), Math.max(box.y0, seen.y0)];
  const [x1, y1] = [Math.min(box.x1, seen.x1), Math.min(box.y1, seen.y1)];
  if (x1 <= x0 || y1 <= y0) return undefined;
  return {
    ...(safe !== undefined ? { href: safe } : { anchor: anchor! }),
    text: link.text,
    rect: [x0, pageHeight - y1, x1, pageHeight - y0],
    ...(structId !== undefined ? { structId } : {}),
  };
}

/**
 * The PDF dash array and phase a border is stroked with (ISO 32000-1 §8.4.3.6),
 * for a §18.18.3 / §17.18.2 pattern; an empty string means a solid rule.
 *
 * A table's or a page's pattern is a pattern, not a weight: Word and Excel both
 * draw the same dashes on a hairline and on a 3pt rule, and both references
 * agree on the lengths — a `dashed` page border strokes `8 2.5` whether its
 * `w:sz` is 4 or 24. Scaling them by the width instead drew
 * page-borders-export-case-2.docx's half-point frame as a row of specks a
 * quarter the length it should be. A paragraph's rule and a page's are the
 * exceptions, and come with their dashes laid out (BorderItem.dashPt): Word
 * for Mac draws that frame's dashes 1.92 long (pgb8 k5).
 */
function dashPatternFor(b: BorderItem): string {
  if (b.dashPt)
    return `[${b.dashPt.map(formatNumber).join(' ')}] ${formatNumber(ruleDashPhase(b))}`;
  const pattern = b.borderStyle !== undefined ? BORDER_DASHES.get(b.borderStyle) : undefined;
  return pattern ? `[${pattern.map(formatNumber).join(' ')}] 0` : '';
}

/**
 * The stroke state a border is drawn in: a solid rule's projecting cap closes
 * the joints between cells, a patterned one or one laid out end to end
 * (BorderItem.exactEnds) takes the butt cap, which keeps its dashes and its ends
 * where they are.
 */
function borderStrokeState(b: BorderItem): string {
  const dash = dashPatternFor(b);
  return dash === '' && b.exactEnds !== true ? '[] 0 d 2 J' : `${dash || '[] 0'} d 0 J`;
}

/**
 * The width a border's pen strokes at: a `double` is two rules, each a third of
 * the declared width with the middle third the gap between them.
 *
 * @param b The border.
 * @returns The line width, in points.
 */
function borderStrokeWidth(b: BorderItem): number {
  return b.borderStyle === 'double' ? Math.max(0.25, b.borderSizePt / 3) : b.borderSizePt;
}

/**
 * The path a border strokes — its edge, or for a `double` the two rules that
 * straddle it — as `m`/`l` operators in the y-up page frame.
 *
 * @param b The border.
 * @param H The page's height.
 * @returns The path operators, without the `S` that strokes them.
 */
function borderPathOps(b: BorderItem, H: number): Array<string> {
  const width = b.borderSizePt;
  const x = b.x;
  const y = H - b.y - b.height; // box bottom edge in PDF's y-up frame
  const w = b.width;
  const h = b.height;
  // The edge as a segment plus the direction to offset it in: a `double` rule
  // is TWO lines straddling the edge, and every other style is the one line
  // down the middle of it.
  // A rule down with a pattern of its own is stroked from its top, where its
  // phase is counted from (ruleDashPhase).
  const down = b.dashPt !== undefined;
  const [x1, y1, x2, y2, nx, ny]: readonly [number, number, number, number, number, number] =
    b.side === 'top'
      ? [x, y + h, x + w, y + h, 0, 1]
      : b.side === 'bottom'
        ? [x, y, x + w, y, 0, 1]
        : b.side === 'left'
          ? down
            ? [x, y + h, x, y, 1, 0]
            : [x, y, x, y + h, 1, 0]
          : down
            ? [x + w, y + h, x + w, y, 1, 0]
            : [x + w, y, x + w, y + h, 1, 0];
  // §18.18.3 `double` is a pair of rules with a gap between them, not a
  // heavier single one — 59264.xlsx labels its sampler cell DOUBLE and both
  // references draw two lines where we drew one. Each line takes a third of
  // the declared width and the gap the middle third, which is how Excel and
  // Calc split it.
  const offsets = b.borderStyle === 'double' ? [-width / 3, width / 3] : [0];
  const out: Array<string> = [];
  for (const d of offsets) {
    out.push(`${formatNumber(x1 + nx * d)} ${formatNumber(y1 + ny * d)} m`);
    out.push(`${formatNumber(x2 + nx * d)} ${formatNumber(y2 + ny * d)} l`);
  }
  return out;
}

/**
 * A page's content stream in its layers (pageLayers): its own items, then —
 * when some of them stand IN FRONT of its text (PageItemBase.over) — those,
 * painted again pass by pass over what the first layer left, their own text
 * last; and each group seen through a window of its own (PageItemBase.window)
 * inside a clip to it. Each layer is a balanced stream of its own, so they
 * simply follow one another.
 */
function emitPageLayers(
  page: LaidOutPage,
  ...rest: DropFirst<Parameters<typeof emitPageContent>>
): { content: Uint8Array; links: Array<LinkRegion> } {
  const layers = pageLayers(page.commands);
  if (layers.length === 1 && !layers[0]!.window) return emitPageContent(page, ...rest);
  const parts: Array<Uint8Array> = [];
  const links: Array<LinkRegion> = [];
  for (const layer of layers) {
    const emitted = emitPageContent({ ...page, commands: layer.items }, ...rest);
    links.push(...emitted.links);
    const w = layer.window;
    if (!w) {
      parts.push(emitted.content);
      continue;
    }
    if (emitted.content.length === 0) continue;
    const rect = [w.x, page.height - w.y - w.height, w.width, w.height].map(formatNumber);
    parts.push(encoder.encode(`q ${rect.join(' ')} re W n`), emitted.content, encoder.encode('Q'));
  }
  const content = new Uint8Array(
    parts.reduce((sum, p) => sum + p.length, 0) + Math.max(0, parts.length - 1),
  );
  let at = 0;
  parts.forEach((p, i) => {
    if (i > 0) content[at++] = 0x0a;
    content.set(p, at);
    at += p.length;
  });
  return { content, links };
}

type DropFirst<T extends ReadonlyArray<unknown>> = T extends readonly [unknown, ...infer R]
  ? R
  : never;

/** The codes a font shows other than a glyph's own (see {@link EmbeddedFont}). */
interface OwnCodes {
  /** UAX #9 L4 — per character drawn mirrored, the code of its mirror's glyph. */
  readonly mirrored: ReadonlyMap<number, number>;
  /** The code of the missing glyph, where the file may not show 0. */
  readonly missing: number | undefined;
}

/** A glyph's code as a string shows it (§9.4.3). */
const codeHex = (code: number): string => code.toString(16).padStart(4, '0').toUpperCase();

function emitPageContent(
  page: LaidOutPage,
  tagging?: PageTagging,
  gradientNames?: ReadonlyMap<VectorShape, string>,
  alphaStateNames?: ReadonlyMap<number, string>,
  textAlphaNames?: ReadonlyMap<number, string>,
  duotoneStateFor?: (item: ImageItem, pageHeight: number) => string | undefined,
  gradientMaskNames?: ReadonlyMap<VectorShape, string>,
  ownCodes?: ReadonlyMap<string, OwnCodes>,
  screens?: DotScreens,
  shadows?: ShadowDrawings,
  sweepPattern?: (sweep: TextSweep, pageHeight: number) => string,
): { content: Uint8Array; links: Array<LinkRegion> } {
  const commands = page.commands;
  const links: Array<LinkRegion> = [];
  if (commands.length === 0) return { content: new Uint8Array(0), links };
  // PageDoc coordinates are top-left/y-down (the frozen schema); PDF paints in
  // a y-up bottom-left frame, so every page-frame y converts as `H - y` here.
  const H = page.height;
  // Drawings first: a viewer gives a click to the last of the links that lie over
  // each other, and that is the words' own.
  for (const item of commands) {
    const region = drawingRegion(item, H);
    if (region) links.push(region);
  }
  const out: Array<string> = [];

  // Cell backgrounds (fills) first — they sit underneath text and borders.
  // In tagged PDFs they are layout decoration → wrapped as an /Artifact so no
  // page content sits outside the structure tree (PDF/A-1a §6.3.2).
  const plan = paintPlan(commands);
  const lines = plan.lines;
  let inBT = false;
  let lastFont = '';
  let lastTc = 0;
  let lastSize = -1;
  let lastColor = '';
  // The stroke width a faked bold is drawn with, or 0 when the face is real,
  // and the horizontal scale a faked CONDENSED face is set at. Kept beside the
  // font because a `Q` restores text state too: every place that forgets
  // `lastFont` must forget these with it.
  let lastFauxWidth = 0;
  let lastHollow = false;
  let lastTextAlpha = 1;
  // The stroking colour the text last set, undefined where a `Q` may have
  // undone it; and whether the stroke goes with the fill (a faked bold).
  let lastStroke: string | undefined;
  let strokeFollowsFill = false;
  let lastTz = 100;
  // ISO 32000-1 §9.3.1 — the text state (`Tr`, `Tz`, `Tc`) is part of the
  // graphics state: `q` carries it in, `Q` brings back what stood before the
  // `q`, and `ET` leaves it as it is. So drawing that is not text leaves the
  // caches of it right; only the font, the size and the colours, which it may
  // set, are forgotten, and stated again by the next run.
  const forgetFontAndColour = (): void => {
    lastFont = '';
    lastStroke = undefined;
    lastSize = -1;
    lastColor = '';
  };
  // Glyphs set apart from any run — a metafile's words, an equation's — are
  // drawn filled and at their own width, whatever the run before them left.
  const plainGlyphs = (): void => {
    if (lastFauxWidth !== 0 || lastHollow) {
      out.push('0 Tr');
      lastFauxWidth = 0;
      lastHollow = false;
    }
    if (lastTz !== 100) {
      out.push('100 Tz');
      lastTz = 100;
    }
  };
  /** What shows a font's text, the missing glyph under the code it has in this file. */
  const shown = (font: FontResource, ops: string): string => {
    const missing = ownCodes?.get(font.resourceName)?.missing;
    if (missing === undefined || !ops.includes('0000')) return ops;
    return ops.replace(/<([0-9A-F]+)>/g, (_, hex: string) => {
      const codes = hex.match(/.{4}/g) ?? [];
      return `<${codes.map((code) => (code === '0000' ? codeHex(missing) : code)).join('')}>`;
    });
  };
  /** A run's letter spacing, in the text space `Tz` scales (§9.4.4). */
  const spacingOf = (tok: TextToken): number => {
    const tz = Math.round(tokenStretch(tok) * 1000) / 10;
    return (tok.resolvedRun.letterSpacingPt ?? 0) / (tz > 0 ? tz / 100 : 1);
  };
  /**
   * The `rg` that makes `hex` the fill colour, when it is not already, and
   * the `RG` with it while a faked bold strokes the glyphs in their own colour.
   */
  const fillTo = (hex: string): string | undefined => {
    const ops: Array<string> = [];
    const [r, g, b] = hexToRgb01(hex);
    const rgb = `${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)}`;
    if (hex !== lastColor) {
      ops.push(`${rgb} rg`);
      lastColor = hex;
    }
    if (strokeFollowsFill && hex !== lastStroke) {
      ops.push(`${rgb} RG`);
      lastStroke = hex;
    }
    return ops.length > 0 ? ops.join(' ') : undefined;
  };
  // The sweeps of colours of the line being drawn, and the pattern each is.
  let lineSweeps: ReadonlyMap<TextToken, TextSweep> = new Map();
  const sweepNames = new Map<PathBox, string>();
  /** The operators that fill with a token's sweep, as `fillTo` does with its colour. */
  const fillWith = (sweep: TextSweep): string | undefined => {
    const known = sweepNames.get(sweep.box) ?? sweepPattern?.(sweep, H);
    if (known === undefined) return undefined;
    sweepNames.set(sweep.box, known);
    const ops: Array<string> = [];
    if (known !== lastColor) ops.push(`/Pattern cs /${known} scn`);
    lastColor = known;
    if (strokeFollowsFill && known !== lastStroke) {
      ops.push(`/Pattern CS /${known} SCN`);
      lastStroke = known;
    }
    return ops.length > 0 ? ops.join(' ') : undefined;
  };
  /**
   * The show operators for a token's text, with what the Indic shaper needs
   * passed on. A syllable a run boundary cut is drawn in its runs' colours: the
   * fill colour switches between its glyphs, each glyph in the colour of the
   * first character it stands for, and the text state is left in the last.
   *
   * @param colours Per code point of `text`, its colour (the token's own,
   *                reversed with the text where it is).
   */
  const showTextOf = (
    tok: TextToken,
    text: string,
    colours: ReadonlyArray<string> | undefined = tok.charColorsHex,
  ): string => {
    const measure = tok.font.measure;
    if (!measure.clustered(text)) return shown(tok.font, measure.showText(text));
    const sources = colours ? measure.glyphSources(text) : undefined;
    if (!colours || !sources) {
      return shown(tok.font, measure.showText(text, tok.fontSizePt, spacingOf(tok)));
    }
    const before = new Map<number, string>();
    sources.forEach((s, i) => {
      const op = fillTo(colours[s] ?? tok.resolvedRun.colorHex);
      if (op !== undefined) before.set(i, op);
    });
    return shown(tok.font, measure.showText(text, tok.fontSizePt, spacingOf(tok), before));
  };
  const switchFontIfNeeded = (tok: TextToken) => {
    const fontKey = tok.font.resourceName;
    if (fontKey !== lastFont || tok.fontSizePt !== lastSize) {
      out.push(`/${fontKey} ${formatNumber(tok.fontSizePt)} Tf`);
      lastFont = fontKey;
      lastSize = tok.fontSizePt;
    }
    // ISO 32000-1 §9.3.6 — a font set that carries no bold cut still has bold
    // asked of it, and the page can draw the weight itself: rendering mode 2
    // strokes the glyphs as well as filling them, and a line a thirtieth of the
    // em wide is the usual faux-bold. Both the mode and the width are text
    // state, so they ride every emit path the way `Tf` does.
    //
    // §21.1.2.3.9 `a:rPr/a:ln` asks for the same thing outright: a line round
    // the glyphs, in its own colour. Where a run states one it wins, since it
    // is a line the author drew and not a weight the renderer is inventing.
    const outline = tok.resolvedRun.textOutline;
    const fauxWidth =
      outline !== undefined
        ? outline.widthPt
        : tok.synthetic?.bold === true
          ? tok.fontSizePt * 0.03
          : 0;
    // Letters with no fill of their own are drawn by their outline alone (mode
    // 1), or not at all (mode 3).
    const alpha = tok.resolvedRun.textAlpha ?? 1;
    const hollow = alpha <= 0;
    if (fauxWidth !== lastFauxWidth || hollow !== lastHollow) {
      const mode = hollow ? (outline ? 1 : 3) : fauxWidth > 0 ? 2 : 0;
      out.push(
        fauxWidth > 0 ? `${String(mode)} Tr ${formatNumber(fauxWidth)} w` : `${String(mode)} Tr`,
      );
      lastFauxWidth = fauxWidth;
      lastHollow = hollow;
    }
    if (!hollow && alpha !== lastTextAlpha) {
      const name = textAlphaNames?.get(Math.round(alpha * 1000) / 1000);
      if (name !== undefined) out.push(`/${name} gs`);
      lastTextAlpha = alpha;
    }
    // The stroking colour. A stated outline sets its own; a faked bold strokes
    // in the fill's, since its line is the glyphs' weight and not a line round
    // them, and it goes with the fill wherever that changes (`fillTo`). Left to
    // whatever the pen last was, a red word in faux bold was ringed in black.
    strokeFollowsFill = outline === undefined && fauxWidth > 0;
    if (outline !== undefined && outline.colorHex !== lastStroke) {
      const [sr, sg, sb] = hexToRgb01(outline.colorHex);
      out.push(`${formatNumber(sr)} ${formatNumber(sg)} ${formatNumber(sb)} RG`);
      lastStroke = outline.colorHex;
    }
    // ISO 32000-1 §9.3.3 — horizontal scaling, which is how a condensed face is
    // drawn when the substitute has no condensed cut, and how a run the
    // document sets narrower than its face (§17.3.2.43) is drawn. Layout
    // measured through the same fraction, so the glyphs and the line agree.
    const scale = tokenStretch(tok);
    // To a tenth of a percent, not a whole one: Cambria's Cyrillic is borrowed
    // squeezed to 89.4 %, and drawn at 89 % it ran past what was measured.
    const tz = Math.round(scale * 1000) / 10;
    if (tz !== lastTz) {
      out.push(`${formatNumber(tz)} Tz`);
      lastTz = tz;
    }
    // §17.3.2.35 — the run's own character spacing, which PDF applies per
    // glyph through `Tc` (ISO 32000-1 §9.3.2). Set only when it changes, and
    // cleared for the runs that ask for none.
    // §9.4.4 — `Tc` is scaled by `Tz` with the glyphs, and the layout measured
    // the spacing unscaled. A run of the scripts of India takes its spacing
    // after each cluster, in its own show operators (see `showTextOf`), and
    // none from `Tc`, which would put it between a consonant and its vowel sign.
    // …and the widening of a face drawn from another's program, which its
    // widths do not carry (see `spacingUnits`).
    const measure = tok.font.measure;
    const tc = measure.clustered(tok.text)
      ? 0
      : spacingOf(tok) + (measure.spacingUnits * tok.fontSizePt) / tok.font.parsed.unitsPerEm;
    if (tc !== lastTc) {
      out.push(`${formatNumber(tc)} Tc`);
      lastTc = tc;
    }
    const sweep = lineSweeps.get(tok);
    const fill = sweep ? fillWith(sweep) : fillTo(tok.resolvedRun.colorHex);
    if (fill !== undefined) out.push(fill);
  };
  const emitImageToken = (tok: ImageToken, x: number, baselineY: number) => {
    // MS-EMF / MS-WMF — an inline metafile draws itself: its primitives live
    // in a y-up frame whose origin is this box's bottom-left corner, which
    // is exactly where the token stands. VariousPictures.docx sets three of
    // them in one line beside two rasters.
    const meta = tok.metafile;
    if (meta) {
      if (inBT) {
        out.push('ET');
        inBT = false;
      }
      const b = tok.drawBox;
      const ox = x + (b?.dxPt ?? 0);
      const oy = baselineY + (b?.dyPt ?? 0);
      for (const item of metafileItems(meta)) {
        if ('image' in item) {
          // §2.3.1 — a bitmap it blits.
          const { resourceName, x: dx, y: dy, width, height, rotationDeg } = item.image;
          if (resourceName === '') continue;
          out.push(
            'q',
            ...placeImage(ox + dx, oy + dy, width, height, undefined, rotationDeg),
            `/${resourceName} Do`,
            'Q',
          );
        } else if ('shape' in item) {
          out.push(...emitVectorShape({ ...item.shape, transform: [1, 0, 0, 1, ox, oy] }));
        } else {
          // Its own words, set as any line of the page is, but where the
          // picture puts them: in every face they need, spaced and turned.
          const { line, x: dx, y: dy, rotationDeg } = item.text;
          emitOneLine({
            type: 'line',
            line,
            originX: pt(ox + dx),
            baselineY: pt(H - oy - dy),
            ...(rotationDeg ? { rotationDeg } : {}),
          });
          // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition -- emitOneLine opens it through the closure
          if (inBT) {
            out.push('ET');
            inBT = false;
          }
        }
      }
      // Its words set a font and a colour of their own.
      forgetFontAndColour();
      return;
    }
    // Skip an inline image whose resource failed to embed (the caller still
    // advances x, so its box stays reserved).
    if (!tok.imageResourceName) return;
    // ET out of text mode, place the image XObject, then BT back in. Image
    // bottom-left sits on the text baseline so the image hangs above the
    // baseline like an inline glyph.
    if (inBT) {
      out.push('ET');
      inBT = false;
    }
    // §20.1.8.45 — the shadow the picture casts, drawn first so the picture
    // covers it. imgshadow.docx lifts six screenshots off the page this way and
    // we drew them flat.
    if (tok.shadow && shadows) {
      const { dxPt, dyPt, widthPt, heightPt } = tok.drawBox ?? { dxPt: 0, dyPt: 0, ...tok };
      const box = {
        x: x + dxPt,
        y: H - baselineY - dyPt - heightPt,
        width: widthPt,
        height: heightPt,
      };
      const cast = pictureShadow(tok.shadow, box, tok);
      const groundHex = tok.shadowGroundHex;
      out.push(
        ...shadows.draw(
          groundHex !== undefined ? { ...cast, shadow: { ...cast.shadow!, groundHex } } : cast,
          H,
        ),
      );
    }
    out.push('q');
    // §20.4.2.6 — the reserved box may be larger than the picture (the
    // effect extent a rotation needs); the picture sits inside it.
    const b = tok.drawBox;
    const state =
      tok.alpha !== undefined && tok.alpha < 1
        ? alphaStateNames?.get(Math.round(tok.alpha * 1000) / 1000)
        : undefined;
    if (state !== undefined) out.push(`/${state} gs`);
    out.push(
      ...(b
        ? placeImage(
            x + b.dxPt,
            baselineY + b.dyPt,
            b.widthPt,
            b.heightPt,
            tok.crop,
            tok.rotationDeg,
            tok.flipH,
            tok.flipV,
          )
        : placeImage(
            x,
            baselineY,
            tok.widthPt,
            tok.heightPt,
            tok.crop,
            tok.rotationDeg,
            tok.flipH,
            tok.flipV,
          )),
    );
    out.push(`/${tok.imageResourceName} Do`);
    out.push(...washItems(tok.wash, alphaStateNames));
    out.push('Q');
    // §20.1.2.2.24 — the picture's own frame, stroked around the box it was
    // just drawn in. tdf125657.docx borders its inline screenshot and we drew
    // the picture bare.
    const frame = tok.outline;
    if (frame) {
      const [fr, fg, fb] = hexToRgb01(frame.colorHex);
      out.push('q');
      out.push(`${formatNumber(frame.widthPt)} w`);
      out.push(`${formatNumber(fr)} ${formatNumber(fg)} ${formatNumber(fb)} RG`);
      out.push(
        `${formatNumber(x + (b?.dxPt ?? 0))} ${formatNumber(baselineY + (b?.dyPt ?? 0))} ` +
          `${formatNumber(b?.widthPt ?? tok.widthPt)} ${formatNumber(b?.heightPt ?? tok.heightPt)} re`,
      );
      out.push('S');
      out.push('Q');
    }
    // Drawn between `q` and `Q`, after an `ET`: the text state stands.
    forgetFontAndColour();
  };
  // Emit an inline math box: glyph items in text mode, rule/path items in
  // graphics mode. All positions are box-local, offset by the box origin.
  const emitMathToken = (tok: MathToken, originX: number, baselineY: number) => {
    const colour = `${hexToRgb01(tok.colorHex).map(formatNumber).join(' ')} rg`;
    for (const it of tok.items) {
      if (it.kind === 'glyph') {
        if (!inBT) {
          out.push('BT');
          inBT = true;
        }
        if (it.font.resourceName !== lastFont || it.sizePt !== lastSize) {
          out.push(`/${it.font.resourceName} ${formatNumber(it.sizePt)} Tf`);
          lastFont = it.font.resourceName;
          lastSize = it.sizePt;
        }
        // An equation's glyphs take no character spacing of the run before,
        // nor its faked bold or its width.
        if (lastTc !== 0) {
          out.push('0 Tc');
          lastTc = 0;
        }
        plainGlyphs();
        if (lastColor !== tok.colorHex) {
          out.push(colour);
          lastColor = tok.colorHex;
        }
        out.push(`1 0 0 1 ${formatNumber(originX + it.x)} ${formatNumber(baselineY + it.y)} Tm`);
        out.push(shown(it.font, it.font.measure.showText(it.text)));
      } else if (it.kind === 'rule') {
        if (inBT) {
          out.push('ET');
          inBT = false;
        }
        out.push('q');
        out.push(colour);
        out.push(
          `${formatNumber(originX + it.x)} ${formatNumber(baselineY + it.y)} ${formatNumber(it.w)} ${formatNumber(it.h)} re`,
        );
        out.push('f');
        out.push('Q');
        forgetFontAndColour();
      } else {
        if (inBT) {
          out.push('ET');
          inBT = false;
        }
        const shape: VectorShape = {
          paths: [{ segments: it.segments }],
          ...(it.fill ? { fillColorHex: tok.colorHex } : {}),
          ...(it.strokeWidthPt !== undefined
            ? { stroke: { colorHex: tok.colorHex, widthPt: it.strokeWidthPt } }
            : {}),
          transform: [1, 0, 0, 1, originX, baselineY],
        };
        for (const op of emitVectorShape(shape)) out.push(op);
        forgetFontAndColour();
      }
    }
  };

  // A clipped line, or one whose letters let the page through (a watermark's),
  // is a graphics state of its own. It starts from what the caches already hold, and after it they
  // hold again what they held before it (forgetFontAndColour). Taken for the
  // default at both, a regular line clipped after a faked bold one wrote no
  // `0 Tr` and was stroked as though bold, the `2 Tr` before the `q` still
  // standing (checkboxes.docx's framed line, drawn heavier).
  // Emit one line command's glyphs/images/math. Manages BT/ET through the
  // shared `inBT` state; produces operator-for-operator the same output as
  // before tagging existed, so the non-tagged path stays byte-identical.
  const emitClipped = (cmd: TextLineItem, body: (c: TextLineItem) => void) => {
    const { clip } = cmd;
    if (!clip && textAlphas(cmd).length === 0) {
      body(cmd);
      return;
    }
    if (inBT) {
      out.push('ET');
      inBT = false;
    }
    out.push('q');
    if (clip) out.push(clipOp(clip, H));
    const before = { faux: lastFauxWidth, hollow: lastHollow, tz: lastTz, tc: lastTc };
    forgetFontAndColour();
    out.push('BT');
    inBT = true;
    body(cmd);
    // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition -- `body` may close text mode through a closure; flow analysis cannot see it.
    if (inBT) {
      out.push('ET');
      inBT = false;
    }
    out.push('Q');
    forgetFontAndColour();
    lastFauxWidth = before.faux;
    lastHollow = before.hollow;
    lastTextAlpha = 1;
    lastTz = before.tz;
    lastTc = before.tc;
  };
  // A TURNED line whose glyphs one text matrix cannot set is set flat, token
  // by token, inside a CTM that turns it about its own origin — so its tabs,
  // its stretched spaces and the rules drawn under it turn with it. Turned by
  // its matrix alone, a line of tab-separated figures running down a sheet
  // came back with every figure run up against the one before. Its links turn
  // too: an annotation's rectangle is the box its turned corners stand in.
  const emitTurned = (cmd: TextLineItem, sweeps: typeof lineSweeps): void => {
    if (inBT) {
      out.push('ET');
      inBT = false;
    }
    const rad = ((cmd.rotationDeg ?? 0) * Math.PI) / 180;
    const cos = Math.cos(rad);
    const sin = Math.sin(rad);
    const ox = cmd.originX;
    const oy = H - cmd.baselineY;
    out.push('q');
    out.push(
      `${formatNumber(cos)} ${formatNumber(sin)} ${formatNumber(-sin)} ${formatNumber(cos)} ` +
        `${formatNumber(ox - ox * cos + oy * sin)} ${formatNumber(oy - ox * sin - oy * cos)} cm`,
    );
    // Inside the turn the text state is what it was, and after it, again
    // (see emitClipped).
    const before = { faux: lastFauxWidth, hollow: lastHollow, tz: lastTz, tc: lastTc };
    forgetFontAndColour();
    const from = links.length;
    const { rotationDeg: _turned, ...flat } = cmd;
    out.push('BT');
    inBT = true;
    emitOneLine(flat, sweeps);
    // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition -- `emitOneLine` may close text mode through a closure; flow analysis cannot see it.
    if (inBT) {
      out.push('ET');
      inBT = false;
    }
    out.push('Q');
    forgetFontAndColour();
    lastFauxWidth = before.faux;
    lastHollow = before.hollow;
    lastTextAlpha = 1;
    lastTz = before.tz;
    lastTc = before.tc;
    for (let k = from; k < links.length; k++) {
      const link = links[k]!;
      const [x0, y0, x1, y1] = link.rect;
      const corners = [
        [x0, y0],
        [x1, y0],
        [x1, y1],
        [x0, y1],
      ].map(([x, y]) => [
        ox + (x! - ox) * cos - (y! - oy) * sin,
        oy + (x! - ox) * sin + (y! - oy) * cos,
      ]);
      const xs = corners.map((c) => c[0]!);
      const ys = corners.map((c) => c[1]!);
      links[k] = {
        ...link,
        rect: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)],
      };
    }
  };
  const emitOneLine = (cmd: TextLineItem, sweeps = textSweeps(cmd)): void => {
    if (cmd.rotationDeg && cmd.warp === undefined && !settableInOneMatrix(cmd.line)) {
      emitTurned(cmd, sweeps);
      return;
    }
    lineSweeps = sweeps;
    const line = cmd.line;
    const originX = cmd.originX;
    const baselineY = H - cmd.baselineY; // top-left frame → PDF y-up
    const rotationDeg = cmd.rotationDeg ?? 0;
    // Link regions (ISO 32000-1 §12.5.6.5): contiguous tokens sharing an
    // href become one clickable rect per line. The box mirrors the layout's
    // line metrics (ascent: font size vs math ascent; descent: lineDescent's
    // 0.2·fs rule). Schemes are allowlisted here (core/links); the PDF path
    // has no loss channel, so a disallowed scheme simply stays plain text —
    // the same fallback the HTML writer reports as a degraded loss.
    const lineFs = line.maxFontSizePt || 12;
    const linkAscent = Math.max(lineFs, line.mathAscentPt ?? 0);
    const linkDescent = Math.max(lineFs * 0.2, line.mathDescentPt ?? 0);
    let linkHref: string | undefined;
    let linkAnchor: string | undefined;
    // The link's text, token by token with each token's place in the line as
    // written. A right-to-left line is walked in the order it is DRAWN, and
    // its text joined on that walk read the words backwards: a bidi
    // paragraph's link "العنوان الرئيسي" came back from macOS PDFKit as
    // "الرئيسي العنوان". The rectangle is the stretch drawn; the text, what
    // was written, in the order it was written.
    let linkText: Array<{ readonly at: number; readonly text: string }> = [];
    let linkX0 = 0;
    let linkX1 = 0;
    // The line's links, each with the logical place of its first token. The
    // same walk meets them drawn left to right, and in tagged output the
    // annotations' Link elements follow that order — which is the reading
    // order a screen reader lists links in and, under /Tabs /S, the order Tab
    // visits them: on a right-to-left line, the link written second first.
    const lineLinks: Array<{ readonly at: number; readonly region: LinkRegion }> = [];
    const flushLink = () => {
      if (linkHref === undefined && linkAnchor === undefined) return;
      // External targets pass the scheme allowlist; an anchor is a bookmark
      // name, not a URL — no scheme to sanitize.
      const safe = linkHref !== undefined ? sanitizeHref(linkHref) : undefined;
      const target =
        safe !== undefined
          ? { href: safe }
          : linkAnchor !== undefined
            ? { anchor: linkAnchor }
            : undefined;
      if (target) {
        linkText.sort((a, b) => a.at - b.at);
        lineLinks.push({
          at: linkText[0]?.at ?? 0,
          region: {
            ...target,
            text: linkText
              .map((piece) => piece.text)
              .join('')
              .trim(),
            rect: [linkX0, baselineY - linkDescent, linkX1, baselineY + linkAscent],
            ...(cmd.structId !== undefined ? { structId: cmd.structId } : {}),
          },
        });
      }
      linkHref = undefined;
      linkAnchor = undefined;
      linkText = [];
    };
    /** Closes the line's last link and hands its links on in written order. */
    const endLinks = () => {
      flushLink();
      lineLinks.sort((a, b) => a.at - b.at);
      for (const l of lineLinks) links.push(l.region);
    };
    /**
     * Extends the link being drawn by one token, or closes it and opens the
     * next when the token's target differs.
     *
     * @param href   The token's external target, if any.
     * @param anchor The token's bookmark target, if any.
     * @param at     The token's index in `line.tokens` — its logical place.
     * @param text   The token's text.
     * @param x0     Where the token starts on the page.
     * @param x1     Where it ends.
     */
    const trackLink = (
      href: string | undefined,
      anchor: string | undefined,
      at: number,
      text: string,
      x0: number,
      x1: number,
    ) => {
      if (href !== linkHref || anchor !== linkAnchor) {
        flushLink();
        if (href !== undefined || anchor !== undefined) {
          linkHref = href;
          linkAnchor = anchor;
          linkX0 = x0;
        }
      }
      if (href !== undefined || anchor !== undefined) {
        linkX1 = x1;
        linkText.push({ at, text });
      }
    };
    const extraPerSpace = computeJustifyExtra(line);
    const hasImageToken = line.tokens.some((t) => t.kind === 'image');
    const hasMathToken = line.tokens.some((t) => t.kind === 'math');
    // §17.16.5.20 — a form checkbox is drawn, not shown: it takes its place.
    const hasCheckBox = line.tokens.some((t) => t.kind === 'text' && t.formCheckBox !== undefined);
    // UAX #9 L2 — the order the tokens are DRAWN in, left to right: a run's
    // shading, a highlight and a rule are laid under the glyphs in this order
    // too, or a line with a token set right to left puts them under its
    // neighbours. A line of left-to-right stretches Word keeps apart in a
    // right-to-left paragraph has one of its own too (lineVisualOrder).
    const hasRtl = lineReorders(line);
    const visualOrder = hasRtl ? lineVisualOrder(line) : undefined;
    const drawnTokens = visualOrder ? visualOrder.map((i) => line.tokens[i]!) : line.tokens;
    // §17.3.1.38 — a tab's width is a DISTANCE, not the advance of the glyphs
    // it draws: with no leader it draws none at all. The simple path below
    // sets the text matrix once and lets the font's own advances carry the
    // cursor, which loses that distance entirely — a numbered list printed
    // "1.First item". Position such a line token by token instead; the space
    // after a list marker (§17.9.29) is a distance of its own the same way, and
    // so are a number format's blanks and fill in a spreadsheet cell (§18.8.31).
    const hasTab = line.tokens.some(
      (t) =>
        t.kind === 'text' &&
        (t.tab === true || t.listMarkerSpace === true || t.gap === true || t.fill !== undefined),
    );
    // A token with nothing to show (a tab with no leader, the space after a
    // marker) in a face nothing on the page draws from: such a face is not
    // embedded (see embedFontResources), so the token names no font. Set with
    // `Tf` for its empty show, it named one the page does not have —
    // tdf129659.docx's tabs sit in runs whose Hebrew the cs slot's face draws,
    // and their own face draws nothing at all.
    const showsNothing = (tok: TextToken): boolean => tok.text === '' && tok.font.gids.size === 0;

    // Encode a token's text, reversing code points for RTL (odd-level) runs
    // so glyphs lay out right-to-left as our cursor advances left-to-right.
    const showToken = (tok: TextToken): string => {
      if (tok.bidiLevel % 2 === 0) return showTextOf(tok, tok.text);
      // A right-to-left word is shaped as written and drawn from its end (see
      // `showTextRtl`): an Arabic word's letters take their forms in the order
      // they are written.
      const reversed = reverseByCodePoint(tok.text);
      if (!tok.font.measure.clustered(reversed)) {
        const mirrored = ownCodes?.get(tok.font.resourceName)?.mirrored;
        return shown(tok.font, tok.font.measure.showTextRtl(tok.text, mirrored));
      }
      return showTextOf(tok, reversed, tok.charColorsHex?.slice().reverse());
    };
    // ISO 32000-1 §14.9.4 — text the Indic shaper set is drawn in an order of
    // its own (the short i of हि before the ha), and a glyph it formed may
    // stand for several characters, so each word of it is bracketed with the
    // text it stands for: copied or searched, it reads as it was written. A
    // word cut into runs — a vowel sign coloured apart — is one bracket, or a
    // reader takes each run for a word of its own.
    //
    // The word, and not less, though MuPDF (1.28.5) misreads it: its
    // `do_extract_within_actualtext` keeps the glyphs whose /ToUnicode matches
    // the text at either end of a bracket and counts in bytes, not characters,
    // what is left of the text for them, so a tail that matched comes out
    // twice — हिन्दी reads "हिन्दीन्दी". Bracketing only the glyphs drawn out of
    // order (हि, and न्दी from /ToUnicode) read right in MuPDF, but poppler
    // takes a bracket that ends on a mark set back over its letter, the reph
    // of कर्कश or the rakar of राष्ट्र, for the end of a word ("कर्क श"), and
    // a bracket that keeps the mark with the letter after it ends on a tail
    // that matches again ("कर्कशश"). LibreOffice escapes MuPDF by giving no
    // Unicode value to any glyph of a cluster but the first, which PDF/A-2u
    // (§6.2.11.7.2) and PDF/UA (§7.21.7) forbid.
    //
    // WordArt's words are bracketed too (`apart`): each of their letters is set
    // on its own, turned or leant, and poppler reads every one for a word. So
    // it does on a line that slants.
    const actualText = (tokens: ReadonlyArray<(typeof line.tokens)[number]>, apart = false) => {
      const open = tokens.map(() => '');
      const close = tokens.map(() => false);
      // …and so is a word drawn as boxes, whose glyphs name no character, and
      // one that draws the face's missing glyph for a character it lacks,
      // which reads back as itself but under 'word' (see `missingAsText`):
      // LibreOffice's PDF names each so, Word's reads U+FFFD (our probe
      // miss1, 21.12).
      const lacking = (t: TextToken): boolean =>
        t.font.missingAsText === true &&
        [...t.text].some((ch) => t.font.parsed.glyphForCodepoint(ch.codePointAt(0)!) === 0);
      // …and so is a symbol font's code drawn as what it reads as, where the
      // token keeps the code (`writtenAs`, under 'libreoffice'): LibreOffice's
      // PDF names each by its code (our probe sym1, 21.12).
      // …and so is a stacked letter, by the word it begins or as nothing.
      const written = (t: TextToken): string | undefined =>
        t.readsAs ??
        (t.writtenAs !== undefined && [...t.writtenAs].length === [...t.text].length
          ? t.writtenAs
          : undefined);
      // A symbol font's blank (U+F020) is a space, and named by its code too.
      const shaped = (t: (typeof line.tokens)[number] | undefined): t is TextToken =>
        t?.kind === 'text' &&
        t.tab !== true &&
        (written(t) !== undefined ||
          (!t.isSpace &&
            (apart || t.font.boxes === true || t.font.measure.clustered(t.text) || lacking(t))));
      for (let i = 0; i < tokens.length; i++) {
        if (!shaped(tokens[i])) continue;
        let j = i;
        let text = '';
        // A bullet drawn as a box keeps its code, which names no character
        // either: it is read as the bullet a private-use code is everywhere.
        // Any other box with a symbol font's code is no character at all:
        // U+FFFD, as Word's PDF reads a face's missing glyph, in a text face
        // and in a symbol face alike (Symbol's at byte 80, where Word reads
        // `€`; our probe wsym3, 16.12).
        // A bidi mark the face leaves undrawn is not read back either.
        for (let t = tokens[j]; shaped(t); t = tokens[++j]) {
          const read =
            written(t) ??
            (t.font.boxes !== true
              ? t.text
              : t.listMarker === true
                ? t.text.replace(/[\uE000-\uF8FF]/gu, '•')
                : t.text.replace(/[\uF020-\uF0FF]/gu, '\uFFFD'));
          text +=
            t.font.bidiMarks === 'word'
              ? read.replace(/[\u200E\u200F\u061C\u202A-\u202E]/gu, '')
              : t.font.bidiMarks === 'libreoffice'
                ? read.replace(/[\u200E\u200F\u202A-\u202E]/gu, '')
                : read;
        }
        let hex = '';
        for (const b of unicodeString(text).bytes) hex += b.toString(16).padStart(2, '0');
        open[i] = `/Span <</ActualText <${hex.toUpperCase()}>>> BDC`;
        close[j - 1] = true;
        i = j - 1;
      }
      return { open, close };
    };

    // §17.3.2.32 — a run's own background, painted behind its glyphs before
    // anything else on the line. Same shape as the highlight below, but each
    // run carries its own colour; runs that share one are painted together.
    if (line.tokens.some((t) => t.kind === 'text' && runBackgroundHex(t.resolvedRun))) {
      if (inBT) {
        out.push('ET');
        inBT = false;
      }
      const shAscent = Math.max(lineFs, line.mathAscentPt ?? 0);
      const shDescent = Math.max(lineFs * 0.2, line.mathDescentPt ?? 0);
      out.push('q');
      let sx: number = originX;
      let painted = '';
      for (const tok of drawnTokens) {
        const w = tok.widthPt + (tok.kind === 'text' && tok.isSpace ? extraPerSpace : 0);
        const hex = tok.kind === 'text' ? runBackgroundHex(tok.resolvedRun) : undefined;
        if (hex !== undefined) {
          if (hex !== painted) {
            if (painted !== '') out.push('f');
            const [sr, sg, sb] = hexToRgb01(hex);
            out.push(`${formatNumber(sr)} ${formatNumber(sg)} ${formatNumber(sb)} rg`);
            painted = hex;
          }
          out.push(
            `${formatNumber(sx)} ${formatNumber(baselineY - shDescent)} ` +
              `${formatNumber(w)} ${formatNumber(shAscent + shDescent)} re`,
          );
        }
        sx += w;
      }
      if (painted !== '') out.push('f');
      out.push('Q');
    }

    // Comment-range highlight (CM2c): a soft fill behind highlighted tokens.
    // Path ops can't sit inside a text object, so close BT first; the text
    // emit below reopens it. Gated on a highlight being present, so every line
    // in a document with no comment ranges emits byte-identically.
    if (line.tokens.some((t) => t.kind === 'text' && t.highlight === true)) {
      if (inBT) {
        out.push('ET');
        inBT = false;
      }
      const hlAscent = Math.max(lineFs, line.mathAscentPt ?? 0);
      const hlDescent = Math.max(lineFs * 0.2, line.mathDescentPt ?? 0);
      const [hr, hg, hb] = hexToRgb01('fff3a3');
      out.push('q');
      out.push(`${formatNumber(hr)} ${formatNumber(hg)} ${formatNumber(hb)} rg`);
      let hx: number = originX;
      for (const tok of drawnTokens) {
        const w = tok.widthPt + (tok.kind === 'text' && tok.isSpace ? extraPerSpace : 0);
        if (tok.kind === 'text' && tok.highlight === true) {
          out.push(
            `${formatNumber(hx)} ${formatNumber(baselineY - hlDescent)} ` +
              `${formatNumber(w)} ${formatNumber(hlAscent + hlDescent)} re`,
          );
        }
        hx += w;
      }
      out.push('f');
      out.push('Q');
    }

    // §17.3.2.40 `w:u` / §17.3.2.9 `w:strike` — decoration is a path, not a
    // glyph, so like the highlight above it is drawn with the text object
    // closed. Trailing spaces are decorated too, which is what a run of them
    // under an underline is for. Gated on a decorated token being present, so
    // a document with none emits byte-identically.
    if (line.tokens.some(isDecorated)) {
      if (inBT) {
        out.push('ET');
        inBT = false;
      }
      out.push('q');
      let dx: number = originX;
      // Where the underline the token continues began, and its kind: Word
      // starts each underlined run's pattern again (Line.wordUnderlines).
      let stretchX: number = originX;
      let stretchStyle: string | undefined;
      for (const tok of drawnTokens) {
        const w = tok.widthPt + (tok.kind === 'text' && tok.isSpace ? extraPerSpace : 0);
        const ruled = isDecorated(tok) ? tok.resolvedRun.underline : 'none';
        if (ruled === 'none') stretchStyle = undefined;
        else if (ruled !== stretchStyle) {
          stretchStyle = ruled;
          stretchX = dx;
        }
        if (isDecorated(tok)) {
          const thickness = Math.max(0.4, tok.fontSizePt * 0.06);
          const paint = (hex: string): void => {
            const [r, g, b] = hexToRgb01(hex);
            out.push(`${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)} rg`);
          };
          paint(tok.resolvedRun.colorHex);
          const seen = ruleAlphas(tok.resolvedRun);
          const stateOf = (alpha: number): string | undefined =>
            alphaStateNames?.get(Math.round(alpha * 1000) / 1000);
          // §17.18.99 `words` rules the words and leaves the spaces bare (u1).
          if (
            tok.resolvedRun.underline !== 'none' &&
            seen.under > 0 &&
            !(tok.resolvedRun.underline === 'words' && tok.isSpace)
          ) {
            const state = stateOf(seen.under);
            if (state !== undefined) out.push('q', `/${state} gs`);
            // §17.3.2.40 — the rule carries its own colour when the run gives
            // it one; the strike below always takes the text's.
            if (tok.resolvedRun.underlineColorHex) paint(tok.resolvedRun.underlineColorHex);
            // §17.18.99 — the style says how the rule is drawn, not just that
            // it is: a `thick` one is twice the weight and a `double` is two.
            // fdo56679.docx rules its sentence thick and red and we drew the
            // hairline every other style got.
            const style = tok.resolvedRun.underline;
            const word = line.wordUnderlines === true;
            // Word sets a plain rule where the face's post table says.
            const plain = word
              ? wordPlainUnderline(style, tok.font.parsed, tok.fontSizePt)
              : undefined;
            const t = plain?.depthPt ?? (isHeavyUnderline(style) ? thickness * 2 : thickness);
            const y = baselineY - (plain?.dropPt ?? tok.fontSizePt * 0.12) - t;
            const dashed = word ? wordUnderlineDash(style) : underlineDash(style, t);
            if (word && isWavyUnderline(style)) {
              // Word's wave, a band as high as a plain rule is deep, from the
              // stretch's start (underlineWaveHalves).
              const [r, g, b] = hexToRgb01(
                tok.resolvedRun.underlineColorHex ?? tok.resolvedRun.colorHex,
              );
              out.push(`${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)} RG`);
              out.push(`${style === 'wavyHeavy' ? '0.96' : '0.24'} w`);
              const top = baselineY - tok.fontSizePt * 0.12;
              for (const [sx, sy, ax, ay, bx, by, ex, ey] of underlineWaveHalves(
                stretchX,
                dx,
                dx + w,
                top,
                -thickness,
                style,
              )) {
                out.push(
                  `${formatNumber(sx)} ${formatNumber(sy)} m ${formatNumber(ax)} ${formatNumber(ay)} ` +
                    `${formatNumber(bx)} ${formatNumber(by)} ${formatNumber(ex)} ${formatNumber(ey)} c S`,
                );
              }
            } else if (dashed) {
              // A pattern has to be STROKED — a filled rectangle has no dash.
              // Word's runs on from the start of its stretch.
              const period = dashed.reduce((sum, n) => sum + n, 0);
              const phase = word ? (dx - stretchX) % period : 0;
              out.push(`${formatNumber(t)} w`);
              out.push(
                `[${dashed.map((n) => formatNumber(n)).join(' ')}] ${formatNumber(phase)} d`,
              );
              const [r, g, b] = hexToRgb01(
                tok.resolvedRun.underlineColorHex ?? tok.resolvedRun.colorHex,
              );
              out.push(`${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)} RG`);
              out.push(
                `${formatNumber(dx)} ${formatNumber(y + t / 2)} m ` +
                  `${formatNumber(dx + w)} ${formatNumber(y + t / 2)} l S`,
              );
              out.push('[] 0 d');
            } else {
              out.push(
                `${formatNumber(dx)} ${formatNumber(y)} ` +
                  `${formatNumber(w)} ${formatNumber(t)} re f`,
              );
              // The second rule of a `double`, a rule's width below the first.
              if (style === 'double') {
                out.push(
                  `${formatNumber(dx)} ${formatNumber(y - t * 2)} ` +
                    `${formatNumber(w)} ${formatNumber(t)} re f`,
                );
              }
            }
            if (tok.resolvedRun.underlineColorHex) paint(tok.resolvedRun.colorHex);
            if (state !== undefined) out.push('Q');
          }
          if (tok.resolvedRun.strike && seen.through > 0) {
            // Through the letters, raised or lowered as they are.
            const y = baselineY + (tok.risePt ?? 0) + tok.fontSizePt * 0.26;
            const state = stateOf(seen.through);
            if (state !== undefined) out.push('q', `/${state} gs`);
            out.push(
              `${formatNumber(dx)} ${formatNumber(y)} ` +
                `${formatNumber(w)} ${formatNumber(thickness)} re f`,
            );
            if (state !== undefined) out.push('Q');
          }
        }
        dx += w;
      }
      out.push('Q');
    }

    // A super/subscript draws off the baseline, so the line can no longer be
    // one Tm and a run of Tj — each token needs its own placement.
    const hasRise = line.tokens.some((t) => t.kind === 'text' && t.risePt !== undefined);
    // ISO 32000-1 §9.4.2 — a faked italic is a SHEAR of the text matrix, and
    // the matrix is per token, so a line carrying one takes the placed path
    // exactly as a superscript does.
    const hasFauxItalic = line.tokens.some(
      (t) => t.kind === 'text' && t.synthetic?.italic === true,
    );
    // §20.1.9.10 — WordArt. Every glyph sits at its own point on the warp's
    // curve, where the two edges are their own distance apart and running at
    // their own slope, so no two glyphs share a text matrix: each is placed,
    // scaled and sheared on its own. Set flat, tdf114848's eight bent words
    // were eight straight ones a third of the size.
    const warp = cmd.warp;
    if (warp) {
      if (!inBT) {
        out.push('BT');
        inBT = true;
      }
      // The warp's matrix works in the page's top-left frame; PDF's is y-up, so
      // the two terms that carry y flip and the origin reflects.
      const placeGlyph = (m: readonly [number, number, number, number, number, number]) =>
        `${formatNumber(m[0])} ${formatNumber(-m[1])} ${formatNumber(m[2])} ` +
        `${formatNumber(-m[3])} ${formatNumber(m[4])} ${formatNumber(H - m[5])} Tm`;
      const at = actualText(line.tokens, true);
      let cursor: number = originX;
      for (let ti = 0; ti < line.tokens.length; ti++) {
        const tok = line.tokens[ti]!;
        if (tok.kind !== 'text' || tok.isSpace) {
          cursor += tok.widthPt;
          continue;
        }
        switchFontIfNeeded(tok);
        const baseline = cmd.baselineY + warpDrop(warp, tok.font.parsed, tok.fontSizePt);
        if (at.open[ti]) out.push(at.open[ti] ?? '');
        // The scripts of India go onto the curve as the shaper set them, glyph
        // by glyph in its order, and the word stays bracketed with the text it
        // was written as.
        if (tok.font.measure.clustered(tok.text)) {
          const glyphs = warpGlyphRun(
            warp,
            tok.font.measure.glyphRun(tok.text),
            cursor,
            tok.widthPt,
            tok.fontSizePt / tok.font.parsed.unitsPerEm,
            baseline,
          );
          // A syllable a run boundary cut: each glyph in its first character's colour.
          const colours = tok.charColorsHex;
          const sources = colours ? tok.font.measure.glyphSources(tok.text) : undefined;
          for (const g of glyphs) {
            const fill = sources
              ? fillTo(colours?.[sources[g.index]!] ?? tok.resolvedRun.colorHex)
              : undefined;
            if (fill !== undefined) out.push(fill);
            out.push(placeGlyph(g.matrix));
            out.push(shown(tok.font, `<${codeHex(g.gid)}> Tj`));
          }
          if (at.close[ti]) out.push('EMC');
          cursor += tok.widthPt;
          continue;
        }
        // Per-glyph placement drops the shaper's kerning, which the line was
        // measured WITH: the token's own glyphs are rescaled to the width it
        // was measured at, so the block still ends where the layout said.
        const chars = [...tok.text];
        const raw = chars.map((c) => tok.font.measure.textWidthPt(c, tok.fontSizePt));
        warpLetters(warp, raw, tokenStretch(tok), cursor, tok.widthPt, baseline).forEach((m, i) => {
          if (!m) return;
          out.push(placeGlyph(m));
          out.push(shown(tok.font, tok.font.measure.showText(chars[i]!)));
        });
        if (at.close[ti]) out.push('EMC');
        cursor += tok.widthPt;
      }
      return;
    }
    // A rotated line advances its glyphs along the ROTATED axis, which one text
    // matrix already does for free — but only on the single-Tm path, where the
    // advance is the font's and not one this emitter computes in page space.
    if (rotationDeg !== 0 && !hasImageToken && !hasMathToken) {
      if (!inBT) {
        out.push('BT');
        inBT = true;
      }
      const rad = (rotationDeg * Math.PI) / 180;
      const cos = formatNumber(Math.cos(rad));
      const sin = formatNumber(Math.sin(rad));
      out.push(
        `${cos} ${sin} ${formatNumber(-Math.sin(rad))} ${cos} ` +
          `${formatNumber(originX)} ${formatNumber(baselineY)} Tm`,
      );
      const at = actualText(line.tokens, rotationDeg % 90 !== 0);
      line.tokens.forEach((tok, i) => {
        if (tok.kind !== 'text') return;
        const shows = !showsNothing(tok);
        if (shows) switchFontIfNeeded(tok);
        if (at.open[i]) out.push(at.open[i] ?? '');
        if (shows) out.push(showTextOf(tok, tok.text));
        if (at.close[i]) out.push('EMC');
      });
    } else if (
      extraPerSpace !== 0 ||
      hasImageToken ||
      hasMathToken ||
      hasCheckBox ||
      hasRtl ||
      hasRise ||
      hasFauxItalic ||
      hasTab
    ) {
      // Per-token absolute positioning. Required for justify (inter-word
      // slack), inline images (text-mode exits), and BiDi (visual order
      // differs from logical order). Tokens are emitted in visual order.
      const order = visualOrder ?? line.tokens.map((_, i) => i);
      const at = actualText(order.map((i) => line.tokens[i]!));
      let x: number = originX;
      for (let oi = 0; oi < order.length; oi++) {
        const tok = line.tokens[order[oi]!]!;
        if (tok.kind === 'image') {
          flushLink();
          emitPicture(tok, x, baselineY);
          x += tok.widthPt;
          continue;
        }
        if (tok.kind === 'math') {
          flushLink();
          emitMathToken(tok, x, baselineY);
          x += tok.widthPt;
          continue;
        }
        if (tok.formCheckBox !== undefined) {
          if (inBT) {
            out.push('ET');
            inBT = false;
          }
          const frame = [1, 0, 0, 1, x, baselineY + (tok.risePt ?? 0)] as const;
          const colour = tok.resolvedRun.colorHex;
          for (const shape of formCheckBoxShapes(tok.formCheckBox, tok.widthPt, colour, frame)) {
            for (const op of emitVectorShape(shape)) out.push(op);
          }
          forgetFontAndColour();
          const tokenX0 = x;
          x += tok.widthPt;
          trackLink(tok.href, tok.anchor, order[oi]!, tok.text, tokenX0, x);
          continue;
        }
        if (!inBT) {
          out.push('BT');
          inBT = true;
        }
        const shows = !showsNothing(tok);
        if (shows) {
          switchFontIfNeeded(tok);
          // The `c` term leans the glyphs off the baseline: a fifth of the
          // height per unit of it, which is the slant a text italic carries.
          const slant = italicShear(tok.synthetic);
          out.push(
            `1 0 ${formatNumber(slant)} 1 ` +
              `${formatNumber(x)} ${formatNumber(baselineY + (tok.risePt ?? 0))} Tm`,
          );
        }
        if (at.open[oi]) out.push(at.open[oi] ?? '');
        if (shows) out.push(showToken(tok));
        if (at.close[oi]) out.push('EMC');
        const tokenX0 = x;
        x += tok.widthPt;
        if (tok.isSpace) x += extraPerSpace;
        trackLink(tok.href, tok.anchor, order[oi]!, tok.text, tokenX0, x);
      }
      endLinks();
    } else {
      if (!inBT) {
        out.push('BT');
        inBT = true;
      }
      out.push(`1 0 0 1 ${formatNumber(originX)} ${formatNumber(baselineY)} Tm`);
      const at = actualText(line.tokens);
      let x: number = originX;
      for (let i = 0; i < line.tokens.length; i++) {
        const tok = line.tokens[i]!;
        if (tok.kind !== 'text') continue; // unreachable here, but TS-narrowed
        switchFontIfNeeded(tok);
        if (at.open[i]) out.push(at.open[i] ?? '');
        out.push(showTextOf(tok, tok.text));
        if (at.close[i]) out.push('EMC');
        trackLink(tok.href, tok.anchor, i, tok.text, x, x + tok.widthPt);
        x += tok.widthPt;
      }
      endLinks();
    }
  };

  // The structure element whose line the text pass is in, where it tags one.
  let lineOwner: number | undefined;
  const openContentOf = (tags: PageTagging, structId: number): void => {
    const mcid = tags.next++;
    tags.assigned = true;
    tags.record(structId, mcid);
    out.push(`/${tags.tagFor(structId)} <</MCID ${mcid}>> BDC`);
  };
  // A picture among a paragraph's words is a figure of its own in a tagged PDF: the
  // words' content ends before it and goes on after it.
  function emitPicture(tok: ImageToken, x: number, baselineY: number): void {
    const owner = tok.altText !== undefined ? lineOwner : undefined;
    if (!tagging || owner === undefined || (tok.imageResourceName === '' && !tok.metafile)) {
      emitImageToken(tok, x, baselineY);
      return;
    }
    if (inBT) {
      out.push('ET');
      inBT = false;
    }
    out.push('EMC');
    openContentOf(tagging, tagging.pictureIn(owner, tok.altText ?? ''));
    emitImageToken(tok, x, baselineY);
    out.push('EMC');
    openContentOf(tagging, owner);
  }

  // The text pass, defined with the emitters above and RUN where it stood —
  // after everything that paints under it.
  const emitLinesPass = (): void => {
    if (lines.length === 0) return;
    if (tagging) {
      // Tagged PDF: each line is its own marked-content sequence. A body line
      // (carrying a structId) becomes /P <</MCID n>> BDC … EMC and registers its
      // MCID with the owning structure node; a line without a structId (header/
      // footer text) is a pagination artifact. The BDC/EMC bracket cleanly wraps
      // the line's own BT…ET (and any inline-image/math q…Q), which is legal —
      // marked-content brackets nest independently of BT/ET and q/Q (§14.6.1).
      for (const cmd of lines) {
        if (inBT) {
          out.push('ET');
          inBT = false;
        }
        lineOwner = cmd.structId;
        if (lineOwner !== undefined) {
          openContentOf(tagging, lineOwner);
        } else if (cmd.artifact === 'pagination') {
          out.push('/Artifact <</Type /Pagination>> BDC');
        } else {
          out.push('/Artifact BMC');
        }
        emitClipped(cmd, emitOneLine);
        // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition -- emitOneLine may leave text mode open (inBT true) via a closure; flow analysis can't track it.
        if (inBT) {
          out.push('ET');
          inBT = false;
        }
        out.push('EMC');
      }
      lineOwner = undefined;
    } else {
      out.push('BT');
      inBT = true;
      for (const cmd of lines) emitClipped(cmd, emitOneLine);
      // Ensure we exit text mode if the last line ended on an image token.
      // eslint-disable-next-line @typescript-eslint/no-unnecessary-condition -- emitOneLine toggles inBT via a closure; flow analysis can't see it and assumes it stays true.
      if (inBT) out.push('ET');
    }
  };
  const emitShape = (item: ShapeItem): void => {
    // The stored transform targets the top-left page frame; conjugating with
    // the page flip (an involution — same operation layout applied) recovers
    // the y-up CTM. The linear part negates exactly; only f re-rounds.
    const t = item.shape.transform;
    const shape: VectorShape = {
      ...item.shape,
      transform: [t[0], -t[1], t[2], -t[3], t[4], H - t[5]],
    };
    const { fillAlpha, stroke } = shape;
    const stateOf = (alpha: number | undefined): string | undefined =>
      alpha !== undefined && alpha < 1
        ? alphaStateNames?.get(Math.round(alpha * 1000) / 1000)
        : undefined;
    const pattern = gradientNames?.get(item.shape);
    if (item.clip) out.push('q', clipOp(item.clip, H));
    for (const op of shadows?.draw(item.shape, H, item.dots) ?? []) out.push(op);
    const ops =
      (screens && emitScreened(item, shape, page, screens)) ??
      emitVectorShape(
        shape,
        pattern,
        gradientMaskNames?.get(item.shape) ?? stateOf(fillAlpha),
        stateOf(stroke?.alpha),
      );
    for (const op of ops) out.push(op);
    if (item.clip) out.push('Q');
  };
  // One item of a run that paints in its own order — a picture's primitives, or
  // what the page puts behind its content. Text is set the way an inline
  // metafile's is: one run at a point.
  const emitInOrder = (item: PageItem): void => {
    if (item.type === 'shape') {
      emitShape(item);
      return;
    }
    if (item.type === 'image') {
      if (item.imageResourceName === '') return;
      out.push('q');
      if (item.clip) {
        const t = item.clip.transform;
        out.push(...emitClipPath(item.clip.paths, [t[0], -t[1], t[2], -t[3], t[4], H - t[5]]));
      }
      const state =
        item.alpha !== undefined && item.alpha < 1
          ? alphaStateNames?.get(Math.round(item.alpha * 1000) / 1000)
          : undefined;
      if (state !== undefined) out.push(`/${state} gs`);
      out.push(...paintImageBody(item, H - item.y - item.height, duotoneStateFor?.(item, H)));
      out.push(...washItems(item.wash, alphaStateNames));
      out.push('Q');
      return;
    }
    if (item.type === 'fill') {
      const [r, g, b] = hexToRgb01(item.fillColorHex);
      // In a state of its own: a line may follow it here, and is set in the
      // colour the last line left.
      out.push(
        'q',
        `${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)} rg`,
        fillPath(item, H),
        'f',
        'Q',
      );
      return;
    }
    if (item.type === 'border') {
      // A rule inside a picture — a text box's own table — strokes where the
      // picture puts it, in a state of its own: the cap and dash the border
      // pass sets for its whole batch are not in force here. Dropped, the
      // table in issue #136's text box lost its grid.
      const [r, g, b] = hexToRgb01(item.borderColorHex);
      const width = `${formatNumber(borderStrokeWidth(item))} w`;
      const state = borderStrokeState(item);
      out.push('q');
      if (item.gapColorHex !== undefined) {
        const [gr, gg, gb] = hexToRgb01(item.gapColorHex);
        out.push(
          '[] 0 d 0 J',
          width,
          `${formatNumber(gr)} ${formatNumber(gg)} ${formatNumber(gb)} RG`,
          ...borderPathOps(item, H),
          'S',
        );
      }
      // A fresh state starts solid, so a solid rule only needs its cap.
      out.push(
        state === '[] 0 d 2 J' ? '2 J' : state,
        width,
        `${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)} RG`,
        ...borderPathOps(item, H),
        'S',
        'Q',
      );
      return;
    }
    // Set with the SAME emitter the page's own text uses: a line is a line
    // wherever it paints. Written here as "the first token at a point" — which
    // is all a metafile's label ever is — a master's caption lost every word
    // after its first (WithMaster.pptx: "This" for "This text comes from the
    // Master Slide").
    emitClipped(item, emitOneLine);
    if (inBT) {
      out.push('ET');
      inBT = false;
    }
  };

  // §20.4.2.3 — what the page puts BEHIND its content paints before all of it,
  // in its own order. Riding the passes below, a slide's white backdrop landed
  // on top of the photograph the slide is made of: every shape paints after
  // every image there (corpus: tdf156808, tdf157635, tdf156856).
  if (plan.behind.length > 0) {
    if (tagging) out.push('/Artifact BMC');
    for (const item of plan.behind) emitInOrder(item);
    if (tagging) out.push('EMC');
  }

  const fills = plan.fills;
  if (fills.length > 0) {
    if (tagging) out.push('/Artifact BMC');
    out.push('q');
    let lastFill = '';
    for (const f of fills) {
      const color = f.fillColorHex;
      if (color !== lastFill) {
        const [r, g, b] = hexToRgb01(color);
        out.push(`${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)} rg`);
        lastFill = color;
      }
      out.push(fillPath(f, H));
      out.push('f');
    }
    out.push('Q');
    if (tagging) out.push('EMC');
  }

  // Block images. In tagged mode each carries its owning Figure (structId) → a
  // /Figure marked-content sequence; header/footer images are pagination
  // artifacts; anything else a bare artifact.
  // Drop images whose resource failed to embed (unsupported/corrupt) — they have
  // no XObject, so a `/<name> Do` would be a dangling reference.
  const images = plan.images.filter((c) => c.imageResourceName !== '');
  emitTaggedRuns(out, images, tagging, (img) => {
    // ISO 32000-1 §8.9.5.1 — Image XObject placement.
    // q             save graphics state
    // w 0 0 h x y cm   scale unit square to (w,h) and translate to (x,y)
    // /Im1 Do       paint the XObject
    // Q             restore
    out.push('q');
    // §20.1.8.14 — a picture FILL is clipped to the shape it fills. The stored
    // matrix is the top-left one; the page flip (an involution) recovers the
    // y-up CTM the clip is emitted under, exactly as a shape's is.
    if (img.clip) {
      const t = img.clip.transform;
      out.push(...emitClipPath(img.clip.paths, [t[0], -t[1], t[2], -t[3], t[4], H - t[5]]));
    }
    // §20.1.8.4 — a picture the document draws at less than full opacity is
    // painted through a constant-alpha state, so what stands behind it shows
    // through: a slide backed by a photograph at 70 % is a wash of it.
    const state =
      img.alpha !== undefined && img.alpha < 1
        ? alphaStateNames?.get(Math.round(img.alpha * 1000) / 1000)
        : undefined;
    if (state !== undefined) out.push(`/${state} gs`);
    out.push(...paintImageBody(img, H - img.y - img.height, duotoneStateFor?.(img, H)));
    out.push(...washItems(img.wash, alphaStateNames));
    out.push('Q');
  });

  const borders = plan.borders;
  if (borders.length > 0) {
    if (tagging) out.push('/Artifact BMC');
    out.push('q');
    // ISO 32000-1 §8.4.3.3 cap style 2 — a projecting square end, half the line
    // width past each endpoint. Each cell edge is stroked as its own segment, so
    // with the initial butt cap two collinear segments MEET rather than overlap:
    // 56295.xlsx shows a lighter pixel at every cell boundary that lands
    // mid-pixel, and all four corners of a boxed range are left unpainted where
    // the horizontal rule stops short of the vertical one. LibreOffice reaches
    // the same result by overshooting each run by exactly half a width.
    out.push('2 J');
    let lastWidth = -1;
    let lastStroke = '';
    let lastStrokeState = '[] 0 d 2 J';
    const setState = (state: string): void => {
      if (state === lastStrokeState) return;
      out.push(state);
      lastStrokeState = state;
    };
    const setColor = (color: string): void => {
      if (color === lastStroke) return;
      const [r, g, bl] = hexToRgb01(color);
      out.push(`${formatNumber(r)} ${formatNumber(g)} ${formatNumber(bl)} RG`);
      lastStroke = color;
    };
    // Each rule of a `double` takes a third of the declared width.
    const setWidth = (b: BorderItem): void => {
      const strokeW = borderStrokeWidth(b);
      if (strokeW === lastWidth) return;
      out.push(`${formatNumber(strokeW)} w`);
      lastWidth = strokeW;
    };
    for (const b of borders) {
      // A paragraph's patterned rule has its gaps painted first, white, as
      // Word paints them (BorderItem.gapColorHex).
      if (b.gapColorHex !== undefined) {
        setState('[] 0 d 0 J');
        setWidth(b);
        setColor(b.gapColorHex);
        out.push(...borderPathOps(b, H), 'S');
      }
      // §18.18.3 names line PATTERNS, not just weights, and ISO 32000-1 §8.4.3.6
      // is where they belong. 57423.xlsx rules a whole band `dashed` and we drew
      // twelve continuous edges. The projecting cap set above would lengthen
      // every dash by half a width at each end and close the gaps, so a
      // patterned rule reverts to the butt cap §8.4.3.3 starts with, as does a
      // rule laid out end to end (BorderItem.exactEnds).
      setState(borderStrokeState(b));
      setWidth(b);
      setColor(b.borderColorHex);
      out.push(...borderPathOps(b, H));
      out.push('S');
    }
    out.push('Q');
    if (tagging) out.push('EMC');
  }

  // Vector shapes (DrawingML §20). Each shape is a self-contained q…cm…Q block
  // (emitVectorShape). Drawn after table fills/images/borders but before the
  // text pass, so both body text and the shape's own text (emitted as 'line'
  // commands) land on top of shape fills. In tagged mode a shape/chart carries
  // its Figure structId → /Figure marked content (contiguous chart shapes share
  // one MCID); decorative shapes fall back to a bare artifact.
  const shapes = plan.shapes;
  emitTaggedRuns(out, shapes, tagging, emitShape);

  // A PICTURE paints in its OWN order: a metafile writes a label, lays a panel
  // over it and writes the label again as its own shadow, so the buried copy
  // must stay buried. Each item is marked as the passes mark theirs, as a part
  // of its figure where it has one: a group whose members cover each other's
  // words paints here too, and its words are not decoration.
  for (const run of plan.pictures) emitTaggedRuns(out, run, tagging, emitInOrder);

  // §19.3.1 — and a page that states its own order paints in it, kind by kind
  // ignored. A slide's shape tree IS that order. Tagged, each item is marked as
  // the shape pass marks its own (a figure's part, or an artifact): a floating
  // text box paints here with its table's shading and rules, and left
  // unmarked they were content outside any marked sequence (ISO 32000-1
  // §14.8.2.2), which PDF/UA does not allow.
  for (const run of plan.ordered) emitTaggedRuns(out, run, tagging, emitInOrder);

  emitLinesPass();

  return { content: encoder.encode(out.join('\n')), links };
}

/**
 * A shape's fill that lets something through, painted as dots (PDF/A-1): its
 * colour or its gradient through a one-bit mask, cut to its outline.
 *
 * @param item    The shape as it lies on the page.
 * @param shape   The same, its transform in the page's y-up frame.
 * @param page    The page.
 * @param screens The document's screens.
 * @returns The operators, or `undefined` for a shape that is solid.
 */
function emitScreened(
  item: ShapeItem,
  shape: VectorShape,
  page: LaidOutPage,
  screens: DotScreens,
): Array<string> | undefined {
  if (!isSeeThrough(shape)) return undefined;
  const { fillAlpha = 1, fillColorHex, fillGradient } = shape;
  const bounds = pageItemBounds(item);
  const box = {
    x0: Math.max(0, bounds.x0),
    y0: Math.max(0, page.height - bounds.y1),
    x1: Math.min(page.width, bounds.x1),
    y1: Math.min(page.height, page.height - bounds.y0),
  };
  if (box.x0 >= box.x1 || box.y0 >= box.y1) return [];
  const dots = item.dots ?? 0;
  const field = fillGradient && gradientField(item.shape, fillGradient);
  const fades = fillGradient?.stops.some((s) => (s.alpha ?? 1) < 1) === true;
  const layers = field
    ? screens.shaded(
        box,
        (x, y) => {
          const point = field(x, page.height - y);
          return fades ? point : { ...point, alpha: fillAlpha };
        },
        dots,
      )
    : [{ colorHex: fillColorHex ?? '000000', screen: screens.over(fillAlpha, box, dots) }];
  return [
    'q',
    ...emitClipPath(shape.paths, shape.transform),
    ...layers.flatMap(({ colorHex, screen }) => {
      const [r, g, b] = hexToRgb01(colorHex);
      return [
        `${formatNumber(r)} ${formatNumber(g)} ${formatNumber(b)} rg`,
        ...placeScreen(screen),
      ];
    }),
    'Q',
  ];
}

/** Whether a shape's fill lets something through. */
function isSeeThrough({ fillAlpha = 1, fillGradient }: VectorShape): boolean {
  return fillAlpha < 1 || fillGradient?.stops.some((s) => (s.alpha ?? 1) < 1) === true;
}

/** The operators that draw a screen in the colour that is set, and leave the frame as it was. */
function placeScreen(screen: PlacedScreen): Array<string> {
  const { resourceName, x, y, width, height } = screen;
  return [
    'q',
    `${formatNumber(width)} 0 0 ${formatNumber(height)} ${formatNumber(x)} ${formatNumber(y)} cm`,
    `/${resourceName} Do`,
    'Q',
  ];
}

/** A text token carrying underline or strikethrough. */
const isDecorated = (tok: TextLineItem['line']['tokens'][number]): tok is TextToken =>
  tok.kind === 'text' && (tok.resolvedRun.underline !== 'none' || tok.resolvedRun.strike);

/** The opacities of a line's letters that let something through. Letters not filled at all need none. */
function textAlphas(item: TextLineItem): Array<number> {
  return item.line.tokens.flatMap((t) => {
    const alpha = t.kind === 'text' ? (t.resolvedRun.textAlpha ?? 1) : 1;
    return alpha > 0 && alpha < 1 ? [alpha] : [];
  });
}

/**
 * The path that makes a line's or a shape's cut the clipping one (ISO 32000-1
 * §8.5.4): a rectangle, or its four corners where it stands askew.
 *
 * @param clip The cut, top-left frame.
 * @param H    The page's height, for the flip.
 * @returns The path and its operators.
 */
function clipOp(clip: NonNullable<TextLineItem['clip']>, H: number): string {
  if (clip.turnDeg === undefined) {
    return `${formatNumber(clip.x)} ${formatNumber(H - clip.y - clip.height)} ${formatNumber(clip.width)} ${formatNumber(clip.height)} re W n`;
  }
  const rad = (clip.turnDeg * Math.PI) / 180;
  const cx = clip.x + clip.width / 2;
  const cy = H - clip.y - clip.height / 2;
  const corner = (dx: number, dy: number): string =>
    `${formatNumber(cx + dx * Math.cos(rad) - dy * Math.sin(rad))} ` +
    formatNumber(cy + dx * Math.sin(rad) + dy * Math.cos(rad));
  const [w, h] = [clip.width / 2, clip.height / 2];
  return `${corner(-w, -h)} m ${corner(w, -h)} l ${corner(w, h)} l ${corner(-w, h)} l h W n`;
}

/**
 * The operators that put an image XObject in a box — ISO 32000-1 §8.9.5.1: the
 * unit square scaled to the box and moved to `(x, y)`, its bottom-left corner.
 *
 * A `a:srcRect` crop (§20.1.8.55) cuts edges off the SOURCE and fits what is
 * left to the same box, so the picture is drawn larger than the box and the box
 * is made a clipping path. Ignored, ImageCrop.docx drew the whole mountain
 * where LibreOffice shows the peak.
 *
 * @returns The content-stream lines, to be pushed between `q` and the `Do`.
 */
function placeImage(
  x: number,
  y: number,
  width: number,
  height: number,
  crop: ImageCrop | undefined,
  rotationDeg?: number,
  flipH?: boolean,
  flipV?: boolean,
): Array<string> {
  const cm = (w: number, h: number, ox: number, oy: number): string =>
    `${formatNumber(w)} 0 0 ${formatNumber(h)} ${formatNumber(ox)} ${formatNumber(oy)} cm`;
  // §20.1.7.6 — a picture turned in its frame turns about the frame's CENTRE,
  // and the clip and scale below then work in the turned frame exactly as they
  // do in an upright one. DrawingML measures clockwise, PDF counter-clockwise.
  const spin = rotationDeg
    ? [rotateAboutCm(x + width / 2, y + height / 2, -rotationDeg)]
    : ([] as Array<string>);
  // §20.1.7.6 `@flipH`/`@flipV` — mirrored about the same centre, before the
  // box is filled, so everything after it works in the mirrored frame.
  if (flipH === true || flipV === true) {
    const sx = flipH === true ? -1 : 1;
    const sy = flipV === true ? -1 : 1;
    spin.push(
      `${formatNumber(sx)} 0 0 ${formatNumber(sy)} ` +
        `${formatNumber(sx === -1 ? 2 * x + width : 0)} ` +
        `${formatNumber(sy === -1 ? 2 * y + height : 0)} cm`,
    );
  }
  if (!crop) return [...spin, cm(width, height, x, y)];
  const kept = { w: 1 - crop.left - crop.right, h: 1 - crop.top - crop.bottom };
  // The full picture at the scale that makes its kept part fill the box, moved
  // so that part lands ON the box: left by the cut-away left edge, and down by
  // the cut-away BOTTOM one (PDF's y runs up, DrawingML's crop runs down).
  const full = { w: width / kept.w, h: height / kept.h };
  return [
    ...spin,
    `${formatNumber(x)} ${formatNumber(y)} ${formatNumber(width)} ${formatNumber(height)} re`,
    'W',
    'n',
    cm(full.w, full.h, x - crop.left * full.w, y - crop.bottom * full.h),
  ];
}

/** A `cm` that turns the frame `deg` counter-clockwise about `(cx, cy)`. */
function rotateAboutCm(cx: number, cy: number, deg: number): string {
  const rad = (deg * Math.PI) / 180;
  const c = Math.cos(rad);
  const s = Math.sin(rad);
  return (
    `${formatNumber(c)} ${formatNumber(s)} ${formatNumber(-s)} ${formatNumber(c)} ` +
    `${formatNumber(cx - cx * c + cy * s)} ${formatNumber(cy - cx * s - cy * c)} cm`
  );
}

function hexToRgb01(hex: string): readonly [number, number, number] {
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  return [r, g, b];
}

function formatNumber(n: number): string {
  if (Number.isInteger(n)) return String(n);
  return n.toFixed(3).replace(/0+$/, '').replace(/\.$/, '');
}

/**
 * Per-page tagging state threaded into `emitPageContent` when emitting a tagged
 * PDF (ISO 32000-1 §14.7).
 */
export interface PageTagging {
  /** The running MCID counter, reset per page. */
  next: number;
  /** Whether any tagged marked content was emitted (so the page gets `/StructParents`). */
  assigned: boolean;
  /** Tie an assigned MCID back to its structure node. */
  record: (structId: number, mcid: number) => void;
  /**
   * The marked-content tag for a structure node — its structure type, so the
   * `BDC` tag matches the `StructElem` `/S` (§14.7.2: a heading is `/H1`, a
   * cell's paragraph `/P`, …), not a hardcoded `/P`.
   */
  tagFor: (structId: number) => string;
  /** The `Figure` a picture is in a line of a structure node, made for it. */
  pictureIn: (structId: number, altText: string) => number;
}

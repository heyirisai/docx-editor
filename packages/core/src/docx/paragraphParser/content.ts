/**
 * Paragraph inline-content parsers.
 *
 * Walks a w:p element's children and produces a `ParagraphContent[]`. Owns
 * the field state machine (`<w:fldChar>` begin/separate/end), tracked-change
 * wrappers (ins / del / moveFrom / moveTo), SDTs, math, hyperlinks, bookmarks,
 * comment ranges, and the rendered-page-break detector consumed by the main
 * paragraph orchestrator.
 */

import type {
  ParagraphContent,
  ParagraphFormatting,
  ParagraphPropertyChange,
  Run,
  Hyperlink,
  BookmarkStart,
  BookmarkEnd,
  SimpleField,
  ComplexField,
  FieldType,
  Theme,
  RelationshipMap,
  MediaFile,
  InlineSdt,
  Insertion,
  Deletion,
  MoveFrom,
  MoveTo,
  TrackedChangeInfo,
  MathEquation,
} from '../../types/document';
import type { StyleMap } from '../styleParser';
import type { NumberingMap } from '../numberingParser';
import {
  findChild,
  findChildren,
  getAttribute,
  getChildElements,
  elementToXml,
  type XmlElement,
} from '../xmlParser';
import type { RunContent } from '../../types/content';
import { parseRun } from '../runParser';
import { parseHyperlink as parseHyperlinkFromModule } from '../hyperlinkParser';
import {
  parseBookmarkStart as parseBookmarkStartFromModule,
  parseBookmarkEnd as parseBookmarkEndFromModule,
} from '../bookmarkParser';
import { parseParagraphProperties } from './properties';
import { parseSdtProperties } from '../sdtProperties';
import { buildLegacyFormFieldSdt, findFfDataElement } from '../legacyFormField';

/**
 * Extract plain text from a math element (recursive text content extraction)
 */
function extractMathText(el: XmlElement): string {
  let text = '';
  if (el.type === 'text' && typeof el.text === 'string') {
    return el.text;
  }
  if (el.elements) {
    for (const child of el.elements) {
      // m:t elements contain the actual math text
      const childName = child.name?.replace(/^.*:/, '') ?? '';
      if (childName === 't' && child.elements) {
        for (const t of child.elements) {
          if (t.type === 'text' && typeof t.text === 'string') {
            text += t.text;
          }
        }
      } else {
        text += extractMathText(child);
      }
    }
  }
  return text;
}

// ============================================================================
// RENDERED PAGE BREAK DETECTION
// ============================================================================

/**
 * Get the local name of an element (without namespace prefix)
 */
function getLocalName(name: string | undefined): string {
  if (!name) return '';
  const colonIndex = name.indexOf(':');
  return colonIndex >= 0 ? name.substring(colonIndex + 1) : name;
}

/**
 * Walks a paragraph (and recurses through inline wrappers like hyperlink,
 * smartTag, sdt, fldSimple, ins, del) looking for the first piece of visible
 * run content. Returns true when a `<w:lastRenderedPageBreak/>` precedes
 * that visible content — i.e. Word recorded a page break before this
 * paragraph. Also returns true on a leading hard `<w:br w:type="page"/>`
 * placed before any visible content.
 */
export function paragraphStartsWithRenderedPageBreak(node: XmlElement): boolean {
  // Wrappers that just contain runs at this layer; recurse into them.
  const inlineWrappers = new Set([
    'hyperlink',
    'smartTag',
    'sdt',
    'sdtContent',
    'fldSimple',
    'customXml',
    'ins',
    'del',
    'moveFrom',
    'moveTo',
  ]);
  // Sub-paragraph markers that don't carry visible content; skip past them.
  const nonContentMarkers = new Set([
    'pPr',
    'proofErr',
    'bookmarkStart',
    'bookmarkEnd',
    'commentRangeStart',
    'commentRangeEnd',
    'commentReference',
    'permStart',
    'permEnd',
    'rsidR',
  ]);
  // Run children that count as visible content (cursor renders something).
  const visibleRunContent = new Set([
    't',
    'tab',
    'br',
    'cr',
    'sym',
    'drawing',
    'pict',
    'object',
    'softHyphen',
    'noBreakHyphen',
    'fldChar',
    'instrText',
    'pgNum',
    'separator',
    'continuationSeparator',
    'footnoteRef',
    'endnoteRef',
    'footnoteReference',
    'endnoteReference',
    'ptab',
    'monthShort',
    'monthLong',
    'yearShort',
    'yearLong',
    'dayShort',
    'dayLong',
  ]);

  type Result = 'forced' | 'visible' | 'continue';
  let sawRenderedPageBreak = false;

  function visit(el: XmlElement): Result {
    for (const child of getChildElements(el)) {
      const childName = getLocalName(child.name);
      if (nonContentMarkers.has(childName)) continue;
      if (childName === 'lastRenderedPageBreak') {
        sawRenderedPageBreak = true;
        continue;
      }

      if (childName === 'r') {
        for (const runChild of getChildElements(child)) {
          const runChildName = getLocalName(runChild.name);
          if (runChildName === 'rPr') continue;
          if (runChildName === 'lastRenderedPageBreak') {
            sawRenderedPageBreak = true;
            continue;
          }
          if (runChildName === 'br' && getAttribute(runChild, 'w', 'type') === 'page') {
            // A hard page break is itself a forced break — mark unconditionally.
            return 'forced';
          }
          if (visibleRunContent.has(runChildName)) {
            return 'visible';
          }
        }
        // Empty run (only rPr or skipped markers) — keep scanning siblings.
        continue;
      }

      if (inlineWrappers.has(childName)) {
        const r = visit(child);
        if (r !== 'continue') return r;
        continue;
      }

      // Anything else (an unexpected sub-element) is treated as a stop —
      // we can't know whether to count it as visible content.
      return 'continue';
    }
    return 'continue';
  }

  const outcome = visit(node);
  if (outcome === 'forced') return true;
  if (outcome === 'visible') return sawRenderedPageBreak;
  return false;
}

// ============================================================================
// TRACKED CHANGE PARSING
// ============================================================================

type TrackedChangeParseContext = 'default' | 'deletion';

function replaceLocalName(name: string | undefined, localName: string): string {
  if (!name) {
    return `w:${localName}`;
  }
  const colonIndex = name.indexOf(':');
  if (colonIndex < 0) {
    return localName;
  }
  return `${name.substring(0, colonIndex + 1)}${localName}`;
}

function normalizeDeletionContentElement(node: XmlElement): XmlElement {
  if (node.type !== 'element') {
    return node;
  }

  const localName = getLocalName(node.name);
  let mappedName = node.name;

  if (localName === 'delText') {
    mappedName = replaceLocalName(node.name, 't');
  } else if (localName === 'delInstrText') {
    mappedName = replaceLocalName(node.name, 'instrText');
  }

  return {
    ...node,
    name: mappedName,
    elements: node.elements?.map(normalizeDeletionContentElement),
  };
}

function parseTrackedChangeInfo(node: XmlElement): TrackedChangeInfo {
  const rawId = getAttribute(node, 'w', 'id');
  const parsedId = rawId ? parseInt(rawId, 10) : 0;
  const rawAuthor = getAttribute(node, 'w', 'author');
  const rawDate = getAttribute(node, 'w', 'date');
  const author = rawAuthor?.trim() ?? '';
  const date = rawDate?.trim() ?? '';

  return {
    id: Number.isInteger(parsedId) && parsedId >= 0 ? parsedId : 0,
    author: author.length > 0 ? author : 'Unknown',
    date: date.length > 0 ? date : undefined,
  };
}

function parsePropertyChangeInfo(node: XmlElement): ParagraphPropertyChange['info'] {
  // `CT_PPrChange` extends `CT_TrackChange` (wml.xsd:803,920); the schema does
  // NOT add a `w:rsid` attribute group. Earlier code parsed and round-tripped
  // it, but emitting it on `<w:pPrChange>` is schema-invalid. Drop on parse so
  // a round-trip can never re-emit it.
  return parseTrackedChangeInfo(node);
}

export function parseParagraphPropertyChanges(
  pPr: XmlElement | null,
  theme: Theme | null,
  styles: StyleMap | null,
  currentFormatting: ParagraphFormatting | undefined
): ParagraphPropertyChange[] | undefined {
  if (!pPr) return undefined;

  const changes = findChildren(pPr, 'w', 'pPrChange')
    .map((changeElement): ParagraphPropertyChange => {
      const previousPPr = findChild(changeElement, 'w', 'pPr');
      return {
        type: 'paragraphPropertyChange',
        info: parsePropertyChangeInfo(changeElement),
        previousFormatting: parseParagraphProperties(previousPPr, theme, styles ?? undefined),
        currentFormatting,
      };
    })
    .filter((change) => change.previousFormatting || change.currentFormatting);

  return changes.length > 0 ? changes : undefined;
}

// ============================================================================
// HYPERLINK / BOOKMARK / FIELD WRAPPERS
// ============================================================================

/**
 * Parse hyperlink element (w:hyperlink)
 *
 * Delegates to hyperlinkParser module which resolves URLs via relationships.
 */
function parseHyperlink(
  node: XmlElement,
  rels: RelationshipMap | null,
  styles: StyleMap | null,
  theme: Theme | null,
  media: Map<string, MediaFile> | null
): Hyperlink {
  return parseHyperlinkFromModule(node, rels, styles, theme, media);
}

/**
 * Parse bookmark start (w:bookmarkStart)
 * Delegates to bookmarkParser module.
 */
function parseBookmarkStart(node: XmlElement): BookmarkStart {
  return parseBookmarkStartFromModule(node);
}

/**
 * Parse bookmark end (w:bookmarkEnd)
 * Delegates to bookmarkParser module.
 */
function parseBookmarkEnd(node: XmlElement): BookmarkEnd {
  return parseBookmarkEndFromModule(node);
}

/**
 * Parse field type from instruction string
 */
function parseFieldType(instruction: string): FieldType {
  // Extract the field name (first word)
  const match = instruction.trim().match(/^\\?([A-Z]+)/i);
  if (!match) return 'UNKNOWN';

  const fieldName = match[1].toUpperCase();

  const knownFields: FieldType[] = [
    'PAGE',
    'NUMPAGES',
    'NUMWORDS',
    'NUMCHARS',
    'DATE',
    'TIME',
    'CREATEDATE',
    'SAVEDATE',
    'PRINTDATE',
    'AUTHOR',
    'TITLE',
    'SUBJECT',
    'KEYWORDS',
    'COMMENTS',
    'FILENAME',
    'FILESIZE',
    'TEMPLATE',
    'DOCPROPERTY',
    'DOCVARIABLE',
    'REF',
    'PAGEREF',
    'NOTEREF',
    'HYPERLINK',
    'TOC',
    'TOA',
    'INDEX',
    'SEQ',
    'STYLEREF',
    'AUTONUM',
    'AUTONUMLGL',
    'AUTONUMOUT',
    'IF',
    'MERGEFIELD',
    'NEXT',
    'NEXTIF',
    'ASK',
    'SET',
    'QUOTE',
    'INCLUDETEXT',
    'INCLUDEPICTURE',
    'SYMBOL',
    'ADVANCE',
    'EDITTIME',
    'REVNUM',
    'SECTION',
    'SECTIONPAGES',
    'USERADDRESS',
    'USERNAME',
    'USERINITIALS',
  ];

  if (knownFields.includes(fieldName as FieldType)) {
    return fieldName as FieldType;
  }

  return 'UNKNOWN';
}

/**
 * Parse simple field (w:fldSimple)
 */
function parseSimpleField(
  node: XmlElement,
  styles: StyleMap | null,
  theme: Theme | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null
): SimpleField {
  const instruction = getAttribute(node, 'w', 'instr') ?? '';
  const fieldType = parseFieldType(instruction);

  const field: SimpleField = {
    type: 'simpleField',
    instruction,
    fieldType,
    content: [],
  };

  // Check for fldLock
  const fldLock = getAttribute(node, 'w', 'fldLock');
  if (fldLock === '1' || fldLock === 'true') {
    field.fldLock = true;
  }

  // Check for dirty
  const dirty = getAttribute(node, 'w', 'dirty');
  if (dirty === '1' || dirty === 'true') {
    field.dirty = true;
  }

  // Parse child runs (the display value)
  const children = getChildElements(node);
  for (const child of children) {
    const localName = getLocalName(child.name);
    if (localName === 'r') {
      field.content.push(parseRun(child, styles, theme, rels, media));
    }
  }

  return field;
}

// ============================================================================
// MAIN CONTENT WALKER
// ============================================================================

/**
 * The `w:fldChar` markers with no partner — a paragraph-spanning field (the TOC
 * wrapper) leaves its `begin` here, and the paragraph holding the other end
 * leaves that `end`. Only those markers are passed through; fields nested
 * inside them still get modelled.
 *
 * Keyed on the parsed item itself, not on a position shared with the walker:
 * two independent traversals agreeing by index — one over raw `w:fldChar`
 * elements, one over `parseRun` output — is a coupling that silently swallows
 * the rest of the paragraph the day they drift apart.
 */
function unpairedFieldCharItems(runs: Iterable<Run>): Set<RunContent> {
  const unpaired = new Set<RunContent>();
  const openBegins: RunContent[] = [];
  for (const run of runs) {
    for (const item of run.content) {
      if (item.type !== 'fieldChar') continue;
      if (item.charType === 'end') {
        if (openBegins.length === 0) unpaired.add(item);
        else openBegins.pop();
      } else if (item.charType !== 'separate') {
        openBegins.push(item);
      }
    }
  }
  for (const begin of openBegins) unpaired.add(begin);
  return unpaired;
}

/**
 * Parse all content within a paragraph
 *
 * Returns the parsed content and any complex fields that span multiple runs
 */
export function parseParagraphContents(
  paraElement: XmlElement,
  styles: StyleMap | null,
  theme: Theme | null,
  _numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  trackedContext: TrackedChangeParseContext = 'default'
): ParagraphContent[] {
  const contents: ParagraphContent[] = [];
  const children = getChildElements(paraElement);

  // Depth, not a flag: a TOC field's result holds one nested PAGEREF field per
  // entry, and treating the inner `begin` as a new field loses the outer one.
  let complexFieldDepth = 0;
  let complexFieldInstr = '';
  let complexFieldCodeRuns: Run[] = [];
  let complexFieldResultRuns: Run[] = [];
  let afterSeparator = false;
  let complexFieldLock = false;
  let complexFieldDirty = false;
  let complexFieldFormatting: Run['formatting'] | undefined;
  // Legacy form-field capture (`w:fldChar` + `w:ffData`). Verbatim XML of the
  // structural runs is kept alongside the parsed model so the field replays
  // byte-for-byte on save; see `docx/legacyFormField.ts`.
  let legacyFfData: XmlElement | null = null;
  let legacyPrefixXml = '';
  let legacyResultXml = '';
  let legacySuffixXml = '';

  // Parse every run once up front: the unpaired-marker scan below and the
  // walker have to see the exact same items, and `parseRun` is the only thing
  // that decides what a `w:fldChar` becomes.
  const parsedRuns = new Map<XmlElement, Run>();
  for (const child of children) {
    if (getLocalName(child.name) !== 'r') continue;
    const runElement =
      trackedContext === 'deletion' ? normalizeDeletionContentElement(child) : child;
    parsedRuns.set(child, parseRun(runElement, styles, theme, rels, media));
  }

  // A field straddling a paragraph boundary cannot be modelled by this
  // per-paragraph walker, so its own markers ride through as run content (the
  // serializer re-emits them). Fields fully contained in this paragraph — the
  // PAGEREF in a TOC entry — are still modelled normally.
  const unpairedFieldChars = unpairedFieldCharItems(parsedRuns.values());

  for (const child of children) {
    const localName = getLocalName(child.name);

    switch (localName) {
      case 'r': {
        const run = parsedRuns.get(child)!;

        // Split at run-CONTENT granularity: Word packs entry text and a whole
        // field into one w:r, so treating the run as a unit loses its text.
        let buffer: RunContent[] = [];
        const placeRun = (piece: Run): void => {
          if (complexFieldDepth === 0) contents.push(piece);
          else if (afterSeparator) complexFieldResultRuns.push(piece);
          else complexFieldCodeRuns.push(piece);
        };
        const flushBuffer = (): void => {
          if (buffer.length === 0) return;
          placeRun({ ...run, content: buffer });
          buffer = [];
        };

        // Legacy form-field capture works at RUN granularity: Word writes each
        // structural marker (`begin` + `w:ffData`, `instrText`, `separate`,
        // `end`) in its own run and the verbatim replay depends on that. A
        // structural run that also carries other content would have its bytes
        // replayed AND its content re-serialized from the model, so such a
        // field is left on the opaque complex-field passthrough instead.
        const structuralOnly = run.content.every(
          (item) => item.type === 'fieldChar' || item.type === 'instrText'
        );
        // Snapshot before this run's items move the state: the separator run
        // still belongs to the prefix, and the run that opens the field is
        // classified by what it opened, not by the previous field's state.
        const afterSeparatorAtRunStart = afterSeparator;
        let legacyBeginRun = false;
        const captureLegacyRunXml = (): void => {
          if (!legacyFfData) return;
          // `w:lastRenderedPageBreak` is Word's render cache, not content: the
          // paragraph serializer re-emits the paragraph's leading marker
          // itself, so keeping it in the replayed bytes would double it.
          const xml = elementToXml(child).replace(/<w:lastRenderedPageBreak\/>/g, '');
          if (legacyBeginRun || !afterSeparatorAtRunStart) legacyPrefixXml += xml;
          else legacyResultXml += xml;
        };

        // An empty run carries only w:rPr (Word emits these); it has no content
        // to split, and dropping it would lose a run boundary.
        if (run.content.length === 0) {
          if (complexFieldDepth > 0 && !complexFieldFormatting && run.formatting) {
            complexFieldFormatting = run.formatting;
          }
          placeRun(run);
          // Keep its bytes too so an rPr-only run inside a form field (Word
          // emits these between the instruction and the separator) replays.
          if (complexFieldDepth > 0) captureLegacyRunXml();
          break;
        }

        for (const item of run.content) {
          // A field's w:rPr often sits on a later run, so capture it before the
          // structural branches below `continue` past it.
          if (complexFieldDepth > 0 && !complexFieldFormatting && run.formatting) {
            complexFieldFormatting = run.formatting;
          }

          if (item.type === 'fieldChar') {
            if (unpairedFieldChars.has(item)) {
              // Half of a paragraph-spanning field: pass it through untouched.
              // Inside a form field this is not a shape we can replay.
              if (complexFieldDepth > 0) legacyFfData = null;
              buffer.push(item);
              continue;
            }
          }

          if (item.type === 'fieldChar' && item.charType === 'begin') {
            flushBuffer();
            if (complexFieldDepth === 0) {
              afterSeparator = false;
              complexFieldInstr = '';
              complexFieldCodeRuns = [];
              complexFieldResultRuns = [];
              complexFieldLock = Boolean(item.fldLock);
              complexFieldDirty = Boolean(item.dirty);
              // Structural runs hold the w:rPr Word styles the result with.
              complexFieldFormatting = run.formatting;
              // A `begin` carrying `w:ffData` opens a legacy form field; the
              // structural runs are captured verbatim from here to `end`.
              legacyFfData = structuralOnly ? findFfDataElement(child) : null;
              legacyPrefixXml = '';
              legacyResultXml = '';
              legacySuffixXml = '';
              legacyBeginRun = true;
            } else {
              // Nested field — keep its markup verbatim inside the result.
              // A form field never nests one, so stop treating it as one.
              legacyFfData = null;
              buffer.push(item);
            }
            complexFieldDepth++;
            continue;
          }

          if (item.type === 'fieldChar' && item.charType === 'separate') {
            flushBuffer();
            if (complexFieldDepth === 1) {
              afterSeparator = true;
              if (!structuralOnly) legacyFfData = null;
            } else buffer.push(item);
            continue;
          }

          if (item.type === 'fieldChar' && item.charType === 'end') {
            flushBuffer();
            // Never below zero: an `end` with nothing open would route every
            // later run into `complexFieldCodeRuns`, which is only flushed by a
            // matching `end` that will now never come — the rest of the
            // paragraph would vanish. Pass the stray marker through instead.
            if (complexFieldDepth === 0) {
              buffer.push(item);
              continue;
            }
            complexFieldDepth--;
            if (complexFieldDepth > 0) {
              buffer.push(item);
              continue;
            }
            const complexField: ComplexField = {
              type: 'complexField',
              instruction: complexFieldInstr.trim(),
              fieldType: parseFieldType(complexFieldInstr),
              fieldCode: complexFieldCodeRuns,
              fieldResult: complexFieldResultRuns,
            };
            if (complexFieldFormatting) complexField.formatting = complexFieldFormatting;
            if (complexFieldLock) complexField.fldLock = true;
            if (complexFieldDirty) complexField.dirty = true;

            // The `end` run is the suffix. A run that both opens and closes
            // the field, or carries other content, has no clean prefix/suffix
            // split to replay, so fall back to the passthrough.
            if (legacyFfData && (legacyBeginRun || !structuralOnly)) legacyFfData = null;
            if (legacyFfData) {
              legacySuffixXml = elementToXml(child).replace(/<w:lastRenderedPageBreak\/>/g, '');
            }

            // A legacy form field is projected onto an inline SDT so it shares
            // the content-control discovery/edit/render path. `null` means the
            // sequence isn't a (well-formed) form field — keep the existing
            // opaque complex-field passthrough rather than risk corrupting it.
            const legacySdt = legacyFfData
              ? buildLegacyFormFieldSdt({
                  ffData: legacyFfData,
                  instruction: complexFieldInstr,
                  prefixXml: legacyPrefixXml,
                  suffixXml: legacySuffixXml,
                  hasSeparate: afterSeparator,
                  resultRuns: complexFieldResultRuns,
                  resultXml: legacyResultXml,
                  formatting: complexFieldFormatting,
                })
              : null;
            contents.push(legacySdt ?? complexField);
            legacyFfData = null;
            continue;
          }

          // Keep the item in the code runs too: the serializer only rebuilds an
          // instruction when `fieldCode` is empty.
          if (item.type === 'instrText' && complexFieldDepth === 1 && !afterSeparator) {
            complexFieldInstr += item.text;
          }
          buffer.push(item);
        }
        flushBuffer();
        // Still open after this run: the run is part of the prefix (through
        // the separator) or of the result. The `end` run was already taken as
        // the suffix above and cleared the capture.
        if (complexFieldDepth > 0) captureLegacyRunXml();
        break;
      }

      case 'hyperlink':
        // A link inside `w:del`/`w:moveFrom` holds `w:delText`, which its runs
        // read as text only after the same normalisation as a bare `w:r`.
        contents.push(
          parseHyperlink(
            trackedContext === 'deletion' ? normalizeDeletionContentElement(child) : child,
            rels,
            styles,
            theme,
            media
          )
        );
        break;

      case 'bookmarkStart':
        contents.push(parseBookmarkStart(child));
        break;

      case 'bookmarkEnd':
        contents.push(parseBookmarkEnd(child));
        break;

      case 'fldSimple':
        contents.push(parseSimpleField(child, styles, theme, rels, media));
        break;

      case 'pPr':
        // Already handled separately
        break;

      case 'proofErr':
      case 'permStart':
      case 'permEnd':
      case 'customXml':
        // Skip these elements
        break;

      case 'sdt': {
        // Structured document tag - extract properties and content
        const sdtPr = (child.elements ?? []).find(
          (el: XmlElement) =>
            el.type === 'element' && (el.name === 'w:sdtPr' || el.name?.endsWith(':sdtPr'))
        );
        // The end-mark properties round-trip verbatim just like `w:sdtPr`;
        // `parseSdtProperties` has always taken them, the inline path just
        // never passed them, so every inline control lost its `w:sdtEndPr`.
        const sdtEndPr = (child.elements ?? []).find(
          (el: XmlElement) =>
            el.type === 'element' && (el.name === 'w:sdtEndPr' || el.name?.endsWith(':sdtEndPr'))
        );
        const sdtContentEl = (child.elements ?? []).find(
          (el: XmlElement) =>
            el.type === 'element' &&
            (el.name === 'w:sdtContent' || el.name?.endsWith(':sdtContent'))
        );
        if (sdtContentEl) {
          const sdtParsed = parseParagraphContents(
            sdtContentEl,
            styles,
            theme,
            null,
            rels,
            media,
            trackedContext
          );
          const properties = parseSdtProperties(sdtPr ?? null, sdtEndPr ?? null);
          const inlineSdt: InlineSdt = {
            type: 'inlineSdt',
            properties,
            content: sdtParsed.filter(
              (c): c is InlineSdt['content'][number] =>
                c.type === 'run' ||
                c.type === 'hyperlink' ||
                c.type === 'simpleField' ||
                c.type === 'complexField' ||
                c.type === 'inlineSdt' ||
                c.type === 'mathEquation'
            ),
          };
          contents.push(inlineSdt);
        }
        break;
      }

      case 'ins': {
        // Track change: insertion — parse content and wrap
        const insInfo = parseTrackedChangeInfo(child);
        const insContent = parseParagraphContents(child, styles, theme, null, rels, media);
        const insertion: Insertion = {
          type: 'insertion',
          info: insInfo,
          content: insContent.filter(
            (c): c is Run | Hyperlink => c.type === 'run' || c.type === 'hyperlink'
          ),
        };
        contents.push(insertion);
        break;
      }
      case 'del': {
        // Track change: deletion — parse content and wrap
        const delInfo = parseTrackedChangeInfo(child);
        const delContent = parseParagraphContents(
          child,
          styles,
          theme,
          null,
          rels,
          media,
          'deletion'
        );
        const deletion: Deletion = {
          type: 'deletion',
          info: delInfo,
          content: delContent.filter(
            (c): c is Run | Hyperlink => c.type === 'run' || c.type === 'hyperlink'
          ),
        };
        contents.push(deletion);
        break;
      }
      case 'moveFrom': {
        const moveFromInfo = parseTrackedChangeInfo(child);
        const moveFromContent = parseParagraphContents(
          child,
          styles,
          theme,
          null,
          rels,
          media,
          'deletion'
        );
        const moveFrom: MoveFrom = {
          type: 'moveFrom',
          info: moveFromInfo,
          content: moveFromContent.filter(
            (c): c is Run | Hyperlink => c.type === 'run' || c.type === 'hyperlink'
          ),
        };
        contents.push(moveFrom);
        break;
      }

      case 'moveTo': {
        const moveToInfo = parseTrackedChangeInfo(child);
        const moveToContent = parseParagraphContents(child, styles, theme, null, rels, media);
        const moveTo: MoveTo = {
          type: 'moveTo',
          info: moveToInfo,
          content: moveToContent.filter(
            (c): c is Run | Hyperlink => c.type === 'run' || c.type === 'hyperlink'
          ),
        };
        contents.push(moveTo);
        break;
      }

      case 'smartTag':
        break;

      case 'moveFromRangeStart': {
        const id = parseInt(getAttribute(child, 'w', 'id') ?? '0', 10);
        const name = getAttribute(child, 'w', 'name') ?? '';
        contents.push({ type: 'moveFromRangeStart', id, name });
        break;
      }
      case 'moveFromRangeEnd': {
        const id = parseInt(getAttribute(child, 'w', 'id') ?? '0', 10);
        contents.push({ type: 'moveFromRangeEnd', id });
        break;
      }
      case 'moveToRangeStart': {
        const id = parseInt(getAttribute(child, 'w', 'id') ?? '0', 10);
        const name = getAttribute(child, 'w', 'name') ?? '';
        contents.push({ type: 'moveToRangeStart', id, name });
        break;
      }
      case 'moveToRangeEnd': {
        const id = parseInt(getAttribute(child, 'w', 'id') ?? '0', 10);
        contents.push({ type: 'moveToRangeEnd', id });
        break;
      }

      case 'commentRangeStart': {
        const commentId = parseInt(getAttribute(child, 'w', 'id') ?? '0', 10);
        contents.push({ type: 'commentRangeStart', id: commentId });
        break;
      }
      case 'commentRangeEnd': {
        const commentId = parseInt(getAttribute(child, 'w', 'id') ?? '0', 10);
        contents.push({ type: 'commentRangeEnd', id: commentId });
        break;
      }

      case 'oMath':
      case 'oMathPara': {
        // Math equations — store raw OMML XML and extract text fallback
        const isBlock = localName === 'oMathPara';
        const ommlXml = elementToXml(child);
        const plainText = extractMathText(child);
        const mathEq: MathEquation = {
          type: 'mathEquation',
          display: isBlock ? 'block' : 'inline',
          ommlXml,
          plainText: plainText || undefined,
        };
        contents.push(mathEq);
        break;
      }

      default:
        // Unknown element - skip
        break;
    }
  }

  // A `begin` the scan paired but whose `end` never arrived leaves runs stranded
  // in the field buffers. Emit them rather than drop the tail of the paragraph.
  if (complexFieldDepth > 0) {
    contents.push(...complexFieldCodeRuns, ...complexFieldResultRuns);
  }

  return contents;
}

/**
 * Integration tests for toProseDoc — theme color resolution in tables.
 *
 * Verifies that themed cell shading (w:shd with w:themeFill + w:themeFillTint/Shade)
 * is correctly resolved to RGB values on ProseMirror tableCell node attrs.
 */

import { afterAll, beforeAll, describe, test, expect } from 'bun:test';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { DOMSerializer } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { toProseDoc } from './toProseDoc';
import { fromProseDoc } from './fromProseDoc';
import { schema } from '../schema';
import JSZip from 'jszip';
import { serializeDocument } from '../../docx/serializer/documentSerializer';
import { createDocx } from '../../docx/rezip';
import { parseDocx } from '../../docx/parser';
import { extractTrackedChanges } from '../utils/extractTrackedChanges';
import type { Document, Paragraph, Table, TableRow, TableCell, Theme } from '../../types/document';

beforeAll(() => GlobalRegistrator.register());
afterAll(() => GlobalRegistrator.unregister());

const OFFICE_THEME: Theme = {
  colorScheme: {
    dk1: '000000',
    lt1: 'FFFFFF',
    dk2: '44546A',
    lt2: 'E7E6E6',
    accent1: '4472C4',
    accent2: 'ED7D31',
    accent3: 'A5A5A5',
    accent4: 'FFC000',
    accent5: '5B9BD5',
    accent6: '70AD47',
    hlink: '0563C1',
    folHlink: '954F72',
  },
};

function makeCell(formatting?: TableCell['formatting']): TableCell {
  return {
    type: 'tableCell',
    formatting,
    content: [{ type: 'paragraph', content: [] }],
  };
}

function makeTable(cells: TableCell[]): Table {
  const row: TableRow = { type: 'tableRow', cells };
  return { type: 'table', rows: [row] };
}

function makeDocument(table: Table, theme?: Theme): Document {
  return {
    package: {
      document: { content: [table] },
      theme,
    },
  };
}

// Collect all tableCell PM nodes in document order.
function collectCellAttrs(pmDoc: ReturnType<typeof toProseDoc>): Array<Record<string, unknown>> {
  const cells: Array<Record<string, unknown>> = [];
  pmDoc.descendants((node) => {
    if (node.type.name === 'tableCell') {
      cells.push(node.attrs as Record<string, unknown>);
    }
  });
  return cells;
}

// Border color for one physical side of a converted cell (the `borders` attr is loosely typed).
function borderColor(
  attrs: Record<string, unknown>,
  side: 'top' | 'bottom' | 'left' | 'right'
): { rgb?: string; themeColor?: string } | undefined {
  const borders = attrs.borders as
    | Record<string, { color?: { rgb?: string; themeColor?: string } }>
    | null
    | undefined;
  return borders?.[side]?.color;
}

describe('toProseDoc — table cell theme color resolution', () => {
  test('cell with RGB fill sets backgroundColor directly', () => {
    const cell = makeCell({ shading: { fill: { rgb: 'FF0000' } } });
    const doc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const pmDoc = toProseDoc(doc);
    const cells = collectCellAttrs(pmDoc);
    expect(cells[0].backgroundColor).toBe('FF0000');
  });

  test('cell with theme fill resolves to base theme color', () => {
    // w:themeFill="accent1" with no tint/shade → base color
    const cell = makeCell({ shading: { fill: { themeColor: 'accent1' } } });
    const doc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const pmDoc = toProseDoc(doc);
    const cells = collectCellAttrs(pmDoc);
    expect(cells[0].backgroundColor).toBe('4472C4');
  });

  test('cell with theme fill + tint resolves to lightened RGB', () => {
    // accent1 (#4472C4) with themeFillTint="33" → near-white blue
    // OOXML: t = 0x33/255 ≈ 0.2 → keep 20% color, 80% white
    const cell = makeCell({
      shading: { fill: { themeColor: 'accent1', themeTint: '33' } },
    });
    const doc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const pmDoc = toProseDoc(doc);
    const cells = collectCellAttrs(pmDoc);
    expect(cells[0].backgroundColor).toBe('DAE3F3');
  });

  test('cell with theme fill + shade resolves to darkened RGB', () => {
    // background1 (lt1 = FFFFFF) with themeFillShade="F2" → light gray
    // OOXML: s = 0xF2/255 ≈ 0.949 → keep 95% of color
    const cell = makeCell({
      shading: { fill: { themeColor: 'background1', themeShade: 'F2' } },
    });
    const doc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const pmDoc = toProseDoc(doc);
    const cells = collectCellAttrs(pmDoc);
    expect(cells[0].backgroundColor).toBe('F2F2F2');
  });

  test('cell with themed fill and no document theme leaves backgroundColor undefined', () => {
    // Without a theme, theme color references can't be resolved.
    // The rgb fallback is already overwritten by the parser when themeFill is present.
    const cell = makeCell({
      shading: { fill: { themeColor: 'accent1', themeTint: '33' } },
    });
    const doc = makeDocument(makeTable([cell]), undefined);
    const pmDoc = toProseDoc(doc);
    const cells = collectCellAttrs(pmDoc);
    expect(cells[0].backgroundColor).toBeFalsy();
  });

  test('multiple cells with different theme tints resolve independently', () => {
    // Mimics the real-world scenario: title row with dark tint, section row with light tint.
    const titleCell = makeCell({
      shading: { fill: { themeColor: 'accent1', themeTint: '99' } },
    });
    const sectionCell = makeCell({
      shading: { fill: { themeColor: 'accent1', themeTint: '33' } },
    });
    const doc = makeDocument(makeTable([titleCell, sectionCell]), OFFICE_THEME);
    const pmDoc = toProseDoc(doc);
    const cells = collectCellAttrs(pmDoc);
    // tint=99 (0.6) → medium blue
    expect(cells[0].backgroundColor).toBe('8FAADC');
    // tint=33 (0.2) → near-white
    expect(cells[1].backgroundColor).toBe('DAE3F3');
  });

  test('cell with themed border color resolves against the document theme', () => {
    // toDOM has no theme access, so a themed border color must be baked to RGB
    // at conversion time (mirrors the backgroundColor handling).
    const cell = makeCell({
      borders: { top: { style: 'single', size: 8, color: { themeColor: 'accent2' } } },
    });
    const doc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const cells = collectCellAttrs(toProseDoc(doc));
    expect(borderColor(cells[0], 'top')?.rgb).toBe('ED7D31'); // accent2
  });

  test('themed border + tint resolves to the modified RGB', () => {
    const cell = makeCell({
      borders: {
        left: { style: 'single', size: 4, color: { themeColor: 'accent1', themeTint: '33' } },
      },
    });
    const doc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const cells = collectCellAttrs(toProseDoc(doc));
    expect(borderColor(cells[0], 'left')?.rgb).toBe('DAE3F3');
  });

  test('themed border with no document theme is left for resolveColor to default', () => {
    const cell = makeCell({
      borders: { top: { style: 'single', size: 8, color: { themeColor: 'accent2' } } },
    });
    const doc = makeDocument(makeTable([cell]), undefined);
    const cells = collectCellAttrs(toProseDoc(doc));
    expect(borderColor(cells[0], 'top')?.themeColor).toBe('accent2');
  });

  test('plain RGB and auto border colors pass through unchanged', () => {
    const cell = makeCell({
      borders: {
        top: { style: 'single', size: 8, color: { rgb: 'FF0000' } },
        bottom: { style: 'single', size: 8, color: { rgb: 'auto' } },
      },
    });
    const doc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const cells = collectCellAttrs(toProseDoc(doc));
    expect(borderColor(cells[0], 'top')?.rgb).toBe('FF0000');
    expect(borderColor(cells[0], 'bottom')?.rgb).toBe('auto');
  });
});

describe('ProseMirror table cell DOM serialization', () => {
  test('OOXML auto border colors serialize to valid CSS colors', () => {
    const borders = {
      top: { style: 'single', size: 8, color: { rgb: 'auto' } },
      bottom: { style: 'single', size: 8, color: { rgb: 'auto' } },
      left: { style: 'single', size: 8, color: { rgb: 'auto' } },
      right: { style: 'single', size: 8, color: { rgb: 'auto' } },
    };
    const cell = schema.nodes.tableCell.create({ borders }, schema.nodes.paragraph.create());

    const dom = DOMSerializer.fromSchema(schema).serializeNode(cell) as HTMLElement;
    const style = dom.getAttribute('style') ?? '';

    expect(style).toContain('border-width: 1px');
    expect(style).toContain('border-style: solid');
    expect(style).toContain('border-color: #000000');
    expect(style).not.toContain('#auto');
  });
});

describe('toProseDoc ↔ fromProseDoc round-trip — theme shading preservation', () => {
  function firstCellShading(doc: Document) {
    const table = doc.package.document.content[0] as Table;
    return table?.rows[0]?.cells[0]?.formatting?.shading;
  }

  test('themed cell with tint survives round-trip with theme refs intact', () => {
    const cell = makeCell({
      shading: { fill: { themeColor: 'accent1', themeTint: '33' } },
    });
    const inDoc = makeDocument(makeTable([cell]), OFFICE_THEME);

    const pmDoc = toProseDoc(inDoc);
    const outDoc = fromProseDoc(pmDoc, inDoc);
    const shading = firstCellShading(outDoc);

    expect(shading?.fill?.themeColor).toBe('accent1');
    expect(shading?.fill?.themeTint).toBe('33');
    // The resolved rgb is not injected when unchanged — the original shape stays.
    expect(shading?.fill?.rgb).toBeUndefined();
  });

  test('themed cell with shade survives round-trip', () => {
    const cell = makeCell({
      shading: { fill: { themeColor: 'background1', themeShade: 'F2' } },
    });
    const inDoc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const outDoc = fromProseDoc(toProseDoc(inDoc), inDoc);
    const shading = firstCellShading(outDoc);
    expect(shading?.fill?.themeColor).toBe('background1');
    expect(shading?.fill?.themeShade).toBe('F2');
  });

  test('user-changed backgroundColor overrides theme refs with rgb', () => {
    const cell = makeCell({
      shading: { fill: { themeColor: 'accent1', themeTint: '33' } },
    });
    const inDoc = makeDocument(makeTable([cell]), OFFICE_THEME);
    const pmDoc = toProseDoc(inDoc);

    // Simulate the user picking a new color: swap backgroundColor on every cell.
    type JsonNode = { type?: string; attrs?: Record<string, unknown>; content?: JsonNode[] };
    const json = pmDoc.toJSON() as JsonNode;
    const setBg = (n: JsonNode) => {
      if (n.type === 'tableCell' && n.attrs) n.attrs.backgroundColor = 'FF00FF';
      n.content?.forEach(setBg);
    };
    setBg(json);
    const edited = pmDoc.type.schema.nodeFromJSON(json);

    const shading = firstCellShading(fromProseDoc(edited, inDoc));
    expect(shading?.fill?.rgb).toBe('FF00FF');
    expect(shading?.fill?.themeColor).toBeUndefined();
  });
});

describe('toProseDoc — hyperlink preserves non-text inline content', () => {
  test('tabs inside a hyperlink survive Document → PM → Document round-trip', () => {
    const inDoc: Document = {
      package: {
        document: {
          content: [
            {
              type: 'paragraph',
              content: [
                {
                  type: 'hyperlink',
                  anchor: '_Toc1',
                  children: [
                    { type: 'run', content: [{ type: 'text', text: '1' }] },
                    { type: 'run', content: [{ type: 'tab' }] },
                    { type: 'run', content: [{ type: 'text', text: 'Introduction' }] },
                    { type: 'run', content: [{ type: 'tab' }] },
                    { type: 'run', content: [{ type: 'text', text: '5' }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const outDoc = fromProseDoc(toProseDoc(inDoc), inDoc);
    const para = outDoc.package.document.content[0];
    if (para.type !== 'paragraph') throw new Error('expected paragraph');
    const link = para.content[0];
    if (link.type !== 'hyperlink') throw new Error('expected hyperlink');
    const contentTypes = link.children.flatMap((r) =>
      r.type === 'run' ? r.content.map((c) => c.type) : []
    );
    expect(contentTypes).toEqual(['text', 'tab', 'text', 'tab', 'text']);
  });
});

describe('toProseDoc — trailing paragraph after isolating content (#861)', () => {
  function topLevelTypes(pmDoc: ReturnType<typeof toProseDoc>): string[] {
    const types: string[] = [];
    pmDoc.forEach((n) => types.push(n.type.name));
    return types;
  }

  test('appends a trailing paragraph when the document ends with a table', () => {
    // A `table` is isolating, so without a following paragraph the caret can
    // never land below it — the user cannot add text after a trailing table.
    const pmDoc = toProseDoc(makeDocument(makeTable([makeCell()])));
    expect(topLevelTypes(pmDoc)).toEqual(['table', 'paragraph']);
    expect(pmDoc.lastChild?.childCount).toBe(0); // the appended paragraph is empty
  });

  test('appends a trailing paragraph when the document ends with an in-flow text box', () => {
    // A `textBox` is isolating too: an in-flow text box is emitted as a bare
    // top-level node (its empty host paragraph is dropped), so a document
    // ending in one needs a trailing paragraph for the caret, same as a table.
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: 'paragraph',
              content: [
                {
                  type: 'run',
                  content: [
                    {
                      type: 'shape',
                      shape: {
                        type: 'shape',
                        shapeType: 'rect',
                        size: { width: 914400, height: 914400 },
                        // Inline wrap → in-flow text box (not anchored), so it is
                        // emitted as a trailing top-level `textBox` node.
                        wrap: { type: 'inline' },
                        textBody: {
                          content: [
                            {
                              type: 'paragraph',
                              content: [
                                { type: 'run', content: [{ type: 'text', text: 'boxed' }] },
                              ],
                            },
                          ],
                        },
                      },
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const pmDoc = toProseDoc(doc);
    expect(topLevelTypes(pmDoc)).toEqual(['textBox', 'paragraph']);
    expect(pmDoc.lastChild?.childCount).toBe(0);
  });

  test('does not append when the document already ends with a paragraph', () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            makeTable([makeCell()]),
            {
              type: 'paragraph',
              content: [{ type: 'run', content: [{ type: 'text', text: 'x' }] }],
            },
          ],
        },
      },
    };
    const pmDoc = toProseDoc(doc);
    // Exactly one trailing paragraph — no double-append.
    expect(topLevelTypes(pmDoc)).toEqual(['table', 'paragraph']);
    expect(pmDoc.lastChild?.textContent).toBe('x');
  });
});

describe('toProseDoc — style-less paragraphs inherit the document Normal (template + agentic creation)', () => {
  // An uploaded "empty template with styles": a real Normal carries the look.
  const TEMPLATE_STYLES = {
    docDefaults: { rPr: { fontSize: 20 } },
    styles: [
      {
        styleId: 'Normal',
        type: 'paragraph' as const,
        name: 'Normal',
        default: true,
        pPr: { lineSpacing: 276, lineSpacingRule: 'auto' as const, spaceAfter: 40 },
      },
    ],
  };

  function paragraphAttrsByText(
    pmDoc: ReturnType<typeof toProseDoc>,
    text: string
  ): Record<string, unknown> | null {
    const matches: Array<Record<string, unknown>> = [];
    pmDoc.descendants((node) => {
      if (node.type.name === 'paragraph' && node.textContent === text) {
        matches.push(node.attrs as Record<string, unknown>);
        return false;
      }
      return true;
    });
    return matches[0] ?? null;
  }

  test('an agent-style table cell (style-less paragraph) inherits the template Normal spacing', () => {
    // Mirrors what the agent's insertTable builds: a cell whose paragraph has no
    // styleId and no explicit spacing. It must pick up the document Normal.
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: 'table',
              rows: [
                {
                  type: 'tableRow',
                  cells: [
                    {
                      type: 'tableCell',
                      content: [
                        {
                          type: 'paragraph',
                          content: [{ type: 'run', content: [{ type: 'text', text: 'Cell' }] }],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
        styles: TEMPLATE_STYLES,
      },
    };

    const pmDoc = toProseDoc(doc, { styles: TEMPLATE_STYLES });
    const attrs = paragraphAttrsByText(pmDoc, 'Cell');
    expect(attrs).not.toBeNull();
    // Resolved from the template Normal, not the default-template 259/160.
    expect(attrs?.lineSpacing).toBe(276);
    expect(attrs?.spaceAfter).toBe(40);
  });
});

describe('toProseDoc — line feeds, breaks and tabs', () => {
  const inlineOf = (pmDoc: ReturnType<typeof toProseDoc>) => {
    const inline: string[] = [];
    pmDoc.descendants((node) => {
      const tracked = node.marks.some((m) => m.type.name === 'insertion') ? '+' : '';
      if (node.isText) inline.push(node.text! + tracked);
      else if (node.type.name === 'hardBreak') inline.push('<br>' + tracked);
      else if (node.type.name === 'tab') inline.push('<tab>' + tracked);
    });
    return inline;
  };

  // Word shows a `w:t` line feed as a space, and so does the painter. Loading
  // it as text keeps one meaning for `\n` across open, edit and reopen.
  test('a w:t line feed loads as text and saves back unchanged', () => {
    const paragraph: Paragraph = {
      type: 'paragraph',
      content: [{ type: 'run', content: [{ type: 'text', text: 'One.\n\nTwo' }] }],
    };
    const doc: Document = { package: { document: { content: [paragraph] } } };
    const pmDoc = toProseDoc(doc);
    expect(inlineOf(pmDoc)).toEqual(['One.\n\nTwo']);

    const xml = serializeDocument(fromProseDoc(pmDoc, doc));
    expect(xml).toContain('One.\n\nTwo');
    expect(xml).not.toContain('<w:br');
  });

  test('breaks, tabs and links inside a tracked change keep the mark and save inside it', () => {
    const paragraph: Paragraph = {
      type: 'paragraph',
      content: [
        {
          type: 'insertion',
          info: { id: 1, author: 'Ann' },
          content: [
            {
              type: 'hyperlink',
              href: 'https://example.com',
              children: [
                {
                  type: 'run',
                  content: [
                    { type: 'text', text: 'a' },
                    { type: 'break' },
                    { type: 'text', text: 'b' },
                    { type: 'tab' },
                    { type: 'text', text: 'c' },
                  ],
                },
              ],
            },
          ],
        },
        {
          type: 'deletion',
          info: { id: 2, author: 'Ann' },
          content: [
            {
              type: 'hyperlink',
              href: 'https://example.com',
              children: [{ type: 'run', content: [{ type: 'text', text: 'gone' }] }],
            },
          ],
        },
      ],
    };
    const doc: Document = { package: { document: { content: [paragraph] } } };
    const pmDoc = toProseDoc(doc);
    expect(inlineOf(pmDoc)).toEqual(['a+', '<br>+', 'b+', '<tab>+', 'c+', 'gone']);
    // The sidebar card reads the break and tab as whitespace, not node names.
    expect(extractTrackedChanges(EditorState.create({ doc: pmDoc })).entries[0]?.text).toBe(
      'a\nb\tc'
    );

    const xml = serializeDocument(fromProseDoc(pmDoc, doc));
    const linked = (inner: string) =>
      new RegExp(`<w:ins [^>]*><w:hyperlink[^>]*><w:r>${inner}</w:r></w:hyperlink></w:ins>`);
    expect(xml).toMatch(linked('<w:t>a</w:t>'));
    expect(xml).toMatch(linked('<w:br w:type="textWrapping"/>'));
    expect(xml).toMatch(linked('<w:tab/>'));
    // Deleted linked text is still deleted text: `w:delText`, not `w:t`.
    expect(xml).toMatch(
      /<w:del [^>]*><w:hyperlink[^>]*><w:r><w:delText>gone<\/w:delText><\/w:r><\/w:hyperlink><\/w:del>/
    );
  });
});

// Save to a real package and parse it back: the saved XML is only right if this
// editor reads it the way it wrote it.
describe('toProseDoc — tracked links survive save and reopen', () => {
  const PNG =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
  const link = (href: string) => schema.marks.hyperlink.create({ href });
  const tracked = (type: 'insertion' | 'deletion', isMovePair = false) =>
    schema.marks[type].create({ revisionId: 7, author: 'Ann', isMovePair });
  const reopen = async (inline: ReturnType<typeof schema.text>[]) => {
    const base: Document = { package: { document: { content: [] } } };
    const pmDoc = schema.node('doc', null, [schema.node('paragraph', null, inline)]);
    const buffer = await createDocx(fromProseDoc(pmDoc, base));
    return { buffer, pmDoc: toProseDoc(await parseDocx(buffer, { preloadFonts: false })) };
  };
  const marksOf = (pmDoc: ReturnType<typeof toProseDoc>) => {
    const out: string[] = [];
    pmDoc.descendants((node) => {
      if (node.isInline) {
        const label = node.isText ? node.text! : `<${node.type.name}>`;
        out.push(`${label}[${node.marks.map((m) => m.type.name).join(',')}]`);
      }
    });
    return out;
  };

  test.each([
    ['deletion', false],
    ['moveFrom', true],
  ])('deleted linked text (%s) reopens as a deletion', async (_name, isMovePair) => {
    const { pmDoc } = await reopen([
      schema.text('See '),
      schema.text('linked', [link('https://example.com'), tracked('deletion', isMovePair)]),
    ]);
    expect(marksOf(pmDoc)).toEqual(['See []', 'linked[hyperlink,deletion]']);
  });

  test('a link added while suggesting saves its target', async () => {
    const { pmDoc } = await reopen([
      schema.text('new', [link('https://example.com/new'), tracked('insertion')]),
    ]);
    let href: unknown;
    pmDoc.descendants((node) => {
      href ??= node.marks.find((m) => m.type.name === 'hyperlink')?.attrs.href;
    });
    expect(href).toBe('https://example.com/new');
  });

  test('a linked picture inserted while suggesting keeps its image part', async () => {
    const image = schema.nodes.image.create({ src: PNG, width: 10, height: 10 }, null, [
      link('https://example.com'),
      tracked('insertion'),
    ]);
    const { buffer } = await reopen([image as unknown as ReturnType<typeof schema.text>]);
    const zip = await JSZip.loadAsync(buffer);
    const media = Object.values(zip.files).filter(
      (file) => !file.dir && file.name.startsWith('word/media/')
    );
    expect(media).toHaveLength(1);
    const xml = await zip.file('word/document.xml')!.async('string');
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    const embed = xml.match(/r:embed="([^"]+)"/)?.[1];
    expect(rels).toMatch(new RegExp(`Id="${embed}"[^>]*Target="media/`));
  });
});

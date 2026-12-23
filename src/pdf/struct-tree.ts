// ISO 32000-1:2008 §14.7–14.8 — Tagged PDF logical structure.
//
// Builds the document structure tree that accessible / PDF/A-1a readers use to
// recover reading order: a /StructTreeRoot pointing at a tree of /StructElem
// objects (Document → H1…H6 / P / L→LI→LBody / Table→TR→TD → Figure). Each
// element ties back to one or more marked-content sequences in the page content
// streams through marked-content references (MCRs) and the /ParentTree number
// tree (§14.7.4.4).
//
// This module is a generic structure emitter. The docx → structure-type mapping
// policy lives in the renderer; here we only assemble PDF objects. Object ids
// are allocated by a deterministic pre-order DFS so the output stays
// byte-identical for identical input (the writer's /ID hash depends on it).

import type { PdfDict, PdfRef, PdfValue } from '@/pdf/objects';
import type { PdfDocument } from '@/pdf/writer';
import { PDF_NULL, dict, name, unicodeString } from '@/pdf/objects';
import { languageTag } from '@/core/language-tag';

/**
 * Standard structure types (ISO 32000-1 Table 333/337). Every type here is
 * recognised without a `/RoleMap`, so the builder never emits one.
 */
export type StructType =
  | 'Document'
  | 'Part'
  | 'Sect'
  | 'H1'
  | 'H2'
  | 'H3'
  | 'H4'
  | 'H5'
  | 'H6'
  | 'P'
  | 'L'
  | 'LI'
  | 'Lbl'
  | 'LBody'
  | 'Table'
  | 'TR'
  | 'TH'
  | 'TD'
  | 'Caption'
  | 'Figure'
  | 'Link'
  | 'Note'
  | 'Span';

/** What a tree is written with. */
interface EmitTreeOptions {
  /**
   * The most entries an array may have: 8191 in PDF/A-1 (ISO 19005-1 §6.1.12).
   * The children of an element with more are put in groups that mean nothing
   * themselves (`NonStruct`, ISO 32000-1 §14.8.4.2), and the `/ParentTree` is
   * cut in leaves.
   */
  readonly maxArray?: number;
}

// One marked-content sequence owned by a node: MCID `mcid` on page `pageIndex`.
interface Mcref {
  readonly pageIndex: number;
  readonly mcid: number;
}

/** One node in the logical structure tree: a {@link StructType} plus its children, marked-content and attributes. */
export class StructNode {
  readonly children: Array<StructNode> = [];
  readonly mcrefs: Array<Mcref> = [];
  /**
   * §14.7.4.3 object references (`/OBJR` kids) — e.g. a Link element pointing at
   * its link annotation. The annotation's own `/StructParent` entry is recorded
   * via {@link StructTreeBuilder.addAnnotParent}.
   */
  readonly objrs: Array<{ readonly annotRef: PdfRef; readonly pageIndex: number }> = [];
  parent: StructNode | null = null;
  ref: PdfRef | null = null;
  /** Alternate text (`/Alt`, §14.9.4) — required on Figure for PDF/A-1a. */
  alt: string | null = null;
  /** Natural language (`/Lang`) when it differs from the document default. */
  lang: string | null = null;
  /**
   * §14.8.5.2 Table attribute (emitted via a `/A` attribute object on the cell):
   * `/Scope` on a TH (Row/Column) so assistive tech binds headers to data cells.
   */
  scope: 'Row' | 'Column' | null = null;
  /** §14.8.5.2 — `/ColSpan` when the cell spans more than one column (gridSpan). */
  colSpan: number | null = null;
  /** §14.8.5.2 — `/RowSpan` when the cell spans more than one row (vertical merge). */
  rowSpan: number | null = null;

  /**
   * @param id   The node's index, used for deterministic id assignment and `/ID`.
   * @param type The structure type (mutable, so the renderer can retag).
   */
  constructor(
    readonly id: number,
    public type: StructType,
  ) {}
}

/**
 * Builds the tagged-PDF logical structure tree (ISO 32000-1 §14.7–14.8): a
 * `/StructTreeRoot` over a tree of {@link StructNode}s, tied back to page
 * marked-content via MCRs and the `/ParentTree`. A generic emitter — the
 * structure-type mapping policy lives in the renderer. Object ids are assigned by
 * a deterministic pre-order DFS so identical input yields byte-identical output.
 */
export class StructTreeBuilder {
  private readonly nodes: Array<StructNode> = [];
  /** The root logical element (the single `/Document` under `/StructTreeRoot`). */
  readonly root: StructNode;

  constructor() {
    this.root = this.create('Document', null);
  }

  /**
   * Create a node of `type` as the last child of `parent`.
   *
   * @param parent The parent node, or `null` for a free node (only the root is
   *   created that way).
   * @returns The new node.
   */
  create(type: StructType, parent: StructNode | null): StructNode {
    const node = new StructNode(this.nodes.length, type);
    node.parent = parent;
    if (parent) parent.children.push(node);
    this.nodes.push(node);
    return node;
  }

  /**
   * Look up a node by its id.
   *
   * @throws Error if no node has that id.
   */
  node(id: number): StructNode {
    const n = this.nodes[id];
    if (!n) throw new Error(`Unknown struct node id ${id}`);
    return n;
  }

  /**
   * The `/StructElem` a node was written as, for another object to name — an
   * outline item's `/SE` (ISO 32000-1 §12.3.3 Table 153). Only a node that holds
   * content, its own or a descendant's: an element with nothing in it shows the
   * reader nothing to go to.
   *
   * @param id The node's id.
   * @returns The element's reference; `undefined` before {@link emit}, for an
   *   unknown id, or for a node with no content.
   */
  elementRef(id: number): PdfRef | undefined {
    const n = this.nodes[id];
    if (!n?.ref) return undefined;
    const holds = (m: StructNode): boolean =>
      m.mcrefs.length > 0 || m.objrs.length > 0 || m.children.some(holds);
    return holds(n) ? n.ref : undefined;
  }

  /**
   * Record that marked content `mcid` on page `pageIndex` is the content of node
   * `nodeId`. Called from the emit phase as MCIDs are assigned.
   */
  addMcref(nodeId: number, pageIndex: number, mcid: number): void {
    this.node(nodeId).mcrefs.push({ pageIndex, mcid });
  }

  /**
   * §14.7.4.4: an annotation's `/StructParent` key maps DIRECTLY to its owning
   * `/StructElem` in the parent tree (a scalar entry, unlike the per-page MCID
   * arrays). The emit phase allocates keys above the page indices.
   */
  private readonly annotParents: Array<{ readonly key: number; readonly nodeId: number }> = [];
  /**
   * Register that annotation parent-tree key `key` resolves to node `nodeId`.
   *
   * @see StructTreeBuilder.annotParents
   */
  addAnnotParent(key: number, nodeId: number): void {
    this.annotParents.push({ key, nodeId });
  }

  /**
   * Emit the `/StructTreeRoot`, every `/StructElem`, and the `/ParentTree`. Must
   * run after all pages are added (so `pageRefs` is complete) and after every
   * {@link StructTreeBuilder.addMcref} call.
   *
   * @param pageRefs The page object references, indexed by page number.
   * @param options  A limit on the length of an array, when there is one.
   * @returns A reference to the `/StructTreeRoot`, for the catalog.
   */
  emit(
    doc: PdfDocument,
    pageRefs: ReadonlyArray<PdfRef>,
    { maxArray = Infinity }: EmitTreeOptions = {},
  ): PdfRef {
    // Deterministic pre-order DFS → stable object-id assignment.
    const order: Array<StructNode> = [];
    const walk = (n: StructNode): void => {
      order.push(n);
      for (const c of n.children) walk(c);
    };
    walk(this.root);

    // Pass 1: allocate one StructElem object per node so /P and /K refs resolve.
    const dicts = new Map<number, PdfDict>();
    for (const n of order) {
      const d = dict({ Type: name('StructElem'), S: name(n.type) });
      // ISO 14289-1 §7.9 — every Note carries a unique /ID (node ids are).
      if (n.type === 'Note') d.set('ID', `note-${n.id}`);
      n.ref = doc.add(d);
      dicts.set(n.id, d);
    }

    // StructTreeRoot needs a ref before we set the root element's /P to it.
    const rootDict = dict({ Type: name('StructTreeRoot') });
    const rootRef = doc.add(rootDict);

    // Pass 2: populate /P, /Pg, /K, /Alt, /Lang now that every ref exists.
    const groupOf = new Map<StructNode, PdfRef>();
    for (const n of order) {
      const d = dicts.get(n.id)!;
      d.set('P', groupOf.get(n) ?? (n.parent ? n.parent.ref! : rootRef));
      // /Pg = the page of this element's first content (bare-MCID resolution
      // base); leaf MCRs below always carry their own /Pg so split elements are
      // still correct.
      const firstPage =
        n.mcrefs.length > 0
          ? n.mcrefs[0]!.pageIndex
          : n.objrs.length > 0
            ? n.objrs[0]!.pageIndex
            : undefined;
      if (firstPage !== undefined) d.set('Pg', pageRefs[firstPage]!);

      // /K = child elements (logical order) followed by this node's own MCRs.
      // Our construction keeps a node either a container (child elems) or a leaf
      // (MCRs); mixing is permitted by the spec but we never need it.
      const kids: Array<PdfValue> = [];
      if (n.children.length > maxArray) {
        for (let i = 0; i < n.children.length; i += maxArray) {
          const members = n.children.slice(i, i + maxArray);
          const group = doc.add(
            dict({
              Type: name('StructElem'),
              S: name('NonStruct'),
              P: n.ref!,
              K: members.map((c) => c.ref!),
            }),
          );
          for (const c of members) groupOf.set(c, group);
          kids.push(group);
        }
      } else {
        for (const c of n.children) kids.push(c.ref!);
      }
      for (const m of n.mcrefs) {
        kids.push(dict({ Type: name('MCR'), Pg: pageRefs[m.pageIndex]!, MCID: m.mcid }));
      }
      for (const o of n.objrs) {
        kids.push(dict({ Type: name('OBJR'), Pg: pageRefs[o.pageIndex]!, Obj: o.annotRef }));
      }
      if (kids.length === 1) d.set('K', kids[0]!);
      else if (kids.length > 1) d.set('K', kids);

      if (n.alt !== null) d.set('Alt', unicodeString(n.alt));
      const lang = languageTag(n.lang ?? undefined);
      if (lang !== undefined) d.set('Lang', lang);
      // §14.8.5.2 — table cells carry scope/span via a /Table attribute object.
      if (n.scope !== null || n.colSpan !== null || n.rowSpan !== null) {
        const attrs: Record<string, PdfValue> = { O: name('Table') };
        if (n.scope !== null) attrs['Scope'] = name(n.scope);
        if (n.colSpan !== null) attrs['ColSpan'] = n.colSpan;
        if (n.rowSpan !== null) attrs['RowSpan'] = n.rowSpan;
        d.set('A', dict(attrs));
      }
    }

    // /ParentTree (§14.7.4.4): a number tree keyed by each page's
    // /StructParents value (= pageIndex here). The value is an array indexed by
    // MCID giving the StructElem that owns each marked-content sequence.
    const perPage = new Map<number, Array<PdfRef>>();
    for (const n of order) {
      for (const m of n.mcrefs) {
        let arr = perPage.get(m.pageIndex);
        if (!arr) {
          arr = [];
          perPage.set(m.pageIndex, arr);
        }
        arr[m.mcid] = n.ref!;
      }
    }
    const entries = new Map<number, PdfValue>();
    for (const [k, arr] of perPage) {
      const dense: Array<PdfValue> = [];
      for (let i = 0; i < arr.length; i++) dense.push(arr[i] ?? PDF_NULL);
      entries.set(k, dense);
    }
    for (const a of this.annotParents) entries.set(a.key, this.node(a.nodeId).ref!);
    const sortedKeys = [...entries.keys()].sort((a, b) => a - b);
    const numsOf = (keys: ReadonlyArray<number>): Array<PdfValue> =>
      keys.flatMap((k): Array<PdfValue> => [k, entries.get(k)!]);
    // §7.9.7 — a tree with more keys than one array may hold is one of two
    // levels, each leaf stating its first key and its last.
    const leaves: Array<PdfValue> = [];
    const perLeaf = Math.floor(maxArray / 2);
    for (let i = 0; sortedKeys.length > perLeaf && i < sortedKeys.length; i += perLeaf) {
      const keys = sortedKeys.slice(i, i + perLeaf);
      leaves.push(doc.add(dict({ Limits: [keys[0]!, keys.at(-1)!], Nums: numsOf(keys) })));
    }
    const parentTreeRef = doc.add(
      dict(leaves.length > 0 ? { Kids: leaves } : { Nums: numsOf(sortedKeys) }),
    );

    rootDict.set('K', this.root.ref!);
    rootDict.set('ParentTree', parentTreeRef);
    rootDict.set(
      'ParentTreeNextKey',
      sortedKeys.length > 0 ? sortedKeys[sortedKeys.length - 1]! + 1 : 0,
    );
    return rootRef;
  }
}

/**
 * Create a `Figure` with an alternate text that is not empty, as PDF/A-1a asks of
 * every one.
 *
 * @param builder  The document's structure tree.
 * @param alt      What the drawing shows, in the document's words, if it says.
 * @param fallback The kind of drawing it is, for one the document says nothing of.
 * @param parent   The element it belongs to; the document itself by default.
 * @returns The id of the new node.
 */
export function createFigure(
  builder: StructTreeBuilder,
  alt: string | undefined,
  fallback: string,
  parent: StructNode = builder.root,
): number {
  const node = builder.create('Figure', parent);
  node.alt = alt && alt.trim().length > 0 ? alt : fallback;
  return node.id;
}

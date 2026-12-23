// ECMA-376 Part 1 §22 — OfficeMathML (OMML) serializer. The inverse of
// omml-parser.ts: a MathNode tree → the inner content of an <m:oMath> element
// (the m: namespace is declared by the caller). Covers every node the parser
// produces, so a parse → serialize → parse round-trip preserves the math (WT3).

import type { MathNode } from '@/core/document-model';

/**
 * Serialize a {@link MathNode} tree to the inner content of an `<m:oMath>`
 * element (ECMA-376 Part 1 §22). The inverse of `parseOMath`; the `m:` namespace
 * is declared by the caller, and the output round-trips back through the parser
 * (WT3).
 *
 * @param node The math tree (typically a `row` node).
 * @param rPr  The `w:rPr` its runs and (§22.1.2.23 `m:ctrlPr`) its signs are set
 *             with, or nothing.
 * @returns The serialized OMML markup.
 */
export function omathXml(node: MathNode, rPr = ''): string {
  return ser(node, rPr);
}

/** An element's properties, closed by those of its signs; nothing where it has neither. */
function prXml(tag: string, own: string, rPr: string): string {
  const inner = own + (rPr !== '' ? `<m:ctrlPr>${rPr}</m:ctrlPr>` : '');
  return inner !== '' ? `<m:${tag}>${inner}</m:${tag}>` : '';
}

function ser(node: MathNode, rPr: string): string {
  switch (node.type) {
    case 'row':
      return node.children.map((c) => ser(c, rPr)).join('');
    case 'run':
      return `<m:r>${runPr(node)}${rPr}<m:t xml:space="preserve">${esc(node.text)}</m:t></m:r>`;
    case 'fraction': {
      const type = node.barless ? 'noBar' : node.slanted;
      return (
        '<m:f>' +
        prXml('fPr', type ? `<m:type m:val="${type}"/>` : '', rPr) +
        `<m:num>${ser(node.num, rPr)}</m:num><m:den>${ser(node.den, rPr)}</m:den></m:f>`
      );
    }
    case 'script':
      return scriptXml(node, rPr);
    case 'radical':
      return (
        '<m:rad>' +
        prXml('radPr', node.degree ? '' : '<m:degHide m:val="1"/>', rPr) +
        (node.degree ? `<m:deg>${ser(node.degree, rPr)}</m:deg>` : '<m:deg/>') +
        `<m:e>${ser(node.radicand, rPr)}</m:e></m:rad>`
      );
    case 'nary':
      return (
        '<m:nary>' +
        prXml(
          'naryPr',
          `<m:chr m:val="${attr(node.op)}"/>` +
            (node.limLoc ? `<m:limLoc m:val="${node.limLoc}"/>` : '') +
            (node.sub ? '' : '<m:subHide m:val="1"/>') +
            (node.sup ? '' : '<m:supHide m:val="1"/>'),
          rPr,
        ) +
        `<m:sub>${node.sub ? ser(node.sub, rPr) : ''}</m:sub>` +
        `<m:sup>${node.sup ? ser(node.sup, rPr) : ''}</m:sup>` +
        `<m:e>${ser(node.body, rPr)}</m:e></m:nary>`
      );
    case 'func':
      return `<m:func>${prXml('funcPr', '', rPr)}<m:fName>${ser(node.name, rPr)}</m:fName><m:e>${ser(node.body, rPr)}</m:e></m:func>`;
    case 'limit':
      return (
        `<m:lim${node.pos === 'upp' ? 'Upp' : 'Low'}>` +
        prXml(node.pos === 'upp' ? 'limUppPr' : 'limLowPr', '', rPr) +
        `<m:e>${ser(node.base, rPr)}</m:e><m:lim>${ser(node.lim, rPr)}</m:lim>` +
        `</m:lim${node.pos === 'upp' ? 'Upp' : 'Low'}>`
      );
    case 'delimiter':
      return (
        '<m:d>' +
        prXml(
          'dPr',
          `<m:begChr m:val="${attr(node.begChr)}"/>` +
            (node.sepChr !== undefined ? `<m:sepChr m:val="${attr(node.sepChr)}"/>` : '') +
            `<m:endChr m:val="${attr(node.endChr)}"/>`,
          rPr,
        ) +
        node.children.map((c) => `<m:e>${ser(c, rPr)}</m:e>`).join('') +
        '</m:d>'
      );
    case 'matrix':
      return (
        '<m:m>' +
        prXml('mPr', '', rPr) +
        node.rows
          .map((row) => `<m:mr>${row.map((c) => `<m:e>${ser(c, rPr)}</m:e>`).join('')}</m:mr>`)
          .join('') +
        '</m:m>'
      );
    case 'accent':
      return `<m:acc>${prXml('accPr', `<m:chr m:val="${attr(node.char)}"/>`, rPr)}<m:e>${ser(node.base, rPr)}</m:e></m:acc>`;
    case 'bar':
      return `<m:bar>${prXml('barPr', `<m:pos m:val="${node.pos}"/>`, rPr)}<m:e>${ser(node.base, rPr)}</m:e></m:bar>`;
    case 'groupChr':
      return (
        '<m:groupChr>' +
        prXml(
          'groupChrPr',
          `<m:chr m:val="${attr(node.char)}"/><m:pos m:val="${node.pos}"/>` +
            `<m:vertJc m:val="${(node.pos === 'top') === (node.onChar === true) ? 'top' : 'bot'}"/>`,
          rPr,
        ) +
        `<m:e>${ser(node.base, rPr)}</m:e></m:groupChr>`
      );
    case 'borderBox': {
      const pr =
        (['top', 'bot', 'left', 'right'] as const)
          .filter((side) => node.open?.includes(side))
          .map((side) => `<m:hide${side[0]!.toUpperCase()}${side.slice(1)} m:val="1"/>`)
          .join('') +
        (['h', 'v', 'bltr', 'tlbr'] as const)
          .filter((stroke) => node.strikes?.includes(stroke))
          .map((stroke) => `<m:strike${stroke.toUpperCase()} m:val="1"/>`)
          .join('');
      return `<m:borderBox>${prXml('borderBoxPr', pr, rPr)}<m:e>${ser(node.base, rPr)}</m:e></m:borderBox>`;
    }
    case 'phantom': {
      const pr =
        (node.hidden ? '<m:show m:val="0"/>' : '') +
        (node.zero?.includes('width') ? '<m:zeroWid m:val="1"/>' : '') +
        (node.zero?.includes('ascent') ? '<m:zeroAsc m:val="1"/>' : '') +
        (node.zero?.includes('descent') ? '<m:zeroDesc m:val="1"/>' : '');
      return `<m:phant>${prXml('phantPr', pr, rPr)}<m:e>${ser(node.base, rPr)}</m:e></m:phant>`;
    }
    case 'eqArr':
      return `<m:eqArr>${prXml('eqArrPr', '', rPr)}${node.rows.map((r) => `<m:e>${ser(r, rPr)}</m:e>`).join('')}</m:eqArr>`;
  }
}

// m:sSup / m:sSub / m:sSubSup / m:sPre — the run-script element matching the
// present sub/sup (m:sPre always carries both, empty when absent).
function scriptXml(node: Extract<MathNode, { type: 'script' }>, rPr: string): string {
  const base = `<m:e>${ser(node.base, rPr)}</m:e>`;
  const sub = `<m:sub>${node.sub ? ser(node.sub, rPr) : ''}</m:sub>`;
  const sup = `<m:sup>${node.sup ? ser(node.sup, rPr) : ''}</m:sup>`;
  // CT_SPre has its scripts before the base.
  if (node.pre) return `<m:sPre>${prXml('sPrePr', '', rPr)}${sub}${sup}${base}</m:sPre>`;
  if (node.sub && node.sup)
    return `<m:sSubSup>${prXml('sSubSupPr', '', rPr)}${base}${sub}${sup}</m:sSubSup>`;
  if (node.sub) return `<m:sSub>${prXml('sSubPr', '', rPr)}${base}${sub}</m:sSub>`;
  if (node.sup) return `<m:sSup>${prXml('sSupPr', '', rPr)}${base}${sup}</m:sSup>`;
  return ser(node.base, rPr); // a script with neither degrades to the base
}

// m:rPr — m:nor for ordinary text; m:sty p (upright) | b | bi, absent for
// letters that slant.
function runPr(run: Extract<MathNode, { type: 'run' }>): string {
  if (run.nor) return '<m:rPr><m:nor/></m:rPr>';
  const upright = run.italic === false;
  const sty = run.bold ? (upright ? 'b' : 'bi') : upright ? 'p' : undefined;
  const pr =
    (run.script ? `<m:scr m:val="${run.script}"/>` : '') + (sty ? `<m:sty m:val="${sty}"/>` : '');
  return pr ? `<m:rPr>${pr}</m:rPr>` : '';
}

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function attr(s: string): string {
  return esc(s).replace(/"/g, '&quot;');
}

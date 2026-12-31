/* ==========================================================================
   docx-rtf.js — Zero-dependency client-side DOCX reader & RTF exporter
   - Uses native browser DecompressionStream('deflate-raw') for instant ~10ms
     DOCX unpacking (zero external CDN scripts, zero Microsoft round-trips).
   - Preserves bold, italic, underline, strike, color, alignment, font size,
     line breaks, tabs, lists (numbering.xml), and tables (tbl/tr/tc/gridSpan).
   - Exports genuine Microsoft-Word-compatible .rtf files from the live editor.
   ========================================================================== */

(() => {
  'use strict';

  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  /* ------------------------------------------------------------------------
     Minimal ZIP Reader (Central Directory + Store/Deflate-Raw)
     ------------------------------------------------------------------------ */

  async function inflateRaw(compressedBytes) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('This browser does not support built-in decompression. Use Download .docx or Google/MS Word viewer.');
    }
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    writer.write(compressedBytes);
    writer.close();
    const res = new Response(ds.readable);
    return new Uint8Array(await res.arrayBuffer());
  }

  function findEndOfCentralDirectory(view) {
    const minOffset = Math.max(0, view.byteLength - 65558);
    for (let i = view.byteLength - 22; i >= minOffset; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        return i;
      }
    }
    throw new Error('Invalid .docx archive (missing ZIP directory)');
  }

  function parseZipDirectory(arrayBuffer) {
    const view = new DataView(arrayBuffer);
    const bytes = new Uint8Array(arrayBuffer);
    const eocdOffset = findEndOfCentralDirectory(view);
    const entryCount = view.getUint16(eocdOffset + 10, true);
    let cdOffset = view.getUint32(eocdOffset + 16, true);
    const decoder = new TextDecoder('utf-8');
    const entries = new Map();

    for (let i = 0; i < entryCount; i++) {
      if (view.getUint32(cdOffset, true) !== 0x02014b50) break;
      const compressionMethod = view.getUint16(cdOffset + 10, true);
      const compressedSize = view.getUint32(cdOffset + 20, true);
      const fileNameLen = view.getUint16(cdOffset + 28, true);
      const extraLen = view.getUint16(cdOffset + 30, true);
      const commentLen = view.getUint16(cdOffset + 32, true);
      const localHeaderOffset = view.getUint32(cdOffset + 42, true);
      const nameBytes = bytes.subarray(cdOffset + 46, cdOffset + 46 + fileNameLen);
      const name = decoder.decode(nameBytes);

      entries.set(name, { compressionMethod, compressedSize, localHeaderOffset });
      cdOffset += 46 + fileNameLen + extraLen + commentLen;
    }
    return { entries, view, bytes };
  }

  async function readZipEntryText(zip, name) {
    const entry = zip.entries.get(name);
    if (!entry) return null;
    const { view, bytes } = zip;
    const lh = entry.localHeaderOffset;
    if (view.getUint32(lh, true) !== 0x04034b50) {
      throw new Error(`Corrupt ZIP entry: ${name}`);
    }
    const fileNameLen = view.getUint16(lh + 26, true);
    const extraLen = view.getUint16(lh + 28, true);
    const dataStart = lh + 30 + fileNameLen + extraLen;
    const compressed = bytes.subarray(dataStart, dataStart + entry.compressedSize);

    let raw;
    if (entry.compressionMethod === 0) {
      raw = compressed;
    } else if (entry.compressionMethod === 8) {
      raw = await inflateRaw(compressed);
    } else {
      throw new Error(`Unsupported compression method ${entry.compressionMethod} in ${name}`);
    }
    return new TextDecoder('utf-8').decode(raw);
  }

  /* ------------------------------------------------------------------------
     OOXML Parsing Helpers
     ------------------------------------------------------------------------ */

  function getAttr(el, localName) {
    if (!el) return null;
    return (
      el.getAttributeNS(W_NS, localName) ||
      el.getAttribute(`w:${localName}`) ||
      el.getAttribute(localName)
    );
  }

  function firstChildByLocal(parent, localName) {
    if (!parent) return null;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1 && n.localName === localName) return n;
    }
    return null;
  }

  function childrenByLocal(parent, localName) {
    const out = [];
    if (!parent) return out;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1 && n.localName === localName) out.push(n);
    }
    return out;
  }

  function isToggleOn(parent, localName) {
    const el = firstChildByLocal(parent, localName);
    if (!el) return false;
    const val = getAttr(el, 'val');
    if (val === null || val === undefined || val === '') return true;
    return val !== '0' && val !== 'false' && val !== 'off' && val !== 'none';
  }

  function parseXml(xmlText) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(xmlText, 'application/xml');
    return doc;
  }

  function parseNumberingFormats(numberingXml) {
    const numToAbstract = new Map();
    const abstractLevels = new Map();
    if (!numberingXml) return { numToAbstract, abstractLevels };

    const doc = parseXml(numberingXml);
    const root = doc.documentElement;
    if (!root) return { numToAbstract, abstractLevels };

    for (const abs of childrenByLocal(root, 'abstractNum')) {
      const absId = getAttr(abs, 'abstractNumId');
      const lvls = new Map();
      for (const lvl of childrenByLocal(abs, 'lvl')) {
        const ilvl = getAttr(lvl, 'ilvl') || '0';
        const fmtEl = firstChildByLocal(lvl, 'numFmt');
        const fmt = fmtEl ? getAttr(fmtEl, 'val') : 'bullet';
        const txtEl = firstChildByLocal(lvl, 'lvlText');
        const txt = txtEl ? getAttr(txtEl, 'val') : '';
        lvls.set(ilvl, { fmt, txt });
      }
      abstractLevels.set(absId, lvls);
    }

    for (const num of childrenByLocal(root, 'num')) {
      const numId = getAttr(num, 'numId');
      const absRef = firstChildByLocal(num, 'abstractNumId');
      if (numId && absRef) {
        numToAbstract.set(numId, getAttr(absRef, 'val'));
      }
    }

    return { numToAbstract, abstractLevels };
  }

  function escapeHtml(text) {
    return String(text || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function normalizeColor(val) {
    if (!val || val === 'auto') return null;
    const cleaned = val.replace(/^#/, '');
    if (/^[0-9a-fA-F]{6}$/.test(cleaned)) return `#${cleaned}`;
    return null;
  }

  function normalizeAlign(val) {
    if (!val) return null;
    if (val === 'center') return 'center';
    if (val === 'right' || val === 'end') return 'right';
    if (val === 'both' || val === 'distribute') return 'justify';
    if (val === 'left' || val === 'start') return 'left';
    return null;
  }

  function extractRunHtml(rEl) {
    const rPr = firstChildByLocal(rEl, 'rPr');
    let bold = false;
    let italic = false;
    let underline = false;
    let strike = false;
    let color = null;
    let highlight = null;
    let sizePt = null;
    let vertAlign = null;

    if (rPr) {
      bold = isToggleOn(rPr, 'b');
      italic = isToggleOn(rPr, 'i');
      const uEl = firstChildByLocal(rPr, 'u');
      if (uEl) {
        const uVal = getAttr(uEl, 'val');
        underline = uVal !== 'none' && uVal !== 'false' && uVal !== '0';
      }
      strike = isToggleOn(rPr, 'strike') || isToggleOn(rPr, 'dstrike');
      const cEl = firstChildByLocal(rPr, 'color');
      color = normalizeColor(getAttr(cEl, 'val'));
      const hlEl = firstChildByLocal(rPr, 'highlight');
      if (hlEl) {
        const hlVal = getAttr(hlEl, 'val');
        if (hlVal && hlVal !== 'none') highlight = hlVal;
      }
      const szEl = firstChildByLocal(rPr, 'sz');
      if (szEl) {
        const halfPts = parseInt(getAttr(szEl, 'val'), 10);
        if (!Number.isNaN(halfPts) && halfPts > 0) sizePt = halfPts / 2;
      }
      const vaEl = firstChildByLocal(rPr, 'vertAlign');
      if (vaEl) vertAlign = getAttr(vaEl, 'val');
    }

    let inner = '';
    for (let i = 0; i < rEl.childNodes.length; i++) {
      const ch = rEl.childNodes[i];
      if (ch.nodeType !== 1) continue;
      if (ch.localName === 't') {
        inner += escapeHtml(ch.textContent || '');
      } else if (ch.localName === 'tab') {
        inner += '\u00a0\u00a0\u00a0\u00a0';
      } else if (ch.localName === 'br' || ch.localName === 'cr') {
        inner += '<br>';
      } else if (ch.localName === 'noBreakHyphen') {
        inner += '-';
      }
    }

    if (!inner) return '';

    const styles = [];
    if (color && color.toLowerCase() !== '#000000') styles.push(`color:${color}`);
    if (highlight) styles.push(`background-color:${escapeHtml(highlight)}`);
    if (sizePt && Math.abs(sizePt - 11) > 0.5 && sizePt >= 7 && sizePt <= 36) {
      styles.push(`font-size:${sizePt}pt`);
    }

    let out = inner;
    if (styles.length) out = `<span style="${styles.join(';')}">${out}</span>`;
    if (bold) out = `<strong>${out}</strong>`;
    if (italic) out = `<em>${out}</em>`;
    if (underline) out = `<u>${out}</u>`;
    if (strike) out = `<s>${out}</s>`;
    if (vertAlign === 'superscript') out = `<sup>${out}</sup>`;
    if (vertAlign === 'subscript') out = `<sub>${out}</sub>`;
    return out;
  }

  function renderParagraphHtml(pEl, numbering, listCounters) {
    const pPr = firstChildByLocal(pEl, 'pPr');
    const alignEl = firstChildByLocal(pPr, 'jc');
    const align = normalizeAlign(getAttr(alignEl, 'val'));
    const pStyleEl = firstChildByLocal(pPr, 'pStyle');
    const pStyle = (getAttr(pStyleEl, 'val') || '').toLowerCase();

    const spacingEl = firstChildByLocal(pPr, 'spacing');
    const styles = [];
    if (align) styles.push(`text-align:${align}`);

    // List item prefix
    let listPrefix = '';
    const numPr = firstChildByLocal(pPr, 'numPr');
    if (numPr) {
      const ilvlEl = firstChildByLocal(numPr, 'ilvl');
      const numIdEl = firstChildByLocal(numPr, 'numId');
      const ilvl = ilvlEl ? getAttr(ilvlEl, 'val') || '0' : '0';
      const numId = numIdEl ? getAttr(numIdEl, 'val') : null;
      if (numId && numId !== '0') {
        const absId = numbering.numToAbstract.get(numId);
        const lvlInfo = absId ? numbering.abstractLevels.get(absId)?.get(ilvl) : null;
        const fmt = lvlInfo?.fmt || 'bullet';
        const indentPx = 18 + parseInt(ilvl, 10) * 18;
        styles.push(`padding-left:${indentPx}px`, 'text-indent:-14px');
        if (fmt === 'bullet') {
          listPrefix = '<span class="doc-list-marker">&bull;&nbsp;</span>';
        } else {
          const counterKey = `${numId}:${ilvl}`;
          const next = (listCounters.get(counterKey) || 0) + 1;
          listCounters.set(counterKey, next);
          const marker = formatListNumber(next, fmt);
          listPrefix = `<span class="doc-list-marker">${escapeHtml(marker)}.&nbsp;</span>`;
        }
      }
    }

    if (spacingEl) {
      const afterTwips = parseInt(getAttr(spacingEl, 'after'), 10);
      if (!Number.isNaN(afterTwips) && afterTwips > 0) {
        const afterPx = Math.min(Math.round(afterTwips / 15), 24);
        styles.push(`margin-bottom:${afterPx}px`);
      }
    }

    let content = '';
    for (let i = 0; i < pEl.childNodes.length; i++) {
      const ch = pEl.childNodes[i];
      if (ch.nodeType !== 1) continue;
      if (ch.localName === 'r') {
        content += extractRunHtml(ch);
      } else if (ch.localName === 'hyperlink') {
        for (const r of childrenByLocal(ch, 'r')) {
          content += extractRunHtml(r);
        }
      }
    }

    const isBlank = !content || !content.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim();
    const styleAttr = styles.length ? ` style="${styles.join(';')}"` : '';

    if (isBlank && !listPrefix) {
      return `<p class="doc-empty-line" style="margin:0"><br></p>`;
    }

    const isHeading = pStyle.startsWith('heading') || pStyle === 'title';
    if (isHeading && !listPrefix) {
      return `<h3 class="doc-heading"${styleAttr}>${content}</h3>`;
    }

    return `<p${styleAttr}>${listPrefix}${content}</p>`;
  }

  function formatListNumber(n, fmt) {
    if (fmt === 'lowerLetter') return String.fromCharCode(96 + ((n - 1) % 26) + 1);
    if (fmt === 'upperLetter') return String.fromCharCode(64 + ((n - 1) % 26) + 1);
    if (fmt === 'lowerRoman') return toRoman(n).toLowerCase();
    if (fmt === 'upperRoman') return toRoman(n);
    return String(n);
  }

  function toRoman(num) {
    const map = [
      [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
    ];
    let n = num;
    let out = '';
    for (const [val, sym] of map) {
      while (n >= val) { out += sym; n -= val; }
    }
    return out || String(num);
  }

  function renderTableHtml(tblEl, numbering, listCounters) {
    const rows = childrenByLocal(tblEl, 'tr');
    if (!rows.length) return '';
    let html = '<table class="doc-table"><tbody>';
    for (const tr of rows) {
      html += '<tr>';
      const cells = childrenByLocal(tr, 'tc');
      for (const tc of cells) {
        const tcPr = firstChildByLocal(tc, 'tcPr');
        const gsEl = firstChildByLocal(tcPr, 'gridSpan');
        const colspan = gsEl ? parseInt(getAttr(gsEl, 'val'), 10) : 1;
        const vmEl = firstChildByLocal(tcPr, 'vMerge');
        if (vmEl && !getAttr(vmEl, 'val')) {
          // continuation cell in vertical merge — keep subtle empty td
          html += `<td${colspan > 1 ? ` colspan="${colspan}"` : ''}></td>`;
          continue;
        }
        const shdEl = firstChildByLocal(tcPr, 'shd');
        const fill = shdEl ? normalizeColor(getAttr(shdEl, 'fill')) : null;
        const tdStyle = fill && fill.toLowerCase() !== '#ffffff' ? ` style="background:${fill}"` : '';
        const spanAttr = colspan > 1 ? ` colspan="${colspan}"` : '';
        let inner = '';
        for (let i = 0; i < tc.childNodes.length; i++) {
          const ch = tc.childNodes[i];
          if (ch.nodeType !== 1) continue;
          if (ch.localName === 'p') {
            inner += renderParagraphHtml(ch, numbering, listCounters);
          } else if (ch.localName === 'tbl') {
            inner += renderTableHtml(ch, numbering, listCounters);
          }
        }
        html += `<td${spanAttr}${tdStyle}>${inner || '<p><br></p>'}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody></table>';
    return html;
  }

  /* ------------------------------------------------------------------------
     Public: parseDocxArrayBuffer(arrayBuffer)
     ------------------------------------------------------------------------ */

  async function parseDocxArrayBuffer(arrayBuffer) {
    const zip = parseZipDirectory(arrayBuffer);
    const docXml = await readZipEntryText(zip, 'word/document.xml');
    if (!docXml) throw new Error('Invalid .docx file (missing word/document.xml)');

    const numberingXml = await readZipEntryText(zip, 'word/numbering.xml');
    const numbering = parseNumberingFormats(numberingXml);
    const hasImages = /<w:(drawing|pict)\b/.test(docXml);

    const doc = parseXml(docXml);
    const body = doc.getElementsByTagNameNS(W_NS, 'body')[0] || doc.getElementsByTagName('w:body')[0];
    if (!body) throw new Error('Invalid .docx file (missing document body)');

    const listCounters = new Map();
    let html = '';
    for (let i = 0; i < body.childNodes.length; i++) {
      const ch = body.childNodes[i];
      if (ch.nodeType !== 1) continue;
      if (ch.localName === 'p') {
        html += renderParagraphHtml(ch, numbering, listCounters);
      } else if (ch.localName === 'tbl') {
        html += renderTableHtml(ch, numbering, listCounters);
      }
    }

    return { html: html || '<p><br></p>', hasImages };
  }

  /* ------------------------------------------------------------------------
     Public: htmlToRtf(rootEl, fontName, baseFontSizePt)
     Converts live editable HTML DOM -> genuine Word-compatible .rtf file
     ------------------------------------------------------------------------ */

  function rtfEscapeText(str) {
    let out = '';
    for (let i = 0; i < str.length; i++) {
      const code = str.charCodeAt(i);
      if (code === 0x5c || code === 0x7b || code === 0x7d) {
        out += '\\' + str[i];
      } else if (code === 0x0a) {
        out += '\\line ';
      } else if (code === 0x09) {
        out += '\\tab ';
      } else if (code === 0xa0) {
        out += '\\~';
      } else if (code >= 0x20 && code <= 0x7e) {
        out += str[i];
      } else if (code > 0x7e) {
        const signed = code > 32767 ? code - 65536 : code;
        out += `\\u${signed}?`;
      }
    }
    return out;
  }

  function renderInlineNodesToRtf(node, fmt) {
    if (!node) return '';
    if (node.nodeType === 3) {
      const text = node.nodeValue || '';
      if (!text) return '';
      const prefixes = [];
      if (fmt.bold) prefixes.push('\\b');
      if (fmt.italic) prefixes.push('\\i');
      if (fmt.underline) prefixes.push('\\ul');
      if (fmt.strike) prefixes.push('\\strike');
      if (fmt.sizeHalfPt) prefixes.push(`\\fs${fmt.sizeHalfPt}`);
      const escaped = rtfEscapeText(text);
      if (!prefixes.length) return escaped;
      return `{${prefixes.join('')} ${escaped}}`;
    }
    if (node.nodeType !== 1) return '';

    const tag = node.tagName.toLowerCase();
    if (tag === 'br') return '\\line ';

    const nextFmt = { ...fmt };
    if (tag === 'strong' || tag === 'b') nextFmt.bold = true;
    if (tag === 'em' || tag === 'i') nextFmt.italic = true;
    if (tag === 'u') nextFmt.underline = true;
    if (tag === 's' || tag === 'strike' || tag === 'del') nextFmt.strike = true;

    const st = node.style;
    if (st) {
      if (st.fontWeight === 'bold' || parseInt(st.fontWeight, 10) >= 600) nextFmt.bold = true;
      if (st.fontStyle === 'italic') nextFmt.italic = true;
      if (st.textDecoration && st.textDecoration.includes('underline')) nextFmt.underline = true;
      if (st.textDecoration && st.textDecoration.includes('line-through')) nextFmt.strike = true;
      if (st.fontSize && st.fontSize.endsWith('pt')) {
        const pt = parseFloat(st.fontSize);
        if (!Number.isNaN(pt) && pt > 0) nextFmt.sizeHalfPt = Math.round(pt * 2);
      }
    }

    let out = '';
    for (let i = 0; i < node.childNodes.length; i++) {
      out += renderInlineNodesToRtf(node.childNodes[i], nextFmt);
    }
    return out;
  }

  function rtfAlignCode(el) {
    const align = (el.style && el.style.textAlign) || el.getAttribute?.('align') || '';
    if (align === 'center') return '\\qc';
    if (align === 'right') return '\\qr';
    if (align === 'justify') return '\\qj';
    return '\\ql';
  }

  function htmlToRtf(rootEl, fontName = 'Calibri', fontSizePt = 11) {
    const baseHalfPt = Math.round(fontSizePt * 2);
    const safeFont = String(fontName || 'Calibri').replace(/[;{}]/g, '');

    let body = '';
    let lastWasBlank = false;
    const walkBlock = (el, inCell = false) => {
      if (!el) return;
      if (el.nodeType === 3) {
        const txt = (el.nodeValue || '').trim();
        if (txt) {
          lastWasBlank = false;
          body += rtfEscapeText(txt) + (inCell ? '' : '\\par\n');
        }
        return;
      }
      if (el.nodeType !== 1) return;

      const tag = el.tagName.toLowerCase();
      if (tag === 'table') {
        const rows = el.querySelectorAll(':scope > tbody > tr, :scope > tr');
        rows.forEach((tr) => {
          const cells = Array.from(tr.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH');
          if (!cells.length) return;
          const totalWidthTwips = 9360; // ~6.5 inches usable width
          const totalSpan = cells.reduce((s, c) => s + (parseInt(c.getAttribute('colspan'), 10) || 1), 0);
          let accX = 0;
          body += '\\trowd\\trgaph108\\trleft-108\n';
          for (const c of cells) {
            const span = parseInt(c.getAttribute('colspan'), 10) || 1;
            accX += Math.round((totalWidthTwips * span) / totalSpan);
            body += `\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10\\cellx${accX}`;
          }
          body += '\n';
          for (const c of cells) {
            body += '\\pard\\intbl\\ql ';
            const cellParts = [];
            for (const ch of c.childNodes) {
              if (ch.nodeType === 1 && (ch.tagName === 'P' || ch.tagName === 'DIV' || ch.tagName === 'H3')) {
                cellParts.push(renderInlineNodesToRtf(ch, { bold: c.tagName === 'TH', sizeHalfPt: baseHalfPt }));
              } else {
                cellParts.push(renderInlineNodesToRtf(ch, { bold: c.tagName === 'TH', sizeHalfPt: baseHalfPt }));
              }
            }
            body += cellParts.join('\\line ') + '\\cell\n';
          }
          body += '\\row\n';
        });
        body += '\\pard\\ql\\sa0\\sb0\\sl240\\slmult1\\par\n';
        lastWasBlank = true;
        return;
      }

      if (tag === 'ul' || tag === 'ol') {
        lastWasBlank = false;
        let idx = 1;
        for (const li of el.children) {
          if (li.tagName !== 'LI') continue;
          const prefix = tag === 'ol' ? `${idx++}. ` : '\\u8226? ';
          const content = renderInlineNodesToRtf(li, { sizeHalfPt: baseHalfPt });
          body += `\\pard\\li360\\fi-200\\ql\\sa0\\sb0\\sl240\\slmult1\\fs${baseHalfPt} ${prefix}${content}\\par\n`;
        }
        return;
      }

      if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
        lastWasBlank = false;
        const align = rtfAlignCode(el);
        const content = renderInlineNodesToRtf(el, { bold: true, sizeHalfPt: baseHalfPt + 2 });
        body += `\\pard${align}\\sa0\\sb0\\sl240\\slmult1\\fs${baseHalfPt + 2} ${content}\\par\n`;
        return;
      }

      if (tag === 'p' || tag === 'div') {
        // Check if div wraps block children
        const hasBlockChild = Array.from(el.children).some((c) =>
          ['P', 'DIV', 'TABLE', 'UL', 'OL', 'H1', 'H2', 'H3', 'H4'].includes(c.tagName)
        );
        if (hasBlockChild) {
          for (const ch of el.childNodes) walkBlock(ch, inCell);
          return;
        }
        const align = rtfAlignCode(el);
        const content = renderInlineNodesToRtf(el, { sizeHalfPt: baseHalfPt });
        if (!content || content === '\\line ') {
          if (!lastWasBlank) {
            body += `\\pard${align}\\sa0\\sb0\\sl240\\slmult1\\fs${baseHalfPt}\\par\n`;
            lastWasBlank = true;
          }
        } else {
          lastWasBlank = false;
          body += `\\pard${align}\\sa0\\sb0\\sl240\\slmult1\\fs${baseHalfPt} ${content}\\par\n`;
        }
        return;
      }

      lastWasBlank = false;
      body += `\\pard\\ql\\sa0\\sb0\\sl240\\slmult1\\fs${baseHalfPt} ${renderInlineNodesToRtf(el, { sizeHalfPt: baseHalfPt })}\\par\n`;
    };

    for (const ch of rootEl.childNodes) walkBlock(ch, false);

    return (
      `{\\rtf1\\ansi\\ansicpg1252\\deff0\\nouicompat\n` +
      `{\\fonttbl{\\f0\\fswiss\\fcharset0 ${safeFont};}}\n` +
      `{\\colortbl ;\\red0\\green0\\blue0;}\n` +
      `\\viewkind4\\uc1\\pard\\sa0\\sb0\\sl240\\slmult1\\f0\\fs${baseHalfPt}\\cf1\n` +
      body +
      `}`
    );
  }

  /* ------------------------------------------------------------------------
     Helpers: compact MS Word / RIS clipboard HTML & clean plain text
     ------------------------------------------------------------------------ */

  const WORD_ZERO_SPACE_CSS =
    'margin:0;margin-top:0;margin-bottom:.0001pt;mso-para-margin:0cm;mso-para-margin-top:0cm;mso-para-margin-bottom:.0001pt;line-height:normal;';

  const WORD_CLIPBOARD_STYLE =
    '<style>' +
    'p,h1,h2,h3,h4,li,div{' +
    'margin:0 !important;margin-top:0 !important;margin-bottom:.0001pt !important;' +
    'padding-top:0 !important;padding-bottom:0 !important;' +
    'mso-para-margin:0cm !important;mso-para-margin-top:0cm !important;mso-para-margin-bottom:.0001pt !important;' +
    'line-height:normal !important;' +
    '}' +
    'ul,ol{margin-top:0 !important;margin-bottom:0 !important;}' +
    '</style>';

  function isEmptyBlockEl(el) {
    if (!el || el.nodeType !== 1) return false;
    if (el.querySelector('table,img,ul,ol')) return false;
    const raw = (el.textContent || '').replace(/[\u200B\u00A0]/g, '').trim();
    return raw.length === 0;
  }

  function applyWordZeroSpacing(el, isHeading) {
    const existing = [];
    if (el.style) {
      if (el.style.textAlign) existing.push(`text-align:${el.style.textAlign}`);
      if (el.style.paddingLeft) existing.push(`padding-left:${el.style.paddingLeft}`);
      if (el.style.textIndent) existing.push(`text-indent:${el.style.textIndent}`);
      if (el.style.fontSize) existing.push(`font-size:${el.style.fontSize}`);
      if (el.style.color) existing.push(`color:${el.style.color}`);
      if (el.style.backgroundColor) existing.push(`background-color:${el.style.backgroundColor}`);
    }
    if (isHeading && (!el.style || !el.style.fontWeight)) {
      existing.push('font-weight:bold');
    }
    const prefix = existing.length ? `${existing.join(';')};` : '';
    el.setAttribute('style', `${prefix}${WORD_ZERO_SPACE_CSS}`);
    el.removeAttribute('class');
  }

  function collapseConsecutiveEmptyBlocks(container) {
    let prevWasEmpty = false;
    const children = Array.from(container.children);
    for (const child of children) {
      const tag = child.tagName.toLowerCase();
      if (tag === 'table' || tag === 'ul' || tag === 'ol') {
        prevWasEmpty = false;
        continue;
      }
      if (isEmptyBlockEl(child)) {
        if (prevWasEmpty) {
          child.remove();
        } else {
          prevWasEmpty = true;
        }
      } else {
        prevWasEmpty = false;
      }
    }
    // Trim leading/trailing empty spacer paragraphs
    while (container.firstElementChild && isEmptyBlockEl(container.firstElementChild)) {
      container.firstElementChild.remove();
    }
    while (container.lastElementChild && isEmptyBlockEl(container.lastElementChild)) {
      container.lastElementChild.remove();
    }
  }

  function buildCompactClipboardHtml(rootEl) {
    const clone = rootEl.cloneNode(true);
    collapseConsecutiveEmptyBlocks(clone);

    const blocks = clone.querySelectorAll('p, h1, h2, h3, h4, li');
    blocks.forEach((el) => {
      const tag = el.tagName.toLowerCase();
      const isHeading = tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4';
      applyWordZeroSpacing(el, isHeading);
    });

    // Clean internal classes on tables/spans and ensure compact cell paragraphs
    clone.querySelectorAll('table').forEach((tbl) => {
      tbl.removeAttribute('class');
      tbl.setAttribute('border', '1');
      tbl.setAttribute('cellpadding', '4');
      tbl.setAttribute('cellspacing', '0');
      tbl.setAttribute('style', 'border-collapse:collapse;width:100%;margin:4pt 0;');
    });
    clone.querySelectorAll('td, th').forEach((cell) => {
      cell.removeAttribute('class');
      const existing = [];
      if (cell.style && cell.style.textAlign) existing.push(`text-align:${cell.style.textAlign}`);
      if (cell.style && cell.style.backgroundColor) existing.push(`background-color:${cell.style.backgroundColor}`);
      existing.push('border:1px solid #000000;padding:3pt 6pt;vertical-align:top;');
      cell.setAttribute('style', existing.join(';'));
    });
    clone.querySelectorAll('.doc-list-marker').forEach((sp) => sp.removeAttribute('class'));

    // Replace empty <p><br></p> content with &nbsp; so Word keeps exact single-line height
    clone.querySelectorAll('p').forEach((p) => {
      if (isEmptyBlockEl(p)) {
        p.innerHTML = '&nbsp;';
      }
    });

    return `<html><head><meta charset="utf-8">${WORD_CLIPBOARD_STYLE}</head><body>${clone.innerHTML}</body></html>`;
  }

  function buildCleanPlainText(rootEl) {
    const clone = rootEl.cloneNode(true);
    collapseConsecutiveEmptyBlocks(clone);
    const lines = [];
    const walk = (node) => {
      for (const ch of node.childNodes) {
        if (ch.nodeType === 3) {
          const t = (ch.nodeValue || '').trim();
          if (t) lines.push(t);
          continue;
        }
        if (ch.nodeType !== 1) continue;
        const tag = ch.tagName.toLowerCase();
        if (tag === 'table') {
          ch.querySelectorAll('tr').forEach((tr) => {
            const cells = Array.from(tr.children)
              .filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
              .map((c) => (c.textContent || '').replace(/\s+/g, ' ').trim());
            if (cells.length) lines.push(cells.join('\t'));
          });
        } else if (tag === 'ul' || tag === 'ol') {
          let i = 1;
          Array.from(ch.children).forEach((li) => {
            if (li.tagName !== 'LI') return;
            const txt = (li.textContent || '').replace(/\s+/g, ' ').trim();
            if (txt) lines.push(tag === 'ol' ? `${i++}. ${txt}` : `• ${txt}`);
          });
        } else if (tag === 'p' || tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4' || tag === 'div') {
          const hasBlockChild = Array.from(ch.children).some((c) =>
            ['P', 'DIV', 'TABLE', 'UL', 'OL', 'H1', 'H2', 'H3', 'H4'].includes(c.tagName)
          );
          if (hasBlockChild) {
            walk(ch);
          } else if (isEmptyBlockEl(ch)) {
            if (lines.length > 0 && lines[lines.length - 1] !== '') lines.push('');
          } else {
            const tmp = ch.cloneNode(true);
            tmp.querySelectorAll('br').forEach((br) => br.replaceWith('\n'));
            const rawLines = (tmp.textContent || '').replace(/\u00A0/g, ' ').split('\n');
            rawLines.forEach((line) => {
              const cleaned = line.replace(/[ \t]+/g, ' ').trim();
              if (cleaned) lines.push(cleaned);
            });
          }
        }
      }
    };
    walk(clone);
    while (lines.length && lines[lines.length - 1] === '') lines.pop();
    return lines.join('\n');
  }

  /* ------------------------------------------------------------------------
     Public: copyRichHtmlAndText(rootEl)
     Copies both compact MS-Word-safe formatted HTML and clean single-spaced plain text
     ------------------------------------------------------------------------ */

  async function copyRichHtmlAndText(rootEl) {
    const html = buildCompactClipboardHtml(rootEl);
    const text = buildCleanPlainText(rootEl);

    // Strategy 1: Async Clipboard API with ClipboardItem (preferred on modern mobile & desktop)
    if (navigator.clipboard && typeof ClipboardItem !== 'undefined') {
      try {
        const htmlBlob = new Blob([html], { type: 'text/html' });
        const textBlob = new Blob([text], { type: 'text/plain' });
        await navigator.clipboard.write([
          new ClipboardItem({ 'text/html': htmlBlob, 'text/plain': textBlob }),
        ]);
        return true;
      } catch {
        /* fallback to execCommand copy event listener below */
      }
    }

    // Strategy 2: execCommand('copy') with custom copy event (works in older Android WebViews)
    try {
      let copiedRich = false;
      const listener = (e) => {
        if (e.clipboardData) {
          e.preventDefault();
          e.clipboardData.setData('text/html', html);
          e.clipboardData.setData('text/plain', text);
          copiedRich = true;
        }
      };
      document.addEventListener('copy', listener);
      const ok = document.execCommand('copy');
      document.removeEventListener('copy', listener);
      if (ok && copiedRich) return true;
    } catch {
      /* fallback to plain text below */
    }

    await navigator.clipboard.writeText(text);
    return false;
  }

  window.RadDocxRtf = {
    parseDocxArrayBuffer,
    htmlToRtf,
    copyRichHtmlAndText,
    buildCleanPlainText,
  };
})();

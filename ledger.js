// 사진대지: 편집 화면 + 엑셀(.xlsx)·PDF 만들기 (외부 라이브러리 없이 오프라인 동작)
// A4 세로, 한 장에 사진 2칸. 사진은 같은 크기로 가운데를 맞춰 자름
const Ledger = (() => {
  const enc = new TextEncoder();
  const esc = s => String(s ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const day = t => { const d = new Date(t), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${z(d.getMonth()+1)}-${z(d.getDate())}`; };
  // 제목이 같은 사진끼리 2장씩 묶음 (제목이 바뀌면 새 장)
  const bytes = async b => new Uint8Array(await b.arrayBuffer());
  // 제목이 같은 사진끼리 2장씩 묶음
  function paginate(list, per = 2) {
    const groups = new Map();
    for (const p of list) { const t = (p.title || '').trim() || '사진대지'; if (!groups.has(t)) groups.set(t, []); groups.get(t).push(p); }
    const pages = [];
    for (const [title, g] of groups) for (let i = 0; i < g.length; i += per) pages.push({ title, photos: g.slice(i, i + per) });
    return pages;
  }
  // ---------- zip (무압축) ----------
  const CRC = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc32 = u => { let c = ~0; for (const b of u) c = CRC[(c ^ b) & 255] ^ (c >>> 8); return (~c) >>> 0; };
  function zip(files) {
    const parts = [], central = []; let off = 0, csize = 0;
    const rec = list => { const n = list.reduce((a, [s]) => a + s, 0), v = new DataView(new ArrayBuffer(n)); let p = 0;
      for (const [s, x] of list) { s === 2 ? v.setUint16(p, x, true) : v.setUint32(p, x, true); p += s; } return new Uint8Array(v.buffer); };
    for (const [name, content] of files) {
      const data = typeof content === 'string' ? enc.encode(content) : content, nm = enc.encode(name), crc = crc32(data);
      const common = [[2,20],[2,0x0800],[2,0],[2,0],[2,0x21],[4,crc],[4,data.length],[4,data.length],[2,nm.length],[2,0]];
      const local = rec([[4,0x04034b50], ...common]); parts.push(local, nm, data);
      const cen = rec([[4,0x02014b50],[2,20], ...common, [2,0],[2,0],[2,0],[4,0],[4,off]]); central.push(cen, nm);
      off += local.length + nm.length + data.length; csize += cen.length + nm.length;
    }
    const end = rec([[4,0x06054b50],[2,0],[2,0],[2,files.length],[2,files.length],[4,csize],[4,off],[2,0]]);
    return new Blob([...parts, ...central, end], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  // 2칸 양식: 번호·위치 / 내용(시설물·설명)
  const num = n => String(n).padStart(3, '0');
  const place = p => p.station || '';
  async function wide(blob) { // 엑셀 2칸: 칸 비율(1.8)의 흰 바탕 가운데에 3:2 사진
    const bmp = await createImageBitmap(blob), c = document.createElement('canvas'); c.width = 1080; c.height = 600;
    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, 1080, 600);
    cover(g, bmp, 135, 30, 810, 540);
    g.lineWidth = 2; g.strokeStyle = '#000'; g.strokeRect(1, 1, 1078, 598);
    return new Promise(res => c.toBlob(res, 'image/jpeg', 0.88));
  }
  function cover(g, bmp, x, y, w, h) { // 칸을 꽉 채우도록 가운데를 잘라 그림
    const k = Math.max(w / bmp.width, h / bmp.height), sw = w / k, sh = h / k;
    g.drawImage(bmp, (bmp.width - sw) / 2, (bmp.height - sh) / 2, sw, sh, x, y, w, h);
  }

  // ---------- 엑셀 ----------
  async function xlsx(list, project, note) {
    const PHOTO_H = 295, rows = [], merges = [], breaks = [], anchors = [], rels = [], media = [];
    const cell = (ref, v, s) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    const addRow = (h, cells) => { const r = rows.length + 1; rows.push(`<row r="${r}" ht="${h}" customHeight="1">${cells(r)}</row>`); return r; };
    const all = (r, st, v) => ['A','B','C','D'].map((c, i) => cell(c + r, i ? '' : v, st)).join('');
    const at = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    const pages = paginate(list); let n = 0;
    for (let pi = 0; pi < pages.length; pi++) {
      const { title, photos } = pages[pi];
      let r = addRow(40, r => all(r, 5, title)); merges.push(`A${r}:D${r}`);
      r = addRow(14, r => project ? cell('A' + r, '공사명 : ' + project, 4) : ''); merges.push(`A${r}:D${r}`);
      for (const p of photos) {
        const top = addRow(PHOTO_H, r => all(r, 2, '')); merges.push(`A${top}:D${top}`);
        n++;
        anchors.push(`<xdr:twoCellAnchor editAs="oneCell">${at('from', 0, top - 1)}${at('to', 4, top)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="photo${n}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${n}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`);
        rels.push(`<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${n}.jpeg"/>`);
        media.push([`xl/media/image${n}.jpeg`, await bytes(await wide(p.blob))]);
        addRow(24, r => cell('A' + r, '번호', 3) + cell('B' + r, num(n), 6) + cell('C' + r, '위치', 3) + cell('D' + r, place(p), 6));
        r = addRow(24, r => cell('A' + r, '내용', 3) + cell('B' + r, p.fac, 6) + cell('C' + r, '', 6) + cell('D' + r, p.desc, 6)); merges.push(`B${r}:C${r}`);
      }
      if (note) { r = addRow(30, r => cell('A' + r, '※ ' + note, 4)); merges.push(`A${r}:D${r}`); }
      if (pi < pages.length - 1) breaks.push(rows.length);
    }

    const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const NS = 'http://schemas.openxmlformats.org/', R = NS + 'officeDocument/2006/relationships', CT = 'application/vnd.openxmlformats-officedocument.';
    const relFile = list => `${H}<Relationships xmlns="${NS}package/2006/relationships">${list}</Relationships>`;
    const rel = (type, target) => `<Relationship Id="rId1" Type="${R}/${type}" Target="${target}"/>`;
    const thin = '<left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/>';
    const xf = (font, fill, border, h) => `<xf numFmtId="0" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="${h}" vertical="center" wrapText="1"/></xf>`;
    const font = (sz, b) => `<font>${b ? '<b/>' : ''}<sz val="${sz}"/><name val="맑은 고딕"/></font>`;
    return zip([
      ['[Content_Types].xml', `${H}<Types xmlns="${NS}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/xl/workbook.xml" ContentType="${CT}spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}spreadsheetml.styles+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="${CT}drawing+xml"/></Types>`],
      ['_rels/.rels', relFile(rel('officeDocument', 'xl/workbook.xml'))],
      ['xl/workbook.xml', `${H}<workbook xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${R}"><sheets><sheet name="사진대지" sheetId="1" r:id="rId1"/></sheets></workbook>`],
      ['xl/_rels/workbook.xml.rels', relFile(rel('worksheet', 'worksheets/sheet1.xml') + `<Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/>`)],
      ['xl/styles.xml', `${H}<styleSheet xmlns="${NS}spreadsheetml/2006/main"><fonts count="3">${font(11)}${font(20, 1)}${font(10, 1)}</fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDEFF2"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${thin}</border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="7"><xf/>${xf(1,0,0,'center')}${xf(0,0,1,'left')}${xf(2,2,1,'center')}${xf(0,0,0,'left')}${xf(1,0,1,'center')}${xf(0,0,1,'center')}</cellXfs></styleSheet>`],
      ['xl/worksheets/sheet1.xml', `${H}<worksheet xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${R}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols>${[13, 17, 17, 39].map((w, i) => `<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.join('')}</sheetData><mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells><printOptions horizontalCentered="1"/><pageMargins left="0.4" right="0.4" top="0.4" bottom="0.4" header="0" footer="0"/><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>${breaks.length ? `<rowBreaks count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.map(b => `<brk id="${b}" max="16383" man="1"/>`).join('')}</rowBreaks>` : ''}<drawing r:id="rId1"/></worksheet>`],
      ['xl/worksheets/_rels/sheet1.xml.rels', relFile(rel('drawing', '../drawings/drawing1.xml'))],
      ['xl/drawings/drawing1.xml', `${H}<xdr:wsDr xmlns:xdr="${NS}drawingml/2006/spreadsheetDrawing" xmlns:a="${NS}drawingml/2006/main" xmlns:r="${R}">${anchors.join('')}</xdr:wsDr>`],
      ['xl/drawings/_rels/drawing1.xml.rels', relFile(rels.join(''))],
      ...media
    ]);
  }

  // ---------- PDF (페이지를 그림으로 그려 담음: 한글 글꼴 문제 없음) ----------
  async function drawTwo({ title, photos }, project, note, start) {
    const W = 1240, H = 1754, L = 80, TW = W - L * 2;
    const c = document.createElement('canvas'); c.width = W; c.height = H;
    const g = c.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.strokeStyle = '#222'; g.lineWidth = 2;
    g.fillStyle = '#000'; g.textBaseline = 'middle'; g.textAlign = 'center';
    const F = (px, b) => g.font = `${b ? 'bold ' : ''}${px}px "Noto Sans KR","Noto Sans CJK KR","Malgun Gothic",sans-serif`;
    g.strokeRect(280, 55, 680, 100); F(46, 1); g.fillText(title, W / 2, 107, 640);
    if (project) { F(22); g.textAlign = 'left'; g.fillText('공사명 : ' + project, L, 180); }
    const cells = (y, list) => { let x = L; for (const [w, v, head] of list) {
      if (head) { g.fillStyle = '#edeff2'; g.fillRect(x, y, w, 58); g.fillStyle = '#000'; }
      g.strokeRect(x, y, w, 58); F(24, head); g.textAlign = 'center';
      let t = String(v || ''); if (g.measureText(t).width > w - 20) { while (t && g.measureText(t + '…').width > w - 20) t = t.slice(0, -1); t += '…'; }
      g.fillText(t, x + w / 2, y + 29); x += w; } };
    for (let i = 0; i < photos.length; i++) {
      const p = photos[i]; let y = 200 + i * 726;
      g.strokeRect(L, y, TW, 610);
      cover(g, await createImageBitmap(p.blob), (W - 855) / 2, y + 20, 855, 570);
      cells(y + 610, [[180, '번호', 1], [220, num(start + i)], [180, '위치', 1], [TW - 580, place(p)]]);
      cells(y + 668, [[180, '내용', 1], [400, p.fac], [TW - 580, p.desc]]);
    }
    if (note) { F(22); g.textAlign = 'left'; g.fillText('※ ' + note, L, 1694, TW); }
    const jpg = await new Promise(res => c.toBlob(res, 'image/jpeg', 0.9));
    return { w: W, h: H, data: await bytes(jpg) };
  }
  // 역 비교: 한 장에 3쌍 (왼쪽 A역, 오른쪽 B역, 아래 코멘트)
  async function drawCompare(rows, a, b) {
    const W = 1240, H = 1754, L = 60, TW = W - L * 2, HW = TW / 2;
    const c = document.createElement('canvas'); c.width = W; c.height = H;
    const g = c.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.strokeStyle = '#222'; g.lineWidth = 2;
    g.textBaseline = 'middle'; g.textAlign = 'center';
    const F = (px, bold) => g.font = `${bold ? 'bold ' : ''}${px}px "Noto Sans KR","Noto Sans CJK KR","Malgun Gothic",sans-serif`;
    const box = (x, y, w, h, fill) => { if (fill) { g.fillStyle = fill; g.fillRect(x, y, w, h); } g.strokeRect(x, y, w, h); g.fillStyle = '#000'; };
    g.fillStyle = '#000'; F(40, 1); g.fillText(`${a} · ${b} 시공 비교`, W / 2, 70, TW);
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i]; let y = 130 + i * 535;
      box(L, y, TW, 44, '#edeff2'); F(24, 1); g.fillText(r.fac, W / 2, y + 22);
      y += 44;
      for (const [j, p, st] of [[0, r.a, a], [1, r.b, b]]) {
        const x = L + j * HW;
        box(x, y, HW, 36); F(22, 1); g.fillText(st, x + HW / 2, y + 18);
        box(x, y + 36, HW, 340);
        if (p) { const bmp = await createImageBitmap(p.blob), k = Math.min((HW - 12) / bmp.width, 328 / bmp.height);
          g.drawImage(bmp, x + (HW - bmp.width * k) / 2, y + 42 + (328 - bmp.height * k) / 2, bmp.width * k, bmp.height * k); bmp.close(); }
        else { F(24); g.fillText('사진 없음', x + HW / 2, y + 206); }
      }
      y += 376;
      box(L, y, 140, 90, '#edeff2'); box(L + 140, y, TW - 140, 90); F(22, 1); g.fillText('코멘트', L + 70, y + 45);
      F(22); g.textAlign = 'left'; const lines = [''];
      for (const ch of r.comment || '') { if (ch === '\n' || g.measureText(lines[lines.length - 1] + ch).width > TW - 170) lines.push(ch === '\n' ? '' : ch); else lines[lines.length - 1] += ch; }
      if (lines.length > 3) { lines.length = 3; lines[2] = lines[2].slice(0, -1) + '…'; }
      lines.forEach((t, k) => g.fillText(t, L + 155, y + 45 + (k - (lines.length - 1) / 2) * 28));
      g.textAlign = 'center';
    }
    const jpg = await new Promise(res => c.toBlob(res, 'image/jpeg', 0.9));
    return { w: W, h: H, data: await bytes(jpg) };
  }
  async function compare(rows, a, b) {
    const pages = []; for (let i = 0; i < rows.length; i += 3) pages.push(await drawCompare(rows.slice(i, i + 3), a, b));
    return assemble(pages);
  }

  async function pdf(list, project, note) {
    const pages = []; let start = 1;
    for (const pg of paginate(list)) { pages.push(await drawTwo(pg, project, note, start)); start += pg.photos.length; }
    return assemble(pages);
  }
  function assemble(pages) {
    const parts = [], offs = []; let len = 0;
    const push = x => { const u = typeof x === 'string' ? enc.encode(x) : x; parts.push(u); len += u.length; };
    const obj = (n, body, stream) => { offs[n] = len; push(`${n} 0 obj\n${body}\n`);
      if (stream) { push('stream\n'); push(stream); push('\nendstream\n'); } push('endobj\n'); };
    push('%PDF-1.4\n');
    obj(1, '<< /Type /Catalog /Pages 2 0 R >>');
    obj(2, `<< /Type /Pages /Count ${pages.length} /Kids [${pages.map((_, i) => `${3 + i * 3} 0 R`).join(' ')}] >>`);
    pages.forEach((pg, i) => {
      const n = 3 + i * 3, draw = 'q 595.28 0 0 841.89 0 0 cm /P Do Q';
      obj(n, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.28 841.89] /Resources << /XObject << /P ${n + 2} 0 R >> >> /Contents ${n + 1} 0 R >>`);
      obj(n + 1, `<< /Length ${draw.length} >>`, draw);
      obj(n + 2, `<< /Type /XObject /Subtype /Image /Width ${pg.w} /Height ${pg.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${pg.data.length} >>`, pg.data);
    });
    const xref = len, count = offs.length;
    push(`xref\n0 ${count}\n0000000000 65535 f \n` + offs.slice(1).map(o => String(o).padStart(10, '0') + ' 00000 n \n').join(''));
    push(`trailer\n<< /Size ${count} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF`);
    return new Blob(parts, { type: 'application/pdf' });
  }
  return { xlsx, pdf, compare, day, esc };
})();

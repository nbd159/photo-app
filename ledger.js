// 사진대지: 편집 화면 + 엑셀(.xlsx)·PDF 만들기 (외부 라이브러리 없이 오프라인 동작)
// A4 세로, 한 장에 사진 4칸(2x2). 사진은 같은 크기로 가운데를 맞춰 자름
const Ledger = (() => {
  const enc = new TextEncoder();
  const esc = s => String(s ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const day = t => { const d = new Date(t), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${z(d.getMonth()+1)}-${z(d.getDate())}`; };
  const rowsOf = p => [['시설물명', p.fac], ['설명', p.desc], ['촬영일', day(p.takenAt)]];
  const PW = 550, PH = 500; // 사진 칸 비율
  // 제목이 같은 사진끼리 4장씩 묶음 (제목이 바뀌면 새 장)
  function paginate(list, per = 4) {
    const groups = new Map();
    for (const p of list) { const t = (p.title || '').trim() || '사진대지'; if (!groups.has(t)) groups.set(t, []); groups.get(t).push(p); }
    const pages = [];
    for (const [title, g] of groups) for (let i = 0; i < g.length; i += per) pages.push({ title, photos: g.slice(i, i + per) });
    return pages;
  }
  async function crop(blob, framed) { // framed: 엑셀용 흰 여백 + 테두리
    const bmp = await createImageBitmap(blob), c = document.createElement('canvas'); c.width = PW * 2; c.height = PH * 2;
    const k = Math.max(c.width / bmp.width, c.height / bmp.height);
    const g = c.getContext('2d');
    g.drawImage(bmp, (c.width - bmp.width * k) / 2, (c.height - bmp.height * k) / 2, bmp.width * k, bmp.height * k);
    if (framed) { g.lineWidth = 24; g.strokeStyle = '#fff'; g.strokeRect(12, 12, c.width - 24, c.height - 24);
      g.lineWidth = 3; g.strokeStyle = '#000'; g.strokeRect(1.5, 1.5, c.width - 3, c.height - 3); }
    return new Promise(res => c.toBlob(res, 'image/jpeg', 0.88));
  }
  const bytes = async b => new Uint8Array(await b.arrayBuffer());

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
  const place = p => p.station ? p.station + '역' : '';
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
  // 한 장 = 제목 2행 + (사진 1행 + 항목 4행) x 2, 가로로 사진 2칸 (A:B, C:D)
  async function xlsx(list, project, form, note) {
    const two = form === '2';
    const KEY = 9, VAL = 34;                  // 열 너비(글자 수)
    const PHOTO_H = 239, rows = [], merges = [], breaks = [], anchors = [], rels = [], media = [];
    const cell = (ref, v, s) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    const addRow = (h, cells) => { const r = rows.length + 1; rows.push(`<row r="${r}" ht="${h}" customHeight="1">${cells(r)}</row>`); return r; };
    const pages = paginate(list, two ? 2 : 4); let n = 0;
    const at = (tag, col, row) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
    const picture = async (c1, c2, row, blob) => {
      n++;
      anchors.push(`<xdr:twoCellAnchor editAs="oneCell">${at('from', c1, row - 1)}${at('to', c2, row)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="photo${n}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${n}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`);
      rels.push(`<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${n}.jpeg"/>`);
      media.push([`xl/media/image${n}.jpeg`, await bytes(blob)]);
    };
    let seq = 0;

    for (let pi = 0; pi < pages.length; pi++) {
      const { title, photos } = pages[pi];
      if (two) {
        const all = (r, st, v) => ['A','B','C','D'].map((c, i) => cell(c + r, i ? '' : v, st)).join('');
        let r = addRow(40, r => all(r, 5, title)); merges.push(`A${r}:D${r}`);
        r = addRow(14, r => project ? cell('A' + r, '공사명 : ' + project, 4) : ''); merges.push(`A${r}:D${r}`);
        for (const p of photos) {
          const top = addRow(295, r => all(r, 2, '')); merges.push(`A${top}:D${top}`);
          await picture(0, 4, top, await wide(p.blob));
          seq++;
          addRow(24, r => cell('A' + r, '번호', 3) + cell('B' + r, num(seq), 6) + cell('C' + r, '위치', 3) + cell('D' + r, place(p), 6));
          r = addRow(24, r => cell('A' + r, '내용', 3) + cell('B' + r, p.fac, 6) + cell('C' + r, '', 6) + cell('D' + r, p.desc, 6)); merges.push(`B${r}:C${r}`);
        }
        if (note) { r = addRow(30, r => cell('A' + r, '※ ' + note, 4)); merges.push(`A${r}:D${r}`); }
        if (pi < pages.length - 1) breaks.push(rows.length);
        continue;
      }
      let r = addRow(34, r => ['A','B','C','D'].map((c, i) => cell(c + r, i ? '' : title, 1)).join('')); merges.push(`A${r}:D${r}`);
      r = addRow(20, r => cell('A' + r, project ? '공사명 : ' + project : '', 4)); merges.push(`A${r}:D${r}`);
      for (let i = 0; i < photos.length; i += 2) {
        const pair = photos.slice(i, i + 2), cols = [['A','B'], ['C','D']];
        const top = addRow(PHOTO_H, r => pair.map((_, j) => cell(cols[j][0] + r, '', 2) + cell(cols[j][1] + r, '', 2)).join(''));
        pair.forEach((_, j) => merges.push(`${cols[j][0]}${top}:${cols[j][1]}${top}`));
        for (let k = 0; k < 3; k++) addRow(k === 1 ? 48 : 20, r => pair.map((p, j) => { const [key, v] = rowsOf(p)[k]; return cell(cols[j][0] + r, key, 3) + cell(cols[j][1] + r, v, 2); }).join(''));
        for (let j = 0; j < pair.length; j++) {
          await picture(j * 2, j * 2 + 2, top, await crop(pair[j].blob, true));
        }
      }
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
      ['xl/worksheets/sheet1.xml', `${H}<worksheet xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${R}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols>${(two ? [13, 17, 17, 39] : [KEY, VAL, KEY, VAL]).map((w, i) => `<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.join('')}</sheetData><mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells><printOptions horizontalCentered="1"/><pageMargins left="0.4" right="0.4" top="0.4" bottom="0.4" header="0" footer="0"/><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>${breaks.length ? `<rowBreaks count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.map(b => `<brk id="${b}" max="16383" man="1"/>`).join('')}</rowBreaks>` : ''}<drawing r:id="rId1"/></worksheet>`],
      ['xl/worksheets/_rels/sheet1.xml.rels', relFile(rel('drawing', '../drawings/drawing1.xml'))],
      ['xl/drawings/drawing1.xml', `${H}<xdr:wsDr xmlns:xdr="${NS}drawingml/2006/spreadsheetDrawing" xmlns:a="${NS}drawingml/2006/main" xmlns:r="${R}">${anchors.join('')}</xdr:wsDr>`],
      ['xl/drawings/_rels/drawing1.xml.rels', relFile(rels.join(''))],
      ...media
    ]);
  }

  // ---------- PDF (페이지를 그림으로 그려 담음: 한글 글꼴 문제 없음) ----------
  async function drawPage({ title, photos }, project) {
    const W = 1240, H = 1754, L = 60, GAP = 20, KW = 130, VW = PW - KW;
    const c = document.createElement('canvas'); c.width = W; c.height = H;
    const g = c.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, W, H);
    g.fillStyle = '#000'; g.textBaseline = 'middle'; g.textAlign = 'center';
    const F = (px, b) => g.font = `${b ? 'bold ' : ''}${px}px "Noto Sans KR","Noto Sans CJK KR","Malgun Gothic",sans-serif`;
    let size = 46; F(size, 1); while (size > 28 && g.measureText(title).width > W - L * 2) F(--size, 1);
    g.fillText(title, W / 2, 80, W - L * 2);
    if (project) { F(24); g.textAlign = 'left'; g.fillText('공사명 : ' + project, L, 140); }
    g.strokeStyle = '#222'; g.lineWidth = 2;
    const wrap = (text, max, n) => { const out = [''];
      for (const word of String(text || '').split(/\s+/)) {
        const last = out[out.length - 1], joined = last ? last + ' ' + word : word;
        if (g.measureText(joined).width <= max) { out[out.length - 1] = joined; continue; }
        if (last) out.push('');
        for (const ch of word) { if (g.measureText(out[out.length - 1] + ch).width > max) out.push(''); out[out.length - 1] += ch; }
      }
      if (out.length > n) { out.length = n; out[n - 1] = out[n - 1].slice(0, -1) + '…'; } return out; };
    for (let i = 0; i < photos.length; i++) {
      const p = photos[i], x = L + (i % 2) * (PW + GAP); let y = 170 + Math.floor(i / 2) * (PH + 280);
      g.drawImage(await createImageBitmap(await crop(p.blob)), x, y, PW, PH); g.strokeRect(x, y, PW, PH);
      y += PH;
      for (const [key, v] of rowsOf(p)) {
        const h = key === '설명' ? 108 : 44;
        g.fillStyle = '#edeff2'; g.fillRect(x, y, KW, h); g.fillStyle = '#000';
        g.strokeRect(x, y, KW, h); g.strokeRect(x + KW, y, VW, h);
        F(23, 1); g.textAlign = 'center'; g.fillText(key, x + KW / 2, y + h / 2);
        F(24); g.textAlign = 'left';
        const lines = wrap(v, VW - 24, key === '설명' ? 3 : 1);
        lines.forEach((t, j) => g.fillText(t, x + KW + 12, y + h / 2 + (j - (lines.length - 1) / 2) * 31));
        y += h;
      }
    }
    const jpg = await new Promise(res => c.toBlob(res, 'image/jpeg', 0.9));
    return { w: W, h: H, data: await bytes(jpg) };
  }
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
  async function pdf(list, project, form, note) {
    const pages = []; let start = 1;
    for (const pg of paginate(list, form === '2' ? 2 : 4)) {
      pages.push(form === '2' ? await drawTwo(pg, project, note, start) : await drawPage(pg, project)); start += pg.photos.length; }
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
  return { xlsx, pdf, day, esc };
})();

// ---------- 사진대지 화면 ----------
const LedgerUI = (() => {
  const el = id => document.getElementById(id);
  let items = [], off = new Set();
  async function render() {
    const all = await allPhotos(), date = el('ldDate').value;
    const dayList = all.filter(p => Ledger.day(p.takenAt) === date).sort((a, b) => a.takenAt - b.takenAt);
    items = dayList.filter(p => p.blob);
    const lost = dayList.length - items.length;
    el('ldNote').textContent = `${items.length}장` + (lost ? ` (업데이트 전에 올려 폰에서 지워진 ${lost}장은 넣을 수 없어요)` : '');
    const box = el('ldList'); box.querySelectorAll('img').forEach(i => URL.revokeObjectURL(i.src)); box.innerHTML = '';
    items.forEach(p => {
      const d = document.createElement('div'); d.className = 'ld-item';
      d.innerHTML = `<label class="ld-check"><input type="checkbox" ${off.has(p.id) ? '' : 'checked'}> 넣기 · ${Ledger.esc(p.fac)}</label><img alt="">`;
      d.querySelector('img').src = URL.createObjectURL(p.blob);
      d.querySelector('input').onchange = e => e.target.checked ? off.delete(p.id) : off.add(p.id);
      for (const [key, hint] of [['title', '제목 (같은 제목끼리 한 장에 묶음)'], ['desc', '간단한 설명']]) {
        const i = document.createElement('input'); i.type = 'text'; i.placeholder = hint; i.value = p[key] || '';
        i.oninput = () => { p[key] = i.value; save(p.id, key, i.value); };
        d.appendChild(i);
      }
      box.appendChild(d);
    });
  }
  // 업로드 상태를 덮어쓰지 않도록 최신 기록에 해당 항목만 저장
  const save = (id, key, value) => tx('readwrite', s => { const r = s.get(id); r.onsuccess = () => { if (r.result) { r.result[key] = value; s.put(r.result); } }; });

  async function make(kind) {
    const list = items.filter(p => !off.has(p.id));
    if (!list.length) return toast('넣을 사진이 없어요', false);
    toast('사진대지 만드는 중…', false);
    try {
      const blob = await Ledger[kind](list, el('project').value.trim(), el('ldForm').value, el('note').value.trim());
      const a = document.createElement('a'); a.href = URL.createObjectURL(blob);
      a.download = `사진대지_${el('ldDate').value}.${kind}`; a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 60000);
      toast('다운로드 폴더에 저장했어요', false);
    } catch (e) { console.warn(e); toast('만들기 실패: ' + e.message, false); }
  }
  function init() {
    el('ldDate').value = Ledger.day(Date.now());
    el('project').value = localStorage.getItem('project') || '';
    el('project').oninput = e => localStorage.setItem('project', e.target.value);
    el('ldDate').onchange = render;
    el('ldForm').value = localStorage.getItem('form') || '2';
    el('ldForm').onchange = e => localStorage.setItem('form', e.target.value);
    el('note').value = localStorage.getItem('note') || '';
    el('note').oninput = e => localStorage.setItem('note', e.target.value);
    el('ldXlsx').onclick = () => make('xlsx');
    el('ldPdf').onclick = () => make('pdf');
    el('ledger').ontoggle = () => { if (el('ledger').open) render(); };
  }
  return { init, render };
})();

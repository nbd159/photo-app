// 사진대지: 편집 화면 + 엑셀(.xlsx)·PDF 만들기 (외부 라이브러리 없이 오프라인 동작)
// A4 세로, 한 장에 사진 2칸
const Ledger = (() => {
  const enc = new TextEncoder();
  const esc = s => String(s ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const day = t => { const d = new Date(t), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${z(d.getMonth()+1)}-${z(d.getDate())}`; };
  const rowsOf = p => [['제목', p.title], ['위치', p.loc], ['시설물명', p.fac], ['설명', p.desc], ['촬영일', day(p.takenAt)]];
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

  // ---------- 엑셀 ----------
  // 한 장 = 제목 2행 + (사진 1행 + 항목 5행) x 2
  async function xlsx(list, project) {
    const EMU = 12700, COL_A = 14, COL_B = 72;          // 열 너비(글자 수)
    const colPx = w => Math.floor(w * 7 + 5), sheetW = (colPx(COL_A) + colPx(COL_B)) * 9525;
    const PHOTO_H = 252, rows = [], merges = [], breaks = [], anchors = [], rels = [], media = [];
    const cell = (ref, v, s) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    const addRow = (h, cells) => { const r = rows.length + 1; rows.push(`<row r="${r}" ht="${h}" customHeight="1">${cells(r)}</row>`); return r; };

    for (let i = 0; i < list.length; i++) {
      const p = list[i];
      if (i % 2 === 0) {
        let r = addRow(34, r => cell('A' + r, '사 진 대 지', 1) + cell('B' + r, '', 1)); merges.push(`A${r}:B${r}`);
        r = addRow(20, r => cell('A' + r, project ? '공사명 : ' + project : '', 4) + cell('B' + r, '', 4)); merges.push(`A${r}:B${r}`);
      }
      const r = addRow(PHOTO_H, r => cell('A' + r, '', 2) + cell('B' + r, '', 2)); merges.push(`A${r}:B${r}`);
      for (const [k, v] of rowsOf(p)) addRow(k === '설명' ? 30 : 18, r => cell('A' + r, k, 3) + cell('B' + r, v, 2));
      if (i % 2 === 1 && i < list.length - 1) breaks.push(rows.length);

      const bmp = await createImageBitmap(p.blob);
      const boxW = sheetW - 8 * EMU, boxH = (PHOTO_H - 8) * EMU, k = Math.min(boxW / bmp.width, boxH / bmp.height);
      const cx = Math.round(bmp.width * k), cy = Math.round(bmp.height * k), n = i + 1;
      // 사진을 칸 가운데에 배치
      let x = Math.round((sheetW - cx) / 2), col = 0; const aW = colPx(COL_A) * 9525; if (x >= aW) { col = 1; x -= aW; }
      anchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>${x}</xdr:colOff><xdr:row>${r - 1}</xdr:row><xdr:rowOff>${Math.round((PHOTO_H * EMU - cy) / 2)}</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="photo${n}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${n}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`);
      rels.push(`<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${n}.jpeg"/>`);
      media.push([`xl/media/image${n}.jpeg`, await bytes(p.blob)]);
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
      ['xl/styles.xml', `${H}<styleSheet xmlns="${NS}spreadsheetml/2006/main"><fonts count="3">${font(10)}${font(20, 1)}${font(10, 1)}</fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDEFF2"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${thin}</border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf/>${xf(1,0,0,'center')}${xf(0,0,1,'left')}${xf(2,2,1,'center')}${xf(0,0,0,'left')}</cellXfs></styleSheet>`],
      ['xl/worksheets/sheet1.xml', `${H}<worksheet xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${R}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols><col min="1" max="1" width="${COL_A}" customWidth="1"/><col min="2" max="2" width="${COL_B}" customWidth="1"/></cols><sheetData>${rows.join('')}</sheetData><mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells><printOptions horizontalCentered="1"/><pageMargins left="0.4" right="0.4" top="0.4" bottom="0.4" header="0" footer="0"/><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>${breaks.length ? `<rowBreaks count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.map(b => `<brk id="${b}" max="16383" man="1"/>`).join('')}</rowBreaks>` : ''}<drawing r:id="rId1"/></worksheet>`],
      ['xl/worksheets/_rels/sheet1.xml.rels', relFile(rel('drawing', '../drawings/drawing1.xml'))],
      ['xl/drawings/drawing1.xml', `${H}<xdr:wsDr xmlns:xdr="${NS}drawingml/2006/spreadsheetDrawing" xmlns:a="${NS}drawingml/2006/main" xmlns:r="${R}">${anchors.join('')}</xdr:wsDr>`],
      ['xl/drawings/_rels/drawing1.xml.rels', relFile(rels.join(''))],
      ...media
    ]);
  }

  // ---------- PDF (페이지를 그림으로 그려 담음: 한글 글꼴 문제 없음) ----------
  async function drawPage(pair, project) {
    const W = 1240, H = 1754, L = 70, TW = W - L * 2, KW = 190;
    const c = document.createElement('canvas'); c.width = W; c.height = H;
    const g = c.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, W, H);
    g.fillStyle = '#000'; g.textBaseline = 'middle'; g.textAlign = 'center';
    const F = (px, b) => g.font = `${b ? 'bold ' : ''}${px}px "Noto Sans KR","Noto Sans CJK KR","Malgun Gothic",sans-serif`;
    F(46, 1); g.fillText('사 진 대 지', W / 2, 85);
    if (project) { F(24); g.textAlign = 'left'; g.fillText('공사명 : ' + project, L, 145); }
    g.strokeStyle = '#222'; g.lineWidth = 2;
    const wrap = (text, max) => { const out = ['']; for (const ch of String(text || '')) {
      if (ch === '\n' || g.measureText(out[out.length - 1] + ch).width > max) out.push(ch === '\n' ? '' : ch); else out[out.length - 1] += ch; }
      if (out.length > 2) { out.length = 2; out[1] = out[1].slice(0, -1) + '…'; } return out; };
    for (let i = 0; i < pair.length; i++) {
      const p = pair[i]; let y = 170 + i * 780;
      const PH = 520; g.strokeRect(L, y, TW, PH);
      const bmp = await createImageBitmap(p.blob), k = Math.min((TW - 16) / bmp.width, (PH - 16) / bmp.height);
      g.drawImage(bmp, L + (TW - bmp.width * k) / 2, y + (PH - bmp.height * k) / 2, bmp.width * k, bmp.height * k);
      y += PH;
      for (const [key, v] of rowsOf(p)) {
        const h = key === '설명' ? 72 : 42;
        g.fillStyle = '#edeff2'; g.fillRect(L, y, KW, h); g.fillStyle = '#000';
        g.strokeRect(L, y, KW, h); g.strokeRect(L + KW, y, TW - KW, h);
        F(22, 1); g.textAlign = 'center'; g.fillText(key, L + KW / 2, y + h / 2);
        F(22); g.textAlign = 'left';
        const lines = wrap(v, TW - KW - 30);
        lines.forEach((t, j) => g.fillText(t, L + KW + 15, y + h / 2 + (j - (lines.length - 1) / 2) * 30));
        y += h;
      }
    }
    const jpg = await new Promise(res => c.toBlob(res, 'image/jpeg', 0.9));
    return { w: W, h: H, data: await bytes(jpg) };
  }
  async function pdf(list, project) {
    const pages = []; for (let i = 0; i < list.length; i += 2) pages.push(await drawPage(list.slice(i, i + 2), project));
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
      for (const [key, hint] of [['title', '제목'], ['loc', '위치'], ['desc', '간단한 설명']]) {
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
      const blob = await Ledger[kind](list, el('project').value.trim());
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
    el('ldXlsx').onclick = () => make('xlsx');
    el('ldPdf').onclick = () => make('pdf');
    el('ledger').ontoggle = () => { if (el('ledger').open) render(); };
  }
  return { init, render };
})();

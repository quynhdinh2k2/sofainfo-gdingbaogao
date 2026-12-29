/* Đọc file .xlsx ngay trong trình duyệt, không cần cài gì thêm.
   Kết quả: { "Tên sheet": [ [ô, ô, ...], ... ] }. Không cần sửa file này. */
async function docExcel(duongDan) {
  const res = await fetch(duongDan, { cache: 'no-cache' });
  if (!res.ok) throw new Error('KHONG_THAY');
  const buf = await res.arrayBuffer(), dv = new DataView(buf), u8 = new Uint8Array(buf);
  let e = buf.byteLength - 22;
  while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('KHONG_PHAI_XLSX');
  const zip = {};
  let p = dv.getUint32(e + 16, true);
  for (let i = dv.getUint16(e + 10, true); i > 0; i--) {
    const nameLen = dv.getUint16(p + 28, true);
    zip[new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nameLen))] = { how: dv.getUint16(p + 10, true), size: dv.getUint32(p + 20, true), at: dv.getUint32(p + 42, true) };
    p += 46 + nameLen + dv.getUint16(p + 30, true) + dv.getUint16(p + 32, true);
  }
  const xml = async (name) => {
    const f = zip[name];
    if (!f) return null;
    const start = f.at + 30 + dv.getUint16(f.at + 26, true) + dv.getUint16(f.at + 28, true);
    const raw = new Blob([u8.subarray(start, start + f.size)]);
    const text = await (f.how === 0 ? raw : new Response(raw.stream().pipeThrough(new DecompressionStream('deflate-raw')))).text();
    return new DOMParser().parseFromString(text, 'application/xml');
  };
  const all = (node, tag) => [...node.getElementsByTagNameNS('*', tag)];
  /* bỏ phần phiên âm (rPh) mà Excel tiếng Trung, tiếng Nhật hay kèm theo */
  const text = (node) => all(node, 't').filter((t) => t.parentNode.localName !== 'rPh').map((t) => t.textContent).join('').replace(/_x000D_/g, '').replace(/\r/g, '');
  const book = await xml('xl/workbook.xml');
  if (!book) throw new Error('KHONG_PHAI_XLSX');
  const rels = {};
  all(await xml('xl/_rels/workbook.xml.rels'), 'Relationship').forEach((r) => { const t = r.getAttribute('Target'); rels[r.getAttribute('Id')] = t[0] === '/' ? t.slice(1) : 'xl/' + t; });
  const ss = await xml('xl/sharedStrings.xml'), shared = ss ? all(ss, 'si').map(text) : [];
  const out = {};
  for (const s of all(book, 'sheet')) {
    const id = [...s.attributes].find((a) => a.localName === 'id' && a.prefix).value, doc = await xml(rels[id]);
    if (!doc) continue;
    out[s.getAttribute('name').normalize('NFC').trim()] = all(doc, 'row').map((row) => {
      const cells = [];
      let next = 0;
      all(row, 'c').forEach((c) => {
        const ref = c.getAttribute('r');
        const col = ref ? [...ref.replace(/\d/g, '')].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 : next;
        next = col + 1;
        const v = all(c, 'v')[0], type = c.getAttribute('t');
        const value = type === 's' ? shared[+v.textContent] : type === 'inlineStr' ? text(c) : !v ? '' : type === 'str' || type === 'e' ? v.textContent : String(+(+v.textContent).toPrecision(12));
        cells[col] = (value || '').normalize('NFC').trim();
      });
      return Array.from(cells, (v) => v || '');
    });
  }
  return out;
}

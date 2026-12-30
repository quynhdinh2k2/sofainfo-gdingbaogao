/* Dựng các trang từ dữ liệu trong data/noi-dung.xlsx.
   Muốn đổi chữ hoặc thêm mục: sửa file Excel, không cần sửa file này. */
const FILE_DU_LIEU = 'data/noi-dung.xlsx';
const LANGS = [['vi', 'VI', 'Việt'], ['en', 'EN', 'Anh'], ['zh', '中文', 'Trung']];
const PAGES = ['home', 'system', 'product', 'process', 'files', 'specs', 'pack', 'terms'];
const MAU = { 'đỏ': 'red', 'xanh': 'teal', 'nâu': 'brown', 'đậm': 'dark' };

const $ = (id) => document.getElementById(id);
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => '&#' + c.charCodeAt(0) + ';');
const br = (s) => esc(s).replace(/\n/g, '<br>');
const num = (v, d = 2) => v.toLocaleString('en-US', { maximumFractionDigits: d });
const fold = (s) => String(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
const read = (k) => { try { return localStorage.getItem(k); } catch (e) { return null; } };
const save = (k, v) => { try { localStorage.setItem(k, v); } catch (e) { /* trình duyệt chặn lưu thì bỏ qua */ } };

let DB = {}, UI = {}, SO = {}, problems = [];
const st = { lang: 'vi', page: 'home', layer: 0, step: 0, file: 0, part: 0, q: '', cat: '', box: {} };

/* ---------- đọc bảng ---------- */
const CAN_CO = {
  'Giao diện': ['Mã', 'Việt', 'Anh', 'Trung'], 'Kết cấu': ['Thuật ngữ', 'Tên', 'Features', 'Materials', 'Vị trí ngang', 'Vị trí dọc'],
  'Nhóm sản phẩm': ['Mã nhóm', 'Tên', 'Ghi chú'], 'Sản phẩm': ['Mã nhóm', 'Thuật ngữ', 'Tên', 'Hình'],
  'Đường đi mã hàng': ['Tên', 'Giải thích', 'File hoặc hệ thống'], 'Hệ thống con': ['Tên tắt', 'Tên đầy đủ', 'Dùng để làm gì'], 'Mã nối': ['Mã', 'Là gì', 'Tìm được gì'], 'Tra hệ thống': ['Giai đoạn', 'Cần tìm gì', 'Hệ thống', 'Mục', 'Thông tin có trong đó'],
  'Từ cần biết': ['Nhóm', 'Từ', 'Tên đầy đủ', 'Giải thích', 'Ví dụ'],
  'Quy trình': ['Giai đoạn', 'Thuật ngữ', 'Tên', 'Việc diễn ra', 'Vai trò', 'Lưu ý', 'File dùng (số)'], 'Cổng duyệt': ['Tên', 'Hồ sơ', 'Người duyệt cuối'],
  'File dữ liệu': ['Số', 'Tên file', 'Tên', 'Câu hỏi', 'Trong file có gì', 'Cách đọc', 'Dùng khi nào', 'Dẫn vào trang chi tiết'],
  'Chi tiết phần': ['File', 'Số', 'Tên', 'Giới thiệu'], 'Chi tiết nội dung': ['File', 'Phần', 'Nhóm', 'Thuật ngữ', 'Tên', 'Giải thích', 'Hình'], 'Chi tiết ví dụ': ['File', 'Phần', 'Đặt ở', 'Tên bảng', 'Bảng'],
  'Guideline cỡ dây': ['Gauge', 'Inch', 'mm', 'Loại', 'Dùng cho'], 'Guideline làm sạch': ['Mã', 'Nước', 'Dung môi', 'Cách làm'],
  'Kích thước': ['Ký hiệu', 'Số ví dụ (inch)', 'Màu', 'Tên'],
  'Compliance': ['Nhóm', 'Thuật ngữ', 'Tên', 'Giải thích'], 'Số phải khớp': ['Số liệu', 'Sản phẩm thật', 'File'],
  'Tiêu chuẩn test': ['Nhóm', 'Tiêu chuẩn', 'Kiểm tra gì'], 'Vận chuyển': ['Tên', 'Giải thích'], 'Container': ['Thông số', '40HC', '40 thường'],
  'Số để tính': ['Mã', 'Giá trị'], 'Thuật ngữ': ['Nhóm', 'English', '中文', 'Pinyin', 'Tiếng Việt']
};
const norm = (s) => String(s || '').normalize('NFC').replace(/\s+/g, ' ').trim().toLowerCase();

function nap(book) {
  const names = {};
  Object.keys(book).forEach((n) => { names[norm(n)] = book[n]; });
  Object.keys(CAN_CO).forEach((sheet) => {
    const rows = names[norm(sheet)];
    if (!rows || !rows.length) { problems.push(`Thiếu sheet "${sheet}".`); DB[sheet] = []; return; }
    const head = rows[0].map(norm);
    CAN_CO[sheet].forEach((h) => {
      if (!head.includes(norm(h)) && !head.includes(norm(h + ' (Việt)'))) problems.push(`Sheet "${sheet}": không thấy cột "${h}".`);
    });
    DB[sheet] = rows.slice(1).map((r, i) => {
      const o = {};
      head.forEach((h, c) => { if (h) o[h] = r[c] || ''; });
      return { o, row: i + 2, empty: !r.some(Boolean) };
    }).filter((r) => !r.empty);
    /* nhắc các ô dịch còn trống */
    DB[sheet].forEach((r) => head.forEach((h) => {
      const viet = h.replace(/(anh|trung)(\)?)$/, 'việt$2');
      if (/(^|\()(anh|trung)\)?$/.test(h) && !r.o[h] && r.o[viet]) problems.push(`Sheet "${sheet}", dòng ${r.row}: cột "${h}" còn trống, web tạm hiện tiếng Việt.`);
    }));
  });
  DB['Giao diện'].forEach((r) => { UI[r.o['mã']] = r.o; });
  DB['Số để tính'].forEach((r) => {
    SO[r.o['mã']] = parseFloat(r.o['giá trị'].replace(/,/g, ''));
    if (!(SO[r.o['mã']] > 0)) problems.push(`Sheet "Số để tính", dòng ${r.row}: giá trị phải là số.`);
  });
}

/* lấy một ô; nếu ô có 3 ngôn ngữ thì lấy đúng ngôn ngữ đang chọn, trống thì lấy tiếng Việt */
const get = (r, col) => {
  const h = norm(col), l = LANGS.find((x) => x[0] === st.lang)[2].toLowerCase();
  return h in r.o ? r.o[h] : r.o[`${h} (${l})`] || r.o[`${h} (việt)`] || '';
};
/* chữ giao diện theo mã, thay {chỗ trống} bằng số */
const raw = (k, v) => {
  const o = UI[k];
  if (!o) return '';
  const s = o[LANGS.find((x) => x[0] === st.lang)[2].toLowerCase()] || o['việt'] || '';
  return v ? s.replace(/\{(\w+)\}/g, (m, n) => (n in v ? v[n] : m)) : s;
};
const t = (k, v) => br(raw(k, v));
const sub = (term, name) => (st.lang === 'en' || name.includes(term) ? '' : esc(term));
/* tên gốc (tên cột, tên nút) luôn hiện, trừ khi trùng với tên đang đọc hoặc chỉ là số thứ tự */
const goc = (term, name) => (/^\d$/.test(term) || fold(name).includes(fold(term)) ? '' : esc(term));
const groupBy = (rows, col) => { const m = new Map(); rows.forEach((r) => { const k = get(r, col); if (!m.has(k)) m.set(k, []); m.get(k).push(r); }); return [...m]; };

/* ---------- các trang ---------- */
const head = (a, b) => `<h1>${t(a)}</h1><p class="lead">${t(b)}</p>`;
const h2 = (a, b) => `<h2>${t(a)}</h2>${b ? `<p class="under">${t(b)}</p>` : ''}`;
const pic = (file, alt, cls) => `<img src="images/${encodeURIComponent(file)}" alt="${esc(alt)}" class="${cls || ''}">`;

const VIEW = {
  home() {
    const L = DB['Kết cấu'], y = L[st.layer] || L[0];
    const go = ['product', 'process', 'files'];
    return `<section class="hero"><div class="bar">
      <div class="hero-text"><h1>${t('h1')}</h1><p>${t('lead')}</p>
        <button class="btn main" data-page="process">${t('ctaProcess')}</button> <button class="btn line" data-page="terms">${t('ctaTerms')}</button></div>
      <div class="cut"><div class="cut-pic">${pic('cat-lop-sofa.png', raw('cutAlt'))}
        ${L.map((r, i) => `<button class="dot c${i % 4}" data-set="layer:${i}" aria-pressed="${i === st.layer}" aria-label="${esc(get(r, 'Tên'))}" style="left:${esc(get(r, 'Vị trí ngang'))};top:${esc(get(r, 'Vị trí dọc'))}">${i + 1}</button>`).join('')}</div>
        ${y ? `<div class="cut-note" aria-live="polite"><b>${L.indexOf(y) + 1}. ${esc(get(y, 'Tên'))}</b> <small>${sub(get(y, 'Thuật ngữ'), get(y, 'Tên'))}</small><p>${br(get(y, 'Features'))}</p><p class="soft">${br(get(y, 'Materials'))}</p></div>` : ''}
      </div></div></section>
    <main class="wrap">${h2('startTitle')}
      <div class="grid g260">${go.map((p, i) => `<button class="door ${i === 1 ? 'warm' : ''}" data-page="${p}"><span class="big">${t(`door${i + 1}_num`)} <i>${t(`door${i + 1}_unit`)}</i></span><b>${t(`door${i + 1}_title`)}</b><span>${t(`door${i + 1}_text`)}</span></button>`).join('')}</div>
      ${h2('keyTitle')}
      <div class="grid g260">${[1, 2, 3].map((i) => `<div class="rule"><h3>${t(`key${i}_title`)}</h3><p>${t(`key${i}_text`)}</p></div>`).join('')}</div></main>`;
  },

  system() {
    return `<main class="wrap">${head('oTitle', 'oLead')}
      <ol class="grid g200 life">${DB['Đường đi mã hàng'].map((r, i) => `<li class="${i < 2 ? '' : i === 2 ? 'mid' : 'warm'}"><span class="n">${i + 1}</span><h2>${esc(get(r, 'Tên'))}</h2><p>${br(get(r, 'Giải thích'))}</p><p class="b">${esc(get(r, 'File hoặc hệ thống'))}</p></li>`).join('')}</ol>
      <section class="dark center"><div class="grid g300"><div><h2>Coaster Center</h2><p>${t('ccWhat')}</p></div><div><h3>${t('ccUseT')}</h3><p>${t('ccUse')}</p></div></div>
        <h3>${t('subT')}</h3><div class="grid g250">${DB['Hệ thống con'].map((r) => `<div class="sub"><b>${esc(get(r, 'Tên tắt'))}</b><small>${esc(get(r, 'Tên đầy đủ'))}</small><p>${br(get(r, 'Dùng để làm gì'))}</p></div>`).join('')}</div></section>
      ${h2('keyT', 'keyL')}
      <div class="grid g250">${DB['Mã nối'].map((r) => `<div class="rule"><p class="sum">${esc(get(r, 'Mã'))}</p><p class="b">${esc(get(r, 'Là gì'))}</p><p>${br(get(r, 'Tìm được gì'))}</p></div>`).join('')}</div>
      ${h2('findT', 'findL')}
      ${groupBy(DB['Tra hệ thống'], 'Giai đoạn').map(([g, rows]) => `<h3 class="group">${esc(g)}</h3>${rows.map((r) => `<div class="look"><b>${esc(get(r, 'Cần tìm gì'))}</b><span class="where"><i>${esc(get(r, 'Hệ thống'))}</i> ${esc(get(r, 'Mục'))}</span><span>${br(get(r, 'Thông tin có trong đó'))}</span></div>`).join('')}`).join('')}
      ${h2('wTitle', 'wLead')}
      ${groupBy(DB['Từ cần biết'], 'Nhóm').map(([g, rows]) => `<h3 class="group">${esc(g)}</h3><div class="grid g250">${rows.map((r) => `<div class="rule"><h4>${esc(get(r, 'Từ'))} <small>${esc(get(r, 'Tên đầy đủ'))}</small></h4><p>${br(get(r, 'Giải thích'))}</p><p class="eg">${br(get(r, 'Ví dụ'))}</p></div>`).join('')}</div>`).join('')}</main>`;
  },

  product() {
    return `<main class="wrap">${head('pTitle', 'pLead')}
      ${DB['Nhóm sản phẩm'].map((g, i) => `<section class="family ${i % 2 ? 'warm' : ''}"><div class="family-name"><h2>${esc(get(g, 'Tên'))}</h2><small>${sub(get(g, 'Mã nhóm'), get(g, 'Tên'))}</small><p>${br(get(g, 'Ghi chú'))}</p></div>
        <div class="family-items">${DB['Sản phẩm'].filter((r) => norm(get(r, 'Mã nhóm')) === norm(get(g, 'Mã nhóm'))).map((r) => `<figure>${get(r, 'Hình') ? pic(get(r, 'Hình'), '') : ''}<figcaption>${esc(get(r, 'Tên'))}<small>${sub(get(r, 'Thuật ngữ'), get(r, 'Tên'))}</small></figcaption></figure>`).join('')}</div></section>`).join('')}
      ${h2('layTitle', 'layLead')}
      <div class="grid g250">${DB['Kết cấu'].map((r, i) => `<section class="rule"><h3>${i + 1}. ${esc(get(r, 'Tên'))}</h3><small>${sub(get(r, 'Thuật ngữ'), get(r, 'Tên'))}</small><p><b>Features:</b> ${br(get(r, 'Features'))}</p><p><b>Materials:</b> ${br(get(r, 'Materials'))}</p></section>`).join('')}</div></main>`;
  },

  process() {
    const S = DB['Quy trình'], s = S[st.step] || S[0], F = DB['File dữ liệu'];
    const used = s ? get(s, 'File dùng (số)').split(/[^\d]+/).filter(Boolean).map((n) => F.findIndex((f) => get(f, 'Số') === n)).filter((i) => i >= 0) : [];
    return `<main class="wrap">${head('qTitle', 'qLead')}
      ${[['1', 'New Sample'], ['2', 'New Order']].map(([g, en]) => `<section class="stage ${g === '2' ? 'warm' : ''}"><h2>${t('stage' + g)} <small>${sub(en, raw('stage' + g))}</small></h2><div class="grid g130">${S.map((r, i) => (get(r, 'Giai đoạn') !== g ? '' : `<button class="step" data-set="step:${i}" data-show="detail" aria-pressed="${r === s}"><span class="n">${i + 1}</span><b>${esc(get(r, 'Tên'))}</b><small>${sub(get(r, 'Thuật ngữ'), get(r, 'Tên'))}</small></button>`)).join('')}</div></section>`).join('')}
      ${s ? `<section class="detail" id="detail" aria-live="polite"><h2>${t('step')} ${S.indexOf(s) + 1}. ${esc(get(s, 'Tên'))}</h2><div class="grid g240">
        <div><h3>${t('what')}</h3><p>${br(get(s, 'Việc diễn ra'))}</p></div><div><h3>${t('role')}</h3><p>${br(get(s, 'Vai trò'))}</p></div><div><h3 class="warn">${t('note')}</h3><p>${br(get(s, 'Lưu ý'))}</p></div></div>
        ${used.length ? `<div class="used"><b>${t('used')}</b> ${used.map((i) => `<button data-page="files" data-set="file:${i}">${esc(get(F[i], 'Tên file'))}</button>`).join('')}</div>` : ''}</section>` : ''}
      ${h2('gateTitle', 'gateLead')}
      <ol class="chain">${raw('chain').split('>').map((c) => `<li>${esc(c.trim())}</li>`).join('')}</ol>
      <div class="grid g200">${DB['Cổng duyệt'].map((r) => `<div class="rule"><h3>${esc(get(r, 'Tên'))}</h3><p>${br(get(r, 'Hồ sơ'))}</p><p class="b brown">${t('final')} ${esc(get(r, 'Người duyệt cuối'))}</p></div>`).join('')}</div></main>`;
  },

  files() {
    const F = DB['File dữ liệu'], f = F[st.file] || F[0];
    return `<main class="wrap">${head('fTitle', 'fLead')}<div class="split"><div class="list">
      ${F.map((r, i) => `<button data-set="file:${i}" data-show="detail" aria-pressed="${r === f}"><span class="n">${esc(get(r, 'Số'))}</span><span><b>${esc(get(r, 'Tên'))}</b><small>${sub(get(r, 'Tên file'), get(r, 'Tên'))}</small></span></button>`).join('')}</div>
      ${f ? `<section class="file" id="detail" aria-live="polite"><h2>${esc(get(f, 'Tên'))}</h2><small>${sub(get(f, 'Tên file'), get(f, 'Tên'))}</small><p class="ask">${br(get(f, 'Câu hỏi'))}</p>
        <h3>${t('inside')}</h3><ul>${get(f, 'Trong file có gì').split('\n').filter((x) => x.trim()).map((x) => `<li>${esc(x)}</li>`).join('')}</ul><h3>${t('howRead')}</h3><p>${br(get(f, 'Cách đọc'))}</p><h3>${t('when')}</h3><p>${br(get(f, 'Dùng khi nào'))}</p>${coChiTiet(f) ? `<a class="btn more" href="#file-${esc(get(f, 'Số'))}">${t('dOpen')} →</a>` : ''}</section>` : ''}</div>
      <p class="banner">${t('fKey')}</p>
      ${h2('mTitle', 'mLead')}${bangHang([1, 2, 3].map((i) => t('mCol' + i)), DB['Số phải khớp'].map((r) => ['Số liệu', 'Sản phẩm thật', 'File'].map((c) => esc(get(r, c)))))}<p class="under">${t('mFix')}</p></main>`;
  },

  /* trang chi tiết của một file, địa chỉ #file-1 đến #file-8 */
  detail() {
    const F = DB['File dữ liệu'], f = F[st.file], n = get(f, 'Số'), cua = (r) => get(r, 'File') === n;
    const P = DB['Chi tiết phần'].filter(cua), p = P[st.part] || P[0], so = get(p, 'Số'), i = P.indexOf(p), sau = F.slice(st.file + 1).find(coChiTiet);
    const rows = DB['Chi tiết nội dung'].filter((r) => cua(r) && get(r, 'Phần') === so);
    const bang = (dau) => DB['Chi tiết ví dụ'].filter((r) => cua(r) && get(r, 'Phần') === so && (norm(get(r, 'Đặt ở')) === 'đầu') === dau).map(vidu).join('');
    const card = (r) => `<figure class="gcard">${get(r, 'Hình') ? pic(get(r, 'Hình'), '') : ''}<figcaption><b>${esc(get(r, 'Tên'))}</b><small>${goc(get(r, 'Thuật ngữ'), get(r, 'Tên'))}</small><p>${br(get(r, 'Giải thích'))}</p></figcaption></figure>`;
    const step = (n, k) => (P[n] ? `<button class="btn line2" data-set="part:${n}" data-show="part" data-top="1">${t(k)}: ${esc(get(P[n], 'Tên'))}</button>` : '');
    return `<main class="wrap"><a class="back" href="#files">← ${t('dBack')}</a><h1>${esc(n)}. ${esc(get(f, 'Tên'))}</h1><p class="soft fname">${sub(get(f, 'Tên file'), get(f, 'Tên'))}</p><p class="lead">${br(get(f, 'Dẫn vào trang chi tiết'))}</p>
      <div class="grid g130 parts">${P.map((r, n) => `<button class="step" data-set="part:${n}" data-show="part" aria-pressed="${r === p}"><span class="n">${esc(get(r, 'Số'))}</span><b>${esc(get(r, 'Tên'))}</b></button>`).join('')}</div>
      <section id="part"><h2>${esc(so)}. ${esc(get(p, 'Tên'))}</h2><p class="under lead2">${br(get(p, 'Giới thiệu'))}</p>
        ${bang(true)}${groupBy(rows, 'Nhóm').map(([g, list]) => { const co = list.filter((r) => get(r, 'Hình')), kh = list.filter((r) => !get(r, 'Hình')); return `<h3 class="group">${esc(g)}</h3>${kh.map(dong).join('')}${co.length ? `<div class="gcards">${co.map(card).join('')}</div>` : ''}`; }).join('')}
        ${bang(false)}
        ${n !== '8' ? '' : so === '1' ? day('zigzag', 'dGauge1') : so === '2' ? day('pocket', 'dGauge2') : so === '7' ? sach() : ''}
        <div class="pager">${step(i - 1, 'dPrev')}${step(i + 1, 'dNext') || (sau ? `<a class="btn line2 more-file" href="#file-${esc(get(sau, 'Số'))}">${t('dNextFile')}: ${esc(get(sau, 'Tên'))}</a>` : '')}</div></section></main>`;
  },

  specs() {
    const U = [['in', 'inch', 'mm', 88.5], ['lb', 'lbs', 'kg', 128.04], ['cf', 'cuft', 'm³', 70.08]];
    return `<main class="wrap">${head('sTitle', 'sLead')}
      <div class="measure">${pic('ky-hieu-kich-thuoc.png', raw('dimAlt'))}<dl><div class="unit">${t('exUnit')}</div>${DB['Kích thước'].map((r) => `<div><dt class="${MAU[norm(get(r, 'Màu'))] || 'dark'}">${esc(get(r, 'Ký hiệu'))}</dt><dd>${esc(get(r, 'Tên'))}</dd><dd class="b">${esc(get(r, 'Số ví dụ (inch)'))}</dd></div>`).join('')}</dl></div>
      ${h2('uTitle', 'uLead')}
      <div class="grid g300">${U.map((u) => `<section class="warm box"><h3>${t(`unit_${u[0]}_name`)}</h3><div class="pair"><label>${u[1]}<input type="number" min="0" step="any" data-unit="${u[0]}:a" value="${u[3]}"></label><span>=</span><label>${u[2]}<input type="number" min="0" step="any" data-unit="${u[0]}:b" value="${doi(u[0], 'a', u[3])}"></label></div><p><b>${t(`unit_${u[0]}_rule`)}</b><br>${t(`unit_${u[0]}_why`)}</p></section>`).join('')}</div>
      ${h2('tTitle')}
      <div class="grid g280">${groupBy(DB['Tiêu chuẩn test'], 'Nhóm').map(([g, rows]) => `<section class="rule"><h3>${esc(g)}</h3>${rows.map((r) => `<p><b>${esc(get(r, 'Tiêu chuẩn'))}</b><br>${br(get(r, 'Kiểm tra gì'))}</p>`).join('')}</section>`).join('')}</div>
      <section id="compliance">${h2('cmpTitle', 'cmpLead')}${groupBy(DB['Compliance'], 'Nhóm').map(([g, rows]) => `<h3 class="group">${esc(g)}</h3>${rows.map(dong).join('')}`).join('')}
      <p class="banner">${t('cmpNote')}</p><p class="source">${t('cmpSrc')} <a href="https://www.federalregister.gov/documents/2021/04/09/2021-06977/standard-for-the-flammability-of-upholstered-furniture">16 CFR 1640</a>, <a href="https://www.law.cornell.edu/cfr/text/16/1303.2">16 CFR 1303</a>, <a href="https://www.epa.gov/node/155807">TSCA Title VI (EPA)</a>, <a href="https://www.morganlewis.com/ja/pubs/2024/11/new-york-and-california-bans-on-pfas-in-textiles-and-apparel-begin-january-1-2025">PFAS (Morgan Lewis)</a></p></section></main>`;
  },

  pack() {
    return `<main class="wrap">${head('kTitle', 'kLead')}
      <section class="warm box inputs">${['l', 'w', 'h', 'g'].map((k) => `<label>${t('in_' + k)}<input type="number" min="0" step="any" data-box="${k}" value="${esc(st.box[k])}"></label>`).join('')}
        <button class="btn line2" data-act="try36">${t('try36')}</button><button class="link" data-act="reset">${t('reset')}</button></section>
      <div id="calc">${calc()}</div>
      ${h2('k4')}
      <div class="tablebox"><table><tr><th>${t('lim0')}</th><th>40’HC</th><th>${t('lim40')}</th></tr>${DB['Container'].map((r) => `<tr><th>${esc(get(r, 'Thông số'))}</th><td>${esc(get(r, '40HC'))}</td><td>${esc(get(r, '40 thường'))}</td></tr>`).join('')}</table></div>
      <p class="source">${t('src')} <a href="https://www.hapag-lloyd.com/en/services-information/cargo-fleet/container/40-standard-high-cube.html">Hapag-Lloyd</a>, <a href="https://www.ups.com/us/en/support/shipping-support/shipping-dimensions-weight">UPS</a>, <a href="https://www.odfl.com/us/en/resources/freight-knowledge/odfl-blog/ltl-guide/">Old Dominion (LTL)</a></p></main>`;
  },

  terms() {
    const cats = [...new Set(DB['Thuật ngữ'].map((r) => r.o['nhóm (việt)']))];
    const label = (c) => get(DB['Thuật ngữ'].find((r) => r.o['nhóm (việt)'] === c), 'Nhóm');
    return `<main class="wrap">${head('gTitle', 'gLead')}<label for="q" class="b">${t('search')}</label>
      <input id="q" type="search" value="${esc(st.q)}" placeholder="PPS, 产前样, sofa giường">
      <div class="cats"><button data-cat="" aria-pressed="${!st.cat}">${t('all')}</button>${cats.map((c) => `<button data-cat="${esc(c)}" aria-pressed="${c === st.cat}">${esc(label(c))}</button>`).join('')}</div>
      <div id="found">${found()}</div></main>`;
  }
};

const coChiTiet = (f) => DB['Chi tiết phần'].some((r) => get(r, 'File') === get(f, 'Số'));
/* bảng ví dụ: mỗi dòng trong ô là một hàng, cột cách nhau bằng dấu | */
function vidu(r) {
  const [dau, ...hang] = get(r, 'Bảng').split('\n').filter((x) => x.trim()).map((x) => x.split('|').map((c) => esc(c.trim())));
  return `<h3 class="group">${esc(get(r, 'Tên bảng'))}</h3>${bangHang(dau || [], hang)}`;
}
const dong = (r) => `<div class="gline"><span><b>${esc(get(r, 'Tên'))}</b><small>${goc(get(r, 'Thuật ngữ'), get(r, 'Tên'))}</small></span><span>${br(get(r, 'Giải thích'))}</span></div>`;
function bangHang(dau, hang) {
  return `<table class="vidu"><tr>${dau.map((c) => `<th>${c}</th>`).join('')}</tr>${hang.map((h) => `<tr>${h.map((c, k) => `<td data-ten="${dau[k] || ''}">${c}</td>`).join('')}</tr>`).join('')}</table>`;
}
/* bảng cỡ dây lò xo: nét vẽ dày theo số mm thật, mỗi mm là 5 px */
function day(loai, k) {
  return `<h3 class="group">${t(k)}</h3>${DB['Guideline cỡ dây'].filter((r) => norm(get(r, 'Loại')) === loai).map((r) => `<div class="wire"><b>${esc(get(r, 'Gauge'))} gauge</b><i style="height:${(parseFloat(get(r, 'mm')) || 1) * 5}px"></i><span>${esc(get(r, 'Inch'))} inch · ${esc(get(r, 'mm'))} mm</span><span>${esc(get(r, 'Dùng cho'))}</span></div>`).join('')}`;
}
function sach() {
  const co = (v) => (v ? `<span class="${norm(v) === 'có' ? 'ok' : 'bad'} b">${t(norm(v) === 'có' ? 'dYes' : 'dNo')}</span>` : '–');
  return `<h3 class="group">${t('dClean')}</h3><table class="clean"><tr><th>${t('dCode')}</th><th>${t('dWater')}</th><th>${t('dSolvent')}</th><th>${t('dHow')}</th></tr>${DB['Guideline làm sạch'].map((r) => `<tr><th>${esc(get(r, 'Mã'))}</th><td>${co(get(r, 'Nước'))}</td><td>${co(get(r, 'Dung môi'))}</td><td>${br(get(r, 'Cách làm'))}</td></tr>`).join('')}</table>`;
}

function found() {
  const q = fold(st.q.trim());
  const rows = DB['Thuật ngữ'].filter((r) => (!st.cat || r.o['nhóm (việt)'] === st.cat) && (!q || fold([r.o['english'], r.o['中文'], r.o['pinyin'], r.o['tiếng việt']].join(' ')).includes(q)));
  return `<p role="status" class="soft">${rows.length ? t('count', { so: rows.length }) : t('none')}</p>${rows.map((r) => `<div class="term"><b>${esc(r.o['english'])}</b><span lang="zh" class="zh">${esc(r.o['中文'] || '–')}</span><span class="soft">${esc(r.o['pinyin'])}</span><span>${esc(r.o['tiếng việt'])}</span></div>`).join('')}`;
}

/* ---------- phép tính ---------- */
const HE_SO = { in: 25.4, lb: 0.45359237, cf: 0.028316846592 };
function doi(u, side, v) { return v === '' ? '' : String(+(side === 'a' ? v * HE_SO[u] : v / HE_SO[u]).toFixed(3)); }

/* thử cả 6 cách đặt thùng, lấy cách xếp được nhiều nhất */
function xep(l, w, h) {
  return [[l, w, h], [l, h, w], [w, l, h], [w, h, l], [h, l, w], [h, w, l]].map((p) => {
    const a = Math.floor(SO.cont_dai / p[0]), b = Math.floor(SO.cont_rong / p[1]), c = Math.floor(SO.cont_cao / p[2]);
    return { p, a, b, c, n: a * b * c };
  }).reduce((x, y) => (y.n > x.n ? y : x));
}
function hinh(na, nc, a, c, LA, LC) {
  if (na * nc > 600) return '';
  let o = '';
  for (let i = 0; i < na; i++) for (let j = 0; j < nc; j++) o += `<i style="left:${i * a / LA * 100}%;bottom:${j * c / LC * 100}%;width:${a / LA * 100}%;height:${c / LC * 100}%"></i>`;
  return o;
}
function calc() {
  const [l, w, h, gw] = ['l', 'w', 'h', 'g'].map((k) => +st.box[k]);
  if (!(l > 0 && w > 0 && h > 0 && gw > 0)) return `<p class="banner">${t('need')}</p>`;
  const v3 = l * w * h, cu = v3 / 1728, d = [l, w, h].sort((a, b) => b - a), girth = d[0] + 2 * d[1] + 2 * d[2];
  const f = xep(l, w, h), byV = Math.floor(SO.form_cuft / cu), best = Math.min(byV, f.n, Math.floor(SO.cont_tai / gw)), full = best * gw / SO.cont_tai * 100;
  /* UPS làm tròn từng cạnh lên trước khi so giới hạn và tính cân nặng quy đổi */
  const up = d.map(Math.ceil), upGirth = up[0] + 2 * up[1] + 2 * up[2];
  const quy = Math.ceil(up[0] * up[1] * up[2] / SO.ups_chia);
  const checks = [['chk_len', SO.ups_dai, d[0], 'inch', up[0]], ['chk_girth', SO.ups_tong, girth, 'inch', upGirth], ['chk_wt', SO.ups_nang, gw, 'lbs', gw]].map((c) => [...c, c[4] <= c[1]]);
  return `${h2('k1', 'k1a')}<div class="grid g230">
      <div class="rule"><p>${t('vol1')}</p><p class="soft">${l} × ${w} × ${h}</p><p class="sum">${num(v3, 1)} inch³</p></div>
      <div class="rule"><p>${t('vol2')}</p><p class="soft">${num(v3, 1)} ÷ 1,728</p><p class="sum">${num(cu)} cuft</p></div>
      <div class="rule"><p>${t('vol3')}</p><p class="soft">${num(cu)} ÷ 35.31</p><p class="sum">${num(cu / 35.3147)} m³</p></div></div>
    ${h2('k2', 'k2a')}<div class="grid g300">
      <section class="box cool"><h3>${t('w1')}</h3><p class="huge">${byV}</p><p>${t('byVolT', { form: num(SO.form_cuft), cuft: num(cu), so_thung: byV, the_tich: num(SO.cont_cuft), phan_tram: num(SO.form_cuft / SO.cont_cuft * 100, 0) })}</p></section>
      <section class="box cool"><h3>${t('w2')}</h3><p class="huge">${f.n}</p><p>${t('byFitT', { hang: f.a, cot: f.b, lop: f.c, so_thung: f.n })}</p></section>
      <section class="box dark"><h3>${t('w3')}</h3><p class="huge">${best}</p><p>${t('loadT', { nang: num(best * gw, 0), phan_tram: num(full, 0), toi_da: num(SO.cont_tai) })} ${full < 80 && best ? t('loadSpace') : ''}</p></section></div>
    <div class="views"><figure style="flex:4.45 1 0"><div role="img" aria-label="${t('sideV')}" style="aspect-ratio:${SO.cont_dai}/${SO.cont_cao}">${hinh(f.a, f.c, f.p[0], f.p[2], SO.cont_dai, SO.cont_cao)}</div><figcaption>${t('sideV')}</figcaption></figure>
      <figure style="flex:.87 1 0"><div role="img" aria-label="${t('endV')}" style="aspect-ratio:${SO.cont_rong}/${SO.cont_cao}">${hinh(f.b, f.c, f.p[1], f.p[2], SO.cont_rong, SO.cont_cao)}</div><figcaption>${t('endV')}</figcaption></figure></div>
    <p class="under"><b>${t('why3')}</b> ${t('why3a')}</p>
    ${h2('k3', 'k3a')}<div class="grid g260">${DB['Vận chuyển'].map((r) => `<div class="rule"><h3>${esc(get(r, 'Tên'))}</h3><p>${br(get(r, 'Giải thích'))}</p></div>`).join('')}</div>
    <h3 class="group dark-ink">${t('chk')}</h3>${checks.map((c) => `<div class="term"><b>${t(c[0])}</b><span>${t('chk_max')} ${c[1]} ${c[3]}</span><span>${t('chk_this')} ${num(c[2])} ${c[3]}</span><b class="${c[5] ? 'ok' : 'bad'}">${t(c[5] ? 'chk_ok' : 'chk_no')}</b></div>`).join('')}
    <p class="verdict">${t(checks.every((c) => c[5]) ? 'verdict_ok' : 'verdict_no')}</p><p class="under">${t('dimT', { chia: SO.ups_chia, quy_doi: num(quy, 0), nang: num(gw) })}</p>`;
}

/* ---------- vẽ trang và xử lý bấm ---------- */
function draw() {
  document.documentElement.lang = st.lang === 'zh' ? 'zh-CN' : st.lang;
  document.title = raw('brand') + (st.page === 'home' ? '' : ' | ' + (st.page === 'detail' ? get(DB['File dữ liệu'][st.file], 'Tên') : raw('menu_' + st.page)));
  $('brand').innerHTML = t('brand');
  $('nav').setAttribute('aria-label', raw('navLabel'));
  $('nav').innerHTML = PAGES.map((p) => `<a href="#${p}" ${p === (st.page === 'detail' ? 'files' : st.page) ? 'aria-current="page"' : ''}>${t('menu_' + p)}</a>`).join('');
  $('langs').innerHTML = LANGS.map((l) => `<button data-lang="${l[0]}" aria-pressed="${l[0] === st.lang}">${l[1]}</button>`).join('');
  $('foot').innerHTML = `<span>${t('foot')}</span><span>${t('upd')}</span>`;
  $('page').innerHTML = VIEW[st.page]() + report();
  document.querySelectorAll('#page img').forEach((i) => i.addEventListener('error', () => { i.classList.add('lost'); i.alt = 'Không thấy hình: ' + decodeURIComponent(i.getAttribute('src')); }));
}
/* bảng nhắc lỗi dữ liệu: chỉ hiện khi xem thử trên máy, hoặc khi thêm ?kiemtra vào link */
function report() {
  const local = ['localhost', '127.0.0.1'].includes(location.hostname) || new URLSearchParams(location.search).has('kiemtra');
  return local && problems.length ? `<aside class="report"><b>Kiểm tra dữ liệu: ${problems.length} chỗ cần xem lại trong file Excel</b><ul>${problems.slice(0, 30).map((p) => `<li>${esc(p)}</li>`).join('')}</ul></aside>` : '';
}
/* vẽ lại nhưng giữ con trỏ bàn phím ở đúng nút vừa bấm */
function redraw(btn) {
  const a = ['data-set', 'data-lang', 'data-cat', 'data-act'].find((n) => btn.hasAttribute(n)), v = btn.getAttribute(a);
  draw();
  const same = [...document.querySelectorAll(`[${a}]`)].find((b) => b.getAttribute(a) === v);
  if (same) same.focus({ preventScroll: true });
}
const reset = () => { st.box = { l: SO.vd_dai, w: SO.vd_rong, h: SO.vd_cao, g: SO.vd_nang }; };
function moTrang(p) {
  const m = /^file-(\d+)$/.exec(p), i = m ? DB['File dữ liệu'].findIndex((f) => get(f, 'Số') === m[1] && coChiTiet(f)) : -1;
  if (i >= 0) { st.page = 'detail'; st.file = i; st.part = 0; } else st.page = m ? 'files' : PAGES.includes(p) ? p : 'home';
}
const fromHash = () => moTrang(location.hash.slice(1));

document.addEventListener('click', (e) => {
  const b = e.target.closest('button');
  if (!b) return;
  const d = b.dataset;
  if (d.set) { const [k, v] = d.set.split(':'); st[k] = +v; }
  if (d.page) { location.hash = d.page; return; }
  if (d.lang) {
    st.lang = d.lang; save('lang', d.lang);
    const u = new URL(location.href); u.searchParams.set('lang', d.lang); history.replaceState(null, '', u);
  }
  if ('cat' in d) st.cat = d.cat;
  if (d.act === 'try36') st.box.h = 36;
  if (d.act === 'reset') reset();
  redraw(b);
  /* trên điện thoại phần chi tiết nằm dưới danh sách nên cuộn tới đó */
  if (d.show && (innerWidth < 820 || d.top)) $(d.show).scrollIntoView({ block: 'start' });
});
document.addEventListener('input', (e) => {
  const i = e.target, d = i.dataset;
  if (i.id === 'q') { st.q = i.value; $('found').innerHTML = found(); }
  if (d.box) { st.box[d.box] = i.value; $('calc').innerHTML = calc(); }
  if (d.unit) { const [u, s] = d.unit.split(':'); document.querySelector(`[data-unit="${u}:${s === 'a' ? 'b' : 'a'}"]`).value = doi(u, s, i.value); }
});
addEventListener('hashchange', () => { fromHash(); draw(); scrollTo(0, 0); });

(async () => {
  const want = new URLSearchParams(location.search).get('lang') || read('lang');
  if (LANGS.some((l) => l[0] === want)) st.lang = want;
  try {
    nap(await docExcel(FILE_DU_LIEU));
    if (!Object.keys(UI).length) throw new Error('KHONG_CO_GIAO_DIEN');
    reset();
    fromHash();
    draw();
  } catch (err) {
    console.error(err);
    const why = location.protocol === 'file:' ? 'Web đang được mở trực tiếp bằng cách bấm đúp file. Hãy mở bằng Live Server trong VS Code.'
      : err.message === 'KHONG_THAY' ? `Không tìm thấy file ${FILE_DU_LIEU}. Kiểm tra lại tên file và thư mục.`
      : err.message === 'KHONG_PHAI_XLSX' ? `File ${FILE_DU_LIEU} không phải Excel .xlsx, hoặc đang bị khóa bằng mật khẩu.`
      : err.message === 'KHONG_CO_GIAO_DIEN' ? 'File Excel thiếu sheet "Giao diện" hoặc sheet này trống.'
      : 'Không đọc được dữ liệu. Thử tải lại trang; nếu vẫn lỗi, lấy lại bản Excel trước đó.';
    $('page').innerHTML = `<main class="wrap"><h1>Chưa tải được nội dung</h1><p class="lead">${esc(why)}</p></main>`;
  }
})();

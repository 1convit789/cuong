/* Thể thức + xuất .docx cho "Soạn văn bản triển khai" */
(function (g) {
  const LOAI = {
    KH: { ten: 'KẾ HOẠCH', ma: 'KH' },
    CV: { ten: 'CÔNG VĂN', ma: 'CV' },
    HD: { ten: 'HƯỚNG DẪN', ma: 'HD' },
    TB: { ten: 'THÔNG BÁO', ma: 'TB' }
  };

  function ngayChu(iso, diaDanh) {
    let d = new Date();
    if (iso) { const p = iso.split('-').map(Number); d = new Date(p[0], p[1] - 1, p[2]); }
    const dd = d.getDate(), mm = d.getMonth() + 1;
    const ds = dd < 10 ? '0' + dd : '' + dd;
    const ms = mm < 3 ? '0' + mm : '' + mm;
    return (diaDanh || '...') + ', ngày ' + ds + ' tháng ' + ms + ' năm ' + d.getFullYear();
  }

  // Các dòng thể thức dùng chung cho xem trước và Word
  function meta(s) {
    const L = LOAI[s.loai] || LOAI.KH;
    const dang = s.khoi !== 'NN';
    const so = (s.so || '').trim() || '    ';
    const kh = (s.kyHieu || '').trim() || '...';
    let soLine;
    if (dang) soLine = 'Số ' + so + '-' + L.ma + '/' + kh;
    else soLine = s.loai === 'CV' ? 'Số: ' + so + '/' + kh : 'Số: ' + so + '/' + L.ma + '-' + kh;
    return {
      dang, L,
      capTren: (s.capTren || '').toUpperCase(),
      coQuan: (s.coQuan || '').toUpperCase(),
      soLine,
      vv: s.loai === 'CV' ? 'V/v ' + (s.trichYeu || '') : '',
      quocHieu: dang ? 'ĐẢNG CỘNG SẢN VIỆT NAM' : 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',
      tieuNgu: dang ? '' : 'Độc lập - Tự do - Hạnh phúc',
      ngay: ngayChu(s.ngay, s.diaDanh),
      ten: L.ten,
      trichYeu: s.loai === 'CV' ? '' : (s.trichYeu || ''),
      kinhGui: s.loai === 'CV' ? (s.kinhGui || []) : [],
      blocks: s.blocks || [],
      noiNhan: (s.noiNhan || []).filter(x => x.trim()),
      quyen: (s.quyen || []).filter(x => x.trim()).map(x => x.toUpperCase()),
      nguoiKy: s.nguoiKy || ''
    };
  }

  // Tách đoạn có [chỗ cần điền] để tô vàng
  function parts(t) {
    const out = []; const re = /\[[^\]]*\]/g; let i = 0, m;
    while ((m = re.exec(t))) { if (m.index > i) out.push({ t: t.slice(i, m.index) }); out.push({ t: m[0], hl: 1 }); i = m.index + m[0].length; }
    if (i < t.length) out.push({ t: t.slice(i) });
    return out;
  }

  function buildDocx(D, s) {
    const m = meta(s);
    const F = 'Times New Roman';
    const R = (text, o = {}) => new D.TextRun({ text, font: F, size: (o.sz || 14) * 2, bold: o.b, italics: o.i, underline: o.u ? {} : undefined, highlight: o.hl ? 'yellow' : undefined });
    const P = (runs, o = {}) => new D.Paragraph({
      children: Array.isArray(runs) ? runs : [runs],
      alignment: o.al || D.AlignmentType.CENTER,
      indent: o.ind ? { firstLine: o.ind } : undefined,
      spacing: { before: o.bf || 0, after: o.af || 0, line: o.ln || 240 }
    });
    const C = D.AlignmentType.CENTER, J = D.AlignmentType.JUSTIFIED, LEFT = D.AlignmentType.LEFT;
    const none = { style: D.BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const nb = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
    const cell = (kids, w) => new D.TableCell({ children: kids, width: { size: w, type: D.WidthType.DXA }, borders: nb });
    const W = 9354; // 21cm - 3cm - 1.5cm

    // Phần đầu
    let left, right, lw, rw;
    if (m.dang) {
      lw = 4300; rw = W - lw;
      left = [];
      if (m.capTren) left.push(P(R(m.capTren)));
      left.push(P(R(m.coQuan, { b: 1 })), P(R('*')), P(R(m.soLine)));
      if (m.vv) left.push(P(R(m.vv, { sz: 12, i: 1 })));
      right = [P(R(m.quocHieu, { b: 1, sz: 15, u: 1 })), P(R(' ')), P(R(m.ngay, { i: 1 }))];
    } else {
      lw = 3600; rw = W - lw;
      left = [];
      if (m.capTren) left.push(P(R(m.capTren, { sz: 13 })));
      left.push(P(R(m.coQuan, { b: 1, sz: 13 })), P(R('_______', { sz: 10 })), P(R(m.soLine, { sz: 13 }), { bf: 120 }));
      if (m.vv) left.push(P(R(m.vv, { sz: 12 })));
      right = [P(R(m.quocHieu, { b: 1, sz: 13 })), P(R(m.tieuNgu, { b: 1, sz: 14, u: 1 })), P(R(' ')), P(R(m.ngay, { i: 1 }))];
    }
    const head = new D.Table({
      width: { size: W, type: D.WidthType.DXA }, columnWidths: [lw, rw], borders: nb,
      rows: [new D.TableRow({ children: [cell(left, lw), cell(right, rw)] })]
    });

    const body = [head];
    if (m.trichYeu) {
      body.push(P(R(m.ten, { b: 1, sz: 15 }), { bf: 360 }));
      body.push(P(R(m.trichYeu, { b: 1 })));
      body.push(P(R(m.dang ? '-----' : '__________')), P(R(' '), { af: 60 }));
    } else if (m.kinhGui.length) {
      body.push(P(R(' '), { bf: 120 }));
      m.kinhGui.forEach((k, i) => body.push(P([R(i === 0 ? 'Kính gửi: ' : '                 '), R(k)], { al: m.kinhGui.length > 1 ? LEFT : C, ind: m.kinhGui.length > 1 ? 1700 : undefined, af: 60 })));
      body.push(P(R(' ')));
    }
    m.blocks.forEach(b => {
      const t = (b.t || '').trim(); if (!t) return;
      const o = b.k === 'h1' ? { b: 1 } : b.k === 'h2' ? { b: 1 } : b.k === 'h3' ? { b: 1, i: 1 } : {};
      const runs = parts(b.k === 'h1' ? t.toUpperCase() : t).map(x => R(x.t, Object.assign({}, o, { hl: x.hl })));
      body.push(P(runs, { al: J, ind: 567, bf: 60, af: 60, ln: 276 }));
    });

    // Nơi nhận + chữ ký
    const nn = [P(R('Nơi nhận:', m.dang ? { u: 1 } : { b: 1, i: 1, sz: 12 }), { al: LEFT, bf: 240 })];
    m.noiNhan.forEach(x => nn.push(P(parts(x).map(p => R(p.t, { sz: m.dang ? 12 : 11, hl: p.hl })), { al: LEFT })));
    const ky = [P(R(' '), { bf: 240 })];
    m.quyen.forEach(q => ky.push(P(R(q, { b: 1 }))));
    for (let i = 0; i < 4; i++) ky.push(P(R(' ')));
    ky.push(P(R(m.nguoiKy, { b: 1 })));
    body.push(new D.Table({
      width: { size: W, type: D.WidthType.DXA }, columnWidths: [4500, W - 4500], borders: nb,
      rows: [new D.TableRow({ children: [cell(nn, 4500), cell(ky, W - 4500)] })]
    }));

    return new D.Document({
      styles: { default: { document: { run: { font: F, size: 28 } } } },
      sections: [{
        properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1701, right: 851 } } },
        children: body
      }]
    });
  }

  function plainText(s) {
    const m = meta(s);
    const L = [];
    if (m.capTren) L.push(m.capTren);
    L.push(m.coQuan, m.soLine); if (m.vv) L.push(m.vv);
    L.push('', m.quocHieu); if (m.tieuNgu) L.push(m.tieuNgu);
    L.push(m.ngay, '');
    if (m.trichYeu) L.push(m.ten, m.trichYeu, '');
    m.kinhGui.forEach((k, i) => L.push((i ? '          ' : 'Kính gửi: ') + k));
    if (m.kinhGui.length) L.push('');
    m.blocks.forEach(b => L.push(b.k === 'h1' ? (b.t || '').toUpperCase() : b.t));
    L.push('', 'Nơi nhận:'); m.noiNhan.forEach(x => L.push(x));
    L.push('', ...m.quyen, '', m.nguoiKy);
    return L.join('\n');
  }

  g.VB = { LOAI, meta, parts, buildDocx, plainText, ngayChu };
})(typeof window !== 'undefined' ? window : globalThis);

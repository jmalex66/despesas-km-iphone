// Interpreta o texto reconhecido de um talão português: data, total, categoria, descrição.
const OCR = (() => {
  const CAT_KW = [
    ['gasoil', /\b(galp|repsol|cepsa|prio|bp\b|petroprix|alves bandeira|shell|moeve|plenoil|ballenoil|intermarch[eé] combust|gas[oó]leo|gasolina|gasolinera|carburante|estaci[oó]n de servicio|diesel|combust[ií]vel|sem chumbo|sin plomo|adblue|litros?\b|\d+[.,]\d+\s*l\s*x)/i],
    ['peaje', /\b(via verde|portage|portagem|ascendi|brisa|autoestrada|auto-estrada|scut|peaje|autopista|v[ií]a-?t\b|abertis)/i],
    ['parking', /\b(parque|estaciona|parking|parquin|aparcamiento|emel|saba|empark|telpark|interparking|ora\b)/i],
    ['hotel', /\b(hotel|hostal|hostel|alojamento|alojamiento|pousada|parador|estadia|estancia|check-?in|n[oº]\s*quarto|quarto|habitaci[oó]n)\b/i],
    ['transporte', /\b(uber|bolt|cabify|t[aá]xi|cp\s*-?\s*comboios|comboio|tren|ave\b|tap\b|ryanair|easyjet|iberia|vueling|air europa|voo|vuelo|bilhete|billete|aeroporto|aeropuerto|renfe|ouigo|iryo|metro)/i],
    ['mantenimiento', /\b(oficina|taller|pneu|neum[aá]tico|lavagem|lavado|lava-?jato|inspec[cç][aã]o|itv\b|revis[aã]o|norauto|midas|carglass|[oó]leo motor)/i],
    ['correo', /\b(ctt|correios|correos|envio|env[ií]o|portes|mrw|seur)\b/i],
    ['comidas', /\b(restaurante|restaura[cç][aã]o|caf[eé]|cafeter[ií]a|snack|bar\b|pastelaria|padaria|panader[ií]a|tasca|taberna|meson|mes[oó]n|churrasqueira|asador|cervejaria|cervecer[ií]a|marisqueira|marisquer[ií]a|pizz|menu|men[uú] del d[ií]a|prato|plato|bebida|sobremesa|postre|refei[cç][aã]o|couvert|sopa|bocadillo|mesa\s*\d|comensales|hotelaria|hosteler[ií]a)/i],
  ];
  const DESC = { comidas:'Comida', gasoil:'Gasoil', hotel:'Hotel', peaje:'Peaje', parking:'Parking', transporte:'Taxi', mantenimiento:'Mantenimiento', correo:'Correo', varios:'Varios' };

  const AMT = /(?<![\d.,])(\d{1,3}(?:[ .]\d{3})+|\d{1,5})[.,](\d{2})(?![\d])/g;
  const BAD_LINE = /(capital\s*social|nif|cif|contribuinte|n\.?\s*º?\s*fatura|telef|tel\.|iban|\bl\s*x\b|litro|pre[cç]o\s*\/?\s*l|€\s*\/\s*l|\/l\b|matr[ií]cula|kms?\b|atcud)/i;
  const TOTAL_LINE = /(total|a\s*pagar|valor\s*pago|montante|importe|pago|multibanco|visa|cart[aã]o|tarjeta|numer[aá]rio|dinheiro|efectivo|entregado)/i;
  const NOT_TOTAL = /(sub-?\s*total|total\s*(de\s*)?iva|iva\s*total|imposto|impuesto|taxa|base|incid|desconto|descuento|poupan|ahorro|troco|cambio|devuelto|cuota|total\s*sem|total\s*sin|s\/\s*iva|isp|redu)/i;

  function amountsIn(line) {
    const out = []; let m; AMT.lastIndex = 0;
    while ((m = AMT.exec(line))) {
      const v = parseFloat(m[1].replace(/[ .]/g, '') + '.' + m[2]);
      if (v > 0 && v < 5000) out.push(v);
    }
    return out;
  }

  function parseDate(text, hoje = new Date()) {
    const cands = [];
    const push = (y, m, d, idx, pref) => {
      y = Number(y); m = Number(m); d = Number(d);
      if (y < 100) y += 2000;
      if (m < 1 || m > 12 || d < 1 || d > 31) return;
      const dt = new Date(y, m - 1, d);
      if (dt.getMonth() !== m - 1) return;
      const diff = (hoje - dt) / 86400000;
      if (diff < -2 || diff > 400) return;
      cands.push({ iso: `${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`, idx, pref });
    };
    let m;
    const re1 = /\b(20\d{2})[-\/.](\d{1,2})[-\/.](\d{1,2})\b/g;
    while ((m = re1.exec(text))) push(m[1], m[2], m[3], m.index, 0);
    const re2 = /\b(\d{1,2})[-\/.](\d{1,2})[-\/.](20\d{2}|\d{2})\b/g;
    while ((m = re2.exec(text))) push(m[3], m[2], m[1], m.index, 0);
    for (const c of cands) {
      const before = text.slice(Math.max(0, c.idx - 25), c.idx);
      if (/data|date|fecha|emiss|emisi/i.test(before)) c.pref = 1;
      if (/venc|validade|expira/i.test(before)) c.pref = -1;
    }
    cands.sort((a, b) => b.pref - a.pref || a.idx - b.idx);
    return cands.length ? cands[0].iso : null;
  }

  function parseHora(text) {
    const m = text.match(/\b([01]?\d|2[0-3])[:h]([0-5]\d)(?::[0-5]\d)?\b/);
    return m ? Number(m[1]) : null;
  }

  const STRONG = /(\btotal\b|a\s*pagar|importe|montante|valor\s*pago)/i;
  function parseTotal(lines) {
    const forte = [], fraco = [];
    lines.forEach((l, i) => {
      if (!TOTAL_LINE.test(l) || NOT_TOTAL.test(l) || BAD_LINE.test(l)) return;
      let a = amountsIn(l);
      if (!a.length && lines[i + 1] && !BAD_LINE.test(lines[i + 1])) a = amountsIn(lines[i + 1]);
      (STRONG.test(l) ? forte : fraco).push(...a);
    });
    if (forte.length) {
      const confirmados = forte.filter(v => fraco.includes(v) || forte.filter(x => x === v).length > 1);
      return confirmados.length ? Math.max(...confirmados) : Math.max(...forte);
    }
    if (fraco.length) {
      const freq = {}; fraco.forEach(v => freq[v] = (freq[v] || 0) + 1);
      const best = Object.entries(freq).sort((a, b) => b[1] - a[1] || b[0] - a[0])[0];
      return best[1] > 1 ? Number(best[0]) : Math.min(...fraco);
    }
    const all = [];
    lines.forEach(l => { if (!BAD_LINE.test(l)) all.push(...amountsIn(l)); });
    return all.length ? Math.max(...all) : null;
  }

  function parse(text, hoje) {
    text = String(text || '').replace(/\r/g, '');
    const lines = text.split('\n').map(s => s.trim()).filter(Boolean);
    let cat = 'varios';
    for (const [k, re] of CAT_KW) if (re.test(text)) { cat = k; break; }
    const hora = parseHora(text);
    let desc = DESC[cat];
    if (cat === 'comidas' && hora != null && (hora >= 19 || hora < 4)) desc = 'Cena';
    if (cat === 'transporte') {
      if (/tap\b|ryanair|easyjet|iberia|vueling|air europa|voo|vuelo|aeroporto|aeropuerto/i.test(text)) desc = 'Avión';
      else if (/comboio|tren|renfe|ave\b|ouigo|iryo|cp\b/i.test(text)) desc = 'Tren';
    }
    const comerciante = (lines.find(l => /[a-zA-ZÀ-ú]{3,}/.test(l) && !BAD_LINE.test(l)) || '').slice(0, 50);
    return { data: parseDate(text, hoje), total: parseTotal(lines), cat, desc, comerciante };
  }

  // Junta o resultado do ML Kit em linhas, por ordem de leitura (ordena blocos de cima para baixo)
  function textoDeResultado(res) {
    if (!res) return '';
    if (!res.blocks || !res.blocks.length) return res.text || '';
    const ls = [];
    res.blocks.forEach(b => (b.lines || []).forEach(l => ls.push({ t: l.text, y: l.boundingBox ? (l.boundingBox.top + l.boundingBox.bottom) / 2 : 0, x: l.boundingBox ? l.boundingBox.left : 0, h: l.boundingBox ? (l.boundingBox.bottom - l.boundingBox.top) : 10 })));
    ls.sort((a, b) => a.y - b.y);
    // agrupar linhas que estão à mesma altura (ex.: "TOTAL" à esquerda e "12,85 €" à direita)
    const rows = [];
    for (const l of ls) {
      const r = rows[rows.length - 1];
      if (r && Math.abs(r.y - l.y) < Math.max(6, l.h * 0.6)) { r.items.push(l); }
      else rows.push({ y: l.y, items: [l] });
    }
    return rows.map(r => r.items.sort((a, b) => a.x - b.x).map(i => i.t).join('  ')).join('\n');
  }

  return { parse, textoDeResultado };
})();
if (typeof module !== 'undefined') module.exports = OCR;

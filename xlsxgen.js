// Preenche os modelos Excel originais editando diretamente o XML (preserva toda a formatação).
const XG = (() => {
  const MESES_ES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
  const COLS = { comidas:'D', hotel:'E', correo:'F', peaje:'G', parking:'H', gasoil:'I', mantenimiento:'J', transporte:'K', invitaciones:'L', varios:'M' };

  const esc = s => String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  const serial = iso => { const [y,m,d] = iso.split('-').map(Number); return (Date.UTC(y,m-1,d) - Date.UTC(1899,11,30)) / 86400000; };
  const colNum = ref => { const L = ref.match(/^[A-Z]+/)[0]; let n = 0; for (const ch of L) n = n*26 + ch.charCodeAt(0) - 64; return n; };

  function cellXml(ref, attrs, val) {
    attrs = attrs.replace(/\s+t="[^"]*"/, '');
    if (val === null || val === undefined || val === '') return `<c r="${ref}"${attrs}/>`;
    if (typeof val === 'number') return `<c r="${ref}"${attrs}><v>${val}</v></c>`;
    if (typeof val === 'object' && val.f) return `<c r="${ref}"${attrs}><f>${esc(val.f)}</f></c>`;
    return `<c r="${ref}"${attrs} t="inlineStr"><is><t xml:space="preserve">${esc(val)}</t></is></c>`;
  }

  function setCell(xml, ref, val) {
    const re = new RegExp('<c r="' + ref + '"([^>]*?)(/>|>[\\s\\S]*?</c>)');
    const m = xml.match(re);
    if (m) return xml.replace(re, () => cellXml(ref, m[1], val));
    if (val === null || val === undefined || val === '') return xml;
    // célula inexistente: inserir na linha, por ordem de coluna
    const row = ref.match(/\d+$/)[0];
    const rowRe = new RegExp('(<row r="' + row + '"[^>]*>)([\\s\\S]*?)(</row>)');
    const rm = xml.match(rowRe);
    const nc = cellXml(ref, '', val);
    if (!rm) {
      // inserir linha nova antes da primeira linha com número maior
      const rows = [...xml.matchAll(/<row r="(\d+)"/g)];
      const next = rows.find(r => Number(r[1]) > Number(row));
      const newRow = `<row r="${row}">${nc}</row>`;
      if (next) return xml.slice(0, next.index) + newRow + xml.slice(next.index);
      return xml.replace('</sheetData>', newRow + '</sheetData>');
    }
    const cells = [...rm[2].matchAll(/<c r="([A-Z]+\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)];
    const after = cells.find(c => colNum(c[1]) > colNum(ref));
    let inner;
    if (after) inner = rm[2].slice(0, after.index) + nc + rm[2].slice(after.index);
    else inner = rm[2] + nc;
    return xml.replace(rowRe, () => rm[1] + inner + rm[3]);
  }

  async function finalize(zip, sheetXml) {
    // remover valores em cache das fórmulas e forçar recálculo ao abrir
    sheetXml = sheetXml.replace(/(<f[^>]*\/>|<f[^>]*>[^<]*<\/f>)<v>[^<]*<\/v>/g, '$1');
    zip.file('xl/worksheets/sheet1.xml', sheetXml);
    let wb = await zip.file('xl/workbook.xml').async('string');
    wb = wb.replace(/<calcPr([^>]*?)\/>/, (m, a) => '<calcPr' + a.replace(/\s*fullCalcOnLoad="[^"]*"/, '') + ' fullCalcOnLoad="1"/>');
    zip.file('xl/workbook.xml', wb);
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      let ct = await zip.file('[Content_Types].xml').async('string');
      ct = ct.replace(/<Override[^>]*calcChain[^>]*\/>/, '');
      zip.file('[Content_Types].xml', ct);
      let rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
      rels = rels.replace(/<Relationship[^>]*calcChain[^>]*\/>/, '');
      zip.file('xl/_rels/workbook.xml.rels', rels);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // gastos: [{data:'YYYY-MM-DD', cat:'comidas', desc:'Comida', valor:12.3}] já ordenados
  async function gerarGastos(JSZip, templateBytes, { nome, mes, gastos }) {
    const zip = await JSZip.loadAsync(templateBytes);
    let x = await zip.file('xl/worksheets/sheet1.xml').async('string');
    const [y, m] = mes.split('-').map(Number);
    const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
    x = setCell(x, 'A1', 'NOMBRE :                         ' + nome);
    x = setCell(x, 'J1', serial(`${y}-${String(m).padStart(2,'0')}-01`));
    x = setCell(x, 'L1', serial(`${y}-${String(m).padStart(2,'0')}-${last}`));
    x = setCell(x, 'A4', 'GASTOS DE DESPLAZAMIENTO ' + y);
    const cols = 'ABCDEFGHIJKLM'.split('');
    for (let r = 8; r <= 34; r++) for (const c of cols) x = setCell(x, c + r, null);
    gastos.slice(0, 27).forEach((g, i) => {
      const r = 8 + i;
      x = setCell(x, 'A' + r, g.desc);
      x = setCell(x, 'B' + r, serial(g.data));
      x = setCell(x, (COLS[g.cat] || 'M') + r, Math.round(g.valor * 100) / 100);
    });
    return finalize(zip, x);
  }

  // semanas: [{ini:'YYYY-MM-DD', fim:'YYYY-MM-DD', loc:'', kmIni:n, kmFim:n}]
  async function gerarKm(JSZip, templateBytes, { nome, mes, semanas, titulo }) {
    const zip = await JSZip.loadAsync(templateBytes);
    let x = await zip.file('xl/worksheets/sheet1.xml').async('string');
    const [y, m] = mes.split('-').map(Number);
    if (titulo) x = setCell(x, 'A1', titulo);
    x = setCell(x, 'F6', MESES_ES[m - 1]);
    x = setCell(x, 'G6', y);
    if (nome) x = setCell(x, 'C22', nome);
    for (let r = 9; r <= 16; r++) for (const c of ['A','B','C','E','F','G']) x = setCell(x, c + r, null);
    semanas.slice(0, 8).forEach((s, i) => {
      const r = 9 + i;
      x = setCell(x, 'A' + r, serial(s.ini));
      x = setCell(x, 'B' + r, serial(s.fim));
      x = setCell(x, 'C' + r, s.loc || '');
      if (s.kmIni !== '' && s.kmIni != null) x = setCell(x, 'E' + r, Number(s.kmIni));
      if (s.kmFim !== '' && s.kmFim != null) x = setCell(x, 'F' + r, Number(s.kmFim));
      if (s.kmFim !== '' && s.kmFim != null && s.kmIni !== '' && s.kmIni != null) x = setCell(x, 'G' + r, { f: `F${r}-E${r}` });
    });
    return finalize(zip, x);
  }

  return { gerarGastos, gerarKm, MESES_ES, COLS, setCell };
})();
if (typeof module !== 'undefined') module.exports = XG;

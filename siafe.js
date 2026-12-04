/* Lotes Agendados - botao do SIAFE
   Baixa os lotes de agendamento escolhidos (Execucao de PD) direto em .xlsx, com o nome do lote.
   Caminho que repete para cada lote:
   Lote de Agendamento (lupa) -> escolhe o lote -> Ok -> Pesquisar -> marcar todas (seta) ->
   Imprimir -> Confirmar -> (le os dados do relatorio e gera o .xlsx) -> Sair
   NUNCA clica em Executar, Publicar, Salvar, Excluir, Alterar Data, Agendar ou Incluir. */
(function () {
  var HOST = 'siafe2.fazenda.rj.gov.br';
  if (location.hostname !== HOST) {
    alert('Abra o SIAFE (' + HOST + '), entre com seu login e clique no botão de novo.');
    return;
  }
  if (document.getElementById('lotesAg_overlay')) return;

  var BLOQUEADOS = /Executar|Publicar|Salvar|Excluir|Alterar|Agendar|Incluir/i;
  var ID = {
    lupa: 'tplSip:lovLoteAgendamento:cmdLov',
    loteInput: 'tplSip:lovLoteAgendamento:itxLovDec::content',
    tabelaLotes: 'tplSip:lovLoteAgendamento:frm_popup:tabLovDec:tabViewerDec',
    okLote: 'tplSip:lovLoteAgendamento:frm_popup:btnOkLovDec',
    cancelarLote: 'tplSip:lovLoteAgendamento:frm_popup:btnCancelarLovDec',
    tipoFiltro: 'tplSip:chTipoFiltro',
    pesquisar: 'tplSip:btnPesquisar',
    tabelaPDs: 'tplSip:tabListaFiltradaPD',
    marcarTodas: 'tplSip:tabListaFiltradaPD:cilExecucaoPrioridadeNormal',
    imprimir: 'tplSip:btnImprimir',
    confirmarImpressao: 'tplSip:btnConfirmarImpressao',
    sairRelatorio: 'pt1:btnCancelar'
  };
  var URL_INICIO = '/Siafe/faces/execucao/financeira/execucaoFinanceiraMain.jsp';
  var URL_EXPORT = '/Siafe/exportServlet?printModelId=flexprintPageablePrintModel&renderImage=true&renderType=';

/* Gera o .xlsx no MESMO formato do XLS do SIAFE ("Impressao Programacoes de Desembolso"):
   brasao + titulos, cabecalho lilas, linhas em Tahoma 8, Valor em #,##0.00, Programacao como data,
   linha de Total, "Impresso por ..." e o rodape SIAFE-Rio com o logo. Sem bibliotecas de fora. */
var IMG_BRASAO = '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';
var IMG_LOGO = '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';
function gerarPlanilhaSiafe(rel) {
  var enc = new TextEncoder();
  function esc(s) {
    return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; })
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  }
  function col(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function b64(s) { var b = atob(s), u = new Uint8Array(b.length); for (var i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; }
  function serial(d) { var m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(d); if (!m) return null; return Math.round((Date.UTC(+m[3], +m[2] - 1, +m[1]) - Date.UTC(1899, 11, 30)) / 86400000); }
  /* estilos: 1 branco | 2 titulo | 3 titulo negrito | 4 encerrado | 5 cabecalho | 6 texto | 7 data | 8 valor | 9 total | 10 impresso | 11 rodape */
  var S = { branco: 1, tit: 2, titB: 3, enc: 4, cab: 5, txt: 6, data: 7, valor: 8, total: 9, impresso: 10, rod: 11 };
  var ULT = 10; /* coluna K (indice 10) */
  var linhas = [];  /* cada linha: { cels: {colIndex: xml}, n: numeroDaLinha } */
  var merges = [];
  function cel(r, c, v, s) {
    var ref = col(c) + r;
    if (v === null || v === undefined || v === '') return '<c r="' + ref + '" s="' + s + '"/>';
    if (typeof v === 'number') return '<c r="' + ref + '" s="' + s + '"><v>' + v + '</v></c>';
    return '<c r="' + ref + '" s="' + s + '" t="inlineStr"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
  }
  function linha(r, cels, fundo) {
    var x = '<row r="' + r + '" ht="12.75" customHeight="1">';
    for (var c = 0; c <= ULT; c++) x += cels[c] !== undefined ? cel(r, c, cels[c][0], cels[c][1]) : cel(r, c, '', fundo === undefined ? S.branco : fundo);
    return x + '</row>';
  }
  var nCols = rel.cabecalho.length;
  var xml = '';
  xml += linha(1, { 1: [rel.governo || 'Governo do Estado do Rio de Janeiro', S.tit] });
  xml += linha(2, { 1: [rel.titulo || 'Impressão Programações de Desembolso Impressão', S.titB] });
  xml += linha(3, { 1: [rel.encerrado || '', S.enc] });
  merges.push('A1:A3', 'B1:' + col(nCols - 1) + '1', 'B2:' + col(nCols - 1) + '2', 'B3:' + col(ULT) + '3');
  var cab = {}; rel.cabecalho.forEach(function (h, c) { cab[c] = [h, S.cab]; });
  xml += '<row r="4" ht="12.75" customHeight="1">' + rel.cabecalho.map(function (h, c) { return cel(4, c, h, S.cab); }).join('') + '</row>';
  var r = 5;
  rel.linhas.forEach(function (l) {
    var cels = {};
    l.forEach(function (v, c) {
      if (typeof v === 'number') cels[c] = [v, S.valor];
      else if (serial(v) !== null) cels[c] = [serial(v), S.data];
      else cels[c] = [v, S.txt];
    });
    xml += linha(r++, cels);
  });
  xml += linha(r++, {});                                                         /* linha em branco */
  xml += linha(r, { 0: [rel.total || '', S.total] }); merges.push('A' + r + ':' + col(ULT) + r); r++;
  xml += linha(r, {}); merges.push('A' + r + ':' + col(nCols - 1) + r); r++;
  xml += linha(r, { 0: [rel.impresso || '', S.impresso] }); merges.push('A' + r + ':' + col(ULT) + r); r++;
  var linhaRodape = r;
  xml += linha(r, { 1: ['SIAFE-Rio / SEFAZ-RJ', S.rod] }); merges.push('B' + r + ':' + col(nCols - 2) + r);
  var larg = [39.99, 39.99, 20.99, 39.99, 11.99, 25.99, 22.99, 10.99, 14.99, 9.99, 9.99];
  var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<dimension ref="A1:' + col(ULT) + linhaRodape + '"/>' +
    '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>' +
    '<sheetFormatPr defaultColWidth="9.0546875" defaultRowHeight="12.75"/>' +
    '<cols>' + larg.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols>' +
    '<sheetData>' + xml + '</sheetData>' +
    '<mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' +
    '<pageMargins left="0.747916666666667" right="0.747916666666667" top="0.984027777777778" bottom="0.984027777777778" header="0.511811023622047" footer="0.511811023622047"/>' +
    '<pageSetup paperSize="9" orientation="portrait"/>' +
    '<drawing r:id="rId1"/></worksheet>';
  function ancora(id, rel_, r0, r1, colOff, rowOff, cx, cy, nome) {
    return '<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + r0 + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>0</xdr:col><xdr:colOff>' + colOff + '</xdr:colOff><xdr:row>' + r1 + '</xdr:row><xdr:rowOff>' + rowOff + '</xdr:rowOff></xdr:to>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + id + '" name="' + nome + '"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip r:embed="' + rel_ + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>';
  }
  var drawing = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    ancora(2, 'rId1', 0, 3, 721080, 152640, 721080, 638280, 'Brasao') +
    ancora(3, 'rId2', linhaRodape - 1, linhaRodape, 1505880, 126000, 1505880, 288000, 'Logo SIAFE') +
    '</xdr:wsDr>';
  var fonte = function (nome, sz, b) { return '<font>' + (b ? '<b/>' : '') + '<sz val="' + sz + '"/><name val="' + nome + '"/></font>'; };
  var branco = 'applyFill="1" fillId="2"';
  var al = function (h, wrap) { return '<alignment horizontal="' + h + '" vertical="top"' + (wrap ? ' wrapText="1"' : '') + '/>'; };
  var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.00"/><numFmt numFmtId="165" formatCode="dd/mm/yy"/></numFmts>' +
    '<fonts count="9">' + fonte('Arial', 10) + fonte('Dialog.plain', 10) + fonte('Dialog.plain', 12, 1) + fonte('Arial', 8) + fonte('Dialog.bold', 8, 1) +
    fonte('Tahoma', 8) + fonte('Arial', 8, 1) + fonte('Tahoma', 6) + fonte('Dialog.plain', 7) + '</fonts>' +
    '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFCCCCFF"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left/><right/><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="12">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>' +
    '<xf numFmtId="0" fontId="1" ' + branco + ' borderId="0" xfId="0" applyFont="1" applyAlignment="1">' + al('center', 1) + '</xf>' +
    '<xf numFmtId="0" fontId="2" ' + branco + ' borderId="0" xfId="0" applyFont="1" applyAlignment="1">' + al('center', 1) + '</xf>' +
    '<xf numFmtId="0" fontId="3" ' + branco + ' borderId="0" xfId="0" applyFont="1" applyAlignment="1">' + al('right', 1) + '</xf>' +
    '<xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + al('left', 1) + '</xf>' +
    '<xf numFmtId="0" fontId="5" ' + branco + ' borderId="0" xfId="0" applyFont="1" applyAlignment="1">' + al('left', 1) + '</xf>' +
    '<xf numFmtId="165" fontId="5" ' + branco + ' borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyAlignment="1">' + al('left', 1) + '</xf>' +
    '<xf numFmtId="164" fontId="3" ' + branco + ' borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyAlignment="1">' + al('right', 1) + '</xf>' +
    '<xf numFmtId="0" fontId="6" ' + branco + ' borderId="0" xfId="0" applyFont="1" applyAlignment="1">' + al('right', 1) + '</xf>' +
    '<xf numFmtId="0" fontId="7" ' + branco + ' borderId="0" xfId="0" applyFont="1" applyAlignment="1">' + al('right', 1) + '</xf>' +
    '<xf numFmtId="0" fontId="8" ' + branco + ' borderId="0" xfId="0" applyFont="1" applyAlignment="1">' + al('left', 1) + '</xf>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  var arquivos = [
    ['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'],
    ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Planilha 1" sheetId="1" r:id="rId1"/></sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
    ['xl/styles.xml', styles],
    ['xl/worksheets/sheet1.xml', sheet],
    ['xl/worksheets/_rels/sheet1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>'],
    ['xl/drawings/drawing1.xml', drawing],
    ['xl/drawings/_rels/drawing1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"/></Relationships>']
  ];
  var lista = arquivos.map(function (a) { return { nome: a[0], dados: enc.encode(a[1]) }; });
  lista.push({ nome: 'xl/media/image1.png', dados: b64(IMG_BRASAO) }, { nome: 'xl/media/image2.png', dados: b64(IMG_LOGO) });
  return zipar(lista);

  function zipar(lista) {
    var tab = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; tab[n] = c >>> 0; }
    function crc(d) { var c = 0xFFFFFFFF; for (var i = 0; i < d.length; i++) c = tab[(c ^ d[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
    var partes = [], central = [], pos = 0;
    lista.forEach(function (f) {
      var nome = enc.encode(f.nome), c = crc(f.dados), n = f.dados.length;
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(12, 0x21, true); h.setUint32(14, c, true); h.setUint32(18, n, true); h.setUint32(22, n, true); h.setUint16(26, nome.length, true);
      var ce = new DataView(new ArrayBuffer(46));
      ce.setUint32(0, 0x02014b50, true); ce.setUint16(4, 20, true); ce.setUint16(6, 20, true); ce.setUint16(14, 0x21, true); ce.setUint32(16, c, true); ce.setUint32(20, n, true); ce.setUint32(24, n, true); ce.setUint16(28, nome.length, true); ce.setUint32(42, pos, true);
      partes.push(new Uint8Array(h.buffer), nome, f.dados); central.push(new Uint8Array(ce.buffer), nome);
      pos += 30 + nome.length + n;
    });
    var tam = central.reduce(function (s, p) { return s + p.length; }, 0);
    var fim = new DataView(new ArrayBuffer(22));
    fim.setUint32(0, 0x06054b50, true); fim.setUint16(8, lista.length, true); fim.setUint16(10, lista.length, true); fim.setUint32(12, tam, true); fim.setUint32(16, pos, true);
    var tudo = partes.concat(central, [new Uint8Array(fim.buffer)]);
    var out = new Uint8Array(tudo.reduce(function (s, p) { return s + p.length; }, 0)), o = 0;
    tudo.forEach(function (p) { out.set(p, o); o += p.length; });
    return out;
  }
}

  /* ---------- tela ---------- */
  var css = '#lotesAg_overlay{position:fixed;inset:0;z-index:2147483000;background:rgba(0,0,0,.45);font:13px Segoe UI,Arial,sans-serif;color:#222}' +
    '#lotesAg_box{position:absolute;inset:20px;background:#fff;border-radius:8px;display:flex;overflow:hidden;box-shadow:0 8px 30px rgba(0,0,0,.4)}' +
    '#lotesAg_left{width:520px;max-width:60%;display:flex;flex-direction:column;border-right:1px solid #ddd}' +
    '#lotesAg_head{padding:12px 14px;background:#0b5cad;color:#fff;display:flex;align-items:center;gap:8px}' +
    '#lotesAg_head b{font-size:15px;flex:1}' +
    '#lotesAg_head button{background:#fff;color:#0b5cad;border:0;border-radius:4px;padding:4px 10px;cursor:pointer}' +
    '#lotesAg_filtros{padding:10px 14px;border-bottom:1px solid #eee;display:flex;flex-direction:column;gap:8px}' +
    '.lotesAg_chips{display:flex;flex-wrap:wrap;gap:6px;align-items:center}' +
    '.lotesAg_chip{border:1px solid #0b5cad;color:#0b5cad;background:#fff;border-radius:14px;padding:3px 10px;cursor:pointer}' +
    '.lotesAg_chip.on{background:#0b5cad;color:#fff}' +
    '#lotesAg_lista{flex:1;overflow:auto;padding:4px 14px}' +
    '#lotesAg_lista label{display:flex;gap:8px;padding:5px 0;border-bottom:1px solid #f2f2f2;cursor:pointer;align-items:flex-start}' +
    '#lotesAg_lista .d{color:#777;white-space:nowrap}' +
    '#lotesAg_foot{padding:10px 14px;border-top:1px solid #eee;display:flex;gap:8px;align-items:center}' +
    '#lotesAg_foot button{padding:7px 14px;border-radius:4px;border:1px solid #0b5cad;cursor:pointer;background:#fff;color:#0b5cad}' +
    '#lotesAg_baixar{background:#0b5cad!important;color:#fff!important}' +
    '#lotesAg_baixar:disabled{opacity:.5;cursor:default}' +
    '#lotesAg_log{max-height:180px;overflow:auto;padding:8px 14px;background:#fafafa;border-top:1px solid #eee;font-size:12px;white-space:pre-wrap}' +
    '#lotesAg_pasta{margin:8px 14px;padding:10px 12px;border:2px solid #0b5cad;border-radius:6px;background:#f3f8fe;font-size:13px}' +
    '#lotesAg_pasta ol{margin:6px 0 6px 18px;padding:0}#lotesAg_pasta li{margin:2px 0}' +
    '#lotesAg_pasta .obs{color:#555;font-size:12px}' +
    '#lotesAg_pasta .av{margin:6px 0;padding:6px 8px;background:#fdecea;color:#a40000;border-radius:4px}' +
    '#lotesAg_pasta .bt{display:flex;gap:8px;margin-top:8px}' +
    '#lotesAg_pasta button{padding:6px 12px;border-radius:4px;border:1px solid #0b5cad;cursor:pointer;background:#fff;color:#0b5cad}' +
    '#lotesAg_pastaSim{background:#0b5cad!important;color:#fff!important}' +
    '#lotesAg_right{flex:1;display:flex;flex-direction:column}' +
    '#lotesAg_right div{padding:6px 10px;color:#666;font-size:12px;border-bottom:1px solid #eee}' +
    '#lotesAg_frame{flex:1;border:0;width:100%}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);

  var ov = document.createElement('div'); ov.id = 'lotesAg_overlay';
  ov.innerHTML =
    '<div id="lotesAg_box"><div id="lotesAg_left">' +
    '<div id="lotesAg_head"><b>Baixar lotes agendados</b><button id="lotesAg_fechar">Fechar</button></div>' +
    '<div id="lotesAg_filtros">' +
    '<div class="lotesAg_chips"><span>Data:</span><span id="lotesAg_datas"></span></div>' +
    '<div class="lotesAg_chips"><span>Sigla:</span><span id="lotesAg_siglas"></span></div>' +
    '</div>' +
    '<div id="lotesAg_lista">Carregando a lista de lotes do SIAFE...</div>' +
    '<div id="lotesAg_foot"><button id="lotesAg_todos">Marcar todos visíveis</button><button id="lotesAg_nenhum">Desmarcar todos</button>' +
    '<span style="flex:1"></span><button id="lotesAg_trocar" title="Escolher outra pasta para salvar">Trocar pasta</button><button id="lotesAg_baixar" disabled>Baixar</button></div>' +
    '<div id="lotesAg_log"></div>' +
    '</div><div id="lotesAg_right"><div>SIAFE trabalhando aqui (não precisa mexer)</div><iframe id="lotesAg_frame"></iframe></div></div>';
  document.body.appendChild(ov);
  var $ = function (id) { return document.getElementById(id); };
  var frame = $('lotesAg_frame');
  var rodando = false;

  function log(msg) { var l = $('lotesAg_log'); l.textContent += msg + '\n'; l.scrollTop = l.scrollHeight; }
  $('lotesAg_fechar').onclick = function () {
    if (rodando && !confirm('Ainda está baixando. Fechar mesmo assim?')) return;
    ov.remove(); st.remove();
  };

  /* ---------- controle do SIAFE dentro do quadro ---------- */
  var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
  function W() { return frame.contentWindow; }
  function D() { return frame.contentDocument; }
  function P() { return W().AdfPage.PAGE; }

  async function esperarServidor() {
    await sleep(400);
    for (var i = 0; i < 120; i++) {
      try { if (P().isSynchronizedWithServer()) return; } catch (e) {}
      await sleep(500);
    }
    throw new Error('o SIAFE demorou demais para responder');
  }
  async function esperar(cond, oque, seg) {
    for (var i = 0; i < (seg || 60) * 2; i++) {
      try { if (cond()) return; } catch (e) {}
      await sleep(500);
    }
    throw new Error('não apareceu: ' + oque);
  }
  function carregou() {
    return new Promise(function (r) { frame.addEventListener('load', r, { once: true }); });
  }
  async function clicar(id) {
    if (BLOQUEADOS.test(id)) throw new Error('botão proibido: ' + id);
    var c = P().findComponentByAbsoluteId(id);
    if (!c) throw new Error('não achei o botão ' + id);
    W().AdfActionEvent.queue(c, c.getPartialSubmit());
    await esperarServidor();
  }
  async function clicarENavegar(id) {
    var nav = carregou();
    await clicar(id).catch(function () {});
    await Promise.race([nav, sleep(60000)]);
    await esperar(function () { return W().AdfPage && P(); }, 'página carregada');
    await sleep(800);
    await esperarServidor();
  }

  async function abrirExecucaoDePD() {
    var nav = carregou();
    frame.src = URL_INICIO;
    await nav;
    await sleep(800);
    if (!D().getElementById(ID.lupa)) {
      var link = Array.prototype.find.call(D().querySelectorAll('a'), function (a) { return a.innerText.trim() === 'Execução de PD'; });
      if (!link) throw new Error('não achei o menu Execução de PD (o login caiu?)');
      var nav2 = carregou();
      link.click();
      await Promise.race([nav2, sleep(30000)]);
      await esperar(function () { return D().getElementById(ID.lupa); }, 'tela Execução de PD');
    }
    await esperarServidor();
    var sel = D().getElementById(ID.tipoFiltro + '::content');
    if (sel && sel.value !== '1') {
      sel.value = '1';
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      await esperarServidor();
      await sleep(800);
      if (D().getElementById(ID.tipoFiltro + '::content').value !== '1') throw new Error('não consegui colocar o Tipo de Filtro em Agendamento');
    }
  }

  async function abrirListaDeLotes() {
    await clicar(ID.lupa);
    await esperar(function () { return D().getElementById(ID.tabelaLotes + '::db'); }, 'lista de lotes');
    await sleep(500);
    var vistos = new Map();
    var db = D().getElementById(ID.tabelaLotes + '::db');
    for (var i = 0; i < 40; i++) {
      var antes = vistos.size;
      Array.prototype.forEach.call(db.querySelectorAll('tr[_afrrk]'), function (tr) {
        var c = tr.cells;
        vistos.set(tr.getAttribute('_afrrk'), {
          chave: tr.getAttribute('_afrrk'),
          responsavel: c[0].innerText.trim(),
          nome: c[1].innerText.trim().replace(/\s+/g, ' '),
          data: c[2].innerText.trim(),
          status: c[3].innerText.trim(),
          valor: c[4].innerText.trim()
        });
      });
      db.scrollTop = db.scrollHeight;
      await sleep(900);
      await esperarServidor();
      if (vistos.size === antes && i > 1) break;
    }
    return Array.from(vistos.values());
  }

  async function fecharListaDeLotes() { await clicar(ID.cancelarLote).catch(function () {}); }

  async function escolherLote(lote) {
    var lista = await abrirListaDeLotes();
    var achado = lista.find(function (l) { return l.nome === lote.nome && l.data === lote.data; });
    if (!achado) { await fecharListaDeLotes(); throw new Error('o lote não está mais na lista do SIAFE'); }
    var keys = {}; keys[achado.chave] = true;
    P().findComponentByAbsoluteId(ID.tabelaLotes).setSelectedRowKeys(keys, false);
    await sleep(700);
    await clicar(ID.okLote);
    await sleep(500);
    var escolhido = (D().getElementById(ID.loteInput) || {}).value || '';
    if (escolhido.replace(/\s+/g, ' ').trim() !== lote.nome) throw new Error('o SIAFE ficou com outro lote selecionado (' + escolhido + ')');
  }

  async function baixarUm(lote) {
    await escolherLote(lote);
    await clicar(ID.pesquisar);
    await esperar(function () {
      return D().querySelectorAll('[id="' + ID.tabelaPDs + '::db"] tr[_afrrk]').length > 0;
    }, 'PDs do lote', 60);
    var qtd = D().querySelectorAll('[id="' + ID.tabelaPDs + '::db"] tr[_afrrk]').length;
    await clicar(ID.marcarTodas);
    await clicar(ID.imprimir);
    await esperar(function () { return (D().getElementById(ID.confirmarImpressao) || {}).offsetParent; }, 'janela Imprimir');
    await clicarENavegar(ID.confirmarImpressao);
    await esperar(function () { return D().getElementById(ID.sairRelatorio); }, 'tela do relatório');
    var dados = await lerRelatorio();
    if (!dados.linhas.length) throw new Error('o relatório veio vazio');
    var bytes = gerarPlanilhaSiafe(dados);
    await salvar(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), nomeArquivo(lote.nome) + '.xlsx');
    await clicarENavegar(ID.sairRelatorio);
    await esperar(function () { return D().getElementById(ID.lupa); }, 'volta para Execução de PD');
    return qtd;
  }

  /* Le o relatorio que o SIAFE acabou de gerar: dados pelo XML, titulos e nomes das colunas pelo TXT */
  async function lerRelatorio() {
    var rx = await fetch(URL_EXPORT + 'xml', { credentials: 'include' });
    if (!rx.ok) throw new Error('o SIAFE não entregou o relatório (erro ' + rx.status + ')');
    var xml = new DOMParser().parseFromString(await rx.text(), 'application/xml');
    var rows = Array.prototype.slice.call(xml.getElementsByTagName('row'));
    var res = { cabecalho: [], linhas: [], total: '', governo: '', titulo: '', encerrado: '', impresso: '' };
    if (!rows.length) return res;
    var tags = Array.prototype.map.call(rows[0].children, function (e) { return e.tagName; });
    res.cabecalho = tags.map(function (t) { return t.replace(/_/g, ' ').replace(/^./, function (c) { return c.toUpperCase(); }); });
    try {
      var rt = await fetch(URL_EXPORT + 'txt', { credentials: 'include' });
      var txt = new TextDecoder('iso-8859-1').decode(await rt.arrayBuffer());
      var ls = txt.split(/\r?\n/).map(function (l) { return l.trim(); });
      var iCab = ls.findIndex(function (l) { return l.split(/\s{3,}/).length === tags.length; });
      if (iCab >= 0) {
        res.cabecalho = ls[iCab].split(/\s{3,}/);
        var antes = ls.slice(0, iCab).filter(Boolean);
        res.governo = antes[0] || ''; res.titulo = antes[1] || ''; res.encerrado = antes[2] || '';
      }
      var imp = ls.find(function (l) { return /^Impresso por /.test(l); });
      if (imp) res.impresso = imp.split(/\s{3,}/)[0];
    } catch (e) {}
    if (!res.impresso) { var m = /Impresso por [^\n]*?\d{2}:\d{2}\./.exec(D().body.innerText); if (m) res.impresso = m[0]; }
    rows.forEach(function (r) {
      var l = tags.map(function (t) {
        var e = r.getElementsByTagName(t)[0]; var v = e ? e.textContent.trim() : '';
        return /^-?\d{1,3}(\.\d{3})*,\d{2}$/.test(v) ? Number(v.replace(/\./g, '').replace(',', '.')) : v;
      });
      if (l.every(function (v) { return v === ''; })) return;
      if (typeof l[0] === 'string' && /^Total/i.test(l[0]) && l.every(function (v) { return v === l[0]; })) { res.total = l[0]; return; }
      res.linhas.push(l);
    });
    return res;
  }

  function nomeArquivo(n) { return n.replace(/[\\\/:*?"<>|]/g, '-').replace(/\s+$/, '').replace(/\.+$/, ''); }
  /* Pasta onde salvar (Downloads). Com ela escolhida, o arquivo com o mesmo nome e SUBSTITUIDO
     (nada de "(1)", "(2)"). A escolha fica guardada neste navegador para as proximas vezes. */
  var pastaDestino = null;
  function bancoPasta(modo, valor) {
    return new Promise(function (ok) {
      try {
        var req = indexedDB.open('lotesAgendados', 1);
        req.onupgradeneeded = function () { req.result.createObjectStore('cfg'); };
        req.onerror = function () { ok(null); };
        req.onsuccess = function () {
          var tx = req.result.transaction('cfg', modo === 'ler' ? 'readonly' : 'readwrite'), st = tx.objectStore('cfg');
          var op = modo === 'ler' ? st.get('pasta') : st.put(valor, 'pasta');
          op.onsuccess = function () { ok(op.result || null); }; op.onerror = function () { ok(null); };
        };
      } catch (e) { ok(null); }
    });
  }
  /* O Chrome NAO deixa escolher pastas "do sistema": a propria Downloads (em alguns computadores),
     Area de Trabalho, Documentos, a pasta do usuario, C:\ etc. Ele mostra "Nao e possivel abrir
     esta pasta... contem arquivos do sistema". Por isso pedimos uma SUBPASTA, ex.: Downloads\Lotes SIAFE. */
  function perguntarPasta(aviso) {
    return new Promise(function (ok) {
      var box = document.createElement('div'); box.id = 'lotesAg_pasta';
      box.innerHTML =
        '<b>Onde salvar os lotes?</b>' + (aviso ? '<div class="av">' + aviso + '</div>' : '') +
        '<ol><li>Clique em <b>Escolher pasta</b>.</li>' +
        '<li>Na janela, entre em <b>Downloads</b> e clique em <b>Nova pasta</b>. Dê o nome <b>Lotes SIAFE</b>.</li>' +
        '<li>Entre na pasta <b>Lotes SIAFE</b>, clique em <b>Selecionar pasta</b> e depois em <b>Editar arquivos</b>.</li></ol>' +
        '<div class="obs">Não escolha a própria Downloads, a Área de Trabalho, Documentos nem o disco C:. O Chrome e o Edge bloqueiam essas pastas ' +
        '("contém arquivos do sistema"). Se aparecer esse aviso, clique em <b>Escolher uma pasta diferente</b> e escolha a subpasta.</div>' +
        '<div class="bt"><button id="lotesAg_pastaSim">Escolher pasta</button><button id="lotesAg_pastaNao">Baixar sem escolher pasta</button></div>';
      $('lotesAg_foot').before(box);
      function fim(h) { box.remove(); ok(h); }
      $('lotesAg_pastaNao').onclick = function () {
        log('Sem pasta escolhida: os arquivos vão para Downloads do jeito normal. Se já existir um com o mesmo nome, o navegador cria "(1)" (o "Enviar lotes" corrige o nome no SharePoint).');
        fim(null);
      };
      $('lotesAg_pastaSim').onclick = async function () {
        try {
          var h = await window.showDirectoryPicker({ id: 'lotesAgendados', mode: 'readwrite', startIn: 'downloads' });
          if ((await h.queryPermission({ mode: 'readwrite' })) !== 'granted' &&
              (await h.requestPermission({ mode: 'readwrite' })) !== 'granted') throw new Error('sem permissão');
          await bancoPasta('gravar', h);
          fim(h);
        } catch (e) {
          var msg = e && e.name === 'AbortError'
            ? 'Nenhuma pasta foi escolhida (ou o navegador bloqueou a pasta). Siga os passos abaixo e escolha a subpasta <b>Lotes SIAFE</b>.'
            : 'O navegador não liberou essa pasta (' + (e && e.message) + '). Escolha uma subpasta, como <b>Downloads\\Lotes SIAFE</b>.';
          box.querySelector('.av') ? box.querySelector('.av').innerHTML = msg
            : box.querySelector('b').insertAdjacentHTML('afterend', '<div class="av">' + msg + '</div>');
        }
      };
    });
  }
  async function obterPasta(trocar) {
    if (!window.showDirectoryPicker) return null;               /* navegador sem suporte: baixa do jeito normal */
    if (!trocar) {
      try {
        var h = await bancoPasta('ler');
        if (h && (await h.queryPermission({ mode: 'readwrite' })) === 'granted') return h;
        if (h && (await h.requestPermission({ mode: 'readwrite' })) === 'granted') return h;
      } catch (e) {}
    }
    return perguntarPasta();
  }
  async function salvar(blob, nome) {
    if (pastaDestino) {
      try {
        var fh = await pastaDestino.getFileHandle(nome, { create: true });
        var w = await fh.createWritable(); await w.write(blob); await w.close();
        return;
      } catch (e) { log('   (não consegui gravar direto na pasta: ' + e.message + '; baixando do jeito normal)'); }
    }
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = nome;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  }

  /* ---------- lista com caixinhas ---------- */
  var lotes = [], marcados = new Set(), filtroSigla = new Set(), filtroData = new Set();
  function sigla(n) { var m = /^@\d{8}\s*-\s*\d+\s*-\s*([A-Za-zÀ-ú]+)/.exec(n); return m ? m[1].toUpperCase() : '?'; }
  function chave(l) { return l.data + '|' + l.nome; }
  function visiveis() {
    return lotes.filter(function (l) {
      return (!filtroSigla.size || filtroSigla.has(l.sigla)) && (!filtroData.size || filtroData.has(l.data));
    });
  }
  function chips(cont, valores, filtro) {
    cont.innerHTML = '';
    valores.forEach(function (v) {
      var b = document.createElement('span'); b.className = 'lotesAg_chip' + (filtro.has(v) ? ' on' : ''); b.textContent = v;
      b.onclick = function () {
        var liga = !filtro.has(v);
        liga ? filtro.add(v) : filtro.delete(v);
        if (filtro === filtroSigla) {
          lotes.forEach(function (l) {
            if (l.sigla === v && (!filtroData.size || filtroData.has(l.data))) { liga ? marcados.add(chave(l)) : marcados.delete(chave(l)); }
          });
        }
        desenhar();
      };
      cont.appendChild(b);
    });
  }
  function desenhar() {
    var datas = Array.from(new Set(lotes.map(function (l) { return l.data; })));
    var siglas = Array.from(new Set(lotes.map(function (l) { return l.sigla; }))).sort();
    chips($('lotesAg_datas'), datas, filtroData);
    chips($('lotesAg_siglas'), siglas, filtroSigla);
    var lista = $('lotesAg_lista'); lista.innerHTML = '';
    var vis = visiveis();
    if (!vis.length) lista.textContent = 'Nenhum lote com esse filtro.';
    vis.forEach(function (l) {
      var lab = document.createElement('label');
      var cb = document.createElement('input'); cb.type = 'checkbox'; cb.checked = marcados.has(chave(l)); cb.disabled = rodando;
      cb.onchange = function () { cb.checked ? marcados.add(chave(l)) : marcados.delete(chave(l)); contar(); };
      var t = document.createElement('span'); t.style.flex = '1'; t.textContent = l.nome;
      var d = document.createElement('span'); d.className = 'd'; d.textContent = l.data + ' · R$ ' + l.valor;
      lab.appendChild(cb); lab.appendChild(t); lab.appendChild(d); lista.appendChild(lab);
    });
    contar();
  }
  function contar() {
    var n = lotes.filter(function (l) { return marcados.has(chave(l)); }).length;
    var b = $('lotesAg_baixar'); b.textContent = 'Baixar ' + n + (n === 1 ? ' lote' : ' lotes'); b.disabled = !n || rodando;
  }
  $('lotesAg_trocar').onclick = async function () {
    if (rodando || $('lotesAg_pasta') || !window.showDirectoryPicker) return;
    var h = await obterPasta(true);
    if (h) log('Pasta escolhida: ' + h.name + '. Os próximos lotes serão salvos nela.');
  };
  $('lotesAg_todos').onclick = function () { visiveis().forEach(function (l) { marcados.add(chave(l)); }); desenhar(); };
  $('lotesAg_nenhum').onclick = function () { marcados.clear(); filtroSigla.clear(); desenhar(); };

  $('lotesAg_baixar').onclick = async function () {
    var fila = lotes.filter(function (l) { return marcados.has(chave(l)); });
    if (!fila.length || $('lotesAg_pasta')) return;
    $('lotesAg_baixar').disabled = true;
    pastaDestino = await obterPasta();
    if (pastaDestino) log('Salvando em: ' + pastaDestino.name + ' (arquivos com o mesmo nome são substituídos)');
    rodando = true; desenhar();
    var ok = 0, erros = [];
    for (var i = 0; i < fila.length; i++) {
      var l = fila[i];
      log('(' + (i + 1) + '/' + fila.length + ') ' + l.nome + ' ...');
      try {
        var q = await baixarUm(l);
        ok++; log('   baixado (' + q + ' PD' + (q === 1 ? '' : 's') + ')');
      } catch (e) {
        erros.push(l.nome); log('   ERRO: ' + e.message);
        try { await abrirExecucaoDePD(); } catch (e2) { log('   não consegui voltar para a tela Execução de PD: ' + e2.message); break; }
      }
    }
    rodando = false; desenhar();
    log('\nPronto: ' + ok + ' baixado(s)' + (erros.length ? ', ' + erros.length + ' com erro.' : '.') +
      '\nOs arquivos .xlsx estão ' + (pastaDestino ? 'na pasta ' + pastaDestino.name : 'em Downloads') + ', prontos para o botão "Enviar lotes" no SharePoint.' +
      '\nSe o navegador perguntar se pode baixar vários arquivos, clique em Permitir.');
  };

  (async function iniciar() {
    try {
      await abrirExecucaoDePD();
      var lista = await abrirListaDeLotes();
      await fecharListaDeLotes();
      lotes = lista.filter(function (l) { return /^@/.test(l.nome); }).map(function (l) { l.sigla = sigla(l.nome); return l; });
      if (!lotes.length) { $('lotesAg_lista').textContent = 'Nenhum lote agendado encontrado.'; return; }
      log(lotes.length + ' lotes encontrados. Marque os que quer baixar.');
      desenhar();
    } catch (e) {
      $('lotesAg_lista').textContent = 'Não consegui abrir a lista de lotes: ' + e.message;
    }
  })();
})();

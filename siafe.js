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

/* Gerador de .xlsx minimo (sem bibliotecas de fora).
   gerarXlsx(cabecalho, linhas, opcoes) -> Uint8Array
   cabecalho: ['Tipo de PD', ...]   linhas: [[...], ...]  (numero vira celula numerica)
   opcoes: { aba: 'Lote', formatoNumero: '#,##0.00', larguras: [..] } */
function gerarXlsx(cabecalho, linhas, opcoes) {
  opcoes = opcoes || {};
  var enc = new TextEncoder();
  function esc(s) {
    return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; })
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  }
  function col(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function celula(v, r, c, estilo) {
    var ref = col(c) + r;
    if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '" s="' + (estilo || 2) + '"><v>' + v + '</v></c>';
    if (v === null || v === undefined || v === '') return '';
    return '<c r="' + ref + '" t="inlineStr" s="' + (estilo || 0) + '"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
  }
  var todas = [cabecalho].concat(linhas);
  var larguras = cabecalho.map(function (_, c) {
    var m = 8; todas.forEach(function (l) { var v = l[c]; var n = typeof v === 'number' ? 14 : String(v == null ? '' : v).length; if (n > m) m = n; });
    return Math.min(m + 2, 60);
  });
  var ultima = col(cabecalho.length - 1) + (linhas.length + 1);
  var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<dimension ref="A1:' + ultima + '"/>' +
    '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
    '<cols>' + larguras.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols>' +
    '<sheetData>' +
    '<row r="1">' + cabecalho.map(function (h, c) { return celula(String(h), 1, c, 1); }).join('') + '</row>' +
    linhas.map(function (l, i) { return '<row r="' + (i + 2) + '">' + l.map(function (v, c) { return celula(v, i + 2, c); }).join('') + '</row>'; }).join('') +
    '</sheetData><autoFilter ref="A1:' + ultima + '"/></worksheet>';
  var aba = esc((opcoes.aba || 'Planilha1').replace(/[\\\/?*\[\]:]/g, ' ').slice(0, 31));
  var arquivos = [
    ['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
    ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + aba + '" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">\'' + aba.replace(/'/g, "''") + '\'!$A$1:$' + col(cabecalho.length - 1) + '$' + (linhas.length + 1) + '</definedName></definedNames></workbook>'],
    ['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
    ['xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="' + esc(opcoes.formatoNumero || '#,##0.00') + '"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B5CAD"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
    ['xl/worksheets/sheet1.xml', sheet]
  ];
  return zipar(arquivos.map(function (a) { return { nome: a[0], dados: enc.encode(a[1]) }; }));

  function zipar(lista) {
    var tab = zipar.tab || (zipar.tab = (function () { var t = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })());
    function crc(d) { var c = 0xFFFFFFFF; for (var i = 0; i < d.length; i++) c = tab[(c ^ d[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
    var partes = [], central = [], pos = 0;
    lista.forEach(function (f) {
      var nome = enc.encode(f.nome), c = crc(f.dados), n = f.dados.length;
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0, true); h.setUint16(8, 0, true);
      h.setUint16(10, 0, true); h.setUint16(12, 0x21, true); h.setUint32(14, c, true); h.setUint32(18, n, true); h.setUint32(22, n, true);
      h.setUint16(26, nome.length, true); h.setUint16(28, 0, true);
      var ce = new DataView(new ArrayBuffer(46));
      ce.setUint32(0, 0x02014b50, true); ce.setUint16(4, 20, true); ce.setUint16(6, 20, true); ce.setUint16(8, 0, true); ce.setUint16(10, 0, true);
      ce.setUint16(12, 0, true); ce.setUint16(14, 0x21, true); ce.setUint32(16, c, true); ce.setUint32(20, n, true); ce.setUint32(24, n, true);
      ce.setUint16(28, nome.length, true); ce.setUint32(42, pos, true);
      partes.push(new Uint8Array(h.buffer), nome, f.dados);
      central.push(new Uint8Array(ce.buffer), nome);
      pos += 30 + nome.length + n;
    });
    var tamCentral = central.reduce(function (s, p) { return s + p.length; }, 0);
    var fim = new DataView(new ArrayBuffer(22));
    fim.setUint32(0, 0x06054b50, true); fim.setUint16(8, lista.length, true); fim.setUint16(10, lista.length, true);
    fim.setUint32(12, tamCentral, true); fim.setUint32(16, pos, true);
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
    '<span style="flex:1"></span><button id="lotesAg_baixar" disabled>Baixar</button></div>' +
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
    var bytes = gerarXlsx(dados.cabecalho, dados.linhas, { aba: lote.nome });
    salvar(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), nomeArquivo(lote.nome) + '.xlsx');
    await clicarENavegar(ID.sairRelatorio);
    await esperar(function () { return D().getElementById(ID.lupa); }, 'volta para Execução de PD');
    return qtd;
  }

  /* Le o relatorio que o SIAFE acabou de gerar: dados pelo XML, nomes das colunas pelo TXT */
  async function lerRelatorio() {
    var rx = await fetch(URL_EXPORT + 'xml', { credentials: 'include' });
    if (!rx.ok) throw new Error('o SIAFE não entregou o relatório (erro ' + rx.status + ')');
    var xml = new DOMParser().parseFromString(await rx.text(), 'application/xml');
    var rows = Array.prototype.slice.call(xml.getElementsByTagName('row'));
    if (!rows.length) return { cabecalho: [], linhas: [] };
    var tags = Array.prototype.map.call(rows[0].children, function (e) { return e.tagName; });
    var cabecalho = tags.map(function (t) { return t.replace(/_/g, ' ').replace(/^./, function (c) { return c.toUpperCase(); }); });
    try {
      var rt = await fetch(URL_EXPORT + 'txt', { credentials: 'include' });
      var txt = new TextDecoder('iso-8859-1').decode(await rt.arrayBuffer());
      var nomes = txt.split(/\r?\n/).map(function (l) { return l.trim().split(/\s{3,}/); })
        .find(function (p) { return p.length === tags.length; });
      if (nomes) cabecalho = nomes;
    } catch (e) {}
    var linhas = rows.map(function (r) {
      return tags.map(function (t) {
        var e = r.getElementsByTagName(t)[0]; var v = e ? e.textContent.trim() : '';
        return /^-?\d{1,3}(\.\d{3})*,\d{2}$/.test(v) ? Number(v.replace(/\./g, '').replace(',', '.')) : v;
      });
    });
    var num = function (s) { var m = /(-?\d{1,3}(?:\.\d{3})*,\d{2})/.exec(s); return m ? Number(m[1].replace(/\./g, '').replace(',', '.')) : ''; };
    var finais = [];
    linhas.forEach(function (l) {
      if (l.every(function (v) { return v === ''; })) return;                       // linha em branco do relatorio
      if (typeof l[0] === 'string' && /^Total/i.test(l[0]) && l.every(function (v) { return v === l[0]; })) {
        var t = l.map(function () { return ''; }); t[0] = 'Total'; t[t.length - 1] = num(l[0]);   // linha de total
        finais.push(t); return;
      }
      finais.push(l);
    });
    return { cabecalho: cabecalho, linhas: finais };
  }

  function nomeArquivo(n) { return n.replace(/[\\\/:*?"<>|]/g, '-').replace(/\s+$/, '').replace(/\.+$/, ''); }
  function salvar(blob, nome) {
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
  $('lotesAg_todos').onclick = function () { visiveis().forEach(function (l) { marcados.add(chave(l)); }); desenhar(); };
  $('lotesAg_nenhum').onclick = function () { marcados.clear(); filtroSigla.clear(); desenhar(); };

  $('lotesAg_baixar').onclick = async function () {
    var fila = lotes.filter(function (l) { return marcados.has(chave(l)); });
    if (!fila.length) return;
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
      '\nOs arquivos .xlsx estão em Downloads, prontos para o botão "Enviar lotes" no SharePoint.' +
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

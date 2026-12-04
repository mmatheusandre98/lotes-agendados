/* Lotes Agendados - botao do SharePoint
   Envia as planilhas dos lotes (.xlsx) para:
   Movimentacao Financeira / AAAA / MM AAAA / DD MM AAAA / Pagamento / Detalhamento / SIAFE - Agendamento
   A data vem do nome do lote: @AAAAMMDD - ...
   - Se a pasta do dia nao existir: so avisa (nao cria).
   - Se o arquivo ja existir: substitui sempre (o arquivo novo vira o original). */
(function () {
  var HOST = 'rioprevidenciarjgovbr.sharepoint.com';
  var SITE = '/sites/RPPag';
  var BASE = SITE + '/Shared Documents/Movimentação Financeira';
  var SUB = 'Pagamento/Detalhamento/SIAFE - Agendamento';
  if (location.hostname !== HOST) {
    alert('Abra o SharePoint RP Pag (' + HOST + '), com seu login, e clique no botão de novo.');
    return;
  }
  if (document.getElementById('lotesSp_overlay')) return;

  var css = '#lotesSp_overlay{position:fixed;inset:0;z-index:2147483000;background:rgba(0,0,0,.45);font:13px Segoe UI,Arial,sans-serif;color:#222;display:flex;align-items:center;justify-content:center}' +
    '#lotesSp_box{background:#fff;border-radius:8px;width:760px;max-width:95vw;max-height:90vh;display:flex;flex-direction:column;box-shadow:0 8px 30px rgba(0,0,0,.4);overflow:hidden}' +
    '#lotesSp_head{padding:12px 14px;background:#0b5cad;color:#fff;display:flex;align-items:center}' +
    '#lotesSp_head b{flex:1;font-size:15px}' +
    '#lotesSp_head button{background:#fff;color:#0b5cad;border:0;border-radius:4px;padding:4px 10px;cursor:pointer}' +
    '#lotesSp_body{padding:14px;overflow:auto;flex:1}' +
    '#lotesSp_drop{border:2px dashed #0b5cad;border-radius:8px;padding:22px;text-align:center;color:#0b5cad;cursor:pointer}' +
    '#lotesSp_drop.over{background:#e8f1fb}' +
    '#lotesSp_tab{width:100%;border-collapse:collapse;margin-top:12px}' +
    '#lotesSp_tab td{border-bottom:1px solid #eee;padding:6px 4px;vertical-align:top}' +
    '#lotesSp_tab td.s{white-space:nowrap}' +
    '.lotesSp_ok{color:#107c10}.lotesSp_av{color:#a4262c}.lotesSp_pu{color:#8a6d00}' +
    '#lotesSp_foot{padding:10px 14px;border-top:1px solid #eee;display:flex;gap:8px;justify-content:flex-end}' +
    '#lotesSp_foot button{padding:7px 14px;border-radius:4px;border:1px solid #0b5cad;background:#0b5cad;color:#fff;cursor:pointer}' +
    '#lotesSp_foot button:disabled{opacity:.5;cursor:default}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
  var ov = document.createElement('div'); ov.id = 'lotesSp_overlay';
  ov.innerHTML = '<div id="lotesSp_box"><div id="lotesSp_head"><b>Enviar lotes para o SharePoint</b><button id="lotesSp_fechar">Fechar</button></div>' +
    '<div id="lotesSp_body"><div id="lotesSp_drop">Clique aqui para escolher as planilhas dos lotes (.xlsx)<br>ou arraste os arquivos para cá</div>' +
    '<input type="file" id="lotesSp_file" multiple accept=".xlsx" style="display:none">' +
    '<table id="lotesSp_tab"></table></div>' +
    '<div id="lotesSp_foot"><button id="lotesSp_enviar" disabled>Enviar</button></div></div>';
  document.body.appendChild(ov);
  var $ = function (id) { return document.getElementById(id); };
  var arquivos = [], rodando = false;
  $('lotesSp_fechar').onclick = function () {
    if (rodando && !confirm('Ainda está enviando. Fechar mesmo assim?')) return;
    ov.remove(); st.remove();
  };
  $('lotesSp_drop').onclick = function () { $('lotesSp_file').click(); };
  $('lotesSp_file').onchange = function () { adicionar(this.files); this.value = ''; };
  ['dragover', 'dragenter'].forEach(function (ev) { $('lotesSp_drop').addEventListener(ev, function (e) { e.preventDefault(); this.classList.add('over'); }); });
  $('lotesSp_drop').addEventListener('dragleave', function () { this.classList.remove('over'); });
  $('lotesSp_drop').addEventListener('drop', function (e) { e.preventDefault(); this.classList.remove('over'); adicionar(e.dataTransfer.files); });

  function destino(nome) {
    var m = /^@(\d{4})(\d{2})(\d{2})/.exec(nome);
    if (!m) return null;
    var a = m[1], mes = m[2], d = m[3];
    return { pasta: BASE + '/' + a + '/' + mes + ' ' + a + '/' + d + ' ' + mes + ' ' + a + '/' + SUB, dia: d + ' ' + mes + ' ' + a };
  }
  /* Nome exato do lote: se o navegador salvou como "lote (1).xlsx" porque ja havia um em Downloads,
     tira o " (1)" para enviar com o nome certo e substituir o antigo no SharePoint. */
  function nomeLote(n) { return n.replace(/ \(\d+\)(\.xlsx)$/i, '$1'); }
  function adicionar(lista) {
    Array.prototype.forEach.call(lista, function (f) {
      var nome = nomeLote(f.name);
      var igual = arquivos.find(function (x) { return x.nome === nome && !x.feito; });
      if (igual) {                                   /* mesmo lote duas vezes: fica o mais novo */
        if (f.lastModified > igual.file.lastModified) igual.file = f;
        return;
      }
      var item = { file: f, nome: nome, dest: destino(nome), status: '', classe: '' };
      if (!/\.xlsx$/i.test(f.name)) { item.status = 'Não é .xlsx (use o arquivo baixado pelo botão Baixar lotes)'; item.classe = 'lotesSp_av'; item.pular = true; }
      else if (!item.dest) { item.status = 'Nome não começa com @AAAAMMDD, não sei a pasta do dia'; item.classe = 'lotesSp_av'; item.pular = true; }
      else item.status = 'Vai para a pasta do dia ' + item.dest.dia;
      arquivos.push(item);
    });
    desenhar();
  }
  function desenhar() {
    var t = $('lotesSp_tab'); t.innerHTML = '';
    arquivos.forEach(function (it) {
      var tr = t.insertRow();
      tr.insertCell().textContent = it.nome;
      var c = tr.insertCell(); c.className = 's ' + it.classe;
      if (it.link) { var a = document.createElement('a'); a.href = it.link; a.target = '_blank'; a.textContent = it.status; c.appendChild(a); }
      else c.textContent = it.status;
    });
    var n = arquivos.filter(function (x) { return !x.pular && !x.feito; }).length;
    $('lotesSp_enviar').textContent = 'Enviar ' + n + (n === 1 ? ' arquivo' : ' arquivos');
    $('lotesSp_enviar').disabled = !n || rodando;
  }

  /* ---------- API do SharePoint (usa o login que ja esta aberto) ---------- */
  function caminho(p) { return encodeURIComponent(p.replace(/'/g, "''")); }
  var digest = null;
  async function pegarDigest() {
    var r = await fetch(SITE + '/_api/contextinfo', { method: 'POST', headers: { Accept: 'application/json;odata=nometadata' }, credentials: 'include' });
    if (!r.ok) throw new Error('não consegui falar com o SharePoint (erro ' + r.status + ')');
    digest = (await r.json()).FormDigestValue;
  }
  async function existePasta(p) {
    var r = await fetch(SITE + "/_api/web/GetFolderByServerRelativePath(decodedurl='" + caminho(p) + "')?$select=Exists", { headers: { Accept: 'application/json;odata=nometadata' }, credentials: 'include' });
    if (r.status === 404) return false;
    if (!r.ok) throw new Error('erro ' + r.status + ' ao procurar a pasta');
    return !!(await r.json()).Exists;
  }
  async function existeArquivo(p) {
    var r = await fetch(SITE + "/_api/web/GetFileByServerRelativePath(decodedurl='" + caminho(p) + "')?$select=Exists", { headers: { Accept: 'application/json;odata=nometadata' }, credentials: 'include' });
    if (r.status === 404) return false;
    if (!r.ok) throw new Error('erro ' + r.status + ' ao procurar o arquivo');
    return !!(await r.json()).Exists;
  }
  async function enviar(pasta, file, nome) {
    var url = SITE + "/_api/web/GetFolderByServerRelativePath(decodedurl='" + caminho(pasta) + "')/Files/AddUsingPath(decodedurl='" + caminho(nome) + "',overwrite=true)";
    var r = await fetch(url, { method: 'POST', credentials: 'include', headers: { Accept: 'application/json;odata=nometadata', 'X-RequestDigest': digest }, body: await file.arrayBuffer() });
    if (!r.ok) throw new Error('erro ' + r.status + ' ao enviar');
  }

  $('lotesSp_enviar').onclick = async function () {
    rodando = true; desenhar();
    try { await pegarDigest(); } catch (e) { alert(e.message); rodando = false; desenhar(); return; }
    for (var i = 0; i < arquivos.length; i++) {
      var it = arquivos[i];
      if (it.pular || it.feito) continue;
      it.status = 'Verificando...'; it.classe = ''; desenhar();
      try {
        if (!(await existePasta(it.dest.pasta))) {
          var diaPasta = it.dest.pasta.slice(0, it.dest.pasta.length - SUB.length - 1);
          it.status = (await existePasta(diaPasta))
            ? 'A pasta do dia ' + it.dest.dia + ' existe, mas ainda não tem "' + SUB.replace(/\//g, ' › ') + '". Não enviei.'
            : 'A pasta do dia ' + it.dest.dia + ' não existe. Não enviei.';
          it.classe = 'lotesSp_av'; it.pular = true; desenhar(); continue;
        }
        var alvo = it.dest.pasta + '/' + it.nome;
        var substituiu = await existeArquivo(alvo);   /* sempre substitui: o arquivo novo vira o original */
        it.status = 'Enviando...'; desenhar();
        await enviar(it.dest.pasta, it.file, it.nome);
        it.feito = true; it.classe = 'lotesSp_ok'; it.status = (substituiu ? 'Substituído em ' : 'Enviado para ') + it.dest.dia;
        it.link = location.origin + SITE + '/Shared%20Documents/Forms/AllItems.aspx?id=' + encodeURIComponent(it.dest.pasta);
      } catch (e) {
        it.status = 'ERRO: ' + e.message; it.classe = 'lotesSp_av';
      }
      desenhar();
    }
    rodando = false; desenhar();
  };
})();

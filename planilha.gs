/**
 * Minha vida: guarda os dados do app nesta planilha, sozinho.
 * Cole em Extensões > Apps Script, rode "configurar" uma vez e implante como App da Web.
 * @OnlyCurrentDoc
 */
const ABA = "Minha vida", PARTES = 8, TAM = 45000, COLS = 3 + PARTES;

function configurar() {
  aba();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty("CHAVE")) p.setProperty("CHAVE", Utilities.getUuid().replace(/-/g, ""));
  Logger.log("Sua chave do Minha vida: " + p.getProperty("CHAVE"));
}

function aba() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    if (sh.getMaxColumns() < COLS) sh.insertColumnsAfter(sh.getMaxColumns(), COLS - sh.getMaxColumns());
    sh.getRange(1, 1, 1, 4).setValues([["item", "alterado", "recebido", "dados"]]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function doGet() { return saida({ ok: true, app: "minha-vida" }); }

function doPost(e) {
  let c = {};
  try { c = JSON.parse(e.postData.contents); } catch (err) { return saida({ ok: false, erro: "pedido" }); }
  const chave = PropertiesService.getScriptProperties().getProperty("CHAVE");
  if (!chave || c.chave !== chave) return saida({ ok: false, erro: "chave" });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba(), n = sh.getLastRow() - 1;
    const L = n > 0 ? sh.getRange(2, 1, n, COLS).getValues() : [];
    const onde = {};
    let maior = 0;
    L.forEach(function (r, i) { onde[r[0]] = i; maior = Math.max(maior, Number(r[2]) || 0); });
    const agora = Math.max(Date.now(), maior + 1), antes = L.length;
    (c.itens || []).forEach(function (x) {
      if (!x || typeof x.k !== "string" || !x.k || typeof x.t !== "number") return;
      const i = onde[x.k];
      if (i !== undefined && Number(L[i][1]) >= x.t) return;
      const s = JSON.stringify(x.v === undefined ? null : x.v), linha = [x.k, x.t, agora];
      if (s.length > PARTES * TAM) return;
      for (let j = 0; j < PARTES; j++) { const q = s.slice(j * TAM, (j + 1) * TAM); linha.push(q ? "~" + q : ""); }
      if (i === undefined) { onde[x.k] = L.length; L.push(linha); }
      else { L[i] = linha; if (i < antes) sh.getRange(i + 2, 1, 1, COLS).setValues([linha]); }
    });
    if (L.length > antes) {
      const falta = L.length + 1 - sh.getMaxRows();
      if (falta > 0) sh.insertRowsAfter(sh.getMaxRows(), falta);
      sh.getRange(antes + 2, 1, L.length - antes, COLS).setValues(L.slice(antes));
    }
    const desde = Number(c.desde) || 0;
    return saida({ ok: true, agora: agora, itens: L.filter(function (r) { return Number(r[2]) > desde; }).map(function (r) {
      return { k: r[0], t: Number(r[1]), v: JSON.parse(r.slice(3).map(function (q) { return String(q).slice(1); }).join("") || "null") };
    }) });
  } finally { lock.releaseLock(); }
}

function saida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

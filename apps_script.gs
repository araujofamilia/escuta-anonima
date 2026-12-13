/**
 * Escuta anônima · Apps Script (PUC-Campinas, Prof. Artur Araujo, a partir de 2027/1)
 *
 * Recebe do site https://araujofamilia.github.io/escuta-anonima/ as respostas
 * anônimas dos alunos e grava numa planilha só do professor.
 *
 * O que NÃO se guarda: nome, e-mail, login, hora, aparelho, endereço de rede.
 * O Apps Script não recebe o IP de quem envia, e este código não pede nada disso.
 * Do envio fica só o dia (sem a hora), e cada linha nova entra numa posição
 * sorteada da planilha, para a ordem das linhas não revelar a sequência dos envios.
 *
 * Como ligar (uma vez, na conta araujofamilia@gmail.com):
 * a. script.google.com > Novo projeto; cole este arquivo e salve.
 * b. Rode criarTudo e autorize; o log mostra o endereço da planilha criada.
 * c. Implantar > Nova implantação > App da Web. Executar como: eu.
 *    Quem pode acessar: qualquer pessoa. Copie o URL que termina em /exec
 *    e cole em appsScript, no config.js do site.
 * d. Rode ligarAviso: cria o aviso diário por e-mail (de madrugada, entre 3h e 4h).
 *
 * O aviso é diário, e não a cada resposta, de propósito: um e-mail na hora do
 * envio contaria a hora em que o aluno respondeu. Dia sem resposta nova não gera e-mail.
 */
var TITULO = "Escuta anônima";
var AVISO_PARA = "artur.araujo@campinas.sp.gov.br,artur.araujo@puc-campinas.edu.br";
var FUSO = "America/Sao_Paulo";
var CHAVE_PLANILHA = "PLANILHA_ID";
var MAX = 2000;

var TURMAS = {
  "hist-manha": "História do Jornalismo · segunda, manhã",
  "hist-noite": "História do Jornalismo · quarta, noite",
  "apuracao": "Apuração Jornalística",
  "assessoria": "Jornalismo e Assessoria de Imprensa",
  "estagio": "Estágio I",
  "midias": "Mídias, Narrativas e Imagética · T0101 e T0102",
  "midias-t0101": "Mídias, Narrativas e Imagética · turma T0101 (19h20)",
  "midias-t0102": "Mídias, Narrativas e Imagética · turma T0102 (21h05)"
};
var RITMO = ["devagar", "no ponto", "rápido demais"];
var CLAREZA = ["sim", "em parte", "não"];
var CABECALHO = ["Dia", "Turma", "Código da turma", "Ritmo das últimas aulas", "Entendeu o que era para fazer",
  "O que ajudou", "O que atrapalhou", "Sugestão ao professor", "Código do envio (aleatório)"];

/* ---------------- 1. criação da planilha ---------------- */
function criarTudo() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(CHAVE_PLANILHA);
  if (id) { Logger.log("Planilha já existe: https://docs.google.com/spreadsheets/d/" + id); return; }
  var ss = SpreadsheetApp.create("Escuta anônima · respostas dos alunos (2027)");
  var aba = ss.getSheets()[0];
  aba.setName("Respostas");
  aba.getRange(1, 1, 1, CABECALHO.length).setValues([CABECALHO]).setFontWeight("bold");
  aba.setFrozenRows(1);
  aba.getRange("A:I").setNumberFormat("@").setWrap(true).setVerticalAlignment("top");
  aba.setColumnWidths(6, 3, 320);
  props.setProperty(CHAVE_PLANILHA, ss.getId());
  Logger.log("Planilha criada: " + ss.getUrl());
}
function aba_() {
  var id = PropertiesService.getScriptProperties().getProperty(CHAVE_PLANILHA);
  if (!id) throw new Error("rode criarTudo primeiro");
  return SpreadsheetApp.openById(id).getSheets()[0];
}

/* ---------------- 2. recebimento ---------------- */
function texto_(s) {
  s = String(s == null ? "" : s).replace(/\r\n?/g, "\n").replace(/[ \t]+\n/g, "\n").trim();
  if (s.length > MAX) s = s.slice(0, MAX);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function jaRecebido_(aba, cod) {
  var n = aba.getLastRow(); if (n < 2) return false;
  return !!aba.getRange(2, 9, n - 1, 1).createTextFinder(cod).matchEntireCell(true).findNext();
}
function doPost(e) {
  var trava = LockService.getScriptLock();
  try { trava.waitLock(20000); } catch (err) { return saida_({ ok: false, erro: "ocupado" }, ""); }
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    var t = String(d.turma || "");
    if (!TURMAS[t]) return saida_({ ok: false, erro: "turma desconhecida" }, "");
    var cod = String(d.codigo || "");
    if (!/^[a-z0-9]{12,40}$/.test(cod)) return saida_({ ok: false, erro: "código inválido" }, "");
    var ritmo = RITMO.indexOf(d.ritmo) >= 0 ? d.ritmo : "";
    var clareza = CLAREZA.indexOf(d.clareza) >= 0 ? d.clareza : "";
    var ajudou = texto_(d.ajudou), atrapalhou = texto_(d.atrapalhou), sugestao = texto_(d.sugestao);
    if (!ritmo && !clareza && !ajudou && !atrapalhou && !sugestao) return saida_({ ok: false, erro: "resposta vazia" }, "");
    var aba = aba_();
    if (jaRecebido_(aba, cod)) return saida_({ ok: true, repetido: true }, "");
    var dia = Utilities.formatDate(new Date(), FUSO, "yyyy-MM-dd");
    var linha = [dia, TURMAS[t], t, ritmo, clareza, ajudou, atrapalhou, sugestao, cod];
    var n = aba.getLastRow();
    var pos = 2 + Math.floor(Math.random() * Math.max(1, n));
    if (pos > n) { pos = n + 1; } else { aba.insertRowBefore(pos); }
    aba.getRange(pos, 1, 1, linha.length).setNumberFormat("@").setValues([linha]);
    return saida_({ ok: true }, "");
  } catch (err) {
    return saida_({ ok: false, erro: String(err) }, "");
  } finally {
    trava.releaseLock();
  }
}

/* ---------------- 4. aviso diário por e-mail ---------------- */
function ligarAviso() {
  ScriptApp.getProjectTriggers().forEach(function (g) {
    if (g.getHandlerFunction() === "avisoDiario") ScriptApp.deleteTrigger(g);
  });
  ScriptApp.newTrigger("avisoDiario").timeBased().everyDays(1).atHour(3).inTimezone(FUSO).create();
  var aba = aba_();
  aba.getRange(1, 10).setValue("Aviso enviado em").setFontWeight("bold");
  Logger.log("Aviso diário ligado para " + AVISO_PARA);
}
function h_(t) {
  return String(t == null ? "" : t).replace(/^'/, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\n/g, "<br>");
}
function avisoDiario() {
  var trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try { avisoDiario_(); } finally { trava.releaseLock(); }
}
function avisoDiario_() {
  var aba = aba_();
  var n = aba.getLastRow();
  if (n < 2) return;
  var dados = aba.getRange(2, 1, n - 1, 10).getValues();
  var novas = [];
  for (var i = 0; i < dados.length; i++) if (!dados[i][9]) novas.push(i);
  if (!novas.length) return;
  var porTurma = {};
  novas.forEach(function (i) { var t = dados[i][1]; (porTurma[t] = porTurma[t] || []).push(dados[i]); });
  var hoje = Utilities.formatDate(new Date(), FUSO, "dd/MM/yyyy");
  var url = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(CHAVE_PLANILHA)).getUrl();
  var html = '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;color:#1d1b18">' +
    "<p><b>" + novas.length + " resposta(s) nova(s)</b> na Escuta anônima desde o último aviso. " +
    "As respostas aparecem agrupadas por disciplina, sem data, sem hora e fora da ordem de chegada.</p>";
  Object.keys(porTurma).sort().forEach(function (t) {
    html += '<h3 style="margin:22px 0 6px;color:#1f3a6e">' + h_(t) + " (" + porTurma[t].length + ")</h3>";
    porTurma[t].forEach(function (r) {
      html += '<div style="border-left:4px solid #c9922e;padding:6px 12px;margin:10px 0;background:#fffdf7">' +
        "<p style=\"margin:0 0 4px\">Ritmo: <b>" + (h_(r[3]) || "sem resposta") + "</b> · Entendeu o que era para fazer: <b>" + (h_(r[4]) || "sem resposta") + "</b></p>" +
        (r[5] ? "<p style=\"margin:4px 0\"><b>Ajudou:</b> " + h_(r[5]) + "</p>" : "") +
        (r[6] ? "<p style=\"margin:4px 0\"><b>Atrapalhou:</b> " + h_(r[6]) + "</p>" : "") +
        (r[7] ? "<p style=\"margin:4px 0\"><b>Sugestão:</b> " + h_(r[7]) + "</p>" : "") +
        "</div>";
    });
  });
  html += '<p style="margin-top:22px"><a href="' + url + '">Planilha com todas as respostas</a></p></div>';
  MailApp.sendEmail({ to: AVISO_PARA, subject: TITULO + " · " + novas.length + " resposta(s) nova(s) · " + hoje, htmlBody: html, name: TITULO });
  novas.forEach(function (i) { aba.getRange(i + 2, 10).setNumberFormat("@").setValue(hoje); });
}

/* ---------------- 3. confirmação para o site ---------------- */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var dados;
  if (p.conferir) {
    var rec = false;
    try { rec = jaRecebido_(aba_(), String(p.conferir)); } catch (err) { rec = false; }
    dados = { ok: true, recebido: rec };
  } else {
    dados = { ok: true, servico: TITULO };
  }
  return saida_(dados, String(p.callback || ""));
}
function saida_(dados, cb) {
  var json = JSON.stringify(dados);
  if (/^[A-Za-z_$][\w$]*$/.test(cb)) {
    return ContentService.createTextOutput(cb + "(" + json + ");").setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

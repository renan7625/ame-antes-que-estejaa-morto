/**
 * CAPTURA DE LEADS DO MANIFESTO
 * A cada cadastro no site: (1) salva nome e e-mail nesta planilha e (2) envia o PDF por e-mail.
 *
 * PASSO A PASSO (uns 5 minutos)
 * 1. Crie uma planilha no Google Sheets (ex.: "Leads do Manifesto").
 * 2. Menu Extensões > Apps Script. Apague o que estiver lá e cole este arquivo inteiro.
 * 3. Preencha PDF_DRIVE_ID abaixo. Suba o PDF no Google Drive, clique em Compartilhar > Copiar link;
 *    o ID é o trecho entre /d/ e /view. Alternativa: deixe vazio e preencha PDF_URL com o endereço do PDF no site.
 * 4. Clique em Implantar > Nova implantação > tipo "App da Web".
 *    Executar como: Eu  |  Quem pode acessar: Qualquer pessoa  >  Implantar.
 *    Autorize quando o Google pedir (se aparecer "app não verificado": Avançado > Acessar).
 * 5. Copie o URL do app da web (termina em /exec) e cole em CONFIG.formEndpoint no index.html.
 * 6. Teste cadastrando o seu próprio e-mail.
 *    Se mudar este código depois: Implantar > Gerenciar implantações > editar > Nova versão.
 *
 * LIMITES: conta Gmail comum envia até 100 e-mails por dia (Google Workspace: 1.500). Se passar disso,
 * o lead continua salvo na planilha com "ERRO" na coluna "PDF enviado", e você reenvia depois.
 * Para volume maior (anúncios), migre para Brevo ou MailerLite.
 */
const AJUSTES = {
  PDF_DRIVE_ID: "",   // ID do PDF no Google Drive (recomendado)
  PDF_URL: "",        // ou o endereço público do PDF, ex.: https://amanhaestejamorto.com.br/manifesto-contra-o-azar.pdf
  ASSUNTO: "Seu Manifesto Contra o Azar",
  NOME_REMETENTE: "Renan Ruan Vilas Boas"
};

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return resposta("ok"); // campo-armadilha: robô
  const nome = (p.nome || "").trim().slice(0, 80);
  const email = (p.email || "").trim().toLowerCase().slice(0, 120);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return resposta("email-invalido");

  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let linha;
  try {
    if (aba.getLastRow() === 0) aba.appendRow(["Data", "Nome", "E-mail", "Página", "PDF enviado"]);
    aba.appendRow([new Date(), seguro(nome), seguro(email), seguro(p.pagina || ""), "enviando"]);
    linha = aba.getLastRow();
  } finally {
    lock.releaseLock();
  }

  let status = "sim";
  try { enviarPdf(nome, email); } catch (err) { status = "ERRO: " + err.message; }
  aba.getRange(linha, 5).setValue(status);
  return resposta(status === "sim" ? "ok" : "erro-envio");
}

function enviarPdf(nome, email) {
  const pdf = AJUSTES.PDF_DRIVE_ID
    ? DriveApp.getFileById(AJUSTES.PDF_DRIVE_ID).getBlob()
    : UrlFetchApp.fetch(AJUSTES.PDF_URL).getBlob();
  pdf.setName("Manifesto-Contra-o-Azar.pdf");
  const primeiro = (nome.split(/\s+/)[0] || "").trim();
  MailApp.sendEmail({
    to: email,
    name: AJUSTES.NOME_REMETENTE,
    subject: AJUSTES.ASSUNTO,
    body: "Olá" + (primeiro ? ", " + primeiro : "") + ".\n\n" +
          "Aqui está o seu exemplar do Manifesto Contra o Azar, em anexo (PDF).\n\n" +
          "Se o arquivo não abrir, responda esta mensagem que eu te ajudo.\n\n" +
          "— " + AJUSTES.NOME_REMETENTE
    ,
    attachments: [pdf]
  });
}

// impede que um texto começando com = + - @ vire fórmula na planilha
function seguro(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }

function resposta(t) { return ContentService.createTextOutput(t); }

/**
 * SISTEMA DE PRESENTES — Google Apps Script
 * Foto do presente + nome/telefone de quem deu → Drive + planilha.
 * Mesmo esquema do app de fotos dos convidados, projeto separado.
 */

const FOLDER_ID = 'COLE_AQUI_O_ID_DA_PASTA_DE_PRESENTES';
const SHEET_ID  = 'COLE_AQUI_O_ID_DA_SUA_PLANILHA';

// Serve o formulário
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Presentes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

// Chamada pelo formulário via google.script.run
function salvar(data) {
  // Validação na borda — endpoint é público, não confia no input
  if (!data || !data.foto || !Array.isArray(data.pessoas)) {
    throw new Error('Dados incompletos');
  }
  const foto = String(data.foto);
  if (!/^data:image\/\w+;base64,/.test(foto)) throw new Error('Foto inválida');

  // Limpa e valida cada pessoa (1 ou mais)
  const pessoas = data.pessoas.map(p => ({
    nome: String(p && p.nome || '').trim().slice(0, 100),
    telefone: String(p && p.telefone || '').replace(/\D/g, '').slice(0, 15)
  })).filter(p => p.nome && p.telefone.length >= 10);
  if (!pessoas.length) throw new Error('Informe nome e telefone válidos');

  // Decodifica a foto base64 (formato fixo: canvas sempre gera image/jpeg)
  const bytes = Utilities.base64Decode(foto.split(',')[1]);
  const nomeArquivo = `${pessoas[0].nome}_${pessoas[0].telefone}.jpg`.replace(/[\/\\?%*:|"<>]/g, '-');
  const blob = Utilities.newBlob(bytes, 'image/jpeg', nomeArquivo);

  // Sobe a foto do presente UMA vez (mesmo arquivo p/ as pessoas)
  const file = DriveApp.getFolderById(FOLDER_ID).createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const fotoUrl = `https://drive.google.com/file/d/${file.getId()}/view`;

  // Append na planilha: 1 linha por pessoa (Data | Nome | Telefone | Presente)
  // Trava p/ envios simultâneos não colidirem na mesma linha
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(['Data', 'Nome', 'Telefone', 'Presente']);
    const agora = new Date();
    pessoas.forEach(p => {
      // Anti-injeção de fórmula no Sheets: nome começando com = + - @ vira texto
      const nomeSeguro = /^[=+\-@]/.test(p.nome) ? "'" + p.nome : p.nome;
      sheet.appendRow([agora, nomeSeguro, "'" + p.telefone, fotoUrl]);
    });
  } finally {
    lock.releaseLock();
  }

  return fotoUrl;
}

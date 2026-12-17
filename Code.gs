/*************************************************
 * PEREGRINAÇÃO NOSSA SENHORA DA PENHA 2026
 * Sistema de inscrições
 *************************************************/

const PLANILHA_ID = "COLE_AQUI_O_ID_DA_PLANILHA";
const NOME_ABA = "inscrições";
const NOME_PASTA = "Comprovantes - Peregrinação Penha 2026";

function doPost(e) {
  let arquivoCriado = null;

  try {
    if (!e || !e.parameter || !e.parameter.payload) {
      throw new Error("Dados não recebidos.");
    }

    const dados = JSON.parse(e.parameter.payload);

    if (!dados.nome || !dados.paroquia || !dados.contato) {
      throw new Error("Nome, paróquia e contato são obrigatórios.");
    }

    const planilha = SpreadsheetApp.openById(PLANILHA_ID);
    const aba = planilha.getSheetByName(NOME_ABA);

    if (!aba) {
      throw new Error('A aba "' + NOME_ABA + '" não foi encontrada.');
    }

    let linkComprovante = "";

    // O comprovante é opcional. Só cria arquivo se foi enviado.
    if (dados.arquivo) {
      const tiposPermitidos = [
        "application/pdf",
        "image/jpeg",
        "image/png"
      ];

      if (!dados.nomeArquivo || !tiposPermitidos.includes(dados.tipoArquivo)) {
        throw new Error("Comprovante inválido.");
      }

      const bytes = Utilities.base64Decode(dados.arquivo);

      if (bytes.length > 5 * 1024 * 1024) {
        throw new Error("O comprovante ultrapassa 5 MB.");
      }

      const pasta = localizarOuCriarPasta();
      const nomeSeguro = limparNomeArquivo(dados.nomeArquivo);
      const blob = Utilities.newBlob(
        bytes,
        dados.tipoArquivo,
        Date.now() + "_" + nomeSeguro
      );

      arquivoCriado = pasta.createFile(blob);
      linkComprovante = arquivoCriado.getUrl();
    }

    const bloqueio = LockService.getScriptLock();
    bloqueio.waitLock(30000);

    try {
      aba.appendRow([
        new Date(),
        String(dados.nome).trim(),
        String(dados.paroquia).trim(),
        String(dados.contato).trim(),
        linkComprovante
      ]);
    } finally {
      bloqueio.releaseLock();
    }

    return resposta({ sucesso: true, mensagem: "Inscrição registrada." });

  } catch (erro) {
    console.error(erro);
    return resposta({ sucesso: false, mensagem: erro.message });
  }
}

function localizarOuCriarPasta() {
  const pastas = DriveApp.getFoldersByName(NOME_PASTA);
  return pastas.hasNext() ? pastas.next() : DriveApp.createFolder(NOME_PASTA);
}

function limparNomeArquivo(nome) {
  return String(nome).replace(/[\/\\:*?"<>|]/g, "_").substring(0, 150);
}

function resposta(objeto) {
  return ContentService
    .createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}

function testarConfiguracao() {
  const planilha = SpreadsheetApp.openById(PLANILHA_ID);
  const aba = planilha.getSheetByName(NOME_ABA);

  if (!aba) {
    throw new Error('A aba "' + NOME_ABA + '" não existe.');
  }

  Logger.log("Planilha acessada: " + planilha.getName());
  Logger.log("Aba encontrada: " + aba.getName());
  Logger.log("A pasta será criada automaticamente quando necessário.");
}

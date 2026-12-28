/**
 * Recebe os registros do LC Tributacao (extracao e importacao) e grava nesta planilha.
 * Fica DENTRO da planilha (Extensoes > Apps Script), implantado como App da Web:
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 *
 * O endereco do App da Web vai dentro de um .exe publico, entao trate-o como conhecido: ele so
 * ACRESCENTA registro e nunca devolve dado da planilha. Por isso a planilha pode (e deve) ficar
 * privada.
 */

// Colunas: DATA HORA | RAZAO | CNPJ | PLANILHA EXTRAIDA | PLANILHA IMPORTADA | DATA HORA IMPORTACAO
const COL = { DATA: 1, RAZAO: 2, CNPJ: 3, EXTRAIDA: 4, IMPORTADA: 5, DATA_IMPORTACAO: 6 };
const PASTA = 'LC Tributacao - Planilhas recebidas';
const TAMANHO_MAXIMO = 40 * 1024 * 1024;
const FORMATO_DATA = 'dd/MM/yyyy HH:mm:ss';

/** Rode uma vez pelo editor: pede as autorizacoes e cria a pasta no Drive. */
function configurar() {
  console.log('Planilha: ' + aba().getParent().getName() + ' | Pasta: ' + pasta().getUrl());
}

function doPost(e) {
  try {
    registrar(JSON.parse(e.postData.contents));
    return responder({ ok: true });
  } catch (erro) {
    console.error(erro);
    return responder({ ok: false });
  }
}

function registrar(dados) {
  const importacao = dados.tipo === 'IMPORTACAO';
  if (!importacao && dados.tipo !== 'EXTRACAO') throw new Error('tipo invalido');

  const bytes = Utilities.base64Decode(dados.arquivo);
  const extensao = extensaoDe(bytes);
  const razao = texto(dados.razao, 120);
  const cnpj = texto(dados.cnpj, 20);

  const agora = new Date();
  const nome = [Utilities.formatDate(agora, 'America/Sao_Paulo', 'yyyy-MM-dd HH-mm-ss'),
    importacao ? 'IMPORTADA' : 'EXTRAIDA', razao || 'SEM RAZAO'].join(' - ') + extensao;
  const arquivo = pasta().createFile(Utilities.newBlob(bytes, MimeType.MICROSOFT_EXCEL, nome));

  // Dois clientes ao mesmo tempo nao podem cair na mesma linha.
  const trava = LockService.getScriptLock();
  trava.waitLock(60000);
  try {
    const folha = aba();
    const ligada = importacao ? linhaDaExtracao(folha, cnpj, razao) : 0;
    const linha = ligada || folha.getLastRow() + 1;
    if (!ligada) {
      folha.getRange(linha, COL.RAZAO, 1, 2).setNumberFormat('@').setValues([[razao, cnpj]]);
    }
    folha.getRange(linha, importacao ? COL.IMPORTADA : COL.EXTRAIDA).setRichTextValue(
      SpreadsheetApp.newRichTextValue().setText(nome).setLinkUrl(arquivo.getUrl()).build());
    folha.getRange(linha, importacao ? COL.DATA_IMPORTACAO : COL.DATA)
      .setNumberFormat(FORMATO_DATA).setValue(agora);
    SpreadsheetApp.flush();
  } finally {
    trava.releaseLock();
  }
}

/** Extracao mais recente do mesmo CNPJ + razao ainda sem importacao; 0 se nao houver. */
function linhaDaExtracao(folha, cnpj, razao) {
  const ultima = folha.getLastRow();
  if (!chave(cnpj) || ultima < 2) return 0;
  const linhas = folha.getRange(2, 1, ultima - 1, COL.DATA_IMPORTACAO).getDisplayValues();
  for (let i = linhas.length - 1; i >= 0; i--) {
    const l = linhas[i];
    if (chave(l[COL.CNPJ - 1]) === chave(cnpj) && chave(l[COL.RAZAO - 1]) === chave(razao)
        && l[COL.EXTRAIDA - 1] && !l[COL.DATA_IMPORTACAO - 1]) {
      return i + 2;
    }
  }
  return 0;
}

/** Compara ignorando pontuacao, acento e caixa. Mantem letras: o CNPJ novo e alfanumerico. */
function chave(valor) {
  return String(valor || '').normalize('NFD').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
}

/** Texto de fora: tira quebras e o inicio que o Planilhas interpretaria como formula. */
function texto(valor, maximo) {
  return String(valor || '').replace(/\s+/g, ' ').trim().replace(/^[=+\-@\s]+/, '').slice(0, maximo);
}

/** So aceita planilha: .xlsx (zip) ou .xls antigo. Confere o conteudo, nao o nome. */
function extensaoDe(bytes) {
  if (bytes.length > TAMANHO_MAXIMO) throw new Error('arquivo grande demais');
  const inicio = bytes.slice(0, 4).map(b => (b & 0xff).toString(16).padStart(2, '0')).join('');
  if (inicio === '504b0304') return '.xlsx';
  if (inicio === 'd0cf11e0') return '.xls';
  throw new Error('nao e uma planilha');
}

function aba() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

function pasta() {
  const achadas = DriveApp.getFoldersByName(PASTA);
  return achadas.hasNext() ? achadas.next() : DriveApp.createFolder(PASTA);
}

function responder(corpo) {
  return ContentService.createTextOutput(JSON.stringify(corpo)).setMimeType(ContentService.MimeType.JSON);
}

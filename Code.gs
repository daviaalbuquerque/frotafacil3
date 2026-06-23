// ============================================================
//  FROTA FÁCIL — Google Apps Script (Backend / Web App)
//  Cole este código em: Extensions > Apps Script
//  Depois: Deploy > New deployment > Web App
//    - Execute as: Me
//    - Who has access: Anyone
//  Copie a URL gerada e cole no campo do sistema HTML.
// ============================================================

const SHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

function getSheet(name) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    // Cria cabeçalhos conforme a aba
    if (name === 'Usuarios') {
      sheet.appendRow(['mat', 'nome', 'senha', 'role', 'criado_em']);
      sheet.appendRow(['ADMIN', 'Administrador', 'admin123', 'admin', new Date().toISOString()]);
    }
    if (name === 'Veiculos') {
      sheet.appendRow(['id', 'nome', 'placa', 'km', 'alertaKm', 'ativo']);
    }
    if (name === 'UsoAtivo') {
      sheet.appendRow(['id', 'veiculoId', 'mat', 'nomeUsuario', 'finalidade', 'observacao', 'horaSaida', 'kmSaida', 'tsInicio']);
    }
    if (name === 'Historico') {
      sheet.appendRow(['id', 'veiculoId', 'nomeVeiculo', 'placa', 'mat', 'nomeUsuario', 'finalidade', 'observacao', 'horaSaida', 'horaRetorno', 'kmSaida', 'kmRetorno', 'kmPercorrido', 'duracaoMin', 'data']);
    }
  }
  return sheet;
}

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const params = e.parameter || {};
  const body = e.postData ? JSON.parse(e.postData.contents || '{}') : {};
  const action = params.action || body.action;

  let result;
  try {
    switch (action) {
      case 'login':         result = login(body); break;
      case 'register':      result = register(body); break;
      case 'getVehicles':   result = getVehicles(); break;
      case 'addVehicle':    result = addVehicle(body); break;
      case 'editVehicle':   result = editVehicle(body); break;
      case 'getUsoAtivo':   result = getUsoAtivo(); break;
      case 'iniciarUso':    result = iniciarUso(body); break;
      case 'encerrarUso':   result = encerrarUso(body); break;
      case 'getHistorico':  result = getHistorico(); break;
      default: result = { ok: false, error: 'Ação desconhecida: ' + action };
    }
  } catch (err) {
    result = { ok: false, error: err.message };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---- AUTH ----

function login({ mat, senha }) {
  const sheet = getSheet('Usuarios');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === mat && rows[i][2] === senha) {
      return { ok: true, user: { mat: rows[i][0], nome: rows[i][1], role: rows[i][3] } };
    }
  }
  return { ok: false, error: 'Matrícula ou senha incorreta.' };
}

function register({ mat, nome, senha }) {
  if (!mat || !nome || !senha) return { ok: false, error: 'Dados incompletos.' };
  const sheet = getSheet('Usuarios');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === mat) return { ok: false, error: 'Matrícula já cadastrada.' };
  }
  sheet.appendRow([mat.toUpperCase(), nome, senha, 'user', new Date().toISOString()]);
  return { ok: true };
}

// ---- VEÍCULOS ----

function getVehicles() {
  const sheet = getSheet('Veiculos');
  const rows = sheet.getDataRange().getValues();
  const vehicles = [];
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][5] !== false && rows[i][5] !== 'false') {
      vehicles.push({
        id: rows[i][0], nome: rows[i][1], placa: rows[i][2],
        km: Number(rows[i][3]), alertaKm: Number(rows[i][4]) || null
      });
    }
  }
  return { ok: true, data: vehicles };
}

function addVehicle({ nome, placa, km, alertaKm }) {
  if (!nome || !placa || km === undefined) return { ok: false, error: 'Dados incompletos.' };
  const id = 'v' + Date.now();
  getSheet('Veiculos').appendRow([id, nome, placa.toUpperCase(), Number(km), Number(alertaKm) || '', true]);
  return { ok: true, id };
}

function editVehicle({ id, km, alertaKm }) {
  const sheet = getSheet('Veiculos');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === id) {
      if (km !== undefined) sheet.getRange(i + 1, 4).setValue(Number(km));
      if (alertaKm !== undefined) sheet.getRange(i + 1, 5).setValue(Number(alertaKm) || '');
      return { ok: true };
    }
  }
  return { ok: false, error: 'Veículo não encontrado.' };
}

// ---- USO ATIVO ----

function getUsoAtivo() {
  const sheet = getSheet('UsoAtivo');
  const rows = sheet.getDataRange().getValues();
  const uses = [];
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) {
      uses.push({
        id: rows[i][0], veiculoId: rows[i][1], mat: rows[i][2],
        nomeUsuario: rows[i][3], finalidade: rows[i][4],
        observacao: rows[i][5], horaSaida: rows[i][6],
        kmSaida: Number(rows[i][7]), tsInicio: rows[i][8]
      });
    }
  }
  return { ok: true, data: uses };
}

function iniciarUso({ veiculoId, mat, nomeUsuario, finalidade, observacao, horaSaida, kmSaida }) {
  // Verifica se veículo já está em uso
  const usoSheet = getSheet('UsoAtivo');
  const rows = usoSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === veiculoId && rows[i][0]) {
      return { ok: false, error: 'Veículo já está em uso.' };
    }
  }
  const id = 'uso' + Date.now();
  usoSheet.appendRow([id, veiculoId, mat, nomeUsuario, finalidade, observacao || '', horaSaida, Number(kmSaida), Date.now()]);
  return { ok: true, id };
}

function encerrarUso({ useId, kmRetorno, horaRetorno }) {
  const usoSheet = getSheet('UsoAtivo');
  const rows = usoSheet.getDataRange().getValues();

  let useRow = null, useRowIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === useId) { useRow = rows[i]; useRowIdx = i; break; }
  }
  if (!useRow) return { ok: false, error: 'Registro não encontrado.' };

  // Atualiza km do veículo
  const vSheet = getSheet('Veiculos');
  const vRows = vSheet.getDataRange().getValues();
  let kmSaida = Number(useRow[7]);
  for (let i = 1; i < vRows.length; i++) {
    if (vRows[i][0] === useRow[1]) {
      vSheet.getRange(i + 1, 4).setValue(Number(kmRetorno));
      break;
    }
  }

  // Salva no histórico
  const kmPercorrido = Number(kmRetorno) - kmSaida;
  const duracaoMin = Math.round((Date.now() - Number(useRow[8])) / 60000);
  const hoje = new Date().toLocaleDateString('pt-BR');

  // Busca dados do veículo para log
  let nomeVeiculo = '', placa = '';
  for (let i = 1; i < vRows.length; i++) {
    if (vRows[i][0] === useRow[1]) { nomeVeiculo = vRows[i][1]; placa = vRows[i][2]; break; }
  }

  getSheet('Historico').appendRow([
    'h' + Date.now(), useRow[1], nomeVeiculo, placa,
    useRow[2], useRow[3], useRow[4], useRow[5],
    useRow[6], horaRetorno, kmSaida, Number(kmRetorno),
    kmPercorrido, duracaoMin, hoje
  ]);

  // Remove da aba UsoAtivo
  usoSheet.deleteRow(useRowIdx + 1);

  return { ok: true, kmPercorrido };
}

// ---- HISTÓRICO ----

function getHistorico() {
  const sheet = getSheet('Historico');
  const rows = sheet.getDataRange().getValues();
  const logs = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    logs.push({
      id: rows[i][0], veiculoId: rows[i][1], nomeVeiculo: rows[i][2],
      placa: rows[i][3], mat: rows[i][4], nomeUsuario: rows[i][5],
      finalidade: rows[i][6], observacao: rows[i][7],
      horaSaida: rows[i][8], horaRetorno: rows[i][9],
      kmSaida: Number(rows[i][10]), kmRetorno: Number(rows[i][11]),
      kmPercorrido: Number(rows[i][12]), duracaoMin: Number(rows[i][13]),
      data: rows[i][14]
    });
  }
  return { ok: true, data: logs };
}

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
    if (name === 'Admin') {
      sheet.appendRow(['login', 'senha']);
      sheet.appendRow(['admin', 'admin123']);
    }
    if (name === 'Veiculos') {
      sheet.appendRow(['id', 'nome', 'placa', 'km', 'alertaKm', 'ativo']);
    }
    if (name === 'Motoristas') {
      sheet.appendRow(['id', 'nome', 'matricula', 'ativo']);
    }
    if (name === 'UsoAtivo') {
      sheet.appendRow(['id', 'veiculoId', 'motoristaId', 'nomeMotorista', 'finalidade', 'observacao', 'horaSaida', 'kmSaida', 'tsInicio']);
    }
    if (name === 'Historico') {
      sheet.appendRow(['id', 'veiculoId', 'nomeVeiculo', 'placa', 'motoristaId', 'nomeMotorista', 'finalidade', 'observacao', 'horaSaida', 'horaRetorno', 'kmSaida', 'kmRetorno', 'kmPercorrido', 'duracaoMin', 'data']);
    }
  }
  return sheet;
}

function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  const body   = e.postData ? JSON.parse(e.postData.contents || '{}') : {};
  const params = e.parameter || {};
  const action = body.action || params.action;

  let result;
  try {
    switch (action) {
      case 'login':           result = login(body); break;
      case 'getVehicles':     result = getVehicles(); break;
      case 'addVehicle':      result = addVehicle(body); break;
      case 'editVehicle':     result = editVehicle(body); break;
      case 'getMotoristas':   result = getMotoristas(); break;
      case 'addMotorista':    result = addMotorista(body); break;
      case 'toggleMotorista': result = toggleMotorista(body); break;
      case 'getUsoAtivo':     result = getUsoAtivo(); break;
      case 'iniciarUso':      result = iniciarUso(body); break;
      case 'encerrarUso':     result = encerrarUso(body); break;
      case 'getHistorico':    result = getHistorico(); break;
      default: result = { ok: false, error: 'Ação desconhecida.' };
    }
  } catch (err) {
    result = { ok: false, error: err.message };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---- AUTH (login único de administrador) ----
// Credenciais padrão: login=admin / senha=admin123
// Para alterar, edite diretamente a aba "Admin" na planilha.

function login({ login: loginVal, senha }) {
  if (loginVal === '__PING__') return { ok: false, error: 'pong' };
  const sheet = getSheet('Admin');
  const rows  = sheet.getDataRange().getValues();
  if (rows.length > 1 && String(rows[1][0]) === String(loginVal) && String(rows[1][1]) === String(senha)) {
    return { ok: true };
  }
  return { ok: false, error: 'Login ou senha incorretos.' };
}

// ---- VEÍCULOS ----

function getVehicles() {
  const sheet = getSheet('Veiculos');
  const rows  = sheet.getDataRange().getValues();
  const list  = [];
  for (let i = 1; i < rows.length; i++) {
    const ativo = rows[i][5];
    if (ativo !== false && ativo !== 'false' && ativo !== '') {
      list.push({
        id:       String(rows[i][0]),
        nome:     String(rows[i][1]),
        placa:    String(rows[i][2]),
        km:       Number(rows[i][3]),
        alertaKm: Number(rows[i][4]) || null
      });
    }
  }
  return { ok: true, data: list };
}

function addVehicle({ nome, placa, km, alertaKm }) {
  if (!nome || !placa || km === undefined || km === '') return { ok: false, error: 'Dados incompletos.' };
  const id = 'v' + Date.now();
  getSheet('Veiculos').appendRow([id, nome.trim(), placa.toUpperCase().trim(), Number(km), Number(alertaKm) || '', true]);
  return { ok: true, id };
}

function editVehicle({ id, km, alertaKm }) {
  const sheet = getSheet('Veiculos');
  const rows  = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      if (km !== undefined)      sheet.getRange(i + 1, 4).setValue(Number(km));
      if (alertaKm !== undefined) sheet.getRange(i + 1, 5).setValue(Number(alertaKm) || '');
      return { ok: true };
    }
  }
  return { ok: false, error: 'Veículo não encontrado.' };
}

// ---- MOTORISTAS ----

function getMotoristas() {
  const sheet = getSheet('Motoristas');
  const rows  = sheet.getDataRange().getValues();
  const list  = [];
  for (let i = 1; i < rows.length; i++) {
    const ativo = rows[i][3];
    if (ativo !== false && ativo !== 'false') {
      list.push({
        id:        String(rows[i][0]),
        nome:      String(rows[i][1]),
        matricula: String(rows[i][2] || '')
      });
    }
  }
  return { ok: true, data: list };
}

function addMotorista({ nome, matricula }) {
  if (!nome || !nome.trim()) return { ok: false, error: 'Nome é obrigatório.' };
  const sheet = getSheet('Motoristas');
  if (matricula && matricula.trim()) {
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][2] && String(rows[i][2]).toUpperCase() === matricula.toUpperCase().trim()) {
        return { ok: false, error: 'Matrícula já cadastrada.' };
      }
    }
  }
  const id = 'm' + Date.now();
  sheet.appendRow([id, nome.trim(), matricula ? matricula.toUpperCase().trim() : '', true]);
  return { ok: true, id };
}

function toggleMotorista({ id }) {
  const sheet = getSheet('Motoristas');
  const rows  = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      const isActive = rows[i][3] !== false && rows[i][3] !== 'false';
      sheet.getRange(i + 1, 4).setValue(!isActive);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Motorista não encontrado.' };
}

// ---- USO ATIVO ----

function getUsoAtivo() {
  const sheet = getSheet('UsoAtivo');
  const rows  = sheet.getDataRange().getValues();
  const uses  = [];
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) {
      uses.push({
        id:            String(rows[i][0]),
        veiculoId:     String(rows[i][1]),
        motoristaId:   String(rows[i][2]),
        nomeMotorista: String(rows[i][3]),
        finalidade:    String(rows[i][4]),
        observacao:    String(rows[i][5] || ''),
        horaSaida:     String(rows[i][6]),
        kmSaida:       Number(rows[i][7]),
        tsInicio:      Number(rows[i][8])
      });
    }
  }
  return { ok: true, data: uses };
}

function iniciarUso({ veiculoId, motoristaId, nomeMotorista, finalidade, observacao, horaSaida, kmSaida }) {
  if (!veiculoId || !motoristaId || !finalidade) return { ok: false, error: 'Dados incompletos.' };
  const usoSheet = getSheet('UsoAtivo');
  const rows     = usoSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1]) === String(veiculoId) && rows[i][0]) {
      return { ok: false, error: 'Veículo já está em uso.' };
    }
  }
  const id = 'uso' + Date.now();
  usoSheet.appendRow([id, veiculoId, motoristaId, nomeMotorista, finalidade, observacao || '', horaSaida, Number(kmSaida), Date.now()]);
  return { ok: true, id };
}

function encerrarUso({ useId, kmRetorno, horaRetorno }) {
  if (!useId || kmRetorno === undefined) return { ok: false, error: 'Dados incompletos.' };
  const usoSheet = getSheet('UsoAtivo');
  const rows     = usoSheet.getDataRange().getValues();

  let useRow = null, useRowIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(useId)) { useRow = rows[i]; useRowIdx = i; break; }
  }
  if (!useRow) return { ok: false, error: 'Registro não encontrado.' };

  const kmSaida = Number(useRow[7]);
  if (Number(kmRetorno) < kmSaida) return { ok: false, error: 'Km de retorno deve ser maior ou igual ao de saída.' };

  const vSheet  = getSheet('Veiculos');
  const vRows   = vSheet.getDataRange().getValues();
  let nomeVeiculo = '', placa = '';
  for (let i = 1; i < vRows.length; i++) {
    if (String(vRows[i][0]) === String(useRow[1])) {
      vSheet.getRange(i + 1, 4).setValue(Number(kmRetorno));
      nomeVeiculo = String(vRows[i][1]);
      placa       = String(vRows[i][2]);
      break;
    }
  }

  const kmPercorrido = Number(kmRetorno) - kmSaida;
  const duracaoMin   = Math.round((Date.now() - Number(useRow[8])) / 60000);
  const hoje         = new Date().toLocaleDateString('pt-BR');

  getSheet('Historico').appendRow([
    'h' + Date.now(), useRow[1], nomeVeiculo, placa,
    useRow[2], useRow[3], useRow[4], useRow[5],
    useRow[6], horaRetorno || '', kmSaida, Number(kmRetorno),
    kmPercorrido, duracaoMin, hoje
  ]);

  usoSheet.deleteRow(useRowIdx + 1);
  return { ok: true, kmPercorrido };
}

// ---- HISTÓRICO ----

function getHistorico() {
  const sheet = getSheet('Historico');
  const rows  = sheet.getDataRange().getValues();
  const logs  = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    logs.push({
      id:            rows[i][0],
      veiculoId:     rows[i][1],
      nomeVeiculo:   rows[i][2],
      placa:         rows[i][3],
      motoristaId:   rows[i][4],
      nomeMotorista: rows[i][5],
      finalidade:    rows[i][6],
      observacao:    rows[i][7],
      horaSaida:     rows[i][8],
      horaRetorno:   rows[i][9],
      kmSaida:       Number(rows[i][10]),
      kmRetorno:     Number(rows[i][11]),
      kmPercorrido:  Number(rows[i][12]),
      duracaoMin:    Number(rows[i][13]),
      data:          rows[i][14]
    });
  }
  return { ok: true, data: logs };
}

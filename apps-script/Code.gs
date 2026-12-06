/**
 * 10 Smiths Avenue, Redcliffe — backend para la app de registro rápido.
 *
 * Qué hace:
 *  - Recibe POST desde la app web (GitHub Pages) y agrega filas nuevas a las
 *    pestañas "Expenses", "Tenants" o "To Landlord" de la planilla.
 *  - Mantiene una pestaña nueva "Arrendatarios" (la crea sola si no existe)
 *    con la ficha de cada persona: pieza, renta, frecuencia de pago, si paga
 *    servicios, bond, foto de ID y comprobante de ingreso (subidos a una
 *    carpeta privada de Drive, solo visibles para el dueño de la cuenta).
 *  - Si un gasto es de un tipo "compartible" (luz, agua, gas, internet), la
 *    divide entre quien(es) estén marcados como "Paga Servicios: Sí" en el
 *    registro de arrendatarios (ya no depende de un nombre fijo en el código).
 *  - En "To Landlord" (que ya trae fechas futuras precargadas con el monto
 *    vacío), si existe una fila con esa misma fecha y sin monto, la completa
 *    ahí en vez de agregar una fila nueva y duplicada.
 *  - NO toca ni recalcula las columnas/celdas de totales automáticos que ya
 *    existen en tu planilla (los totales por categoría en "Expenses", el
 *    resumen lateral de "Tenants") — el dashboard los LEE tal cual están,
 *    no los recalcula por su cuenta.
 *
 * Instrucciones de despliegue: ver apps-script/README.md en este mismo repo.
 */

// ID de la planilla "10 Smiths Avenue, Redcliffe"
const SHEET_ID = '1Z8asY7OdehqG5yCrcw2uB9xP9ZE7Zb16aXpasg4W1tA';

// La clave ya NO está escrita en el código (el repo es público). Vive en
// Script Properties con el nombre "SECRET". Para crearla o cambiarla:
// ejecutar generarClaveNueva() en el editor de Apps Script.
const SECRET_PROPERTY = 'SECRET';

function getSecret() {
  return PropertiesService.getScriptProperties().getProperty(SECRET_PROPERTY) || '';
}

// Compara sin cortar en el primer carácter distinto.
function secretOk(given) {
  const real = getSecret();
  if (!real || typeof given !== 'string' || given.length !== real.length) return false;
  let diff = 0;
  for (let i = 0; i < real.length; i++) diff |= real.charCodeAt(i) ^ given.charCodeAt(i);
  return diff === 0;
}

function unauthorized() {
  return jsonOut({ ok: false, error: getSecret() ? 'No autorizado' : 'Falta configurar la clave en el servidor (ejecuta generarClaveNueva en el editor de Apps Script).' });
}

// Ejecutar desde el editor. Crea una clave nueva al azar, la guarda en
// Script Properties (reemplaza la anterior) y muestra en el registro el link
// para configurar cada teléfono. La clave nunca se escribe en el código.
function generarClaveNueva() {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    Utilities.getUuid() + Utilities.getUuid() + Date.now() + Math.random());
  const key = Utilities.base64EncodeWebSafe(raw).replace(/[=_-]/g, '').slice(0, 32);
  PropertiesService.getScriptProperties().setProperty(SECRET_PROPERTY, key);
  // OJO: ScriptApp.getService().getUrl() devuelve la URL de PRUEBA (/dev)
  // cuando se ejecuta desde el editor. Por eso la URL oficial (/exec) se
  // guarda en Script Properties ("EXEC_URL") y, si no está, el link trae
  // solo la clave y la app conserva la URL que ya tenía.
  const execUrl = PropertiesService.getScriptProperties().getProperty('EXEC_URL') || '';
  const msg = 'Clave nueva guardada. Abre este link UNA vez en cada teléfono/iPad (no lo compartas):\n' +
    APP_PAGE_URL + '?' + (execUrl ? 'u=' + encodeURIComponent(execUrl) + '&' : '') + 's=' + key +
    '\n\nSi el link no conecta, en la app toca ⚙ y pega la clave: ' + key;
  console.log(msg);
  return msg;
}

// Página pública de la app (GitHub Pages).
const APP_PAGE_URL = 'https://afrovai.github.io/smiths-ave-tracker/';

// Piezas de la casa — renta de referencia y frecuencia habitual. Editable
// por ficha individual en el registro (esto es solo el valor por defecto).
const ROOMS = {
  'Pieza 1': { rentPerWeek: 280, frequency: 'Mensual' },
  'Pieza 2': { rentPerWeek: 390, frequency: 'Quincenal' }
};
const ROOM_TO_NUMBER = { 'Pieza 1': 1, 'Pieza 2': 2 };
const NUMBER_TO_ROOM_LABEL = { '1': 'Pieza 1', '2': 'Pieza 2', 1: 'Pieza 1', 2: 'Pieza 2' };
const HOUSE_RENT_PER_WEEK = 800; // total a pagar al arrendador, se paga quincenal

const REGISTRY_SHEET = 'Arrendatarios';
const REGISTRY_HEADERS = [
  'ID', 'Nombre', 'Pieza', 'Renta', 'Frecuencia', 'Paga Servicios',
  'Bond Monto', 'Bond Fecha', 'Bond Detalle', 'Foto ID', 'Comprobante Ingreso',
  'Fecha Inicio', 'Estado'
];
const DOCS_FOLDER_NAME = '10 Smiths Avenue - Documentos (privado)';

function doPost(e) {
  // Evita que dos solicitudes casi simultáneas (ej: doble click en "Guardar"
  // antes de que la primera termine) lean el mismo estado "no existe todavía"
  // y ambas terminen creando una ficha duplicada en Arrendatarios.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return jsonOut({ ok: false, error: 'El sistema está ocupado con otra solicitud, intenta de nuevo en unos segundos.' });
  }
  try {
    if (!e.postData || !e.postData.contents) {
      return jsonOut({ ok: false, error: 'Sin datos en la solicitud' });
    }
    const body = JSON.parse(e.postData.contents);
    if (!secretOk(body.secret)) {
      return unauthorized();
    }

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const created = [];

    if (body.action === 'addExpense') {
      // Gasto simple (House, Other...). Las cuentas de luz/gas/agua/internet
      // con reparto entre arrendatarios van por 'saveBill' (calculadora).
      requireFields(body, ['date', 'amount', 'type']);
      appendRow(ss, 'Expenses', {
        'Date': body.date,
        'Amount': Number(body.amount),
        'Payment Method': body.paymentMethod || '',
        'Type': body.type,
        'Detail': body.detail || ''
      });
      created.push({ sheet: 'Expenses', amount: Number(body.amount) });

    } else if (body.action === 'previewBill') {
      requireFields(body, ['type', 'amount', 'start', 'end']);
      return jsonOut({ ok: true, split: previewBill(ss, body) });

    } else if (body.action === 'parsePayment') {
      requireFields(body, ['text']);
      const today = body.today || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      const guess = parsePaymentText(ss, body.text, today);
      let plan = null, planError = null;
      try { plan = planPayment(ss, guess); } catch (err) { planError = String(err.message || err); }
      return jsonOut({ ok: true, guess: guess, plan: plan, planError: planError });

    } else if (body.action === 'planPayment') {
      return jsonOut({ ok: true, plan: planPayment(ss, body) });

    } else if (body.action === 'savePayment') {
      const res = savePayment(ss, body);
      return jsonOut({ ok: true, plan: res.plan, created: res.created });

    } else if (body.action === 'addBondInstallment') {
      // Cuota de bond POR COBRAR. La fecha es opcional: sin fecha queda
      // "pendiente de fijar fecha".
      requireFields(body, ['tenant', 'amount']);
      const reg = tenantRegistryRow(ss, body.tenant);
      if (!reg) throw new Error('No existe la ficha de ' + body.tenant + '.');
      appendRow(ss, 'Tenants', {
        'Date': body.dueDate || '',
        'Amount': round2(Number(body.amount)),
        'Payment Method': 'Pending',
        'Type': 'Bond Held',
        'Detail': 'Cuota de bond' + (body.dueDate ? '' : ' — pendiente de fijar fecha') + (body.detail ? ' · ' + body.detail : ''),
        'Tenant': body.tenant,
        'Room': reg['Pieza'] ? String(ROOM_TO_NUMBER[reg['Pieza']] || '') : ''
      });
      created.push({ sheet: 'Tenants', tenant: body.tenant, type: 'Bond Held', pending: true, amount: Number(body.amount) });

    } else if (body.action === 'runLandlordAutoPay') {
      // Para probar la automatización a mano (mismo código que el activador).
      return jsonOut({ ok: true, result: landlordAutoPay(ss, body.today || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), !!body.dryRun) });

    } else if (body.action === 'statementPdf') {
      requireFields(body, ['tenant', 'bills']);
      return jsonOut(Object.assign({ ok: true }, statementPdf(ss, body)));

    } else if (body.action === 'saveBill') {
      requireFields(body, ['type', 'amount', 'start', 'end']);
      const res = saveBill(ss, body);
      return jsonOut({ ok: true, split: res.split, created: res.created });

    } else if (body.action === 'addTenantPayment') {
      requireFields(body, ['date', 'amount', 'tenant']);
      appendRow(ss, 'Tenants', {
        'Date': body.date,
        'Amount': Number(body.amount),
        'Payment Method': body.paymentMethod || '',
        'Type': body.type || 'Rent',
        'Detail': body.detail || '',
        'Room': body.room || '',
        'Tenant': body.tenant
      });
      created.push({ sheet: 'Tenants', amount: Number(body.amount), tenant: body.tenant });

    } else if (body.action === 'addLandlordPayment') {
      requireFields(body, ['date', 'amount']);
      appendRow(ss, 'To Landlord', {
        'Date': body.date,
        'Amount': Number(body.amount),
        'Payment Method': body.paymentMethod || '',
        'Type': body.type || 'Rent',
        'Detail': body.detail || ''
      });
      created.push({ sheet: 'To Landlord', amount: Number(body.amount) });

    } else if (body.action === 'addTenantProfile') {
      requireFields(body, ['name', 'room']);
      const sheet = ensureRegistrySheet(ss);
      ensureRegistryColumns(sheet);
      // Se guarda ANTES del upsert para poder comparar el bond viejo vs el
      // nuevo después (upsertRegistryRow pisa la ficha existente).
      const existing = getRegistryRows(ss).find(function (r) {
        return String(r['Nombre']).trim().toLowerCase() === String(body.name).trim().toLowerCase();
      });
      // Al EDITAR una ficha solo se escriben los campos que vienen con valor.
      // Antes, cada edición pisaba "Fecha Inicio" con la fecha de hoy (así
      // quedaron mal varias fechas de entrada) y borraba el bond.
      const has = function (v) { return v != null && v !== ''; };
      const fields = { 'Nombre': body.name, 'Pieza': body.room };
      if (has(body.rent)) fields['Renta'] = Number(body.rent);
      else if (!existing) fields['Renta'] = ROOMS[body.room] ? ROOMS[body.room].rentPerWeek : '';
      if (has(body.frequency)) fields['Frecuencia'] = body.frequency;
      else if (!existing) fields['Frecuencia'] = ROOMS[body.room] ? ROOMS[body.room].frequency : '';
      if (body.paysUtilities != null && !body.billMode) fields['Paga Servicios'] = body.paysUtilities ? 'Sí' : 'No';
      if (has(body.bondAmount)) fields['Bond Monto'] = Number(body.bondAmount);
      if (has(body.bondDate)) fields['Bond Fecha'] = formatIsoDate(body.bondDate, 'dd/MM/yyyy');
      if (has(body.bondDetail)) fields['Bond Detalle'] = body.bondDetail;
      if (has(body.startDate)) fields['Fecha Inicio'] = formatIsoDate(body.startDate, 'dd/MM/yyyy');
      else if (!existing) fields['Fecha Inicio'] = formatIsoDate(new Date().toISOString().slice(0, 10), 'dd/MM/yyyy');
      if (has(body.status)) fields['Estado'] = body.status;
      else if (!existing) fields['Estado'] = 'Activo';
      // Campos nuevos (calculadora): solo se escriben si vienen, para no
      // borrar datos al guardar desde una versión vieja de la app.
      if (body.persons != null && body.persons !== '') fields['Personas'] = Number(body.persons);
      if (body.billMode) {
        if (BILL_MODES.indexOf(body.billMode) === -1) throw new Error('Tipo de cuentas desconocido: ' + body.billMode);
        fields['Tipo Cuentas'] = body.billMode;
        fields['Paga Servicios'] = body.billMode === MODE_SHARED ? 'Sí' : 'No';
      }
      if (body.fixedWeekly != null) fields['Monto Fijo Semanal'] = body.fixedWeekly === '' ? '' : Number(body.fixedWeekly);
      if (body.endDate != null) fields['Fecha Salida'] = body.endDate ? formatIsoDate(body.endDate, 'dd/MM/yyyy') : '';
      if (body.bondStatus != null) fields['Bond Estado'] = body.bondStatus;
      if (body.idPhoto && body.idPhoto.base64) {
        fields['Foto ID'] = saveUploadedFile(body.idPhoto, body.name + ' - ID');
      }
      if (body.incomeProof && body.incomeProof.base64) {
        fields['Comprobante Ingreso'] = saveUploadedFile(body.incomeProof, body.name + ' - Ingreso');
      }
      const result = upsertRegistryRow(sheet, body.name, fields);
      created.push({ sheet: 'Arrendatarios', tenant: body.name, updated: result.updated });

      const roomNumber = body.room ? String(ROOM_TO_NUMBER[body.room] || '') : '';

      // Deja un registro en el historial de arrendatarios cada vez que se
      // agrega una ficha nueva (no en cada edición de una ya existente).
      if (!result.updated) {
        appendRow(ss, 'Tenants', {
          'Date': body.startDate || new Date().toISOString().slice(0, 10),
          'Amount': 0,
          'Type': 'Other',
          'Detail': 'Nuevo inquilino agregado' + (body.room ? ' — ' + body.room : ''),
          'Tenant': body.name,
          'Room': roomNumber
        });
        created.push({ sheet: 'Tenants', tenant: body.name, note: 'tenant added' });
      }

      // "Bond Monto" es el bond ACORDADO. Ya no se anota solo como pagado al
      // crear la ficha (con cuotas eso mentía): lo pagado se registra con
      // "pagaron el bond" y las cuotas por cobrar con addBondInstallment.

    } else if (body.action === 'deleteTenantProfile') {
      requireFields(body, ['id']);
      const sheet = ss.getSheetByName(REGISTRY_SHEET);
      const result = sheet ? deleteRegistryRowById(sheet, body.id) : { deleted: false };
      if (!result.deleted) {
        return jsonOut({ ok: false, error: 'No se encontró esa ficha (puede que ya se haya borrado).' });
      }
      created.push({ sheet: 'Arrendatarios', deletedId: body.id });

    } else if (body.action === 'editRecord' || body.action === 'deleteRecord') {
      requireFields(body, ['sheet', 'row']);
      const editable = ['Expenses', 'Tenants', 'To Landlord'];
      if (editable.indexOf(body.sheet) === -1) {
        return jsonOut({ ok: false, error: 'Esa pestaña no se puede editar desde la app: ' + body.sheet });
      }
      const targetSheet = ss.getSheetByName(body.sheet);
      if (!targetSheet) return jsonOut({ ok: false, error: 'No existe la pestaña ' + body.sheet });

      const result = body.action === 'deleteRecord'
        ? clearRecordRow(targetSheet, body)
        : editRecordRow(targetSheet, body);
      if (!result.ok) return jsonOut({ ok: false, error: result.error });
      created.push({ sheet: body.sheet, row: body.row, action: body.action });

    } else {
      return jsonOut({ ok: false, error: 'Acción desconocida: ' + body.action });
    }

    return jsonOut({ ok: true, created: created });

  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * GET ?secret=...&recent=5   -> últimas filas de cada pestaña.
 * GET ?secret=...&full=1     -> TODAS las filas de cada pestaña (para el
 *                               historial completo de cada tab de la app).
 * GET ?secret=...&summary=1  -> totales agregados para el dashboard.
 * GET ?secret=...&tenants=1  -> fichas del registro de arrendatarios.
 */
function doGet(e) {
  try {
    const secret = e.parameter.secret;
    if (!secretOk(secret)) return unauthorized();

    const ss = SpreadsheetApp.openById(SHEET_ID);

    if (e.parameter.summary) {
      return jsonOut({ ok: true, summary: computeSummary(ss) });
    }
    if (e.parameter.tenants) {
      return jsonOut({ ok: true, tenants: getRegistryRows(ss), rooms: ROOMS });
    }

    const n = e.parameter.full ? Number.MAX_SAFE_INTEGER : Number(e.parameter.recent || 5);
    const out = {};
    ['Expenses', 'Tenants', 'To Landlord'].forEach(function (name) {
      out[name] = lastRows(ss, name, n);
    });
    return jsonOut({ ok: true, recent: out });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

// ---------- registro de arrendatarios ----------

function ensureRegistrySheet(ss) {
  let sheet = ss.getSheetByName(REGISTRY_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(REGISTRY_SHEET);
    sheet.getRange(1, 1, 1, REGISTRY_HEADERS.length).setValues([REGISTRY_HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Si ya existe una ficha con ese nombre (sin importar mayúsculas), la
// actualiza en vez de crear una duplicada — así "Renta"/"Frecuencia"/etc.
// quedan editables solo con volver a enviar el formulario con el mismo nombre.
function upsertRegistryRow(sheet, name, fields) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const nameIdx = headers.indexOf('Nombre');
  let targetRow = -1;

  if (lastRow > 1) {
    const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][nameIdx]).trim().toLowerCase() === name.trim().toLowerCase()) {
        targetRow = 2 + i;
        break;
      }
    }
  }

  if (targetRow === -1) {
    const row = headers.map(function (h) {
      if (h === 'ID') return Utilities.getUuid().slice(0, 8);
      return Object.prototype.hasOwnProperty.call(fields, h) ? fields[h] : '';
    });
    sheet.appendRow(row);
    return { updated: false };
  }

  headers.forEach(function (h, c) {
    if (Object.prototype.hasOwnProperty.call(fields, h)) {
      sheet.getRange(targetRow, c + 1).setValue(fields[h]);
    }
  });
  return { updated: true };
}

// Borra UNA ficha por su "ID" (no por nombre) — así, si por error quedaron
// dos fichas con el mismo nombre (ej: doble click antes de este fix), se
// puede borrar específicamente la que sobra sin arriesgar la otra.
function deleteRegistryRowById(sheet, id) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return { deleted: false };
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const idIdx = headers.indexOf('ID');
  if (idIdx === -1) return { deleted: false };
  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][idIdx]).trim() === String(id).trim()) {
      sheet.deleteRow(2 + i);
      return { deleted: true };
    }
  }
  return { deleted: false };
}

function getRegistryRows(ss) {
  const sheet = ss.getSheetByName(REGISTRY_SHEET);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return [];
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return data.map(function (row) { return rowToObject(headers, row); });
}

function getActiveTenants(ss) {
  return getRegistryRows(ss).filter(function (r) { return r['Estado'] === 'Activo'; });
}

function getBillPayers(ss) {
  return getActiveTenants(ss)
    .filter(function (r) { return r['Paga Servicios'] === 'Sí'; })
    .map(function (r) { return { name: r['Nombre'], room: r['Pieza'] }; });
}

// Agrega al final de la fila 1 las columnas nuevas que falten, sin mover
// ni tocar las que ya existen.
function ensureRegistryColumns(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let col = lastCol;
  REGISTRY_EXTRA_HEADERS.forEach(function (h) {
    if (headers.indexOf(h) === -1) {
      col++;
      sheet.getRange(1, col).setValue(h);
    }
  });
}

// ================================================================
// CALCULADORA DE CUENTAS
// ================================================================
//
// Reglas (confirmadas por Nicolás, dic 2026):
//  - Costo por día = monto ÷ días del período. Los días se cuentan de la
//    fecha de inicio a la de fin SIN contar el día final (ese día ya es el
//    primero de la cuenta siguiente). Ej: 30 jul → 27 oct = 89 días.
//  - Cada día se reparte entre quienes vivían en la casa ese día. Nicolás
//    siempre cuenta (1 persona); una pareja cuenta 2.
//  - Un arrendatario está en la casa desde su "Fecha Inicio" hasta su
//    "Fecha Salida", AMBOS días incluidos (el último día se le cobra a él).
//  - Tipo de cuentas de cada arrendatario:
//      Compartidas           → paga su parte por días.
//      Incluidas en la renta → cuenta en el reparto, su parte la paga Nicolás.
//      Exento                → igual que "Incluidas" (cuenta, no se le cobra).
//      Monto fijo            → paga $X por semana por todas las cuentas.
//                              Decisión de Nicolás (6 dic 2026): ese monto
//                              va ENTERO a la LUZ. En la luz se resta del
//                              costo de cada día y el resto se reparte entre
//                              los demás; en gas/agua/internet no cuenta (ni
//                              paga ni entra en el reparto). No se le crea
//                              cobro (ya lo pagó con la renta).

const OWNER = { name: 'Nicolás', persons: 1 };
const BILL_TYPES = ['Electricity', 'Gas', 'Water', 'Internet'];
const BILL_LABEL_ES = { Electricity: 'Luz', Gas: 'Gas', Water: 'Agua', Internet: 'Internet' };
const MODE_SHARED = 'Compartidas';
const MODE_INCLUDED = 'Incluidas en la renta';
const MODE_FIXED = 'Monto fijo';
const MODE_EXEMPT = 'Exento';
const BILL_MODES = [MODE_SHARED, MODE_INCLUDED, MODE_FIXED, MODE_EXEMPT];
const FIXED_FEE_BILL_TYPE = 'Electricity'; // a qué cuenta va el "Monto fijo"
const REGISTRY_EXTRA_HEADERS = ['Personas', 'Tipo Cuentas', 'Monto Fijo Semanal', 'Fecha Salida', 'Bond Estado'];

// "2026-07-30" o "30/07/2026" o "30/07/26" o Date -> número de día (UTC),
// para contar días sin problemas de zona horaria.
function toDayNum(v) {
  if (v instanceof Date) return Math.floor(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()) / 86400000);
  const s = String(v || '').trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return Math.floor(Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
  if (m) return Math.floor(Date.UTC(m[3].length === 2 ? 2000 + +m[3] : +m[3], +m[2] - 1, +m[1]) / 86400000);
  return null;
}
function dayNumToIso(n) { return new Date(n * 86400000).toISOString().slice(0, 10); }
function dayNumToDisplay(n, shortYear) {
  const iso = dayNumToIso(n);
  return iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + (shortYear ? iso.slice(2, 4) : iso.slice(0, 4));
}

function billModeOf(t) {
  const m = String(t['Tipo Cuentas'] || '').trim();
  if (BILL_MODES.indexOf(m) !== -1) return m;
  return t['Paga Servicios'] === 'Sí' ? MODE_SHARED : MODE_INCLUDED;
}

// Etiqueta fija que va en el "Detail" de cada cobro de una cuenta. Sirve
// para encontrar después lo que ya se cobró de ESA cuenta (estimado vs real).
function billTag(type, startDay, endDay) {
  return '[' + (BILL_LABEL_ES[type] || type) + ' ' + dayNumToDisplay(startDay, true) + '–' + dayNumToDisplay(endDay, true) + ']';
}

/**
 * Calcula el reparto de una cuenta. No escribe nada.
 * bill = { type, amount, start, end }  (fechas "yyyy-mm-dd")
 * registry = filas de la hoja Arrendatarios.
 */
function computeBillSplit(bill, registry) {
  const amount = Number(bill.amount);
  const startDay = toDayNum(bill.start);
  const endDay = toDayNum(bill.end);
  if (!(amount > 0)) throw new Error('El monto tiene que ser mayor que 0.');
  if (startDay == null || endDay == null) throw new Error('Faltan las fechas de la cuenta.');
  if (endDay <= startDay) throw new Error('La fecha de fin tiene que ser después de la de inicio.');

  const days = endDay - startDay;
  const perDay = amount / days;

  const people = [{
    name: OWNER.name, persons: OWNER.persons, mode: 'Dueño', room: '',
    from: null, to: null, isOwner: true
  }];
  const warnings = [];
  registry.forEach(function (t) {
    const from = toDayNum(t['Fecha Inicio']);
    if (from == null) { warnings.push(t['Nombre'] + ' no tiene fecha de entrada: no se incluyó.'); return; }
    const to = t['Fecha Salida'] ? toDayNum(t['Fecha Salida']) : null;
    people.push({
      name: t['Nombre'], persons: Number(t['Personas']) || 1, mode: billModeOf(t),
      room: t['Pieza'] || '', from: from, to: to,
      fixedWeekly: Number(t['Monto Fijo Semanal']) || 0
    });
  });

  const exact = {};      // nombre -> parte exacta (sin redondear)
  const daysIn = {};     // nombre -> días en la casa dentro del período
  people.forEach(function (p) { exact[p.name] = 0; daysIn[p.name] = 0; });

  const tramos = [];
  let current = null;
  for (let d = startDay; d < endDay; d++) {
    const here = people.filter(function (p) {
      if (p.mode === MODE_FIXED && bill.type !== FIXED_FEE_BILL_TYPE) return false;
      return p.isOwner || (d >= p.from && (p.to == null || d <= p.to));
    });
    // Monto fijo: su cuota diaria para este tipo de cuenta se descuenta primero.
    let remaining = perDay;
    const dayShare = {};
    here.forEach(function (p) {
      if (p.mode === MODE_FIXED) {
        const fixedPerDay = Math.min(p.fixedWeekly / 7, remaining);
        dayShare[p.name] = fixedPerDay;
        remaining -= fixedPerDay;
      }
    });
    const splitters = here.filter(function (p) { return p.mode !== MODE_FIXED; });
    const totalPersons = splitters.reduce(function (s, p) { return s + p.persons; }, 0);
    splitters.forEach(function (p) { dayShare[p.name] = remaining * p.persons / totalPersons; });
    here.forEach(function (p) { exact[p.name] += dayShare[p.name]; daysIn[p.name]++; });

    const key = here.map(function (p) { return p.name; }).join('|');
    if (current && current.key === key) {
      current.to = d; current.days++;
      here.forEach(function (p) { current.exact[p.name] += dayShare[p.name]; });
    } else {
      current = { key: key, from: d, to: d, days: 1, exact: {}, members: here };
      here.forEach(function (p) { current.exact[p.name] = dayShare[p.name]; });
      tramos.push(current);
    }
  }

  const allPersons = function (members) { return members.reduce(function (s, p) { return s + p.persons; }, 0); };
  const outTramos = tramos.map(function (t) {
    return {
      from: dayNumToIso(t.from), to: dayNumToIso(t.to), days: t.days,
      cost: round2(perDay * t.days),
      totalPersons: allPersons(t.members),
      // Personas entre las que se divide (sin los de monto fijo) y cuánto
      // aportó el monto fijo en este tramo.
      splitPersons: allPersons(t.members.filter(function (p) { return p.mode !== MODE_FIXED; })),
      fixedAmount: round2(t.members.filter(function (p) { return p.mode === MODE_FIXED; })
        .reduce(function (s, p) { return s + t.exact[p.name]; }, 0)),
      people: t.members.map(function (p) {
        return { name: p.name, persons: p.persons, mode: p.mode, share: round2(t.exact[p.name]) };
      })
    };
  });

  let nicoPays = 0;
  const outPeople = people.filter(function (p) { return daysIn[p.name] > 0; }).map(function (p) {
    const share = round2(exact[p.name]);
    let charge = 0, note = '';
    if (p.isOwner) { note = 'Su parte'; nicoPays += share; }
    else if (p.mode === MODE_SHARED) { charge = share; }
    else if (p.mode === MODE_FIXED) { note = 'Cubierto con su monto fijo ($' + p.fixedWeekly + '/semana)'; }
    else { note = p.mode === MODE_EXEMPT ? 'Exento: lo paga Nicolás' : 'Incluidas en la renta: lo paga Nicolás'; nicoPays += share; }
    return {
      name: p.name, persons: p.persons, mode: p.mode, room: p.room,
      days: daysIn[p.name], share: share, charge: charge, note: note,
      isOwner: !!p.isOwner,
      inHouse: p.isOwner ? null : {
        from: dayNumToIso(p.from), to: p.to != null ? dayNumToIso(p.to) : null
      }
    };
  });

  return {
    type: bill.type, typeLabel: BILL_LABEL_ES[bill.type] || bill.type,
    amount: round2(amount), start: dayNumToIso(startDay), end: dayNumToIso(endDay),
    days: days, perDay: round2(perDay), perDayExact: perDay,
    tag: billTag(bill.type, startDay, endDay),
    tramos: outTramos, people: outPeople,
    nicoPays: round2(nicoPays), warnings: warnings
  };
}

// Lo que cada arrendatario ya tiene anotado (pagado o pendiente) para ESTA
// cuenta, buscando la etiqueta en el Detail. + lo que se indique a mano en
// manualPaid (para cuentas viejas cobradas antes de que existiera la etiqueta).
function priorChargesForBill(ss, tag, manualPaid) {
  const out = {};
  allRows(ss, 'Tenants').forEach(function (r) {
    if (r['Amount'] === '' || r['Amount'] == null || !r['Tenant']) return;
    if (String(r['Detail'] || '').indexOf(tag) === -1) return;
    const k = r['Tenant'];
    out[k] = out[k] || { paid: 0, pending: 0 };
    if (r['Payment Method'] === 'Pending') out[k].pending = round2(out[k].pending + Number(r['Amount']));
    else out[k].paid = round2(out[k].paid + Number(r['Amount']));
  });
  Object.keys(manualPaid || {}).forEach(function (k) {
    const v = Number(manualPaid[k]) || 0;
    if (!v) return;
    out[k] = out[k] || { paid: 0, pending: 0 };
    out[k].paid = round2(out[k].paid + v);
    out[k].manual = v;
  });
  return out;
}

// Agrega a cada persona: lo ya anotado y la diferencia que falta crear.
function attachPriorCharges(split, prior) {
  split.people.forEach(function (p) {
    if (p.isOwner) return;
    const pr = prior[p.name] || { paid: 0, pending: 0 };
    p.alreadyPaid = pr.paid;
    p.alreadyPending = pr.pending;
    p.diff = round2(p.charge - pr.paid - pr.pending); // >0 falta cobrar, <0 hay que devolver
  });
  return split;
}

function previewBill(ss, body) {
  const split = computeBillSplit(body, getRegistryRows(ss));
  attachPriorCharges(split, priorChargesForBill(ss, split.tag, body.manualPaid));
  // Pista: pagos del mismo tipo anotados a mano (sin etiqueta) desde que
  // empezó el período — probablemente ya pagaron parte de esta cuenta.
  const startDay = toDayNum(split.start);
  const hints = {};
  allRows(ss, 'Tenants').forEach(function (r) {
    if (r['Type'] !== split.type || !r['Tenant'] || r['Payment Method'] === 'Pending') return;
    if (String(r['Detail'] || '').indexOf('[') !== -1) return; // ya tiene etiqueta
    const d = toDayNum(r['Date']);
    if (d == null || d < startDay) return;
    hints[r['Tenant']] = hints[r['Tenant']] || [];
    hints[r['Tenant']].push({ date: dayNumToDisplay(d, true), amount: Number(r['Amount']) || 0, detail: r['Detail'] || '' });
  });
  split.people.forEach(function (p) { if (!p.isOwner && hints[p.name]) p.untaggedPayments = hints[p.name]; });
  return split;
}

// Guarda: (1) el gasto en Expenses, si se pide; (2) por cada arrendatario,
// la diferencia entre lo que le toca y lo que ya tiene anotado de esta
// cuenta — cobro pendiente si falta, devolución pendiente (monto negativo)
// si pagó de más.
function saveBill(ss, body) {
  const split = previewBill(ss, body);
  const created = [];
  if (body.registerExpense !== false) {
    appendRow(ss, 'Expenses', {
      'Date': body.paidDate || new Date().toISOString().slice(0, 10),
      'Amount': split.amount,
      'Payment Method': body.paymentMethod || '',
      'Type': split.type,
      'Detail': (body.detail ? body.detail + ' ' : '') + split.tag
    });
    created.push({ sheet: 'Expenses', amount: split.amount });
  }
  const period = dayNumToDisplay(toDayNum(split.start), true) + ' al ' +
                 dayNumToDisplay(toDayNum(split.end), true);
  split.people.forEach(function (p) {
    if (p.isOwner || !p.diff) return;
    const isRefund = p.diff < 0;
    const hadSomething = p.alreadyPaid || p.alreadyPending;
    const label = isRefund ? 'Devolución' : (hadSomething ? 'Cobro extra' : 'Pendiente');
    appendRow(ss, 'Tenants', {
      'Date': body.paidDate || new Date().toISOString().slice(0, 10),
      'Amount': p.diff,
      'Payment Method': 'Pending',
      'Type': split.type,
      'Detail': label + ': ' + split.typeLabel + ' ' + period + ' (le toca $' + p.charge.toFixed(2) + ') ' + split.tag,
      'Tenant': p.name,
      'Room': p.room ? String(ROOM_TO_NUMBER[p.room] || '') : ''
    });
    created.push({ sheet: 'Tenants', tenant: p.name, amount: p.diff, pending: true, refund: isRefund });
  });
  return { split: split, created: created };
}

// ================================================================
// PDF POR ARRENDATARIO
// ================================================================
// Junta una o varias cuentas ya calculadas y arma, para UN arrendatario, un
// documento en español: quién vivía en la casa, costo por día, tramos, lo
// que ya pagó y el total. Se convierte a PDF y se guarda en una carpeta
// privada de Drive.

const PDF_FOLDER_NAME = '10 Smiths Avenue - Cuentas (PDF)';
const MES_CORTO = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

function fechaEs(iso, withYear) {
  const p = String(iso).split('-');
  return Number(p[2]) + ' ' + MES_CORTO[Number(p[1]) - 1] + (withYear ? ' ' + p[0] : '');
}
function moneyEn(n) {
  const v = Math.abs(round2(n)).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (n < 0 ? '-$' : '$') + v;
}
function escHtml(v) {
  return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
function displayName(name, persons) { return name + (persons === 2 ? ' (pareja)' : ''); }

function buildStatement(ss, tenant, bills) {
  if (!bills || !bills.length) throw new Error('No hay cuentas para el resumen.');
  const items = [];
  bills.forEach(function (b) {
    const split = previewBill(ss, b);
    const me = split.people.filter(function (p) { return p.name === tenant; })[0];
    if (!me) return; // no vivía en la casa en ese período
    items.push({ split: split, me: me });
  });
  if (!items.length) throw new Error(tenant + ' no vivía en la casa en el período de esas cuentas.');

  // Quién vivía: la unión de las personas de todas las cuentas.
  let minDay = Infinity, maxDay = -Infinity;
  const residents = {};
  items.forEach(function (it) {
    minDay = Math.min(minDay, toDayNum(it.split.start));
    maxDay = Math.max(maxDay, toDayNum(it.split.end) - 1);
    it.split.people.forEach(function (p) {
      if (residents[p.name]) return;
      residents[p.name] = { name: p.name, persons: p.persons, mode: p.mode, isOwner: p.isOwner, inHouse: p.inHouse };
    });
  });
  const residentList = Object.keys(residents).map(function (k) {
    const r = residents[k];
    const from = r.isOwner ? minDay : Math.max(minDay, toDayNum(r.inHouse.from));
    const to = r.isOwner || !r.inHouse.to ? maxDay : Math.min(maxDay, toDayNum(r.inHouse.to));
    let when;
    if (from <= minDay && to >= maxDay) when = 'Todo el período';
    else if (from <= minDay) when = 'Hasta el ' + fechaEs(dayNumToIso(to));
    else if (to >= maxDay) when = 'Desde el ' + fechaEs(dayNumToIso(from));
    else when = 'Del ' + fechaEs(dayNumToIso(from)) + ' al ' + fechaEs(dayNumToIso(to));
    let note = '';
    if (r.mode === MODE_INCLUDED || r.mode === MODE_EXEMPT) note = 'Cuenta en el reparto; su parte la paga Nicolás';
    else if (r.mode === MODE_FIXED) note = 'Paga un monto fijo semanal (va a la luz)';
    return {
      name: displayName(r.name, r.persons), when: when, note: note, isMe: r.name === tenant,
      left: (from - minDay) / (maxDay - minDay + 1), width: (to - from + 1) / (maxDay - minDay + 1)
    };
  });

  let total = 0, paid = 0;
  const outItems = items.map(function (it) {
    total += it.me.charge;
    paid += it.me.alreadyPaid || 0;
    const tramos = it.split.tramos.map(function (t) {
      const mine = t.people.filter(function (p) { return p.name === tenant; })[0];
      return {
        from: t.from, to: t.to, days: t.days, cost: t.cost, splitPersons: t.splitPersons,
        fixedAmount: t.fixedAmount, myPersons: mine ? mine.persons : 0, myShare: mine ? mine.share : 0,
        myMode: mine ? mine.mode : ''
      };
    });
    // Los tramos se redondean uno por uno; el último con parte absorbe el
    // centavo de diferencia para que la suma calce con el total.
    const withShare = tramos.filter(function (t) { return t.myPersons; });
    if (withShare.length) {
      const others = withShare.slice(0, -1).reduce(function (s2, t) { return s2 + t.myShare; }, 0);
      withShare[withShare.length - 1].myShare = round2(it.me.share - others);
    }
    return {
      label: it.split.typeLabel, amount: it.split.amount, start: it.split.start, end: it.split.end,
      days: it.split.days, perDay: it.split.perDayExact,
      charge: it.me.charge, share: it.me.share, alreadyPaid: it.me.alreadyPaid || 0, note: it.me.note,
      tramos: tramos
    };
  });
  const person = items[0].me;
  return {
    tenant: tenant, displayName: displayName(tenant, person.persons), persons: person.persons,
    periodFrom: dayNumToIso(minDay), periodTo: dayNumToIso(maxDay),
    residents: residentList, items: outItems,
    total: round2(total), paid: round2(paid), balance: round2(total - paid),
    issued: new Date().toISOString().slice(0, 10)
  };
}

// HTML del documento. Estilos simples (tablas, sin flex/grid) porque el
// conversor de Google a PDF no entiende CSS moderno. Todo con prefijo .st
// para poder mostrarlo también dentro de la app sin afectar el resto.
function renderStatementHtml(d) {
  const C = { ink: '#1a1d1b', muted: '#6b6f69', line: '#e3e1d8', accent: '#0f6b52', soft: '#e6f2ec', me: '#0f6b52', other: '#c9d6cf', owe: '#9c3b1f' };
  const owes = d.balance > 0.005, back = d.balance < -0.005;
  let h = '';
  h += '<div class="st">';
  h += '<style>' +
    '.st{font-family:Arial,Helvetica,sans-serif;color:' + C.ink + ';font-size:11px;line-height:1.35;max-width:720px;margin:0 auto}' +
    '.st td,.st th,.st div{font-size:11px}' +
    '.st h1{font-size:21px;margin:0 0 2px;color:' + C.ink + '}' +
    '.st h2{font-size:13px;margin:12px 0 4px;color:' + C.accent + '}' +
    '.st .muted{color:' + C.muted + '}' +
    '.st table{border-collapse:collapse;width:100%}' +
    '.st .tbl th{font-size:10px;text-align:left;color:' + C.muted + ';font-weight:bold;padding:3px 6px;border-bottom:1px solid ' + C.line + '}' +
    '.st .tbl td{padding:3px 6px;border-bottom:1px solid ' + C.line + ';vertical-align:top}' +
    '.st .r{text-align:right;white-space:nowrap}' +
    '.st .tbl th.r{text-align:right}' +
    '.st .me td{background:' + C.soft + '}' +
    '.st .total{border:2px solid ' + C.accent + ';padding:10px 14px;margin-top:12px}' +
    '.st .total div.big{font-size:24px;font-weight:bold;color:' + (back ? C.accent : C.ink) + '}' +
    '.st .bar td{height:10px;padding:0}' +
    '.st .bill{border-top:2px solid ' + C.ink + ';margin-top:8px;padding-top:4px}' +
    '</style>';

  h += '<table><tr><td>' +
    '<div class="muted">10 Smiths Avenue, Redcliffe</div>' +
    '<h1>Cuentas de la casa</h1>' +
    '<div>Para: <b>' + escHtml(d.displayName) + '</b></div>' +
    '<div class="muted">Período: ' + fechaEs(d.periodFrom, true) + ' al ' + fechaEs(d.periodTo, true) + ' · Emitido el ' + fechaEs(d.issued, true) + '</div>' +
    '</td><td class="r" style="vertical-align:bottom">' +
    '<div class="total"><div class="muted">' + (owes ? 'Total a pagar' : back ? 'Te devolvemos' : 'Estás al día') + '</div>' +
    '<div class="big">' + (owes || back ? moneyEn(Math.abs(d.balance)) : '$0.00') + '</div></div>' +
    '</td></tr></table>';

  // Resumen
  h += '<h2>Resumen</h2><table class="tbl"><tr><th>Cuenta</th><th class="r">Te toca</th><th class="r">Ya pagaste</th><th class="r">Saldo</th></tr>';
  d.items.forEach(function (it) {
    h += '<tr><td><b>' + escHtml(it.label) + '</b> <span class="muted">' + fechaEs(it.start) + ' al ' + fechaEs(it.end) + '</span>' +
      (it.note ? '<br><span class="muted">' + escHtml(it.note) + '</span>' : '') + '</td>' +
      '<td class="r">' + moneyEn(it.charge) + '</td><td class="r">' + moneyEn(it.alreadyPaid) + '</td>' +
      '<td class="r"><b>' + moneyEn(it.charge - it.alreadyPaid) + '</b></td></tr>';
  });
  h += '<tr><td><b>Total</b></td><td class="r"><b>' + moneyEn(d.total) + '</b></td><td class="r"><b>' + moneyEn(d.paid) + '</b></td><td class="r"><b>' + moneyEn(d.balance) + '</b></td></tr></table>';
  if (d.items.some(function (it) { return it.charge - it.alreadyPaid < -0.005; })) h += '<div class="muted" style="margin-top:3px">Un saldo negativo es a tu favor: pagaste de más en esa cuenta y se descuenta del total.</div>';

  // Quién vivía
  h += '<h2>Quién vivía en la casa</h2><table class="tbl">';
  d.residents.forEach(function (r) {
    const l = Math.round(r.left * 1000) / 10, w = Math.max(1, Math.round(r.width * 1000) / 10);
    const rest = Math.max(0, Math.round((100 - l - w) * 10) / 10);
    h += '<tr' + (r.isMe ? ' class="me"' : '') + '><td style="width:38%"><b>' + escHtml(r.name) + '</b><br><span class="muted">' + escHtml(r.when) +
      (r.note ? ' · ' + escHtml(r.note) : '') + '</span></td><td style="vertical-align:middle">' +
      '<table class="bar"><tr>' + (l > 0 ? '<td style="width:' + l + '%"></td>' : '') +
      '<td style="width:' + w + '%;background:' + (r.isMe ? C.me : C.other) + '"></td>' +
      (rest > 0 ? '<td style="width:' + rest + '%"></td>' : '') + '</tr></table></td></tr>';
  });
  h += '<tr><td></td><td><table><tr><td class="muted" style="font-size:10px">' + fechaEs(d.periodFrom) + '</td><td class="muted r" style="font-size:10px">' + fechaEs(d.periodTo) + '</td></tr></table></td></tr></table>';

  // Detalle de cada cuenta
  h += '<h2>Cómo se calculó</h2>';
  h += '<div class="muted">Cada cuenta se divide por día. Cada día se reparte entre las personas que vivían en la casa (una pareja cuenta como 2).</div>';
  d.items.forEach(function (it) {
    h += '<div class="bill"><b>' + escHtml(it.label) + ': ' + moneyEn(it.amount) + '</b> del ' + fechaEs(it.start, true) + ' al ' + fechaEs(it.end, true) +
      ' = ' + it.days + ' días → <b>' + moneyEn(it.perDay) + ' por día</b></div>';
    h += '<table class="tbl"><tr><th>Tramo</th><th class="r">Días</th><th class="r">Costo</th><th class="r">Tu parte</th><th class="r">Te toca</th></tr>';
    it.tramos.forEach(function (t) {
      const part = t.myPersons ? (t.myPersons + ' de ' + t.splitPersons + ' personas') : 'No vivías aquí';
      const cost = moneyEn(t.cost) + (t.fixedAmount ? '<br><span class="muted">menos ' + moneyEn(t.fixedAmount) + ' monto fijo</span>' : '');
      h += '<tr><td>' + fechaEs(t.from) + ' al ' + fechaEs(t.to) + '</td><td class="r">' + t.days + '</td><td class="r">' + cost + '</td>' +
        '<td class="r">' + part + '</td><td class="r"><b>' + (t.myPersons ? moneyEn(t.myShare) : '—') + '</b></td></tr>';
    });
    h += '<tr><td colspan="4"><b>Total ' + escHtml(it.label.toLowerCase()) + '</b></td><td class="r"><b>' + moneyEn(it.share) + '</b></td></tr></table>';
  });
  h += '<div class="muted" style="margin-top:14px">El día de un cambio cuenta para el tramo nuevo. El último día de quien se va se le cobra a él. Cualquier duda, pregúntale a Nicolás.</div>';
  h += '</div>';
  return h;
}

// ================================================================
// REGISTRAR PAGOS ESCRIBIENDO + GOOGLE CALENDAR
// ================================================================
// 1) parsePaymentText: entiende "Ana pagó 600 de renta".
// 2) planPayment: con los datos ya claros (quién, cuánto, qué, cuándo) arma
//    el plan completo: período que cubre, fila a anotar, cobros pendientes
//    que se marcan pagados, evento de Calendar y recordatorio del próximo
//    pago. NO escribe nada.
// 3) savePayment: vuelve a armar el mismo plan y lo ejecuta. Los eventos de
//    Calendar solo se crean si Nicolás dejó marcada esa casilla al confirmar.
//
// Formato de Calendar copiado de los eventos que Nicolás crea a mano
// (calendarios "Room 1" / "Room 2"): evento de todo el día que cubre el
// período pagado, título = nombre del arrendatario (bond: "Nombre Bond"),
// descripción = "$600 rent transfer", sin color propio.

const PAY_KINDS = { Rent: 'Renta', Bills: 'Cuentas', Bond: 'Bond', Refund: 'Devolución', BondReturn: 'Devolución de bond' };
const MONTHS_EN_ES = { jan: 0, ene: 0, feb: 1, mar: 2, apr: 3, abr: 3, may: 4, jun: 5, jul: 6, aug: 7, ago: 7, sep: 8, oct: 9, nov: 10, dec: 11, dic: 11 };

function normTxt(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
}

function parsePaymentText(ss, text, todayIso) {
  const t = normTxt(text);
  const registry = getRegistryRows(ss);
  const guess = { warnings: [] };

  // Quién: el nombre de ficha que más palabras comparte con el texto
  // (prefiere a los activos). "Ana" -> Ana Pérez, "Ana y Beto" -> Ana y Beto.
  const words = t.split(/[^a-zñ]+/).filter(function (w) { return w.length >= 3; });
  let best = null, bestScore = 0;
  registry.forEach(function (r) {
    const parts = normTxt(r['Nombre']).split(/[^a-zñ]+/).filter(function (w) { return w.length >= 3; });
    let score = parts.filter(function (p) { return words.indexOf(p) !== -1; }).length;
    if (!score) return;
    if (r['Estado'] === 'Activo') score += 0.5;
    if (score > bestScore) { bestScore = score; best = r; }
  });
  if (best) guess.tenant = best['Nombre'];
  else guess.warnings.push('No reconocí el nombre. Elígelo de la lista.');

  // Qué
  if (/devolv|devoluc|reembols/.test(t) && /\bbond\b|garantia|deposito/.test(t)) guess.kind = 'BondReturn';
  else if (/devolv|devoluc|reembols/.test(t)) guess.kind = 'Refund';
  else if (/\bbond\b|garantia|deposito/.test(t)) guess.kind = 'Bond';
  else if (/cuenta|bills?\b|servicio|\bluz\b|\bgas\b|\bagua\b|internet|electric|water/.test(t)) guess.kind = 'Bills';
  else guess.kind = 'Rent';
  if (!/renta|rent\b|arriendo|alquiler|bond|garantia|deposito|cuenta|bill|servicio|luz|gas|agua|internet|devol|reembols/.test(t)) {
    guess.warnings.push('No dijiste de qué era el pago; supuse renta.');
  }

  // Cuánto: el primer número que no sea parte de una fecha.
  let noDates = t.replace(/\b\d{1,2}[\/-]\d{1,2}([\/-]\d{2,4})?\b/g, ' ');
  // Duración: "2 semanas", "una semana", "10 días", "una quincena", "un mes"
  // (un mes = 4 semanas). Ese número NO es el monto.
  const NUM_WORDS = { un: 1, una: 1, uno: 1, dos: 2, tres: 3, cuatro: 4, cinco: 5, seis: 6 };
  const dur = noDates.match(/\b(\d+|un|una|uno|dos|tres|cuatro|cinco|seis)\s+(semanas?|dias?|quincenas?|mes(?:es)?)\b/);
  if (dur) {
    const q = NUM_WORDS[dur[1]] || Number(dur[1]);
    const unit = dur[2];
    guess.durationDays = q * (/^semana/.test(unit) ? 7 : /^quincena/.test(unit) ? 14 : /^mes/.test(unit) ? 28 : 1);
    noDates = noDates.replace(dur[0], ' ');
  }
  const m = noDates.match(/\$?\s*(\d{1,3}(?:[.,]\d{3})+|\d+)(?:[.,](\d{1,2}))?(?!\d)/);
  if (m) guess.amount = Number(m[1].replace(/[.,]/g, '') + (m[2] ? '.' + m[2] : ''));

  // Cómo
  guess.method = /efectivo|cash|en mano/.test(t) ? 'Cash' : 'Transfer';

  // Cuándo
  let day = toDayNum(todayIso);
  if (/antes de ayer|anteayer/.test(t)) day -= 2;
  else if (/\bayer\b/.test(t)) day -= 1;
  const dm = t.match(/\b(\d{1,2})[\/-](\d{1,2})(?:[\/-](\d{2,4}))?\b/);
  if (dm) {
    const y = dm[3] ? (dm[3].length === 2 ? 2000 + Number(dm[3]) : Number(dm[3])) : Number(todayIso.slice(0, 4));
    day = Math.floor(Date.UTC(y, Number(dm[2]) - 1, Number(dm[1])) / 86400000);
  }
  guess.date = dayNumToIso(day);
  return guess;
}

// Lee el período de un "Detail" de renta: "20/09/26 to 03/10/26",
// "14/10 to 27/10", "10-10-26 to 23-10-26", "04 November to 17 November",
// "From 19 August to 15 September". Devuelve {from, to} en días o null.
function parsePeriodDetail(detail, rowDay) {
  const s = normTxt(detail);
  const rowYear = new Date(rowDay * 86400000).getUTCFullYear();
  const found = [];
  const re = /(\d{1,2})[\/-](\d{1,2})(?:[\/-](\d{2,4}))?|(\d{1,2})\s+([a-z]{3})[a-z]*/g;
  let m;
  while ((m = re.exec(s)) !== null) {
    let d, mo, y = null;
    if (m[1]) { d = +m[1]; mo = +m[2] - 1; if (m[3]) y = m[3].length === 2 ? 2000 + +m[3] : +m[3]; }
    else { if (!(m[5] in MONTHS_EN_ES)) continue; d = +m[4]; mo = MONTHS_EN_ES[m[5]]; }
    if (mo < 0 || mo > 11 || d < 1 || d > 31) continue;
    found.push({ d: d, mo: mo, y: y });
  }
  if (found.length < 2) return null;
  const toDay = function (f, refYear) { return Math.floor(Date.UTC(f.y || refYear, f.mo, f.d) / 86400000); };
  let from = toDay(found[0], rowYear);
  if (!found[0].y && from - rowDay > 200) from = toDay(found[0], rowYear - 1);
  let to = toDay(found[1], new Date(from * 86400000).getUTCFullYear());
  if (to < from) to = toDay(found[1], new Date(from * 86400000).getUTCFullYear() + 1);
  return { from: from, to: to };
}

function tenantRegistryRow(ss, name) {
  return getRegistryRows(ss).filter(function (r) { return r['Nombre'] === name; })[0] || null;
}

// Hasta qué día tiene pagada la renta (último día cubierto), o null.
function rentPaidUntil(ss, tenant) {
  let last = null;
  allRows(ss, 'Tenants').forEach(function (r) {
    if (r['Tenant'] !== tenant || r['Type'] !== 'Rent' || r['Payment Method'] === 'Pending') return;
    if (!(Number(r['Amount']) > 0)) return;
    const rowDay = toDayNum(r['Date']);
    if (rowDay == null) return;
    const p = parsePeriodDetail(r['Detail'], rowDay);
    if (p && (last == null || p.to > last)) last = p.to;
  });
  return last;
}

function pendingRows(ss, tenant, kind) {
  return allRows(ss, 'Tenants').filter(function (r) {
    if (r['Tenant'] !== tenant || r['Payment Method'] !== 'Pending') return false;
    if (r['Amount'] === '' || r['Amount'] == null) return false;
    const amt = Number(r['Amount']);
    if (kind === 'Bills') return BILL_TYPES.indexOf(r['Type']) !== -1 && amt > 0;
    if (kind === 'Refund') return amt < 0;
    if (kind === 'Bond') return r['Type'] === 'Bond Held' && amt > 0;
    if (kind === 'Rent') return r['Type'] === 'Rent' && amt > 0;
    return false;
  }).map(function (r) {
    return { row: r.__row, type: r['Type'], amount: Number(r['Amount']), detail: r['Detail'] || '', date: r['Date'] };
  });
}

function findCalendarForRoom(room) {
  const n = ROOM_TO_NUMBER[room];
  if (!n) return null;
  const cals = CalendarApp.getCalendarsByName('Room ' + n);
  return cals && cals.length ? cals[0] : null;
}

function planPayment(ss, p) {
  if (!p.tenant) throw new Error('Falta quién pagó.');
  const reg = tenantRegistryRow(ss, p.tenant);
  if (!reg) throw new Error('No existe la ficha de ' + p.tenant + '.');
  const kind = PAY_KINDS[p.kind] ? p.kind : 'Rent';
  const method = p.method === 'Cash' ? 'Cash' : 'Transfer';
  const dateDay = toDayNum(p.date) != null ? toDayNum(p.date) : toDayNum(new Date());
  const room = reg['Pieza'] || '';
  const roomNumber = room ? String(ROOM_TO_NUMBER[room] || '') : '';
  const rentWeek = Number(reg['Renta']) || 0;
  const plan = {
    tenant: p.tenant, room: room, kind: kind, kindLabel: PAY_KINDS[kind], method: method,
    date: dayNumToIso(dateDay), amount: p.amount != null && p.amount !== '' ? round2(Number(p.amount)) : null,
    warnings: [], newRows: [], markPaid: [], event: null, reminder: null
  };
  const methodTxt = method === 'Cash' ? 'cash' : 'transfer';

  if (kind === 'Rent') {
    if (!(rentWeek > 0)) throw new Error('La ficha de ' + p.tenant + ' no tiene renta semanal.');
    const durDays = Number(p.durationDays) || 0;
    if (!(plan.amount > 0) && durDays) {
      plan.amount = round2(rentWeek / 7 * durDays);
      plan.warnings.push('Monto calculado: ' + durDays + ' días a $' + rentWeek + '/semana = $' + plan.amount + '.');
    }
    if (!(plan.amount > 0)) throw new Error('Falta el monto de la renta.');
    if (reg['Estado'] && reg['Estado'] !== 'Activo') plan.warnings.push(p.tenant + ' figura como inactivo' + (reg['Fecha Salida'] ? ' (salió el ' + reg['Fecha Salida'] + ')' : '') + '. ¿Es la persona correcta?');
    const until = rentPaidUntil(ss, p.tenant);
    // ¿Hay una renta anotada como pendiente (ej. transferencia que aún no
    // llegaba)? Si el monto calza, este pago la marca como pagada.
    const pendRent = pendingRows(ss, p.tenant, 'Rent');
    const matchPend = pendRent.filter(function (r) { return Math.abs(r.amount - plan.amount) < 0.005; })[0] || null;
    const pendPeriod = matchPend ? parsePeriodDetail(matchPend.detail, toDayNum(matchPend.date) || dateDay) : null;
    if (pendRent.length && !matchPend) plan.warnings.push('Tiene renta pendiente de ' + pendRent.map(function (r) { return '$' + r.amount; }).join(', ') + ', pero este monto es distinto: se anota como pago aparte.');
    if (until == null && !p.periodFrom && !pendPeriod) plan.warnings.push('No encontré pagos de renta anteriores de ' + p.tenant + ': el período empieza en su fecha de entrada. Revísalo.');
    let from = p.periodFrom ? toDayNum(p.periodFrom) : pendPeriod ? pendPeriod.from : (until != null ? until + 1 : toDayNum(reg['Fecha Inicio']));
    if (!p.periodTo && pendPeriod && !p.periodFrom) p.periodTo = dayNumToIso(pendPeriod.to);
    if (from == null) from = dateDay;
    const days = plan.amount / (rentWeek / 7);
    const wholeDays = Math.round(days);
    if (Math.abs(days - wholeDays) > 0.01) plan.warnings.push('$' + plan.amount + ' no son días completos de renta ($' + rentWeek + '/semana = $' + round2(rentWeek / 7) + ' por día). Revisa el período.');
    let to = p.periodTo ? toDayNum(p.periodTo) : from + Math.max(1, wholeDays) - 1;
    plan.periodFrom = dayNumToIso(from); plan.periodTo = dayNumToIso(to);
    plan.paidUntilBefore = until != null ? dayNumToIso(until) : null;
    plan.days = to - from + 1;
    if (until != null && from > until + 1) plan.warnings.push('Hay ' + (from - until - 1) + ' días sin pagar entre su último pago (hasta el ' + dayNumToDisplay(until) + ') y este período.');
    if (reg['Fecha Salida'] && to > toDayNum(reg['Fecha Salida'])) plan.warnings.push('El período pasa de su fecha de salida (' + reg['Fecha Salida'] + ').');
    if (matchPend) {
      plan.markPaid.push(matchPend);
    } else {
      plan.newRows.push({
        'Date': plan.date, 'Amount': plan.amount, 'Payment Method': method, 'Type': 'Rent',
        'Detail': dayNumToDisplay(from, true) + ' - ' + dayNumToDisplay(to, true), 'Tenant': p.tenant, 'Room': roomNumber
      });
    }
    plan.event = { calendar: room ? 'Room ' + ROOM_TO_NUMBER[room] : null, title: p.tenant, start: plan.periodFrom, end: plan.periodTo,
      description: '$' + plan.amount + ' rent ' + methodTxt };
    const next = to + 1;
    const freq = String(reg['Frecuencia'] || '');
    plan.reminder = { calendar: plan.event.calendar, title: 'Cobrar renta: ' + p.tenant, date: dayNumToIso(next),
      description: 'Renta pagada hasta el ' + dayNumToDisplay(to) + '. Próximo pago' + (freq ? ' (' + freq.toLowerCase() + ')' : '') + ': $' + round2(rentWeek * (freq === 'Quincenal' ? 2 : freq === 'Mensual' ? 4 : 1)) + '.' };

  } else if (kind === 'BondReturn') {
    const b = bondInfo(allRows(ss, 'Tenants'), reg);
    let amount = plan.amount != null ? Math.abs(plan.amount) : null;
    if (amount == null) {
      amount = b.held;
      if (!(amount > 0)) throw new Error(p.tenant + ' no tiene bond retenido. Escribe el monto.');
      plan.warnings.push('No dijiste el monto: usé todo el bond retenido ($' + amount + ').');
    }
    if (amount > b.held + 0.005) plan.warnings.push('Es más que el bond retenido ($' + b.held + ').');
    plan.amount = round2(-amount);
    plan.newRows.push({
      'Date': plan.date, 'Amount': round2(-amount), 'Payment Method': method, 'Type': 'Bond Returned',
      'Detail': 'Bond devuelto a ' + p.tenant, 'Tenant': p.tenant, 'Room': roomNumber
    });
    plan.bondStatusAfter = amount >= b.held - 0.005 ? 'Devuelto' : null;
    plan.bondHeldAfter = round2(b.held - amount);

  } else if (kind === 'Bills' || kind === 'Refund' || kind === 'Bond') {
    const pend = pendingRows(ss, p.tenant, kind);
    const sign = kind === 'Refund' ? -1 : 1;
    let amount = plan.amount != null ? Math.abs(plan.amount) : null;
    if (amount == null && kind === 'Bond' && Number(p.durationDays) && rentWeek > 0) {
      amount = round2(rentWeek / 7 * Number(p.durationDays));
      plan.warnings.push('Monto calculado: ' + p.durationDays + ' días de renta = $' + amount + '.');
    }
    if (amount == null) {
      amount = Math.abs(pend.reduce(function (s, r) { return s + r.amount; }, 0));
      if (!amount) throw new Error('Falta el monto (' + p.tenant + ' no tiene ' + PAY_KINDS[kind].toLowerCase() + ' pendiente).');
      plan.warnings.push('No dijiste el monto: usé el total pendiente.');
    }
    plan.amount = round2(amount * sign);
    // Se marcan pagados los pendientes (del más viejo al más nuevo) que
    // alcancen completos con el monto. Lo que sobre se anota aparte.
    let left = round2(amount);
    pend.forEach(function (r) {
      const a = Math.abs(r.amount);
      if (a <= left + 0.005) { plan.markPaid.push(r); left = round2(left - a); }
    });
    if (left > 0.005) {
      const type = kind === 'Bond' ? 'Bond Held' : kind === 'Refund' ? 'Refund' : (p.billType && BILL_TYPES.indexOf(p.billType) !== -1 ? p.billType : 'Other');
      plan.newRows.push({
        'Date': plan.date, 'Amount': round2(left * sign), 'Payment Method': method, 'Type': type,
        'Detail': kind === 'Bond' ? 'Bond recibido' : kind === 'Refund' ? 'Devolución a ' + p.tenant : 'Pago de cuentas',
        'Tenant': p.tenant, 'Room': roomNumber
      });
      if (pend.length) plan.warnings.push('Sobran $' + left + ' después de cubrir lo pendiente; se anotan como pago aparte.');
    }
    const pendLeft = pend.filter(function (r) { return plan.markPaid.indexOf(r) === -1; });
    if (pendLeft.length) plan.warnings.push('Quedan ' + pendLeft.length + ' pendiente(s) sin cubrir por $' + round2(Math.abs(pendLeft.reduce(function (s, r) { return s + r.amount; }, 0))) + '.');
    if (kind === 'Bond') {
      plan.event = { calendar: room ? 'Room ' + ROOM_TO_NUMBER[room] : null, title: p.tenant + ' Bond',
        start: plan.date, end: plan.date, description: '$' + round2(amount) + ' bond ' + methodTxt, optional: true };
    }
  }
  return plan;
}

function savePayment(ss, p) {
  const plan = planPayment(ss, p);
  const created = [];
  const tenantsSheet = ss.getSheetByName('Tenants');
  const headerRow = findHeaderRow(tenantsSheet);
  const lastCol = Math.max(tenantsSheet.getLastColumn(), 1);
  const headers = tenantsSheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  const methodIdx = headers.indexOf('Payment Method'), detailIdx = headers.indexOf('Detail'), dateIdx = headers.indexOf('Date');
  plan.markPaid.forEach(function (r) {
    tenantsSheet.getRange(r.row, methodIdx + 1).setValue(plan.method);
    // La fila pendiente pasa a tener la fecha real del pago (una cuota sin
    // fecha, o un cobro creado el día que llegó la cuenta).
    tenantsSheet.getRange(r.row, dateIdx + 1).setValue(formatIsoDate(plan.date, DATE_FORMAT['Tenants']));
    // "pagado el ..." va al FINAL (antes de la etiqueta [..] si la hay), para
    // no romper la lectura del período, que toma las primeras fechas.
    const dm = String(r.detail).match(/^([\s\S]*?)(\s*\[[^\]]*\])?$/);
    tenantsSheet.getRange(r.row, detailIdx + 1).setValue(dm[1] + ' · pagado el ' + dayNumToDisplay(toDayNum(plan.date), true) + (dm[2] || ''));
    created.push({ sheet: 'Tenants', row: r.row, markedPaid: true, amount: r.amount });
  });
  plan.newRows.forEach(function (row) {
    appendRow(ss, 'Tenants', row);
    created.push({ sheet: 'Tenants', amount: row['Amount'], tenant: plan.tenant });
  });
  if (plan.bondStatusAfter) {
    const regSheet = ensureRegistrySheet(ss);
    ensureRegistryColumns(regSheet);
    upsertRegistryRow(regSheet, plan.tenant, { 'Bond Estado': plan.bondStatusAfter });
    created.push({ sheet: 'Arrendatarios', tenant: plan.tenant, bondStatus: plan.bondStatusAfter });
  }
  const makeDate = function (iso) { const a = iso.split('-'); return new Date(+a[0], +a[1] - 1, +a[2]); };
  const addEvent = function (ev, title, start, endInclusive, description) {
    const cal = findCalendarForRoom(plan.room);
    if (!cal) throw new Error('No encontré el calendario "' + ev.calendar + '".');
    const endExcl = makeDate(dayNumToIso(toDayNum(endInclusive) + 1));
    const e = cal.createAllDayEvent(title, makeDate(start), endExcl, { description: description });
    try { e.setTransparency(CalendarApp.EventTransparency.TRANSPARENT); } catch (err) { /* "libre", como los de Nicolás */ }
    return e.getId();
  };
  if (p.createEvent && plan.event) {
    created.push({ calendar: plan.event.calendar, eventId: addEvent(plan.event, plan.event.title, plan.event.start, plan.event.end, plan.event.description) });
  }
  if (p.createReminder && plan.reminder) {
    created.push({ calendar: plan.reminder.calendar, reminderId: addEvent(plan.reminder, plan.reminder.title, plan.reminder.date, plan.reminder.date, plan.reminder.description) });
  }
  return { plan: plan, created: created };
}

// ================================================================
// AUTOMATIZACIÓN: RENTA AL LANDLORD
// ================================================================
// El banco de Nicolás paga $1.600 al landlord cada 2 semanas, los martes a
// las 7 am (hora de Perth). Un activador corre TODOS los martes a esa hora;
// solo anota el pago si pasaron 14 días (o un múltiplo) desde el último
// pago de renta anotado en "To Landlord", y nunca dos veces el mismo día.
// Se instala una sola vez ejecutando instalarAutomatizaciones() en el editor.

const LANDLORD_RENT_AMOUNT = 1600;
const LANDLORD_EVERY_DAYS = 14;

function autoLandlordRent() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    console.log(JSON.stringify(landlordAutoPay(ss, today, false)));
  } finally {
    lock.releaseLock();
  }
}

function landlordAutoPay(ss, todayIso, dryRun) {
  const today = toDayNum(todayIso);
  const rows = allRows(ss, 'To Landlord').filter(function (r) {
    return r['Type'] === 'Rent' && r['Amount'] !== '' && r['Amount'] != null;
  });
  const days = rows.map(function (r) { return toDayNum(r['Date']); }).filter(function (d) { return d != null; });
  if (!days.length) return { done: false, reason: 'No hay pagos de renta anteriores para saber el ciclo.' };
  const last = Math.max.apply(null, days);
  if (days.indexOf(today) !== -1) return { done: false, reason: 'Ya está anotado el pago de hoy.' };
  if (today < last) return { done: false, reason: 'Hay un pago anotado con fecha futura (' + dayNumToDisplay(last) + ').' };
  if ((today - last) % LANDLORD_EVERY_DAYS !== 0) return { done: false, reason: 'Hoy no toca (el último fue el ' + dayNumToDisplay(last) + ').' };
  const row = {
    'Date': todayIso, 'Amount': LANDLORD_RENT_AMOUNT, 'Payment Method': 'Transfer', 'Type': 'Rent',
    'Detail': dayNumToDisplay(today) + ' - ' + dayNumToDisplay(today + LANDLORD_EVERY_DAYS - 1) + ' (automático)'
  };
  const out = { done: !dryRun, row: row };
  if (today - last > LANDLORD_EVERY_DAYS) out.warning = 'Faltan pagos anotados entre el ' + dayNumToDisplay(last) + ' y hoy.';
  if (!dryRun) appendRow(ss, 'To Landlord', row);
  return out;
}

// Ejecutar UNA vez desde el editor de Apps Script (y aceptar permisos).
// Borra activadores viejos de esta misma función para no duplicar.
function instalarAutomatizaciones() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'autoLandlordRent') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('autoLandlordRent').timeBased()
    .onWeekDay(ScriptApp.WeekDay.TUESDAY).atHour(7).inTimezone('Australia/Perth').create();
  const msg = 'Listo: renta al landlord se anota sola los martes a las 7 am (Perth), cada 2 semanas.';
  console.log(msg);
  return msg;
}

// ================================================================
// RESUMEN LATERAL DE LA HOJA "Tenants" (columnas J a P)
// ================================================================
// Antes tenía fórmulas para 4 personas. Esto lo reescribe con UNA fila por
// cada ficha de Arrendatarios, con fórmulas SUMIFS (se actualizan solas).
// Solo se ejecuta cuando Nicolás lo aprueba (parte 5, arreglos).
function rebuildTenantsSideTable(ss, dryRun) {
  const sheet = ss.getSheetByName('Tenants');
  const headerRow = findHeaderRow(sheet);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  const firstTenant = headers.indexOf('Tenant');
  const sideTenant = headers.indexOf('Tenant', firstTenant + 1);
  if (sideTenant === -1) throw new Error('No encontré la segunda columna "Tenant" en la hoja Tenants.');
  const col = function (name) { const i = headers.indexOf(name); return i === -1 ? null : columnLetter(i + 1); };
  const A = col('Amount'), PM = col('Payment Method'), TY = col('Type'), TE = columnLetter(firstTenant + 1);
  const names = getRegistryRows(ss).map(function (r) { return r['Nombre']; });
  const sumifs = function (cellRef, extra) {
    return 'SUMIFS($' + A + ':$' + A + ',$' + TE + ':$' + TE + ',' + cellRef + ',$' + PM + ':$' + PM + ',"<>Pending"' + extra + ')';
  };
  const out = names.map(function (n, i) {
    const r = headerRow + 1 + i;
    const ref = columnLetter(sideTenant + 1) + r;
    const typeF = function (ty) { return '=' + sumifs(ref, ',$' + TY + ':$' + TY + ',"' + ty + '"'); };
    return [n,
      typeF('Rent'),
      '=' + sumifs(ref, ',$' + TY + ':$' + TY + ',"Bond Held"') + '+' + sumifs(ref, ',$' + TY + ':$' + TY + ',"Bond Returned"') +
        '-SUMIFS($' + A + ':$' + A + ',$' + TE + ':$' + TE + ',' + ref + ',$' + PM + ':$' + PM + ',"Bond")',
      typeF('Internet'), typeF('Water'), typeF('Electricity'), typeF('Gas')];
  });
  const before = sheet.getRange(headerRow + 1, sideTenant + 1, Math.max(out.length, 10), 7).getValues();
  if (!dryRun) {
    // Limpia lo viejo (hasta 10 filas o las que haya) y escribe lo nuevo.
    sheet.getRange(headerRow + 1, sideTenant + 1, Math.max(out.length, 10), 7).setValues(
      before.map(function () { return ['', '', '', '', '', '', '']; }));
    sheet.getRange(headerRow + 1, sideTenant + 1, out.length, 7).setValues(out);
  }
  return { before: before, after: out };
}

function columnLetter(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function getPdfFolder() {
  const it = DriveApp.getFoldersByName(PDF_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(PDF_FOLDER_NAME);
}

function statementPdf(ss, body) {
  const data = buildStatement(ss, body.tenant, body.bills);
  const html = renderStatementHtml(data);
  const out = { html: html, data: data };
  if (body.previewOnly) return out;
  const fileName = 'Cuentas ' + data.tenant + ' ' + data.periodFrom + ' a ' + data.periodTo + '.pdf';
  const page = '<html><head><meta charset="utf-8"></head><body style="margin:24px">' + html + '</body></html>';
  const pdf = Utilities.newBlob(page, 'text/html', fileName.replace('.pdf', '.html')).getAs('application/pdf').setName(fileName);
  const file = getPdfFolder().createFile(pdf);
  out.fileName = fileName;
  out.url = file.getUrl();
  out.base64 = Utilities.base64Encode(pdf.getBytes());
  return out;
}

// ---------- archivos (foto de ID / comprobante de ingreso) ----------

// Los archivos quedan en una carpeta de Drive SIN compartir — visibles solo
// para tu cuenta de Google, igual que cualquier archivo tuyo por defecto.
function getDocsFolder() {
  const it = DriveApp.getFoldersByName(DOCS_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(DOCS_FOLDER_NAME);
}

function saveUploadedFile(fileObj, namePrefix) {
  const bytes = Utilities.base64Decode(fileObj.base64);
  const blob = Utilities.newBlob(bytes, fileObj.mimeType || 'image/jpeg', namePrefix + ' - ' + (fileObj.filename || 'archivo'));
  const file = getDocsFolder().createFile(blob);
  return file.getUrl();
}

/**
 * Junta todos los movimientos reales (sin las filas futuras vacías de
 * "To Landlord") y arma los totales para el dashboard: cuánto se le ha
 * pagado al arrendador, cuánto se ha gastado en la casa (por tipo), cuánto
 * ha pagado/debe cada inquilino, lo mismo por pieza, y además LEE tal cual
 * (sin recalcular) los totales automáticos que ya existen en tu planilla.
 */
function computeSummary(ss) {
  const expenses = allRows(ss, 'Expenses').filter(function (r) { return r['Amount'] !== '' && r['Amount'] != null; });
  const tenantRows = allRows(ss, 'Tenants').filter(function (r) { return r['Amount'] !== '' && r['Amount'] != null; });
  const landlordRows = allRows(ss, 'To Landlord').filter(function (r) { return r['Amount'] !== '' && r['Amount'] != null; });

  const expenseTotal = sumField(expenses, 'Amount');
  const expenseByType = sumByKey(expenses, 'Type', 'Amount');

  const landlordTotal = sumField(landlordRows, 'Amount');
  const landlordByType = sumByKey(landlordRows, 'Type', 'Amount');

  const paidByTenant = {};
  const pendingByTenant = {};
  const byTypePerTenant = {};
  // Igual que byTypePerTenant pero SOLO lo efectivamente pagado (no lo
  // pendiente) — es lo que se muestra en el resumen por arrendatario.
  const paidByTypePerTenant = {};
  // Lo mismo pero sumado entre todos los arrendatarios (ej: renta total
  // pagada por los tenants de la casa, para la pestaña Landlord).
  const paidByType = {};
  const utilityChargedToTenants = { Internet: 0, Water: 0, Electricity: 0, Gas: 0 };
  // Solo movimientos YA PAGADOS (no pendientes) — "cuánto me ha dado" cada
  // pieza, no cuánto le falta por pagar.
  const byRoom = {};

  tenantRows.forEach(function (r) {
    const tenant = r['Tenant'];
    const amt = Number(r['Amount']) || 0;
    const type = r['Type'] || 'Other';
    const isPending = r['Payment Method'] === 'Pending';

    if (tenant) {
      byTypePerTenant[tenant] = byTypePerTenant[tenant] || {};
      byTypePerTenant[tenant][type] = round2((byTypePerTenant[tenant][type] || 0) + amt);

      if (isPending) {
        pendingByTenant[tenant] = round2((pendingByTenant[tenant] || 0) + amt);
      } else {
        paidByTenant[tenant] = round2((paidByTenant[tenant] || 0) + amt);
        paidByTypePerTenant[tenant] = paidByTypePerTenant[tenant] || {};
        paidByTypePerTenant[tenant][type] = round2((paidByTypePerTenant[tenant][type] || 0) + amt);
        paidByType[type] = round2((paidByType[type] || 0) + amt);
      }
    }

    if (utilityChargedToTenants.hasOwnProperty(type)) {
      utilityChargedToTenants[type] = round2(utilityChargedToTenants[type] + amt);
    }

    if (!isPending) {
      const roomLabel = NUMBER_TO_ROOM_LABEL[r['Room']] || (r['Room'] ? ('Pieza ' + r['Room']) : 'Sin pieza asignada');
      byRoom[roomLabel] = byRoom[roomLabel] || { total: 0, byType: {} };
      byRoom[roomLabel].total = round2(byRoom[roomLabel].total + amt);
      byRoom[roomLabel].byType[type] = round2((byRoom[roomLabel].byType[type] || 0) + amt);
    }
  });

  const totalPaidByTenants = round2(sumValues(paidByTenant));
  const totalPendingFromTenants = round2(sumValues(pendingByTenant));

  const expensesSheet = ss.getSheetByName('Expenses');
  const expensesAutoTotals = expensesSheet
    ? readSideTotals(expensesSheet, ['House', 'Internet', 'Water', 'Electricity', 'Gas', 'Total'])
    : {};

  const tenantsSheet = ss.getSheetByName('Tenants');
  const tenantsSnapshot = tenantsSheet ? readTenantsSideSnapshot(tenantsSheet) : null;

  const landlordSheet = ss.getSheetByName('To Landlord');
  const rentPaidFromNicoNote = landlordSheet ? readLandlordManualNote(landlordSheet, 'Rent Paid from Nico') : null;

  // "Rent Paid from Nico" = renta que Nico le paga al arrendador MENOS la
  // renta que los arrendatarios ya le pagaron a él — confirmado por
  // Nicolás: es literalmente la fórmula J2-J3 de su hoja "To Landlord".
  // Antes solo se leía como nota manual (se desactualizaba); ahora se
  // calcula en vivo con los mismos totales que ya arma este resumen.
  const rentPaidFromNico = round2((landlordByType['Rent'] || 0) - (paidByType['Rent'] || 0));

  const registryRows = getRegistryRows(ss);

  return {
    landlord: {
      total: round2(landlordTotal), byType: landlordByType, expected: computeLandlordExpected(landlordRows),
      rentPaidFromNico: rentPaidFromNico,
      rentPaidFromNicoNote: rentPaidFromNicoNote
    },
    expenses: { total: round2(expenseTotal), byType: expenseByType },
    tenants: {
      paidByTenant: paidByTenant,
      pendingByTenant: pendingByTenant,
      byTypePerTenant: byTypePerTenant,
      paidByTypePerTenant: paidByTypePerTenant,
      paidByType: paidByType,
      totalPaid: totalPaidByTenants,
      totalPending: totalPendingFromTenants
    },
    bond: computeBond(tenantRows, registryRows),
    utilityChargedToTenants: utilityChargedToTenants,
    byRoom: byRoom,
    registry: registryRows,
    tenantStatus: computeTenantStatus(ss, tenantRows, registryRows),
    // Tal cual están en tu Excel — no recalculados por esta app.
    autoTotals: {
      expenses: expensesAutoTotals,
      tenantsSideSnapshot: tenantsSnapshot
    },
    bigPicture: {
      cobradoATenants: totalPaidByTenants,
      pagadoALandlord: round2(landlordTotal),
      gastadoEnCasa: round2(expenseTotal),
      // Incluye bond de ambos lados (recibido de tenants, pagado al
      // arrendador) — se deja solo por si algo más lo usa. El KPI del
      // Dashboard usa gastoPropioSinBond.
      margenNeto: round2(totalPaidByTenants - landlordTotal - expenseTotal),
      // Cuánto ha puesto Nicolás de su bolsillo: la renta que él le paga al
      // arrendador (sin bond) más los gastos de la casa, menos lo que los
      // arrendatarios YA LE HAN PAGADO A ÉL por servicios/cuentas (luz,
      // agua, gas, internet — sin contar renta, sin contar bond, y sin
      // contar lo pendiente de cobrar). A propósito NO resta la renta que
      // cobra de los arrendatarios — eso es aparte, esto es solo cuánto le
      // cuesta a él la operación de la casa. Confirmado por Nicolás.
      gastoPropioSinBond: round2(
        (landlordByType['Rent'] || 0) + expenseTotal -
        ((paidByType['Electricity'] || 0) + (paidByType['Water'] || 0) +
         (paidByType['Internet'] || 0) + (paidByType['Gas'] || 0))
      )
    }
  };
}

// ---------- bond ----------
// "Bond Monto" de la ficha = monto ACORDADO. Lo que de verdad entró sale de
// los movimientos:
//   + "Bond Held" pagado (no Pending)            -> bond recibido
//   · "Bond Held" Pending                        -> cuota por cobrar (con o sin fecha)
//   - "Bond Returned" (monto negativo)           -> bond devuelto
//   - pagos con Método "Bond" (ej. renta)        -> bond usado como renta
// Estado (columna "Bond Estado" de la ficha, o calculado si está vacía):
//   Retenido | Devuelto | Usado | Quedado (Nicolás se quedó con él).
const BOND_STATES = ['Retenido', 'Devuelto', 'Usado', 'Quedado'];

function bondInfo(tenantRows, reg) {
  const name = reg['Nombre'];
  let paid = 0, returned = 0, used = 0;
  const pending = [];
  tenantRows.forEach(function (r) {
    if (r['Tenant'] !== name || r['Amount'] === '' || r['Amount'] == null) return;
    const amt = Number(r['Amount']) || 0;
    const isPending = r['Payment Method'] === 'Pending';
    if (r['Type'] === 'Bond Held') {
      if (isPending) pending.push({ amount: amt, date: r['Date'] || null, row: r.__row });
      else paid += amt;
    } else if (r['Type'] === 'Bond Returned' && !isPending) {
      returned += Math.abs(amt);
    } else if (r['Payment Method'] === 'Bond') {
      used += amt;
    }
  });
  const net = round2(paid - returned - used);
  let status = String(reg['Bond Estado'] || '').trim();
  if (BOND_STATES.indexOf(status) === -1) {
    status = net > 0.005 ? 'Retenido' : paid > 0 ? (used > returned ? 'Usado' : 'Devuelto') : (pending.length ? 'Retenido' : '');
  }
  const kept = status === 'Quedado' ? net : 0;
  return {
    agreed: Number(reg['Bond Monto']) || 0, paid: round2(paid), returned: round2(returned), usedAsRent: round2(used),
    pending: pending, pendingTotal: round2(pending.reduce(function (s, p) { return s + p.amount; }, 0)),
    held: status === 'Quedado' ? 0 : net, kept: round2(kept), status: status
  };
}

// Para el dashboard: bond en mano por arrendatario.
function computeBond(tenantRows, registryRows) {
  const byTenant = {};
  let totalHeld = 0;
  registryRows.forEach(function (t) {
    const b = bondInfo(tenantRows, t);
    if (!b.paid && !b.pending.length && !b.agreed) return;
    byTenant[t['Nombre']] = b.held;
    totalHeld = round2(totalHeld + b.held);
  });
  return { totalHeld: totalHeld, byTenant: byTenant };
}

// Resumen de CADA arrendatario de la ficha (activos e inactivos, sin límite):
// renta pagada hasta qué fecha, cuentas pendientes y bond.
function computeTenantStatus(ss, tenantRows, registryRows) {
  const todayDay = toDayNum(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  return registryRows.map(function (t) {
    const name = t['Nombre'];
    const until = rentPaidUntil(ss, name);
    let billsPending = 0, credit = 0, rentPending = 0;
    const pendingItems = [], rentPendingItems = [];
    tenantRows.forEach(function (r) {
      if (r['Tenant'] !== name || r['Payment Method'] !== 'Pending' || r['Type'] === 'Bond Held') return;
      const amt = Number(r['Amount']) || 0;
      if (r['Type'] === 'Rent' && amt > 0) { rentPending += amt; rentPendingItems.push({ amount: amt, detail: r['Detail'] || '' }); return; }
      if (amt > 0) billsPending += amt; else credit += -amt;
      pendingItems.push({ type: r['Type'], amount: amt, detail: String(r['Detail'] || '').replace(/\s*\[[^\]]*\]$/, ''), date: r['Date'] });
    });
    const active = t['Estado'] === 'Activo';
    const salida = t['Fecha Salida'] ? toDayNum(t['Fecha Salida']) : null;
    // Atraso: solo para activos, contra hoy (o contra su salida si ya tiene fecha).
    const refDay = salida != null ? Math.min(todayDay, salida) : todayDay;
    const daysBehind = active && until != null && refDay > until ? refDay - until : 0;
    return {
      name: name, room: t['Pieza'] || '', active: active, persons: Number(t['Personas']) || 1,
      billMode: billModeOf(t), rentWeek: Number(t['Renta']) || 0, frequency: t['Frecuencia'] || '',
      startDate: t['Fecha Inicio'] || '', endDate: t['Fecha Salida'] || '',
      rentPaidUntil: until != null ? dayNumToIso(until) : null, daysBehind: daysBehind,
      billsPending: round2(billsPending), credit: round2(credit), pendingItems: pendingItems,
      rentPending: round2(rentPending), rentPendingItems: rentPendingItems,
      bond: bondInfo(tenantRows, t)
    };
  });
}

// Cuánto DEBERÍA llevar pagado Nicolás al arrendador según la tarifa fija
// ($1.600 cada 2 semanas), calculado desde la fecha del PRIMER PAGO DE
// RENTA (Type = "Rent") hasta hoy — no desde el primer pago de cualquier
// tipo, porque el primer pago real fue el bond (que no es parte de la
// tarifa recurrente) y eso adelantaba la fecha de inicio incorrectamente.
//
// Para cada pago de renta se usa la fecha de INICIO DEL PERÍODO que cubre
// (la primera fecha del "Detail", ej: "03/03/26 - 17/03/26") en vez de la
// fecha en que se hizo el pago, cuando se puede leer — así un pago
// adelantado (ej: pagado el 24/02 para el período que arranca el 03/03,
// que fue el primer pago real de renta de la casa) no ancla el cálculo
// antes de cuándo realmente empezó a correr la renta.
//
// El pago se hace por adelantado al INICIO de cada período de 2 semanas
// (no en cuotas diarias) — por eso esto es un ESCALÓN, no una rampa
// continua: se cuentan los períodos de 14 días que ya arrancaron desde el
// anchor (incluido el día 0) y el monto se queda fijo entre una fecha de
// pago y la siguiente. Confirmado por Nicolás: si ya pagó el período que
// arrancó el 1/09, lo esperado HOY debe seguir siendo ese mismo monto —
// no debe ir subiendo día a día hasta el próximo pago (14/09).
function computeLandlordExpected(landlordRows) {
  const rentRows = landlordRows.filter(function (r) { return r['Type'] === 'Rent'; });
  const dates = rentRows
    .map(function (r) { return extractPeriodStartDate(r['Detail']) || parseSheetDate(r['Date']); })
    .filter(function (d) { return d; });
  if (!dates.length) return null;
  const minDate = new Date(Math.min.apply(null, dates.map(function (d) { return d.getTime(); })));
  const today = new Date();
  const days = Math.max(0, Math.round((today.getTime() - minDate.getTime()) / 86400000));
  const periodsDue = Math.floor(days / 14) + 1;
  return {
    amount: round2(periodsDue * HOUSE_RENT_PER_WEEK * 2),
    sinceDate: Utilities.formatDate(minDate, Session.getScriptTimeZone(), 'dd/MM/yyyy')
  };
}

// Busca en TODA la hoja pares "etiqueta -> valor" (la etiqueta en una
// celda, el valor en la celda inmediatamente a la derecha) para las
// etiquetas dadas — así encuentra los totales automáticos de "Expenses"
// sin depender de en qué columna exacta estén.
//
// Ojo: "House"/"Internet"/"Water"/etc. también aparecen como texto en la
// columna "Type" de cada gasto, con el Detalle (texto) al lado — para no
// confundir eso con el total real, solo cuenta como match si la celda de
// al lado es un NÚMERO (el total real lo es; el detalle de un gasto no).
function readSideTotals(sheet, labels) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 2) return {};
  const grid = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const out = {};
  for (let r = 0; r < grid.length; r++) {
    for (let c = 0; c < grid[r].length - 1; c++) {
      const label = String(grid[r][c]).trim();
      if (labels.indexOf(label) !== -1 && typeof grid[r][c + 1] === 'number') {
        out[label] = grid[r][c + 1];
      }
    }
  }
  return out;
}

// "Tenants" tiene una segunda columna "Tenant" + Rent/Bond Held/Internet/
// Water/Electricity/Gas que tú vas anotando a mano de vez en cuando como
// resumen del Room 2 — se lee el último valor no vacío de esas columnas,
// tal cual está, y se etiqueta claramente como "lo que ya llevas anotado".
function readTenantsSideSnapshot(sheet) {
  const headerRow = findHeaderRow(sheet);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];

  let firstTenantIdx = -1, secondTenantIdx = -1;
  headers.forEach(function (h, i) {
    if (h === 'Tenant') {
      if (firstTenantIdx === -1) firstTenantIdx = i; else if (secondTenantIdx === -1) secondTenantIdx = i;
    }
  });
  if (secondTenantIdx === -1) return null;

  const lastRow = sheet.getLastRow();
  if (lastRow <= headerRow) return null;
  const data = sheet.getRange(headerRow + 1, 1, lastRow - headerRow, lastCol).getValues();

  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i][secondTenantIdx]) {
      const snap = { tenant: data[i][secondTenantIdx] };
      ['Rent', 'Bond Held', 'Internet', 'Water', 'Electricity', 'Gas'].forEach(function (label) {
        const idx = headers.indexOf(label);
        if (idx !== -1) snap[label] = data[i][idx];
      });
      return snap;
    }
  }
  return null;
}

// "To Landlord" tiene un par de columnas extra donde Nicolás anota a mano,
// de vez en cuando, algunas notas sueltas ("Rent Paid from Nico", "Room1",
// "Room2", etc. — cada una en SU PROPIA fila, no todas juntas). No sabemos
// en qué columna exacta cae el valor respecto a la etiqueta, así que se
// escanea la fila completa y se toma el número que esté inmediatamente al
// lado (izquierda o derecha) de la etiqueta buscada. Se lee TAL CUAL,
// nunca se recalcula — es una nota manual de Nicolás, no algo que la app
// sepa reproducir.
function readLandlordManualNote(sheet, label) {
  const headerRow = findHeaderRow(sheet);
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  if (lastRow <= headerRow) return null;
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  const dateIdx = headers.indexOf('Date');
  const data = sheet.getRange(headerRow + 1, 1, lastRow - headerRow, lastCol).getValues();

  for (let r = 0; r < data.length; r++) {
    const row = data[r];
    for (let c = 0; c < row.length; c++) {
      if (String(row[c]).trim() !== label) continue;
      const left = c > 0 ? row[c - 1] : null;
      const right = c < row.length - 1 ? row[c + 1] : null;
      const val = typeof left === 'number' ? left : (typeof right === 'number' ? right : null);
      if (val == null) continue;
      return { value: round2(val), date: dateIdx !== -1 ? formatDateValue(row[dateIdx]) : null };
    }
  }
  return null;
}

function formatDateValue(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  return v || null;
}

function sumField(rows, field) {
  return rows.reduce(function (s, r) { return s + (Number(r[field]) || 0); }, 0);
}

function sumByKey(rows, keyField, valField) {
  const out = {};
  rows.forEach(function (r) {
    const k = r[keyField] || 'Other';
    out[k] = round2((out[k] || 0) + (Number(r[valField]) || 0));
  });
  return out;
}

function sumValues(obj) {
  return Object.keys(obj).reduce(function (s, k) { return s + obj[k]; }, 0);
}

function allRows(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const headerRow = findHeaderRow(sheet);
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  if (lastRow <= headerRow) return [];
  const values = sheet.getRange(headerRow + 1, 1, lastRow - headerRow, lastCol).getValues();
  return values.map(function (row, i) {
    const obj = rowToObject(headers, row);
    obj.__row = headerRow + 1 + i; // fila real en la hoja — usada para editar/borrar
    return obj;
  });
}

// ---------- helpers ----------

/**
 * Las tres pestañas originales tienen filas en blanco / de definición ANTES
 * de la fila real de encabezados — no está en la fila 1 en ninguna de las
 * tres. Se busca la fila cuya primera celda diga exactamente "Date".
 */
function findHeaderRow(sheet) {
  const scanRows = Math.min(sheet.getLastRow(), 20);
  if (scanRows < 1) throw new Error('Pestaña vacía: ' + sheet.getName());
  const colA = sheet.getRange(1, 1, scanRows, 1).getValues();
  for (let i = 0; i < colA.length; i++) {
    if (String(colA[i][0]).trim() === 'Date') return i + 1; // 1-indexado
  }
  throw new Error('No se encontró la fila de encabezados ("Date" en columna A) en ' + sheet.getName());
}

// Formato de fecha que usa cada pestaña en sus filas existentes — se usa
// solo para ESCRIBIR una fecha consistente con lo que ya hay en la columna.
const DATE_FORMAT = {
  'Tenants': 'dd/MM/yy',
  'Expenses': 'dd/MM/yy',
  'To Landlord': 'dd/MM/yyyy'
};

function appendRow(ss, sheetName, valuesByHeader) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('No existe la pestaña: ' + sheetName);
  const headerRow = findHeaderRow(sheet);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];

  const values = Object.assign({}, valuesByHeader);
  if (values['Date']) {
    const fmt = DATE_FORMAT[sheetName] || 'dd/MM/yyyy';
    values['Date'] = formatIsoDate(values['Date'], fmt);
  }

  const dateColIdx = headers.indexOf('Date');
  const amountColIdx = headers.indexOf('Amount');

  // Si ya existe una fila para esta fecha con el monto vacío (el caso de
  // "To Landlord", que trae fechas futuras precargadas), se completa esa
  // fila en vez de agregar una nueva y duplicada.
  if (dateColIdx !== -1 && amountColIdx !== -1) {
    const lastRow = sheet.getLastRow();
    if (lastRow > headerRow) {
      const body = sheet.getRange(headerRow + 1, 1, lastRow - headerRow, lastCol).getValues();
      const wanted = normalizeDateForCompare(values['Date']);
      for (let i = 0; i < body.length; i++) {
        const cellDate = normalizeDateForCompare(body[i][dateColIdx]);
        const amountEmpty = body[i][amountColIdx] === '' || body[i][amountColIdx] === null;
        if (wanted && cellDate === wanted && amountEmpty) {
          const targetRow = headerRow + 1 + i;
          const seenFill = {};
          headers.forEach(function (h, c) {
            if (h && Object.prototype.hasOwnProperty.call(values, h) && !seenFill[h]) {
              seenFill[h] = true;
              sheet.getRange(targetRow, c + 1).setValue(values[h]);
            }
          });
          return;
        }
      }
    }
  }

  // "Tenants" repite el encabezado "Tenant" dos veces (la segunda es parte
  // del resumen lateral de Room 2, no del registro de este pago) — solo se
  // escribe en la PRIMERA columna que tenga cada nombre de encabezado.
  const seenWrite = {};
  const row = headers.map(function (h) {
    if (h && Object.prototype.hasOwnProperty.call(values, h) && !seenWrite[h]) {
      seenWrite[h] = true;
      return values[h];
    }
    return '';
  });
  sheet.appendRow(row);
}

// Verifica que la fila que llegó desde la app (identificada por número de
// fila, no por ID — estas pestañas no tienen columna ID) siga siendo la
// misma que el usuario vio en pantalla, comparando Amount/Date actuales
// contra lo que la app tenía cargado. Evita editar/borrar la fila
// equivocada si algo cambió el orden de las filas entre que se cargó la
// pantalla y que se guardó la edición.
function validateRecordRow(sheet, body) {
  const headerRow = findHeaderRow(sheet);
  const rowNum = Number(body.row);
  if (!rowNum || rowNum <= headerRow || rowNum > sheet.getLastRow()) {
    return { ok: false, error: 'Esa fila ya no existe — actualiza la pantalla e intenta de nuevo.' };
  }
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  if (body.expectedAmount != null || body.expectedDate) {
    const current = rowToObject(headers, sheet.getRange(rowNum, 1, 1, lastCol).getValues()[0]);
    const amountOk = body.expectedAmount == null || Number(current['Amount']) === Number(body.expectedAmount);
    const dateOk = !body.expectedDate || current['Date'] === body.expectedDate;
    if (!amountOk || !dateOk) {
      return { ok: false, error: 'Esa fila cambió desde que se cargó la pantalla — actualiza e intenta de nuevo.' };
    }
  }
  return { ok: true, rowNum: rowNum, headers: headers, lastCol: lastCol };
}

function editRecordRow(sheet, body) {
  const v = validateRecordRow(sheet, body);
  if (!v.ok) return v;

  const values = {};
  if (body.date) values['Date'] = formatIsoDate(body.date, DATE_FORMAT[sheet.getName()] || 'dd/MM/yyyy');
  if (body.amount != null && body.amount !== '') values['Amount'] = Number(body.amount);
  if (body.paymentMethod != null) values['Payment Method'] = body.paymentMethod;
  if (body.type != null) values['Type'] = body.type;
  if (body.detail != null) values['Detail'] = body.detail;
  if (body.tenant != null) values['Tenant'] = body.tenant;
  if (body.room != null) values['Room'] = body.room;

  // Igual que appendRow: "Tenants" repite "Tenant" dos veces — solo se
  // escribe en la PRIMERA columna con ese nombre, para no pisar el resumen
  // lateral de Room 2 que vive en la segunda.
  const seenWrite = {};
  v.headers.forEach(function (h, c) {
    if (h && Object.prototype.hasOwnProperty.call(values, h) && !seenWrite[h]) {
      seenWrite[h] = true;
      sheet.getRange(v.rowNum, c + 1).setValue(values[h]);
    }
  });
  return { ok: true };
}

// "Borrar" no elimina la fila (sheet.deleteRow correría el riesgo de
// arrastrar filas de abajo hacia arriba y, en "Tenants", de destruir datos
// del resumen lateral de Room 2 que vive en las mismas filas que el
// registro) — en vez de eso, VACÍA solo las columnas del registro. Las
// funciones de resumen ya ignoran filas con Amount vacío.
function clearRecordRow(sheet, body) {
  const v = validateRecordRow(sheet, body);
  if (!v.ok) return v;

  const clearable = ['Date', 'Amount', 'Payment Method', 'Type', 'Detail', 'Tenant', 'Room'];
  const seenWrite = {};
  v.headers.forEach(function (h, c) {
    if (h && clearable.indexOf(h) !== -1 && !seenWrite[h]) {
      seenWrite[h] = true;
      sheet.getRange(v.rowNum, c + 1).setValue('');
    }
  });
  return { ok: true };
}

// "2026-08-04" (input type=date) -> "04/08/2026" o "04/08/26" según fmt.
function formatIsoDate(isoStr, fmt) {
  const m = String(isoStr).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoStr;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return Utilities.formatDate(d, Session.getScriptTimeZone(), fmt);
}

// Convierte un valor de fecha (Date real de Sheets, o texto dd/mm/yy[yy])
// a una forma canónica "dd/mm/yyyy" para poder comparar sin importar si la
// pestaña usa año de 2 o 4 dígitos, o si la celda quedó como texto o Date.
function normalizeDateForCompare(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  }
  const s = String(value || '').trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
  if (!m) return null;
  const dd = m[1].padStart(2, '0');
  const mm = m[2].padStart(2, '0');
  const yyyy = m[3].length === 2 ? '20' + m[3] : m[3];
  return dd + '/' + mm + '/' + yyyy;
}

// Lee la fecha de inicio de un "Detail" con formato "dd/mm/yy[yy] - ..."
// (el período que cubre un pago de renta) — null si no tiene esa forma.
function extractPeriodStartDate(detail) {
  const firstToken = String(detail || '').split(/\s*-\s*/)[0].trim();
  return parseSheetDate(firstToken);
}

// Convierte un valor de fecha de la planilla (Date real, o texto
// dd/mm/yy[yy]) a un objeto Date de JS — para poder comparar/restar fechas.
// A diferencia de normalizeDateForCompare (que devuelve texto canónico para
// IGUALAR fechas), esta devuelve un Date real para poder calcular DÍAS
// TRANSCURRIDOS (usado en computeLandlordExpected).
function parseSheetDate(value) {
  if (value instanceof Date) return value;
  const s = String(value || '').trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
  if (!m) return null;
  const dd = Number(m[1]);
  const mm = Number(m[2]) - 1;
  const yyyy = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
  return new Date(yyyy, mm, dd);
}

function lastRows(ss, sheetName, n) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const headerRow = findHeaderRow(sheet);
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  if (lastRow <= headerRow) return [];
  const startRow = Math.max(headerRow + 1, lastRow - n + 1);
  const values = sheet.getRange(startRow, 1, lastRow - startRow + 1, lastCol).getValues();
  return values.map(function (row, i) {
    const obj = rowToObject(headers, row);
    obj.__row = startRow + i; // fila real en la hoja — usada para editar/borrar
    return obj;
  }).reverse();
}

// Se queda con la PRIMERA columna que tenga cada nombre de encabezado
// (necesario porque "Tenants" repite "Tenant" dos veces).
function rowToObject(headers, row) {
  const obj = {};
  headers.forEach(function (h, i) {
    if (h && !(h in obj)) obj[h] = row[i];
  });
  // Cualquier celda que haya quedado como Date real de Sheets (en vez del
  // texto que escribe esta app) — no solo "Date", también "Bond Fecha" /
  // "Fecha Inicio" del registro de arrendatarios — se normaliza a
  // dd/MM/yyyy. Si no, JSON.stringify la convierte en un timestamp completo
  // (con hora y zona) y la app debe mostrar solo día/mes/año.
  Object.keys(obj).forEach(function (k) {
    if (obj[k] instanceof Date) {
      obj[k] = Utilities.formatDate(obj[k], Session.getScriptTimeZone(), 'dd/MM/yyyy');
    }
  });
  return obj;
}

function requireFields(body, fields) {
  fields.forEach(function (f) {
    if (body[f] === undefined || body[f] === null || body[f] === '') {
      throw new Error('Falta el campo: ' + f);
    }
  });
}

function round2(n) { return Math.round(n * 100) / 100; }

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

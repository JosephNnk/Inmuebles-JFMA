const SHEET_ID = "1j-nl4B_6NRlfmk9vijof5dm6o2m9k4D6SF-VMlYKQro";
const SHEET_NAME = "Hoja 1";
const DB_SHEET_NAME = "Hoja 2";
const DRIVE_FOLDER = "Comprobantes_Pago_Inmuebles";

const MAX_FILE_BYTES = 5 * 1024 * 1024;
const ALLOWED_MIME_TYPES = ["application/pdf", "image/jpeg", "image/png"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("No se recibieron datos.");
    }

    const data = JSON.parse(e.postData.contents);

    const nombre = String(data.nombre || "").trim();
    const celular = String(data.celular || "").trim();
    const correo = String(data.correo || "").trim();
    const solicitud = String(data.solicitud || "").trim();
    let urlPago = String(data.urlPago || "").trim();

    if (!nombre || !celular || !correo || !solicitud) {
      throw new Error("Faltan campos obligatorios.");
    }

    if (data.comprobante && data.comprobanteMeta && data.comprobanteMeta.name) {
      const base64 =
        String(data.comprobante).split(",")[1] || String(data.comprobante);
      const bytes = Utilities.base64Decode(base64);

      if (bytes.length > MAX_FILE_BYTES) {
        throw new Error("El comprobante supera 5MB.");
      }

      const mimeType = data.comprobanteMeta.type || "application/octet-stream";
      if (ALLOWED_MIME_TYPES.indexOf(mimeType) === -1) {
        throw new Error("Tipo de comprobante no permitido.");
      }

      const folder = getOrCreateFolder_(DRIVE_FOLDER);
      const blob = Utilities.newBlob(
        bytes,
        mimeType,
        data.comprobanteMeta.name,
      );
      const file = folder.createFile(blob);
      file.setSharing(
        DriveApp.Access.ANYONE_WITH_LINK,
        DriveApp.Permission.VIEW,
      );
      urlPago = file.getUrl();
    }

    lock.waitLock(10000);

    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
    const targetRow = getFirstEmptyRow_(sheet);
    const nextId = getNextId_(sheet);

    sheet
      .getRange(targetRow, 1, 1, 7)
      .setValues([
        [nextId, new Date(), nombre, celular, correo, solicitud, urlPago],
      ]);

    return ContentService.createTextOutput(
      JSON.stringify({ ok: true }),
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, message: error.message }),
    ).setMimeType(ContentService.MimeType.JSON);
  } finally {
    try {
      lock.releaseLock();
    } catch (error) {}
  }
}

function getOrCreateFolder_(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(name);
}

function getFirstEmptyRow_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return 2;
  }
  const values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  for (let i = 0; i < values.length; i++) {
    const isEmpty = values[i].every((cell) => cell === "" || cell === null);
    if (isEmpty) {
      return i + 2;
    }
  }
  return lastRow + 1;
}

function getNextId_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return 1;
  }
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let max = 0;
  for (let i = 0; i < values.length; i++) {
    const val = Number(values[i][0]) || 0;
    if (val > max) {
      max = val;
    }
  }
  return max + 1;
}

function OBTENER_DATOS_CASAS(codigos, cantidad) {
  if (!codigos || !cantidad) {
    return "";
  }

  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(DB_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const lookup = new Map();

  for (let i = 1; i < data.length; i++) {
    const code = String(data[i][0] || "").trim();
    if (!code) {
      continue;
    }
    lookup.set(code, {
      telefono: String(data[i][1] || "").trim(),
      direccion: String(data[i][2] || "").trim(),
    });
  }

  const parts = String(codigos)
    .split(",")
    .map((item) => item.trim())
    .filter((item) => item);

  const limit = Math.max(0, Number(cantidad) || 0);
  const selected = parts.slice(0, limit);

  const results = selected.map((code) => {
    const found = lookup.get(code);
    if (!found) {
      return `${code}: sin datos`;
    }
    return `${found.direccion} - Tel ${found.telefono}`;
  });

  return results.join(", ");
}

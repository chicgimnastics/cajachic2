// Reemplazar por el ID de la COPIA de la planilla.
const ID_PLANILLA = 'PEGAR_ID_DE_LA_NUEVA_PLANILLA';
function doPost(e) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  const reply = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
  try {
    const data = JSON.parse(e.postData.contents);
    if (!/^[A-Za-z0-9]{20}$/.test(data.ventaId || '') || !Array.isArray(data.items) || !data.items.length || !Number.isFinite(data.total)) throw Error('Venta inválida');
    if (data.items.some(i => !i.codigo || !Number.isInteger(i.cantidad) || i.cantidad < 1 || !Number.isFinite(i.precio))) throw Error('Items inválidos');
    lock.waitLock(30000); acquired = true;
    const sheet = SpreadsheetApp.openById(ID_PLANILLA).getSheetByName('Ventas CHIC');
    if (!sheet) throw Error('No existe Ventas CHIC');
    if (sheet.getMaxColumns() < 11) sheet.insertColumnsAfter(sheet.getMaxColumns(),11-sheet.getMaxColumns());
    const header = sheet.getRange(1,11);
    if (header.getValue() && header.getValue() !== 'ID venta') throw Error('Columna K ocupada: revisar antes de continuar');
    if (!header.getValue() && sheet.getLastRow()>1 && sheet.getRange(2,11,sheet.getLastRow()-1,1).getValues().some(r=>r[0]!=='')) throw Error('Columna K contiene datos');
    header.setValue('ID venta');
    const last = sheet.getLastRow();
    const matches = last>1 ? sheet.getRange(2,11,last-1,1).createTextFinder(data.ventaId).matchEntireCell(true).findAll() : [];
    if (matches.length) {
      if (matches.length !== data.items.length) throw Error('Registro parcial: revisar manualmente');
      return reply({ok:true,ventaId:data.ventaId,duplicate:true});
    }
    const safe = v => typeof v==='string' && /^[=+@-]/.test(v) ? "'"+v : v;
    const fecha = new Date(data.fecha);
    if (isNaN(fecha.getTime())) throw Error('Fecha inválida');
    const rows = data.items.map(i=>[fecha,safe(i.producto),safe(i.codigo),i.precio,i.cantidad,data.total,safe(data.pago),safe(data.nombre||''),safe(data.bolsa||''),safe(data.contacto||''),data.ventaId]);
    sheet.getRange(last+1,1,rows.length,11).setValues(rows);
    SpreadsheetApp.flush();
    return reply({ok:true,ventaId:data.ventaId});
  } catch(err) { return reply({ok:false,error:String(err.message||err)}); }
  finally { if(acquired) lock.releaseLock(); }
}
// Firebase es el inventario principal. No descontar stock nuevamente desde Sheets.

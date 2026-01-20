/**
 * WebApp – Control Operacional (opcional)
 * 1) Crea un Google Sheet con la hoja DATA y las mismas columnas de la plantilla.
 * 2) Extensiones > Apps Script y pega este archivo.
 * 3) Implementa como Web App (Acceso: cualquiera con el enlace).
 * 4) El HTML local puede evolucionar a consumir este endpoint (JSON).
 */
function doGet(e){
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('DATA');
  if(!sh) return ContentService.createTextOutput(JSON.stringify({error:'No existe hoja DATA'})).setMimeType(ContentService.MimeType.JSON);

  const values = sh.getDataRange().getValues();
  if(values.length < 2) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);

  const headers = values[0].map(String);
  const rows = values.slice(1).map(r=>{
    const obj = {};
    headers.forEach((h,i)=>obj[h]=r[i]);
    return obj;
  });

  return ContentService.createTextOutput(JSON.stringify(rows)).setMimeType(ContentService.MimeType.JSON);
}

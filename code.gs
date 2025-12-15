function doGet() {
return HtmlService.createTemplateFromFile('index')
.evaluate()
.setTitle('Finanzas Personales')
.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


function include(file) {
return HtmlService.createHtmlOutputFromFile(file).getContent();
}


function getSheet() {
return SpreadsheetApp.getActive().getSheetByName('Movimientos');
}


function generarId() {
return Utilities.getUuid();
}


function guardarMovimiento(data) {
const sheet = getSheet();
sheet.appendRow([
generarId(),
new Date(),
data.valor,
data.tipo,
data.categoria,
data.descripcion,
data.cuenta,
data.medio,
data.pagado || false,
data.fecha
]);
}


function obtenerMovimientos() {
const sheet = getSheet();
const data = sheet.getDataRange().getValues();
data.shift();
return data.map(r => ({
id: r[0],
fecha: r[9],
valor: r[2],
tipo: r[3],
categoria: r[4],
descripcion: r[5],
cuenta: r[6],
medio: r[7],
pagado: r[8]
}));
}


function eliminarMovimiento(id) {
const sheet = getSheet();
const data = sheet.getDataRange().getValues();
for (let i = 1; i < data.length; i++) {
if (data[i][0] === id) {
sheet.deleteRow(i + 1);
return true;
}
}
return false;
}
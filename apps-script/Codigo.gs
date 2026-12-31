/**
 * Chácara São Francisco - Google Apps Script Backend & Webhook
 * Gerencia reservas, webhook InfinitePay, gravação na aba "Reservas" e bloqueio de datas.
 */

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Reservas");
    
    if (!sheet) {
      sheet = ss.insertSheet("Reservas");
      sheet.appendRow(["ID", "Checkin", "Checkout", "Hóspedes", "Valor", "Status", "Cliente", "CriadoEm"]);
    }
    
    // Webhook InfinitePay ou requisição de nova reserva
    var transId = data.transaction_id || Utilities.getUuid();
    var checkin = data.checkin;
    var checkout = data.checkout;
    var hospedes = data.hospedes;
    var valor = data.valor;
    var status = data.status || "pago"; // Só bloqueia se pago
    var cliente = data.cliente || "Cliente";
    
    sheet.appendRow([transId, checkin, checkout, hospedes, valor, status, cliente, new Date()]);
    
    return ContentService.createTextOutput(JSON.stringify({"status": "success", "transaction_id": transId}))
                         .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({"status": "error", "message": error.toString()}))
                         .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Reservas");
  
  if (!sheet) {
    return ContentService.createTextOutput(JSON.stringify([]))
                         .setMimeType(ContentService.MimeType.JSON);
  }
  
  var rows = sheet.getDataRange().getValues();
  var ocupadas = [];
  
  // Pula o cabeçalho (linha 0)
  for (var i = 1; i < rows.length; i++) {
    var status = rows[i][5];
    if (status === "pago") {
      var checkin = new Date(rows[i][1]);
      var checkout = new Date(rows[i][2]);
      
      // Expande todas as datas entre checkin e checkout
      var curr = new Date(checkin);
      while (curr <= checkout) {
        ocupadas.push(Utilities.formatDate(curr, "GMT", "yyyy-MM-dd"));
        curr.setDate(curr.getDate() + 1);
      }
    }
  }
  
  return ContentService.createTextOutput(JSON.stringify([...new Set(ocupadas)]))
                       .setMimeType(ContentService.MimeType.JSON);
}

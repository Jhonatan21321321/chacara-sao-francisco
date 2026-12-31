/**
 * Chácara São Francisco - Google Apps Script Backend & Webhook
 * Gerencia reservas, webhook InfinitePay, gravação na aba "Reservas" e validação segura de Google ID Token.
 */

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var idToken = data.id_token;
    
    if (!idToken) {
      return ContentService.createTextOutput(JSON.stringify({"status": "error", "message": "Autenticação Google obrigatória (ID Token ausente)."}))
                           .setMimeType(ContentService.MimeType.JSON);
    }
    
    // Validação segura do Token do Google no servidor
    var verificationUrl = "https://oauth2.googleapis.com/tokeninfo?id_token=" + idToken;
    var response = UrlFetchApp.fetch(verificationUrl, {muteHttpExceptions: true});
    var payload = JSON.parse(response.getContentText());
    
    if (payload.error || !payload.email_verified || payload.email_verified !== "true" && payload.email_verified !== true) {
      return ContentService.createTextOutput(JSON.stringify({"status": "error", "message": "Token do Google inválido ou não verificado."}))
                           .setMimeType(ContentService.MimeType.JSON);
    }
    
    var verifiedEmail = payload.email;
    var verifiedName = payload.name || verifiedEmail;
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Reservas");
    
    if (!sheet) {
      sheet = ss.insertSheet("Reservas");
      sheet.appendRow(["ID", "Checkin", "Checkout", "Hóspedes", "Valor", "Status", "ClienteEmail", "ClienteNome", "CriadoEm"]);
    }
    
    var transId = data.transaction_id || Utilities.getUuid();
    var checkin = data.checkin;
    var checkout = data.checkout;
    var hospedes = data.hospedes;
    var valor = data.valor;
    var status = data.status || "pago"; // Só bloqueia se pago
    
    sheet.appendRow([transId, checkin, checkout, hospedes, valor, status, verifiedEmail, verifiedName, new Date()]);
    
    return ContentService.createTextOutput(JSON.stringify({"status": "success", "transaction_id": transId, "email": verifiedEmail}))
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
  
  for (var i = 1; i < rows.length; i++) {
    var status = rows[i][5];
    if (status === "pago") {
      var checkin = new Date(rows[i][1]);
      var checkout = new Date(rows[i][2]);
      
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

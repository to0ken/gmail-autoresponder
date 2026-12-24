
const SS = SpreadsheetApp.getActiveSpreadsheet();
const SHEETS = {
  settings: SS.getSheetByName('Настройки'),
  outbox: SS.getSheetByName('Рассылка'),
  texts: SS.getSheetByName('База текстов'),
  autoReplies: SS.getSheetByName('База автоответов'),
  logs: SS.getSheetByName('Логи и Статистика')
};
const LABEL_AUTO_REPLIED = 'AutoReplied'; // Prevents infinite reply loops


function sendOutboundEmails() {
  const settings = getSettings();
  const outboxData = SHEETS.outbox.getDataRange().getValues();
  const textsData = SHEETS.texts.getDataRange().getValues().slice(1); // Skip header
  
  // Text rotation logic
  let counter = Number(PropertiesService.getScriptProperties().getProperty('sendCounter') || 0);
  const step = settings.textStep || 5;
  const textIndex = Math.floor(counter / step) % textsData.length;
  const currentText = textsData[textIndex][1]; // Column B (Текст_письма)

  for (let i = 1; i < outboxData.length; i++) {
    let row = outboxData[i];
    if (row[4] === 'Отправлено') continue; // Skip already sent

    const recipient = row[0];
    const name = row[1];
    const senderAlias = row[2]; // Using column C as sender alias for flexibility
    const attachmentId = row[3];
    
    let options = {
      name: name,
      from: senderAlias 
    };

    // Attachment handling (Toggleable)
    if (settings.attachFiles && attachmentId) {
      try {
        const file = DriveApp.getFileById(attachmentId);
        options.attachments = [file.getAs(MimeType.PDF)]; // Adjust mime type if needed
      } catch (e) {
        logAction('Ошибка', senderAlias, 'N/A', recipient, `Файл не найден: ${attachmentId}`);
      }
    }

    try {
      // Replace placeholders in text if needed, e.g., {name}
      let finalBody = currentText.replace(/{name}/g, name);
      
      GmailApp.sendEmail(recipient, 'Ваша тема письма', finalBody, options);
      
      // Update status in sheet
      SHEETS.outbox.getRange(i + 1, 5).setValue('Отправлено');
      SHEETS.outbox.getRange(i + 1, 6).setValue(new Date());
      
      counter++;
      logAction('Отправка', senderAlias, senderAlias, recipient, 'Успешно');
      
      // Avoid hitting rate limits
      Utilities.sleep(1000); 
    } catch (e) {
      logAction('Ошибка', senderAlias, senderAlias, recipient, e.message);
    }
  }
  
  // Save counter for next run
  PropertiesService.getScriptProperties().setProperty('sendCounter', counter.toString());
}


function checkInboundEmails() {
  const settings = getSettings();
  if (settings.autoReplyMode === 'OFF') return;

  // Search for unread emails, excluding our own sent mails and already processed
  const query = 'is:unread -from:me -label:' + LABEL_AUTO_REPLIED;
  const threads = GmailApp.search(query, 0, 10); // Process 10 at a time to save quota

  const autoRepliesData = SHEETS.autoReplies.getDataRange().getValues().slice(1);
  // For simplicity, taking the first auto-reply text. Can be randomized or matched by ID.
  const autoReplyText = autoRepliesData.length > 0 ? autoRepliesData[0][1] : 'Спасибо за ваше письмо!';

  for (const thread of threads) {
    const messages = thread.getMessages();
    const lastMessage = messages[messages.length - 1];
    
    const sender = lastMessage.getFrom();
    const subject = lastMessage.getSubject();
    const bodySnippet = lastMessage.getPlainBody().substring(0, 100); // First 100 chars for log
    const recipientAccount = lastMessage.getTo(); // Which of our 10 accounts received it

    // 1. LOG EVERYTHING
    logAction('Входящее', recipientAccount, sender, recipientAccount, `Тема: ${subject} | Текст: ${bodySnippet}...`);

    // 2. AUTO-REPLY (If mode is LOG_AND_REPLY)
    if (settings.autoReplyMode === 'LOG_AND_REPLY') {
      try {
        // Reply using the account that received the email
        thread.reply(autoReplyText, {
          from: recipientAccount,
          name: 'Support Team'
        });
        
        // Mark as read and add label to prevent loops
        thread.markRead();
        thread.addLabel(getOrCreateLabel(LABEL_AUTO_REPLIED));
        
        logAction('Автоответ', recipientAccount, recipientAccount, sender, 'Отправлен');
      } catch (e) {
        logAction('Ошибка автоответа', recipientAccount, recipientAccount, sender, e.message);
      }
    } else {
      // If LOG_ONLY, just mark with a label so we don't process it again
      thread.addLabel(getOrCreateLabel('Inbound_Logged'));
      thread.markRead();
    }
  }
}


function getSettings() {
  const data = SHEETS.settings.getDataRange().getValues();
  return {
    attachFiles: data[0][0] === true || data[0][0] === 'TRUE',
    autoReplyMode: data[0][1], // OFF, LOG_ONLY, LOG_AND_REPLY
    textStep: Number(data[0][2]) || 5
  };
}

function logAction(type, account, from, to, details) {
  SHEETS.logs.appendRow([new Date(), type, account, from, to, details, 'OK']);
}

function getOrCreateLabel(labelName) {
  let label = GmailApp.getUserLabelByName(labelName);
  if (!label) {
    label = GmailApp.createLabel(labelName);
  }
  return label;
}


function testSend() { sendOutboundEmails(); }
function testInbound() { checkInboundEmails(); }

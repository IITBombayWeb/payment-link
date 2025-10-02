/****************************************************
 * CONFIGURATION
 ****************************************************/
const SHEET_NAME   = 'Form responses 1';
const EMAIL_1_HDR  = 'Email address';
const EMAIL_2_HDR  = 'Email repeat';
const NAME_HDR     = 'Your full name';
const DESIGN_HDR   = 'Registration category';
const ADMIN_EMAIL  = 'pratyushanand26@gmail.com';

// Payment link config
const BASE_URL     = 'https://testasc.iitb.ac.in/Payment/event';
const EVENT_ID     = 'CONF1';
const AES_KEY      = 'pixpwugB_IsAJGhh'; // must be 16 chars


function onFormSubmit(e) {
  processRow(e.range.getSheet(), e.range.getRow());
}

function onEdit(e) {
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAME || e.range.getRow() === 1) return;
  processRow(sheet, e.range.getRow());
}


function aesEncryptWebsiteStyle(plaintext) {
  const key = CryptoJS.enc.Utf8.parse("pixpwugB_IsAJGhh"); // 16-byte key
  const iv  = CryptoJS.enc.Utf8.parse("\0".repeat(16));    // 16-byte zero IV

  const encrypted = CryptoJS.AES.encrypt(plaintext, key, {
    iv: iv,
    mode: CryptoJS.mode.CBC,
    padding: CryptoJS.pad.Pkcs7
  });

  return encrypted.ciphertext.toString(CryptoJS.enc.Base64);
}


/****************************************************
 * Core logic
 ****************************************************/
function processRow(sheet, rowNum) {
  try {
    const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
    const row     = sheet.getRange(rowNum,1,1,headers.length).getValues()[0];
    const data    = {};
    headers.forEach((h,i)=>data[h] = row[i]);

    const email1 = (data[EMAIL_1_HDR] || '').trim();
    const email2 = (data[EMAIL_2_HDR] || '').trim();
    const fullNm = (data[NAME_HDR]    || '').trim();
    const desig  = (data[DESIGN_HDR]  || '').trim();

    if (!email1 || email1.toLowerCase() !== email2.toLowerCase()) {
      if (email1) {
        MailApp.sendEmail(email1,
          'Form submission problem',
          'The two email fields you entered do not match. '
          + 'Please edit your form response to continue.');
      }
      Logger.log(`Row ${rowNum}: Emails differ – no payment link generated`);
      return;
    }

    const plain = `emailId=${email1}&personName=${fullNm}&role=${desig.toLowerCase()}`;
    Logger.log(email1);
    Logger.log(fullNm);
    Logger.log(desig)
    const hash  = aesEncryptWebsiteStyle(plain);
    Logger.log(hash)

    const paylink = `${BASE_URL}?id=${EVENT_ID}&key=${hash}`;

    // update sheet
    let linkCol = headers.indexOf('PaymentLink');
    if (linkCol === -1) {
      sheet.getRange(1, headers.length + 1).setValue('PaymentLink');
      linkCol = headers.length;
    }
    sheet.getRange(rowNum, linkCol + 1).setValue(paylink);

    // send mails
    const subject = 'Your Payment Link';
    const body = 'Hello,\n\nPlease use the following link to proceed with payment:\n'
                 + paylink + '\n\n(This is an automated message.)';
    MailApp.sendEmail(email1, subject, body);
    MailApp.sendEmail(ADMIN_EMAIL,
                      'Payment link generated',
                      `For: ${email1}\nLink: ${paylink}`);

    Logger.log(`Row ${rowNum}: Payment link sent to ${email1}`);
  } catch (err) {
    Logger.log('processRow error: ' + err);
  }
}

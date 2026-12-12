//
// Copyright 2025 Douglas Herrick
//
// Use of this source code is governed by an MIT-style
// license that can be found in the LICENSE file or at
//
// https://opensource.org/licenses/MIT.
//
// This library includes functions to handle import of files containing donations made to the Newton Tree
// Conservancy. These functions exist primarily to normalize and store incoming data to the layout captured
// in the spreadsheets used to manage donations and memberships.
//
// This library requires the following oauthScopes:
//
// "oauthScopes": ["https://www.googleapis.com/auth/spreadsheets.currentonly",
//                 "https://www.googleapis.com/auth/spreadsheets",
//                 "https://www.googleapis.com/auth/drive.readonly",
//                 "https://www.googleapis.com/auth/drive",
//                 "https://www.googleapis.com/auth/script.container.ui",
//                 "https://www.googleapis.com/auth/script.send_mail"]
//
const DEPLOYMENT_VERSION                     = "34";
const DONATION_DATA_RANGE                    = "donation_data";
const LAST_NAME_RANGE                        = "last_name";
const FIRST_NAME_RANGE                       = "first_name";
const EMAIL_ADDRESS_RANGE                    = "email_address";
const STREET_ADDRESS_RANGE                   = "street_address";
const ZIP_CODE_RANGE                         = "zip_code";
const PENDING_FOLDER_RANGE                   = "pending_folder";
const IMPORTED_FOLDER_RANGE                  = "imported_folder";
const ACK_FOLDER_RANGE                       = "acknowledgement_folder";
const ZIPCODE_MINIMUM_LENGTH                 = 5;
const DONOR_NOT_NAMED                        = "Unnamed";
const PROCESSING_EMAIL_DIST_LIST_RANGE       = "processing_email_dist_list"
const PROCESSING_EMAIL_SENDER_NAME_RANGE     = "processing_email_sender_name"
const PROCESSING_EMAIL_REPLY_TO_RANGE        = "processing_email_reply_to";
const PROCESSING_RESULT_BODY_TEMPLATE_RANGE  = "processing_email_body_template";
const IMPORT_RESULT_EMAIL_SUBJECT_RANGE      = "import_result_email_subject";
const ACK_BODY_TEMPLATE_RANGE                = "acknowledgement_body_template";
const ACK_SUBJECT_RANGE                      = "acknowledgement_subject";
const ACK_RESULT_EMAIL_SUBJECT_RANGE         = "acknowledgement_result_email_subject";
const ANNUAL_DONATION_ROLLUPS_SUBJECT_RANGE  = "annual_donation_rollups_subject";
const NTC_FIRST_DATA_ROW_RANGE               = "ntc_first_data_row";
const PAYPAL_FIRST_DATA_ROW_RANGE            = "paypal_first_data_row";
const ADDRESS_JOIN_SEPARATOR                 = ", ";
const RECURRING_ROLLUP_TRIGGER_DATE_TEMPLATE = new Date(1970, 0, 15, 9, 0, 0);
const PAYPAL_FILE_PREFIX                     = "paypal";
const PAYPAL_FILE_FIELD_COUNT                = 41;
const PAYPAL_DONATION_PAYMENT                = "Donation Payment";
const PAYPAL_SUBSCRIPTION_PAYMENT            = "Subscription Payment";
const PAYPAL_MOBILE_PAYMENT                  = "Mobile Payment";
const PAYPAL_MASS_PAYMENT                    = "Mass Pay Payment";
const PAYPAL_MASS_PAYMENT_EMAIL              = "PPGFUSPay@paypalgivingfund.org";
const CHECK_FILE_PREFIX                      = "check";
const NEWTON_TREE_CONSERVANCY_MENU           = "Newton Tree Conservancy";
const ABOUT_MENU_ITEM                        = "About...";
const IMPORT_DONATION_DATA_MENU_ITEM         = "Import donation data";
const IMPORT_DONATION_DATA_TITLE             = "Import Donation Data";
const GENERATE_DONATION_ACKS_MENU_ITEM       = "Generate donation acknowledgements";
const GENERATE_DONATION_ACKS_DATA_TITLE      = "Generate Donation Acknowledgements";
const GENERATE_ANNUAL_DONATION_ROLLUPS_TITLE = "Generate Annual Donation Rollups";
const ABOUT_TITLE                            = "About Donation Ledger Spreadsheet";

// HTML inline styles. The modeless dialog widget seems unable to process style elements, thus these inline styles
const STYLE_STANDARD_FONT     = "font-family:arial;font-size:14px";
const STYLE_MONOSPACED_FONT   = "font-family:courier;font-size:14px";
const STYLE_NO_WRAP           = "white-space: nowrap";
const STYLE_TABLE             = "border-collapse: collapse;border: 2px solid;letter-spacing: 1px";
const STYLE_TABLE_HEADER_CELL = "vertical-align:bottom;background-color: LightGray;border: 1px solid;text-align:left;vertical-align:bottom";
const STYLE_TABLE_ROW_CELL    = "border: 1px solid;text-align:left;vertical-align:top";

// Payment types
// P1 Regular tax deductible one time gift from PayPal
// P2 Monthly regular tax deductible from PayPal
// P3 Annual rollup of recurring donations from PayPal
// C1 regular check tax deductible
// M1 matching donation not tax deductible
// D1 Donor Advised Fund check or EFT
// I1 IRA Distribution check
const PAYMENT_TYPE_P1 = "P1";
const PAYMENT_TYPE_P2 = "P2";
const PAYMENT_TYPE_P3 = "P3";
const PAYMENT_TYPE_C1 = "C1";
const PAYMENT_TYPE_M1 = "M1";
const PAYMENT_TYPE_D1 = "D1";
const PAYMENT_TYPE_I1 = "I1";

// Payment sources
const PAYMENT_SOURCE_PAYPAL = "PayPal";

function onOpen(e) {
  let ui = SpreadsheetApp.getUi();

  ui.
    createMenu(NEWTON_TREE_CONSERVANCY_MENU).
      addItem(IMPORT_DONATION_DATA_MENU_ITEM, "onImportDonationData").
      addItem(GENERATE_DONATION_ACKS_MENU_ITEM, "onGenerateDonationAcks").
      addSeparator().
      addItem(ABOUT_MENU_ITEM, "onAbout").
      addToUi();
}

function onScheduledImportDonationData(e) {
  onImportDonationData(false, true);
}

function onScheduledGenerateDonationAcks(e) {
  onGenerateDonationAcks(false, true);
}

function onScheduledGenerateRecurringDonationRollups(e) {
  onGenerateRecurringDonationRollups(false, true);

  let trigger = ScriptApp.getProjectTriggers().find(function(t) {return t.getUniqueId() == e.triggerUid});

  ScriptApp.deleteTrigger(trigger);

  let runAt = new Date(RECURRING_ROLLUP_TRIGGER_DATE_TEMPLATE);

  runAt.setFullYear(new Date().getFullYear() + 1);

  ScriptApp.newTrigger(trigger.getHandlerFunction())
    .timeBased()
    .at(runAt)
    .create();
}

function onImportDonationData(displayResult = true, emailResult = true) {
  let sheet = getDonationDataSheet_();

  let pendingFolderRange  = sheet.getRange(PENDING_FOLDER_RANGE);
  let pendingFolder       = DriveApp.getFolderById(pendingFolderRange.getValue());
  let importedFolderRange = sheet.getRange(IMPORTED_FOLDER_RANGE);
  let importedFolder      = DriveApp.getFolderById(importedFolderRange.getValue());

  let stats  = importPendingFiles_(sheet, pendingFolder, importedFolder);
  let result = "";

  if (stats.length > 0) {
    result = `<p style="${STYLE_STANDARD_FONT}">The following files (total/payments) were imported:</p>`;

    result += "<ul>"

    let paymentNoteCount = 0;

    stats.forEach(function(s) {
      result += `<li style="${STYLE_MONOSPACED_FONT}">${s.fileStats[1]} (${s.fileStats[2]}/${s.fileStats[3]})</li>`;

      paymentNoteCount += s.paymentNotes.length;
    });

    result += "</ul>"

    if (paymentNoteCount > 0) {
      result +=
        `<p><p style="${STYLE_STANDARD_FONT}">The following donations included a payment note:</p></p>
        <p>
        <table style="${STYLE_STANDARD_FONT};${STYLE_TABLE}">
        <tr>
        <th style="${STYLE_TABLE_HEADER_CELL};${STYLE_NO_WRAP}">Donation date
        <th style="${STYLE_TABLE_HEADER_CELL};">Last name
        <th style="${STYLE_TABLE_HEADER_CELL};">First name
        <th style="${STYLE_TABLE_HEADER_CELL};">Payment note
        </tr>`;

      stats.forEach(function(s) {
        if (s.paymentNotes.length > 0) {
          s.paymentNotes.forEach(function (n) {
            result +=
              `<tr>
              <td style="${STYLE_TABLE_ROW_CELL}">${n[0]}</td>
              <td style="${STYLE_TABLE_ROW_CELL}">${n[1]}</td>
              <td style="${STYLE_TABLE_ROW_CELL}">${n[2]}</td>
              <td style="${STYLE_TABLE_ROW_CELL}">${n[3]}</td>
              </tr>`;
          });
        }
      });

      result +=
        `</table>
        </p>`;
    }

    if (emailResult) {
      sendEmailProcessingResult_(sheet, sheet.getRange(IMPORT_RESULT_EMAIL_SUBJECT_RANGE).getValue(), result);
    }
  }
  else {
    result = `<p style="${STYLE_STANDARD_FONT}">No files were pending import.</p>`;
  }

  if (displayResult) {
    displayProcessingResult_(IMPORT_DONATION_DATA_TITLE, result);
  }
}

function onGenerateDonationAcks(displayResult = true, emailResult = true) {
  let sheet = getDonationDataSheet_();

  let ackFolderRange = sheet.getRange(ACK_FOLDER_RANGE);
  let ackFolder      = DriveApp.getFolderById(ackFolderRange.getValue());

  let stats  = generateDonationAcks_(sheet, ackFolder)
  let result = "";

  if (stats.ackStats.length > 0) {
    result = `<p style="${STYLE_STANDARD_FONT}">The following counts were recorded while processing donation acknowledgements:</p>`;

    result += "<ul>"

    result += `<li style="${STYLE_MONOSPACED_FONT}">Total donations processed........: ${stats.ackStats[0]}</li>`;
    result += `<li style="${STYLE_MONOSPACED_FONT}">Email acknowledgements sent......: ${stats.ackStats[1]}</li>`;
    result += `<li style="${STYLE_MONOSPACED_FONT}">Document acknowledgements created: ${stats.ackStats[2]}</li>`;
    result += `<li style="${STYLE_MONOSPACED_FONT}">Recurring donations skipped......: ${stats.ackStats[3]}</li>`;
    result += `<li style="${STYLE_MONOSPACED_FONT}">Unaddressed donations skipped....: ${stats.ackStats[4]}</li>`;
    result += `<li style="${STYLE_MONOSPACED_FONT}">Anonymous donations skipped......: ${stats.ackStats[5]}</li>`;

    result += "</ul>"

    let execErrors = stats.ackStats[6];

    if (execErrors.length > 0) {
      result += `<p style="${STYLE_STANDARD_FONT}">The following errors were encountered:</p>`;

      result += "<ul>"

      execErrors.forEach(function(e) {
        result += `<li style="${STYLE_MONOSPACED_FONT}">${e}</li>`;
      });

      result += "</ul>"
    }

    if (emailResult) {
      sendEmailProcessingResult_(sheet, sheet.getRange(ACK_RESULT_EMAIL_SUBJECT_RANGE).getValue(), result);
    }
  }
  else {
    result = `<p style="${STYLE_STANDARD_FONT}">No donations were pending processing.</p>`;
  }

  if (displayResult) {
    displayProcessingResult_(GENERATE_DONATION_ACKS_DATA_TITLE, result);
  }
}

function onGenerateRecurringDonationRollups(displayResult = false, emailResult = true) {
  let sheet = getDonationDataSheet_();
  let stats = generateRecurringDonationRollups_(sheet);

  let result = "";

  if (stats.rollupStats.length > 0) {
    result = `<p style="${STYLE_STANDARD_FONT}">The following counts were recorded while generating annual rollups for recurring donations:</p>`;

    result += "<ul>"

    result += `<li style="${STYLE_MONOSPACED_FONT}">Total rollups generated for ${stats.rollupStats[2]}: ${stats.rollupStats[1]}</li>`;

    result += "</ul>"

    if (emailResult) {
      sendEmailProcessingResult_(sheet, sheet.getRange(ANNUAL_DONATION_ROLLUPS_SUBJECT_RANGE).getValue(), result);
    }
  }
  else {
    result = `<p style="${STYLE_STANDARD_FONT}">No annual donation rollups were generated for ${rollupStats[2]}.</p>`;
  }

  if (displayResult) {
    displayProcessingResult_(GENERATE_ANNUAL_DONATION_ROLLUPS_TITLE, result);
  }
}

function onAbout() {
  let ui = SpreadsheetApp.getUi();

  ui.alert(ABOUT_TITLE,
    `Version
    ${DEPLOYMENT_VERSION}


    Newton Tree Conservancy
    www.newtontreeconservancy.org`,
    ui.ButtonSet.OK);
}

function importPendingFiles_(sheet, pendingFolder, importedFolder) {
  let ntcFirstDataRowRange = sheet.getRange(NTC_FIRST_DATA_ROW_RANGE);
  let ntcFirstDataRow      = ntcFirstDataRowRange.getValue();
  let ntcFirstDataColumn   = 1;

  let paypalFirstDataRowRange = sheet.getRange(PAYPAL_FIRST_DATA_ROW_RANGE);
  let paypalFirstDataRow      = paypalFirstDataRowRange.getValue();
  let paypalFirstDataColumn = 1;

  let stats = [];

  let pendingFiles = sortPendingFiles_(pendingFolder.getFiles());

  pendingFiles.forEach(function(f) {
    let fileName = f.getName().toLowerCase();
    let stat     = null;

    if (fileName.startsWith(PAYPAL_FILE_PREFIX)) {
      stat = importPayPalFile_(sheet, f, paypalFirstDataRow, paypalFirstDataColumn, ntcFirstDataRow, ntcFirstDataColumn);
    }
    else if (fileName.startsWith(CHECK_FILE_PREFIX)) {
      stat = importCheckFile_(sheet, f, ntcFirstDataRow, ntcFirstDataColumn, ntcFirstDataRow, ntcFirstDataColumn);
    }
    else {
      stat = {
        fileStats:    [false, `${fileName}`, 0, `${f.getName()} is an unsupported file type`],
        paymentNotes: []
      };
    }

    if (stat.fileStats[0] == true) {
      f.moveTo(importedFolder);
    }

    stats.push(stat);
  });

  return stats;
}

function importPayPalFile_(sheet, file, firstDataRow, firstDataColumn, firstInsertionRow, firstInsertionColumn) {
  let aOkay = true;

  let totalRows    = 0;
  let numRows      = 0;
  let numColumns   = 0;
  let paymentNotes = [];

  let csvData = Utilities.parseCsv(file.getBlob().getDataAsString());

  if (csvData[0].length == PAYPAL_FILE_FIELD_COUNT) {
    totalRows = csvData.length;

    let donations = normalizePaypalData_(csvData, firstDataRow);

    numRows    = donations.length;
    numColumns = donations[0].length;

    insertDonationData_(sheet, donations, firstInsertionRow, firstInsertionColumn, numRows, numColumns);

    paymentNotes = tabulatePaymentNotes_(donations);
  }
  else {
    aOkay = false;

    numRows = `${file.getName()} contains unexpected number of fields: expected ${PAYPAL_FILE_FIELD_COUNT} found ${csvData[0].length}`;
  }

  return {
    fileStats:    [aOkay, file.getName(), totalRows, numRows],
    paymentNotes: paymentNotes
  };
}

function normalizePaypalData_(data, firstDataRow) {
  //out:Ack emailed or generated|Donation date|Last name|First name|Salutation/Other names|Gross|Fee|Net|Payment type|Payment source |Payment note|Email address|Street address|City|State|Zip code

  let rows = [];

  data.forEach(function(r) {
    if (!isEmptyRow_(r)) {
      let donationType = r[4];

      if (isPayPalDonation_(donationType)) {
        let row = [];

        // Ack emailed or generated
        row.push("");

        // Donation date
        row.push(normalizeDonationDate_(r[0]));

        // Shipping address tokenizes its fields, including first and last "name", so it's the preferred source for those values
        let shippingAddress = normalizeString_(r[13]);
        let name            = normalizeString_(r[3]);
        let lastName        = "";
        let firstName       = "";

        if (shippingAddress.length > 0) {
          let tokens = shippingAddress.split(/\s*,\s*/)

          if (tokens[0] == name) {
            tokens = name.split(/\s+/);
          }

          lastName  = tokens[1];
          firstName = tokens[0];
        }
        else if (donationType == PAYPAL_MASS_PAYMENT) {
          lastName  = name;
          firstName = "";
        }
        else {
          let tokens = name.split(/\s+/);

          if (tokens.length > 1) {
            lastName  = tokens[tokens.length - 1].trim();
            firstName = tokens.slice(0, -1).join(" ");
          }
          else {
            lastName  = tokens[0].trim();
            firstName = "";
          }
        }

        lastName  = normalizeName_(lastName);
        firstName = normalizeName_(firstName);

        if (firstName.length == 0) {
          if (lastName.length > 0) {
            firstName = lastName;
            lastName  = "";
          }
        }

        // Last name
        row.push(lastName);

        // First name
        row.push(firstName);

        // Salutation/Other names
        row.push("");

        // Gross
        row.push(normalizeNumber_(r[7]));

        // Fee
        row.push(normalizeNumber_(r[8]));

        // Net
        row.push(normalizeNumber_(r[9]));

        // Payment type
        let paymentType = PAYMENT_TYPE_P1;

        if (donationType == PAYPAL_SUBSCRIPTION_PAYMENT) {
          paymentType = PAYMENT_TYPE_P2;
        }
        else if (donationType == PAYPAL_MASS_PAYMENT) {
          paymentType = PAYMENT_TYPE_D1;
        }

        row.push(paymentType);

        // Payment source
        row.push(PAYMENT_SOURCE_PAYPAL);

        // Payment note
        row.push(normalizeString_(r[38]));

        // Email address
        row.push(normalizeEmailAddress_(r[10]));

        let streetAddress1 = r[30].trim();
        let streetAddress2 = r[31].trim();

        if (streetAddress2.length > 0) {
          streetAddress1 += ADDRESS_JOIN_SEPARATOR + streetAddress2;
        }

        // Street address
        row.push(normalizeStreetAddress_(streetAddress1));

        // City
        row.push(normalizeCity_(normalizeString_(r[32])));

        // State
        row.push(normalizeState_(normalizeString_(r[33])));

        // Zip code
        row.push(normalizeDonationZipcode_(r[34].trim()));

        rows.push(row);
      }
    }
  });

  return rows;
}

function importCheckFile_(sheet, file, firstDataRow, firstDataColumn, firstInsertionRow, firstInsertionColumn) {
  let aOkay = true;

  let totalRows    = 0;
  let numRows      = 0;
  let numColumns   = 0;
  let paymentNotes = [];

  let range = SpreadsheetApp.openById(file.getId()).getRangeByName(DONATION_DATA_RANGE);

  if (range != null) {
    range     = range.getSheet().getDataRange();
    totalRows = range.getNumRows();

    let checkData = range.getValues();
    let donations = normalizeCheckData_(checkData, firstDataRow);

    numRows    = donations.length;
    numColumns = donations[0].length;

    insertDonationData_(sheet, donations, firstInsertionRow, firstInsertionColumn, numRows, numColumns);

    paymentNotes = tabulatePaymentNotes_(donations);
  }
  else {
    aOkay = false;

    numRows = `${DONATION_DATA_RANGE} named range is not defined in ${file.getName()}`;
  }

  return {
    fileStats:    [aOkay, file.getName(), totalRows, numRows],
    paymentNotes: paymentNotes
  };
}

function normalizeCheckData_(data, firstDataRow) {
  //out:Ack emailed or generated|Donation date|Last name|First name|Salutation/Other names|Gross|Fee|Net|Payment type|Payment source |Payment note|Email address|Street address|City|State|Zip code

  data.splice(0, (firstDataRow - 1));

  let rows = [];

  data.forEach(function(r) {
    if (!isEmptyRow_(r)) {
      let row = [];

      // search keys for possible email address lookup
      let emailAddress  = normalizeEmailAddress_(r[10]);
      let streetAddress = normalizeString_(r[11]);
      let zipCode       = normalizeDonationZipcode_(r[14]);

      // Ack emailed or generated
      row.push("");

      // Donation date
      row.push(normalizeDonationDate_(r[0]));

      let lastName   = normalizeString_(r[1]);
      let firstName  = normalizeString_(r[2]);
      let salutation = normalizeString_(r[3]); 

      if (firstName.length == 0) {
        if (lastName.length > 0) {
          firstName = lastName;
          lastName  = "";
        }
      }

      // Last name
      row.push(lastName);

      // First name
      row.push(firstName);

      // Salutation/Other names
      row.push(salutation);

      // Gross
      let gross = normalizeNumber_(r[4])
      let net   = normalizeNumber_(r[6]);

      if (Number.isFinite(gross)) {
        row.push(gross);
      }
      else {
        row.push(net);
      }

      // Fee
      let fee = normalizeNumber_(r[5]);

      if (Number.isFinite(fee)) {
        row.push(fee);
      }
      else {
        row.push(0);
      }

      // Net
      row.push(net);

      let paymentType   = normalizeString_(r[7]);
      let paymentSource = normalizeString_(r[8]);

      if (paymentType == PAYMENT_TYPE_C1) {
        paymentSource = paymentSource.replace(/[^0-9]/g, "");
      }

      // Payment type
      row.push(paymentType);

      // Payment source
      row.push(paymentSource);

      // Payment note
      row.push(normalizeString_(r[9]));

      if (emailAddress.length == 0) {
        let tokens = streetAddress.split(/\s+/);

        if (tokens.length > 1) {
          let sheet = getDonationDataSheet_();
          let key   = tokens[0] + " " + tokens[1];

          let hits = sheet.getRange(STREET_ADDRESS_RANGE).createTextFinder(key).findAll();

          if (hits.length > 0) {
            let emailAddressColumn = sheet.getRange(EMAIL_ADDRESS_RANGE).getColumn();
            let zipCodeColumn      = sheet.getRange(ZIP_CODE_RANGE).getColumn();
            let lastNameColumn     = sheet.getRange(LAST_NAME_RANGE).getColumn();
            let firstNameColumn    = sheet.getRange(FIRST_NAME_RANGE).getColumn();
            let salutationTokens   = salutation.split(/[\s+]/);

            for (const h of hits) {
              let op1 = sheet.getRange(h.getRow(), zipCodeColumn).getValue().slice(0, 5);
              let op2 = zipCode.slice(0, 5);

              if (op1 == op2) {
                let lastNameOp  = sheet.getRange(h.getRow(), lastNameColumn).getValue();
                let firstNameOp = sheet.getRange(h.getRow(), firstNameColumn).getValue();

                if (lastName.length > 0) {
                  op1 = lastNameOp;
                  op2 = lastName;
                }
                else if (firstName.length > 0) {
                  op1 = firstNameOp;
                  op2 = firstName;
                }
                else {
                  continue;
                }

                if (op1 == op2) {
                  emailAddress = sheet.getRange(h.getRow(), emailAddressColumn).getValue();

                  if (emailAddress.length > 0) {
                    break;
                  }
                }
                else if (salutationTokens.length > 0) {
                  if (salutationTokens.length > 1) {
                    op1 = salutationTokens[1];
                    op2 = lastNameOp;
                  }
                  else {
                    op1 = salutationTokens[0];
                    op2 = firstNameOp;
                  }

                  if (op1 == op2) {
                    emailAddress = sheet.getRange(h.getRow(), emailAddressColumn).getValue();

                    if (emailAddress.length > 0) {
                      break;
                    }
                  }
                }
              }
            }
          }
        }
      }

      // Email address
      row.push(emailAddress);

      // Street address
      row.push(normalizeStreetAddress_(streetAddress));

      // City
      row.push(normalizeCity_(normalizeString_(r[12])));

      // State
      row.push(normalizeState_(normalizeString_(r[13])));

      // Zip code
      row.push(zipCode);

      rows.push(row);
    }
  });

  return rows;
}

function normalizeString_(value) {
  return (value != null) ? value.toString().trim() : "";
}

function normalizeNumber_(value) {
  return value;
}

function normalizeDonationDate_(date) {
  let normalizedDate = date;

  if (isString_(normalizedDate)) {
    let timestamp = Date.parse(normalizedDate);

    if (!Number.isNaN(timestamp)) {
      normalizedDate = new Date(timestamp);
    }
    else {
      normalizedDate = new Date();
    }
  }
  else if (Number.isInteger(normalizedDate)) {
    normalizedDate = normalizedDate.toString();

    if (normalizedDate.length == 8) {
      normalizedDate = new Date(`${normalizedDate.substring(0, 4)}/${normalizedDate.substring(4, 6)}/${normalizedDate.substring(6, 8)}`);
    }
    else {
      normalizedDate = new Date();
    }
  }
  else if (normalizedDate == null) {
    normalizedDate = new Date();
  }

  normalizedDate = [
    normalizedDate.getFullYear(),
    (normalizedDate.getMonth() + 1).toString().padStart(2, '0'),
    normalizedDate.getDate().toString().padStart(2, '0')
  ].join('-');

  return normalizedDate;
}

function normalizeName_(name) {
  let normalizedName = normalizeString_(name);

  if (normalizedName.length > 0) {
    let parts     = [];
    let separator = null;

    let tokens = normalizedName.split(/([\s+\-])/);

    tokens.forEach(function(t) {
      if (t.length > 0) {
        if ((t != " ") && (t != "-")) {
          let part = t.trim().toLowerCase();

          part = part.charAt(0).toUpperCase() + part.slice(1);

          if (parts.length > 0) {
            parts.push(parts.pop() + separator + part);
            separator = null;
          }
          else {
            parts.push(part);
          }
        }
        else if (separator == null) {
          separator = t;
        }
      }
    });

    normalizedName = parts.pop();
  }

  return normalizedName;
}

function normalizeEmailAddress_(emailAddress) {
  let normalizedEmailAddress = normalizeString_(emailAddress);

  if (normalizedEmailAddress.length > 0) {
    while (!/[0-9a-zA-Z]$/.test(normalizedEmailAddress)) {
      normalizedEmailAddress = normalizedEmailAddress.slice(0, -1).trim();
    }

    normalizedEmailAddress = normalizedEmailAddress.toLowerCase();
  }

  return normalizedEmailAddress;
}

function normalizeStreetAddress_(streetAddress) {
  return normalizeAddressValue_(streetAddress);
}

function normalizeCity_(city) {
  return normalizeAddressValue_(city);
}

function normalizeState_(state) {
  return normalizeString_(state).toUpperCase();
}

function normalizeDonationZipcode_(zipCode) {
  let normalizedZipcode = zipCode;

  if ((normalizedZipcode.length > 0) && (normalizedZipcode.length == (ZIPCODE_MINIMUM_LENGTH - 1))) {
    normalizedZipcode = "0" + normalizedZipcode;
  }

  return normalizedZipcode;
}

function normalizeAddressValue_(value) {
  let normalizedValue = normalizeString_(value);

  if (normalizedValue.length > 0) {
    normalizedValue = value.replaceAll("\n", " ").trim().toLowerCase().replaceAll(/[.,]/g, "");

    let valueParts = normalizedValue.split(/\s+/);
    let valueIndex = 0;

    normalizedValue = "";

    valueParts.forEach(function(e) {
      if (valueIndex > 0) {
        normalizedValue += " ";
      }

      normalizedValue += e.charAt(0).toUpperCase() + e.slice(1);

      valueIndex++;
    });
  }

  return normalizedValue;
}

function isString_(value) {
  return ((typeof value == "string") || (value instanceof String));
}

function isEmptyRow_(row) {
  let isEmpty = true;

  if ((row != null) && (row.length > 0)) {
    for (let i = 0; i < row.length; i++) {
      if ((row[i] != null) && (row[i].toString().length > 0)) {
        isEmpty = false;
        break;
      }
    }
  }

  return isEmpty;
}

function tabulatePaymentNotes_(donations) {
  let paymentNotes = [];

  if (!isDonationDataEmpty_(donations)) {
    donations.forEach(function (d) {
      let donationObject = toDonationObject_(d);

      if (donationObject.paymentNote.length > 0) {
        paymentNotes.push([donationObject.donationDate,
          donationObject.lastName,
          donationObject.firstName,
          donationObject.paymentNote
        ]);
      }
    });
  }

  return paymentNotes;
}

function generateDonationAcks_(sheet, ackFolder) {
  let ntcFirstDataRowRange = sheet.getRange(NTC_FIRST_DATA_ROW_RANGE);
  let ntcFirstDataRow      = ntcFirstDataRowRange.getValue();
  let ntcFirstDataColumn   = 1;

  let spreadsheet   = sheet.getParent();
  let range         = sheet.getDataRange();
  let numRows       = range.getLastRow() - ntcFirstDataRow + 1;
  let numColumns    = range.getLastColumn();
  let ackRange      = sheet.getRange(ntcFirstDataRow, ntcFirstDataColumn, numRows, 1);
  let ackA1Notation = `'${sheet.getName()}'!${ackRange.getA1Notation()}`;

  let stats = [];

  let query = `=arrayformula(query({${ackA1Notation}, ROW(${ackA1Notation})}, "SELECT Col2 WHERE Col1 = FALSE", 0))`;

  let ackData = executeQuery_(spreadsheet, query);

  if (!isDonationDataEmpty_(ackData)) {
    let emailProperties = {
      senderName: sheet.getRange(PROCESSING_EMAIL_SENDER_NAME_RANGE).getValue(),
      replyTo:    sheet.getRange(PROCESSING_EMAIL_REPLY_TO_RANGE).getValue(),
      subject:    sheet.getRange(ACK_SUBJECT_RANGE).getValue()
    };

    let bodyTemplate = HtmlService.createTemplateFromFile(sheet.getRange(ACK_BODY_TEMPLATE_RANGE).getValue());

    let totalAcks      = ackData.length;
    let numEmailAcks   = 0;
    let numDocAcks     = 0;
    let numRecurring   = 0;
    let numUnaddressed = 0;
    let numAnonymous   = 0;
    let execErrors     = [];

    ackData.forEach(function (a) {
      let donationRange     = sheet.getRange(a[0], ntcFirstDataColumn, 1, numColumns);
      let donationObject    = toDonationObject_(donationRange.getValues()[0]);
      let ackProcessedRange = sheet.getRange(a[0], ntcFirstDataColumn);

      if (isDonationAddressed_(donationObject) && !isAnonymousDonation_(donationObject)) {
        bodyTemplate.donationDate  = donationObject.donationDate;
        bodyTemplate.lastName      = donationObject.lastName;
        bodyTemplate.firstName     = donationObject.firstName;
        bodyTemplate.salutation    = donationObject.salutation;
        bodyTemplate.paymentType   = donationObject.paymentType;
        bodyTemplate.paymentSource = donationObject.paymentSource;
        bodyTemplate.emailAddress  = donationObject.emailAddress;
        bodyTemplate.streetAddress = donationObject.streetAddress;
        bodyTemplate.city          = donationObject.city;
        bodyTemplate.state         = donationObject.state;
        bodyTemplate.zipCode       = donationObject.zipCode;

        let doGenerateAck = true;

        switch (donationObject.paymentType) {
          case PAYMENT_TYPE_P1:
          case PAYMENT_TYPE_P3:
            bodyTemplate.paymentAmount = donationObject.gross;

            break;

          case PAYMENT_TYPE_P2:
            doGenerateAck = false;
            numRecurring++;

            break;

          case PAYMENT_TYPE_D1:
            if (isPayPalGivingFundAddress_(donationObject)) {
              doGenerateAck = false;
              totalAcks--;
            }
            else {
              bodyTemplate.paymentAmount = donationObject.net;
            }

            break;

          case PAYMENT_TYPE_C1:
          case PAYMENT_TYPE_I1:
            bodyTemplate.paymentAmount = donationObject.net;

            break;

          case PAYMENT_TYPE_M1:
            doGenerateAck = false;

            break;

          default:
            break;
        }

        if (doGenerateAck) {
          try {
            if (donationObject.emailAddress.length > 0) {
              sendEmailAck_(donationObject, bodyTemplate, emailProperties);
              numEmailAcks++;
            }
            else {
              createDocumentAck_(donationObject, bodyTemplate, ackFolder);
              numDocAcks++;
            }

            ackProcessedRange.check();
          }
          catch (e) {
            execErrors.push(`Row ${a[0]}: ${e}`);
          }
        }
        else {
          ackProcessedRange.check();
        }
      }
      else {
        if (isMatchingDonation_(donationObject)) {
          ackProcessedRange.check();
        }
        else if (isAnonymousDonation_(donationObject)) {
          numAnonymous++;

          ackProcessedRange.check();
        }
        else {
          numUnaddressed++;
        }
      }
    });

    stats = [totalAcks, numEmailAcks, numDocAcks, numRecurring, numUnaddressed, numAnonymous, execErrors];
  }

  return {
    ackStats: stats
  };
}

function generateRecurringDonationRollups_(sheet) {
  let aOkay = true;

  let ntcFirstDataRowRange = sheet.getRange(NTC_FIRST_DATA_ROW_RANGE);
  let ntcFirstDataRow      = ntcFirstDataRowRange.getValue();
  let ntcFirstDataColumn   = 1;

  let spreadsheet      = sheet.getParent();
  let range            = sheet.getDataRange();
  let numRows          = range.getLastRow() - ntcFirstDataRow + 1;
  let numColumns       = range.getLastColumn();
  let rollupRange      = sheet.getRange(ntcFirstDataRow, ntcFirstDataColumn, numRows, numColumns);
  let rollupA1Notation = `'${sheet.getName()}'!${rollupRange.getA1Notation()}`;
  let priorYear        = new Date().getFullYear() - 1;

  let query = `=query(${rollupA1Notation}, "SELECT MAX(B), C, D, SUM(F), SUM(G), SUM(H), L WHERE I = '${PAYMENT_TYPE_P2}' AND B >= DATE '${priorYear}-01-01' AND B <= DATE '${priorYear}-12-31' GROUP BY C, D, F, G, H, L ORDER BY C, D LABEL MAX(B) '', SUM(F) '', SUM(G) '', SUM(H) ''")`;

  let rollupData = executeQuery_(spreadsheet, query);

  if (!isDonationDataEmpty_(rollupData)) {
    totalRows = rollupData.length;

    let donations = normalizeRollupData_(rollupData, ntcFirstDataRow);

    numRows    = donations.length;
    numColumns = donations[0].length;

    insertDonationData_(sheet, donations, ntcFirstDataRow, ntcFirstDataColumn, numRows, numColumns);
  }

  return {
    rollupStats: [aOkay, numRows, priorYear],
  };
}

function normalizeRollupData_(data, firstDataRow) {
  //out:Ack emailed or generated|Donation date|Last name|First name|Salutation/Other names|Gross|Fee|Net|Payment type|Payment source |Payment note|Email address|Street address|City|State|Zip code

  let rows = [];

  data.forEach(function(r) {
    if (!isEmptyRow_(r)) {
      let row = [];

      // Ack emailed or generated
      row.push("");

      // Donation date
      row.push(normalizeDonationDate_(r[0]));

      // Last name
      row.push(normalizeString_(r[1]));

      // First name
      row.push(normalizeString_(r[2]));

      // Salutation/Other names
      row.push("");

      // Gross
      row.push(normalizeNumber_(r[3]));

      // Fee
      row.push(normalizeNumber_(r[4]));

      // Net
      row.push(normalizeNumber_(r[5]));

      // Payment type
      row.push(PAYMENT_TYPE_P3);

      // Payment source
      row.push(PAYMENT_SOURCE_PAYPAL);

      // Payment note
      row.push("");

      // Email address
      row.push(normalizeEmailAddress_(r[6]));

      // Street address
      row.push("");

      // City
      row.push("");

      // State
      row.push("");

      // Zip code
      row.push("");

      rows.push(row);
    }
  });

  return rows;
}

function sendEmailAck_(donationObject, bodyTemplate, emailProperties) {
  if (donationObject.emailAddress.length > 0) {
    bodyTemplate.isDocumentAck = false;

    let body = bodyTemplate.evaluate().getContent();

    MailApp.sendEmail(
      donationObject.emailAddress,
      emailProperties.subject,
      null,
      {
        htmlBody: body,
        replyTo : emailProperties.replyTo,
        name    : emailProperties.senderName
      }
    );
  }
}

function createDocumentAck_(donationObject, bodyTemplate, ackFolder) {
  bodyTemplate.isDocumentAck = true;

  let docPrefix = "";

  if (donationObject.lastName.length > 0) {
    docPrefix += donationObject.lastName + "_";
  }

  if (donationObject.firstName.length > 0) {
    docPrefix += donationObject.firstName + "_";
  }

  if ((docPrefix.length == 0) && (donationObject.salutation.length > 0)) {
    docPrefix += donationObject.salutation + "_";
  }

  docPrefix = docPrefix.replaceAll(" ", "_");

  let docBody = bodyTemplate.evaluate().getContent();
  let docName = `${docPrefix}${Intl.DateTimeFormat("en-US").format(donationObject.donationDate)}.pdf`;
  let docBlob = Utilities.newBlob(docBody, MimeType.HTML).getAs(MimeType.PDF).setName(docName);
  let docFile = DriveApp.createFile(docBlob);

  docFile.moveTo(ackFolder);
}

function displayProcessingResult_(subject, result) {
    let ui   = SpreadsheetApp.getUi();
    let html = HtmlService.createHtmlOutput(`<p style="${STYLE_STANDARD_FONT}">${result}</p>`);

    html.setHeight(400);
    html.setWidth(600);

    ui.showModelessDialog(html, subject);
}

function sendEmailProcessingResult_(sheet, subject, result) {
  let distributionList = sheet.getRange(PROCESSING_EMAIL_DIST_LIST_RANGE).getValue();

  if (distributionList.length > 0) {
    let senderName       = sheet.getRange(PROCESSING_EMAIL_SENDER_NAME_RANGE).getValue();
    let replyTo          = sheet.getRange(PROCESSING_EMAIL_REPLY_TO_RANGE).getValue();
    let bodyTemplate     = HtmlService.createTemplateFromFile(sheet.getRange(PROCESSING_RESULT_BODY_TEMPLATE_RANGE).getValue());
    let ledgerPreviewUrl = sheet.getParent().getUrl().replace("edit", "preview");

    bodyTemplate.result = result +
      `<p><p style="${STYLE_STANDARD_FONT}">View the donation ledger by clicking <a href="${ledgerPreviewUrl}">here</a>.</p></p>`;

    let body = bodyTemplate.evaluate().getContent();

    MailApp.sendEmail(
      distributionList,
      subject,
      null,
      {
        htmlBody: body,
        replyTo : replyTo,
        name    : senderName
      }
    );
  }
}

function executeQuery_(spreadsheet, query) {
  let queryResults = spreadsheet.insertSheet().hideSheet();
  let resultData   = null;

  try {
    queryResults.getRange(1,1).setFormula(query);

    resultData = queryResults.getDataRange().getValues();
  }
  finally {
    spreadsheet.deleteSheet(queryResults);
  }

  return !isDonationDataEmpty_(resultData) ? resultData : [];
}

function isDonationDataEmpty_(rows) {
  return !((rows != null) && (rows.length > 0) && (rows[0] != "#N/A") && (rows[0] != "#VALUE!") && (rows[0] != "#ERROR!"));
}

function toDonationObject_(donationRow) {
  let donationObject = {
    donationDate:  donationRow[1],
    lastName:      donationRow[2],
    firstName:     donationRow[3],
    salutation:    donationRow[4],
    gross:         donationRow[5],
    fee:           donationRow[6],
    net:           donationRow[7],
    paymentType:   donationRow[8],
    paymentSource: donationRow[9],
    paymentNote:   donationRow[10],
    emailAddress:  donationRow[11],
    streetAddress: donationRow[12],
    city:          donationRow[13],
    state:         donationRow[14],
    zipCode:       donationRow[15]
  };

  return donationObject;
}

function isPayPalDonation_(donationType) {
  return ((donationType == PAYPAL_DONATION_PAYMENT) ||
          (donationType == PAYPAL_SUBSCRIPTION_PAYMENT) ||
          (donationType == PAYPAL_MOBILE_PAYMENT) ||
          (donationType == PAYPAL_MASS_PAYMENT))
}

function isPayPalGivingFundAddress_(donationObject) {
  return ((donationObject.emailAddress.length > 0) && (donationObject.emailAddress == PAYPAL_MASS_PAYMENT_EMAIL));
}

function isDonationAddressed_(donationObject) {
  return (donationObject.emailAddress.length > 0) ||
         ((donationObject.streetAddress.length > 0) &&
          (donationObject.city.length > 0) &&
          (donationObject.state.length > 0) &&
          (donationObject.zipCode.length > 0));
}

function isMatchingDonation_(donationObject) {
  return (donationObject.paymentType == PAYMENT_TYPE_M1);
}

function isAnonymousDonation_(donationObject) {
  return ((donationObject.firstName.length == 0) && (donationObject.lastName.length == 0) && (donationObject.salutation.length == 0));
}

function sortPendingFiles_(unsortedFiles) {
  let sortedFiles = [];

  while (unsortedFiles.hasNext()) {
    sortedFiles.push(unsortedFiles.next());
  }

  if (sortedFiles.length > 1) {
    sortedFiles.sort((a, b) => a.getName().toLowerCase().localeCompare(b.getName().toLowerCase()));
  }

  return sortedFiles;
}

function insertDonationData_(sheet, donations, firstInsertionRow, firstInsertionColumn, numRows, numColumns) {
  if (!isDonationDataEmpty_(donations)) {
    if (donations.length > 1) {
      donations.sort((a, b) => new Date(b[1]) - new Date(a[1]));
    }

    sheet.insertRows(firstInsertionRow, numRows);
    sheet.getRange(firstInsertionRow, firstInsertionColumn, numRows, numColumns).
      setValues(donations);
    sheet.getRange(firstInsertionRow, firstInsertionColumn, numRows, firstInsertionColumn).
      insertCheckboxes();
  }
}

function getDonationDataSheet_() {
  let sheet = null;
  let range = SpreadsheetApp.getActiveSpreadsheet().getRangeByName(DONATION_DATA_RANGE);

  if (range != null) {
    sheet = range.getSheet();
  }
  else {
    throw new Error("Donation data sheet could not be resolved");
  }

  return sheet;
}

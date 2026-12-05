//
// Copyright 2023 Douglas Herrick
//
// Use of this source code is governed by an MIT-style
// license that can be found in the LICENSE file or at
//
// https://opensource.org/licenses/MIT.
//
// This file includes functions to help manage and normalize data in the spreadsheet that is synchronized
// by a Google Form that residents of Newton use to submit applications for trees to be planted on their
// property. That sheet provides application data to the sheets that Newton Tree Conservancy directors use
// to manage planting groups.
//
// @OnlyCurrentDoc
//
const DEPLOYMENT_VERSION                       = "51";
const FORM_DATA_RANGE                          = "form_data";
const HEADER_ROW_RANGE                         = "header_row";
const PLANTING_DATE_RANGE                      = "planting_date";
const GROUP_NAME_RANGE                         = "group_name";
const FIRST_NAME_RANGE                         = "first_name";
const LAST_NAME_RANGE                          = "last_name";
const STREET_ADDRESS_RANGE                     = "street_address";
const ZIP_CODE_RANGE                           = "zip_code";
const FORM_HEADINGS_RANGE                      = "form_headings"
const APPL_ACK_EMAIL_SENDER_NAME_RANGE         = "application_ack_email_sender_name"
const APPL_ACK_EMAIL_REPLY_TO_RANGE            = "application_ack_email_reply_to";
const APPL_ACK_EMAIL_SUBJECT_RANGE             = "application_ack_email_subject";
const APPL_ACK_EMAIL_BODY_TEMPLATE_RANGE       = "application_ack_email_body_template";
const EMAIL_ADDRESS_RANGE                      = "email_address";
const PLANTER_FIRST_NAME_RANGE                 = "planter_first_name";
const PLANTER_LAST_NAME_RANGE                  = "planter_last_name";
const PLANTER_EMAIL_ADDRESS_RANGE              = "planter_email_address";
const NUMBER_OF_TREES_REQUESTED_RANGE          = "number_of_trees_requested";
const TREE_LOCATIONS_RANGE                     = "tree_locations";
const GROUP_LEADER_RANGE                       = "group_leader";
const GROUP_LEADER_TREE_RECIPIENT_RANGE        = "group_leader_tree_recipient";
const GROUP_NAME_LEADER_RANGE                  = "group_name_leader";
const GROUP_NAME_MEMBER_RANGE                  = "group_name_member";
const ROOT_SPREADSHEET_FOLDER_RANGE            = "root_spreadsheet_folder";
const DEFAULT_GROUP_NAME_RANGE                 = "default_group_name";
const ALL_REQUESTS_BY_ZIP_CODE_QUERY_RANGE     = "all_requests_by_zip_code_query";
const ALL_REQUESTS_BY_ZIP_CODE_QUERY_REF       = "G4:N";
const INSERT_EMPTY_ROWS_MAX                    = 30;
const ARCHIVED_DATA_NOTE                       = "Because it has concluded, data associated with the planting date has been archived.";
const TIMESTAMP_FORMAT                         = "M/d/yyy h:mm:ss";
const DEFAULT_PLANTING_DATE_NOT_SPECIFIED      = "Not specified";
const DEFAULT_PLANTING_DATE_NAME_PROP          = "default_planting_date_prop";
const NEWTON_TREE_CONSERVANCY_MENU             = "Newton Tree Conservancy";
const SET_DEFAULT_PLANTING_MENU_ITEM           = "Set default planting date";
const INSERT_EMPTY_ROWS_MENU_ITEM              = "Insert empty rows";
const ARCHIVE_PLANTING_DATE_MENU_ITEM          = "Archive planting date";
const ABOUT_MENU_ITEM                          = "About...";
const PLANTNG_DATE_FOLDER_NOT_FOUND_TITLE      = "Planting Date Folder Not Found";
const COUNT_OF_ROWS_ARCHIVED_TITLE             = "Count of Rows Archived";
const SPECIFIED_INVALID_COLUMN_VALUE_TITLE     = "Invalid Value Specified";
const SET_DEFAULT_PLANTING_DATE_TITLE          = "Set Default Planting Date";
const ARCHIVE_PLANTING_DATE_TITLE              = "Archive Planting Date";
const INSERT_EMPTY_ROWS_TITLE                  = "Insert Empty Rows";
const ABOUT_TITLE                              = "About Tree Application Spreadsheet";

const STREET_SUFFIXES = [
  ["Ave",   "Avenue"],
  ["Cir",   "Circle"],
  ["Ln",    "Lane"],
  ["Pk",    "Park"],
  ["Prk",   "Park"],
  ["Pl",    "Place"],
  ["Rd",    "Road"],
  ["Sq",    "Square"],
  ["St",    "Street"],
  ["Ter",   "Terrace"],
  ["Terr",  "Terrace"],
  ["Wy",    "Way"]
];

const SET_LIMITED_ACCESS = {
  inheritedPermissionsDisabled: true
};

const SET_VIEW_ACCESS = {
  type: "anyone",
  role: "reader"
};

const SET_DRIVE_SUPPORT = {
  supportsAllDrives: true
};

function onOpen(e) {
  let ui = SpreadsheetApp.getUi();

  ui.
    createMenu(NEWTON_TREE_CONSERVANCY_MENU).
      addItem(SET_DEFAULT_PLANTING_MENU_ITEM, "onSetDefaultPlantingDate").
      addItem(INSERT_EMPTY_ROWS_MENU_ITEM, "onInsertEmptyRows").
      addSeparator().
      addItem(ARCHIVE_PLANTING_DATE_MENU_ITEM, "onArchivePlantingDate").
      addSeparator().
      addItem(ABOUT_MENU_ITEM, "onAbout").
      addToUi();
}

function onEdit(e) {
  let sheet = e.source.getActiveSheet();
  let range = sheet.getRange(PLANTING_DATE_RANGE);

  if (sheet.getSheetId() == range.getSheet().getSheetId()) {
    if ((e.value != undefined) && (e.range.rowEnd > 1) && (range.getLastColumn() == e.range.columnEnd)) {
      let resolvedValue = resolvePlantingDate_(e.value);

      if (resolvedValue == null) {
        let ui         = SpreadsheetApp.getUi();
        let columnName = sheet.getRange(sheet.getRange(FORM_HEADINGS_RANGE).getLastRow(), range.getColumn()).getValue();

        ui.alert(`${SPECIFIED_INVALID_COLUMN_VALUE_TITLE} for ${columnName}`,
          `Value "${e.value}" is invalid. Please specify "YYYY" followed by "Spring" or "Fall" with one space between the year and season, and the first letter of the season capitalized.\n\nExample: 2024 Spring`,
          ui.ButtonSet.OK);

        e.range.setValue("");
      }
      else {
        e.range.setValue(resolvedValue);
      }
    }
    else {
      range = sheet.getRange(GROUP_LEADER_RANGE);

      if (sheet.getSheetId() == range.getSheet().getSheetId()) {
        if ((e.range.rowEnd > 1) && (range.getLastColumn() == e.range.columnEnd)) {
          if (e.value != undefined) {
            if (e.value.toLowerCase() == "no") {
              e.range.setValue("No");
              sheet.getRange(e.range.rowEnd, sheet.getRange(GROUP_LEADER_TREE_RECIPIENT_RANGE).getColumn()).setValue("");
            }
            else if (e.value.toLowerCase() == "yes") {
              e.range.setValue("Yes");

              let columnIndex = sheet.getRange(GROUP_LEADER_TREE_RECIPIENT_RANGE).getColumn();
              let numTreesReq = sheet.getRange(e.range.rowEnd, sheet.getRange(NUMBER_OF_TREES_REQUESTED_RANGE).getColumn()).getValue();

              sheet.getRange(e.range.rowEnd, columnIndex).setValue((numTreesReq > 0 ? "Yes" : "No"));
            }
            else {
              e.range.setValue(e.oldValue);
            }
          }
          else {
            e.range.setValue(e.oldValue);
          }
        }
      }
    }
  }
}

function onSubmit(e) {
  let sheet    = e.range.getSheet();
  let rowIndex = e.range.getRow();
  let rowRange = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn());

  rowRange.clearFormat();
  rowRange.setVerticalAlignment("top");

  let columnIndex = sheet.getRange(GROUP_LEADER_RANGE).getColumn();
  let cellRange   = sheet.getRange(rowIndex, columnIndex);
  let cellValue   = cellRange.getValue();

  let isLeaderApp   = null;
  let groupName     = null;
  let isGroupMember = true;

  if ("Yes" == cellValue) {
    columnIndex = sheet.getRange(GROUP_NAME_LEADER_RANGE).getColumn();
    cellRange   = sheet.getRange(rowIndex, columnIndex);
    cellValue   = cellRange.getValue();
    isLeaderApp = true;
  }
  else {
    columnIndex = sheet.getRange(GROUP_NAME_MEMBER_RANGE).getColumn();
    cellRange   = sheet.getRange(rowIndex, columnIndex);
    cellValue   = cellRange.getValue();
    isLeaderApp = false;
  }

  columnIndex = sheet.getRange(GROUP_NAME_RANGE).getColumn();
  cellRange   = sheet.getRange(rowIndex, columnIndex);
  cellValue   = normalizeString_(cellValue);

  if (cellValue.length > 0) {
    cellValue = cellValue.toLowerCase().
      replaceAll("group", "").
      trim();

    let cellParts = cellValue.split(/\s+/);
    let cellIndex = 0;
    let cellToken = "";

    cellValue = "";

    if (Number.isInteger(Number(cellParts[0]))) {
      cellParts.splice(0, 1);
    }

    cellParts.forEach(function(e) {
      if (cellIndex > 0) {
        cellValue += " ";
      }

      cellToken = e.charAt(0).toUpperCase() + e.slice(1);

      cellIndex++;

      if (cellIndex == cellParts.length) {
        cellToken = cellToken.replaceAll(".", "");

        let cellSuffix = STREET_SUFFIXES.find((s) => (s[0] == cellToken));

        if (cellSuffix != undefined) {
          cellToken = cellSuffix[1];
        }
      }

      cellValue += cellToken;
    });
  }
  else {
    let groupLeaderRange              = sheet.getRange(rowIndex, sheet.getRange(GROUP_LEADER_RANGE).getColumn());
    let groupLeaderTreeRecipientRange = sheet.getRange(rowIndex, sheet.getRange(GROUP_LEADER_TREE_RECIPIENT_RANGE).getColumn());

    if (!((groupLeaderRange.getValue() == "Yes") && (groupLeaderTreeRecipientRange.getValue() == "No"))) {
      cellValue      = sheet.getRange(DEFAULT_GROUP_NAME_RANGE).getValue();
      isGroupMember = false;

      groupLeaderRange.setValue("No");
      groupLeaderTreeRecipientRange.setValue("");
    }
    else {
      rowRange.setFontWeight("bold").setFontStyle("italic");
    }
  }

  groupName = cellValue;
  cellRange.setValue(groupName);

  let defaultPlantingDate = PropertiesService.getDocumentProperties().getProperty(DEFAULT_PLANTING_DATE_NAME_PROP);

  if ((defaultPlantingDate != null) && (defaultPlantingDate.trim().length > 0)) {
    cellRange = sheet.getRange(rowIndex, sheet.getRange(PLANTING_DATE_RANGE).getColumn());
    cellRange.setValue(defaultPlantingDate);
  }

  let applicantContactDataRanges = [
    [sheet.getRange(rowIndex, sheet.getRange(EMAIL_ADDRESS_RANGE).getColumn()), normalizeEmailAddress_],
    [sheet.getRange(rowIndex, sheet.getRange(FIRST_NAME_RANGE).getColumn()),    normalizeName_],
    [sheet.getRange(rowIndex, sheet.getRange(LAST_NAME_RANGE).getColumn()),     normalizeName_]
  ];
  let planterContactDataRanges = [
    [sheet.getRange(rowIndex, sheet.getRange(PLANTER_EMAIL_ADDRESS_RANGE).getColumn()), normalizeEmailAddress_],
    [sheet.getRange(rowIndex, sheet.getRange(PLANTER_FIRST_NAME_RANGE).getColumn()),    normalizeName_],
    [sheet.getRange(rowIndex, sheet.getRange(PLANTER_LAST_NAME_RANGE).getColumn()),     normalizeName_]
  ];

  applicantContactDataRanges.forEach(function(r) {
    r[0].setValue(r[1](r[0].getValue()));
  });
  planterContactDataRanges.forEach(function(r) {
    r[0].setValue(r[1](r[0].getValue()));
  });

  if (applicantContactDataRanges[0][0].getValue() == planterContactDataRanges[0][0].getValue()) {
    planterContactDataRanges.forEach((r) => r[0].setValue(""));
  }

  cellRange = sheet.getRange(rowIndex, sheet.getRange(STREET_ADDRESS_RANGE).getColumn());
  cellRange.setValue(normalizeStreetAddress_(cellRange.getValue()));

  cellRange = sheet.getRange(rowIndex, sheet.getRange(NUMBER_OF_TREES_REQUESTED_RANGE).getColumn());
  cellValue = cellRange.getValue();

  if (cellValue.length == 0) {
    cellRange.setValue(0);
  }

  cellRange = sheet.getRange(rowIndex, sheet.getRange(TREE_LOCATIONS_RANGE).getColumn());
  cellRange.setValue(normalizeTreeLocations_(cellRange.getValue()));

  cellRange = sheet.getRange(EMAIL_ADDRESS_RANGE);
  cellValue = sheet.getRange(rowIndex, cellRange.getColumn()).getValue();

  let hits = cellRange.createTextFinder(cellValue).matchEntireCell(true).findAll();

  if (hits.length > 1) {
    let markSet = [];

    hits.forEach(function(h) {
      markSet.push(h.getRow());
    });

    if (markSet.length > 1) {
      markSet.forEach(function(r) {
        sheet.getRange(r, 1, 1, sheet.getLastColumn()).setFontWeight("bold");
      }
    )};
  }

  let senderName   = sheet.getRange(APPL_ACK_EMAIL_SENDER_NAME_RANGE).getValue();
  let replyTo      = sheet.getRange(APPL_ACK_EMAIL_REPLY_TO_RANGE).getValue();
  let subject      = sheet.getRange(APPL_ACK_EMAIL_SUBJECT_RANGE).getValue();
  let bodyTemplate = HtmlService.createTemplateFromFile(sheet.getRange(APPL_ACK_EMAIL_BODY_TEMPLATE_RANGE).getValue());

  bodyTemplate.isLeaderApp = isLeaderApp;
  bodyTemplate.groupName   = isGroupMember ? groupName : null;

  let body = bodyTemplate.evaluate().getContent();

  MailApp.sendEmail(
    cellValue,
    subject,
    null,
    {
      htmlBody: body,
      replyTo : replyTo,
      name    : senderName
    }
  );
}

function onSetDefaultPlantingDate() {
  let range = SpreadsheetApp.getActiveSpreadsheet().getRange(PLANTING_DATE_RANGE);
  let sheet = range.getSheet();
  let ui    = SpreadsheetApp.getUi();

  let response = ui.prompt(SET_DEFAULT_PLANTING_DATE_TITLE,
    `Enter the default planting date that will be assigned to incoming applications. Please specify \"YYYY\" followed by \"Spring\" or \"Fall\" with one space between the year and season, and the first letter of the season capitalized.\n\nExample: 2024 Spring":`,
    ui.ButtonSet.OK_CANCEL);

  let defaultPlantingDate = response.getResponseText();

  if (response.getSelectedButton() == ui.Button.OK) {
    if (defaultPlantingDate.length > 0) {
      let resolvedValue = resolvePlantingDate_(defaultPlantingDate);

      if (resolvedValue == null) {
        ui.alert(`${SET_DEFAULT_PLANTING_DATE_TITLE}`,
          `Value "${defaultPlantingDate}" is invalid. Please specify "YYYY" followed by "Spring" or "Fall" with one space between the year and season, and the first letter of the season capitalized.\n\nExample: 2024 Spring`,
          ui.ButtonSet.OK);
      }
      else {
        PropertiesService.getDocumentProperties().setProperty(DEFAULT_PLANTING_DATE_NAME_PROP, resolvedValue);
      }
    }
    else {
      PropertiesService.getDocumentProperties().deleteProperty(DEFAULT_PLANTING_DATE_NAME_PROP);

      ui.alert(SET_DEFAULT_PLANTING_DATE_TITLE,
        `You did not specify a default planting date. Consequently, automatic assignment of planting date for incoming applications will be disabled.`,
        ui.ButtonSet.OK);
    }
  }
}

function onInsertEmptyRows() {
  let range    = SpreadsheetApp.getActiveSpreadsheet().getRange(PLANTING_DATE_RANGE);
  let sheet    = range.getSheet();
  let ui       = SpreadsheetApp.getUi();
  let rowIndex = range.getLastRow();

  let response = ui.prompt(INSERT_EMPTY_ROWS_TITLE,
    `Enter the number of empty rows to insert. You may specify up to ${INSERT_EMPTY_ROWS_MAX} rows. The empty rows will be inserted starting at row ${rowIndex}:`,
    ui.ButtonSet.OK_CANCEL);

  if (response.getSelectedButton() == ui.Button.OK) {
    let rowCount = Number.parseInt(response.getResponseText());

    if (Number.isInteger(rowCount) && (rowCount > 0)) {
      if (rowCount <= INSERT_EMPTY_ROWS_MAX) {
        let rowTimestamp = new Date();

        while (rowCount-- > 0) {
          sheet.insertRowsBefore(rowIndex, 1);
          sheet.getRange(rowIndex++, 1).setValue(rowTimestamp);

          rowTimestamp.setSeconds(rowTimestamp.getSeconds() + 1);
        }
      }
      else {
        ui.alert(INSERT_EMPTY_ROWS_TITLE,
          `You may not specify more than ${INSERT_EMPTY_ROWS_MAX} rows.`,
          ui.ButtonSet.OK);
      }
    }
    else {
      ui.alert(INSERT_EMPTY_ROWS_TITLE,
        `${response.getResponseText()} is not a valid number.`,
        ui.ButtonSet.OK);
    }
  }
}

function onArchivePlantingDate() {
  let ui = SpreadsheetApp.getUi();

  let response = ui.prompt(ARCHIVE_PLANTING_DATE_TITLE,
    "Enter the planting date you want to archive. Please specify \"YYYY\" followed by \"Spring\" or \"Fall\" with one space between the year and season, and the first letter of the season capitalized.\n\nExample: 2024 Spring",
    ui.ButtonSet.OK_CANCEL);

  if (response.getSelectedButton() == ui.Button.OK) {
    let plantingDate = resolvePlantingDate_(response.getResponseText());

    if (plantingDate != null) {
      let file        = SpreadsheetApp.getActiveSpreadsheet();
      let searchIndex = file.getRange(PLANTING_DATE_RANGE).getColumn() - 1;
      let srcRange    = file.getRange(FORM_DATA_RANGE);
      let srcSheet    = srcRange.getSheet();
      let srcRow      = srcSheet.getRange(HEADER_ROW_RANGE).getRow();
      let srcName     = srcSheet.getName();
      let dstName     = `${plantingDate} Archive`;

      let appData = srcRange.getValues();
      let srcData = appData.filter(row => row[searchIndex] != plantingDate);
      let dstData = appData.filter(row => row[searchIndex] == plantingDate);

      if (dstData.length > 0) {
        dstData.forEach(function(e) {
          e.splice(-2, 2);
        });

        let queryRange = file.getRange(ALL_REQUESTS_BY_ZIP_CODE_QUERY_RANGE);
        let dstSheet   = file.insertSheet(dstName, queryRange.getSheet().getIndex());
        let zipCodeA1  = srcSheet.getRange(ZIP_CODE_RANGE).getA1Notation().replace(/\d+/g, "");

        dstSheet.getRange(zipCodeA1).setNumberFormat("@");
        srcSheet.getRange(srcRow, 1, 1, srcSheet.getLastColumn()).copyTo(dstSheet.getRange("A1"));
        dstSheet.getRange(dstSheet.getLastRow() + 1, 1, dstData.length, dstData[0].length).setValues(dstData);
        dstSheet.deleteColumn(srcSheet.getRange(GROUP_NAME_MEMBER_RANGE).getColumn());
        dstSheet.deleteColumn(srcSheet.getRange(GROUP_NAME_LEADER_RANGE).getColumn());
        dstSheet.setFrozenRows(1);

        let lastRow    = dstSheet.getLastRow();
        let lastColumn = dstSheet.getLastColumn();

        dstSheet.getRange(1, 1, 1, lastColumn).setVerticalAlignment("bottom");
        dstSheet.getRange(2, 1, (lastRow - 1), lastColumn).setVerticalAlignment("top");
        dstSheet.getRange(2, 1, (lastRow - 1), 1).setNumberFormat(TIMESTAMP_FORMAT);

        let maxRows = dstSheet.getMaxRows();
        
        if ((maxRows - lastRow) > 0) {
          dstSheet.deleteRows((lastRow + 1), (maxRows - lastRow));
        }

        let maxColumns = dstSheet.getMaxColumns();
        
        if ((maxColumns - lastColumn) > 0) {
          dstSheet.deleteColumns((lastColumn + 1), (maxColumns - lastColumn));
        }

        srcRange.clear();
        srcSheet.getRange(zipCodeA1).setNumberFormat("@");
        srcSheet.deleteRows(srcRange.getRowIndex() + 1, dstData.length);

        if (srcData.length > 0) {
          srcSheet.getRange(srcRange.getRow(), 1, srcData.length, srcData[0].length).setValues(srcData);
        }

        let query      = queryRange.getFormula();
        let srcDataRef = `'${srcName}'!${ALL_REQUESTS_BY_ZIP_CODE_QUERY_REF};`;
        let dstDataRef = `'${dstName}'!${ALL_REQUESTS_BY_ZIP_CODE_QUERY_REF};`;

        queryRange.setFormula(query.replace(srcDataRef, srcDataRef + dstDataRef));
      }

      let rootFolder      = DriveApp.getFolderById(file.getRange(ROOT_SPREADSHEET_FOLDER_RANGE).getValue());
      let plantingFolders = rootFolder.getFoldersByName(plantingDate);

      if (plantingFolders.hasNext()) {
        let plantingFolder   = plantingFolders.next();
        let plantingFolderId = plantingFolder.getId();

        archiveFolder_(plantingFolder);

        Drive.Files.update(SET_LIMITED_ACCESS, plantingFolderId);
        Drive.Permissions.create(SET_VIEW_ACCESS, plantingFolderId, SET_DRIVE_SUPPORT);
      }
      else {
        ui.alert(PLANTNG_DATE_FOLDER_NOT_FOUND_TITLE,
          `Folder ${plantingDate} not found. Run ${ARCHIVE_PLANTING_DATE_MENU_ITEM}, specifying the correct name for the folder.`,
          ui.ButtonSet.OK);
      }

      ui.alert(COUNT_OF_ROWS_ARCHIVED_TITLE,
        `Number of rows archived for ${plantingDate} is ${dstData.length}.`,
        ui.ButtonSet.OK);
    }
    else if (plantingDate == undefined) {
      ui.alert(`${ARCHIVE_PLANTING_DATE_TITLE}`,
        `Value "${response.getResponseText()}" is invalid. Please specify "YYYY" followed by "Spring" or "Fall" with one space between the year and season, and the first letter of the season capitalized.\n\nExample: 2024 Spring`,
          ui.ButtonSet.OK);
    }
  }
}

function onAbout() {
  let ui                  = SpreadsheetApp.getUi();
  let defaultPlantingDate = PropertiesService.getDocumentProperties().getProperty(DEFAULT_PLANTING_DATE_NAME_PROP) ?? DEFAULT_PLANTING_DATE_NOT_SPECIFIED;

  ui.alert(ABOUT_TITLE,
    `Version
    ${DEPLOYMENT_VERSION}

    Default planting date
    ${defaultPlantingDate}


    Newton Tree Conservancy
    www.newtontreeconservancy.org`,
    ui.ButtonSet.OK);
}

function normalizeString_(value) {
  return value.toString().trim();
}

function normalizeName_(name) {
  let normalizedName = normalizeString_(name);

  if (normalizedName.search(/[\s+\-]/) != -1) {
    let parts     = [];
    let separator = null;

    let tokens = normalizedName.trim().split(/([\s+\-])/);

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
  else {
    normalizedName = normalizedName.charAt(0).toUpperCase() + normalizedName.slice(1);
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

function normalizeTreeLocations_(treeLocations) {
  let normalizedTreeLocations = normalizeString_(treeLocations);

  if (normalizedTreeLocations.length > 0) {
    normalizedTreeLocations = normalizedTreeLocations.charAt(0).toUpperCase() + normalizedTreeLocations.slice(1);
  }

  return normalizedTreeLocations;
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

function resolvePlantingDate_(value) {
  let resolvedValue = null;

  if ((value != undefined) && (value != null)) {
    let parts = value.trim().split(/\s+/);

    if (parts.length == 2) {
      if (/^\d{4}$/.test(parts[0])) {
        if ((parts[1] == "Spring") || (parts[1] == "Fall")) {
          resolvedValue = parts[0] + " " + parts[1];
        }
      }
      else if (/^\d{4}$/.test(parts[1])) {
        if ((parts[0] == "Spring") || (parts[0] == "Fall")) {
          resolvedValue = parts[1] + " " + parts[0];
        }
      }
    }
  }

  return resolvedValue
}

function archiveFolder_(folder) {
  let files = folder.getFiles();

  while (files.hasNext()) {
    let file = files.next();
    let type = file.getMimeType();

    if (type == MimeType.GOOGLE_SHEETS) {
      archiveSpreadsheet_(file);
    }
  }

  let folders = folder.getFolders();

  while (folders.hasNext()) {
    archiveFolder_(folders.next());
  }
}

function archiveSpreadsheet_(file) {
  try {
    DirectorSheetLib.onArchiveSpreadsheet(SpreadsheetApp.open(file));
  }
  catch (e) {
    // might be a spreadsheet, but perhaps not an instrumented director spreadsheet
  }
}

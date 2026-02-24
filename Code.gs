function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Key Event Tools')
    .addItem('Auto Update click_to_call Events', 'autoUpdateKeyEventCountingMethod')
    .addToUi();
}

function autoUpdateKeyEventCountingMethod() {
  const SPREADSHEET_ID = 'Enter spreadsheet id';
  const SHEET_NAME = 'AccountIDs';
  const LOG_SHEET = 'Execution Logs';
  const targetEventName = 'click_to_call';

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  let logSheet = ss.getSheetByName(LOG_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange('A1:D1').setValues([['Account ID', 'Property ID', 'Status', 'Timestamp']]);
    Logger.log('Created sheet: ' + SHEET_NAME);
    return;
  }

  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET);
    logSheet.appendRow(['Timestamp', 'Account ID', 'Property ID', 'Status']);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('No account IDs found.');
    return;
  }

  const accountRows = sheet.getRange(2, 1, lastRow - 1, 4).getValues();

  for (let i = 0; i < accountRows.length; i++) {
    const [accountId] = accountRows[i];
    const accountResource = `accounts/${accountId}`;
    const now = new Date();

    try {
      // Step 1: Fetch properties under account
      let pageToken = null;
      do {
        const response = AnalyticsAdmin.Properties.list({
          filter: `parent:${accountResource}`,
          pageToken: pageToken,
          pageSize: 100
        });

        const properties = response.properties || [];
        for (const property of properties) {
          const propertyId = property.name.split('/')[1];
          let status = '';

          try {
            const propPath = `properties/${propertyId}`;
            const resp = AnalyticsAdmin.Properties.KeyEvents.list(propPath);
            const keyEvents = resp.keyEvents || [];
            const ke = keyEvents.find(e => e.eventName === targetEventName);

            if (!ke) {
              const createPayload = {
                eventName: targetEventName,
                countingMethod: 'ONCE_PER_SESSION'
              };
              AnalyticsAdmin.Properties.KeyEvents.create(createPayload, propPath);
              status = 'Created and marked as key event';
            } else if (ke.countingMethod !== 'ONCE_PER_SESSION') {
              const updatedKeyEvent = {
                name: ke.name,
                countingMethod: 'ONCE_PER_SESSION'
              };
              AnalyticsAdmin.Properties.KeyEvents.patch(
                updatedKeyEvent,
                ke.name,
                { updateMask: 'counting_method' }
              );
              status = 'Updated counting method to ONCE_PER_SESSION';
            } else {
              status = 'Already marked as key event with correct method';
            }

            sheet.appendRow([accountId, propertyId, status, now]);
            logSheet.appendRow([now, accountId, propertyId, status]);

          } catch (innerErr) {
            const errorMsg = `Error for property ${propertyId}: ${innerErr.message}`;
            sheet.appendRow([accountId, propertyId, errorMsg, now]);
            logSheet.appendRow([now, accountId, propertyId, errorMsg]);
          }
        }

        pageToken = response.nextPageToken;
      } while (pageToken);

    } catch (e) {
      const errorMsg = `Error fetching properties for account ${accountId}: ${e.message}`;
      sheet.appendRow([accountId, '', errorMsg, now]);
      logSheet.appendRow([now, accountId, '', errorMsg]);
    }

    if ((i + 1) % 5 === 0) {
      Utilities.sleep(10000);
    }
  }

  SpreadsheetApp.getUi().alert('Click_to_call key event sync complete.');
}

// ===== PART 3 of 6 =====
// ========== BANNED CHECK ==========
// BANNED tab columns are found by header name:
//   TEAM NAME | WHATSAPP NUMBER | EMAIL | DAYS
// DAYS empty  = banned until you remove the row.
// DAYS = 3    = banned for 3 days (72 hours) from
//               the moment the script first sees
//               the row, then the row is deleted.
// A team is banned if its name, WhatsApp number
// or email matches (any one is enough).
// The script adds a "BANNED ON" column itself.

// Finds the BANNED tab (ignores extra spaces
// and letter case). Returns null if missing.
function getBannedSheet() {
  const ss = openSS(TEMP_ID);
    const sheets = ss.getSheets();

      const found = sheets.find(s =>
          s.getName().trim().toUpperCase() ===
              BANNED_TAB
                );

                  if (!found) {
                      Logger.log(
                            'Tabs seen: ' +
                                  sheets
                                          .map(s => '[' + s.getName() + ']')
                                                  .join(' ')
                                                      );
                                                        }

                                                          return found || null;
                                                          }

                                                          // Ban name rule: capital letters, spaces and
                                                          // hyphens are ignored. Icons and other symbols
                                                          // still count as different characters.
                                                          function banKey(value) {
                                                            return String(value || '')
                                                                .toLowerCase()
                                                                    .replace(/[\s_\-\u2010-\u2015]+/g, '');
                                                                    }

                                                                    // Email rule: capital letters and spaces are ignored.
                                                                    function banEmail(value) {
                                                                      return String(value || '').toLowerCase().trim();
                                                                      }

                                                                      // Finds the BANNED columns by header name.
                                                                      function banColumns(sheet) {
                                                                        const lastCol = Math.max(sheet.getLastColumn(), 2);
                                                                          const headers = sheet
                                                                              .getRange(1, 1, 1, lastCol)
                                                                                  .getValues()[0]
                                                                                      .map(norm);

                                                                                        const team = headers.findIndex(
                                                                                            h => h.includes('team') && !isMail(h)
                                                                                              );
                                                                                                const phone = headers.findIndex(isPhoneHeader);

                                                                                                  return {
                                                                                                      team: team > -1 ? team : 0,
                                                                                                          phone: phone > -1 ? phone : 1,
                                                                                                              email: headers.findIndex(h => isMail(h)),
                                                                                                                  days: headers.findIndex(h => h.startsWith('day')),
                                                                                                                      on: headers.findIndex(h => h === 'bannedon'),
                                                                                                                          lastCol: lastCol
                                                                                                                            };
                                                                                                                            }

                                                                                                                            // "3", "3 days", 3  ->  3.   Empty / bad -> 0.
                                                                                                                            function parseDays(value) {
                                                                                                                              const m = String(value == null ? '' : value)
                                                                                                                                  .match(/\d+/);
                                                                                                                                    const n = m ? Number(m[0]) : 0;
                                                                                                                                      return n > 0 ? n : 0;
                                                                                                                                      }

                                                                                                                                      // Reads the BANNED ON cell as milliseconds.
                                                                                                                                      function banStartMs(value) {
                                                                                                                                        if (value instanceof Date) return value.getTime();

                                                                                                                                          const s = String(value == null ? '' : value).trim();
                                                                                                                                            if (!s) return null;

                                                                                                                                              const t = Date.parse(s);
                                                                                                                                                return isNaN(t) ? null : t;
                                                                                                                                                }

                                                                                                                                                // True when a timed ban has run out.
                                                                                                                                                function banExpired(days, startMs) {
                                                                                                                                                  return startMs !== null &&
                                                                                                                                                      Date.now() >= startMs + days * 86400000;
                                                                                                                                                      }

                                                                                                                                                      // Stamps the start time of new timed bans and
                                                                                                                                                      // deletes bans whose days have run out.
                                                                                                                                                      // Called every minute by dailyScheduler.
                                                                                                                                                      function maintainBanList() {
                                                                                                                                                        const sheet = getBannedSheet();
                                                                                                                                                          if (!sheet || sheet.getLastRow() < 2) return;

                                                                                                                                                            if (!banNeedsWork(sheet)) return;

                                                                                                                                                              const lock = getLock();
                                                                                                                                                                try {
                                                                                                                                                                    applyBanMaintenance(sheet);
                                                                                                                                                                      } finally {
                                                                                                                                                                          lock.releaseLock();
                                                                                                                                                                            }
                                                                                                                                                                            }

                                                                                                                                                                            // Quick read-only check, so no lock is needed
                                                                                                                                                                            // on the many minutes when nothing changes.
                                                                                                                                                                            function banNeedsWork(sheet) {
                                                                                                                                                                              const cols = banColumns(sheet);
                                                                                                                                                                                if (cols.days === -1) return false;

                                                                                                                                                                                  const rows = sheet
                                                                                                                                                                                      .getRange(2, 1, sheet.getLastRow() - 1, cols.lastCol)
                                                                                                                                                                                          .getValues();

                                                                                                                                                                                            return rows.some(row => {
                                                                                                                                                                                                const days = parseDays(row[cols.days]);
                                                                                                                                                                                                    if (!days) return false;
                                                                                                                                                                                                        if (cols.on === -1) return true;

                                                                                                                                                                                                            const start = banStartMs(row[cols.on]);
                                                                                                                                                                                                                return start === null ||
                                                                                                                                                                                                                      banExpired(days, start);
                                                                                                                                                                                                                        });
                                                                                                                                                                                                                        }

                                                                                                                                                                                                                        function applyBanMaintenance(sheet) {
                                                                                                                                                                                                                          let cols = banColumns(sheet);
                                                                                                                                                                                                                            if (cols.days === -1) return;

                                                                                                                                                                                                                              // Create the BANNED ON column once.
                                                                                                                                                                                                                                if (cols.on === -1) {
                                                                                                                                                                                                                                    sheet
                                                                                                                                                                                                                                          .getRange(1, sheet.getLastColumn() + 1)
                                                                                                                                                                                                                                                .setValue('BANNED ON');
                                                                                                                                                                                                                                                    cols = banColumns(sheet);
                                                                                                                                                                                                                                                      }

                                                                                                                                                                                                                                                        const lastRow = sheet.getLastRow();
                                                                                                                                                                                                                                                          if (lastRow < 2) return;

                                                                                                                                                                                                                                                            const rows = sheet
                                                                                                                                                                                                                                                                .getRange(2, 1, lastRow - 1, cols.lastCol)
                                                                                                                                                                                                                                                                    .getValues();

                                                                                                                                                                                                                                                                      const stamp = Utilities.formatDate(
                                                                                                                                                                                                                                                                          new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"
                                                                                                                                                                                                                                                                            );
                                                                                                                                                                                                                                                                              const toDelete = [];

                                                                                                                                                                                                                                                                                rows.forEach((row, i) => {
                                                                                                                                                                                                                                                                                    const days = parseDays(row[cols.days]);
                                                                                                                                                                                                                                                                                        if (!days) return;

                                                                                                                                                                                                                                                                                            const start = banStartMs(row[cols.on]);

                                                                                                                                                                                                                                                                                                if (start === null) {
                                                                                                                                                                                                                                                                                                      const cell = sheet.getRange(i + 2, cols.on + 1);
                                                                                                                                                                                                                                                                                                            cell.setNumberFormat('@');
                                                                                                                                                                                                                                                                                                                  cell.setValue(stamp);
                                                                                                                                                                                                                                                                                                                        Logger.log(
                                                                                                                                                                                                                                                                                                                                'BAN STARTED: ' + row[cols.team] +
                                                                                                                                                                                                                                                                                                                                        ' for ' + days + ' day(s)'
                                                                                                                                                                                                                                                                                                                                              );
                                                                                                                                                                                                                                                                                                                                                  } else if (banExpired(days, start)) {
                                                                                                                                                                                                                                                                                                                                                        toDelete.push(i + 2);
                                                                                                                                                                                                                                                                                                                                                            }
                                                                                                                                                                                                                                                                                                                                                              });

                                                                                                                                                                                                                                                                                                                                                                // Delete from the bottom so row numbers stay valid.
                                                                                                                                                                                                                                                                                                                                                                  toDelete.reverse().forEach(rowNumber => {
                                                                                                                                                                                                                                                                                                                                                                      Logger.log(
                                                                                                                                                                                                                                                                                                                                                                            'BAN ENDED, ROW REMOVED: row ' + rowNumber
                                                                                                                                                                                                                                                                                                                                                                                );
                                                                                                                                                                                                                                                                                                                                                                                    sheet.deleteRow(rowNumber);
                                                                                                                                                                                                                                                                                                                                                                                      });
                                                                                                                                                                                                                                                                                                                                                                                      }

                                                                                                                                                                                                                                                                                                                                                                                      // Read once per run, not once per response.
                                                                                                                                                                                                                                                                                                                                                                                      let BAN_LIST = null;

                                                                                                                                                                                                                                                                                                                                                                                      function loadBanList() {
                                                                                                                                                                                                                                                                                                                                                                                        if (BAN_LIST) return BAN_LIST;

                                                                                                                                                                                                                                                                                                                                                                                          BAN_LIST = [];
                                                                                                                                                                                                                                                                                                                                                                                            const sheet = getBannedSheet();

                                                                                                                                                                                                                                                                                                                                                                                              if (!sheet) {
                                                                                                                                                                                                                                                                                                                                                                                                  Logger.log(
                                                                                                                                                                                                                                                                                                                                                                                                        'WARNING: BANNED tab missing. Ban check skipped.'
                                                                                                                                                                                                                                                                                                                                                                                                            );
                                                                                                                                                                                                                                                                                                                                                                                                                return BAN_LIST;
                                                                                                                                                                                                                                                                                                                                                                                                                  }

                                                                                                                                                                                                                                                                                                                                                                                                                    const lastRow = sheet.getLastRow();
                                                                                                                                                                                                                                                                                                                                                                                                                      if (lastRow < 2) return BAN_LIST;

                                                                                                                                                                                                                                                                                                                                                                                                                        const cols = banColumns(sheet);

                                                                                                                                                                                                                                                                                                                                                                                                                          sheet
                                                                                                                                                                                                                                                                                                                                                                                                                              .getRange(2, 1, lastRow - 1, cols.lastCol)
                                                                                                                                                                                                                                                                                                                                                                                                                                  .getValues()
                                                                                                                                                                                                                                                                                                                                                                                                                                      .forEach(row => {
                                                                                                                                                                                                                                                                                                                                                                                                                                            const days = cols.days > -1
                                                                                                                                                                                                                                                                                                                                                                                                                                                    ? parseDays(row[cols.days]) : 0;

                                                                                                                                                                                                                                                                                                                                                                                                                                                          BAN_LIST.push({
                                                                                                                                                                                                                                                                                                                                                                                                                                                                  team: banKey(row[cols.team]),
                                                                                                                                                                                                                                                                                                                                                                                                                                                                          phone: normPhone(row[cols.phone]),
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  email: cols.email > -1
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            ? banEmail(row[cols.email]) : '',
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    days: days,
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            start: days && cols.on > -1
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      ? banStartMs(row[cols.on]) : null
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            });
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                });

                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  return BAN_LIST;
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  }
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  // ===== END OF PART 3 (next: Part 4) =====
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  
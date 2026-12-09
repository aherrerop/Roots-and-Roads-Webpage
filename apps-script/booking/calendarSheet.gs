/* ============================ CALENDAR — RETIRED (booking side) ====================
   The Tours Calendar is a MANAGERS-ONLY view inside the guide portal (Carlos opens it
   and screenshots it if he wants — no links, no shared sheet). It is built server-side
   in the CONTROL project from the feed, so NOTHING is needed here.

   This file used to create a background "Calendar" spreadsheet + a 30-min refresh
   trigger. That approach was dropped. rebuildCalendarSheet() is kept ONLY as a
   self-cleanup: when the leftover trigger next fires it deletes itself and trashes the
   stray (private, never-shared) sheet, so no manual cleanup is needed. Safe to delete
   this whole file once the trigger has fired once (check: no 'rebuildCalendarSheet'
   trigger remains and no "Roots & Roads — Tours Calendar" file is left).
*/
function rebuildCalendarSheet() {
  // Delete this handler's leftover time trigger(s).
  try {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'rebuildCalendarSheet') ScriptApp.deleteTrigger(t);
    });
  } catch (e) { try { logError_('calendar cleanup: trigger delete', e, ''); } catch (e2) {} }
  // Trash the stray private Calendar spreadsheet (owned by this account, so it can).
  try {
    const props = PropertiesService.getScriptProperties();
    const id = props.getProperty('CALENDAR_SHEET_ID');
    if (id) { DriveApp.getFileById(id).setTrashed(true); props.deleteProperty('CALENDAR_SHEET_ID'); }
  } catch (e) { try { logError_('calendar cleanup: trash sheet', e, ''); } catch (e2) {} }
}

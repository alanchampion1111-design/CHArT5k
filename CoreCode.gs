/* -------------------------------------------------------------------------------------
/
/ This is a client-end Google App Script that resides within the Family Template
/ Google Spreadsheet.  The scope here is limited to local synchronous functions 
/ that are NOT dependent on tunnelled scraping functions.  This was developed as part of
/ phase I although significantly upgraded as a consequence of later phases .
/ The primary five entry-point functions that are bound to macros & keys are:
/   1.  Protect results for each runner (simplified to latest results only)
/       (ProtectEachRunnerResultsSheets - Ctrl+Alt+Shift+4)
/ 	2.  Colour legends in Divisions (distinct for all males and females)
/       (ColourLegendsInDivisions       - Ctrl+Alt+Shift+5)
/   3.  Chart all from Divisions (executed in 4 batches)
/       (ChartAllFromDivisions          - Ctrl+Alt+Shift+6)
/   4.  Append non-parkrun result
/       (AppendNonParkrunResult         - Ctrl+Alt+Shift+3)
/   5.  Extract abstract for App (triggered after 3. Chart)
/       (ExtractAbstractForApp from ExtractSchedule)
/---------------------------------------------------------------------------------------
 */

/**
 * @OnlyCurrentDoc
 *  // Ensure authorisation granted via appsscript.json
 * @scope https://www.googleapis.com/auth/script.external_request
 * @scope https://www.googleapis.com/auth/script.scriptapp
 * @scope https://www.googleapis.com/auth/spreadsheets
 * @scope https://www.googleapis.com/auth/script.container.ui
 * @scope https://www.googleapis.com/auth/userinfo.email
 * 
 */

// Core global constants and variables must be defined within this file IF potentially triggered
const cc = {
  debug: true,            // WARNING: may slow down performance
  defaultDATE: '1-Sep-1939',  // considered a default unknown date (start of WWII)
  resultsStartROW: 3,
  locationINDEX: 0,       // column A on each Results sheet
  dateINDEX: 1,           // column B on each Results sheet
  timeINDEX: 4,           // column E on each Results sheet
  ageGradeINDEX: 5,       // column F on each Results sheet
  eventCOL: 1,            // column A is the event location
  dateCOL: 2,             // column B is the date of event
  runNumCOL: 3,           // column C is the instance # at event
  groupPerfsCOL: 4,       // column D on each Performances chart sheet (e.g. Leagues)
  PBtickBoxCOL: 8,        // column H tick-box on Results sheets, ticked if value in G is PB
  PBtoAgeCatNumCOLS: 5,   // cols H..L for I..K positions between derived cols, H & L
  genderPosnCOL: 9,       // column I on each Results sheet (until on parkrun results page?)
  ageCatPosnCOL: 10,      // column J on each Results sheet
  ageGradePosnCOL: 11,    // column K on each Results sheet
  ageCatCOL: 12,          // column L is the Age Category on event date (derived from DoB)
  pasteCOL: 1,            // Paste Event result starting in 1st column (A)
  runnersNameCOLUMN: "A",     // Runners name in column A 
  runnersSurnameCOLUMN: "B",  // Runners surname in column B
  emailCOL: 4,                // Runners email access per runner in column D
  runnersDoBCOLUMN: "E",      // Runners DoB in column E
  hasPosnsCOLUMN: "L",        // ...has Positions up-to-date (I3:I) based on genderPosnCOL
  numRunsCOL: 14,             // Runners number of runs in column N
  runnersNumRunsCOLUMN: "N",  // Runners number of runs in column N
  resultsDateCOLUMN: "B",     // results Dates on each runner's result sheet
  maxChangeROWS: 3,           // restrict updates by Editors to recent results
  dateFORMAT: 'd-MMM-yy',
  parkrunDateFORMAT: 'dd/MM/yyyy',  // perhaps for UK-based runners?
  universalDateFORMAT: 'yyyy-MM-dd',
  ageGradeFORMAT: '0.0%', // for %age on graphs
  chartYAxisTITLE: 'Age Grade',
  numGroupROWS: 4,        // Group of selected runners info in 4 rows 
  numRunnerROWS: 3,       // ...within group
  groupsStartROW: 9,      // Title, header + lookup legends by gender 
  runnersStartCOL: 3,     // Performance Output sheet start column
  runnersStartROW: 3,
  runnersSheetNAME: 'Runners',
  meritFavEventRUNS: 50,  // threshhold for favoured Event venue for 2nd filtered trend chart
  sinceYearCELL: "G1",    // Runners cell identifies the start year for 3rd focussed chart
  meritNumRunsCELL: "H1", // threshhold of runners who merit a 3rd focussed trend chart
  planetNameCELL: "AC1",  // holds unique planet name (per star). - e.g. Mercury
  numRunsCELL: "F1",      // total number of events run on runner's Results sheet
  resultsTempAgeCatCELL: "G1",  // when DoB omitted initially, at least retain the Age Category temporarily
  resultTABLE: 'Event',   // First Header title in Results sheet
  eventHeaderCELL: "A2",  // Header row is below the Runner name title
  dateHeaderCELL: "B2",   // Date of event (with hyperlink)
  resHeadRANGE: "D2:F2",  // Format of headers consistent for all headers in main table (A1:L2) since Alternating colours
  favHeadRANGE: "Q2:S2",  // Same format as main table for 3 columns only
  favFilterRANGE: "Q2:S", // Filtered table incl. header (fully open-ended)
  favDateRANGE: "Q3:Q",   // Date column data range in filtered table
  favTimeRANGE: "R3:R",   // Time column data range in filtered table
  favAGradeRANGE: "S3:S", // Age Grade column data range in filtered table
  favResultRANGE: "Q3:S", // Filtered table excl. header (reset)
  eventRANGE: "A3:A",     // Event column data range in runner's results table
  favEventCELL: "O2",     // Favoured event venue on runner's result sheet
  extEventCELL: "P2",     // 2nd favourite option
  favEventRunsCELL: "Q1", // number of event runs 
  favDateHeadCELL: "Q2",  // Same as main (unfiltered) Date header (B2)
  timeHeaderCELL: "E2",   // Time duration runner took to run 5km (mm:ss)
  aGradeHeaderCELL: "F2", // Age-independent, Age Grade %age (n.n%)
  favTimeHeadCELL: "R2",  // Same as main (unfiltered) Time header (E2)
  favAGradeHeadCELL: "S2",// Same as main (unfiltered) Age Grade header (F2)
  firstResultCELL: "A3",  // Location of 1st Result
  favFilterCELL: "Q3",    // Filtered favourite formulae
  extEventsCOL: 16,       // Last column if no filter table in Q:S yet for runner
  numFilterCOLS: 3,       // Need 3 columns (Q:S) for filtering favoured Venue
  trendsVenueROW: 24,     // row where favoured event Trends chart appears on runners' sheets (assumes default ends at N22)
  trendsRecentROW: 45,    // row where recent Trends chart appears on runners' sheets (assumes favoured event ends at N43)
  trendsCOL: 14,          // column where Trends charts appear on runners' sheets (col. N)
  trendsBORDER: 2,        // number of pixels around extra Trends chart
  offsetBORDER: 5,        // number pixels around Divisions peer charts
  groupGenderCOL: 2,      // Group gender filter option (used in title also)
  groupParamsCOUNT: 13,   // main header in Divisions sheet (runner parameters start in col 3 below)
  groupStringsCOUNT: 5,   // String parameters from Divisions sheet up to and including Compare Format
  groupValuesCOUNT: 8,    // ...with remaining parameters are numbers or boolean flags
  chartDrawnCOL: 13,      // column M on Divisions division sheet (dynamic tickbox)
  chartCHAIN: 'chartCHAIN', // set property if chaining chart division generation
  divsSHEET: 'Divisions', // sheet with config of all peer charts generation
  recentYRS: 2,           // filter comparison graphs based to most recent years only
  maxTimeSECS: 6*60,      // limit off 6 minutes per GAS script (governs need to batch)
  earliestHOUR: 11,       // 11am is the earliest hour club report is expected
  chartCOL: 2,            // column B on any performances chart sheet
  chartColOFFSET: -2,     // column B from D on any performances chart sheet (e.g. for Leagues)
  trendColOFFSET: 12,     // column N from B on runner's own trend chart sheet
  scrollCOL: 13           // Scroll down when selecting column M beyond the table
};

var cv = {
  activeSpreadsheet: SpreadsheetApp
    .getActiveSpreadsheet(),      // allows dynamic shift to new context
  startTime: Date.now()
};
cv.activeSpreadsheetId = cv.activeSpreadsheet.getId();       // the originator ID
cv.activeSpreadsheetName = cv.activeSpreadsheet.getName();
cv.allRunnersSheet = cv.activeSpreadsheet
  .getSheetByName(cc.runnersSheetNAME);     // ...for new runners from initiating Spreadsheet 
cv.isClubLARGE = cv.activeSpreadsheet.getRangeByName("LARGE_CLUB").getValue();    // TRUE if number of members is over 100 (for performance tuning)
cv.calcsPAUSED = cv.activeSpreadsheet.getRangeByName("CALCS_PAUSED");
cv.chartSECS = cv.activeSpreadsheet.getRangeByName("CHART_SECS").getValue();   // 100-150 secs needed to generate a chart (<12 runners?) 
Logger.log('CHART_SECS: '+cv.chartSECS);
if (cc.debug)
  Logger.log('Current Spreadsheet Id: '+cv.activeSpreadsheetId);

function PauseCalcsOnGenerate() {
  // 🚀 FAILSAFE: Verify ranges exist and validate state before freezing MAP/LAMBDA formulae
  if(cv.isClubLARGE) {
    cv.calcsPAUSED.setValue(true);
    SpreadsheetApp.flush();
  }
}

function ResumeCalcsOnGenerate() {
  // 🚀 FAILSAFE: Verify ranges exist before awaking the MAP/LAMBDA formulae
  if(cv.isClubLARGE) {
    cv.calcsPAUSED.setValue(false);
    SpreadsheetApp.flush();
  }
}

/* ---------------------------------------------------------------------------
/
/   The following definitions and functions support the automatic protection
/   of each runner's result sheets to allow safe entry of results by others.
/   There are two use-case heirarchies of functions:
/
/     1.  ReprotectResultsSheetPerRunner
/           ReprotectResultsSheet*
/             UnprotectResultsSheet (legacy if any)
/             GetProtectResultsRanges (defined on Runners sheet)
/             ReprotectResultsRanges <------------¬
/               UnprotectResultsRangesOnSheet
//              After freeze-protecting earlier results...
/                 GetResultsEditorsForRunner
/                 ProtectResultsRangeByEditor (if any prior)
/
/     2a. AppendNonParkrunResult
/           GetResultsEditorsForRunner
//          If Editor permitted...
/             AppendNewResultRow (for manual entry)
/
/     2b. onEditDetectNeedToReprotect
/           After result entry has completed...
/             ReprotectResultsSheet
/               (*as in 1. above)----------^
/
/  ---------------------------------------------------------------------------
*/

/**
 * Gets two range of results rows to be protected on the active sheet.
 *    @param {number} numRowsChange - max number of rows changeable by Editors
 *  @return {Array of strings} - two distinct ranges to protect: e.g. A1:W,X1:Z  
 */
function GetProtectResultsRanges(
  numRowsChange = cc.maxChangeROWS)
{
  const resultsSheet = SpreadsheetApp.getActiveSheet();
  const runnerNameId = resultsSheet.getName();
  let lastColumn = resultsSheet.getLastColumn();
  let lastRow = resultsSheet.getLastRow();
  let maxRowsChange = Math.min(numRowsChange,lastRow-cc.resultsStartROW);  // dividing line...
  let lastRowFreeze = lastRow-maxRowsChange;
  let rangeFreeze = resultsSheet
    .getRange(1,1,lastRowFreeze,lastColumn)                             // ...all above
    .getA1Notation();                       
  let firstRowChange = lastRowFreeze+1;
  let rangeChange = (maxRowsChange > 0)
    ? resultsSheet
        .getRange(firstRowChange,1,maxRowsChange,lastColumn)            // ...all below (if any)
        .getA1Notation()
    : undefined;
  Logger.log("Protecting edit ranges on results sheet, "+runnerNameId+"...\n"+
    'Owner-only range: '+rangeFreeze+'\n'+
    'Editors range: '+rangeChange+' ('+maxRowsChange+' latest results)');
  return [rangeFreeze,rangeChange];
}

/** LEGACY / SAFEGUARD
 * Unprotect entire sheet if any protection (legacy solution interferes)
 */
function UnprotectResultsSheet(resultsSheet) {
  var protections = resultsSheet
    .getProtections(SpreadsheetApp.ProtectionType.SHEET);
  protections.forEach(p => p.remove());
}

/** OBSOLETE
 * Protect entire sheet with exception (legacy solution OBSOLETE)
 */
function ProtectResultsSheetWithException(resultsSheet,exceptionRange) {
  var sheetProtection = resultsSheet.protect();
  // Only the worksheet owner is permitted to allow this range exception 
  var protectionRange = resultsSheet.getRange(exceptionRange);
  // Exception range to be restricted thereafter
  sheetProtection.setUnprotectedRanges([protectionRange]);
}

/**  OBSOLETE
 * Reallows editing on a range of a protected sheet  (legacy solution OBSOLETE)
 *  Removes existing protection, adds an exception for the specified range,
 *  and reapplies protection with domain edit disabled.
 *    @param {string} rangeNotation - The A1 notation of the range to allow editing.
 */
function ReallowRunnerResultsSheetWithException(rangeNotation) {
  let resultsSheet = SpreadsheetApp.getActiveSheet();
  UnprotectResultsSheet(resultsSheet);
  ProtectResultsSheetWithException(resultsSheet,rangeNotation);
  let runnerNameId = resultsSheet.getName();
  if (cc.debug)
    Logger.log("Reprotected results in sheet, "+runnerNameId+
      " sheet, except for the new results range, "+rangeNotation);
}

/**
 * Gets the list of users permitted to update results for a specific runner.
 *    @param {string} runnerNameId - The unique indexed name of the runner (e.g. Tobias_0)
 *  @return {string[]} An array of users (by email) permitted to update latest results.
 */
function GetResultsEditorsForRunner(runnerNameId) {
  const editorsCOL = 4;     // col D in Runners sheet has permitted results editor(s)
  const [runner,index] = runnerNameId.split('_');
  if (isNaN(index)) {
    Logger.log('ERROR: '+runnerNameId+' is not a valid results sheet');
    return null;
  } else {
    var editorsCell = cv.allRunnersSheet.getRange(cc.runnersStartROW+parseInt(index),editorsCOL);
    if (cc.debug)
      Logger.log(editorsCell.getA1Notation());    // e.g. "D16" for runner_index, Alan_13
    var editorEmails = editorsCell.getValue().split(",");
    editorEmails = editorEmails.map(email => email.trim());
    if (cc.debug)
      Logger.log("Latest results on sheet, "+runnerNameId+" may be added/changed by:\n"
        +editorEmails.join(","));
    return editorEmails;
  }
}

/**
 * Remove any range protections on a runner's result sheet (typically two)
 */
function UnprotectResultsRangesOnSheet(resultsSheet) {
  var protections = resultsSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  protections.forEach(function(protection) {
    protection.remove();
  });
}

/**
 * Allow the new range protection on a runner's sheet
 */
function ProtectResultsRangeByEditor(editor,rangeProtection) {
  try {
    rangeProtection.addEditor(editor);
  } catch (err) {
    Logger.log("ERROR: Adding editor, "+editor+"; a google (group) email is expected\n"+err);
  }
}

/**
 * Reprotect a results sheet, allowing a runner to add/change latest results only.
 *    @param {string} rangeFreeze - The range that is to be frozen, e.g. A1:W
 *    @param {string} rangeChange - The range that may be updated, e.g. X1:Z
 *  @return {string[]} An array of runners (emails) permitted to apply changes.
 */
function ReprotectResultsRanges(rangeFreeze,rangeChange) {
  const resultsSheet = SpreadsheetApp.getActiveSheet();
  UnprotectResultsRangesOnSheet(resultsSheet);
  let freezeRange = resultsSheet.getRange(rangeFreeze);
  let thisProtection = freezeRange
    .protect()          // consider: freezeRange.setWarningOnly(true)
    .setDescription('Freeze past results');
  if (rangeChange) {    //  when only one result, prevent any edits
    let changeRange = resultsSheet.getRange(rangeChange);
    thisProtection = changeRange
      .protect()        // default: edit rights limited to Owner
      .setDescription('Edit latest result(s)');
    let runnerNameId = resultsSheet.getName();
    let editorsEmails = GetResultsEditorsForRunner(runnerNameId);
    if (editorsEmails && editorsEmails.length > 0) {
      editorsEmails.forEach(email => {        // edit rights extended to specific Editor
        ProtectResultsRangeByEditor(email,thisProtection);
      });
      if (cc.debug)
        Logger.log("Changes permitted in range, "+changeRange+" only, on results sheet, "+
          runnerNameId+", allowing changes by:\n"+(editorsEmails.join(",")));
    } else {
      SpreadsheetApp.getUi().alert(
        'WARNING',"Without protection, any Editor can change any results in sheet, "+
        runnerNameId,SpreadsheetApp.ButtonSet.OK);
      Logger.log("WARNING: The results sheet, "+runnerNameId+" is unprotected");
    }
    return editorsEmails;
  } else
    return undefined;
}

/** 
 *  For the named runner's result sheet...
 *    0.  Get that runner's results sheet
 *    1.  Unprotect results sheet (compatible with former solution)
 *    2.  Determine owner/editor protection on ranges that may apply 
 *    3.  Apply protection on results, either frozen (by owner) or changed by editors
 */
function ReprotectResultsSheet(
  runnerNameId = 'Alan_13')
{
  const resultsSheet = cv.activeSpreadsheet.getSheetByName(runnerNameId);
  if (resultsSheet) {
    resultsSheet.activate();
    UnprotectResultsSheet(resultsSheet);  // whether legacy/temporary
    let [rangeFreeze,rangeChange] = GetProtectResultsRanges(cc.maxChangeROWS);
    ReprotectResultsRanges(rangeFreeze,rangeChange);
    if (cc.debug)
      Logger.log("Reprotections applied on results sheet, "+runnerNameId);
  }
}

/** 
 * Reprotects results sheet for each runner, allowing permitted users
 * to add/change latest results.
 */
function ReprotectResultsSheetPerRunner() {   // entry-point usage
  const runnersRANGE = cc.runnersNameCOLUMN+cc.resultsStartROW+":"+cc.runnersSurnameCOLUMN;
  let runnerFullNames = cv.allRunnersSheet.getRange(runnersRANGE)
    .getValues()
    .filter(name => name[0] != "")
    .map(name => [name[0],name[1]]);
  runnerFullNames.forEach((runnerFullName,index) => {
      var runnerName = runnerFullName[0];
      var runnerNameId = runnerName+'_'+index;
      ReprotectResultsSheet(runnerNameId);
    }
  );
  Logger.log("Reprotection completed on each results sheet");
}

//------------------------------------------------------------------------------------------

const editCOLUMN = "N";   // on the RHS of the results (at the bottom)
const onEditCOL = editCOLUMN.charCodeAt(0)-64 ;
const activeVALUE = '...entering';
const activeNOTE = 'If available, please include a HYPERLINK formula to any official result '+
  '(behind the date of the event) and enter your age-based grading (after calculating) together '+
  'with your gender position, before entering DONE here (ready for protection to be re-applied)';

/**
 * Appends a new result row to a runner's results sheet (without degrading MAP formulae)
 *    @param {GoogleAppsScript.Spreadsheet.Sheet} resultsSheet - for appending blank row
 */
function AppendNewResultRow(resultsSheet) {
  resultsSheet.appendRow([""]);
  let lastResultRow = resultsSheet.getLastRow();
  resultsSheet.getRange(lastResultRow,cc.PBtickBoxCOL)
    .clearContent();  // ensure undefined (instead of false) for MAP to be effective
  resultsSheet.setActiveSelection('A'+lastResultRow);
  return lastResultRow;
}

/**
 *  Appends a non-parkrun result row to the active results sheet if user is permitted
 *  to allow them to add their result manually and "return" via an onEdit function 
 */
function AppendNonParkrunResult() {     // user 
  const resultsSheet = SpreadsheetApp.getActiveSheet();   // Applies to active (results) sheet...
  const runnerNameId = resultsSheet.getName();
  let [runnerName,index] = runnerNameId.split('_');
  if (isNaN(index)) {
    Logger.log('ERROR: '+runnerNameId+' is NOT a results sheet (like Alan_13)');
    return;
  } else if (cc.debug)
    Logger.log('Attempting to add non-parkrun result to '+runnerNameId+'...');
  let userEmail = Session.getEffectiveUser().getEmail();  // user permitted?
  let protection = resultsSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)[1];
  // const ownerEmail = cv.activeSpreadsheet.getOwner().getEmail();
  let editorEmails = (protection)   // get actual list of editors from existing protection
    ? protection.getEditors().map(editor => editor.getEmail())
    : GetResultsEditorsForRunner(runnerNameId);   // ...OR get expected list (if not already set)
   if (cc.debug)
    Logger.log('Checking user, '+userEmail+' is in the authorised list:\n'+
      editorEmails+'\n'+', which includes the spreadsheet owner');
  if (editorEmails && editorEmails.includes(userEmail)) { 
    let lastResultRow = AppendNewResultRow(resultsSheet);
    resultsSheet.getRange(editCOLUMN+lastResultRow)    // N<lastRow>
      .setValue(activeVALUE)
      .setFontStyle('italic')
      .setNote(activeNOTE);
    resultsSheet.getRange(lastResultRow,1).activate();
    // CAUTION: An Editor (non-Owner) is unable to re-apply protections (relies on owner's onEdit trigger)
    //  ReprotectResultsSheet(runnerNameId);
  } else
    Logger.log('ERROR: Runner has not been granted permission to add/change results in sheet, '+runnerNameId);
}

/**
 * This need to reprotect is triggered (for the Owner), typically after AppendNonParkrunResult (by User)
 * in order to reprotect their results sheet.
 *    @param {Object} event - Google Sheets onEdit trigger event
 */
function onEditDetectNeedToReprotect(event) {  // trigger on Edit runs as spreadsheet owner
  const col = event.range.getColumn();
  if (cc.debug)
    Logger.log('Column: '+col+'; Row: '+event.range.getRow()+'; Value: '+event.value);
  if (col !== onEditCOL || event.value === activeVALUE)
    return;   // exit ASAP to reduce interruption from interim/other edits
  let resultsSheet = event.range.getSheet();
  // Skip sheet if table does not contain Event results
  if (resultsSheet.getRange(cc.eventHeaderCELL).getValue() !== cc.resultTABLE) return;
  let runnerNameId = event.source.getName();    // OR resultsSheet.getName()
  const resultRow = event.range.getRow();
  if (resultsSheet.getRange(resultRow,2).getDisplayValue()) {
    if (cc.debug)
      Logger.log('Reprotecting results sheet, '+runnerNameId+'...');
    resultsSheet.activate();      // pre-requisite to get range
    ReprotectResultsSheet(runnerNameId);  // shift protection down 1 row
    event.range.clearContent();  // Reset FULLY inactive when DONE with latest 
  } else {
    resultsSheet.deleteRow(resultRow);
    Logger.log('WARNING: Deleted empty/incomplete result appended to sheet, '+runnerNameId+
      '; entry of date and time is essential');
  }
}

function ScrollBeyondLastResult() {
  const functionNAME = "ScrollBeyondLastResult";
  // Select the first empty row in preparation for pasting a non-parkrun entry
  // Conveniently used to skip to the bottom of the table below the latest result
  var resultsSheet = SpreadsheetApp.getActiveSheet();
  if (cc.debug)
    Logger.log('Running '+functionNAME+' on sheet: '+resultsSheet.getName());
  var lastRow = resultsSheet.getLastRow();
  if (lastRow <= cc.resultsStartROW) return; // table has no results yet
  // Find an empty row from the bottom of the table since more efficient
  var ri = lastRow;
  for (; ri>cc.resultsStartROW; ri--) 
    if (resultsSheet.getRange(ri,cc.pasteCOL).getDisplayValue()) break;
  // When last row has a result, prepare for pasting new result(s) below
  if (ri == lastRow) {
    var newRow = resultsSheet.appendRow([""]);
    resultsSheet.getRange(newRow.getLastRow(),cc.PBtickBoxCOL).clearContent();
  }
  // Always select the row below the last result
  resultsSheet.getRange(ri+1,cc.pasteCOL).activate();
}

/**
 * Sets up skipping to the bottom (on selecting M3 cell)
 *  Instructions to set up (and execute?) the trigger:
 *    1. Go to the Apps Script (Macros) editor.
 *    2. Click on the clock icon (Triggers) in the left sidebar.
 *    3. Click on "Create trigger".
 *    4. Set up the trigger with the following settings:
 *        - Choose function: onSelectionChange
 *        - Select event type: On select
 *        - Save
 */
function onSelectionChange(e) { 
  var range = e.range;
  // Only effective when selecting a cell just to the right of the table
  // assuming a down-arrow image is on the right of that Event result header
  if (range.getColumn() !== cc.scrollCOL) return
  var resultsSheet = e.source.getActiveSheet();
  // Skip sheet if table does not contain Event results
  if (resultsSheet.getRange(cc.eventHeaderCELL).getValue() !== cc.resultTLE) return;
  // Skip also if first result has not been entered (and cleaned manually)
  if (resultsSheet.getRange(cc.firstResultCELL).getValue() === "") return;
  ScrollBeyondLastResult();
}

/* ---------------------------------------------------------------------------
/
/   The following definitions and functions are used to support the automatic
/   creation of comparison charts.
/   The SpreadSheet itself has built-in functions to support automated charts.
/   These include standard comparative graphs for different groups that may be
/   customised to suit what best inspires a family or club.
/   There are eight samples of filtered charts (mostly by Age-Grade %age):
      Juniors (over past year)
      Seniors (over past year)
      Veterans (under 50, over past year)
      Supervets (50+,over past year)
      By FAMILY surname (over past year)
      Females (by Gender position, over past year)
    Note that these are formulae to filter the selection but can be manually set also  
    By example, here is a sample Group runner selection formula for Veterans under 50

      =LET(
        stage,"Veteran", 
        start,3, 
        ageUnder,50,
        TRANSPOSE(ARRAYFORMULA(
          LET(
            cond,Runners!K:K*(Runners!G:G=stage)*(Runners!F:F<ageUnder),
            {
              FILTER(Runners!A:A,cond), 
              FILTER(ROW(Runners!A:A)-start,cond)
            }
          )
        ))
      )

    On Rankings sheet,there are no function except a common formula,that is the
    same for each ranking 2D table. Note that 0+dateSource ensures a DATE from a
    string (which is the new convention instead of a UTC-compliant date):

      =LET(
        start,3,
        recentYrs,IF(H1="∞",0,H1),
        yearDays,365.25, dateLink,2,
        fTime,5, ageGrade,6, isPB,8,
        genPosn,9, agePosn,10, gradePosn,11, ageCat,12,
        foreNames,UNIQUE(FILTER(Runners!$A$3:$A,Runners!$K$3:$K)),
        sortHeader,J1, headers,B2:J2,
        sortBy,MATCH(sortHeader,headers,0),
        sortOrder,IF(LEFT(sortHeader,1)="↓",FALSE,TRUE),
        SORT(
          BYROW(foreNames, LAMBDA(name,
            LET(
              idx,MATCH(name,Runners!$A:$A,0)-start,
              nameId,name&"_"&idx,
              dateSource, INDIRECT(nameId & "!B:B"),
              timeSource, INDIRECT(nameId & "!E:E"),
              fResult,FILTER(INDIRECT(nameId&"!A:L"),
                IF( recentYrs = 0, timeSource <> "" ,
                  0+dateSource >= TODAY()-recentYrs*yearDays
                )
              ),
              fastTime,MATCH(MIN(
                INDEX(fResult,0,fTime)), 
                INDEX(fResult,0,fTime),0 ),
              {
                name,
                INDEX(fResult,fastTime,dateLink),
                INDEX(fResult,fastTime,fTime),
                INDEX(fResult,fastTime,ageGrade),
                INDEX(fResult,fastTime,isPB),
                INDEX(fResult,fastTime,genPosn),
                INDEX(fResult,fastTime,agePosn),
                INDEX(fResult,fastTime,gradePosn),
                INDEX(fResult,fastTime,ageCat),
                idx
              }
            )
          )),
          sortBy,
          sortOrder
        )
      )

    Likewise, here are the three formulae for key columns (for the 1st challenge):

    "Prev Best" (determines the target time, based on past n years, where n is in B$1)
      =LET(
        start,3,
        recentYRS,B$1,
        MAP($A3:$A,LAMBDA(name,
          LET(
            name_Id,name&"_"&ROW(name)-start,
            IFERROR(MIN(
              FILTER(
                INDIRECT(name_Id&"!E:E"),
                (0+INDIRECT(name_Id&"!B:B")
                  >= TODAY()-recentYRS*365.25)*
                (0+INDIRECT(name_Id&"!B:B")
                  < E$1),
                ISNUMBER(INDIRECT(name_Id&"!E:E"))
              )
            ),"")
          )
        ))
      )

    "Time" (if participated)
      =LET(
        start,3, 
        MAP($A3:$A,LAMBDA(name,
          LET(
            name_Id,name&"_"&ROW(name)-start,
            IFERROR(
              INDEX(
                INDIRECT(name_Id&"!E:E"),
                MATCH(
                  E$1,
                  0+INDIRECT(name_Id&"!B:B")
                ,0)
              ),
              "DNS"
            )
          )
        ))
      )

    "Age Grade %age" (if participated)
      =LET(
        start,3, 
        MAP($A3:$A,LAMBDA(name,
          LET(
            name_Id,name&"_"&ROW(name)-start,
            IFERROR(
              INDEX(
                INDIRECT(name_Id&"!F:F"),
                MATCH(
                  E$1,
                  VALUE(INDIRECT(name_Id&"!B:B")),
                  0
                )
              ),
              "DNS"
            )
          )
        ))
      )

    Thereafter, each challenge section may be hidden, when a new section is added with a new planned date.

    For maintenance needs, here is the hierarchy of functions for the comparative charts:

      GenerateChartsFromDivisions (across all four divisions sheets?)
        CountGroups (in all Blocks)
        ExtractBlocksOfGroups (in one or more divisional blocks)
        PauseCalcsOnGenerate
        // For each block of groups...
          // For each group required, related to same division sheet...
            ClearDivChartsOnSheet (e.g. Age Groups, unless continuing)
            TransposeGroupRunners (per group)
            GenerateDivChartInSheet (if enough time)
              FilterDatedGroupResults
                CollateDatedGroupResults
              CopyGroupResultsToSheet
              EmbedGroupResultsChart
                ApplyFormatsOnGroupResultsChart
              If max time would be exceeded for next chart
                ResumeCalcsOnGenerate
                CleanupCoreBatch (of any Generate triggers)
                trigger -> GenerateChartsFromDivisions (to continue same block)
        ResumeCalcsOnGenerate
      
      GenerateAgeGroupsBlockCharts (in isolation?)  
        GenerateChartsFromDivisions (Age-Groups)
        // If all drawn in division and chained in batch series
          DivDrawnMayContinue (Leagues)
            CleanupCoreBatch (of any Generate triggers)
            triggers -> GenerateLeaguesBlockCharts
      
      GenerateLeaguesBlockCharts (in isolation?) 
        GenerateChartsFromDivisions (Leagues)
        // If all drawn in division and chained in batch series
          DivDrawnMayContinue (Families)
            CleanupCoreBatch (of any Generate triggers)
            triggers -> GenerateFamiliesBlockCharts

      GenerateFamiliesBlockCharts (in isolation?)
        GenerateChartsFromDivisions (Families)
        // If all drawn in division and chained in batch series
          DivDrawnMayContinue (Gender)
            CleanupCoreBatch (of any Generate triggers)
            triggers -> GenerateGenderBlockCharts

      GenerateGenderBlockCharts (always as in isolation!)
        GenerateChartsFromDivisions (Gender)
        // If all drawn in division
          DivDrawnMayContinue (with no more triggers)
            CleanupCoreBatch (of any Generate triggers)
            // Cancel chaining between divisions
  
      ChartAllFromDivisions (in 4 serially chained divisions)
        ColourLegendsInDivisions
        ClearChartsDrawnStatus
          CountGroups (in all Blocks)
        // Establish chaining between divisions
        CleanupCoreBatch (of any lingering Generate triggers)
        triggers -> GenerateAgeGroupsBlockCharts (start of series)

      When any change of hex colour codes in the top Legends table...
        ColourLegendsInDivisions
/
/ ---------------------------------------------------------------------------
*/

/**
 * Returns an array of selective runners performances versus event dates,
 *  ensuring event dates are unique (even if event location differs),
 *  based on most recent years (unless all performances override).
 *    @param {Array<Date>} filteredDates  - Array of non-unique event dates
 *    @param {Array<string>} runners      - 2D Array of selective runners' names with unique indices
 *    @param {Object} runnersPerfs        - Object of performances for each indexed runner on dates (subset of all dates)
 *    @param {number} [mostRecentYears=recentYRS] - Number of recent years to include (0 to get all)
 *  @returns {Array<Array>} as an Array of arrays containing dated performances (with nulls for absences)
 *           (potentially more efficient as a 2D array)
 */
function CollateDatedGroupResults(filteredDates,runners,runnersPerfs) {  // pre-filtered
  let uniqueDates = [...new Set(filteredDates.map( // remove duplicates and return as Array
    date => new Date(date).getTime()))]
      .map(timestamp => new Date(timestamp))  // use timestamps to be sure (assumimg midnight)
      .sort((a,b) => a-b)                     // sort first and then return to be string
      .map(date => Utilities.formatDate(date,
        Session.getScriptTimeZone(),cc.dateFORMAT));
  return uniqueDates.map(date => [
    date,
    ...runners.map(runner => {
      let runnerNameId = runner.join('_');
      return runnersPerfs[runnerNameId]?.[date] || null;  
    })
  ]);
}

function GetHiddenRowsMapForRunners(runnerNameIds) {
  let hiddenMap = {};
  if (!runnerNameIds || runnerNameIds.length === 0)
    return hiddenMap;
  let resp = Sheets.Spreadsheets.get(cv.activeSpreadsheetId, {
    ranges: runnerNameIds.map(function(name) {
      return "'"+name.replace(/'/g,"''")+"'!A"+cc.resultsStartROW+":A";
    }),
    includeGridData: true,
    fields: "sheets(properties.title,data(startRow,rowMetadata.hiddenByUser))"
  });
  (resp.sheets || []).forEach(function(resultsSheet) {
    let title = resultsSheet.properties.title;
    let grid = resultsSheet.data && resultsSheet.data[0];
    if (!grid || !grid.rowMetadata)
      return;
    let baseRow = (grid.startRow || 0)+1; // 1-based start, cc.resultsStartROW
    let hiddenSet = new Set();
    for (let r=0; r<grid.rowMetadata.length; r++) {
      if (grid.rowMetadata[r] && grid.rowMetadata[r].hiddenByUser) {
        hiddenSet.add(baseRow + r);
      }
    }
    if (hiddenSet.size>0) {
      hiddenMap[title] = hiddenSet;
    }
  });
  return hiddenMap;
}

/**
 * Retrieves and collates dated performances for the specified runners from their results sheets.
 * This filters by date BEFORE collating instead of filtering during the collation of results
 *    @param {string}                                - chart title,only used for tracking distinct groups
 *    @param {Array<string>}                         - runners - Array of runner names & indices from Group
 *    @param {number} [mostRecentYears=cc.recentYRS] - Number of recent years to include (0 to get all)
 *    @param {number} [perfIndex=cc.ageGradeINDEX]   - Column index of performance values (Age Grade, Time, etc.)
 *    @param {boolean} [excludeHidden=true]          - exclude hidden row results?
 *  @returns {Array<Array>} Array of arrays containing dated performances (with nulls for absences)
 */
function FilterDatedGroupResults(chartTitle,runners,
  mostRecentYears = cc.recentYRS,   // assume all performances if zero years cut-off
  perfIndex = cc.ageGradeINDEX,   // default presents values <1 as %ages
  excludeHidden = true)
{
  const NOW = new Date();
  let cutoffDate = mostRecentYears == 0 
  ? new Date('2000-01-01') 
  : new Date(
      NOW.getFullYear() - (mostRecentYears|0), 
      NOW.getMonth() - ((mostRecentYears%1)*12|0), 
      NOW.getDate()
    );
  var filteredDates = [];
  var runnersPerfs = {};
  let runnerNameIds = runners
    .filter(r => r[0] && !String(r[0]).includes("N/A"))
    .map(r => r[0]+'_'+r[1]);
  let hiddenRowsMap = (excludeHidden && runnerNameIds.length>0)
    ? GetHiddenRowsMapForRunners(runnerNameIds)
    : {};
  for (var mi=0; mi<runners.length; mi++) {
    runner = runners[mi];
    let [runnerName,runnerIndex] = runner;
    if (runnerName.includes("N/A")) {
      Logger.log('WARNING: Missing runners in this group chart ('+chartTitle+'_');
      return;   // for this group chart only
    }
    let runnerNameId = runnerName+'_'+runnerIndex;
    try {
      var resultsSheet = cv.activeSpreadsheet.getSheetByName(runnerNameId);
      if (!resultsSheet) {
        SpreadsheetApp.getUi().alert('Error',
          'No results in unique runner sheet, '+runnerNameId,
          SpreadsheetApp.ButtonSet.OK);
        return;
      }
      let numResults = resultsSheet.getLastRow()-cc.resultsStartROW+1;
      if (numResults <= 0) continue;
      let tailLimit = (mostRecentYears > 0) // skip to expected 
        ? Math.ceil(mostRecentYears*60)   // max # of runsyear = 52+specials
        : numResults;
      let rowOffset = Math.max(0,numResults-tailLimit);
      let readCount = numResults-rowOffset;
      let firstReadRow = cc.resultsStartROW+rowOffset;
      let latestRowsRange = resultsSheet
        .getRange(firstReadRow,1,readCount,perfIndex+1);
      let latestRows = (perfIndex == cc.timeINDEX)
        ? latestRowsRange.getDisplayValues()
        : latestRowsRange.getValues();
      var startResult = -1;    // to find first result from the cutoff date
      for (var ri = 0; ri < readCount; ri++) {
        if (new Date(latestRows[ri][cc.dateINDEX]) > cutoffDate) {
          startResult = ri;
          break;
        }
      }
      // Logger.log('2b1A-start. Start dated result, '+startResult+
      //  ' for runner,'+runnerName);
      if (startResult >= 0) {   // = 0 if runner's 1st result after cut-off date
        let hiddenSet = excludeHidden
          ? hiddenRowsMap[runnerNameId]
          : null;
        runnersPerfs[runnerNameId] = {};
        // Logger.log('2b1A-shown. Gathered visible results for runner,'+runnerName);
        for (var di=startResult; di<readCount; di++) {
          let rowDate = latestRows[di][cc.dateINDEX];
          let isHidden = hiddenSet
            && hiddenSet.has(firstReadRow+di);
          runnersPerfs[runnerNameId][rowDate] = isHidden
            ? null  // avoids distortion collated with other runners' results
            : latestRows[di][perfIndex];
          filteredDates.push([rowDate]);
        }
        // Logger.log('2b1A-for. Recorded results for runner,'+runnerName);
      }
    } catch (err) {
      Logger.log("ERROR: filtering results for unique runner, " +runnerName+'['+runnerIndex+"]\n"+err);
    }
  }
  if (cc.debug)
    Logger.log('Filtered Dated Group Results for all: '+runners);
  runnersDatedPerfs = CollateDatedGroupResults(
    filteredDates,runners,runnersPerfs);
 if (cc.debug)
    Logger.log('Collated Dated Group Results for all: '+runners);
  return runnersDatedPerfs;
}

function TransposeArray(array) {
  return array[0].map((_, colIndex) => array.map(row => row[colIndex]));
}

/**
 * Copies runners' performances to an existing sheet, formatting dates and values as specified.
 *    @param {Sheet} perfsSheet                 - An existing sheet where runners' performances are to be placed
 *    @param {Array<string>} runners            - Array of specified runners' names
 *    @param {Array<Array>} runnersPerfs        - Array of arrays containing runners' collated & dated performances
 *    @param {number} [groupPerfsRow=2]         - Row index where to start placing performances on the sheet
 *    @param {number} [groupPerfsCol=cc.groupPerfsCOL]         - Group Column in each Performances sheet
 *    @param {string} [dateFormat=cc.dateFORMAT]   - Format used for displayed dates
 *    @param {number} [decimalPlaces=4]         - Floating precision (unless integer)
 * @returns {Range} where performances are on the sheet (beyond subsequent charts)
 */
function CopyGroupResultsToSheet(
  perfsSheet,runners,runnersPerfs,
  groupPerfsRow = 2,
  groupPerfsCol = cc.groupPerfsCOL,
  dateFormat = cc.dateFORMAT,     // aligned  with display format
  decimalPlaces = 4)
{
  var dates = ['Date', ...runnersPerfs.map(date => date[0])];
  var groupTable = [dates];   // 'Date' with d-MMM-YY dates are headers
  for (var ci=1; ci<=runners.length; ci++) {
    var runnerPerfs = runnersPerfs.map(result => result[ci]);
    var [runnerName,runnerIndex] = runners[ci-1];
    var runnerNameId = runnerName+'_'+runnerIndex;  // strip Index later if required?
    var perfRow = [runnerNameId];
    runnerPerfs.forEach(value => {
      var formattedValue;
      if (value === undefined || value === null)
        formattedValue = null;
      else {
        formattedValue = Number(value);
        if (isNaN(Number(value)))  // retrieved as a display value => assume time
          formattedValue = `0:${value}.000`;
        else if (formattedValue % 1 !== 0)
          formattedValue = Number(formattedValue.toFixed(decimalPlaces));
      }
      perfRow.push(formattedValue);
    });
    groupTable.push(perfRow);
  }
  var groupPerfsRange = perfsSheet.getRange(
    groupPerfsRow,groupPerfsCol,
    groupTable.length,groupTable[0].length);
  groupPerfsRange.setValues(groupTable);
  groupPerfsRange.offset(0,1,1,groupTable[0].length-1)  // exclude 1st column (containing 'Date')
    .setNumberFormat(dateFormat);    // sets dates format as expected displayed on results sheets
  var colsToClear = perfsSheet.getLastColumn()-(groupPerfsCol+groupTable[0].length-1);
  if (colsToClear>0)
    groupPerfsRange.offset(0,groupTable[0].length,  // clear any surplus from a previous run...
      groupTable.length,colsToClear)                // ...where earliest event dates lapse (fewer results)
        .clearContent();                            // ...OR if cut-off years reduced results considered
  if (cc.debug)
    Logger.log('Formatted dates are:\n'
      +groupPerfsRange.offset(0,1,1,groupTable[0].length-1).getDisplayValues());
  return groupPerfsRange;
}

/**
 * Apply format to group performances and prepare space on sheet for the chart
 *     @param {Sheet}  perfSheet       - The sheet where spacing & formatting applies
 *     @param {array}  runnersLegend   - The runners in the legend (to be coloured)
 *     @param {Range}  groupPerfsRange - The range of performances (with Date header)
 *     @param {number} perfChartRow    - The row where the chart will be placed
 *     @param {string} perfFormat      - The format to apply to performance values
 *     @param {number} chartHeight     - The height of the chart
 *     @param {number} chartWidth      - The width of the chart
 *     @param {number} offsetBorder    - The offset border size (in pixels)
 *     @param {boolean} [excludeHidden=true] - exclude hidden row results?
 */
function ApplyFormatsOnGroupResultsChart (
  perfSheet,groupPerfsRange,runnersLegend,
  perfChartRow,perfFormat,
  chartHeight,chartWidth,offsetBorder=cc.offsetBORDER,
  excludeHidden=true)
{
  const padFACTOR = 0.05;       // adjust min/max values to encourage "growth"
  const cellHeightSIZE = 21;    // cell height accounts for merged cells on chart
  const surroundFACTOR = 2;     // pad out border all around the chart (in pixels)
  const rotateDownANGLE = -90;  // ensures Dates header text appears downward
  perfSheet.setRowHeight(perfChartRow,chartHeight+surroundFACTOR*offsetBorder
    -cellHeightSIZE*runnersLegend.length);  // Adjust for merging rows (later)
  perfSheet.setColumnWidth(cc.chartCOL,chartWidth+surroundFACTOR*offsetBorder);
  if (cc.debug)
    Logger.log('Rows: '+groupPerfsRange.getNumRows()+', '+'Cols: '+groupPerfsRange.getNumColumns());
  perfsRange = groupPerfsRange.offset(1,1,  // Get runners' performances only...
    groupPerfsRange.getNumRows()-1,         // ...ignoring the Date row
    Math.max(1,groupPerfsRange.getNumColumns()-1));     // ...and the runner name column
  var perfsValues = perfsRange.getValues() || [];  // Values unaffected by formatting
  var startRow = perfsRange.getRow();
  var visibleValues = excludeHidden
    ? perfsValues.filter((_, r) => !perfSheet.isRowHiddenByUser(startRow + r))
    : perfsValues;
  var flatPerfs = [];
  for (var r=0; r<visibleValues.length; r++) {
    var row = visibleValues[r] || [];
    for (var c=0; c<row.length; c++) {
      var x = row[c];
      if (typeof x === 'number' && !isNaN(x)) {
        flatPerfs.push(x);
      } else if (x instanceof Date && !isNaN(x.getTime())) {  // time durations are rep. as fractions of a day
        var serialDays = (x.getTime()-Date.UTC(1899,11,30))/86400000;     // ms per day (anchored on Dec 30, 1899)
        serialDays -= x.getTimezoneOffset()/1440;             // local timezone offset is one hour on 1899 dates
        flatPerfs.push(serialDays);
      }
    }
  }
  var isPercent  = perfFormat && perfFormat.includes('%');
  var isPosition = perfFormat && perfFormat.includes('#');
  // var isTime     = !isPercent && !isPosition;        // elapsed duration, [m]m:ss
  var fallbackMin = isPercent
    ? 0.25                              // 25%
    : (isPosition ? 1 : 15/1440);       // 1st or 15 mins fast run
  var fallbackMax = isPercent
    ? 1.00                              // 100%
    : (isPosition ? 250 : 70/1440);     // 250th or 70 mins walk
  var minPerf = flatPerfs.length
    ? Math.min(...flatPerfs)*(1-padFACTOR)
    : fallbackMin;
  if (minPerf < 0) minPerf = fallbackMin;
  var maxPerf = flatPerfs.length
    ? Math.max(...flatPerfs)*(1+padFACTOR)
    : fallbackMax;
  perfsRange.setNumberFormat(perfFormat);   // Apply the specified format
  groupPerfsRange.offset(0,0,1)             // Assume top date row format is ok,,,,
    .setHorizontalAlignment("center")       // ...align cells to the centre, and
    .setVerticalAlignment("middle")         // ...middle (based on a tall row), and
    .setTextRotation(rotateDownANGLE);      // ...rotate text by 90° downwards
  let numGroupPerfsRows = runnersLegend.length+1;  // = num<group>PerfsROWS
  perfSheet.getRange(perfChartRow,cc.chartCOL,     // Merge the rows for the Chart
    numGroupPerfsRows,1).merge();           // ...adjusted to # of runners in the group
  return {min: minPerf, max: maxPerf};
}

/**
 * Embeds a line chart of specified groups of runners' performances in an existing sheet.
 *  Prior to creating a Group chart for comparing related runners, it is assumed that
 *  the performances have already been collated from each of the grouped runners 
 *  results and have already been presented to the right of where this Group chart is
 *  to be created on this same sheet.
 *    @param perfSheet         - The sheet (object) to embed the chart in
 *    @param {string} chartTitle    - The title of the chart
 *    @param {range} groupPerfsRange      - Results range on RHS of chart position
 *    @param {Array<Array<string>>} runnersLegend - A 2D array of names, indices & colours.
 *    @param {number} [perfChartRow=2]    - The row number to place the chart at
 *                                           (avoid subsequent charts coinciding)
 *    @param {boolean} [showDates=false]  - Allow non-contiguous dates on the horizontal
 *    @param {boolean} [excludeHidden=true]   - default expected (include is false)
 *    @param {boolean} [stripIndex=false] - Simplify legend if first name context unique
 *    @param {number} [filterRecentYears=cc.recentYRS] - The cut-off years for results 
 *    @param {string} [perfTitle=cc.chartYAxisTITLE]   - Performance title on vertical
 *                                                    (typically Age Grade in results)
 *    @param {string} [perfFormat=cc.ageGradeFORMAT]   - Format the performance (e.g. %age)
 */
function EmbedGroupResultsChart(
  perfSheet,chartTitle,groupPerfsRange,runnersLegend,perfChartRow = 2,
  showDates=false,excludeHidden=true,stripIndex=false,
  filterRecentYears = cc.recentYRS,
  perfTitle = cc.chartYAxisTITLE,
  perfFormat = cc.ageGradeFORMAT)
{
  const chartWIDTH = 800;
  const chartHEIGHT = 350;
  var perfLimits = ApplyFormatsOnGroupResultsChart(
    perfSheet,groupPerfsRange,runnersLegend,
    perfChartRow,perfFormat,
    chartHEIGHT,chartWIDTH,cc.offsetBORDER,
    excludeHidden);
  if (filterRecentYears === 1)
    chartTitle += ' (past year)';
  else if (filterRecentYears > 0)
    chartTitle += ' (max '+filterRecentYears+' years)';
  else  // no date filter
    chartTitle += ' (best ever)';
  perfSheet.getRange(perfChartRow-1,cc.chartCOL)
    .setValue(chartTitle)   // repeat the chart title in the row above...
    .setFontSize(14)        // ...highlighted above chart (assuming not disabled)
    .setFontWeight('bold');
  let hiddenStrategy = excludeHidden
    ? Charts.ChartHiddenDimensionStrategy.IGNORE_ROWS
    : Charts.ChartHiddenDimensionStrategy.SHOW_BOTH;
  if (stripIndex) {  // tweak to remove unique index if desired on chart legend
    let numRunners = groupPerfsRange.getHeight()-1;
    let namesRange = groupPerfsRange.offset(1,0,numRunners,1);
    namesRange.offset(0,-1,numRunners,1)  // before stripping, preserve index in preceding column... 
      .setValues(namesRange.getValues()   // ...to get unique matching selection for App users
        .map(name => [name[0].split('_')[1]]));
    namesRange
      .setValues(namesRange.getValues()
        .map(name => [name[0].split('_')[0]]));
  }
  let seriesOptions = Object.assign({},
    ...runnersLegend.map((colour,i) => ({
      [i]: {color: colour[2]}   // 3rd column of legend
    }))
  );
  let embeddedChart = perfSheet.newChart()
    .asLineChart()
    .addRange(groupPerfsRange)
    .setTransposeRowsAndColumns(true)         // data on same sheet in D column?
    .setNumHeaders(1)
    .setPosition(perfChartRow,cc.chartCOL,cc.offsetBORDER,cc.offsetBORDER)
    .setXAxisTitle('Date')
    .setYAxisTitle(perfTitle)
    .setHiddenDimensionStrategy(hiddenStrategy)
    .setOption('useFirstColumnAsDomain',true) // Dates on x-axis (in 1st Row before transpose)
    .setOption('curveType','function')
    .setOption('interpolateNulls',true)
    .setOption('legend.position','top')
    .setOption('title',chartTitle)
    .setOption('vAxis.viewWindowMode', 'explicit')    // Use hard viewWindow bounds (+ former for backwards compatibility):
    .setOption('vAxis.viewWindow.min', perfLimits.min)
    .setOption('vAxis.viewWindow.max', perfLimits.max)
    .setOption('vAxis.minValue', perfLimits.min)
    .setOption('vAxis.maxValue', perfLimits.max)
    //.setOption('vAxis.direction',perfFormat && perfFormat.includes('#') ? -1 : 1)  // 'Reverse Trend' fails on line charts
    .setOption('treatLabelsAsText',showDates)   // show all dates on chart
    .setOption('isStacked','false')  // performances not aggregated
    .setOption('width',chartWIDTH)
    .setOption('height',chartHEIGHT)
    .setOption('series',seriesOptions)
    // .setOption('animation.duration',500)
    .build();
  perfSheet.insertChart(embeddedChart); // Manual changes to charts possible thereafter?
  return embeddedChart;
}

/**
 * Retrieves the Group Results sheet and clears any charts from it.
 *  A blank sheet is created if the Group results sheet does not exit
 *    @param {string} [perfSheetName="Leagues"] - The name of the sheet to retrieve and clear.
 *  @returns {Spreadsheet.Sheet} - the new/cleared sheet object.
 */
function ClearDivChartsOnSheet(
  perfSheetName = "Leagues",
  index = 0)
{
  const cellHeightSIZE = 21; // Standard Google Sheets row height
  var perfSheet = cv.activeSpreadsheet.getSheetByName(perfSheetName);
  if (!perfSheet)
    try {
      perfSheet = cv.activeSpreadsheet.insertSheet(perfSheetName);
    } catch (err) {
      return null;
    }
  if (index === 0) {  // fresh start from the top?
    var charts = perfSheet.getCharts();
    var numCharts = charts.length;
    if (numCharts > 0) {
      var charts = perfSheet.getCharts();
      for (var i = charts.length-1; i >= 0; i--)
        perfSheet.removeChart(charts[i]);
    }
    perfSheet.getDataRange().breakApart();  // remove merges to allow shift between tables
    // Clear content, styles, formats, backgrounds, and text rotations
    //    retain same number of rows and columns
    var maxRows = perfSheet.getMaxRows();
    var maxCols = perfSheet.getMaxColumns();
    perfSheet.getRange(1,1,maxRows,maxCols).clear({
      contentsOnly: true, // Wipes the values/formulas
      formatOnly: true,   // Wipes fonts, alignments, fills, text direction
      validationsOnly: true, 
      commentsOnly: true
    });
    perfSheet.setRowHeights(1,maxRows,cellHeightSIZE);    // reset row heights
  }
  return perfSheet;
}

/**
 * Assembles runner names with corresponding indices and colours from a table.
 *    @param {[]} runnersTable - contains runners' names, indices & colours in 3 rows
 * @returns {Array<Array<string>>} 2D array of [name,index,color] for each runner.
 */
function TransposeGroupRunners(groupRunners) {
  var runnersNames = groupRunners[0];
  var runnersIndices = groupRunners[1];
  var runnersColours =  groupRunners[2];
  var runnersLegend = [];
  for (var gj=0; gj<runnersNames.length; gj++) {
    if (runnersNames[gj] == "")
      break;
    runnersLegend.push([runnersNames[gj],runnersIndices[gj],runnersColours[gj]]);
  }
  return runnersLegend;   // 2-D array
}

/**
 * Generate a performance chart in a specified sheet for a group of runners
 *    @param {string} perfSheet     - The name of the sheet to generate the chart in
 *    @param {string} chartTitle    - The full title of the chart
 *    @param {Array<Array<string>>} runnersLegend   - A 2D array runner,index,colour triple
 *    @param {number} perfChartRow  - The row number to position the chart
 *    @param {boolean} showDates      - Allows for long gaps (false unless true)
 *    @param {boolean} excludeHidden  - Exclude hidden results (normal default)
 *    @param {boolean} stripIndex     - Strip id # from first names
 *    @param {number} filterRecentYears - Cut-off excess years (0 if no filter)
 *    @param {string} perfColumnTitle   - The vertical title (default: Age Grade)
 *    @param {number} perfColumnIndex   - The index of the performance  (5 = F)
 *    @param {string} perfFormat        - The format to apply to performances
 */
function GenerateDivChartInSheet(
  perfSheet,chartTitle,runnersLegend,perfChartRow,
  showDates=false,excludeHidden=true,stripIndex=false,
  filterRecentYears,
  perfColumnTitle=cc.chartYAxisTITLE,perfColumnIndex,perfFormat)
{
  if (!perfSheet) return null;
  let runners = runnersLegend.map(runner=>[runner[0],runner[1]]); // include unique Id
  // runners are a subset! so index is EITHER from Runners sheet OR in Legend
  var runnersDatedPerfs = FilterDatedGroupResults(
    chartTitle,runners,filterRecentYears,perfColumnIndex,excludeHidden);
  if (!runnersDatedPerfs) return null;
  var groupPerfsRange = CopyGroupResultsToSheet(perfSheet,runners,
    runnersDatedPerfs,perfChartRow);
  if (!groupPerfsRange) return null;
  var perfChart = EmbedGroupResultsChart(
    perfSheet,chartTitle,groupPerfsRange,runnersLegend,perfChartRow,
    showDates,excludeHidden,stripIndex,
    filterRecentYears,
    perfColumnTitle,perfFormat);
  if (perfChart) {
    Logger.log('Generated group chart, '+chartTitle+
      ' in row, '+perfChartRow+' of division sheet, '+perfSheet.getName()+
      ' ('+runners.length+' runners)');
  }
}

/**
 * Builds block (array) of group params (arrays) from Divisions sheet configuration..
 * Assume null for parameter (if empty) - see notes on Divisions sheet
 *    @param {Sheet} divisionsSheet - e.g. for Divisions config sheet in spreadsheet
 *    @param {Array of divisional sheets} - divSheetNames - typically one only
 *    @param {number} groupsCount - total # of groups in all divisional blocks
 *  @returns {Object} grpBlocks - with divisional sheet names as keys, each with
 *    an array of group params, including the runners and indices for efficiency
 * Note: a blank divisional sheet name (in col A) implies that of the group above
 *  - initially 'Age Groups' if col A completely empty (not so in template)
 */
function ExtractBlocksOfGroups(
  divisionsSheet=cc.divsSHEET,
  divSheetNames,
  groupsCount)
{
  var grpBlocks = {};
  const singleDivMODE = (divSheetNames.length === 1);   // true in practice
  const startColINDEX = cc.runnersStartCOL-1;
  // PauseCalcsOnGenerate();  // AVOID for Leagues because Rankings are nullified
  let totalRows = groupsCount*cc.numGroupROWS;
  let lastCol = divisionsSheet.getLastColumn();
  let allGroupsRange = divisionsSheet
    .getRange(cc.groupsStartROW,1,totalRows,lastCol);
  let allGroupsDisplay = allGroupsRange.getDisplayValues();
  let allGroupsValues  = allGroupsRange.getValues();
  var defaultDivSheetName = 'Age Groups';    // varies per block
  var foundDivBlock = false;
  for (var gi=0; gi<groupsCount; gi++) {
    var rowOffset = cc.numGroupROWS*gi;
    var group1stRow = cc.groupsStartROW+rowOffset;
    var dispGroupRow = allGroupsDisplay[rowOffset];
    var valGroupRow  = allGroupsValues[rowOffset];
    var groupParams  = dispGroupRow.slice(0,cc.groupStringsCOUNT)
      .concat(valGroupRow.slice(
        cc.groupStringsCOUNT,cc.groupStringsCOUNT+cc.groupValuesCOUNT
      ));
    let divSheetName = groupParams[0] || defaultDivSheetName;
    defaultDivSheetName = divSheetName;
    if (!divSheetNames.includes(divSheetName))
      if (singleDivMODE && foundDivBlock)
        break;      // single division block complete
      else
        continue;   // skip this divisional block since out of scope
    else
      foundDivBlock = true;
    if (!grpBlocks[divSheetName])
      	grpBlocks[divSheetName] = [];
    var grpParams = {};
    for (var pi=0; pi<cc.groupParamsCOUNT; pi++) {
      switch (pi) {    // from columns A..M in 1st row
        case 0: grpParams.sheetName = divSheetName; break;  // = groupParams[0];
        case 1: grpParams.groupName = groupParams[1]; break;
        case 2: grpParams.groupFilter = groupParams[2]; break;
        case 3: grpParams.perfColumnTitle = groupParams[3] || cc.chartYAxisTITLE;
          break;
        case 4: grpParams.perfFormat = groupParams[4] || undefined; break;
        case 5: grpParams.perfColumnIndex = groupParams[5] || undefined; break;
        case 6: grpParams.filterRecentYears = groupParams[6] || undefined; break;
        case 7: grpParams.showDates = (groupParams[7] == true); break;
        case 8: grpParams.excludeHidden = (groupParams[8] == true); break;
        case 9: grpParams.stripIndex = (groupParams[9] == true); break;
        case 10: grpParams.disableDraw = (groupParams[10] == true); break;
        case 11: grpParams.countRunners = groupParams[11]; break;
        case 12: grpParams.chartDrawn = (groupParams[12] == true); break; // prev run?
      }
    }
    grpParams.group1stRow = group1stRow;
    let subValRow = allGroupsValues[rowOffset+1];  // 2nd row in group
    grpParams.chartStartRow = subValRow[0];      // from Col A
    grpParams.groupGender   = subValRow[cc.groupGenderCOL-1]; // from Col B
    var numRunners = Number(grpParams.countRunners) || 0;
    grpParams.groupRunners = (numRunners > 0)
      ? allGroupsValues.slice(rowOffset+1,rowOffset+1+cc.numRunnerROWS)
          .map(function(r) {
            return r.slice(startColINDEX,startColINDEX+numRunners);
          })
      : [];
    grpBlocks[divSheetName].push(grpParams);
  }
  // ResumeCalcsOnGenerate(); // AVOID when perfSheetName is Leagues
  return grpBlocks;
}

/**
 * Cleans up triggers after any for generating charts
 *  @param {string} [classScript='Generate'] - starts like this?
 */
function CleanupCoreBatch(
  classScript = 'Generate')
{
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = triggers.length-1; i >= 0; i--) {
    var trigger = triggers[i];
    let foundTrigger = trigger.getHandlerFunction();
    Logger.log('Trigger handler cleaning: '+foundTrigger);
    if (trigger && foundTrigger.indexOf(classScript) === 0)
      ScriptApp.deleteTrigger(trigger);
  }
}

function CountGroups(divisionsSheet) {
  let groupsEndRow = divisionsSheet.getLastRow();
  let groupsCount = Math.floor(
    (groupsEndRow-cc.groupsStartROW+1)/cc.numGroupROWS);
  return groupsCount;
}

/**
 * Generates charts in performance sheets based on config in the Divisions sheet.
 * Groups are organised into division blocks, each with a different target sheet - e.g Leagues
 *    @param {string} [divisionsSheetName=cc.divsSHEET] - existing sheet with Groups config
 */
function GenerateChartsFromDivisions(
  divisionsSheetName = cc.divsSHEET,
  perfSheetNames = ['Age Groups','Leagues','Families','Gender'])
  // perfSheetNames = ['Age Groups'])    // test performance
{
  const divisionsSheet = cv.activeSpreadsheet.getSheetByName(divisionsSheetName);
  if (!divisionsSheet) return;
  let groupsCount = CountGroups(divisionsSheet);

  // Stage 1: Identify blocks of groups (per sheet output) with parameters from Divisions sheet
  let grpBlocks = ExtractBlocksOfGroups(divisionsSheet,perfSheetNames,groupsCount);
  if (cc.debug)
    Logger.log('Total of '+groupsCount+' charts spread across multiple separate division sheets');
  for (var perfSheetName in grpBlocks) {
    if (!perfSheetNames.includes(perfSheetName))
      continue;   // split scope into separate tasks: two blocks per scope
    if (cc.debug)
      Logger.log('Divisions sheet: '+perfSheetName+' ['+grpBlocks[perfSheetName].length+' charts]');
    let startIndex = grpBlocks[perfSheetName].findIndex(function(g) {
      return !g.disableDraw && !g.chartDrawn && g.groupName;
    });
    if (startIndex === -1)
      continue; // Nothing left to draw for this division sheet
    let anyDrawn = grpBlocks[perfSheetName].some(function(g) {
      return g.chartDrawn;
    });
    // ONLY clear/clean a perf chart sheet if no charts have been drawn yet in this division
    var perfSheet = ClearDivChartsOnSheet(perfSheetName, anyDrawn ? 1 : 0);
    if (cc.debug && !anyDrawn)
      Logger.log('Cleared all charts from sheet, '+perfSheetName);
    PauseCalcsOnGenerate();   // halt calcs for large clubs to reduce recursion
    for (let index=startIndex; index<grpBlocks[perfSheetName].length; index++) {
      var grpParams = grpBlocks[perfSheetName][index];
      if (!grpParams.groupName) {
        Logger.log('ERROR: Missing Chart group ('+index+') title; division aborted');
        ResumeCalcsOnGenerate();   // restore calcs for large clubs
        return false;
      }
      if (grpParams.disableDraw || grpParams.chartDrawn)
        continue;
      if (cc.debug)
        Logger.log('Group '+index+': '+JSON.stringify(grpParams));

      // Stage 2a. Establish valid group of runners with colour legend...
      if (grpParams.disableDraw || !grpParams.groupName)
        continue;
      let runnersLegend = TransposeGroupRunners(grpParams.groupRunners);
      if (!runnersLegend || runnersLegend.length == 0)
        continue;
      let firstRunner = runnersLegend[0][0] || undefined;
      if (firstRunner === "#N/A")
        continue;   // skip to next chart if none in group
      Logger.log('Div '+index+': # of runners: '+runnersLegend.length);

      // Stage 2b. Place Group performances data on sheet prior to creating Group chart
      let gender = (grpParams.groupGender && " " + grpParams.groupGender) || "";
      let filter = (grpParams.groupFilter && " ("+grpParams.groupFilter+")") || "";
      let chartTitle = grpParams.groupName+gender+filter
        +" "+grpParams.perfColumnTitle;
      GenerateDivChartInSheet(
        perfSheet,chartTitle,runnersLegend,grpParams.chartStartRow,
        grpParams.showDates,grpParams.excludeHidden,grpParams.stripIndex,
        grpParams.filterRecentYears,grpParams.perfColumnTitle,
        grpParams.perfColumnIndex,grpParams.perfFormat
      );
      grpParams.chartDrawn = true;
      divisionsSheet.getRange(grpParams.group1stRow,cc.chartDrawnCOL)
        .setValue(grpParams.chartDrawn);    // tick 'Chart Drawn' box done
      if (index+1 == grpBlocks[perfSheetName].length)
        continue;
      let remainingTimeSecs = cc.maxTimeSECS-Math.floor((new Date().getTime()-cv.startTime)/1000); 
      if (cc.debug)
        Logger.log('Script time remaining: '+remainingTimeSecs+' seconds (with '+cv.chartSECS+' needed per chart)');
      if (remainingTimeSecs < cv.chartSECS) {
        Logger.log('WARNING: Insufficient time (needing '+cv.chartSECS+' but only '
                    +remainingTimeSecs+' secs remain) to generate another chart');
        let continueGenerate = 'Generate'+perfSheetName.replace(/\s+/g, '')+'BlockCharts';
        if (typeof globalThis[continueGenerate] === "function"  // directed to Earth sandbox (e.g. CHAMPION Parkrunners)
          || typeof CHArT5kPlanet?.[continueGenerate] === "function") // directed via Router.gs (other Planet Group SSs)
        {  
          Logger.log('Exiting loop and continuing chart generation beyond index, '+index+
            ' by re-triggering '+continueGenerate);
          CleanupCoreBatch("Generate");   // of like triggers except this active
          ScriptApp.newTrigger(continueGenerate)
            .timeBased()
            .after(2*1000) // resume in 2 seconds
            .create();
        } else  // need to use split functions for a large club/family
          Logger.log('ERROR: Exiting since unable to continue chart generation beyond index, '+index+
           ' in the absence of expected function, '+continueGenerate);
        ResumeCalcsOnGenerate();   // restore calcs for large clubs (since recursing)
        return false; // continue next chart on recurse?
      }
    }   // Generated all charts for this perfSheetName 
    ResumeCalcsOnGenerate();   // restore calcs for large clubs (otherwise click Runners!P1 ?)
  }
  let allDivDrawn = grpBlocks[perfSheetName].every(function(grp) {
    return grp.disableDraw || grp.chartDrawn || !grp.countRunners;
  });
  return allDivDrawn;
}

function DivDrawnMayContinue(divSheet,nextBlock=null) {
  let mayContinue = nextBlock
    ? 'continuing to '+nextBlock+' division'
    : 'with no further division';
  Logger.log('All charts for '+divSheet+' drawn, '+mayContinue);
  CleanupCoreBatch("Generate");   // clear any Generate triggers (except this)
  if (nextBlock)
    ScriptApp.newTrigger('Generate'+nextBlock+'BlockCharts')
      .timeBased()
      .after(3000)
      .create();
}

function GenerateAgeGroupsBlockCharts() {
  const divSHEET = 'Age Groups';
  let allDivDrawn = GenerateChartsFromDivisions(cc.divsSHEET,[divSHEET]);
  let props = PropertiesService.getScriptProperties();
  let chainKey = cc.chartCHAIN+cv.activeSpreadsheetId;
  if (allDivDrawn && props.getProperty(chainKey))
    DivDrawnMayContinue(divSHEET,'Leagues');
}

function GenerateLeaguesBlockCharts() {
  const divSHEET = 'Leagues';
  let allDivDrawn = GenerateChartsFromDivisions(cc.divsSHEET,[divSHEET]);
  let props = PropertiesService.getScriptProperties();
  let chainKey = cc.chartCHAIN+cv.activeSpreadsheetId;
  if (allDivDrawn && props.getProperty(chainKey))
    DivDrawnMayContinue(divSHEET,'Families');
}

function GenerateFamiliesBlockCharts() {
  const divSHEET = 'Families';
  let allDivDrawn = GenerateChartsFromDivisions(cc.divsSHEET,[divSHEET]);
  let props = PropertiesService.getScriptProperties();
  let chainKey = cc.chartCHAIN+cv.activeSpreadsheetId;
  if (allDivDrawn && props.getProperty(chainKey))
    DivDrawnMayContinue(divSHEET,'Gender');
}

function GenerateGenderBlockCharts() {
  const divSHEET = 'Gender';
  let allDivDrawn = GenerateChartsFromDivisions(cc.divsSHEET,[divSHEET]);
  let props = PropertiesService.getScriptProperties();
  let chainKey = cc.chartCHAIN+cv.activeSpreadsheetId;
  props.deleteProperty(chainKey);   // asap, even if recursing on Batch
  if (allDivDrawn) {  // may recurse within 'Gender'
    DivDrawnMayContinue(divSHEET);
    // ClearChartsDrawnStatus();    // For visibility, do NOT clear drawn status until next week
    let activeKey = 'Active_Chart_'+cv.activeSpreadsheetId;
    if (props.getProperty(activeKey) === 'true') {
      props.setProperty('Done_Chart_'+cv.activeSpreadsheetId,
        new Date().toISOString());
      props.deleteProperty(activeKey);
    }
  }
}

function ColourLegendsInDivisions(
  sheetName=cc.divsSHEET)
{
  var divisionsSheet = cv.activeSpreadsheet.getSheetByName(sheetName);
  var dataRange = divisionsSheet.getDataRange();
  var values = dataRange.getValues();
  for (var gi=0; gi<values.length; gi++) {
    if (values[gi][1] === "Legend") {
      for (var lj=1; lj<values[gi].length; lj++) {
        var hexValue = values[gi][lj];
        if (typeof hexValue === "string"
            && hexValue.match(/^#[0-9A-F]{6}$/gi))
        {
          divisionsSheet.getRange(gi+1,lj+1).setBackground(hexValue);
          divisionsSheet.getRange(gi+1,lj+1).setFontColor("#ffffff");  // TODO or #000000 for contrast?
        }
      }
    }
  }
}

function ClearChartsDrawnStatus() {
  let divisionsSheet = cv.activeSpreadsheet.getSheetByName(cc.divsSHEET);
  let groupsCount = CountGroups(divisionsSheet);
  for (let gi=0; gi<groupsCount; gi++) {
    let group1stRow = cc.groupsStartROW+cc.numGroupROWS*gi;
    divisionsSheet.getRange(group1stRow,cc.chartDrawnCOL).setValue(false);
  }
}

function ChartAllFromDivisions() {
  ColourLegendsInDivisions();  // in case user has never done so nor rerun explicitly
  ClearChartsDrawnStatus(); 
  let props = PropertiesService.getScriptProperties();
  let chainKey = cc.chartCHAIN+cv.activeSpreadsheetId;
  props.setProperty(chainKey,"true");   // chain serially over 4 divisions
  CleanupCoreBatch("Generate");   // avoid max triggers - leave ChartAll scheduled
  ScriptApp.newTrigger('GenerateAgeGroupsBlockCharts')
    .timeBased()
    .after(2000)
    .create(); 
}

function GetRelatedTabColor(
  nameIndex = 'Alan_13')
{
  let resultsSheet = cv.activeSpreadsheet.getSheetByName(nameIndex);
  const colour = resultsSheet.getTabColor();
  Logger.log('Colour: '+colour);
  return colour || "#ffffff"; // default if no color
}

/* ---------------------------------------------------------------------------
/
/   The following definitions and functions support the generation of the Appsheet tables for the mobile App user
/   There are two use-case heirarchies of functions:
/
/     1.  ExtractAbstractForApp (for all users?)
/           GetOverview 
/           GetPeerCharts
//          for each sheet block in Divisions sheet (e.g. Age Groups)...
//            for each chart in division block....
/               GetChartRange
/               GetChartRunnersNames
/
/     2.  GetRunnerTrendCharts (for a user)
//          for each user chart (on user result's sheet)...
/             GetChartRange
/
/  ---------------------------------------------------------------------------
*/

function GetChartRunnersNames(resultsRange) {
  let numRunners = resultsRange.getNumRows()-1;
  return resultsRange.offset(1,-1,numRunners,2)  // e.g. D2:O4 => C3:D4
    .getValues().flat();
}

function GetChartRange(
  resultsRange,
  chartRowOffset = 0,
  chartColOffset = cc.chartColOFFSET,
  numRows = 1,
  numCols = 1)
{
  return resultsRange.offset(chartRowOffset,chartColOffset,
    numRows,numCols);      // e.g. D2:O4 => B2:B4
}

function GetChart(sheetName,chartId) {
  var sheet = cv.activeSpreadsheet.getSheetByName(sheetName);
  var chart = sheet.getCharts().find(c => c.getId() === chartId);
  if (chart) {
    Logger.log('Title: ' + chart.getOptions().get('title'));
    Logger.log('Range: ' + chart.getRanges()[0].getA1Notation());
  }
  return chart;
}

/**
 * Validates if a trigger matches the expected profile type within the supplied triggers
 *    @param {Array<trigger>} activeTriggers
 *    @param {string} triggerName - e.g. 'ExtractAbstractForApp' for export to the Moon App!
 *    @param {string} eventType - Either "time-based" (default) or  starts "From spreadsheet".
 *  @return {number} 0-based index if matches name & type, -1 otherwise.
 */
function FindTriggerMatch(activeTriggers,
  triggerName,eventType = "time-based")
{
  try {
    let expectedSource = (eventType === "time-based")
      ? ScriptApp.TriggerSource.CLOCK
      : eventType.startsWith("From spreadsheet")
        ? ScriptApp.TriggerSource.SPREADSHEETS
        : null;
    if (!expectedSource) return -1;
    let matchIndex = activeTriggers.findIndex(function(t) {
      return t.getHandlerFunction() === triggerName
          && t.getTriggerSource() === expectedSource;
    });
    return (matchIndex >= 0) ? matchIndex : -1;
  } catch (e) {
    return -1;
  }
}

/**
 * Extracts live trigger status and configured schedule metadata for the active Planet
 * to include in the weekly Push payload to the Satellite spreadsheet.
 *    @returns {Object} Map of handlerFunction -> { active, eventType, schedule, count }
 */
function GetExecSchedule() {
  let props = PropertiesService.getScriptProperties();
  let triggers = ScriptApp.getProjectTriggers();
  let scheduleMap = {};
  triggers.forEach(function(t) {
    let handler = t.getHandlerFunction();
    let eventType = String(t.getEventType());
    let savedSched = props.getProperty('Exec_' + handler) || '';
    if (!scheduleMap[handler]) {
      scheduleMap[handler] = {
        active: true,
        eventType: eventType,
        schedule: savedSched,
        count: 1
      };
    } else {
      scheduleMap[handler].count += 1;
    }
  });
  return scheduleMap;
}

function FormatExecScheduleSummary(scheduleMap) {
  let parts = [];
  for (let handler in scheduleMap) {
    let info = scheduleMap[handler];
    let schedLabel = info.schedule ? ' (' + info.schedule + ')' : '';
    let countLabel = info.count > 1 ? ' x' + info.count : '';
    parts.push(handler + ': ☑' + schedLabel + countLabel);
  }
  return parts.length > 0 ? parts.join(' | ') : 'No active triggers';
}

const eventTRIGGERS = [
  ["ImportSchedule","time-based","Import Exec","Import"],
  ["ChartSchedule","time-based","Chart Exec","Chart"],
  ["ExtractSchedule","time-based","Extract Exec","Extract"],
  ["ProtectSchedule","From spreadsheet - On edit","Non-Parkruns?","Protect"]
];

const planetSLOTS = {   // for ImportSchedule
  Mercury: 0,    // Family / Club Template assuming on a new Star tunnel (11:00)
  // on the Sun (harmless tunnel):
  Earth:   0,     // CHAMPION Parkrunners sandbox (11:00 < 30 mins)
  Mars:    0.5,   // Cheltenham Tri Clubrunners (20+ members -> 11:30 < 30 mins)
  Venus:   1.0,   // Christchurch Runners (40+ members -> 12:00 < 1 hr)
  Neptune: 2.0,   // WHEELER Parkrunners (50+ members -> 13:00 1+ hrs?; no club)
  Uranus:  3.5,   // Overton Harriers & AC (80+ members -> 14:30 ~1.5 hrs)
  Saturn:  5.0,   // Witney Road Runners (175+ members -> 16:00 ~3 hrs)
  // on a different star (doormat tunnel)...
  Jupiter: 1.0    // Poole AC Parkrunners (225+ members -> 12:00 ~5 hrs)
};

/**
 * This updates the Overview sheet content after extracting the owner, spreadsheet Id and results sheet gids
 */
function GetOverview() {
  var overviewTable=[["Overview","Value"]];  // single column of values mainly...
  overviewTable.push(["Planet","=Runners!"+cc.planetNameCELL]);
  overviewTable.push(["Spreadsheet",cv.activeSpreadsheetName]);
  overviewTable.push(["SS Id",cv.activeSpreadsheetId]);
  let ownerEmail = cv.activeSpreadsheet.getOwner().getEmail();
  overviewTable.push(["Owner",ownerEmail]);
  const ownerService = {  // tunnel service running on a dedicated laptop owned by Group owner
    "alan.champion1111@gmail.com": "https://harmless-subarctic-barrier.ngrok-free.dev",
    "kerenism@gmail.com": "https://doormat-obsolete-exemption.ngrok-free.dev",
    "micahdougall@gmail.com": "https://shivering-visibly-sensitize.ngrok-free.dev"
  };
  overviewTable.push(["Tunnel",ownerService[ownerEmail]]);
  const resultsSheets = [
    ["Runners","Runners Gid"],
    ["Latest","Latest Gid"],
    ["Rankings","Rankings Gid"],
    ["Challenges","Challenges Gid"]
  ];
  resultsSheets.forEach(([resultsSheetName,resultsSheetIdHeader]) => {
    let resultsSheet = cv.activeSpreadsheet.getSheetByName(resultsSheetName);
    let resultsSheetId = resultsSheet.getSheetId();
    overviewTable.push([resultsSheetIdHeader,resultsSheetId]);
  });
  let triggers = ScriptApp.getProjectTriggers();
  let props = PropertiesService.getScriptProperties();
  let propTable = [];   // ...merged with 3 cols of property settings
  eventTRIGGERS.forEach(([triggerFunction,triggerEvent,triggerLabel,propPhase]) => {
    let matchedTrigger = FindTriggerMatch(triggers,triggerFunction,triggerEvent);
    let triggerExists = (matchedTrigger >= 0);
    let execSlot = props.getProperty('Exec_'+propPhase+
      '_'+cv.activeSpreadsheetId) || '';
    let isActive = props.getProperty('Active_'+propPhase+
        '_'+cv.activeSpreadsheetId) === 'true';
    let rawDone = props.getProperty('Done_'+ propPhase+
        '_'+cv.activeSpreadsheetId);
    let doneTime = rawDone    // format more readable as
      ? Utilities.formatDate(new Date(rawDone),
          Session.getScriptTimeZone(),'dd/MM HH:mm')
      : '';
    overviewTable.push([triggerLabel,triggerExists]);       // col. A & B
    propTable.push([execSlot,isActive,doneTime]);     // & merge cols C..E
  });
  let execScheduleMap = GetExecSchedule();
  let showSchedule = FormatExecScheduleSummary(execScheduleMap);
  Logger.log('Exec schedule: '+showSchedule);
  // Combo for # of Events, # of Runners - assumes =Latest!E1 & N1 (if Latest!A3 != "Paused...")
  // "Ages Correct?" is in Runners!F1 (if all positions caught up)
  // "#" is number of members - assume =COUNTIF(Runners!K:K,TRUE)
  // Values for <gender>, "Male","Female" - assume =COUNTIF(Runners!C:C,<gender>)
  // Values for <stage>, "Junior","Senior,"Veteran" - assume =COUNTIF(Runners!G:G,<stage>)
  // "Focus Threshold" - assume =Runners!H1
  // "Focus Since" - assume =Runners!G1
  // "Parkrun Group No." - assume =Runners! - assume J1
  // "Parkrun Domain" is in Runners! - assume D1

  let csv = overviewTable.map(row => row.join(',')).join('\n');
  Logger.log(csv+'\n');
  csv = propTable.map(row => row.join(',')).join('\n');
    Logger.log(csv+'\n');
  let overviewSheet = cv.activeSpreadsheet.getSheetByName('Overview');
  // overviewSheet.clear();  // already exists in template and pre-formatted
  // let titleRange = overviewSheet.getRange(1,1,1,2);    // table header (below title) has 2 columns (for transposing)
  overviewSheet.getRange(1,1,overviewTable.length,overviewTable[0].length)
    .setValues(overviewTable);
  overviewSheet.getRange(11,3,propTable.length,propTable[0].length)
    .setValues(propTable);
}

/**
 * This allows selection from the performance Charts, typically those in which a runner appears.
 *    @param {Array of strings} perfSheetNames - list of sheets with comparative charts
 *    @param {string} runnerNameId - optional <first name>_<index>, e.g. Alan_13
 *  returns {Array of key pairs} selectPerfCharts - perf. charts of those with runner, otherwise all are options 
 */
function GetPeerCharts(    // has 8 columns
  perfSheetNames = ['Age Groups','Leagues','Families','Gender'],
  runnerNameId)
  // runnerNameId ='Alan_13')   // for testing
{
  let selectPerfCharts = {};
  let chartsTable = [["Charts","=Overview!B$4","","","","=COUNTA(A3:A)","=SUM(G3:G)",""]];
  chartsTable.push(["Peer Chart","SS Id","Div Gid","Div Sheet","Range","Chart Id","#","Runners Ids"]);
  perfSheetNames.forEach(perfSheetName => {
    let perfSheet = cv.activeSpreadsheet.getSheetByName(perfSheetName);
    if (perfSheet) {
      let perfSheetId = perfSheet.getSheetId();
      let perfCharts = perfSheet.getCharts();
      perfCharts.forEach(perfChart => {
        let chartId = perfChart.getChartId();
        let chartTitle = perfChart.getOptions().get('title');
        let resultsRange = perfChart.getRanges()[0];   // only one range exists
        // let resultsCells = resultsRange.getA1Notation();
        let numRunners = resultsRange.getNumRows()-1;
        let chartRange = GetChartRange(resultsRange,0,cc.chartColOFFSET,numRunners+1,1)
            .getA1Notation();
        if (cc.debug)
          Logger.log(chartTitle+'|'+chartId+'|'
            +perfSheetName+'|'+perfSheetId+'|'+chartRange);
        let runnersNames = GetChartRunnersNames(resultsRange);
        if (runnerNameId) {   // filter by runner
          if(runnersNames.some(indexedName => String(indexedName).includes(runnerNameId))   // select if any match indexed name
              || runnersNames.some((strippedName,i) => i % 2 === 1   // otherwise, index preserved and precedes name entry 
              && runnerNameId === strippedName+'_'+runnersNames[i-1])) {
            selectPerfCharts[chartId] = {
              title: chartTitle,
              perfChartsheetId: perfSheetId,
              sheet: perfSheetName,
              range: chartRange,
              resultsSheetId: runnerNameId};
          }
        } else {  // file all for import
          let rowNum = chartsTable.length+1;
          let chartTitleLink =  // hyperlink needed to be added virtually inside AppSheet (but included here by example)
            '=HYPERLINK("https://docs.google.com/spreadsheets/d/"&Overview!B$4&"/view#gid="&C'+rowNum
            +'&"&range="&E'+rowNum+',"'+chartTitle+'")';
          let runnersIds = runnersNames.map((name, i) => {
            if (i % 2 === 1) return name.includes('_')
              ? name
              : name+'_'+runnersNames[i-1];
          }).filter(Boolean).join('|');
          chartsTable.push([chartTitleLink,"=B$1",perfSheetId,perfSheetName,chartRange,chartId,numRunners,runnersIds]);
        } 
      });
    }
  });
  if (runnerNameId) {
    // if (debug)
      Logger.log('Selective Results chart(s) for runner, '+runnerNameId+':\n'
        +JSON.stringify(selectPerfCharts));
    return selectPerfCharts;
  } else {
    let csv = chartsTable.map(row => row.join(',')).join('\n');
    Logger.log(csv);
    let chartsSheet = cv.activeSpreadsheet.getSheetByName('Charts');
    // chartsSheet.clear();  // already exists in template and pre-formatted
    // let titleRange = chartsSheet.getRange(1,1,1,8);    // table header (below title) has 8 columns
    chartsSheet.getRange(1,1,chartsTable.length,chartsTable[0].length)
      .setValues(chartsTable);
  }
}

/**
 * Returns the sharing role for a given runner on the active Spreadsheet
 *    @param {string} runnerNameId - email address to check is on main Runners sheet
 *  @return {string} "Owner", "Editor", "Viewer", or "Blocked"
 * // potentially obsolete
 */
function GetRole(
  runnerNameId='Alan_13')
{
  let runnerIdx = Number(runnerNameId
    .split("_")[1]);
  let email = cv.allRunnersSheet      //  assume current SS
    .getRange(cc.runnersStartROW+runnerIdx,cc.emailCOL)
    .getValue();
  if (!email) return "Blocked";
  let ssFile = cv.activeSpreadsheet;
  if (ssFile.getOwner().getEmail() === email) return "Owner";
  const editors = ssFile.getEditors().map(u => u.getEmail());
  if (editors.includes(email)) return "Editor";
  const viewers = ssFile.getViewers().map(u => u.getEmail());
  if (viewers.includes(email)) return "Viewer"; // incl.  Commenter
  return "Blocked";
}

function GetSpreadsheetShares() {
  let ssFile = cv.activeSpreadsheet;
  const owner = ssFile.getOwner();
  const editors = ssFile.getEditors();
  const viewers = ssFile.getViewers();
  let output = [];
  output.push(["Type", "Email"]);
  output.push(["Owner", owner.getEmail()]);
  editors.forEach(u => output.push(["Editor", u.getEmail()]));
  viewers.forEach(u => output.push(["Viewer", u.getEmail()]));
  output.push(["",""]);
  const accessSheet = ssFile    // dump for easy summ,ary
    .insertSheet("Sharing_List_" + new Date().toISOString().slice(0,10));
  ssFile = DriveApp.getFileById(cv.activeSpreadsheetId);  // for more detail
  const access = ssFile.getSharingAccess(); // PUBLIC, DOMAIN, PRIVATE
  const permission = ssFile.getSharingPermission(); // VIEW, EDIT, NONE
  output.push(["Link Sharing", access.toString()]);
  output.push(["Permission", permission.toString()]);
  accessSheet.getRange(1,1,output.length, 2).setValues(output);
  Logger.log(output);
}

/**
 * This extracts the results trend chart(s) from a runner's sheet.
 *    @param {string} runnerNameId - <first name>_<index> (default test: Alan_2)
 *  returns {Array of key pairs} selectPerfCharts - perf. charts of those with runner, otherwise all are options 
 */
function GetMyTrendsCharts(     // 5 (of 6) columns - Shared (6) unaffected 
  runnerNameId)
  // runnerNameId ='Alan_13')   // for testing (normally all in practice)
{
  let runnerTrendCharts = {};
  var trendsTable = [["Trends","=Overview!B$4","","=SUM(D3:D)","=SUM(E3:E)"]];    // SS Id to span 2 cells propagated into table
  trendsTable.push(["Runner Id","SS Id","Results Gid","#","Charts"]);
  const runnersRANGE = cc.runnersNameCOLUMN+cc.runnersStartROW+":"+cc.runnersNameCOLUMN;
  let runnersNames = cv.allRunnersSheet
    .getRange(runnersRANGE)
    .getValues()
    .filter(name => name[0] != "")
    .map(name => [name[0]]);  
  let numRunners = runnersNames.length;
  let runnerNumRunsList = cv.allRunnersSheet
    .getRange(cc.runnersStartROW,cc.numRunsCOL,numRunners,1)
    .getValues()
    .map(r => r[0] || 0);
  let ssMeta = Sheets.Spreadsheets.get(cv.activeSpreadsheetId, {
    fields: 'sheets(properties(title,sheetId),charts(chartId))'
  });   // uses Sheets API metadata (dependency)
  const tabMetaMap = {};
  ssMeta.sheets.forEach(s => {
    tabMetaMap[s.properties.title] = {
      gid: s.properties.sheetId,
      numCharts: s.charts ? s.charts.length : 0
    };
  });
  runnersNames.forEach((runnerName,index) => {
    let runnerId = runnerName+"_"+index;
    let meta = tabMetaMap[runnerId];
    if (meta && meta.numCharts > 0) {
      let runnerNumRuns = runnerNumRunsList[index];
      if (runnerNameId) {   // test mode
        if (runnerId === runnerNameId) {
          let runnerResultsSheet = cv.activeSpreadsheet.getSheetByName(runnerId);
          let trendChart = runnerResultsSheet.getCharts()[0];
          let chartRange = GetChartRange(   // approx 20 rows in height
            trendChart.getRanges()[0],1,cc.trendColOFFSET,19,2).getA1Notation();
          runnerTrendCharts[trendChart.getChartId()] = {
            title: trendChart.getOptions().get('title'),
            sheet: runnerId,
            sheetId: meta.gid,
            range: chartRange
          };
        }
      } else {
        trendsTable.push([runnerId,"=B$1",meta.gid,runnerNumRuns,meta.numCharts]);
      }
    }
  });
  if (runnerNameId) {
    // if (cc.debug)
    Logger.log('Selective Trend charts: for runner, '+runnerNameId+':\n'+
      JSON.stringify(runnerTrendCharts));
    return runnerTrendCharts;
  } else {
    let trendsSheet = cv.activeSpreadsheet.getSheetByName('Trends');
    trendsSheet.getRange(1, 1, trendsTable.length, trendsTable[0].length)
      .setValues(trendsTable);
  }
}

/**
 * Updates the Shared column (Trends!F3:F) by matching each RunnerNameId
 * (in Trends!A3:A) against their email address (on Runners!D:D) and the active
 * spreadsheet's sharing permissions ("Owner", "Editor", "Viewer", or "Blocked").
 * May be called directly or via trigger at the end of ExtractAbstractForApp().
 */
function UpdateTrendsSharing() {
  let trendsSheet = cv.activeSpreadsheet.getSheetByName('Trends');
  const lastTrendRow = trendsSheet.getLastRow();
  if (lastTrendRow < 3) return;
  let trendRunnerIds = trendsSheet
    .getRange(3, 1, lastTrendRow - 2, 1)
    .getValues()
    .map(r => r[0]);
  let numRunners = cv.allRunnersSheet.getLastRow()-cc.runnersStartROW+1;
  let runnerEmails = cv.allRunnersSheet
    .getRange(cc.runnersStartROW,cc.emailCOL,numRunners,1)
    .getValues()
    .map(r => r[0]);
  const hasAnyEmail = runnerEmails.some(Boolean);
  let ownerEmail = null;
  let editorSet = null;
  let viewerSet = null;
  if (hasAnyEmail) {
    let ssFile = cv.activeSpreadsheet;
    ownerEmail = ssFile.getOwner().getEmail();
    editorSet  = new Set(
      ssFile.getEditors()
        .map(u => u.getEmail())
    );
    viewerSet = new Set(
      ssFile.getViewers()
        .map(u => u.getEmail())
    );
  }
  let sharedColValues = trendRunnerIds.map(runnerId => {
    if (!hasAnyEmail || !runnerId) return ["Blocked"];
    let runnerIdx = Number(String(runnerId).split("_")[1]);
    let email = runnerEmails[runnerIdx];
    if (!email) return ["Blocked"];
    if (email === ownerEmail) return ["Owner"];
    if (editorSet.has(email)) return ["Editor"];
    if (viewerSet.has(email)) return ["Viewer"];
    return ["Blocked"];
  });
  let fullSharedCol = [
    ['=COUNTIF(F3:F,"Viewer")+COUNTIF(F3:F,"Editor")+COUNTIF(F3:F,"Owner")'], 
    ['Shared'],
    ...sharedColValues
  ];
  trendsSheet.getRange(1,6,fullSharedCol.length,1)    // append new column
    .setValues(fullSharedCol);
}

/**
 * This extracts the # of trends charts for each member with access status, each
 * comparative peer chart (for linking from the App), and finally the completed
 * overview (for rank tables, etc.), on a weekly basis AFTER completing the import series
 * AND after successful generation of all of the peer charts.
 */
function ExtractAbstractForApp() {
  PauseCalcsOnGenerate();   // suppress calcs during the abstract extract (for large clubs)
  try {
    GetMyTrendsCharts();    // 1. with members, # of runs & charts per member
    GetPeerCharts();        // 2. in 4 divisions: e.g 7 Leagues, 8 Age Groups
    UpdateTrendsSharing();  // 3. with Shared access via email
    let props = PropertiesService.getScriptProperties();  // 4. Active -> Done
    let activeKey = 'Active_Extract_'+cv.activeSpreadsheetId;
    if (props.getProperty(activeKey) === 'true') {
      props.setProperty('Done_Extract_'+cv.activeSpreadsheetId,
        new Date().toISOString());
      props.deleteProperty(activeKey);
    }
    GetOverview();          // 5. stats, tunnel, and all Done status finally
  } finally {
    ResumeCalcsOnGenerate();  // resume calcs (if paused), even if error
  }
}

/*
/   The following support automation of ramp-up of new clubs and new members:
//
/   1.  EstimateDoBs (macro: where DoB omitted on new member)
//        Assume HoldAgeCategoryInAbsenceofDoB (in GCRCode.gs) during new member 
//        For each runner with unknown DoB...
/           SnatchAgeCategoryIfHeld (use & clear from G1)
/           GetLastResultDate
/           GetEstimatedDoB (based on age category on date of last result)
/           SetRunnerDoB
/
/   2.  MeritExtraTrendsChart (macro: for members who have over 50/100/150 runs)
/         PauseCalcsOnGenerate (for map/lambda formulae only within large clubs)
//        For each runner
//          If on first use, new preconditions:
/             UpgradeResultsSheetForRunnerId
/             RemoveExtraChartsForRunner
/           SatisfyExtraChartsForRunner (dynamic charts created once only)
//            If # of runs over threshold (e.g. 50) for favourite venue chart...
//              If runner's favourite venue chart does not yet exist
/                 CloneFavVenueChart
//            If # of runs over threshold (e.g. 100) for recent focus chart...
//              If recent focus chart (e.g. since 2025) does not yet exist
/                 CloneSinceYearChart
/         ResumeCalcsOnGenerate (if paused)
*/

function SnatchAgeCategoryIfHeld(runnerNameId) {
  let resultsSheet = cv.activeSpreadsheet
    .getSheetByName(runnerNameId);
  if (resultsSheet) {
    let ageCategory = resultsSheet
      .getRange(cc.resultsTempAgeCatCELL)
      .getValue();
    resultsSheet    // and clear temporary holding
      .getRange(cc.resultsTempAgeCatCELL)
      .clearContent();
    return ageCategory;
  }
  return null;
}

function GetLastResultDate(runnerNameId) {
  let resultsSheet = cv.activeSpreadsheet
    .getSheetByName(runnerNameId);
  return resultsSheet
    ? resultsSheet.getRange(
        cc.resultsDateCOLUMN + resultsSheet.getLastRow()
      ).getDisplayValue()
    : null;
}

/**
 * Core DoB Estimation Engine
 *    @param {string} eventDateStr - The raw date of the event row
 *    @param {string} categoryStr - The age category from that same row (e.g., 'SM20-24')
 *  @returns {Date} - Calculated Date object set to the 1st of the estimated birth month
 */
function GetEstimatedDoB(eventDateStr, categoryStr) {
  const eventDate = new Date(eventDateStr);
  eventDate.setDate(1);   // event date as if on 1st of month
  const rangeMatch = categoryStr.match(/\d+-\d+|\d+/);  // strip the gender/group text 
  if (!rangeMatch) {
    throw new Error('Unable to parse age range from category: '+categoryStr);
  }
  const ageRange = rangeMatch[0];
  let ageOffset = 0;
  if (ageRange.includes('-')) {
    const ageParts = ageRange.split('-').map(Number);
    const ageSpan = ageParts[1]-ageParts[0]+1;
    ageOffset = ageParts[0] + ageSpan/2; //  e.g. SW20-24 => +2.5, JM11-14 => +2
  } else {  
    const singleAge = Number(ageRange);
    if (singleAge == 10)    // e.g. JM10 => under 11?
      ageOffset = singleAge-1; // ...under 11 => 9?
    else
      ageOffset = singleAge+2; // e.g., 80+, 85+)
  }
  let estimatedDoB = new Date(eventDate.getTime());   // wind back the clock
  estimatedDoB.setMonth(eventDate.getMonth() - Math.round(ageOffset * 12));
  estimatedDoB.setDate(1);   // assume estimated DoB is 1st of month
  return estimatedDoB.toDateString();   // date string like human entry, dd-MMM-yyy
}

// WARNING: An equivalent function (different globals) exists in GCRCode.gs (for RecalibrateRunnerDoB)
function SetRunnerDoB(runnerNameId,runnerDoB) {
  let [runnerName,runnerIndex] = runnerNameId.split('_');
  runnerIndex = +runnerIndex;   // ensure row number added, 3+10=13 (not concatenated as 310) 
  cv.allRunnersSheet
    .getRange(
      cc.runnersDoBCOLUMN+(cc.resultsStartROW+runnerIndex)
    )
    .setValue(runnerDoB);
}

function FormatDate(dateSource,dateFormat) {
  return Utilities.formatDate(  // ensure ISO dates beforehand
    new Date(dateSource.replace(/(\d+)\/(\d+)\/(\d+)/,'$3-$2-$1')),
    Session.getScriptTimeZone(),
    dateFormat  // more readable & universal, PLUS consistent with current formatting on sheet
  );
}

/**
 * Retrieves estimated DoBs from (lost!) age category and date of runners's last result
 */
async function EstimateDoBs() {
  const unknownDOB = FormatDate(cc.defaultDATE,cc.dateFORMAT);
  let runnersNames = cv.allRunnersSheet
    .getRange(cc.runnersNameCOLUMN+cc.runnersStartROW+":"
      +cc.runnersNameCOLUMN)
    .getValues()
    .map(x => x[0])
    .filter(String);
  let runnersHasPosns = cv.allRunnersSheet    // column J..K
    .getRange(cc.hasPosnsCOLUMN+cc.runnersStartROW+":"
      +cc.hasPosnsCOLUMN)
    .getValues()
    .map(x => x[0]);
  let runnersDoBs = cv.allRunnersSheet
    .getRange(cc.runnersDoBCOLUMN+cc.runnersStartROW+":"
      +cc.runnersDoBCOLUMN)
    .getDisplayValues()
    .map(x => x[0]);
  for (var [runnerIndex,runnerName] of runnersNames.entries()) {
    if (runnersHasPosns[runnerIndex])   // // column L has Positions
      if (cc.debug)
        Logger.log('INFO: Runner, '+runnerName+
          ' (index: '+runnerIndex+') assumed DoB okay since all positions updated');
    else {
      let runnerDoB = runnersDoBs[runnerIndex];
      if (runnerDoB == unknownDOB) {
        let runnerNameId = runnerName+'_'+runnerIndex;
        let ageCategory = SnatchAgeCategoryIfHeld(runnerNameId); // reads & clears
        if (!ageCategory) {
          Logger.log('ERROR: Unable to retrieve age category (expected in G1) for runner '
            +runnerNameId);
          continue;
        }
        if (cc.debug)
          Logger.log('INFO: Estimating DoB for runner, '+runnerName+
            ' (index: '+runnerIndex+'): based on recalled/researched age category: '+ageCategory);
        let lastResultDate = GetLastResultDate(runnerNameId);
        runnerDoB = GetEstimatedDoB(lastResultDate,ageCategory);  // age at last event
        SetRunnerDoB(runnerNameId,runnerDoB)
        Logger.log('INFO: Estimated DoB for runner, '+runnerName+
          ' (index: '+runnerIndex+'): '+runnerDoB+' (based on last run date, '+lastResultDate+')');
      } else
        Logger.log('INFO: Runner, '+runnerName+
          ' (index: '+runnerIndex+') already has a known/estimated DoB: '+runnerDoB);
    }
  }
}

/**
 * Creates a favoured venue chart derived from a filtered table (Q:S) matching the most popular
 * or selected venue (in O2), retrieving settings from the default trends chart to display
 * dual-axes for time duration & age-grade performances for that venue, unless 100% of runs
 * occurred at the same single venue.
 *    @param {string} runnerNameId - Sheet name, <firstName>_<index>
 *    @param {GAS Sheet} runnerResultsSheet - Target runner's results sheet
 *    @param {number} numRuns - Runner's total recorded runs (to avoid a possible duplicate)
 *    @param {GAS EmbeddedChart[]} trendCharts - contains default trend chart aside from others
 *    @param {number} placeRow - anchor row where the favoured-venue chart is inserted (e.g. 24)
 *  indicates success (or otherwise) on completion of chart placed on their sheet.
 */
function CloneFavVenueChart(
  runnerNameId,runnerResultsSheet,numRuns,trendCharts,
  placeRow)
{
  if (runnerResultsSheet.getMaxColumns() == cc.extEventsCOL)
    runnerResultsSheet.insertColumnsAfter(cc.extEventsCOL,cc.numFilterCOLS);
  runnerResultsSheet.getRange(cc.resHeadRANGE).copyTo(runnerResultsSheet.getRange(cc.favHeadRANGE),{ formatOnly: true });
  runnerResultsSheet.getRange(cc.favDateHeadCELL).setFormula('='+cc.dateHeaderCELL);              // Inherited headers in Q2:S2
  runnerResultsSheet.setColumnWidth(runnerResultsSheet.getRange(cc.favDateHeadCELL).getColumn(),  // ...with same column widths also
    runnerResultsSheet.getColumnWidth(runnerResultsSheet.getRange(cc.dateHeaderCELL).getColumn()) //    for Date,
  );
  runnerResultsSheet.getRange(cc.favTimeHeadCELL).setFormula('='+cc.timeHeaderCELL);
  runnerResultsSheet.setColumnWidth(runnerResultsSheet.getRange(cc.favTimeHeadCELL).getColumn(),
    runnerResultsSheet.getColumnWidth(runnerResultsSheet.getRange(cc.timeHeaderCELL).getColumn()) //    for Time, and
  );
  runnerResultsSheet.getRange(cc.favAGradeHeadCELL).setFormula('='+cc.aGradeHeaderCELL);
  runnerResultsSheet.setColumnWidth(runnerResultsSheet.getRange(cc.favAGradeHeadCELL).getColumn(),
    runnerResultsSheet.getColumnWidth(runnerResultsSheet.getRange(cc.aGradeHeaderCELL).getColumn()) //  for Age Grade
  );
  const favVENUE = runnerResultsSheet.getRange(cc.favEventCELL).getValue();
  const filterFORMULA = '=FILTER({B3:B,E3:E,F3:F},'+cc.eventRANGE+'='+cc.favEventCELL+')';  // event (in col. A) matches favoured venue in O2 
  runnerResultsSheet.getRange(cc.favFilterCELL).setFormula(filterFORMULA); // in Q3
  const numFilterRunsFORMULA = '=COUNTA('+cc.favDateRANGE+')';
  runnerResultsSheet.getRange(cc.favEventRunsCELL).setFormula(numFilterRunsFORMULA);
  runnerResultsSheet.getRange(cc.favFilterRANGE).setHorizontalAlignment('center');
  runnerResultsSheet.getRange(cc.favResultRANGE)  // reset text in table below header
    .setFontColor(null)     // Ensure filtered results are visible - not white text (as in header above)
    .setFontWeight('normal');   // ...nor bold (ditto)
  runnerResultsSheet.getRange(cc.favDateRANGE).setNumberFormat("dd-MMM-yy"); // Date is international (as a string)
  runnerResultsSheet.getRange(cc.favTimeRANGE).setNumberFormat("[mm]:ss");   // Time is duration: allow >1 hour - e.g. 65:07
  runnerResultsSheet.getRange(cc.favAGradeRANGE).setNumberFormat("0.0%");      // Age Grade is %age: e.g. 0.7234 = 72.34% => 72.3%
  // SpreadsheetApp.flush();   // ensure filter has taken effect before proceeding... 
  let numFilterRuns = runnerResultsSheet.getRange(cc.favEventRunsCELL).getValue();
  if (numFilterRuns == numRuns) {
    Logger.log("WARNING: Omitting filtered results chart on runner's results sheet, " + runnerNameId + 
      " because all of their " + numRuns + " runs were at the same venue ("+favVENUE+")");
    runnerResultsSheet.deleteColumns(cc.extEventsCOL+1,cc.numFilterCOLS);   // discard filter table
    return;
  };
  let timeLabel = runnerResultsSheet.getRange(cc.favTimeHeadCELL).getValue();   // Time (as original)
  let ageGradeLabel = runnerResultsSheet.getRange(cc.favAGradeHeadCELL).getValue();   // Age Grade (as original)  
  let defaultChart = trendCharts[0];  // inherit chart dimensions & vertical axes settings
  let defaultOpts = defaultChart.getOptions();
  let ageGradeMin = defaultOpts.get('vAxes.1.viewWindow.min');
  let ageGradeMax = defaultOpts.get('vAxes.1.viewWindow.max');
  let newChartBuilder = runnerResultsSheet.newChart()
    .addRange(runnerResultsSheet.getRange(cc.favFilterRANGE))
    .setNumHeaders(1)
    .setChartType(Charts.ChartType.LINE)
    .setOption('title', 'Run times and age-grades (at '+favVENUE+')')
    .setOption('useFirstColumnAsDomain', true)
    .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
    .setOption('series', {
      0:  { type: 'line', color: '#38761d',   // dark green 2
            targetAxisIndex: 0 },
      1:  { type: 'line', color: '#0000FF',   // blue
            targetAxisIndex: 1 }
    })
    .setOption('trendlines', {
      0:  { type: 'linear', lineWidth: 2, color: '#38761d', opacity: 0.5 },
      1:  { type: 'linear', lineWidth: 2, color: '#0000FF', opacity: 0.5 }
    })
    .setOption('vAxes', {
      0:  { title: timeLabel, format: '[mm]:ss' },  // auto min/max
      1:  { title: ageGradeLabel, format: '0%',
            viewWindow: { min: ageGradeMin, max: ageGradeMax } }
    })
    .setOption('height',defaultOpts.get('height'))
    .setOption('width',defaultOpts.get('width'))
    .setPosition(placeRow,cc.trendsCOL,cc.trendsBORDER,cc.trendsBORDER) // N24
    .build();
  runnerResultsSheet.insertChart(newChartBuilder);
  Logger.log("INFO: Successfully added trends chart on runner's results sheet, "+runnerNameId+
    " ("+numRuns+") filtered by their favoured event venue at "+favVENUE);
}

/**
 * Creates a focussed trends chart using a recent open-ended slice of the runner's main results
 * starting from the first run since a specified year, preserving inherited axis scales,
 * titles, and trendline styling by cloning from the default (template-based) trends chart.
 *    @param {string} runnerNameId - Sheet name, <firstName>_<index>
 *    @param {GAS Sheet} runnerResultsSheet - Target runner's results sheet
 *    @param {number} numRuns - Runner's total recorded runs (for info tracking)
 *    @param {GAS EmbeddedChart array} trendCharts - Existing charts on the sheet ([0] is the default chart).
 *    @param {number} sinceYear - Cutoff year for the recent-form slice (e.g. 2025).
 *    @param {number} placeRow - Anchor row where the recent-form chart is inserted (e.g. 45).
 *  indicates success (or otherwise) on completion of chart placed on their sheet.
 */
function CloneSinceYearChart(
  runnerNameId,runnerResultsSheet,numRuns,trendCharts,
  sinceYear,placeRow)
{
  let resultsLastRow = runnerResultsSheet.getLastRow();
  let resultsDates = runnerResultsSheet
    .getRange(cc.resultsDateCOLUMN+cc.resultsStartROW+":"+
      cc.resultsDateCOLUMN+resultsLastRow)
    .getValues();
  let pivotRow = 0;
  for (let i = 0; i < resultsDates.length; i++) {
    let dateString = resultsDates[i][0];  // dates are hyperlinked strings (dd-MMM-yy); not real dates! 
    let cellYear = Number("20" + dateString.slice(-2));
    if (cellYear < sinceYear) continue;   // assume sinceYear is within past two years (although configurable in Runners!G1)... 
    pivotRow = i + cc.resultsStartROW;    // ...such that if chart merited (for 100+ weekly runs?), expect always some stripped
    break;
  }
  if (pivotRow === 0) {
    Logger.log("WARNING: No results since start of "+sinceYear+" were found on runner's results sheet, "+runnerNameId+
      " ("+numRuns+")");
    return;
  }
  let defaultChart = trendCharts[0];  // clone from template (Joe_90)
  let oldRanges = defaultChart.getRanges();
  let newChartBuilder = defaultChart.modify();
  newChartBuilder.clearRanges();
  oldRanges.forEach(range => {
    const a1 = range.getA1Notation();
    const columnPart = a1.replace(/[0-9]/g, ''); 
    const cols = columnPart.split(':');
    let targetA1 = cols[0] + pivotRow;
    if (cols[1]) {
      targetA1 += ":" + cols[1]; // Open-ended so later results auto-included
    }
    newChartBuilder.addRange(runnerResultsSheet.getRange(targetA1));
  });
  let timeLabel = runnerResultsSheet.getRange(cc.timeHeaderCELL).getValue();     // Time (as original)
  let ageGradeLabel = runnerResultsSheet.getRange(cc.aGradeHeaderCELL).getValue();    // Age Grade (as original)
  let finalChart = newChartBuilder  // render new detailed trend chart
    .setOption('title', 'Run times and age-grades (since '+sinceYear+')')
    .setNumHeaders(0)
    .setOption('series', {
        0: { labelInLegend: timeLabel },
        1: { labelInLegend: ageGradeLabel }
      })
    .setOption('vAxes', {
      0:  { title: timeLabel, format: '[mm]:ss' },  // auto min/max
      1:  { title: ageGradeLabel, format: '0%' }
    })
    .setPosition(placeRow,cc.trendsCOL,cc.trendsBORDER,cc.trendsBORDER) // Row 45, Col N (14)
    .build();
  runnerResultsSheet.insertChart(finalChart);
  Logger.log("INFO: Successfully cloned original trends chart on runner's results sheet, "+runnerNameId+
    " ("+numRuns+") with detail since "+sinceYear);
}

/**
 * Ensures a runner's results sheet has any merited supplementary trend charts
 * (favored venue and/or recent-form) placed below the default template chart,
 * skipping creation if a chart already exists at the target anchor row.
 *    @param {string} [runnerNameId="Joe_90"] - Sheet name in `<firstName>_<index>` format.
 *    @param {number} [numRuns=null] - number of runs by runner (if known)
 *    @param {number} [meritFavEventNumRuns=50] - Minimum total runs required to merit the favored-venue chart.
 *    @param {number} [meritFocusNumRuns=100] - Minimum total runs required to merit the recent-form ("since year") chart.
 *    @param {number} [sinceFocusYear=2025] - Four-digit cutoff year for the recent-form chart slice.
 *  indicated such on each chart created
 */
function SatisfyExtraChartsForRunner(
    runnerNameId="Joe_90",
    numRuns=null, // determined if unknown
    meritFavEventNumRuns=50,
    meritFocusNumRuns=100,
    sinceFocusYear=2025)
{
  let runnerResultsSheet = cv.activeSpreadsheet
    .getSheetByName(runnerNameId);   // always exists
  numRuns = numRuns ?? runnerResultsSheet
    .getRange(cc.numRunsCELL).getValue();   // equiv to .getLastRow-2
  if (numRuns < meritFavEventNumRuns)   // double safeguard
    return;   // No extra filtered/focussed charts expected if not yet minimum threshhold # of runs (e.g. 50)
  let hasFavChart = false;
  let hasSinceChart = false;
  let trendCharts = runnerResultsSheet.getCharts();
  trendCharts.forEach(chart => {
    let chartRow = chart.getContainerInfo().getAnchorRow();
    if (chartRow === cc.trendsVenueROW) hasFavChart = true;    // e.g. 24
    if (chartRow === cc.trendsRecentROW) hasSinceChart = true; // e.g. 45
  });
  if (!hasFavChart) // initially, MUST ensure O2 on sheet has a venue (fixed/formula)
    CloneFavVenueChart(runnerNameId,runnerResultsSheet,numRuns,trendCharts,cc.trendsVenueROW);
  if (numRuns < meritFocusNumRuns)
    return;   // No extra focussed chart expected if not yet reached configurable threshhold # of runs (e.g. 100/150)
  if (!hasSinceChart)
    CloneSinceYearChart(runnerNameId,runnerResultsSheet,numRuns,trendCharts,sinceFocusYear,cc.trendsRecentROW);
}

/**
 * Short-life upgrade to a runner's spreadsheet to align with revised template (Joe_90)...
 *  ...primarily supports choice of favoured event (most popular) 
 *    @param {string} runnerNameId - <first name>_<index> (default test: Joe_90)
 *  indicates success on completion
 */
function UpgradeResultsSheetForRunner(runnerNameId="Joe_90") {
  let runnerResultsSheet = cv.activeSpreadsheet.getSheetByName(runnerNameId);   // must always exist
  const parkrunCELL = "O1";
  const parkrun5kFORMULA = '=HYPERLINK("https://www.parkrun.org.uk/parkrunner/"&N1&"/5k")';
  const parkrun5kNOTE = 'Links to parkrun 5km tabulated results only for this runner (exludes 2km runs for juniors)';
  runnerResultsSheet.getRange(parkrunCELL)
    .setFormula(parkrun5kFORMULA)
    .setNote(parkrun5kNOTE);
  const percent1stsFORMAT = "0.0%";
  const percents1stAgeCELL = "K1";
  runnerResultsSheet.getRange(percents1stAgeCELL).setNumberFormat(percent1stsFORMAT);
  const favFORMULA = "=INDEX(A3:A,MODE(MATCH(A3:A,A3:A,0)))";
  const favVenueNOTE = "Favoured venue used for 2nd personal trends chart when merited ("+
    cc.meritFavEventRUNS+"+ runs)";
  runnerResultsSheet.getRange(cc.favEventCELL)
    .setFormula(favFORMULA)   // in O2
    .setNote(favVenueNOTE);
  const favEventCOL = 15;   // column O
  const favEventWIDTH = 400;
  runnerResultsSheet.setColumnWidth(favEventCOL,favEventWIDTH);
  const extEventCOL = 16;   // column P
  const extEventWIDTH = 325;
  runnerResultsSheet.setColumnWidth(extEventCOL,extEventWIDTH);
  runnerResultsSheet.getRange("N2:P2")
    .setFontColor(null)  // ensure favoured venue event is visible
    .setFontWeight(null)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('left')
    .setFontSize(10);
  Logger.log("INFO: Upgraded runner's results sheet, "+runnerNameId+' (ready for favourite venue chart)');
}

/**
 * Removes all supplementary trend charts from a runner's results sheet while retaining
 * the primary default template chart (at index, 0).
 *    @param {string} runnerNameId="Joe_90" - Sheet name, <firstName>_<index>
 *  indicates the number of supplementary charts have been removed from the runner's sheet.
 */
function RemoveExtraChartsForRunner(runnerNameId="Joe_90") {
  let runnerResultsSheet = cv.activeSpreadsheet.getSheetByName(runnerNameId);   // always exists
  var removeCharts = runnerResultsSheet.getCharts().length-1;
  if (removeCharts > 0) {
    while (runnerResultsSheet.getCharts().length > 1) // retain default chart on runner's results sheet (as per template)
      runnerResultsSheet.removeChart(runnerResultsSheet.getCharts()[1]); // remove each extra chart (excl. default)
    Logger.log("INFO: Removed "+removeCharts+" extra trends chart from runner's results sheet, "+runnerNameId);
  }
}

/**
 * Checks whether club runners merit any supplementary trends charts (based on # of runs)
 * - specifically at their most favoured venue, and/or recent focussed results since a pre-configured year.
 * NB: May pause heavy MAP/LAMBDA matrix sheets during execution to stay within GAS 6-minute exec limitation.
 *    @param {number} [startRunnerIndex=0] - > 0 in the event of timeout previously
 *    @param {boolean} [resetAll=(startRunnerIndex===0)] - Upgrades results sheets and clears extra charts before rebuilding ALL if true
 *  indicates tracking INFO within logs 
 */
function MeritExtraTrendsCharts(
  startRunnerIndex=0,
  resetAll=false)
{
  const meritFocusNumRUNS = cv.allRunnersSheet
    .getRange(cc.meritNumRunsCELL).getValue();
  const sinceFocusYEAR = cv.allRunnersSheet
    .getRange(cc.sinceYearCELL).getValue();
  let runnersNames = cv.allRunnersSheet
    .getRange(cc.runnersNameCOLUMN+cc.runnersStartROW+":"+cc.runnersNameCOLUMN)
    .getValues().map(x => x[0]).filter(String);
  PauseCalcsOnGenerate();   // halt calcs for large clubs for efficiency
  try {
    if (resetAll) {   // independently remove all is a one-off
      for (var [runnerIndex,runnerName] of runnersNames.entries()) {
        if (runnerIndex < startRunnerIndex)
          continue;   // restarted since failed to complete all within 6 minutes!
        let runnerNameId = runnerName+'_'+runnerIndex;
        UpgradeResultsSheetForRunner(runnerNameId);
        RemoveExtraChartsForRunner(runnerNameId);
      }
      startRunnerIndex = 0; // ensures main loop below then starts from 1st runner
    }
    let runnerNumRunsList = cv.allRunnersSheet
      .getRange(cc.runnersStartROW,cc.numRunsCOL,runnersNames.length,1)
      .getValues()
      .map(r => r[0] || 0);
    for (var [runnerIndex,runnerName] of runnersNames.entries()) {
      if (runnerIndex < startRunnerIndex)
        continue;   // restarted since failed to complete all within 6 minutes!
      let runnerNameId = runnerName+'_'+runnerIndex;
      let numRuns = runnerNumRunsList[runnerIndex];
      if (numRuns < cc.meritFavEventRUNS)
        continue;
      SatisfyExtraChartsForRunner(runnerNameId,numRuns,
        cc.meritFavEventRUNS,meritFocusNumRUNS,sinceFocusYEAR);
    }
  } finally {
    ResumeCalcsOnGenerate();  // unless timeout compels toggle Runners!P1
  }
}

// 1. Weekly importing phase starts, although scheduled by SetWeeklyPlanetSchedule MUST be defined in TunnelCode.gs
//    Triggers a series of importing (given the 6 min. max) for all runners
// function ImportSchedule() NOT defined here!

// 2. Weekly Charting phase starts, as scheduled by SetWeeklyPlanetSchedule
//    Triggers a series of charting (given 6 min. max) for each Division block
function ChartSchedule() {
  PropertiesService.getScriptProperties()
    .setProperty('Active_Chart_'+cv.activeSpreadsheetId,'true');
  ChartAllFromDivisions();
}

// 3. Weekly Extracting phase starts, as scheduled by SetWeeklyPlanetSchedule
//    Push from Planet SS aligned with Pull by Meteor SS for the Moon App
function ExtractSchedule() {
  PropertiesService.getScriptProperties()
    .setProperty('Active_Extract_'+cv.activeSpreadsheetId,'true');
  ExtractAbstractForApp();
}

function SplitTime(hoursDiff=1) {
  // assume in 0.25 = 15 min intervals, e.g. 6.75
  let hourSplit = Math.floor(hoursDiff);
  let minSplit  = Math.round((hoursDiff - hourSplit) * 60);
  return [hourSplit,minSplit];
}

function MinMinString(minValue) {
  let minString = String(minValue).padStart(2,'0'); // 0 -> "00", 30 -> "30"
  return minString;
}

function SchedulePhase(planet,startTime,
  phase='Import')   // as 1st - also applicable to 2nd 'Chart' and 3rd 'Extract'
{
  if (startTime >= 23) {
    throw new Error('Saturday schedule overflow ('+startTime+
      'h >= 23:00) for planet, "'+planet+'" — allocate to a new Star tunnel!');
  }
  let [startHour,startMin] = SplitTime(startTime);
  let startMinMin = MinMinString(startMin);
  ScriptApp.newTrigger(phase+'Schedule')  // in TunnelCode.gs
           .timeBased()
           .onWeekDay(ScriptApp.WeekDay.SATURDAY)
           .atHour(startHour)
           .nearMinute(startMin)
           .create();
  PropertiesService.getScriptProperties()
    .setProperty('Exec_'+phase+'_'+cv.activeSpreadsheetId,
      "Sat "+startHour+":"+startMinMin);
  Logger.log('Scheduled "'+phase+'Schedule" trigger for planet, "'+
    planet+'" to start on Saturday at '+startHour+':'+startMinMin);
}

/**
 * Establish the weekly trigger schedules for the current spreadsheet
 *  - referred to as a Planet, e.g. Earth.
 * This includes ImportSchedule within TunnelCode.gs preceding follow-up schedules for
 * ChartSchedule and ExtractSchedule.
 */
function SetWeeklyPlanetSchedule() {
  let numRunners = cv.allRunnersSheet.getLastRow()-cc.runnersStartROW+1;
  // 0. Prepare by deleting existing schedules to avoid duplicate schedules
  let currentTriggers = ScriptApp.getProjectTriggers();
  eventTRIGGERS.forEach(([triggerFunction,triggerEvent]) => {
    let triggerIndex = FindTriggerMatch(currentTriggers,
      triggerFunction,triggerEvent);
    if (triggerIndex >= 0)
      ScriptApp.deleteTrigger(currentTriggers[triggerIndex]);
  });
  // 1. Import Schedule
  let planet = cv.allRunnersSheet.getRange(cc.planetNameCELL)
    .getValue().trim();
  let startTime = cc.earliestHOUR+
    planetSLOTS[planet]; // unique time slot for planet on the Sun (or same star)
  if (!(planet in planetSLOTS)) {
    throw new Error('Unknown planet name, "'+planet+'" in '+cc.planetNameCELL);
  }
  SchedulePhase(planet,startTime,'Import'); // NB: 'ImportSchedule' in TunnelCode.gs
  // 2. Chart Schedule (Earth/Mars/Venus, Neptune/Uranus, Saturn, or Jupiter):
  const postImportMINS = (numRunners<30)
    ? 0.5 // 30 mins preceding 2. ChartSchedule
    : (numRunners<50)
      ? 1.0 // 1 hr
      : (numRunners<100)  // small club
        ? 1.5
        : (numRunners<200)
          ? 3.5
          : 5;
  startTime += postImportMINS;
  SchedulePhase(planet,startTime,'Chart');
  // 3. Extract Schedule (Earth/Mars/Venus/Neptune/Uranus, Saturn, or Jupiter):
  const postChartMINS = (numRunners<100)    // small club   
    ? 0.5 // 30 mins preceding 3. ExtractSchedule
    : (numRunners<200)
      ? 1.0   // < 1 hr - e.g. Witney Roadrunners
      : 1.5   // < 1.5 hrs - e.g. Poole AC
  startTime += postChartMINS;
  SchedulePhase(planet,startTime,'Extract');      
}

// Surplus extras may be useful

function PasteAboveRangeFormula() {
  var sheet = cv.activeSpreadsheet.getActiveSheet();
  var activeCells = sheet.getActiveRange();
  var aboveCells = sheet.getRange(
    activeCells.getRow()-1, 
    activeCells.getColumn(), 
    activeCells.getNumRows(), 
    activeCells.getNumColumns()
  );
  aboveCells.copyTo(activeCells, SpreadsheetApp.CopyPasteType.PASTE_FORMULA);
}

function DuplicateAboveRowFormula() {
  var sheet = cv.activeSpreadsheet.getActiveSheet();
  var activeRange = sheet.getActiveRange();
  var row = activeRange.getRow();
  sheet.insertRowBefore(row);
  var aboveRow = sheet.getRange(row,1,1,sheet.getLastColumn());
  var originalRow = sheet.getRange(row+1,1,1,sheet.getLastColumn());
  originalRow.copyTo(aboveRow,SpreadsheetApp.CopyPasteType.PASTE_FORMULA);
}

function swapColumns() {
  // Swap columns selected by user (potentially across multiple sheets)
  var selection = cv.activeSpreadsheet.getActiveRangeList().getRanges();
  // Check if selection is valid (2 columns, same sheet or extended selection)
  if (selection.length < 2) {
    SpreadsheetApp.getUi().alert('Please select at least two columns to swap.');
    return;
  }
  var columns = selection.map(range => range.getColumn());
  if (new Set(columns).size !== 2) {
    SpreadsheetApp.getUi().alert('Please use Ctrl+ to select two columns explicitly.');
    return;
  }
  // Get unique sheets from selection
  var sheets = new Set(selection.map(range => range.getSheet()));
  // Swap columns on each sheet
  sheets.forEach(function(sheet) {
    var lastRow = sheet.getMaxRows();
    var range1 = sheet.getRange(1, Math.min(...columns), lastRow);
    var range2 = sheet.getRange(1, Math.max(...columns), lastRow);
    var temp = range1.getValues();
    range1.setValues(range2.getValues());
    range2.setValues(temp);
  });
  // cv.activeSpreadsheet.getActiveRangeList().removeAllRanges();
}

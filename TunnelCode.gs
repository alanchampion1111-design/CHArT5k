/* -------------------------------------------------------------------------------------
/
/ This is the client-end GoogleApp Script that resides within the Family Template
/ Google Spreadsheet.  It complements the server side JavaScript index-ngrok.js script since
/ dependent on those asynchronous import functions.
/ It primarily consist of a series of eight macro-based functions aimed at automating
/ the capture of results (Phase II) including positions (Phase III), and subsequently
/ automating the retro catch-up (Phase IV) and the automation of adding new members
/ (Phase V) as a pre0requisite for start-up of new families/clubs:
/   1.  Import result for each runner     (Phase II & III positions)
/       (ImportResultForEachRunner      - Ctrl+Alt+Shift+0) - triggered weekly
/   2.  Import results on event date      (Phase V)
/       (ImportResultsOnEventDate       - Ctrl+Alt+Shift+1) - as 1, on special days
/   3.  Catch-up all positions            (Phase IV)
/       (CatchUpAllPositions            - Ctrl+Alt+Shift+3)
/   4.  Batch positions for runner        (Phase IV)    
/       (BatchPositionsForRunner        - threading)
/   5.  Add new member                    (Phase V)
/       (AddNewMember                   - Ctrl+Alt+Shift+7)
/   6.  Delete existing member            (Phase V)
/       (DeleteExistingMember           - Ctrl+Alt+Shift+8)   
/   7.  Spawn new family (or club)        (Phase V)
/       (SpawnNewGroup                  - Ctrl+Alt+Shift+9)
/   8.  Add first member                  (Phase V) - effected by 7. Spawn...
/       (AddFirstMember)
/
/---------------------------------------------------------------------------------------
 */

/**
 * @OnlyCurrentDoc
 *  // Ensure authorisation granted via appsscript.json
 * @scope https://www.googleapis.com/auth/script.external_request
 * @scope https://www.googleapis.com/auth/script.scriptapp
 * @scope https://www.googleapis.com/auth/spreadsheets
 * @scope https://www.googleapis.com/auth/script.container.ui
 * @scope https://www.googleapis.com/auth/drive.readonly
 * @scope https://www.googleapis.com/auth/drive
 */

/*
Overall design context:

  A "planetary" ecosystem contains front and backend aspects in three tiers
      (where all code files are held in GitHub: https://github.com/alanchampion1111-design/CHArT5k)

    Sun: Ngrok supports Puppeteer node imports from parkrun sites on a laptop with active configuration:
        a.  C:\CHArT5k-Puppet> npm install # based on package.json dependencies
        b.  C:\CHArT5k-Puppet> ngrok http 36007
        c.  C:\CHArT5k-Puppet> ngrok start --all --config ngrok.yml
        d.  C:\CHArT5k-Puppet> node index-ngrok.js

    Planets: one per Group Spreadsheet covers:
        a.  Earth sandbox (original CHAMPION Parkrunners SS) for developing two sets of code:
              1. TunnelCode.gs (this script) used to import from the Sun
              2. CoreCode.gs used to generate comparative charts from protected imported results
              3. combine.gs provides supporting macros including the export to the Moon App
        b.  Satellite hub is a library that comprises centrally managed copies of both scripts copied from Earth.
        c.  Other Planets contain a Router.gs that directs all functional entrypoints to the Satellite hub,
            as well as each having an identical copy of appsscript.json (for constructing the 'parkrun' menus options).

    Moon: The App comprises three layers:
        a.  PullCode.gs complements the export from each and every Planet into the CHArT5k Spreadsheet
        b.  AppCode.gs, Index.html & JavaScript.html provide the driving experience to "telescope" to the relevant
            Group Spreadsheet viewports, organised under 3 screens:
              1.  my Trends
              2.  relevant subset of comparative Group Charts
              3.  Members Rankings
            This includes handling of requests to the Group Owner (or App owner) on their member set-up if member Id
            not readily identifiable.
        c.  AndroidManifest.xml & MainActivity.java provide a configured "atmospheric" SDK wrapping that enables the
            App to be published in Google Playstore.
*/

/* --------------------------------------------------------------------------
/
/   The following definitions and functions automate the addition of a new
/   result by securely connecting to the parkrun site for importing the
/   latest result, mimicking a manual extract to extract copy and paste.
/
/   There are two use-cases, where the heirarchy of function calls are:
/
/   1.  ImportResultsOnEventDate
/         ...to get event Date (dd/MM/yyyy).
/
/   1a. ImportResultForEachRunner (optional event date of Parkrun)
/         GetLastSaturday (to derive last event Date if unspecified)
/         TrackImportDate
/         OpenChromeBrowser ->
/           PauseCalcsOnCapture (if a large club)
/         >GetActiveMember ->
/           >AccessPage
//        For each active member...
/           >ImportRunnerResult
/           >CopyResultForRunner (dated)->
/             >GetRunnerResultsPage
/               >AccessPage
/             GetResultRow
//          When latest is a new result...
/             >PasteResultForRunner ->
//              Loop for each cell...
/                 CleanValue (apply links as hyperlinks)
/               FormatDate (potentially redundant)
/               AppendResultRow
/             >AppendPositionsForResult ->
/               GetResultUrl (possibly same event URL as previous runner?)
/               GetCategories (for language-based filter)
/               ExtendRange
/               >AssessPositions (for one runner, potentially same page)
/               IncludePositions
//          If insufficient time to import another member's results,
//            Trigger recursive task, ImportResultForEachRunner from next index...
/         >CloseChromeBrowser
/           ResumeCalcsOnCapture (if a large club)
/
/   2.  CatchUpAllPositions
/         OpenChromeBrowser ->
/           PauseCalcsOnCapture (if a large club)
//        Loop for each member runner...
/           LockCallerForwardsTo-> (triggers)
//            Trigger task, BatchPositionsForRunner...
//        If more catch up for other member runner...
//           Trigger recursive task, CatchUpAllPositions...
/         >CloseChromeBrowser
/           ResumeCalcsOnCapture (if a large club)
/
/   2a. BatchPositionsForRunner (threaded in series)
/         UnlockCallerForwarded
/         OpenChromeBrowser ->
/           PauseCalcsOnCapture (if a large club)
/           SyncPositionsPerRunner -> (in batches of 10 results)
/             FirstMatchRange (based on unknown Gender position)
//            When positions not previously updated...
//              Loop for each runner's result (per batch)...
/                 AppendPositionsForResult ->
/                   GetResultUrl
//                  When event is a Parkrun...
/                     GetCategories (for language-based filter)
/                     >AssessPositions (for one runner)
/                     IncludePositions
/                 Trigger forked task, BatchPositionsForRunner
/         >CloseChromeBrowser
/           ResumeCalcsOnCapture (if a large club)
/
/   2b. BatchPositionsForRunner (recurse if more to sync):
/         UnlockCallerForwarded
/         When all positions applied...
/           >CleanBatch
/  -------------------------------------------------------------------------
*/

// Tunnel global constants and variables must be defined within this file IF potentially triggered
const tc = {
  debug: true,               // WARNING: may slow down performance if true
  libPROPS: PropertiesService.getScriptProperties(),
  maxVenueCHUNK: 40,          // at special events, venue-based ordering may need split into chunks
  templateFILENAME: 'Family / Club Template',
  templateFOLDER: 'Spawned',
  familyTYPE: 'Parkrunners',  //
  clubTYPE: "Clubrunners",
  defaultDATE: '1-Sep-1939',  // considered a default unknown date (start of WWII)
  runnersNameCOLUMN: "A",     // Runners name in column A 
  runnersSurnameCOLUMN: "B",  // Runners surname in column B
  runnersFreezeDoBCOLUMN: "D",// Runners DoB in column E - not an estimate!
  runnersDoBCOLUMN: "E",      // Runners DoB in column E
  dobINDEX: 4,                // Runners DoBs in column E (for arrays or range offsets)
  parkrunnerIdINDEX: 9,       // Runners parkrun barcodes in column J (for arrays or range offsets)   
  parkrunnerIdCOLUMN: "J",    // Runners parkrun barcode in column J
  hasResultsCOLUMN: "K",      // ...results exist (D3:D), with Parkrunner Id in col J
  hasPosnsCOLUMN: "L",        // ...has Positions up-to-date based on genderPosnCOL in resuls (I3:I)
  toDoCOLUMN: "M",            // ...actively needing "to do" import results on import date
  resultsStartROW: 3,
  groupNameCELL: 'A1',        // Club name on Runners sheet (link to parkrun if exists) 
  runnerNameCELL: 'A1',       // full name of runner in EACH runner's Results sheet
  runnersStartROW: 3,
  parkrunnerIdCOL: 10,        // in column J on Runners sheet
  titleNameCELL: "A1",        // Runners cell club/family name (with link to consolidated results)
  templateNameCELL: "E1",     // Runners cell identifies the seed template (e.g. Joe_90)
  locationINDEX: 0,       // column A
  dateINDEX: 1,           // column B
  eventCOL: 1,            // column A is the event location
  dateCOL: 2,             // column B is the date of event
  runNumCOL: 3,           // column C is the instance # at event
  PBtickBoxCOL: 8,        // column H tick-box on Results sheets, ticked if value in G is PB
  PBtoAgeCatNumCOLS: 5,   // cols H..L for I..K positions between derived cols, H & L
  genderPosnCOL: 9,       // column I on each Results sheet (until on parkrun results page?)
  ageCatPosnCOL: 10,      // column J on each Results sheet
  ageGradePosnCOL: 11,    // column K on each Results sheet
  ageCatCOL: 12,          // column L is the Age Category on event date (derived from DoB)
  ageCatNowCOL: 9,        // column I on Runners sheet based on TODAY (ok if imported same day)
  resultsDateCOLUMN: "B",       // results Dates on each runner's result sheet
  resultsAgeCatCOLUMN: "L",     // perceived age group at time of event
  resultsTempAgeCatCELL: "G1",  // when DoB omitted initially, at least retain the Age Category temporarily
  resultsConsecFailsCELL: "G1", // during Catch-up, prevents recursion on consecutive fails to match Age Cat
  dateFORMAT: 'd-MMM-yy',
  parkrunDateFORMAT: 'dd/MM/yyyy',  // date format perspective outside US (incl. for events in US)
  universalDateFORMAT: 'yyyy-MM-dd',
  summaryGroupURL: 'https://www.parkrun.org.uk/groups/',  
  summaryPrefixURL: 'https://www.parkrun.', // org.uk (domain) in D1
  consolidatedReportURL: 'https://www.parkrun.com/results/consolidatedclub/?clubNum=',
  runnersSheetNAME: 'Runners',
  overviewSheetNAME: 'Overview',
  overviewTunnelCELL: "B6",
  sampleURL: 'https://www.parkrun.org.uk/colchestercastle/results/116',
  maxTimeSECS: 6*60,  // GAS execution limit is 6 mins
  oneDAY: 24*60*60*1000  // milliseconds in a day.
};
var tv = {
  activeSpreadsheet: SpreadsheetApp
    .getActiveSpreadsheet(),      // allows dynamic shift to new context
  browserSession: undefined,      // Shared by threaded/recursed processes since lingers
  startTime: Date.now(),
  numImports: 0
};
tv.activeSpreadsheetId = tv.activeSpreadsheet.getId();       // the originator ID
tv.allRunnersSheet = tv.activeSpreadsheet   // MUST redo after a dynamic shift during spawning
  .getSheetByName(tc.runnersSheetNAME);     // ...for new runners from initiating Spreadsheet
tv.clubNAME = tv.activeSpreadsheet.getRange(tc.groupNameCELL).getValue();
tv.isClubLARGE = tv.activeSpreadsheet.getRangeByName("LARGE_CLUB").getValue();    // true if number of members is over 100 (for performance tuning)
tv.calcsPAUSED = tv.activeSpreadsheet.getRangeByName("CALCS_PAUSED");             // toggles true/false during import/catch-up (for large clubs)
tv.importDATE = tv.activeSpreadsheet.getRangeByName("IMPORT_DATE");               // Track latest import date (dd/MM/yyyy aligned with parkrun format)
tv.importCLUB = tv.activeSpreadsheet.getRangeByName("IMPORT_CLUB");               // Identifies the parkrun club(/family) group id (linked report filters import)
tv.importIDX = tv.activeSpreadsheet.getRangeByName("IMPORT_IDX");                 // Track index of runner to continue import
tv.importCNT = tv.activeSpreadsheet.getRangeByName("IMPORT_CNT");                 // Track number of imports/updates who ran on import date
tv.importSECS = tv.activeSpreadsheet.getRangeByName("IMPORT_SECS").getValue();    // avoid hitting maxTimeSECS:  ~3-8 imports before recursive reimport
Logger.log('IMPORT_SECS: '+tv.importSECS);
tv.importTODO = tv.activeSpreadsheet.getRangeByName("IMPORT_TODO")                // previous hangover expected false
Logger.log('IMPORT_TODO: '+tv.importTODO.getValue());
tv.batchSIZE = tv.activeSpreadsheet.getRangeByName("BATCH_SIZE").getValue();      // avoid hitting maxTimeSECS:  ~7-10 sets of positions before recursive batch
Logger.log('BATCH_SIZE: '+tv.batchSIZE);
tv.toDoRange = tv.allRunnersSheet.getRange(     // to do column M of Runners sheet
  tc.toDoCOLUMN+tc.runnersStartROW+":"+tc.toDoCOLUMN);
tv.browserURL = tv.activeSpreadsheet
  .getSheetByName(tc.overviewSheetNAME)
  .getRange(tc.overviewTunnelCELL).getValue()    //  e.g. https://harmless-subarctic-barrier.ngrok-free.dev
  .toString().trim();           // shared local service (stable ngrok for 1GB & 20k requests/mth)
if (tc.debug)
  Logger.log('Current Spreadsheet Id: '+tv.activeSpreadsheetId); 

function PauseCalcsOnCapture() {
  // 🚀 FAILSAFE: Verify ranges exist and validate state before freezing MAP/LAMBDA formulae
  if (tv.isClubLARGE) {
    tv.calcsPAUSED.setValue(true);
    SpreadsheetApp.flush();
  }
}

function ResumeCalcsOnCapture() {
  // 🚀 FAILSAFE: Verify ranges exist before awaking the MAP/LAMBDA formulae
  if (tv.isClubLARGE) {
    tv.calcsPAUSED.setValue(false);
    SpreadsheetApp.flush();
  }
}

async function FetchNgrok(path, options = {}) {
  options.headers = options.headers || {};
  options.headers["ngrok-skip-browser-warning"] = "true"; // Bypass ERR_NGROK_6024 warning (arises 1st call)
  return await UrlFetchApp.fetch(tv.browserURL+'/'+path, options);
}

async function OpenChromeBrowser() {
  const initBrowserURL = 'initBrowser';
  try {
    var response = await FetchNgrok(initBrowserURL);
    browserSession = response.getContentText();   // WS Endpoint lingers for upto 60 minutes
    PauseCalcsOnCapture();    // if a large club
    Logger.log('Session: '+browserSession);
    return true;
  } catch (err) {
    Logger.log(err);
    return false;
  }
}

async function AccessPage(
  thisUrl = tc.sampleURL,
  timeSecs = 20)
{
  // Replicating your exact working Ngrok string format
  const getBrowserURL = tv.browserURL + '/getUrl?url=' + thisUrl;
  let timeMax = timeSecs * 1000;
  try {
    var response = await UrlFetchApp.fetch(getBrowserURL, {
      muteHttpExceptions: true,
      timeout: timeMax,
      headers: {
        "ngrok-skip-browser-warning": "true" // Keeping ngrok happy
      }
    });
    return response.getContentText();
  } catch (err) {
    Logger.log(err + ' within ' + thisUrl);
    return null;
  }
}

async function NewAccessPage(
  thisUrl = tc.sampleURL,
  timeSecs = 20)
{
  const getFetchURL = 'getUrl?url='+thisUrl;
  let timeMax = timeSecs*1000;
  try {
    var response = await FetchNgrok(getFetchURL,
      {muteHttpExceptions:true,timeout:timeMax});
    return response.getContentText();
  } catch (err) {
    Logger.log(err+' within '+thisUrl);
    return null;
  }
}

async function CloseChromeBrowser() {
  const stopBrowserURL = 'stopBrowser';
  try {
    ResumeCalcsOnCapture();   // if a large club
    var response = await FetchNgrok(stopBrowserURL);
  	Logger.log('Session ended. '+response.getContentText());
    browserSession = undefined;
  } catch (err) {
    Logger.log(err);
  }
}

// Although driven from UK site, specific results are on different domains in other countries
const parkrunURL = 'https://www.parkrun.org.uk/';
const parkrunnerURL = parkrunURL+'parkrunner/';
const allForONE = '/5k/'; // Cache as prev if same location as next member

async function GetRunnerResultsPage(
  parkrunnerId = '1213963', // default useful for testing
  thisPage = undefined)     // already retrieved (short-circuit)
{
  if (thisPage) return thisPage;
  const thisParkrunnerURL = parkrunnerURL+parkrunnerId+allForONE;
  if (tc.debug)
    Logger.log('2a. Runner URL: '+thisParkrunnerURL);
  return AccessPage(thisParkrunnerURL)
  .then (htmlContent => {  // ensures htmlContent is not a Promise
    return htmlContent;
  })
  .catch (error => {
    Logger.log('ERROR: Unable to access page, '+thisParkrunnerURL+'...\n'+error);
    return null;
  });
}

/**
 * Gets a specific result row for a runner (default to latest in the first row)
 *  @param {Array<string>} bodyRows - Array of HTML rows containing result data.
 *  @param {number|string} [eventRef=0] - Index of the result (0 = latest) or date (dd/MM/yyyy) of result.
 * @returns {string|null} The matching result row HTML, or null if a matching date is not found
 * Assumes operates within "universal" (non-US) date browser setting.
 */
function GetResultRow(
  bodyRows,
  eventRef = 0)  // default to latest (indexed 0) in first row; otherwise match as a date 
{
  if (typeof eventRef === 'number') {
    return bodyRows[eventRef];
  } else {
    return bodyRows.find(row => row.includes(`>${eventRef}<`))
  }
}

/**
 * Copies the latest result for a given parkrunner ID from Parkrun site
 *    @param {string} parkrunnerId - The ID of the parkrunner
 *    @param {string} runnerNameId - skip copy if result on runner's results sheet
 *    @eventRef (string) - ALL or date (dd/MM/yyyy assumes UK format on parkrun site)
 *    @thisPage (html) - typically preloaded when ALL only
 *  @returns {array|null} - represents the latest result (or null if none)
 */
async function CopyResultForRunner(
  parkrunnerId = "777764",    // defaults for testing
  runnerNameId = 'Alan_13',
  eventRef = undefined,   // typically a date (dd/MM/yyyy) otherwise latest
  thisPage = undefined)   // pre-loaded Results Page 
{
  // TODO: 5k result table does not (yet) show Gender position,
  //       ...nor positions for Age-Category nor Age-Grade (%age)
  if (eventRef && eventRef !== 'ALL') {
    // Skip result if already imported as latest, although positions may be unknown
    var resultsSheet = tv.activeSpreadsheet.getSheetByName(runnerNameId);
    // Location & date (cols A..B) should suffice for match & skip PasteResult...
    let latestResult = resultsSheet.getRange(resultsSheet.getLastRow(),1,1,tc.dateCOL)
      .getDisplayValues()[0];   // Assume dated event (if exists) is at the end
    if (latestResult[tc.dateINDEX] === FormatDate(eventRef)) {
      if (tc.debug)
        Logger.log('Skip re-importing duplicate (although positions may need updating) for runner, '+runnerNameId);
      return latestResult;
    }
  }
  return GetRunnerResultsPage(parkrunnerId,thisPage)  //  skips if thisPage pre-loaded!!
  .then (allResults => {   // ensures allResults is not a Promise
    if (allResults) {
      let tables = allResults.match(/<table[\s\S]*?<\/table>/ig);
      if (tables && tc.debug) Logger.log('Found ['+tables.length+'] tables in results for runner, '+parkrunnerId);
      if (tables && tables.length>2) {
        allResults = tables[2]; // 5k results (if any) are in 3rd table
        // if (tc.debug) Logger.log('5k Results table: '+allResults); 
        // var headerRow = allResults.match(/<thead>.*?<\/thead>/s);
        // TODO: columns may change - WARN if so?
        var bodyContent = allResults.match(/<tbody>.*?<\/tbody>/s)[0];
        var bodyRows = bodyContent.match(/<tr[^>]*>.*?<\/tr>/gs);
        bodyRows = bodyRows.filter(row => !row.includes('junior'));    // junior 2km times upset rankings
        if (bodyRows && bodyRows.length>0) {
          if (eventRef === 'ALL') {   // return 2D array of results
            return bodyRows.map(row => {
              var cells = row.match(/<td>.*?<\/td>/gs);
              return cells.map(cell => cell.replace(/<td>|<\/td>/g, "").trim());
            });
          } else { // single result, default to latest unless specific date
            var resultRow = GetResultRow(bodyRows,eventRef);  
            if (resultRow) {
              var cells = resultRow.match(/<td>.*?<\/td>/gs);
              if (cells) {
                var values = cells.map(function(cell) {
                  return cell.replace(/<td>|<\/td>/g,"").trim();
                });
                return values;
              } else {
                Logger.log('WARNING: No cells found in row, '+resultRow+' for runner, '+parkrunnerId);
                return null;
              }
            } else if (!eventRef) {
              Logger.log('Unable to find results for runner, '+parkrunnerId);
              return null;
            }
          }            
        } else {
          Logger.log('WARNING: Unable to find results row for runner, '+parkrunnerId);
          return null;
        }
      } else {
         Logger.log('WARNING: No results yet for runner Id, '+parkrunnerId);
        return null;
      }
    } else {
      Logger.log('ERROR: Missing results page for runner Id, '+parkrunnerId);
      return null;
    }
  })
  .catch (error => {
    Logger.log('ERROR: Failed to get results for runner Id, '+parkrunnerId+'...\n'+error);
    return null;
  });
}

let hyperLinks = [];  // Preserves the links from the runner's page

/**
 *  Clean (each) cell, perhaps double clean if necessary)
 *  ...while formatting the values as hyperlinks where so on the page
 *    @param {string} cell - Cell value to clean
 *  @returns {string|number} Cleaned cell value
 *  @sideeffect Pushes hyperlinks to global hyperLinks array
 */
function CleanValue(cell) {
  var value = cell;
  switch (true) {
    case cell.startsWith('<span '):       // for Date, ALSO has an outer <a href
      value = cell.replace(/<span[^>]*>(.*?)<\/span>/,'$1');
    case cell.startsWith('<a href='):   // for Event (location), Date, or Run #
      var href = value.match(/href=['"]([^'"]+)['"]/)[1];
      hyperLinks.push(href.replace(/<[^>]*>/g,''));
      value = value.replace(/<[^>]*>/g,'');
      return value;
    case /^\d{2}:\d{2}$/.test(cell):      // for Elapsed time (under an hour)
      return '00:' + value;
    case cell.includes(':'):              // for Elapsed time (over an hour)
      return value;
    case cell.includes('%'):              // for Age-grade (%age)
      return value;
    case /^\d+$/.test(cell):              // Posn (potentially other numbers)
      return parseInt(value,10);
    case cell.includes('&nbsp'):
      value = cell.replace(/&nbsp;/g,''); // for PB?, ALSO needs trim
    default:
      return value.trim();
  }
}

/**
 *  Formats a date string into a specified format.
 *    @param {string} dateSource - Date string from parkrun site (dd/MM/yyyy expected) including from US (when run outside US) 
 *    @param {string} dateFormat - Output date format (e.g. "d-MMM-yy")
 *  @returns {string} Formatted date string, universally consistent with formatting on sheet
 */
function FormatDate(dateSource,dateFormat=tc.dateFORMAT) {
  return Utilities.formatDate(  // ensure ISO dates beforehand
    new Date(dateSource.replace(/(\d+)\/(\d+)\/(\d+)/,'$3-$2-$1')),
    Session.getScriptTimeZone(),dateFormat  
  );
}

/**
 *  Converts a formatted date string back to a Date for comparison
 *    @param {string} dateSource - Date string, typically as an international format ('d-MMM-yy') 
 *    @param {string} dateFormat - Input date format (e.g. "d-MMM-yy")
 *  @returns {Date} - expected a value based on 2000+year + month-value + day-of-month
 */
function RawDate(dateSource,dateFormat=tc.dateFORMAT) {
  return Utilities.parseDate(
    dateSource,Session.getScriptTimeZone(),
    dateFormat  // assume ISO date format presented on spreadsheet
  );
}

function PrepareResultRow(thisResult) { // cols A..G (7)
  const linksNUM = hyperLinks.length; // cols A..C (3)
  try {
    thisResult = thisResult.map(cellValue => {
      if (hyperLinks.length) {        // initially, assume 3?
        return '=HYPERLINK("'+
          hyperLinks.shift()          // ..with consuming side-effect
          +'","'+cellValue+'")';
      } else {        // D..G as normal
        return cellValue;
      }
    });
    let formulae = thisResult.slice(0,linksNUM);  // A-C
    let values = thisResult.slice(linksNUM);    ``// D-G
    return [formulae,values];
  } catch (err) {
    Logger.log('ERROR: Unable to add hyperlinks correctly to latest result for runner...\n'+err);
    return null;
  }
}

/**
 *  Appends a result row (columns A-G) into results sheet (including 2 or more hyperlinks)
 *    @param {string[]} thisResult - Latest result (cell values) for a runner
 *    @param {Sheet} resultsSheet - Sheet to append the latest result row
 *    @param {offset} default append (or update last if first row)
 *  @returns {range} resultsRow - contains the results link to determine detailed positions
*/
// TODO: Potentially replace with PrepareResultRow, and then setValue in the caller?
function AppendResultRow(
  thisResult,   // cols A..G (7)
  resultsSheet,
  numRows = 1)
{
  try {
    // const linksNUM = hyperLinks.length;             // cols A..C (3)
    thisResult = thisResult.map(cellValue => {
      if (hyperLinks.length) {    // initially, assume 3?
        return '=HYPERLINK("'+
          hyperLinks.shift()      // ..with consuming side-effect
          +'","'+cellValue+'")';
      } else {        // D..G as normal
        return cellValue;
      }
    });
    // Apply likewise differently to the linked cells
    var insertRow = resultsSheet.getLastRow()+1;  // Assumes MAP formula in 1st Row is never the last
    resultsSheet.getRange(insertRow,1,1,thisResult.length)
      .setValues([thisResult]); 
    var pastedRowRange = resultsSheet.getRange(insertRow,1,1,thisResult.length);
    if (numRows === 1)
      if (insertRow > tc.resultsStartROW)
        resultsSheet.getRange(insertRow,tc.PBtickBoxCOL)   // column beyond paste
          .clear({contentsOnly: true,
            skipFilteredRows: true})    // complement to MAP prevents FALSE 
          .insertCheckboxes();          // c/fwd tickbox restored
    return pastedRowRange;
  } catch (err) {
    Logger.log('ERROR: Unable to add hyperlinks correctly to latest result for runner...\n'+err);
    return null;
  }
}

/**
 * Pastes the latest or dated result for a given runner into their sheet.
 *    @param {array} thisResult - representing the latest (single) result
 *    @param {string} [runnerNameId="Alan_13"] - name of the runner's results sheet
 *  @returns {Range} - where result was pasted or had been except positions (otherwise null)
 */
function PasteResultForRunner(
  thisResult,     // assumes a single row to be added
  runnerNameId = "Alan_13")
{
  if (tc.debug)
    Logger.log('Consider pasting result into unique runner sheet, '+runnerNameId+'...');
  try {
    const considerROWS = 2;   // duplicate from previous results may include non-parkrunner events
    hyperLinks = [];   // discard any hyperLinks from duplicate results
    thisResult = thisResult.map(CleanValue);   // includes 00: (for hh:) prefix on elapsed time
    let thisDate = thisResult[tc.dateINDEX] = FormatDate(thisResult[tc.dateINDEX]);   // 03/10/2026 -> 3-Oct-26
    let rawDate = RawDate(thisDate);
    if (tc.debug)
      Logger.log('Raw date (from '+thisDate+'): '+rawDate);
    var considerEventRows = Math.ceil((new Date() - rawDate)/(1000*60*60*24*7))+considerROWS;
    var thisLocation = thisResult[tc.locationINDEX];
    var resultsSheet = tv.activeSpreadsheet.getSheetByName(runnerNameId);
    var lastRow = resultsSheet.getLastRow();
    var maxRows = Math.min(considerEventRows, lastRow-tc.resultsStartROW+1); // e.g. 1 if only 3 rows
    var firstPrevRow = lastRow - maxRows + 1;   // e.g. 18=22-2+1 (from 19th row if last is 23)
    if (tc.debug)
      Logger.log('Range for checking if any duplicates: from row, '+firstPrevRow+' for '+
        maxRows+' rows');
    var previousResultsRange = resultsSheet.getRange(firstPrevRow,1,maxRows,resultsSheet.getLastColumn());
    var previousResults = previousResultsRange.getValues();   // DisplayValues is slower! 
    // if (tc.debug) Logger.log('Match previous results:\n'+previousResults);
    if (previousResults.length < 1) {
      Logger.log('ERROR: No previous result for unique runner, '+runnerNameId+' to be able to match new result');
      return null;
    }
    if (tc.debug)
      Logger.log('Matching dated event result from previous '+considerEventRows+' results on sheet, '+runnerNameId+'...');
    let matchingResults = previousResults.map(function (row) { // match with thisDate format
      return row[tc.locationINDEX] + '&' + FormatDate(row[tc.dateINDEX]);
    });
    let matchIndex = matchingResults.indexOf(thisLocation + '&' + thisDate);  // check duplicate?
    if (matchIndex > -1) {   // existing result, but is it complete?
      hyperLinks = [];  // discard pending hyperlinks since redundant for duplicate result
      if (tc.debug)
        Logger.log('Previously captured result at '+thisLocation+' on '+thisDate+
          ' for unique runner, '+runnerNameId);
      let partialResult = previousResultsRange.offset(matchIndex, 0, 1);
      // Check whether existing result has h ad positions
      let genderPositionKnown = previousResults[matchIndex][tc.genderPosnCOL - 1];  // 0-indexed
      // let genderPositionKnown = partialResult.getCell(1,tc.genderPosnCOL).getValue();
      if (tc.debug)
        Logger.log('genderPositionKnown [row]: ' + genderPositionKnown
          + ' [' + matchIndex + ' from ' + firstPrevRow + ']');
      if (genderPositionKnown !== "") {
        Logger.log('Previously imported result for '+thisLocation+' on '+thisDate+
          ' already added (with positions) for unique runner, '+runnerNameId);
        return null;    // No update needed if positions already known
      } else {
        Logger.log('INFO: Matched result at '+thisLocation+' on '+thisDate+
          ' for unique runner, '+runnerNameId+'except for positions')
        return partialResult;   // continue as if new result because positions omitted
      }
    } else {    // new result
      if (tc.debug)
        Logger.log('Appending new result for '+thisLocation+' on '+thisDate+
          ' added for unique runner, '+runnerNameId);
      var pastedResult = AppendResultRow(thisResult, resultsSheet);
      Logger.log('INFO: New result imported for '+thisLocation+' on '+thisDate+
        ' added for unique runner, '+runnerNameId);
      return pastedResult;
    }
  } catch (err) {
    Logger.log(err+' within '+thisUrl);
    return null;
  }
}

/**
 * Determines extra positions for a runner from parkrun results page
 *  @param {string} matchRunner
 *  @param {string} thisUrl 
 *  @param {string} ageCat 
 *  @param {string} genderCat (= '' if gender position already known)
 *  )
 * @return {Promise<Array>} [acPosn,agPosn,gcPosn]
 */
async function AssessPositions(matchRunner,thisUrl,ageCat,genderCat,cacheUrl=false) {
  const filterFetchURL = 'filterUrl'
    +'?url='+thisUrl
    +'&rn='+encodeURIComponent(matchRunner)
    +'&ac='+ageCat
    +'&gc='+genderCat      // possibly blank if already taken from club report
    // +'&ag='Age-Grade'   // assume internal default
    +'&cache='+cacheUrl;   // only cache on import for event-date / latest date
  try {
    var posnsObject = await FetchNgrok(filterFetchURL,
      {muteHttpExceptions:true,timeout:25000});
    let positions = posnsObject.getContentText();
    if (tc.debug)
      Logger.log('INFO: Runner, '+matchRunner+' has extra positions:\t'+positions);
    if (positions.includes('ERROR')) {
      Logger.log('WARNING: Unmatched '+matchRunner+' in event link, '+thisUrl);
      return null;
    } else {
      var posns = JSON.parse(positions);
      return {  // indexed JSON list expected from filterUrl
        gcPosition: posns.gcPosition,
        acPosition: posns.acPosition,
        agPosition: posns.agPosition
      };
    }
  } catch (err) {
    Logger.log(err+' within AssessPositions '+thisUrl);
    return null;
  }
}

/**
 * Includes extra positions into latest runner's result row on sheet
 *  @param {Range} resultRange 
 *  @param {Object} extraPosns (.gcPosition,.acPosition,.agPosition)
 */                                                 
function IncludePositions(resultRange,extraPosns) {
  // WARNING: resultRange normally a sheetrange to update cell values
  resultRange.offset(0,tc.genderPosnCOL-1,1,3)
  .setValues([[
    extraPosns.gcPosition,  // col. I - Gen(der) Posn
    extraPosns.acPosition,  // col. J - Age (Group) Posn
    extraPosns.agPosition   // col. K - (Age) Grade Posn (not %age)
  ]]);
}

/**
 * Extends the runner's result range passively, typically one result in a single row
 *  @param {Range} resultRange 
 *  @param {numeric} numRows 
 *  @param {numeric} numCols
 */
function ExtendRange(resultRange,numRows,numCols) {
  // Two derived values are generated from a MAP function set for the first result in the table 
  resultRange = resultRange.offset(0,0,resultRange.getNumRows()+numRows,resultRange.getNumColumns()+numCols);
  // resultRange.getCell(resultRange.getNumRows(),tc.ageCatCOL)
  //  .setValue(null);  // no conflict in derivation from event date in col B and runner's DoB
  if (tc.debug) Logger.log('Extended range of results by '+numRows+' rows and '+numCols+' columns');
  // resultRange implicitly includes  derived Age-Category in col L (assumes MAP function in 1st result)
  let ageCatCell = resultRange.getCell(1,tc.ageCatCOL);
  let ageCatCellRef = ageCatCell.getA1Notation();
  let ageCat = ageCatCell.getValue();
  if (tc.debug) Logger.log('Age-Category is '+ageCat+' in new runner row at cell, '+ageCatCellRef);
  return resultRange;
}

/**
 * Gets the URL for the event from the hyperlink (against the date in Col B)
 * Otherwise, legacy solution uses event data and instance from neighbouring cells 
 * Handles specific non-UK event locations by mapping them to their respective parkrun domains.
 * Handles anomalies on some Parkrun Parks including/excluding 'Park' in parkrun domains
 */
function GetResultsUrl(eventDateCell) {   // ,eventLocation,eventInstance) {
  var resultsLink;
  // const eventDate = eventDateCell.getValue; // getDisplayValue is slower!
  // eventDateCell.activate();   // hyperlink may surface when cell selected?
  let richText = eventDateCell.getRichTextValue();
  // if (richText) {   // WARNING: Only works for cells with HYPERLINK formulae
  resultsLink = richText.getLinkUrl();
  resultsLink = (resultsLink.includes('parkrun')) ? resultsLink : null;
  return resultsLink;
}

// Since 2026, these three MAP definitions are now needed to correspond to the correct gender and age-category
// Assume derived from age category: e.g. SW25-29 for native UK => SV25-29 in NL event (and vice-versa)
// TODO: For international, better to inspect the gender position directly from detailed result?
const genderMAP = {
  'en': { M: 'Male', W: 'Female' },       // confirmed
  'nl': { M: 'Man', V: 'Vrouw' },         // confirmed
  'de': { M: 'Männlich', F: 'Weiblich' }, // confirmed
  'it': { M: 'Uomo', W: 'Donna' },        // confirmed
  'fr': { H: 'Homme', F: 'Femme' },
  'da': { M: 'Mand', W: 'Kvinde' },
  'fi': { M: 'Miehet', N: 'Naiset' },     // confirmed
  'lt': { V: 'Vyras', M: 'Moteris' },     // confirmed
  'no': { M: 'Mann', K: 'Kvinne' },       // confirmed
  'pl': { M: 'Mężczyzna', W: 'Kobieta' },
  'se': { M: 'Man', K: 'Kvinna' },
  'jp': { M: '男子', W: '女子' }    // pronounced Danshi or Joshi
};

const toUK= {
  'en': { 'M': 'M', 'W': 'W' },     // confirmed
  'nl': { 'M': 'M', 'V': 'W' },     // confirmed
  'de': { 'M': 'M', 'F': 'W' },     // confirmed
  'it': { 'M': 'M', 'W': 'W' },
  'fr': { 'H': 'M', 'F': 'W' },
  'da': { 'M': 'M', 'W': 'W' },     // confirmed as en
  'fi': { 'M': 'M', 'N': 'W' },     // confirmed
  'lt': { 'V': 'M', 'M': 'W' },     // confirmed
  'no': { 'M': 'M', 'K': 'W' },
  'pl': { 'M': 'M', 'W': 'W' },
  'se': { 'M': 'M', 'K': 'W' },
  'jp': { 'M': 'M', 'W': 'W' }      // confirmed as en
};

// Together with the inverse of toUK allows a native gender abbrev. to be translated
// to any other event country gender in two steps (via this 2-way UK mapping)
let fromUK = {};    
Object.keys(toUK).forEach(lang => {
  fromUK[lang] = {};
  Object.entries(toUK[lang]).forEach(([local,uk]) => {
    fromUK[lang][uk] = local;
  });
});

const countryMAP = {
  'uk': 'en',
  'ie': 'en',
  'us': 'en',
  'au': 'en',
  'za': 'en',
  'at': 'de',
  'nl': 'nl',
  'de': 'de',
  'it': 'it',
  'fr': 'fr',
  'dk': 'da',
  'fi': 'fi',
  'no': 'no', // without any stage prefix char (omit J, S and V)
  'pl': 'pl',
  'se': 'se', // without stage prefix char for J(unior) or S(enior)
  'jp': 'jp',
  'ca': 'en', // or 'fr' for French-speaking Canada?
  'sg': 'en',
  'nz': 'en',
  'my': 'en', // or 'ms' for Malay
  'na': 'en',
  'lt': 'lt',
  'es': 'es'    // Add Spain to other MAPs when launched
};

/**
 * Returns the gender and age category based on the URL domain of the event
 * which may differ from the native country of the spreadsheet
 *    @param {string} [eventUrl=parkrunURL] - URL to determine domain
 *    @param {string} [thisAgeCat='VW35-39'] - Gender code (M/U/H or W/V/K/D/F)
 *  @returns {array} [Gender code (e.g. "Male" for M, "Vrouw" for V, etc.), Event-based age-category]
 */
function GetCategories(
  eventUrl = parkrunURL,      
  thisAgeCat = 'VW35-39')   // as on (native) spreadsheet
{
  // TODO: retrieve native Domain/Language from  the spreadsheet (owner home)
  const nativeDOMAIN = 'uk';
  const nativeLANG = countryMAP[nativeDOMAIN];              // i.e. en
  let eventDomain = eventUrl.split('/')[2];
  let eventCountry = eventDomain.split('.').pop();          // e.g. at
  let eventLang = countryMAP[eventCountry] || eventCountry; // e.g. de
  let newAgeCat = thisAgeCat;   // default to no change
  if (nativeLANG !== eventLang) {   // convert native -> UK -> event,
    // ...assumes prefix is V(eteran), S(enior), or J(unior), even in Japan!
    let thisGender = thisAgeCat[1];
    newAgeCat = thisAgeCat.replace(thisGender,          // e.g. W => V
      fromUK[eventLang][toUK[nativeLANG][thisGender]]   // VW35-39 => VV35-39
    );
  }
  let genderWord = genderMAP[eventLang][newAgeCat[1]];
  // strip stage prefix (J, S or V) if Norway, or if Sweden unless Veteran
  if (eventLang === 'no' || (eventLang === 'se' && /^[JS]/.test(newAgeCat)))
    newAgeCat = newAgeCat.slice(1);
  return [genderWord,newAgeCat];
}

let failedCatch = [];   // tracks failed rows per batch of CatchUp... to revise estimated DoB

/**
 * Appends detailed positions to an individual runner's sheet beyond the current range.
 * Used initially where region needs extended OR later on catch up when already so.
 *    @param {string} runnerFullName - Runner's full name
 *    @param {Range} resultRange - Range of result data
 *    @param {number} runnerIndex - index of runner imported to date (unless -1 as default)
 *    @param {boolean} cacheUrl - cache as separate Page for re-use
 *    @param {Object|null} [preFetchedPosns=null] - {gcPosition,acPosition,agPosition} if fetched
 *  @returns {boolean} Success flag
 */
 async function AppendPositionsForResult(runnerFullName,resultRange,
  runnerIndex = -1,   // by default, do NOT track importing positions for all runners
  cacheUrl = false,
  preFetchedPosns = null)
{
  const runNumCOL = 3;          // column C is the instance # at event
  let runNumber = resultRange.getCell(1,runNumCOL).getValue();
  if (!runNumber) return false;   // Skipping any non-Parkrun instance since no positions
  else {
    try {
      let eventLocation = resultRange.getCell(1,tc.eventCOL).getValue();
      let eventDateCell = resultRange.getCell(1,tc.dateCOL);
      let extResultRange = (resultRange.getNumColumns() < tc.ageCatCOL)
        ? ExtendRange(resultRange,0,tc.PBtoAgeCatNumCOLS) // extends to include H..L (for Import use-case)
        : resultRange;             // Result row range previously extended (for Catch-up use-case)
      let genderPositionKnown = extResultRange.getCell(1,tc.genderPosnCOL).getValue();
      if (genderPositionKnown) {
        if (runnerIndex >= 0)
          tv.importIDX.setValue(runnerIndex+1);
        return false;  // Skipping since extra position(s) already on the sheet
      } else {
        let ageCat = extResultRange.getCell(1,tc.ageCatCOL).getValue();  // derived from Date-DoB
        try {
          let extraPosns = null;
          if (preFetchedPosns && preFetchedPosns.gcPosition != null) {
            extraPosns = preFetchedPosns;
            Logger.log('INFO: Retrieved pre-fetched positions for '+runnerFullName+': '+JSON.stringify(extraPosns));
          } else {
            let resultsLink = GetResultsUrl(eventDateCell); // assumes hyperlink behind Date (in col B)
            let genderCat;  // is out of Range!!
            [genderCat,ageCat] = GetCategories(resultsLink,ageCat); // e.g. naturalise per language
            extraPosns = await AssessPositions(runnerFullName,resultsLink,ageCat,genderCat,cacheUrl);
          }
          if (extraPosns && extraPosns.acPosition != null) {
            IncludePositions(extResultRange,extraPosns);  // into cells, I..K on result row
                tv.importIDX.setValue(runnerIndex+1);
            return true;
          } else {
            Logger.log('CAUTION: Consider revising DoB of '+runnerFullName+' to ensure matching category ('
              +ageCat+') at '+eventLocation+' on '+eventDateCell.getDisplayValue()+'?');
            failedCatch.push(resultRange);  // to count successes
            return false;
          }
        } catch (err) {
          Logger.log('ERROR: While appending positions (inner) for runner, '+runnerFullName+': '+err);
          return false; // or throw error
        }
      }
    } catch (err) {
      Logger.log('ERROR: While appending positions (outer) for runner, '+runnerFullName+': '+err);
      return false; // or throw error
    }
  }
}

function GetLastSaturday(date) {
  // var d = new Date();
  date.setDate(date.getDate()-(date.getDay()+1)%7); // last Saturday
  return Utilities.formatDate(date,Session.getScriptTimeZone(),tc.parkrunDateFORMAT)
}

function TrackImportDate(eventDate) {
  let startIndex = 0;
  let prevImportDate = tv.importDATE.getDisplayValue();   // assumes dd/MM/yyyy format on SS (as in parkrun)
  if (tc.debug) 
    Logger.log('Import date: '+eventDate+' ('+prevImportDate+')');
  if (eventDate === prevImportDate) {   // continue since assume prev import incomplete
    startIndex = tv.importIDX.getValue();
  } else {  // fresh import - reset + Clear any leftover 'to do' ticks from an earlier aborted date
    tv.importDATE.setValue(eventDate);
    tv.importIDX.setValue(startIndex);
    tv.importCNT.setValue(0);
    tv.allRunnersSheet.getRange(tc.toDoCOLUMN+tc.runnersStartROW+":"+tc.toDoCOLUMN).setValue(false);
    SpreadsheetApp.flush();
  }
  // if (startIndex == 0)  // lazy setting if applied manually (do both!)
  //   tv.importCNT.setValue(0);
  return startIndex;
}

async function GetEventsResults(
  effectiveDate="2026-12-12")
{
  let eventsResults;
  let clubName = tv.clubNAME;
  let clubId = tv.importCLUB.getValue();
  if (clubId) {
    let clubReportUrl = tc.consolidatedReportURL+clubId;  // latest result (previous date?)
    let effectiveReportUrl = clubReportUrl+'&eventdate='+effectiveDate;
    Logger.log('INFO: Referencing consolidated report for date, '+effectiveDate+
      '; thus filtering report (if ready) for efficiency');
    var clubWideResults = await AccessPage(effectiveReportUrl,30);
    if (clubWideResults && clubWideResults.includes('<div class="table-wrapper clearfix">')) {
      clubWideResults = clubWideResults.slice(
        clubWideResults.indexOf('<div class="table-wrapper clearfix">'),
        clubWideResults.indexOf('<div class="results-error">'));
      eventsResults = clubWideResults.match(/<table[^>]*>(.*?)<\/table>/gs);
      if (eventsResults)
        Logger.log('INFO: No. of events in club report covered: '+eventsResults.length);
      else
        Logger.log('WARNING: Club report not yet produced for event date, '+effectiveDate);
    } else
      Logger.log('ERROR: Club report interrupted (re: Captcha) or format may have changed ');
  } else
    Logger.log('WARNING: No defined group OR consolidated report for date exists;'+
      ' thus checking all runners individually');
  return eventsResults;
}

/**
 * Fetches and parses the Consolidated Club Report for eventDate into a venue-sorted array.
 * Each element represents one venue/event sorted descending by club runner count:
 *   {
 *     eventName: 'Edenbrook Country parkrun',
 *     eventNum: 205,
 *     eventUrl: 'https://parkrun.org.uk/...',
 *     totalRunners: 253,
 *     runners: [
 *       { parkrunnerId: 1234567,runnerFullName: 'Dave BUSH',position: 243,genderPos: 125}
 *     ]
 *   }
 */
async function GetClubEventsRunners(
  effectiveDate="2026-12-12")
{
  let eventsRunners = null;
  let clubId = tv.importCLUB.getValue();
  if (clubId) {
    let clubReportUrl = tc.consolidatedReportURL + clubId;
    let effectiveReportUrl = clubReportUrl + '&eventdate=' + effectiveDate;
    Logger.log('INFO: Referencing '+tv.clubNAME+' consolidated report ('+clubId+') for date, '+effectiveDate+
      ' (if ready) to filter actual runners per event, for efficiency');
    var clubWideResults = await AccessPage(effectiveReportUrl,30);
    if (clubWideResults && clubWideResults.includes('<div class="table-wrapper clearfix">')) {
      let endIdx = clubWideResults.indexOf('<div class="results-error">');
      clubWideResults = endIdx > -1
        ? clubWideResults.slice(clubWideResults.indexOf('<div class="table-wrapper clearfix">'),endIdx)
        : clubWideResults.slice(clubWideResults.indexOf('<div class="table-wrapper clearfix">'));
      let eventsTable = clubWideResults.match(/<h2[^>]*>.*?<\/table>/gs);   // each event at <h2>
      if (eventsTable && eventsTable.length > 0) {
        eventsRunners = [];
        for (let event of eventsTable) {
          let nameMatch = event.match(/<h2[^>]*>(.*?)<\/h2>/i);
          let totalMatch = event.match(/A total of\s+(\d+)\s+parkrunners/i);
          let linkMatch = event.match(/<a[^>]+href=["']([^"']*\/results\/\d+\/?)["'][^>]*>/i);
          let eventName = nameMatch
            ? nameMatch[1]
              .replace(/<[^>]*>/g,'')
              .replace(/\s+parkrun$/i,'')
              .trim()
            : '';
          let totalRunners = totalMatch
            ? parseInt(totalMatch[1],10)
            : null;
          let eventUrl = linkMatch
            ? linkMatch[1]
              .replace(/\?_.*$/,'')
              .trim()
            : '';
          if (eventUrl && eventUrl.startsWith('//')) eventUrl = 'https:' + eventUrl;
          let eventNumMatch = eventUrl.match(/\/results\/(\d+)/);
          let eventNum = eventNumMatch
            ? parseInt(eventNumMatch[1],10)
            : null;
          let runners = [];   // parse each finisher  <tr> inside <tbody>
          let tbodyMatch = event.match(/<tbody[^>]*>(.*?)<\/tbody>/is);
          let eventRowsHTML = tbodyMatch ? tbodyMatch[1] : event;
          let runnerRowMatches = eventRowsHTML.match(/<tr[^>]*>.*?<\/tr>/gs) || [];
          for (let runnerRow of runnerRowMatches) {
            let cells = runnerRow.match(/<td[^>]*>.*?<\/td>/gs);
            if (!cells || cells.length < 5) continue;  // skip blank rows
            let position = parseInt(cells[0].replace(/<[^>]*>/g,'').trim(),10);
            let genderPos = parseInt(cells[1].replace(/<[^>]*>/g,'').trim(),10);
            let idMatch = cells[2].match(/parkrunner\/(\d+)/i);
            let parkrunnerId = idMatch
              ? parseInt(idMatch[1], 10)
              : NaN;
            let runnerFullName = cells[2]
              .replace(/<[^>]*>/g,'')
              .replace(/\s+/g,' ')
              .trim();
            if (!isNaN(parkrunnerId) && runnerFullName) {
              runners.push({
                parkrunnerId: parkrunnerId,
                runnerFullName: runnerFullName,
                position: position,
                genderPos: genderPos
              });
            }
          }
          if (eventUrl && runners.length > 0) {
            eventsRunners.push({
              eventName: eventName,
              eventNum: eventNum,
              eventUrl: eventUrl, // used to get all positions upfront
              totalRunners: totalRunners,
              runners: runners  // needs preserved in property if recursing on list
            });
          }
        }
        eventsRunners.sort((a,b) => b.runners.length-a.runners.length); // sort by # of runners
        let topEvent = eventsRunners[0];
        let topRunner = topEvent
          ? topEvent.runners[0]
          : null;
        Logger.log('INFO: Sorted '+eventsRunners.length +' venues from '+tv.clubNAME+
            ' club report (Top event venue: '+
          (topEvent
            ? topEvent.eventName+' ('+topEvent.eventNum+') with '+
              topEvent.runners.length+' club runners out of '+topEvent.totalRunners+' in total'
            : 'none'
            )+')'
          );
        if (tc.debug && topEvent)
          Logger.log('Top club runner: '+topRunner.runnerFullName+
            ' (A'+topRunner.parkrunnerId+') finished in position, '+topRunner.position+
            ' ('+topRunner.genderPos+' in gender)');
      } else {
        Logger.log('WARNING: Club report not yet produced for event date, '+effectiveDate);
      }
    } else {
      Logger.log('ERROR: Club report interrupted (re: Captcha) or format may have changed');
    }
  } else {
    Logger.log('WARNING: No defined group OR consolidated report exists - thus checking all runners individually');
  }
  return eventsRunners;
}

/**
 * Fetches Gender category, Age-Group category, and Age-Grade positions for all club runners at a single 
 * venue, relying on an identical URL using AssessPositions() with caching calls to the Star.
 *    @param {Array<Object>} eventRunners - Runners at a SINGLE venue,
 *        e.g. [{ runnerFullName, position, genderPos, parkrunnerId }, ...]
 *    @param {string} eventName - Venue name (or full eventUrl if passed directly)
 *    @param {string} [eventUrl] - Full event results URL at venue (e.g. 'https://parkrun.org.uk/...')
 *  @returns {Object} Map indexed by runnerFullName -> { gcPosition, acPosition, agPosition }
 *    sets properties, Venue_<parkrun-location>_<ssId>, ready to recurse on ImportResultForEachRunner
 */
async function GetClubRunnersPositions(eventRunners,eventName,eventUrl) {
  let positionsByRunner = {};
  if (!eventRunners || eventRunners.length === 0) return positionsByRunner;
  let allRunners = tv.allRunnersSheet
    .getRange(tc.runnersNameCOLUMN+tc.runnersStartROW+":"+tc.runnersSurnameCOLUMN)
    .getValues();
  if (!allRunners) return;
  let indexByFullName = {}; // Get Idx per ALL runner FullNames
  for (let i=0; i<allRunners.length; i++) {
    let fullName = allRunners[i].join(' ').trim();
    if (fullName) indexByFullName[fullName] = i;
  }
  for (let clubRunner of eventRunners) {    // at ONE event, e.g. top venue in eventsRunners[0]
    let runnerFullName = typeof clubRunner === 'string'
      ? clubRunner
      : clubRunner.runnerFullName;
    let runnerIdx = indexByFullName[runnerFullName];
    if (runnerIdx === undefined) {
      Logger.log('WARNING: Club runner, '+runnerFullName+' at '+eventName+' not found - '+
        'consider "Add new member" with parkrun barcode, '+clubRunner.parkrunnerId);
      continue;
    }
    try {
      let ageCat = tv.allRunnersSheet
        .getRange(tc.runnersStartROW+runnerIdx,tc.ageCatNowCOL)
        .getValue();  // CAUTION: Age-grade based on TODAY may not suffice - base on event date!?
      let genderCat;  // derive from ageCat BUT replace by '' because en passent from club report
      [genderCat,ageCat] = GetCategories(eventUrl,ageCat);  // naturalise (language-based)
      let extraPosns = await AssessPositions(runnerFullName,eventUrl,
        ageCat,'',true); // genderCat omitted since from club report
      if (extraPosns && extraPosns.acPosition != null) {
        extraPosns.gcPosition = clubRunner.genderPos;
        Logger.log('INFO: Extra positions captured for '+runnerFullName+' ('+eventName+'): '+
          JSON.stringify(extraPosns));    // should include Gender Position en passent
        positionsByRunner[runnerFullName] = {   // ordered by position on sheet
          gcPosition: extraPosns.gcPosition,     // instead of counting genderCat from Filter
          acPosition: extraPosns.acPosition,    // Age Group Category (from Filter)
          agPosition: extraPosns.agPosition     // Age Grade (from Sort)
        };
      }
    } catch (err) {
      Logger.log('ERROR: Failed to assess positions for '+runnerFullName +' who ran at ' +
        eventName+': '+err);
    }
  }
  Logger.log('INFO: Assessed positions for '+Object.keys(positionsByRunner).length+'/'+
    eventRunners.length+' runners at '+eventName);
  let venuePropKey = VenueRunnersPosnsPropKey(eventName);
  tc.libPROPS.setProperty(venuePropKey,   // ready to import, filtered by runners at event, with...
    JSON.stringify(positionsByRunner)   //...these prepared positions (from caching Url)
  );
  Logger.log('INFO: Holding complete set of 3 positions for '+Object.keys(positionsByRunner).length
    +' runners at '+eventName+', within spreadsheet-based property, '+venuePropKey);
  return positionsByRunner;
}

/**
 * Embryonic alternative to ImportResultForEachRunner (for large clubs)
 */
async function ImportClubResults(
  effectiveDate="2026-12-12")
{
  await OpenChromeBrowser();
  let eventsRunners = await GetClubEventsRunners(effectiveDate);
  for (let i=0; i<eventsRunners.length; i++) {
    let positionsByRunner = await GetClubRunnersPositions(
      eventsRunners[i].runners,
      eventsRunners[i].eventName,
      eventsRunners[i].eventUrl
    );
    Logger.log(JSON.stringify(positionsByRunner,null,2));
    // Import results for filtered runners at a single event (where positions known)
    // ImportResultForEachRunner(effectiveDate,positionsByRunner);
  }
  await CloseChromeBrowser();
}

async function ImportRunnerResult(index,runners,eventDate,
  clubRunnersPosns=null) // means prefetched earlier (for this event)
{
  let runner = runners[index];
  let runnerName = runner[0];     // col A for first name
  let runnerNameId = runnerName+'_'+index;
  let runnerFullName = runner.join(' ');    // from col A & B (always trim from parkrun)
  let parkrunnerId = tv.allRunnersSheet
    .getRange(tc.runnersStartROW+index,tc.parkrunnerIdCOL)
    .getValue();
  if (isNaN(parkrunnerId)) {
    Logger.log('WARNING: Skipping invalid parkrunner Id, '+parkrunnerId);
    return true;    // skip
  } else if (clubRunnersPosns &&  !clubRunnersPosns[runnerFullName]) {
    // Logger.log('Skipping runner, '+runnerFullName+' (for now?) since did not run at this event');
    return true;    // skip
  } else if (tc.debug)
    Logger.log('Parkrunner ID: '+parkrunnerId);
  let preFetchedPosns = clubRunnersPosns
    ? clubRunnersPosns[runnerFullName]
    : null;
  let effectiveIdx = clubRunnersPosns
    ? -1
    : index;  // only track importIDX in standard/mop-up mode
  return CopyResultForRunner(parkrunnerId,runnerNameId,eventDate)
    .then(thisResult => {
      if (thisResult) {
        let resultRange = PasteResultForRunner(thisResult,runnerNameId);
        if (resultRange) {
          tv.numImports++;
          Logger.log('INFO: Appending result positions for unique runner sheet, '+runnerNameId);
          return AppendPositionsForResult(runnerFullName,resultRange,effectiveIdx,
          true,preFetchedPosns); // caching may apply (e.g. for small clubs) and Chrome does it anyway
        } else {
          if (effectiveIdx >= 0)
            tv.importIDX.setValue(effectiveIdx);
          Logger.log('INFO: Positions already appended for runner, '+runnerNameId);
          return true;
        }
      } else {    // provided no timeout or other error...
        if (tc.debug)
          Logger.log('Runner, '+runnerName+' likely did not run on '+eventDate);
        return false;   // and therefore does not increment the numWhoRan
      }
    })
    .then((success) => {
      if (success) {
        let numWhoRan = tv.importCNT.getValue();
        tv.importCNT.setValue(numWhoRan+1);
      }
      return true;
    });
}

function VenuesQueuePropKey(dateYMD) {
  return 'VenuesQueue_'+dateYMD+'_'+tv.activeSpreadsheetId;
}

function VenueRunnersPosnsPropKey(eventName) {
  let venueAbbrev = eventName.toLowerCase().replace(/[\s']/g,'');
  return 'Venue_'+venueAbbrev+'_'+tv.activeSpreadsheetId;
}

function ClubReportDate(eventDate) {  // returns dateYMD
  return FormatDate(
    eventDate.toString(),   // dd/MM/yyyy not recognised as a date constructor
    tc.universalDateFORMAT  // yyyy-MM-dd
  );
}

/**
 * Determines whether to run venue-based (Mode A) imports from the Consolidated Club Report,
 * or index-based runner-by-runner (Mode B) imports, initializing or restoring the persisted venue queue
 * and per-runner 'to do' flags. Venues exceeding 'tc.maxVenueCHUNK' runners are sliced into
 * sequential chunks so large turnouts complete safely within Apps Script execution limits.
 *  @param {Array<Array<string>>} runners - 2D array of runner [forename, surname] pairs from the Runners sheet.
 *  @param {Date|string} eventDate - Target parkrun event date (e.g. '25-Dec-26' or Date object).
 *  @param {number} startIndex - Zero-based index into 'runners where processing should resume (> 0 forces Mode B).
 * @returns {Promise<[Array<Object>, Array<boolean>]>} Tuple containing:
 *   - 'venuesQueue': Ordered list of venue objects ({eventName,eventNum,eventUrl,totalRunners,runners}) to process in Mode A (empty if Mode B).
 *   - 'toDoRunners': Boolean mask aligned with Runners indicating which members still require import on 'eventDate'.
 */
async function DecideEventorSoleImport(runners,eventDate,startIndex)
{
  let toDoRunners = tv.toDoRange
    .getValues()
    .map(r => r[0] === true)
  let toDoAnyRunner = tv.importTODO.getValue();     // in M1 is true if any M3:M is true
  let dateYMD = ClubReportDate(eventDate);
  let queuePropKey = VenuesQueuePropKey(dateYMD);
  let rawQueue = tc.libPROPS.getProperty(queuePropKey);   // initial load of venue queue @ date (on this SS)
  let venuesQueue = rawQueue
    ? JSON.parse(rawQueue)
    : [];
  if (startIndex > 0 && startIndex < runners.length) {   // Assume Mode B with sole runner venues
    if (rawQueue)         //  ...and force Mode A queue to empty
      tc.libPROPS.deleteProperty(queuePropKey); //  overrides venue-based order, typically already completed
    venuesQueue = [];
    toDoRunners[startIndex] = true;   // start with this specifically (to cater for missed runner)
    tv.toDoRange.getCell(startIndex+1,1).setValue(true);    // set active on sheet (1-based)
  } else if (startIndex >= runners.length) {    // unnecessary re-run after all finished
    venuesQueue = [];
  } else if (venuesQueue.length === 0 && !toDoAnyRunner) {  // check if mode A for venue-based
    let fetchedVenues = await GetClubEventsRunners(dateYMD);
    let okResults = tv.allRunnersSheet.getRange(
        tc.hasResultsCOLUMN+tc.runnersStartROW+":"+tc.hasResultsCOLUMN)
          .getValues()
          .map(x => x[0]);
    if (fetchedVenues && fetchedVenues.length > 0) {
      venuesQueue = [];
      for (let venueChunk of fetchedVenues) {
        if (venueChunk.runners.length > tc.maxVenueCHUNK) {
          for (let i=0; i<venueChunk.runners.length; i+=tc.maxVenueCHUNK) {
            venuesQueue.push(Object.assign({},venueChunk,{
              runners: venueChunk.runners.slice(i,i+tc.maxVenueCHUNK)
            }));
          }
        } else {
          venuesQueue.push(venueChunk);
        }
      }
      tc.libPROPS.setProperty(queuePropKey,JSON.stringify(venuesQueue));
      let reportSet = {};
      for (let v of venuesQueue)
        for (let r of v.runners)
          reportSet[r.runnerFullName] = true;
      toDoRunners = runners.map((r,idx) => okResults[idx] && Boolean(reportSet[r.join(' ')]));
    } else {
      venuesQueue = [];  // No report available -> assume mode B throughout - individual import
      toDoRunners = okResults.slice();
    }
    tv.toDoRange.setValues(toDoRunners.map(f => [f]));
  }    // Col. M3:M has ticks for potential runners - initially all if no report
  return [venuesQueue,toDoRunners];
}

function CheckTimeToRecurse(contextMsg,onTimeoutFn = null) {
  let remainingTimeSecs = tc.maxTimeSECS-Math.floor((new Date().getTime()-tv.startTime)/1000);
  if (tc.debug)
    Logger.log('Script time remaining: '+remainingTimeSecs+' seconds (with '+tv.importSECS+' needed)');
  if (remainingTimeSecs < tv.importSECS) {
    Logger.log('WARNING: Insufficient time '+contextMsg+
      ' (needing '+tv.importSECS+' but only '+remainingTimeSecs+' secs remain) - so recursing');
    if (onTimeoutFn)
      onTimeoutFn();
    return Promise.reject('Avoid timeout');
  }
  return null;
}

/**
 * Executes venue-based imports (Mode A) by popping venue chunks from venuesQueue,
 * scraping each event's results page once via Puppeteer (caching: true) to capture
 * gender, age-category, and age-grade positions for all matched club runners,
 * persisting remaining queue state to Script Properties (at the Satelite Hub), and clearing completed
 * "to do" flags.
 *   @param {Array<Array<string>>} runners 2D array of runner [forename, surname] pairs from the Runners sheet.
 *   @param {Date|string} eventDate Target parkrun event date (e.g. '25/12/2026' or Date object).
 *   @param {Array<Object>} venuesQueue Mutable FIFO queue of venue chunks {eventName, eventNum, eventUrl, totalRunners, runners}.
 *   @param {Array<boolean>} toDoRunners Mutable boolean mask aligned with runners tracking remaining runners to import.
 * @returns {Promise<void>}
 */
async function ImportEventsRunnersResults(runners,eventDate,venuesQueue,toDoRunners) {
  let currentVenue = venuesQueue[0];
  let venuePropKey = VenueRunnersPosnsPropKey(currentVenue.eventName);
  let rawVenuePosns = tc.libPROPS.getProperty(venuePropKey);
  if (!rawVenuePosns) {   // Pre-fetch all positions for currentVenue, then recurse from top venue
    Logger.log('INFO: Mode A. Pre-fetching positions for venue, '+currentVenue.eventName+
      ' ('+currentVenue.runners.length+' club runners)');
    await GetClubRunnersPositions(
      currentVenue.runners,
      currentVenue.eventName,
      currentVenue.eventUrl);
    return Promise.reject('Avoid timeout');  // recurse immediately - new 6-min slot
  }
  let clubRunnerPosns = JSON.parse(rawVenuePosns);  // Import for currentVenue, shift until done
  for (let index=0; index<runners.length; index++) {    // Mode A loop for filtered runners
    if (!toDoRunners[index])     // prefiltered, include scenario where toDo runner unticked
      continue;                       // already done? or did not run
    let runnerFullName = runners[index].join(' ');
    if (!clubRunnerPosns[runnerFullName])   // filtered by toDoRunners faster?
      continue;
    let timeoutPromise = CheckTimeToRecurse(
      'mid-venue at '+currentVenue.eventName,() => tc.libPROPS
        .setProperty(venuePropKey,JSON.stringify(clubRunnerPosns))
    );
    if (timeoutPromise)
      return timeoutPromise;
    await ImportRunnerResult(index,runners,eventDate,clubRunnerPosns);
      toDoRunners[index] = false;   // clear 'to do' on completion (0-based)
    tv.toDoRange.getCell(index+1,1).setValue(false);    // de-activate on sheet (1-based)
    delete clubRunnerPosns[runnerFullName];       // pop off completed runner, until imported...
    tc.libPROPS.setProperty(venuePropKey,JSON.stringify(clubRunnerPosns));  // ...all runners @ event
  }   // ...whereby when current venue completed...
  let dateYMD = ClubReportDate(eventDate);
  let queuePropKey = VenuesQueuePropKey(dateYMD);
  tc.libPROPS.deleteProperty(venuePropKey);   // ...confirm done with this venue, and...
  venuesQueue.shift();                  // ...advance to next venue
  if (venuesQueue.length > 0) {   // ...if any venues remain...
    tc.libPROPS.setProperty(queuePropKey,JSON.stringify(venuesQueue));
    Logger.log('INFO: Completed import at venue, '+currentVenue.eventName+
      ' - recursing to next venue ('+venuesQueue[0].eventName+')');
    return Promise.reject('Avoid timeout');   // recurse next venue (sole runner when 1:1 remain)
  } else {    // unless all venues completed (with at least one runner)
    tc.libPROPS.deleteProperty(queuePropKey);
    let nextTodo = toDoRunners.indexOf(true);
    if (nextTodo !== -1) {
      tv.importIDX.setValue(nextTodo);
      return Promise.reject('Avoid timeout'); // recurse into Mode B at first remaining 'to do'
     }
  }
}

/**
 * Executes Mode B runner-by-runner imports starting from startIndex for any remaining
 * toDoRunners not resolved via Mode A (such as sole-runner venues or clubs without a
 * Consolidated Club Report), updating IMPORT_INDEX and clearing each runner's "to do" flag as completed.
 *   @param {Array<Array<string>>} runners 2D array of runner [forename, surname] pairs from the Runners sheet.
 *   @param {Date|string} eventDate Target parkrun event date (e.g. '25/12/2026' or Date object).
 *   @param {Array<Object>} venuesQueue Remaining Mode A venue queue (typically empty when Mode B runs).
 *   @param {Array<boolean>} toDoRunners Mutable boolean mask aligned with runners indicating members pending import.
 *   @param {number} startIndex Zero-based index into runners from which to begin the sequential sweep.
 * @returns {Promise<void>}
 */
async function ImportSoleRunnersResults(runners,eventDate,venuesQueue,toDoRunners,startIndex) {
  let dateYMD = ClubReportDate(eventDate);
  let queuePropKey = VenuesQueuePropKey(dateYMD);
  if (venuesQueue.length > 0) {
    tc.libPROPS.deleteProperty(queuePropKey);  // after mode A, sole runners in 'to do' column?
    Logger.log('INFO: Mode B: Sole runner events at '+venuesQueue.length+
      ' venues (or no club report) from index, '+startIndex);
  }
  for (let index=startIndex; index<runners.length; index++) {   // Mode B loop for (remaining) runners
    if (!toDoRunners[index])     // if follow-up from A, only single-runner events remain ticked
      continue;                       // already done? or did not run
    let timeoutPromise = CheckTimeToRecurse(
      'at runner index, '+index,() => tv.importIDX.setValue(index)
    );
    if (timeoutPromise)
      return timeoutPromise;
    await ImportRunnerResult(index,runners,eventDate,null);
    toDoRunners[index] = false;   // clear 'to do' on completion (including initial manual case?)
      tv.toDoRange.getCell(index+1,1).setValue(false);    // de-activate on sheet (1-based)
  }
}

/**
 *  This   triggered function gets called recursively with the same date determined
 * by the primary caller, ImportResultForEachRunner
 */
function ReImportResultForEachRunner(
  eventDate = undefined)  // undefined means always continue with precedent import date
{
  eventDate = tv.importDATE.getDisplayValue();   // consistently dd/MM/yyyy format on SS (as in parkrun)
  ImportResultForEachRunner(eventDate);
}

/**
 *  Imports the latest results for each of member runners from Parkrun site,
 *  potentially on a specific date (if scheduled or missed), otherwise the latest is assumed.
 *  There are two modus operandii:
 *    A. Multi-runner venues (runners.length > 1):
 *       1. Pre-fetches positions for top venue (saved to Venue_<name>_<ssId>)
 *          and recurses so sheet writes begin with a fresh 6-minute execution budget.
 *       2. Writes results for all runners at that venue (popping each from Venue_<name>_<ssId> as written)
 *          and recurses onto the next venue in VenuesQueue_<ssId>_<dateYMD>.
 *    B. Single-runner venues (runners.length === 1) or small clubs, perhaps without a report:
 *       Runs standard index-driven loop (startIndex) using the single-runner map (no report re-fetch).
 */
function ImportResultForEachRunner(
  // potentially import missing results for a date = e.g. '27/12/2025' or '01/01/2026'
  eventDate = undefined)  // start with latest Saturday or continue with previous date
{
  var date;
  if (typeof eventDate === 'object' && eventDate !== null && 'authMode' in eventDate)   // activated by trigger
    date = new Date(
      eventDate.year,
      eventDate.month-1,
      eventDate['day-of-month'],
      eventDate.hour,eventDate.minute,eventDate.second
    );
  else if (!eventDate)
    date = new Date();
  if (date)
    eventDate = GetLastSaturday(date);
  let dateYMD = ClubReportDate(eventDate);
  var startIndex = TrackImportDate(eventDate);
  Logger.log('INFO: Checking for results on event date, '+eventDate
    +' ('+dateYMD+') from runner index, '+startIndex);
  return OpenChromeBrowser()
    .then(async () => {   // Browser always launched beforehand...
      let runners = tv.allRunnersSheet.getRange(
        tc.runnersNameCOLUMN+tc.runnersStartROW+":"+tc.runnersSurnameCOLUMN
      ).getValues();      
      let [venuesQueue,toDoRunners] = await DecideEventorSoleImport(
        runners,eventDate,startIndex);
      CleanupImportBatch(reImportResultsFN);    // Ready to start with a clean set of triggers!
      if (venuesQueue.length > 0 && venuesQueue[0].runners.length > 1) {  
        await ImportEventsRunnersResults(   // Mode A: venue-based from club report
          runners,eventDate,venuesQueue,toDoRunners);
      } else {
        await ImportSoleRunnersResults(     // Mode B: No club report OR drop to 1:1 runner:event
          runners,eventDate,venuesQueue,toDoRunners,startIndex);
      }
      let toDoAnyRunner = tv.importTODO.getValue();   // in M1 is true if any M3:M is true
      if (!toDoAnyRunner)
        tv.importIDX.setValue(runners.length);    // confirm final index if no more runners to do
      CleanupImportBatch(reImportResultsFN);
      let activeKey = 'Active_Import_'+tv.activeSpreadsheetId;
      if (tc.libPROPS.getProperty(activeKey) === 'true') {
        tc.libPROPS.setProperty('Done_Import_'+tv.activeSpreadsheetId,
          new Date().toISOString());
        tc.libPROPS.deleteProperty(activeKey);
      }
      Logger.log('INFO: Completed number of imports ('+tv.numImports+')')
    })
    .catch(esc => {
      if (esc === 'Avoid timeout') {
        ScriptApp.newTrigger(reImportResultsFN)
          .timeBased()
          .after(2*1000) // resume in 2 seconds
          .create();
      } else {
        Logger.log('ERROR: '+esc);
      }
    })
    .finally(() => {
      let numWhoRan = tv.importCNT.getValue();
      Logger.log('INFO: Number of results imported/updated: '+tv.numImports+
        ' (out of '+numWhoRan+' who ran on '+eventDate+')');
      return CloseChromeBrowser();
    });  
}

// 1. Weekly importing phase starts, as scheduled by SetWeeklyPlanetSchedule (in CoreCode.gs)
//    Triggers a series of importing (given the 6 min. max) for all runners
function ImportSchedule() {
  PropertiesService.getScriptProperties()
    .setProperty('Active_Import_'+cv.activeSpreadsheetId,'true');
  ImportResultForEachRunner();
}

/**
 * Imports results for each runner on a specific date
 *  1. Prompts for the date
 *  2. Imports result for each runner (on that date)
 */
function ImportResultsOnEventDate() {
  const edRegexp = /^\d{1,2}\/\d{1,2}\/\d{4}$/;
  const edPlace = tc.parkrunDateFORMAT;   // dd/MM/yyyy on parkrun site
  const ui = SpreadsheetApp.getUi();
  const formTitle = 'Import Results on Event Date';
  const formDesc = 'This imports the result for any member who ran on a particular date.';
  const formAction = 'Import';
  const formHandler = 'ImportResultForEachRunner';
  const formHTML = '\n'+
    '<form id="eventForm">\n'+
    '  <div>'+formDesc+'</div><br>\n'+
    '  <label>Date of parkrun event:\t</label>\n'+
    '    <input type="text" id="eventDate" required pattern="'+
            edRegexp.source+'" placeholder="'+edPlace+'"><br><br>\n'+
    '  <input type="button" id="submitButton" value="'+formAction+'"\n'+
    '    onclick="var inp=document.getElementById(\'eventDate\');\n'+
    '      if(!inp.checkValidity()) {inp.reportValidity();inp.focus();return;}\n'+
    '      this.disabled=true; this.value=\'Processing...\';\n'+
    '      google.script.run.withSuccessHandler(function()'+
              '{ google.script.host.close(); }).'+
              formHandler+'(inp.value)">\n'+
    '  <input type="button" value="Cancel"\n'+
    '    onclick="google.script.host.close()">\n'+
    '</form>\n';
  var form = ui.showModalDialog(HtmlService.createHtmlOutput(formHTML),formTitle);
  // return eventDate;  // an array of 1 value?
  // callback with eventDate (string) from form
}

/**
 * Appends a newly onboarded member directly to Trends sheet on the fly
 *  before the next weekly PrepareAppSheets() extract for the App.
 *    @param {string} runnerNameId - Runner sheet tab name, <firstName>_<index>
 *    @param {number} resultsGid - `runnerResultsSheet.getSheetId()`.
 *    @param {number} numRuns - Initial run count percolated onto Runners
 *    @param {string} [email=""] - Optional email; blank -> "Blocked"
 */
function AppendRunnerToTrends(runnerNameId,runnerResultsGid,numRuns,email = "") {
  let trendsSheet = cv.activeSpreadsheet.getSheetByName('Trends');
  const sharedRole = !email
    ? "Blocked"
    : "Viewer"; // Or GetRole(runnerNameId) if they may already be Editor/Owner
  const nextRow = Math.max(3, trendsSheet.getLastRow() + 1);
  trendsSheet.getRange(nextRow, 1, 1, 6)
    .setValues([[runnerId,"=B$1",runnerResultsGid,numRuns,1, sharedRole]]);
}

function AppendAllResults(
  runnerNameId,
  linksCount,allFormulae,
  valuesCount,allValues)
{
  var resultsSheet = tv.activeSpreadsheet.getSheetByName(runnerNameId);
  let numResults = allFormulae.length;    // = allValues.length
  resultsSheet.getRange(tc.resultsStartROW,1,numResults,linksCount)
    .setFormulas(allFormulae);
  resultsSheet.getRange(tc.resultsStartROW,linksCount+1,numResults,valuesCount)
    .setValues(allValues);
  resultsSheet.getRange(tc.resultsStartROW+1,tc.PBtickBoxCOL,numResults-1,1)   // column beyond paste
    .clear({contentsOnly: true})  // complement to MAP prevents FALSE 
    .insertCheckboxes();          // c/fwd tickbox restored
}

function PasteAllResultsForRunner(
  runnerNameId = 'Sarah_17',
  allResults)
{
  let linksCount = 3;
  let valuesCount = 4;
  let allFormulae = [];
  let allValues = [];
  // Paste in reverse order from parkrun site => earliest result first
  allResults.reverse().forEach(thisResult => {
    thisResult = thisResult.map(CleanValue);        // extracts hyperLinks...
    thisResult[tc.dateINDEX] = FormatDate(thisResult[tc.dateINDEX]);
    let [rowFormulae,rowValues] =
      PrepareResultRow(thisResult);   // ...applies hyperLinks
    linksCount = rowFormulae.length;   // constant = # of formulae
    valuesCount = rowValues.length;   // constant = # of non-formulae (4)
    allFormulae.push(rowFormulae);
    allValues.push(rowValues);
  });
  AppendAllResults(runnerNameId,linksCount,allFormulae,valuesCount,allValues);
}

/**
 * Imports all results for a given parkrunner ID, pasting them into the sheet.
 * Note: Does NOT append positions (done later in Step 4 catch-up).
 *    @param {string} parkrunnerId - The ID of the parkrunner
 *  @returns {Promise} Resolves when all results are pasted
 * Assumes browser already opened
 */
async function ImportAllResultsForRunner(
  parkrunnerId = '11306668',
  runnerNameId = 'Jonah_17',
  thisPage = undefined    // expected known when 'ALL' (since required to get name)
) {
  if (tc.debug) Logger.log('Import All from parkrunner, '+parkrunnerId+' to results sheet, '+runnerNameId);
  return CopyResultForRunner(parkrunnerId,runnerNameId,'ALL',thisPage)
    .then(allResults => {
      if (allResults) {
        PasteAllResultsForRunner(runnerNameId,allResults);
      }
      return true;
    })
    .catch(err => 
      Logger.log('ERROR: Importing all results\n'+err))
}

/**
 * Creates a new results sheet for a runner if one doesn't exist.
 *    @param {Array of strings} runnerNames - Two-part name of the runner
 *    @param {String} gender, Male / Female
 *    @param {String} email address
 *    @param {String} DoB
 *    @param {number} parkrunnerId - The Park Runner ID
 * @return {String} the name of the new results sheetm based on first name and row number
 */
function CreateRunnerResultsSheet(
  runnerNames,gender, // otherwise null gender if runnerIndex row exists with these details
  email,dob,
  parkrunnerId,
  runnerIndex = undefined   // add  to bottom (index) in Runners sheet unless updating 
)
{
  if (gender) {    // for new members except the first runner entry 
    tv.allRunnersSheet.appendRow(
      [...runnerNames,        // A..B
      gender,email,dob,       // C..E
      undefined,undefined,undefined,undefined,  // F..I since derived categories
      parkrunnerId,null,null] // J..L parkrun + derived tick boxes: has results. has positions
    );
    let runnerValues = tv.allRunnersSheet
      .getRange(tv.allRunnersSheet.getLastRow(),1,1,6)
      .getValues();
    if (tc.debug) Logger.log ('3d. Runner values: '+runnerValues);
    runnerIndex = tv.allRunnersSheet.getLastRow()-tc.runnersStartROW;
  } else {
    // Assume details already on Runners Sheet for first runner
  }
  // Create runner's results sheet if it doesn't exist
  let [runnerName,runnerSurname] = runnerNames;
  let runnerNameId = runnerName+'_'+runnerIndex;
  let templateResultsName = tv.allRunnersSheet
    .getRange(tc.templateNameCELL)
    .getValue();
  let templateResults = tv.activeSpreadsheet.getSheetByName(templateResultsName);
  let newResultsSheet = templateResults
    .copyTo(tv.activeSpreadsheet)
    .setName(runnerNameId);
  // ensure the content of the new sheet is unique
    let runnerFullName = runnerNames.join(" ");
    const allRunnersGID = tv.allRunnersSheet.getSheetId();
    newResultsSheet.getRange(tc.runnerNameCELL)
      .setFormula('=HYPERLINK("#gid='+allRunnersGID+'","'+runnerFullName+'")');
  // return to Runners sheet and add the link back and the fast results link
    let newResultsGid = newResultsSheet.getSheetId();
    let parkrunnerResultsUrl = parkrunnerURL+parkrunnerId+allForONE;
    rangeRow = tv.allRunnersSheet.getLastRow();
    tv.allRunnersSheet.getRange(rangeRow,1)     // Col. A
      .setFormula('=HYPERLINK("#gid='+newResultsGid+'","'
        +runnerName+'")');
    tv.allRunnersSheet.getRange(rangeRow,tc.parkrunnerIdCOL)     // Col. J    
      .setFormula('=HYPERLINK("'+parkrunnerResultsUrl+'",'
        +parkrunnerId+')');
    if (runnerIndex != 0) {
      let numCols = tv.allRunnersSheet.getLastColumn();
      tv.allRunnersSheet.getRange(rangeRow-1,1,1,numCols)
        .copyFormatToRange(tv.allRunnersSheet,1,numCols,rangeRow,rangeRow);
    }
  return runnerNameId;    // name of the newly created sheet
}

/*
/  Hierarchy for two use-cases prompting for a runner:
/
/   1.  AddNewMember (as a member of your family/club)
/         PromptForRunner(addCASE)-> to get parkrun id, Dob,..
/         :
/       DoAddNewMember
/         OpenChromeBrowser->
/           PauseCalcsOnCapture (if a large club)
/         >GetRunnerResults (to get Name from the Results Page)
/           AccessPage (c/fwd...)
/         GetRunnerDetails (incl. age category)
/         CreateRunnerResultsSheet (in current spreadsheet)
/         ImportAllResultsForRunner (...b/fwd page)
/           CopyResultForRunner (ALL results from page)
/           PasteAllResultsForRunner (chronologically in cs)
/             CleanValue
/             FormatDate
/             PrepareResultRow
/             AppendAllResults
//        If DoB unknown
/           HoldAgeCategoryInAbsenceofDoB (in G1)
//        else
/           LockCallerForwardsTo-> (triggers)
//            Trigger task, BatchPositionsForRunner...
/         CloseChromeBrowser
/           ResumeCalcsOnCapture (if a large club)
/
/
/   2.  SpawnNewGroup (to be owned by first member)
/         PromptForRunner(spawnCASE)-> to get Group id/name parkrun id, Dob,..
/         :
/       DoSpawnNewGroup
/         OpenChromeBrowser->
/           PauseCalcsOnCapture (if a large club)
/         >GetRunnerResults (to get Name from the Results Page)
/           AccessPage (c/fwd...)
/         GetRunnerDetails (incl. age category)
/         >InstantiateGroupSpreadSheet (new spreadsheet, fs)
/           CreateNewSpreadsheet
/         >AddFirstMember (as a member of new family/club)
/         CreateRunnerResultsSheet (in fs, with Name & index 0)
/         ImportAllResultsForRunner (in fs, ...b/fwd page)
/           CopyResultForRunner (ALL results from page)
/           PasteAllResultsForRunner (chronologically in fs)
/             CleanValue
/             FormatDate
/             PrepareResultRow
/             AppendAllResults
//        If DoB unknown
/           HoldAgeCategoryInAbsenceofDoB (in G1)
//        else
/           LockCallerForwardsTo-> (triggers)
//            Trigger task, BatchPositionsForRunner...
/         CloseChromeBrowser
/           ResumeCalcsOnCapture (if a large club)
/
/   3.  DeleteExistingMember (as a member of your family/club)
/         PromptForRunner(deleteCASE)-> to get parkrun id, Dob,..
/         :
/       DoDeleteExistingMember
/         FindRunnerIndex (matching parkrunner Id)
/         If runner found in Runners table matching DoB on the form...
/           ...delete runner's results page
/           ...delete runner's (indexed) row in Runners table
/           ...rename runner's (indexed) sheets below that deleted
/
*/

function GetRunnerDetails(thisPage) {
  if (!thisPage)
    throw new Error('ERROR: Delayed or unable to access Runner results');
  const nameREGEXP = /<h2>(.*?)<\/h2>/;
  let runnerFullName = (thisPage.match(nameREGEXP) || [])[1]
    .replace(/<span.*?<\/span>/,'')
    .replace(/&nbsp;/g,'')
    .trim();
  if (tc.debug) Logger.log ('3b. Name: '+runnerFullName);
  let runnerNames = runnerFullName.split(' ');
  if (runnerNames.length > 2) {   // Keep any middle name with surname 
    runnerNames = [runnerNames[0],runnerNames.slice(1).join(' ')];
  }
  const paraREGEXP = /<p>(.*?)<\/p>/s;
  let paraContent = (thisPage.match(paraREGEXP) || [])[1];
  let category = paraContent.trim().split(' ').pop();
  var gender = category
    ? ( category.includes('M') ? 'Male'
      : category.includes('W') ? 'Female'
      : 'Male')   // earliest parkrunners (<7777) may not have had a known age category!!
    : null;

  return [runnerNames,gender,category]; 
}

const addCASE = {
  title: 'Add New Member',
  desc:  'This adds a new member parkrunner into the current Spreadsheet after capturing their results. '
        +'Detailed positions are also added (in the background) provided their DoB is entered. '
        +'Therefore, for a fast-ramp-up of members, omit the DoB initially here, and then do "Catch up all positions" '
        +'after updating each of the DoBs on the main Runners sheet.',
  action: 'Add',
  handler: 'DoAddNewMember'
};

function PromptForRunner(
  thisCase = addCASE)
{
  const ui = SpreadsheetApp.getUi();
  const dobRegex = /^(0?[1-9]|[12][0-9]|3[01])-[A-Za-z]{3}-(19|20)?\d{2}$/;
  const dobPlace = 'dd-MMM-yyyy';
  const formDefaultDate = String(tc.defaultDATE);
  var formHTML = '\n'+
    '<form onsubmit="if(!document.getElementById(\'dob\').checkValidity()) {'+
    '    document.getElementById(\'dob\').focus();return false;}">\n'+
    '  <div>'+thisCase.desc+'</div><br>\n';
  if (thisCase == spawnCASE) formHTML +=
    '  <label>Group (parkrun id if it exists, or name):\t</label>\n'+
    '    <input type="text" id="groupId"><br><br>\n';
  formHTML +=
    '  <label>parkrun Id (member\'s numeric barcode):\t</label>\n'+
    '    <input type="number" id="parkrunnerId"><br><br>\n'+
    '  <label>Date of birth (for verifying age-grade):\t</label>\n'+
    '    <input type="text" id="dob" pattern="'+ dobRegex.source+'" placeholder="'+dobPlace+'"><br><br>\n';
  if (thisCase != deleteCASE) formHTML += 
    '  <label>Email (optional, for delegating access):\t</label>\n'+
    '    <input type="text" id="email"><br><br>\n';
  formHTML +=
    '  <input type="submit" id="submitButton" value="'+thisCase.action+'"\n'+
    '    onclick="document.getElementById(\'submitButton\').disabled=true;\n'+
    '      document.getElementById(\'submitButton\').value=\'Processing...\';\n'+
    '    google.script.run.withSuccessHandler(function() { google.script.host.close(); }).'+
    thisCase.handler+'([document.getElementById(\'parkrunnerId\').value,\n'+
    '      document.getElementById(\'dob\').value || \'' + formDefaultDate + '\'';
  if (thisCase != deleteCASE) formHTML +=
    ',\n      document.getElementById(\'email\').value';
  if (thisCase == spawnCASE) formHTML +=
    ',\n      document.getElementById(\'groupId\').value';
  formHTML +=
    ']);">\n         <input type="button" value="Cancel"\n'+
    '    onclick="google.script.host.close();">\n'+
    '  </form>\n';
  var form = ui.showModalDialog(HtmlService.createHtmlOutput(formHTML),thisCase.title);
  // return [parkrunnerId,dob,email,groupId];
}

/**
 * Find matching runner index in Runners sheet range
 *    @param {Range} runnersRange - 
 *    @param {number} thisParkrunnerId - parkrunner barcode (numeric!)
 *    @param {Date} thisDob (string) - form format, d-MMM-yy or dd-MMM-yyyy
 *  @returns {number} index - unique index (0+) in Runners sheet (-1 if rare no match)
 */
function FindRunnerIndex(runnersRange,thisParkrunnerId,thisDob) {
  let numRrunners = runnersRange.getNumRows();
  let timestamp = new Date(thisDob); timestamp = timestamp.getTime();   // safe, as separate steps
  if (isNaN(thisParkrunnerId)) 
    Logger.log('ERROR: Numeric barcode expected for parkrunner ['+
      typeof thisParkrunnerId+' to ensure matching');
  else for (let index=0; index<numRrunners; index++) {
    let parkrunnerId = runnersRange.offset(index,tc.parkrunnerIdINDEX).getValue();
    let dob = runnersRange.offset(index,tc.dobINDEX)
      .getValue().getTime();    // timstamp
    if (parkrunnerId === thisParkrunnerId)
      if (dob === timestamp)
        return index;
      else
        Logger.log('WARNING: Matched runner ['+parkrunnerId+
          '] expects matching DoB? [not '+thisDob+']');
  }
  return -1;  // no match
}

const deleteCASE = {
  title: 'Delete Existing Member',
  desc:  'This deletes an existing member parkrunner from the current Spreadsheet with related impact. '
        +'The runner row is removed from the Runners sheet with their sheet for their results (based '
        +'on row index), where indices and result sheet names of runners below are affected.',
  action: 'Delete',
  handler: 'DoDeleteExistingMember'
};

/**
 * Deletes an existing runner from the current sheet after prompting for details:
 *  1. Prompts for a new parkrunner id, & dob
 *  2. Verifies runner matches row (with runner index)
 *  3. Removes the results sheet (by runner index)for the existing runner
 *  4. Removes runner's row from the 'Runners' sheet (impacting indices of others below)
 *  5. Renames the results sheets of runners with higher indices.
 */
function DeleteExistingMember() {
  PromptForRunner(deleteCASE);    // default addCASE
  // callback to DoDeleteExistingMember with [parkrunnerId,dob] from form
}

function DoDeleteExistingMember(
  form = ['7777',tc.defaultDATE]) // test case deletes same member as default in DoAddNewMember 
{
  let [parkrunnerId,dob] = form;
  parkrunnerId = +parkrunnerId; // number expected for matching
  let runnersRange = tv.allRunnersSheet.getRange(
    tc.runnersNameCOLUMN+tc.runnersStartROW+":"+tc.parkrunnerIdCOLUMN
  );
  // Verify runner matches row (with runner index)
  let runnerIndex = FindRunnerIndex(runnersRange,parkrunnerId,dob);
  if (runnerIndex < 0)
    Logger.log('ERROR: Unable to find matching runner, '+parkrunnerId+
    '\n - with matching DoB, '+new Date(dob).toDateString());
  else {
    let forename = runnersRange.offset(runnerIndex,0).getValue();
    let runnerNameId = forename+'_'+runnerIndex;
    if (tc.debug)
      Logger.log('Deleting runner\'s result sheet, '+runnerNameId+
        ' (for parkrunner, '+parkrunnerId+')');
    let resultsSheet = tv.activeSpreadsheet.getSheetByName(runnerNameId);
    if (resultsSheet)
      tv.activeSpreadsheet.deleteSheet(resultsSheet);    // delete runner's results sheet
    tv.allRunnersSheet.deleteRow(tc.runnersStartROW+runnerIndex);   // 1 less row impacts others...
    let numRunnersImpacted = tv.allRunnersSheet.getLastRow()+1      // e.g. 3 = (60+1)...
      -(tc.runnersStartROW+runnerIndex);                           // ...-(3+55)
    Logger.log('Removed runner, '+parkrunnerId+
      ' entry with result sheet, '+runnerNameId+
      ' where '+numRunnersImpacted+' runner\'s Ids are impacted'); 
    let impactRange = runnersRange.offset(runnerIndex,0,numRunnersImpacted,1);
    for (let index=0; index<numRunnersImpacted; index++) {
      forename = impactRange.offset(index,0).getValue();
      let oldSheetName = forename+'_'+(runnerIndex+index+1);    // e.g. _56.._58
      let newSheetName = forename+'_'+(runnerIndex+index);      //  =>  _55.._57
      tv.activeSpreadsheet.getSheetByName(oldSheetName).setName(newSheetName);
      Logger.log('Runner\'s results sheet, '+oldSheetName+
        ' renamed as '+newSheetName);
    }
  }
}

function HoldAgeCategoryInAbsenceofDoB(runnerNameId,ageCategory) {
  let resultsSheet = tv.activeSpreadsheet
    .getSheetByName(runnerNameId);
  if (resultsSheet && ageCategory)
    resultsSheet.getRange(tc.resultsTempAgeCatCELL)
      .setValue(ageCategory);
}

function CheckConsecFails(runnerNameId) {
  let resultsSheet = tv.activeSpreadsheet
    .getSheetByName(runnerNameId);
  if (resultsSheet) {
    let cellRange = resultsSheet
      .getRange(tc.resultsConsecFailsCELL);
    let consecFails = cellRange.getValue() || 0; 
    if (consecFails >= 1) 
      return true;
    else {
      cellRange.setValue(1);
      return false;
    }
  }
}

function ResetConsecFails(runnerNameId) {
  let resultsSheet = tv.activeSpreadsheet
    .getSheetByName(runnerNameId);
  if (resultsSheet) resultsSheet
    .getRange(tc.resultsConsecFailsCELL)
    .setValue(0);
}

function GetFirstResultDate(runnerNameId) {
  let resultsSheet = tv.activeSpreadsheet
    .getSheetByName(runnerNameId);
  return resultsSheet
    ? resultsSheet.getRange(
        tc.resultsDateCOLUMN + tc.resultsStartROW
      ).getDisplayValue()
    : null;
}

/**
 * Adds a new Runner to the existing family after prompting for details:
 *  1. Prompts for a new parkrunner id, etc.
 *  2. Opens the browser session
 *  3. Gets the Runners Results Page
 *  4. Creates a new Results Sheet for the new Runner (in same file)
 *  5. Imports all the results for the new Runner (without Positions)
 *  6. Triggers the Batch process to append positions
 */
function AddNewMember() {
  PromptForRunner();    // default addCASE
  // callback to DoAddNewMember with [parkrunnerId,dob,email] from form
}

async function DoAddNewMember(
  form = ['7777',tc.defaultDATE,''])  // where no known DoB, skips adding positions 
{
  let [parkrunnerId,dob,email] = form;
  parkrunnerId = +parkrunnerId;
  if (tc.debug) Logger.log('1. Prompt: '+form);
  return OpenChromeBrowser()
    .then(() => {   // allow time to open browser on server
      if (tc.debug) Logger.log('2. Open: '+parkrunnerId);
      return GetRunnerResultsPage(parkrunnerId)
        .then(resultsPage => {   // after load page in browser
          if (tc.debug) Logger.log('3a. Runner: '+parkrunnerId);
          let [runnerNames,gender,ageCategory] = GetRunnerDetails(resultsPage);
          if (tc.debug)
            Logger.log('3c. Details: '+runnerNames+' '+gender+' (email: '+email+') '+dob);
          let runnerNameId = CreateRunnerResultsSheet(
            runnerNames,gender,  // to go into cols A & B, C
            email,dob,           // into cols.D & E (hidden for security, as also F..H)
            parkrunnerId);       // into col J (after derived age-category in col. I)
          if (tc.debug) Logger.log('4. Create sheet: '+runnerNameId);
          return ImportAllResultsForRunner(parkrunnerId,runnerNameId,resultsPage)
            .then(() => {
              let [runnerName,runnerIndex] = runnerNameId.split('_');
              if (dob == tc.defaultDATE)   // if dob missing, support EstimateDoBs later
                HoldAgeCategoryInAbsenceofDoB(runnerNameId,ageCategory);
              else {
                Logger.log('Adding new member with their positions in background: '+
                  runnerName+'\t['+runnerIndex+']');
                LockCallerForwardsTo(threadBatchFN,'added',runnerNameId);
              }
            });
        })
    })
    .catch(err => {
      Logger.log('ERROR: Add New Member, '+parkrunnerId+'\n'+err);
    })
    .finally(() => {
      return CloseChromeBrowser(); // NOT yet until forked process is done!
    });
}

/**
 * Adds the first Runner to the new club or family Group with basic details
 *  1. Creates new Results Sheet for first runner 
 *  2. Imports all the results for the new Runner (without Positions)
 *  3. Triggers the Batch process to append positions
 */
function AddFirstMember(
  parkrunnerId,runnerNames,dob,ageCategory,resultsPage)
{   // assumes famSpreadsheetId now set and active Spreadsheet switched
  if (tc.debug) Logger.log('New spreadsheet Id: '+tv.activeSpreadsheetId);
  if (tc.debug) Logger.log('First parkrunner: '+parkrunnerId);
  const firstINDEX = 0;
  let runnerNameId = CreateRunnerResultsSheet(
    runnerNames,undefined,  // gender, means already processed (same row)
    undefined,dob,          // assumes default DoB if not specified
    parkrunnerId,           // MUST not overwrite MAP formulae
    firstINDEX);    // update first row in new (active) Runners sheet
  return ImportAllResultsForRunner(parkrunnerId,runnerNameId,resultsPage)
    .then(() => {
      let [runnerName,runnerIndex] = runnerNameId.split('_');
      if (dob == tc.defaultDATE) // if dob missing, support EstimateDoBs later
        HoldAgeCategoryInAbsenceofDoB(runnerNameId,ageCategory);
      else {
        Logger.log('Forking new: '+runnerName+'\t['+runnerIndex+']');
        LockCallerForwardsTo(threadBatchFN,'forked',runnerNameId);
      }
    })
    .catch(err => {
      Logger.log('ERROR: Add First Member, '+parkrunnerId+'\n'+err);
    });
}

function GetTemplateSpreadsheet(
  templateFolder = tc.templateFOLDER,
  templateName = tc.templateFILENAME)
{
  let targetFolder = DriveApp.getFoldersByName(templateFolder).next();
  if (!targetFolder) {
    targetFolder = DriveApp.createFolder(templateFolder);
  }
  const files = DriveApp.getFilesByName(templateName);
  if (files.hasNext()) {
    return [targetFolder,files.next().getId()];
  } else {
    throw new Error('Template not found: '+templateName+' in '+templateFolder);
  }
}

async function RenameGroupSpreadsheet(groupName,parkrunGroupId) {
  try {   // 
    // let summaryGroupInfo = await
    //   AccessPage(tc.summaryGroupURL+parkrunGroupId);  // requires login?
    // let match = summaryGroupInfo.match(/<h1>(.*?)<\/h1>/i);
    let consolidatedReport = await
      AccessPage(tc.consolidatedReportURL+parkrunGroupId);  // fully open
    let match = consolidatedReport.match(/members of\s*<a[^>]*>(.*?)<\/a>/i);
    let rawTitle = match ? match[1].trim() : "";
    if (rawTitle) {
      let cleanName = rawTitle.replace(/\bRunners?\b$/i, '').trim();
      groupName = cleanName+' '+tc.clubTYPE;
      let hyperlink = tc.summaryPrefixURL + '"&D$1&"/groups/';  // defer J1 due to parsing!
      let groupFormula = '=HYPERLINK("'+hyperlink+'"&J$1,"'+groupName+'")';
      tv.allRunnersSheet.getRange(tc.titleNameCELL) // title in A1
        .setFormula(groupFormula); // template-based hyperlink in J1
      DriveApp.getFileById(tv.activeSpreadsheetId)
        .setName(groupName);    // match filename likewise
      if (tc.debug)
        Logger.log('Renamed Group SS with title: ../'+groupName);
    } else {
      if (tc.debug)
        Logger.log("WARNING: No ref. to Group name; retaining original Group name");
    }
  } catch(e) {
    if (tc.debug)
      Logger.log("ERROR: Scrape failed; retaining original Group name: " + e);
  }
  return groupName;
}

async function InstantiateGroupSpreadSheet(
  groupId = "2061",       // for J1 only if parkrun No. (above parkrunner Ids)
  // groupId = "",       // for J1 only if parkrun No. (above parkrunner Ids)
  parkrunnerId = 755577,  // for col J (after derived age-category in col. I)
  runnerNames = ['Peter','WALLIS'],  // into cols A & B of 1st Runners row of new Group Spreadsheet
  gender = 'Male',    // for col C
  email = 'wallis21@wallis21.fsnet.co.uk',         // for Col D
  dob = undefined)    // for Col E (hidden for security, as also F..H)
{
  var groupName;
  let parkrunGroupId = Number(groupId); // else isNaN(groupId)
  if (parkrunGroupId) {   // reference the <Group name> later
    groupName = "Group " +groupId+' '+tc.clubTYPE;  // temporary name
    if (tc.debug) Logger.log('Interim Club Group sheet: '+groupName);
  } else if (groupId && groupId.trim() !== "") {  // custom name
    groupName = groupId+' '+tc.clubTYPE;
    if (tc.debug) Logger.log('Club Group sheet: '+groupName);
  } else {  // default to Family surname
    let familyName = runnerNames[1];
    groupName = familyName+' '+tc.familyTYPE;
    if (tc.debug) Logger.log('Family Group sheet: '+groupName);
  }
  let [libraryFolder,templateSSId] = GetTemplateSpreadsheet(
    tc.templateFOLDER,tc.templateFILENAME);
  if (tc.debug) Logger.log('Template Id: '+templateSSId);
  let templateFile = DriveApp.getFileById(templateSSId);
  if (tc.debug)
    Logger.log('Template File: '+tc.templateFOLDER+'/'+templateFile);
  let activeFile = DriveApp.getFileById(tv.activeSpreadsheet.getId());
  let currentFolder = activeFile.getParents().next();
  let groupSpreadsheet = templateFile.makeCopy(groupName,currentFolder);
  groupSpreadsheetId = groupSpreadsheet.getId();
  if (tc.debug) Logger.log('Group spreadsheet Id: '+groupSpreadsheetId);
  groupSpreadsheet = SpreadsheetApp.openById(groupSpreadsheetId); // real object
  // Switch context completely hereafter (assumes no parallel activity!)...
  // ...with the exception, scripts remain from the originator for now
  SpreadsheetApp.setActiveSpreadsheet(groupSpreadsheet);   // flushes content?
  tv.activeSpreadsheet = groupSpreadsheet;
  tv.activeSpreadsheetId = groupSpreadsheetId;
  tv.allRunnersSheet = tv.activeSpreadsheet
    .getSheetByName(tc.runnersSheetNAME) // ...for 1st runner
  tv.allRunnersSheet.getRange(tc.groupNameCELL)
    .setValue(groupName);   // file name in A1; assume formula undisturbed?
  tv.allRunnersSheet.getRange(tc.runnersStartROW,1,1,5) // runner in cols A..E
    .setValues([[...runnerNames,gender,email,dob]]);  //  MAP formulae undisturbed
  tv.allRunnersSheet.getRange(tc.runnersStartROW,tc.parkrunnerIdCOL)
    .setValue(parkrunnerId);
  if (parkrunGroupId) {
    let hyperlink = tc.summaryPrefixURL+'"&D$1&"/groups/'+
      parkrunGroupId;   // instead of softlink
    let groupFormula = '=HYPERLINK("'+hyperlink+'",'+parkrunGroupId+')';
    tv.importCLUB.setFormula(groupFormula);  // in J1
    groupName = await RenameGroupSpreadsheet(groupName,parkrunGroupId);  // scrape into A1
  }
  return groupName; // + tv.activeSpreadsheet & Id, &  tv.allRunnersSheet
}

const spawnCASE = {
  title: 'Spawn New Club / Family Group',
  desc: 'This spawns a new club or family Spreadsheet that captures all results for its first member. '+
    ' For the Group, provide an official parkrun Group No.(best for efficiency), a custom Club Name, '+
    'or leave blank for a family.',
  action: 'Spawn',
  handler: 'DoSpawnNewGroup'
};

/**
 * Spawns a new club or family group after prompting for details of the first runner
 *  1. Prompts for a new parkrunner id, etc.
 *  2. Opens the browser session
 *  3. Gets the Runner's Details on their Results Page
 *  4. Instantiates a new Group SpreadSheet for Club/Family)
 *  4a.  Adds the first Row on empty Runners Sheet
 *  4b.  Establish the new spreadshhet as active henceforth
 *  5. Add First Member in new Spreadsheet (with results)
 */
function SpawnNewGroup() {
  PromptForRunner(spawnCASE); 
  // callback to DoSpawnNewGroup with [parkrunnerId,dob,email] from form
}

function DoSpawnNewGroup(
  form = ['7777',tc.defaultDATE,undefined,""]
) {
  let [parkrunnerId,dob,email,groupId] = form;
  parkrunnerId = +parkrunnerId;
  if (tc.debug) Logger.log('1. Prompt: '+form);
  return OpenChromeBrowser()
    .then(() => {   // allow time to open browser on server
      if (tc.debug) Logger.log('2. Open: '+parkrunnerId);
      return GetRunnerResultsPage(parkrunnerId);  // from parkrun site
    })
    .then(resultsPage => {   // after load page in browser
      if (tc.debug) Logger.log('3a. Runner: '+parkrunnerId);
      let [runnerNames,gender,ageCategory] = GetRunnerDetails(resultsPage);
      if (tc.debug)
        Logger.log('3c. Details: '+runnerNames+' '+gender+' (email: '+email+') '+dob);
      return InstantiateGroupSpreadSheet(
        groupId,            // into J1 if numeric, or A1 if name
        parkrunnerId,       // into col J (after derived age-category in col. I)
        runnerNames,gender, // into cols A & B, C of 1st row of Runners instance
        email,dob           // into cols D & E + F..H (hidden for security)  
        )            
        .then(groupNameFile => [groupNameFile,runnerNames,ageCategory,resultsPage])
    })
    .then(([groupNameFile,runnerNames,ageCategory,resultsPage]) => {
      if (tc.debug) Logger.log('Group Spreadsheet name: '+groupNameFile);
      let [groupName,clubType] = groupNameFile.split(' ');
      if (tc.debug) {
        Logger.log('4. Instantiate 1st runner in: '+groupName+' ['+clubType+']');
      }
      AddFirstMember(parkrunnerId,runnerNames,dob,ageCategory,resultsPage);
    })
    .catch(err => {
      Logger.log('ERROR: Spawn New Family for parkrunner, '+parkrunnerId+'\n'+err);
    })
    .finally(() => {
      return CloseChromeBrowser();
    });
}

/**
 * Recalibrates the runner's DoB by translating the event date directly into a birth date
 * based on the age category active on that first failed date (independent of current DoB).
 * If the latest result has succeeded, although no change of Age Category, then ignore!
 *  @param {string} runnerNameId - e.g. Alan_13
 * @returns {string} revised DoB, used as is on SS
 */
function RecalibrateDoB(runnerNameId,currentResultRange) {
  let resultsSheet = tv.activeSpreadsheet.getSheetByName(runnerNameId);
  failedCatch.sort((a, b) => a.getRow() - b.getRow());  // Promises returned out of sequence!?
  let firstFailRange = failedCatch[0];
  let lastFailRange = failedCatch[failedCatch.length-1];
  let firstFailRow = firstFailRange.getRow();
  let lastFailRow = lastFailRange.getRow();
  let failedAgeCategory = resultsSheet
    .getRange(tc.resultsAgeCatCOLUMN + firstFailRow)
    .getValue();
  // TODO: What is prev?  Perhaps intervening not in batch that have positions already!!
  let prevSuccessRow = firstFailRow-1;
  let prevSuccessRange = firstFailRange.offset(-1,0);
  prevSuccessRow = prevSuccessRange.getRow();   //  = firstFailRow-1;
  let prevAgeCategory = resultsSheet
    .getRange(tc.resultsAgeCatCOLUMN + prevSuccessRow)
    .getValue();
  let currentRow = currentResultRange.getRow();   // = 
  let currentAgeCategory = resultsSheet
    .getRange(tc.resultsAgeCatCOLUMN + currentRow)
    .getValue();
  if (currentRow > lastFailRow    //  unless succeeded subsequently
    && failedAgeCategory == prevAgeCategory // and if no evidence of any Age Category
    && prevAgeCategory == currentAgeCategory // ....change throughout                   
  ) { 
    // ignore recalibrating DoB
    Logger.log('CAUTION: Ignoring recalibrating DoB because now succeeding on '
      +' result row, '+currentRow+' and no evidence of change of age category, '
      + failedAgeCategory);
    return null;
  } else {
    var adjustedDoB;
    var explain;
    if (prevAgeCategory == failedAgeCategory) {   
      // Case 1: No boundary change in results batch...
      // Runner hit the older Age Cat prematurely. Anchoring to FIRST fail covers all result positions.
      let ageNums = failedAgeCategory.match(/\d+/g).map(Number);
      let milestoneAgeYear = ageNums[1]
        ? ageNums[1] + 1
        : ageNums[0] + 1; // e.g. 
      let firstFailDateValue = resultsSheet
        .getRange(tc.resultsDateCOLUMN + firstFailRow)
        .getValue(); 
      let firstFailDate = new Date(firstFailDateValue);
      adjustedDoB = new Date(firstFailDate);
      adjustedDoB.setTime(adjustedDoB.getTime()
        - (3 * tc.oneDAY)); // 3 days BEFORE first fail
      adjustedDoB.setFullYear(adjustedDoB.getFullYear()-milestoneAgeYear); 
      explain = ' since  3 days prior to first failed match (from a batch) on '
        +firstFailDate.toDateString();
    } else {                                        
      // Case 2: Boundary arose in results batch, but that was premature...
      // Runner remains in the younger Age Cat. Anchoring to LAST fail capture elapsed result positions.
      let lastFailDateValue = resultsSheet
        .getRange(tc.resultsDateCOLUMN + lastFailRow)
        .getValue();
      let lastFailDate = new Date(lastFailDateValue);
      adjustedDoB = new Date(lastFailDate);
      let milestoneAgeYear = Number(failedAgeCategory.match(/\d+/)[0]);
      adjustedDoB.setFullYear(adjustedDoB.getFullYear() - milestoneAgeYear); 
      adjustedDoB.setTime(adjustedDoB.getTime()
        + (3 * tc.oneDAY)); // 3 days AFTER last fail
      explain = ' since 3 days after the last failed match (from a batch) on '
        +lastFailDate.toDateString();
    }
    let revisedDoB = adjustedDoB.toDateString();  // for trace readability and for SS update
    Logger.log('CAUTION: Setting DoB as '+revisedDoB
      +explain+', but this may need reverted!');
    return revisedDoB;
  }
}

// WARNING: An equivalent function (different globals) exists in CoreCode.gs (for EstimateDoBs)
function SetRunnerDoB(runnerNameId,revisedDoB) {
  let [runnerName,runnerIndex] = runnerNameId.split('_');
  runnerIndex = +runnerIndex;   // ensure row number, 3+10=13 (not concatenated as 310) 
  tv.allRunnersSheet
    .getRange(
      tc.runnersDoBCOLUMN+(tc.resultsStartROW+runnerIndex)
    )
    .setValue(revisedDoB);
}

function GetRunnerDoB(runnerNameId) {
  let [runnerName,runnerIndex] = runnerNameId.split('_');
  runnerIndex = +runnerIndex;   // ensure row number, 3+10=13 (not concatenated as 310) 
  let formerDoB = tv.allRunnersSheet
    .getRange(
      tc.runnersDoBCOLUMN+(tc.resultsStartROW+runnerIndex)
    )
    .getDisplayValue();
  let fixedDoB = tv.allRunnersSheet
    .getRange(
      tc.runnersFreezeDoBCOLUMN+(tc.resultsStartROW+runnerIndex)
    )
    .getDisplayValue();
  return [formerDoB,fixedDoB];
}

/**
 *  Returns the first result range with matching positions (typically unknown gender position)
 *    @param {Sheet} resultsSheet - A runner's sheet containing the results (+ header & title)
 *    @param {number} positionCol - The column index (1-based) containing position values
 *    @param {string} positionValue - typically empty cell (value unknown)
 *  @returns {Range} - first results row range that matches (or null if no match)
 */
function FirstMatchRange(resultsSheet,positionCol,positionValue) { 
  let resultsRange = resultsSheet.getDataRange()    // focus on the results table 
    .offset(tc.resultsStartROW-1,0,  // start row 3 = offset 2 (for title and header)
      resultsSheet.getLastRow()-(tc.resultsStartROW-1));   // e.g. 10 rows: 10-(3-1) = 8 results
  var positionValues = resultsRange.offset(0,positionCol-1,resultsRange.getNumRows(),1).getValues();
  var matchIndex = positionValues
    .findIndex(([indexValue]) => indexValue === positionValue);  // e.g. ""
  return (matchIndex !== -1) ? resultsRange.offset(matchIndex,0,1,resultsRange.getNumColumns()) : null;
}

/**
 *  Syncs extra positions for each result for the specified runner.
 *    @param {string} runnerName - typically from the Recurse..., function call
 *  @returns whether more batches to do (aside from the promise itself)
 */
async function SyncPositionsPerRunner(
  runnerNameId = 'Alan_2')    // default unit test (assumes precedent 
{
  let resultsSheet = tv.activeSpreadsheet.getSheetByName(runnerNameId);
  if (!resultsSheet) {
    Logger.log('ERROR: Unable to find results sheet, '+runnerNameId
      +' in current spreadsheet ('+tv.activeSpreadsheet+')');
    return false;
  }
  let runnerFullName = resultsSheet
    .getRange(tc.runnerNameCELL)
    .getValue();
  var resultRange = FirstMatchRange(resultsSheet,tc.genderPosnCOL,"");  // 1st with unknown Gender posn
  if (resultRange) {   //skip this runner if all positions known
    // WARNING: Limit batch of results to catch up (recursively) because 6 mins max per App script!
    let lastResultRow = resultsSheet.getLastRow();
    failedCatch = [];   // clear failed status for this new batch 
    let batchMore = tv.batchSIZE;
    let updatesApplied = 0;
    while (batchMore) {
      let genderPositionKnown = resultRange.getCell(1,tc.genderPosnCOL).getValue();
      if (!genderPositionKnown) {
        let success = await AppendPositionsForResult(runnerFullName,resultRange);
        if (success)
          updatesApplied++;
        batchMore--;
      }
      if (batchMore)
        if (resultRange.getLastRow() < lastResultRow)
          resultRange = resultRange.offset(1,0);  // continue adding to the batch
        else
          break; // otherwise, there are no more results beyond the last row!
    }
    let batchSize = tv.batchSIZE-batchMore  // actual batchSize expected fewer at the end
    if (tc.debug)
      Logger.log('RunnerId: '+runnerNameId+'\t# of results is '+lastResultRow
        +' and reached result, '+resultRange.getLastRow());
    let remainToDo = lastResultRow-resultRange.getLastRow();
    var moreBatches = (remainToDo > 0);
    let numFailures = batchSize - updatesApplied;
    remainToDo = remainToDo + numFailures;
    moreBatches = (remainToDo > 0);
    let morePositions = (moreBatches)
      ? ' with '+remainToDo+' more positions needed to catch up'
      : '';
    Logger.log('Runner: '+runnerFullName+'\tUpdates applied: '+updatesApplied
      +' (out of '+batchSize+' in this batch)'+morePositions);
    if (updatesApplied === 0) {
      if (CheckConsecFails(runnerNameId))   // 🚨 External Network or parkrun site failed
        // mark runner as done (temporarily) and recurse on to next runner since recalibration is poor!
        // throw new Error('FATAL: Batching aborted to avoid infinite looping because no updates');
        moreBatches = false;
    } else  // at least one success in batch, reset the panic counter
      ResetConsecFails(runnerNameId); 
    if (numFailures > 4) {    // e.g. 9-4 => 5 fails 
      let [currentDoB,fixedDoB] = GetRunnerDoB(runnerNameId);
      if (currentDoB == fixedDoB) 
        Logger.log('CAUTION: Resist recalibrating DoB since assumed frozen at '+fixedDoB);
      else {
        Logger.log('CAUTION: Due to successive failures matching age group, assuming DoB, '
          +currentDoB+' (Fixed: '+fixedDoB+') was an estimate and may need recalibrated...');
        let revisedDoB = RecalibrateDoB(runnerNameId,resultRange);
        if (revisedDoB)
          SetRunnerDoB(runnerNameId,revisedDoB);
      }
    }
    return moreBatches;
  } else {
    if (tc.debug) Logger.log('Runner: '+runnerFullName+'\tNo (more) blank positions to catch up');
    return false;   // no more batches
  }
}

const threadBatchFN = recurseBatchFN ='BatchPositionsForRunner';  // either recursed or threaded
const anotherCatchupFN = 'CatchUpAllPositions';
const reImportResultsFN = 'ReImportResultForEachRunner';  // this is recursed and can be cleaned out 
const lockINDEX = 'positionIndex';

/**
 * Cleans up triggers and script properties after batching for each runner has completed
 *  @param {string} [thisScript=threadBatchFN] - script to clean up
 */
function CleanupImportBatch(
  thisScript = threadBatchFN,
  anotherscript) // optional 2nd script
{
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = triggers.length-1; i >= 0; i--) {
    var trigger = triggers[i];
    let foundTrigger = trigger.getHandlerFunction();
    Logger.log('Trigger handler cleaning: '+foundTrigger);
    if ((trigger && foundTrigger == thisScript)
      || (anotherscript && foundTrigger == anotherscript))
      ScriptApp.deleteTrigger(trigger);
  }
  PropertiesService.getScriptProperties().deleteProperty(lockINDEX+'_'+tv.activeSpreadsheetId);
}

/**
 * Returns the equivalent column by number given a letter - e.g. L means 12
 *    @param {string} letter - column letter (A-Z)
 *  @returns {number} column number
 */
function Column(letter='A') {
  return letter.charCodeAt(0)-64;
}

/**
 * Set this status of the runner in their results row
 *    @param {runnerIndex} indicates the runner to be marked as Positions all done
 *  @returns whether or not all the runners Status is complete 
 */
function AllPositionsDone(allStatus) {
  var allDone = allStatus.every(x=>x);   // since status already a flattened array
  if (tc.debug) Logger.log('Finished: '+allDone);
  return allDone;
}

/**
 * Set this status of the runner in their results row
 *    @param {runnerIndex} indicates the runner to be marked as Positions all done
 *  @returns all of the runners Status is complete 
 */
function MarkRunnerPositionsDone(runnerIndex = 0) {
  var runnerStatusRange = tv.allRunnersSheet.getRange(
    tc.hasPosnsCOLUMN+tc.runnersStartROW+":"+tc.hasPosnsCOLUMN
  );
  runnerStatusRange.getCell(runnerIndex+1,1).setValue(true);
  let runnersStatus = runnerStatusRange.getValues().map(x => x[0]);
  if (tc.debug) {
    let changedStati = runnersStatus.map((status,index) =>
      ({index,status,changed: index === runnerIndex})
    );
    Logger.log(JSON.stringify(changedStati,null,2)); // pretty form
  }
  return runnersStatus;
}

/**
 * Get this runner index forwarded before unlocking to allow parallel threads for others
 */
function UnlockCallerForwarded() {
  var lock = LockService.getScriptLock();
  let thisRunnerNameId = PropertiesService.getScriptProperties()
    .getProperty(lockINDEX+'_'+tv.activeSpreadsheetId);
  Logger.log('Batch processing of unique runner, '+thisRunnerNameId);
  lock.releaseLock();   // unlock lock (unique for this node service)
  return thisRunnerNameId;
}

/**
 * Lock any further threaded/recursed for the uniques runner index until received
 */ 
function LockCallerForwardsTo(thisFunction,withReason,thisRunnerNameId) {
  var lock = LockService.getScriptLock();
  try {
    PropertiesService.getScriptProperties()
      .setProperty(lockINDEX+'_'+tv.activeSpreadsheetId,thisRunnerNameId);
    ScriptApp.newTrigger(thisFunction)
      .timeBased()
      .after(1000)
      .create();
  } catch(err) {
    Logger.log('Timeout on '+thisFunction+', '+withReason+' for unique runner Id, '+thisRunnerNameId+':\n'+err);
  }
}

/**
 *  Recursively catch up on missing Positions for each runner from Parkrun site
 *    @params {string} - runnerNameId, passed via locked property setting
 */
function BatchPositionsForRunner() {
  const runnerNameId = UnlockCallerForwarded();
// function BatchPositionsForRunner(runnerNameId='Amy_20') {  // for tc.debug
  let [runnerName,runnerIndex] = runnerNameId.split('_');
// begin
  return OpenChromeBrowser()
  .then(() => { 
    runnerIndex = parseInt(runnerIndex);   // ensure a number 
    if (tc.debug)
      Logger.log('Runner: '+runnerName+' ['+runnerIndex+']\tSyncing positions...');
    return SyncPositionsPerRunner(runnerNameId);
  })
  .then((moreToDo) => { 
    if (moreToDo) {
      CleanupImportBatch(recurseBatchFN,anotherCatchupFN);  // clean as you go!
      Logger.log('Recursing runner: '+runnerName+'\t['+runnerIndex+']');
      LockCallerForwardsTo(recurseBatchFN,'recursed',runnerNameId);  
    } else {
      let runnersStatus = MarkRunnerPositionsDone(runnerIndex);
      if (AllPositionsDone(runnersStatus)) {
        CleanupImportBatch(threadBatchFN,anotherCatchupFN);
        return;
      } else { // loop back for next "unfinished" runner
        CleanupImportBatch(anotherCatchupFN);
        Logger.log('More catch-up needed for subsequent runner after: '+runnerName+'\t['+runnerIndex+']');
        ScriptApp.newTrigger(anotherCatchupFN)
          .timeBased()
          .after(1500)
          .create();
      }
    }
  })
  .catch(err => {
    Logger.log('ERROR: Failed to trigger recursed batches: '+err);
  })
  .finally(() => {
    return CloseChromeBrowser();   // open on each batch avoids unexpected session end
  });
}

/**
 * Triggers batch processing for runners needing position catch-up, always  in series
 */
function CatchUpAllPositions() {
  const unknownDOB = FormatDate(tc.defaultDATE);
  let runnersNames = tv.allRunnersSheet
    .getRange(tc.runnersNameCOLUMN+tc.runnersStartROW+":"+tc.runnersNameCOLUMN)
    .getValues()
    .map(x => x[0]).filter(String);
  let runnersResults = tv.allRunnersSheet
    .getRange(tc.hasResultsCOLUMN+tc.runnersStartROW+":"+tc.hasResultsCOLUMN)
    .getValues()
    .map(x => x[0]);
  // Ensure ALL threads use the same status so that closure is when done for ALL runners
  let runnersStatus = tv.allRunnersSheet
    .getRange(tc.hasPosnsCOLUMN+tc.runnersStartROW+":"+tc.hasPosnsCOLUMN)
    .getValues()
    .map(x => x[0]);
  let runnersDoBs = tv.allRunnersSheet
    .getRange(tc.runnersDoBCOLUMN+tc.runnersStartROW+":"+tc.runnersDoBCOLUMN)
    .getDisplayValues().map(x => x[0]);
  // ONLY thread process for ONE valid runner initially, and let batching follow-on thereafter
  for (var [runnerIndex,runnerName] of runnersNames.entries()) {
    if (runnersResults[runnerIndex]) {    // if runner has at least one result
      if (!runnersStatus[runnerIndex]) {  // ...and positions not already caught-up
        let runnerDoB = runnersDoBs[runnerIndex];
        if (runnerDoB == unknownDOB) continue;   // pass if DoB unknown
        let runnerNameId = runnerName+'_'+runnerIndex;  // consistently unique for index and status
        Logger.log('Threading batch for a single runner: '+runnerName+' ['+runnerIndex+']');
        ResetConsecFails(runnerNameId); // Clear Consec fails for  restart
        LockCallerForwardsTo(threadBatchFN,'threaded',runnerNameId);
        break; // batch the first incomplete runner only until done to avoid conflict
      } else if (tc.debug) 
        Logger.log('Positions up-to-date for runner: '+runnerName+' ['+runnerIndex+']');
    } else {
      if (!runnersStatus[runnerIndex]) {   // Since no results, then already caught-up
        runnersStatus = MarkRunnerPositionsDone(runnerIndex);   // avoids impact on not finishing
      }
    }
  }
  if (AllPositionsDone(runnersStatus)) {
    CleanupImportBatch(threadBatchFN,anotherCatchupFN);
    return;
  }
}

function GetRunnerCategory(thisPage) {
  if (!thisPage)
    throw new Error('ERROR: Delayed or unable to access Runner results');
  const paraREGEXP = /<p>(.*?)<\/p>/s;
  let paraContent = (thisPage.match(paraREGEXP) || [])[1];
  let category = paraContent.trim().split(' ').pop();
  return category; 
}

/**
 * Accept cookies on all country Domains
 */
async function AcceptCookies() {
  const acceptCookiesURL = 'acceptCookies';
  try {
    var response = await FetchNgrok(acceptCookiesURL,
      {muteHttpExceptions:true,timeout:30000});
    return response.getContentText();
  } catch (err) {
    Logger.log(err);
    return err;
  }
}

// 1. Collated Distribution Router (Connects to sources mastered on CHArT5k Planet Hub)

// 1a. All menu entry points (Ctrl-Alt-Shift-0..9)
function ImportClubResults(eventDate) {            // on trial for large clubs
  CHArT5kPlanet.ImportClubResults(eventDate);      // date format is yyyy-MM-dd
}
function GetClubEventsRunners(eventDate) {
  CHArT5kPlanet.GetClubEventsRunners(eventDate);
}
function ImportResultForEachRunner(eventDate) {    // also a nested function from 1b. ImportSchedule and 1c. ReImport... (default latest Saturday)
  CHArT5kPlanet.ImportResultForEachRunner(eventDate);
}
function ImportResultsOnEventDate() {              // prompts for date from user to call 1a. ImportResult... with a specific date
  CHArT5kPlanet.ImportResultsOnEventDate();
}
function AppendNonParkrunResult() {                // creates a new result row for manual entry
  CHArT5kPlanet.AppendNonParkrunResult();
}
function CatchUpAllPositions() {                   // also triggered from 1e. DoAdd... & DoSpawn...
  CHArT5kPlanet.CatchUpAllPositions();
}
function ReprotectResultsSheetPerRunner() {        // also called from 1e. OnEdit...
  CHArT5kPlanet.ReprotectResultsSheetPerRunner();
}
function ColourLegendsInDivisions() {              // potentially also called from ChartAllFromDivisions
  CHArT5kPlanet.ColourLegendsInDivisions();
}
function ChartAllFromDivisions() {                 // also a nested function from 1b. ChartSchedule
  CHArT5kPlanet.ChartAllFromDivisions();
}
function AddNewMember() {                // form entry to callback 1d. DoAddNewMember(formData)
  CHArT5kPlanet.AddNewMember();
}
function DeleteExistingMember() {        // form entry to  callback1d. DoDeleteExistingMember(formData)
  CHArT5kPlanet.DeleteExistingMember();
}
function SpawnNewGroup() {               // form entry to callback 1d. DoSpawnNewGroup(formData)
  CHArT5kPlanet.SpawnNewGroup();
}

// 1b. Scheduled trigger entry points ("grandparent" sets Active_<action>... property true)
function ImportSchedule() {              // calls 1a. ImportResultForEachRunner directly with Active_Import property
  CHArT5kPlanet.ImportSchedule();
}
function ChartSchedule() {               // calls 1a. ChartAllFromDivisions directly with Active_Chart property
  CHArT5kPlanet.ChartSchedule();
}
function ExtractSchedule() {             // calls 1c. ExtractAbstractForApp directly with Active Extract property
  CHArT5kPlanet.ExtractSchedule();
}

// 1c. Triggered entry points
function ReImportResultForEachRunner(eventDate) {    // called from 1a. ImportResult... (and needs cleaned)
  CHArT5kPlanet.ReImportResultForEachRunner(eventDate);
}
function BatchPositionsForRunner() {         // called from 1a. CatchUp... needs properties (and needs cleaned)
  CHArT5kPlanet.BatchPositionsForRunner();
}
function GenerateAgeGroupsBlockCharts() {    // start of chain from 1a. ChartAll... as a batch series, then chains to...
  CHArT5kPlanet.GenerateAgeGroupsBlockCharts();
}
function GenerateLeaguesBlockCharts() {      // chained from 1c. GenerateAgeGroups... as a batch series, then chains to...
  CHArT5kPlanet.GenerateLeaguesBlockCharts();
}
function GenerateFamiliesBlockCharts() {     // chained from 1c. GenerateLeagues... as a batch series, then chains to...
  CHArT5kPlanet.GenerateFamiliesBlockCharts();
}
function GenerateGenderBlockCharts() {       // chained from 1c. GenerateFamilies... as a batch series, then clears chain
  CHArT5kPlanet.GenerateGenderBlockCharts();
}
function ExtractAbstractForApp() {           // called from 1a. ExtractSchedule directly for Moon App to pull
  CHArT5kPlanet.ExtractAbstractForApp();
}

// 1d. Extra Macro entry points
function MeritExtraTrendsCharts() {          // Potentially weekly or whenever a runner exceeds 50/100/150 runs
  CHArT5kPlanet.MeritExtraTrendsCharts();
}
function EstimateDoBs() {                    // Complement to default (unknown) DoBs on fast ramp-up of new Group 
  CHArT5kPlanet.EstimateDoBs();
}
function SetWeeklyPlanetSchedule() {         // Schedules all {Import|Chart|Extract}Schedule functions in 1b. (if SS ready)
  CHArT5kPlanet.SetWeeklyPlanetSchedule();
}
function AcceptCookies() {                   // If required (under stealth), perhaps obsolete since embedded
  CHArT5kPlanet.AcceptCookies();
}

// 1e. UI Callback entry points
function onOpen(event) {                      // built-in Google default here and in the Hub 
  CHArT5kPlanet.onOpen(event);                // Assumes that contains:  var ui = SpreadsheetApp.getUi();
}
function onEditDetectNeedToReprotect(event) {        // callback from 1a. AppendNonParkrunResult
  CHArT5kPlanet.onEditDetectNeedToReprotect(event);
}
function DoSpawnNewGroup(formData) {                 // callback from 1a. SpawnNewGroup
  CHArT5kPlanet.DoSpawnNewGroup(formData);
}
function DoAddNewMember(formData) {                  // callback from 1a. AddNewMember
  CHArT5kPlanet.DoAddNewMember(formData);
}
function DoDeleteExistingMember(formData) {          // callback from 1a. DeleteExistingMember
  CHArT5kPlanet.DoDeleteExistingMember(formData);
}

// 2. Universal UI/Trigger/Macro Router
// Routes all custom menu clicks straight into the Library's function tree.
function ActionRouter(e) {
  var functionToRun = e ? e.controlName : null;
  if (functionToRun && typeof CHArT5kPlanet[functionToRun] === 'function') {
    CHArT5kPlanet[functionToRun]();
  }
}

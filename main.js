// Emoji Names will never be changed

//Globals Dropdown
var categoryOptions; var accountOptions;

//Global Range
var headerOptions; var monthOptions;

//Global Pages
var settingsPage; var overallPage;

function onOpen() {
  forceUpdate()
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Custom')
       .addSubMenu(ui.createMenu('General')
          .addItem('Add Month', 'createNewMonthSheet')
          .addItem('Hide Previous Months', 'hidePreviousMonths'))
      .addSubMenu(ui.createMenu('Refresh')
          .addItem('Prior Months', 'refreshPrior')
          .addItem('This Month', 'refreshThisMonth'))
      .addSubMenu(ui.createMenu('Update')
          .addItem('Categories', 'itemCategories')
          .addItem('Months', 'itemMonths'))    
      .addToUi();
}

function getMonthContext(){
  if(new Date().getFullYear() == Number(SpreadsheetApp.getActiveSpreadsheet().getName().substring(0,4)) ) return Number(new Date().getMonth()+1)
  else return Number(12);
}

function isSpecialSheet() // AnySheet capable
{
  if(SpreadsheetApp.getActiveSpreadsheet().getActiveSheet() == settingsPage || SpreadsheetApp.getActiveSpreadsheet().getActiveSheet() == overallPage)
         return SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  return false; 
}

function setGlobalPages(){
  
  allSheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  
  // Get Settings Page
    if(allSheets[0].getName().includes("⚙️")) settingsPage = allSheets[0];
    else{
      for(i = 0; i < allSheets.length; i++){
        if(allSheets[i].getName().includes("⚙️")){ 
          settingsPage = allSheets[i];
          break;
        }
      }
    }
  
 // Get Overall Data Page
    if(allSheets[1].getName().includes("📊")) overallPage = allSheets[1];
    else{
      for(i = 0; i < allSheets.length; i++){
        if(allSheets[i].getName().includes("📊")){ 
          overallPage = allSheets[i];
          break;
        }
      }
    }  
}


function hidePreviousMonths() // AnySheet capable
{
  if(new Date().getMonth()==0){
    Browser.msgBox("No Previous Months Available");
    return;
  }
  destination = new Date().getMonth()+1;
  currentIndex = 2;
  while(settingsPage.getRange(currentIndex,2).getValue() != "") currentIndex++;
  searchRange = settingsPage.getRange(2,2,currentIndex,1);
  for(i = 1; i < destination; i++) SpreadsheetApp.getActive().getSheetByName(searchRange.getCell(i,1).getValue()).hideSheet();  
}

function createNewMonthSheet() // AnySheet capable
{
  forceUpdate();
  
  // Get Next Month Name as new sheet. If blank, name is "New Month Sheet"
  sheetName = "";
  maxIndex = 0
  allSheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  for(i = 1; i < allSheets.length; i++){ // Per Sheet
    for(j = 1; j < monthOptions.getHeight(); j++){ // Per Defined Cell
      if(monthOptions.getCell(j,1).getValue() == allSheets[i].getName() && j > maxIndex){
         maxIndex = j;
         break;
      }
    }
  }
  if(monthOptions.getCell(maxIndex+1,1).getValue()=="") sheetName = "New Month Sheet"
  else sheetName = monthOptions.getCell(maxIndex+1,1).getValue()
  newSheet = SpreadsheetApp.getActive().insertSheet(sheetName, allSheets.length);
  
  newSheet.getRange(1, 1, newSheet.getMaxRows(), newSheet.getMaxColumns()).setHorizontalAlignment("center").setVerticalAlignment("middle");

  //Set Headers of the Month
  for(j = 1; j < headerOptions.getHeight(); j++)
        newSheet.getRange(1,j).setValue(headerOptions.getCell(j,1).getValue()).setFontWeight("bold")
  
  //Apply Dropdown Boxes
  newSheet.getRange(2,2,newSheet.getMaxRows(),1).setDataValidation(categoryOptions)
  newSheet.getRange(2,3,newSheet.getMaxRows(),1).setDataValidation(accountOptions)
  
  //Cell Date and Money Format
  newSheet.getRange(2,1,newSheet.getMaxRows(),1).setNumberFormat("MM/DD/YYYY")
  newSheet.getRange(2,5,newSheet.getMaxRows(),1).setNumberFormat("$#,##0.00;$(#,##0.00)");

  //Apply Side Month Options if defined
  newSheet.getRange(1, 8, 7, 1).setValues(settingsPage.getRange(2,5,7,1).getValues());
  for(i = 1; i < 8; i++){
    if(settingsPage.getRange(i+1,5).getValue()!=""){
      if(i == 1) newSheet.getRange(i, 9).setFormula('=IF(ISERROR(SUM(E2:E)-I2),"",SUM(E2:E)-I2)')
      else if(i == 2) newSheet.getRange(i, 9).setFormula('=IF(ISERROR(SUM(FILTER(E2:E,B2:B="Income"))),"",SUM(FILTER(E2:E,B2:B="Income")))')
      else if(i == 3) newSheet.getRange(i, 9).setFormula('=IF(ISERROR(I1/I2),"",I1/I2)')
      else if(i == 4) newSheet.getRange(i, 9).setFormula('=badPurchase("count")')
      else if(i == 5) newSheet.getRange(i, 9).setFormula('=badPurchase("sum")')
    }
  }

  //Delete all unnecessary columns
  newSheet.deleteColumns(10, newSheet.getMaxColumns()-9);
}


// This is for setting values to the global variables
function forceUpdate(updateChoice)
{    
     currentIndex = 2;
     var regExp = /[a-zA-Z]/g;

     if(updateChoice == "Categories"){
                    setGlobalPages();
                    while(settingsPage.getRange(currentIndex,1).getValue() != "") currentIndex++;
                    categoryOptions = SpreadsheetApp.newDataValidation().requireValueInRange(settingsPage.getRange(2,1,currentIndex,1)).build();
                    forceUpdate("Months")
     }
     else if(updateChoice == "Months"){
                    while(settingsPage.getRange(currentIndex,2).getValue() != "") currentIndex++;
                    monthOptions = settingsPage.getRange(2,2,currentIndex,1);
                    forceUpdate("Accounts Used")
     }
     else if(updateChoice == "Accounts Used"){
                    while(settingsPage.getRange(currentIndex,3).getValue() != "") currentIndex++;
                    accountOptions = SpreadsheetApp.newDataValidation().requireValueInRange(settingsPage.getRange(2,3,currentIndex,1)).build();
                    forceUpdate("Main Options")
     }
     else if(updateChoice == "Main Options"){
                    while(settingsPage.getRange(currentIndex,4).getValue() != "") currentIndex++;
                    headerOptions = settingsPage.getRange(2,4,currentIndex,1);
     }
     else forceUpdate("Categories");
}


function writeDetails(updateChoice)
{
     forceUpdate();
     currentIndex = 2;
     if(updateChoice == "Categories"){
                     categoryCell = 2
                     while(settingsPage.getRange(currentIndex,1).getValue() != ""){
                              overallPage.getRange(3,categoryCell).setValue(
                                                                      settingsPage.getRange(currentIndex,1).getValue());
                              categoryCell++;
                              currentIndex++;
                    }
                    while(overallPage.getRange(3,categoryCell).getValue() != null && overallPage.getRange(3,categoryCell).getValue() != ""){
                              overallPage.getRange(8, categoryCell, overallPage.getMaxRows(), 1).setValue("");
                              overallPage.getRange(3,categoryCell).setValue("");
                              categoryCell++;
                    }
                    if(new Date().getMonth()!=0)refreshPrior();
                    refreshThisMonth();
     }
     else if(updateChoice == "Months"){
                    monthCell = 8
                    while(settingsPage.getRange(currentIndex,2).getValue() != ""){
                              overallPage.getRange(monthCell,1).setValue(
                                                                      settingsPage.getRange(currentIndex,2).getValue());
                              monthCell++;
                              currentIndex++;
                   }
                   while(overallPage.getRange(monthCell,1).getValue() != ""){
                              overallPage.getRange(monthCell,1,1,overallPage.getMaxColumns()).setValue("");
                              overallPage.getRange(monthCell,1).setValue("");
                              monthCell++;
                   }
                   if(new Date().getMonth()!=0)refreshPrior();
                   refreshThisMonth();
     }
     else SpreadsheetApp.getUi().alert("Nothing was updated");
     return 0;
}

function OverallDataSheet(){ return SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getName().includes("📊"); }


function refreshPrior() {
  if(new Date().getMonth()==0){
    Browser.msgBox("You cant refresh before January");
    return;
  }
  if(OverallDataSheet())
  {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
      var month = new Date().getMonth();
      var lastColumn = 2;
      while(sheet.getRange(3,lastColumn).getValue()!=""){ lastColumn++; }
      var searchRange = sheet.getRange(8,2,month,lastColumn-2);
         
      //Loop through each column and each row in the sheet.
         for (j = 1; j <= searchRange.getHeight(); j++){  // Rows As Months
               for(i = 1; i <= searchRange.getWidth(); i++){ // Columns As Categories
                      var this_month = sheet.getRange(j+7,1).getValue();
                      var this_type = '"'+sheet.getRange(3,i+1).getValue()+'"';
                      var cell = searchRange.getCell(j,i);
                      //holder = cell.getBackground();
                      //cell.setBackground("white")
                      var formula = '=IF(ISERROR(SUM(FILTER('+this_month+'!E2:E,'+this_month+'!B2:B='+this_type+'))), "" ,'+
                                          'IF(EQ(SUM(FILTER('+this_month+'!E2:E,'+this_month+'!B2:B='+this_type+')),0), "" ,'+
                                              'SUM(FILTER('+this_month+'!E2:E,'+this_month+'!B2:B='+this_type+'))'+
                                    '))';
                      cell.setFormula(formula);
                      SpreadsheetApp.flush();
                      //cell.setBackground(holder);
               }
         }
  }
}

function refreshThisMonth() {
  if(OverallDataSheet()){
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
      var month = new Date().getMonth();
      var lastColumn = 2;

      while(sheet.getRange(3,lastColumn).getValue()!=""){ lastColumn++; }
      var searchRange = sheet.getRange(8+month,2,1,lastColumn-2);
         
      //Loop through each column and each row in the sheet.
      for(i = 1; i <= searchRange.getWidth(); i++){
                      var this_month = sheet.getRange(8+month,1).getValue();
                      var this_type = '"'+sheet.getRange(3,i+1).getValue()+'"';
                      var cell = searchRange.getCell(1,i);
                      var formula = '=IF(ISERROR(SUM(FILTER('+this_month+'!E2:E,'+this_month+'!B2:B='+this_type+'))), "" ,'+
                                          'IF(EQ(SUM(FILTER('+this_month+'!E2:E,'+this_month+'!B2:B='+this_type+')),0), "" ,'+
                                              'SUM(FILTER('+this_month+'!E2:E,'+this_month+'!B2:B='+this_type+'))'+
                                    '))';
                      cell.setFormula(formula);
                      SpreadsheetApp.flush();
      }
  }
}


//Google please allow parameter functions for drop-down menus
function itemCategories(){writeDetails("Categories");}
function itemMonths(){writeDetails("Months");}
function avgExpensesYes(){avgExpenses(true)}

function avgExpenses(showMessage){
  someValue = 0
  thisrange = overallPage.getRange(5,3,1,overallPage.getLastColumn());
  for(i = 1; i < thisrange.getWidth(); i++)
    someValue += Number(thisrange.getCell(1, i).getValue());
  someValue = Math.round(someValue*100)/100;
  if(showMessage)Browser.msgBox(someValue)
  return someValue
}

function debtToIncome(){
  thisIncome = overallPage.getRange("B5").getValue();
  thisRatio =  Math.round(avgExpenses(false)/thisIncome*100)/100;
  Browser.msgBox(thisRatio)
  return thisRatio
}

//This does not auto-update when inputting new info
function badPurchase(mytype){
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  index = 2;
  currentCount = 0;
  currentSum = 0;
  while(sheet.getRange(index,1).getValue() != ""){
    if(sheet.getRange(index,1).getBackground() == "#ffb3b3"){
         currentCount++;
         currentSum += sheet.getRange(index,5).getValue();
    }
    index++;
  }
  if(mytype == "count")return currentCount;
  else if(mytype == "sum")return currentSum;
}
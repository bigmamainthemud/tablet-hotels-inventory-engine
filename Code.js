var ss = SpreadsheetApp.getActiveSpreadsheet();
var master_list = ss.getSheetByName('master_list');
var re_feed = ss.getSheetByName('remarketing_feed');
var report = ss.getSheetByName('report');
var translations = [
  ["de",  "Tablet Hotels", "Das Buchen - fast so schön<br>wie der Aufenthalt selbst", "Dort muss es sein", "SALE", "Nimm dir ein Zimmer"],
  ["en", "Tablet Hotels", "A Booking Experience<br>as Delightful as<br>the Experience Booked", "This Must Be the Place", "SALE", "Get a room"],
  ["es", "Tablet Hoteles", "Una experiencia de reserva<br>tan agradable<br>como la misma reserva.", "Tiene que ser aquí", "OFERTA", "Váyase a un hotel"],
  ["fr",  "Tablet Hotels", "Quand réserver un hôtel<br>vous met l’eau à la bouche", "Ne cherchez plus", "offre", "Prenez une chambre"],
  ["it", "Tablet Hotels", "Un'esperienza di prenotazione<br>entusiasmante quanto quella<br>che ti aspetta", "Sei nel posto giusto", "OFFERTA", "Scappa dalla città"],
  ["pt",  "Tablet Hotéis", "Onde reservar é tão bom<br>quanto viajar", "Só pode ser aqui", "promoção", "Arranje um quarto"],
  ['ja', 'Tablet Hotels', "ホテル予約から始まる、<br>ワクワクの旅。", "きっとここに違いない", "セール", "今すぐ出発"],
  ["zh", "途泊酒店", "绝佳的预订体验，<br>开启愉快旅行", "心之所向，就在这里", "销售", "开启下次旅程"]
];
var all_sizes = ['300x250', '300x600', '728x90', '970x250'];

function onOpen(e) {
  SpreadsheetApp.getUi()
  .createMenu('Tablet')
  .addItem('importMasterCSV', 'importMasterCSV')
  .addItem('Transform Master', 'transformMasterList')
  .addSeparator()
  .addItem('Export Language CSVs', 'exportLocalCSVs')
  .addToUi();
}

function importMasterCSV(e) {  
  var endpoint1 = REDACTED;
  var response1 = UrlFetchApp.fetch(endpoint1).getContentText();
  var csv = Utilities.parseCsv(response1);
  
  master_list.clear();
  master_list.getRange(1, 1, csv.length, csv[0].length).setValues(csv);
  master_list.sort(getColNumByHeader(master_list, 'CountryCode'));
  clearEmptyRows(master_list);
  
  report.getRange(2,1).setValue('master_list');
  report.getRange(2,2).setValue(csv.length);
  report.getRange(2,3).setValue(new Date());
  
//  transformMasterList();
}
function transformMasterList(e) {
  // REMARKET :: Build Remarket Feed ///////////////////////////////////////////////
  // Data up to Image header
  let master_range1 = master_list.getRange(1,1,master_list.getLastRow(),getColNumByHeader(master_list,'ImageLink1')).getValues();
  master_range1[0][0] = 'Hotel_ID';

  re_feed.clear();
  re_feed.setFrozenRows(1);
  re_feed.getRange(1,1,master_list.getLastRow(),getColNumByHeader(master_list,'ImageLink1')).setValues(master_range1);
  re_feed.getRange(1,re_feed.getLastColumn()+1,1,1).setValue('Default');
  re_feed.getRange(2,re_feed.getLastColumn(),re_feed.getLastRow()-1,1).setValue('FALSE');
  
  // Create Display Name
  var transl_sets = [];
  var transl_group = [];
  for(let t=0; t<translations.length; t++){
    let suffix = translations[t][0];
    let city_name_list = master_list.getRange(2,getColNumByHeader(master_list, 'city_'+suffix),master_list.getLastRow()-1,1).getValues().flat();
    let state_name_list = master_list.getRange(2,getColNumByHeader(master_list, 'StateProvince_'+suffix),master_list.getLastRow()-1,1).getValues().flat();
    let country_name_list = master_list.getRange(2,getColNumByHeader(master_list, 'country_'+suffix),master_list.getLastRow()-1,1).getValues().flat();
    var full_display_name = [];

    for(let k=0; k<city_name_list.length; k++){
      let state_country = (country_name_list[k] === 'United States of America') ? state_name_list[k] : country_name_list[k];
      if(state_name_list[k] === 'Washington D.C.') state_country = 'United States';
      
      // if(k<1000) Logger.log(city_name_list[k]+', '+country_name_list[k]+', '+state_country);
      full_display_name.push([city_name_list[k] += ', '+state_country]);
    }

    transl_sets.push(full_display_name);
    transl_group.push(['display_name_'+suffix].concat(full_display_name));
  }

  let tgroup = transpose(transl_group);
  re_feed.getRange(1,re_feed.getLastColumn()+1,re_feed.getLastRow(),translations.length).setValues(tgroup);

  // Deals Column
  let master_range6 = master_list.getRange(2,getColNumByHeader(master_list,'combined_has_deal'),master_list.getLastRow(),1).getValues();
  re_feed.getRange(1,re_feed.getLastColumn()+1,1,1).setValue('deals');
  re_feed.getRange(2,re_feed.getLastColumn(),master_list.getLastRow(),1).setValues(master_range6);

  //Remarket Column
  re_feed.insertColumns(2, 1);
  re_feed.getRange(1,2,1,1).setValue('Remarket');
  let col1 = re_feed.getRange(2,1,master_list.getLastRow(),1).getValues();
  re_feed.getRange(2,2,master_list.getLastRow(),1).setValues(col1);

  // DEFAULT
  let defaultRow = re_feed.getRange(2,1,1,master_list.getLastColumn()).getValues();
  re_feed.insertRows(2,1);
  re_feed.getRange(2,1,1,master_list.getLastColumn()).setValues(defaultRow);
  re_feed.getRange(2,1,1).setValue('Default');
  re_feed.getRange(2,2,1).setValue('');
  re_feed.getRange(2,getColNumByHeader(re_feed,'Default'),1,1).setValue('TRUE');

  // *************************************************************************************
  // BREAK FEED 1/7/2022 (creates 100 lines of default value)
  var dr = re_feed.getRange(3,1,1,re_feed.getLastColumn()).getValues(); 
  var dr_range = [];
  for(let d=0; d<100; d++) { dr_range.push(dr[0]); }
  re_feed.getRange(3,1,re_feed.getLastRow(), re_feed.getLastColumn()).clear();
  re_feed.getRange(3,1,100, re_feed.getLastColumn()).setValues(dr_range);
  // *************************************************************************************

  clearEmptyRows(re_feed);
  // END REMARKET ///////////////////////////////////////////////
  
  // TRANSLATE :: CREATE local_csv_SHEET per Translation ///////////////////////////////////////////////
  // for(let i=0; i<translations.length; i++){
  //   let suffix = translations[i][0];
  //   let name_adjust = (suffix == 'en' || suffix == 'zh' || suffix == 'ja') ? suffix : 'en';
  //   var l_csv = ss.getSheetByName('local_csv_'+suffix);
  //   var local_csv = (l_csv != undefined) ? l_csv : newSheet = ss.insertSheet('local_csv_'+suffix);
  //   local_csv.setFrozenRows(1);
  //   local_csv.clear();
    
  //   let mrange1 = master_list.getRange(1,getColNumByHeader(master_list,'name_'+name_adjust),master_list.getLastRow(),1).getValues();
  //   local_csv.getRange(1,1,master_list.getLastRow(),1).setValues(mrange1);
    
  //   // link_en, PlusStatus
  //   let mrange2 = master_list.getRange(1,getColNumByHeader(master_list,'link_en'),master_list.getLastRow(),2).getValues();
  //   local_csv.getRange(1,local_csv.getLastColumn()+1,master_list.getLastRow(),2).setValues(mrange2);
    
  //   // Latitude, Longitude, ImageLink1
  //   let mrange3 = master_list.getRange(1,getColNumByHeader(master_list,'Latitude'),master_list.getLastRow(),3).getValues();
  //   local_csv.getRange(1,local_csv.getLastColumn()+1,master_list.getLastRow(),3).setValues(mrange3);
    
  //   let mrange4 = master_list.getRange(1,getColNumByHeader(master_list,'combined_has_deal'),master_list.getLastRow(),1).getValues();
  //   local_csv.getRange(1,local_csv.getLastColumn()+1,master_list.getLastRow(),1).setValues(mrange4);
  //   local_csv.getRange(1,local_csv.getLastColumn(),1,1).setValue('deals');
    
  //   local_csv.getRange(1,local_csv.getLastColumn()+1,1,1).setValue('display_name');
  //   local_csv.getRange(2,local_csv.getLastColumn(),transl_sets[i].length,1).setValues(transl_sets[i]);
    
  //   scrubCells(local_csv, 'B:B', 'https://www.tablethotels.com/en/');
  //   scrubCells(local_csv, 'F:F', 'https://d1xyolhen8fnqh.cloudfront.net/media/hotels/slideshow_images_staged/large/');

  //   Logger.log(suffix+'_sheet');
  //   report.getRange(i+3,1).setValue(suffix+'_sheet');
  //   report.getRange(i+3,3).setValue(new Date());
  // }
  
  // Report
  report.getRange(3,1).setValue('Remarketing Feed');
  report.getRange(3,2).setValue(re_feed.getLastRow());
  report.getRange(3,3).setValue(new Date());
}

// BUILD FOLDERS (Export CSVs, Copy/Create Folders, create ZIPs);
function exportLocalCSVs(){
  for(let i=0; i<all_sizes.length; i++){
    buildFilesFolders(all_sizes[i]);
  }
}

function buildFoldersBySize(){
  buildFilesFolders('970x250');
}

function buildFilesFolders(banner_size) {
  for(let i=0; i<translations.length;i++){
    var parent_folder = DriveApp.getFolderById('REDACTED');
    var folder_name = 'Tablet_'+translations[i][0]+'_'+banner_size+'_ReGeo';
    
    try {
      var target_folder = parent_folder.getFoldersByName(folder_name).next();
    } catch(e) {
      var source;
      switch(banner_size){
        case '300x250': source = DriveApp.getFolderById('REDACTED'); break;
        case '300x600': source = DriveApp.getFolderById('REDACTED'); break;
        case '728x90': source = DriveApp.getFolderById('REDACTED'); break;
        case '970x250': source = DriveApp.getFolderById('REDACTED'); break;
      }
      var target_folder = parent_folder.createFolder(folder_name);
      copyFolder(source, target_folder);
    }
    
    let file_name = 'local_csv_'+translations[i][0];
    // Logger.log(banner_size+'_'+file_name);
    let new_js = 'var languagePre = "'+translations[i][0]+'", title_transl = "'+translations[i][1]+'", subt_transl = "'+translations[i][2]+'", copy1_transl = "'+translations[i][3]+'", sale_transl = "'+translations[i][4]+'", cta_transl = "'+translations[i][5]+'", local_csv = ';

    let csv_sheet = ss.getSheetByName(file_name);
    let rowsData = getRowsData(csv_sheet);
    let json = JSON.stringify(rowsData);
    let fileList = target_folder.getFilesByName('local_csv.js');
    if(fileList.hasNext()) {
      var file = fileList.next();
      file.setContent(new_js+json);
    }else{
      target_folder.createFile('local_csv.js', new_js+json);
    }
  }
}
function copyFolder(s, t) {
  var folders = s.getFolders();
  var files   = s.getFiles();
  
  while(files.hasNext()) {
    var file = files.next();
    file.makeCopy(file.getName(), t);
  }
  
  while(folders.hasNext()) {
    let subFolder = folders.next();
    let folderName = subFolder.getName();
    let targetFolder = t.createFolder(folderName);
    copyFolder(subFolder, targetFolder);
  }
}
function getRowsData(sheet) {
  var headersRange = sheet.getRange(1, 1, sheet.getFrozenRows(), sheet.getMaxColumns());
  var headers = headersRange.getValues()[0];
  var dataRange = sheet.getRange(sheet.getFrozenRows()+1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
  var objects = getObjects(dataRange.getValues(), headers);
  
  return objects;
}
function getObjects(data, keys) {
  var objects = [];
  for (var i = 0; i < data.length; ++i) {
    var object = {};
    var hasData = false;
    for (var j = 0; j < data[i].length; ++j) {
      var cellData = data[i][j];
      object[keys[j]] = cellData;
      hasData = true;
    }
    if (hasData) {
      objects.push(object);
    }
  }
  return objects;
}



// UTILS
function trace(log){
  Logger.log(log);
}
function transpose(a){
  return Object.keys(a[0]).map(function (c) { return a.map(function (r) { return r[c]; }); });
}
function clearEmptyRows(sheet){
  if(sheet.getMaxRows()-sheet.getLastRow() != 0){
    sheet.deleteRows(sheet.getLastRow()+1, sheet.getMaxRows()-sheet.getLastRow());
  }
}
function getColNumByHeader(sheet, colName) {
  var data = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues();
  var colNum = data[0].indexOf(colName)+1;
  if(colNum != -1) return colNum;
}
Array.prototype.findIndex = function(search){
  var rows = [];
  for(var i=0; i<this.length; i++){
    if(this[i] == search){
      rows.push(i);
    }
  }
  return rows;
}
function scrubCells(s,r,val1) {
  let data = s.getRange(r).getValues();
  let conc_arr = [];
  
  data.forEach(function(e,i){
    let row = [e[0].replace(val1,'')];
    conc_arr.push(row);
  });
  
  s.getRange(r).setValues(conc_arr);
}


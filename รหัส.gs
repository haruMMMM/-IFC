function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('แดชบอร์ดสัดส่วนการใช้ไฟฟ้า IFC')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 1. ฟังก์ชันดึงรูปโลโก้/มาสคอตจาก Google Drive แล้วแปลงเป็น Base64
function getLogoBase64() {
  try {
    // ใช้อัปเดต File ID ใหม่ตรงนี้
    var fileId = "1MjpbZkYrYmiYvSxuUnEYRwVnWN-iZe3c"; 
    
    var file = DriveApp.getFileById(fileId);
    var blob = file.getBlob();
    var base64Data = Utilities.base64Encode(blob.getBytes());
    return "data:" + blob.getContentType() + ";base64," + base64Data;
  } catch (e) {
    Logger.log("Error loading logo: " + e.toString());
    return null;
  }
}

// 2. ฟังก์ชันดึงรายชื่อเดือนทั้งหมดจากหัวชีต
function getMonthList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetData = ss.getSheetByName('หน่วยไฟฟ้า');
  if (!sheetData) return [];
  
  var lastCol = sheetData.getLastColumn();
  if (lastCol < 2) return [];
  
  var headers = sheetData.getRange(1, 2, 1, lastCol - 1).getValues()[0];
  var months = [];
  
  for (var i = 0; i < headers.length; i++) {
    var monthName = String(headers[i]).trim();
    if (monthName) {
      months.push(monthName);
    }
  }
  return months;
}

// 3. ฟังก์ชันดึงข้อมูลไฟฟ้าตามช่วงแถวที่กำหนด
function getElectricityData(selectedMonth) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetData = ss.getSheetByName('หน่วยไฟฟ้า');
  if (!sheetData) throw new Error('ไม่พบ Sheet "หน่วยไฟฟ้า"');
  
  var rawData = sheetData.getDataRange().getValues();
  var headers = rawData[0];
  
  var targetColIndexes = [];
  if (!selectedMonth || selectedMonth === 'ทั้งหมด') {
    for (var c = 1; c < headers.length; c++) {
      if (String(headers[c]).trim() !== '') targetColIndexes.push(c);
    }
  } else {
    for (var c = 1; c < headers.length; c++) {
      if (String(headers[c]).trim() === selectedMonth) {
        targetColIndexes.push(c);
        break;
      }
    }
  }

  function fmt(val) {
    return Math.round(val).toLocaleString('th-TH');
  }

  // ดึงข้อมูลและเรียงลำดับจากสูงไปต่ำ (Sort High to Low)
  function processSection(startRow, endRow, parentNodeId) {
    var itemsList = [];
    var sectionTotal = 0;
    var startIdx = startRow - 1;
    var endIdx = endRow - 1;
    
    for (var r = startIdx; r <= endIdx; r++) {
      if (r < rawData.length) {
        var itemName = String(rawData[r][0]).trim();
        if (!itemName) continue;
        
        var itemVal = 0;
        for (var k = 0; k < targetColIndexes.length; k++) {
          var colIdx = targetColIndexes[k];
          itemVal += parseFloat(rawData[r][colIdx]) || 0;
        }
        
        sectionTotal += itemVal;
        
        var nodeId = parentNodeId + '_item_' + r;
        itemsList.push({
          val: itemVal,
          node: [
            { v: nodeId, f: '<div class="item-name">' + itemName + '</div><div class="item-val">' + fmt(itemVal) + ' <small>kWh</small></div>' },
            parentNodeId,
            itemName
          ]
        });
      }
    }

    // เรียงลำดับจากมากไปน้อย
    itemsList.sort(function(a, b) { return b.val - a.val; });

    return {
      total: sectionTotal,
      nodes: itemsList.map(function(i) { return i.node; })
    };
  }

  // กำหนดช่วงแถวตามโครงสร้างชีต
  var resSheet  = processSection(2, 16, 'โรงแผ่น');     // แถว 2-16
  var resBox1   = processSection(18, 35, 'โรงกล่อง1');  // แถว 18-35
  var resBox2   = processSection(36, 48, 'โรงกล่อง2');  // แถว 36-48
  var resOffice = processSection(50, 52, 'สำนักงาน');   // แถว 50-52

  var valBoxTotal = resBox1.total + resBox2.total;
  var valTotal = resSheet.total + valBoxTotal + resOffice.total;

  var subNodes = []
    .concat(resSheet.nodes)
    .concat(resBox1.nodes)
    .concat(resBox2.nodes)
    .concat(resOffice.nodes);

  var mainNodes = [
    [{ v: 'ไฟฟ้ารวม', f: '<div class="main-title">รวมทั้งโรงงาน</div><div class="main-val">' + fmt(valTotal) + ' <small>kWh</small></div>' }, '', 'รวมทั้งโรงงาน'],
    [{ v: 'โรงแผ่น', f: '<div class="sub-title">โรงแผ่น</div><div class="sub-val">' + fmt(resSheet.total) + ' <small>kWh</small></div>' }, 'ไฟฟ้ารวม', 'โรงแผ่น'],
    [{ v: 'โรงกล่อง', f: '<div class="sub-title">โรงกล่อง</div><div class="sub-val">' + fmt(valBoxTotal) + ' <small>kWh</small></div>' }, 'ไฟฟ้ารวม', 'รวมโรงกล่อง'],
    [{ v: 'สำนักงาน', f: '<div class="sub-title">สำนักงาน</div><div class="sub-val">' + fmt(resOffice.total) + ' <small>kWh</small></div>' }, 'ไฟฟ้ารวม', 'สำนักงาน'],
    [{ v: 'โรงกล่อง1', f: '<div class="box-title">โรงกล่อง 1</div><div class="box-val">' + fmt(resBox1.total) + ' <small>kWh</small></div>' }, 'โรงกล่อง', 'โรงกล่อง 1'],
    [{ v: 'โรงกล่อง2', f: '<div class="box-title">โรงกล่อง 2</div><div class="box-val">' + fmt(resBox2.total) + ' <small>kWh</small></div>' }, 'โรงกล่อง', 'โรงกล่อง 2']
  ];

  return mainNodes.concat(subNodes);
}

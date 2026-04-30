// ============================================================
// 家庭账单 · Google Apps Script
// 使用说明：
//   1. 打开你的 Google Sheet
//   2. 扩展程序 → Apps Script → 删除默认代码 → 粘贴这段
//   3. 先运行一次 initializeData() 导入历史数据（点击函数名旁边的 ▶）
//   4. 部署 → 新建部署 → 类型: 网络应用
//      执行身份: 我(Me)  访问权限: 任何人(Anyone) → 部署
//   5. 复制生成的网址，粘贴到 index.html 的 GS_URL 里
// ============================================================

const SHEET_NAME = 'Entries';

function getSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
}

function doGet(e) {
  const action = (e.parameter && e.parameter.action) || 'get';

  if (action === 'upsert') {
    const entry = JSON.parse(decodeURIComponent(e.parameter.entry));
    return handleUpsert(entry);
  }
  if (action === 'delete') {
    return handleDelete(Number(e.parameter.year), Number(e.parameter.month));
  }
  // default: read all
  return handleGet();
}

function handleGet() {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  const entries = rows.slice(1)
    .filter(row => row[0] !== '')
    .map(row => ({
      year:       Number(row[0]),
      month:      Number(row[1]),
      p1:         Number(row[2]),
      p2:         Number(row[3]),
      budget:     Number(row[4]),
      notes:      String(row[5] || ''),
      other:      Number(row[6]) || 0,
      otherNotes: String(row[7] || ''),
    }));
  return json(entries);
}

function handleUpsert(entry) {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  let rowIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (Number(rows[i][0]) === Number(entry.year) && Number(rows[i][1]) === Number(entry.month)) {
      rowIdx = i + 1;
      break;
    }
  }
  const rowData = [
    entry.year, entry.month, entry.p1, entry.p2, entry.budget,
    entry.notes || '', entry.other || 0, entry.otherNotes || '',
  ];
  if (rowIdx > 0) {
    sheet.getRange(rowIdx, 1, 1, 8).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }
  return json({ success: true });
}

function handleDelete(year, month) {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (Number(rows[i][0]) === year && Number(rows[i][1]) === month) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  return json({ success: true });
}

function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ────────────────────────────────────────────────────────────
// 运行一次即可：把所有历史数据导入 Google Sheet
// ────────────────────────────────────────────────────────────
function initializeData() {
  const sheet = getSheet();
  sheet.clearContents();
  sheet.appendRow(['year','month','p1','p2','budget','notes','other','otherNotes']);

  const history = [
    // 2020
    [2020,8,568,541,2000,'',0,''],
    [2020,9,358,915,2000,'',0,''],
    [2020,10,339,900,2000,'',0,''],
    [2020,11,570,990,2000,'',0,''],
    [2020,12,296,438,2000,'',0,''],
    // 2021
    [2021,1,414,634,2000,'',0,''],
    [2021,2,1100,338,2000,'',0,''],
    [2021,3,1010,522,2000,'',0,''],
    [2021,4,1426,679,2000,'',0,''],
    [2021,5,1391,1858,2000,'',0,''],
    [2021,6,9112,891,2000,'Move: medical+moving costs',0,''],
    [2021,7,3630,10500,2000,'Move: Utah → California',0,''],
    [2021,8,2090,445,2000,'',0,''],
    [2021,9,1206,718,2000,'',0,''],
    [2021,10,634,1170,2000,'',0,''],
    [2021,11,2756,1228,2000,'',0,''],
    [2021,12,1015,799,2000,'',0,''],
    // 2022
    [2022,1,1112,1213,2000,'',0,''],
    [2022,2,1000,752,2000,'',0,''],
    [2022,3,789,550,2000,'',0,''],
    [2022,4,1637,1188,2000,'',0,''],
    [2022,5,2086,1149,2000,'',0,''],
    [2022,6,1450,1776,2000,'',0,''],
    [2022,7,846,1870,2000,'',0,''],
    [2022,8,689,781,2000,'',0,''],
    [2022,9,989,1160,2000,'',0,''],
    [2022,10,749,2140,2000,'',0,''],
    [2022,11,1500,650,2000,'',0,''],
    [2022,12,2160,1080,2000,'',0,''],
    // 2023
    [2023,1,1348,520,2000,'',0,''],
    [2023,2,675,1150,2000,'',1161,'机票1161'],
    [2023,3,944,1770,2000,'',0,''],
    [2023,4,1055,930,2000,'',1657,'机票1657，换日期差价'],
    [2023,5,923,1330,2000,'',0,''],
    [2023,6,766,760,2000,'',0,''],
    [2023,7,860,380,2000,'',0,''],
    [2023,8,1284,195,2000,'',3611,'机票3611'],
    [2023,9,2033,470,2000,'',927,'机票927，换日期差价'],
    [2023,10,2990,1100,2000,'买鞋360,外出吃饭200,uber200,家具处理费70',1200,'车险1200'],
    [2023,11,2865,264,2000,'沙发1768,dyson380; 回国RMB11664(单独计算)',0,''],
    [2023,12,853,670,2000,'',2869,'圣地亚哥旅游12/24-12/30: Gas237,Food382,Hotel996,Tickets710'],
    // 2024
    [2024,1,1886,950,2000,'眼镜480,恒屹滑冰276',1889,'补交房产税1889'],
    [2024,2,4172,1050,2000,'window insert 1100,书柜610,沙发400,投影仪820,报税350',0,''],
    [2024,3,1051,720,2000,'',1425,'车险1425'],
    [2024,4,1585,720,2000,'',0,''],
    [2024,5,1416,670,2000,'车年费350,大美国饭卡200',1889,'补交房产税1889'],
    [2024,6,893,970,2000,'',0,''],
    [2024,7,1205,595,2000,'',1082,'房屋险1082'],
    [2024,8,981,909,2000,'',1372,'旅游开支1372'],
    [2024,9,2762,260,2000,'车轮胎1078,刹车油728,足球比赛150',0,''],
    [2024,10,1306,645,2000,'',900,'Dr.Chu 900'],
    [2024,11,2139,1303,2000,'白车刹车584,衣服500,发球器383,眼科90,Quest补缴80,刹车片70',5239,'武术课2230,父母机票1954,车险730,妇产科诊所325'],
    [2024,12,2438,629,2000,'',0,''],
    // 2025
    [2025,1,1100,390,2500,'',0,''],
    [2025,2,1337,1000,2500,'',3150,'恒屹bike480,父母签证370,功夫续费2300'],
    [2025,3,1062,880,2500,'24hour月费45',2240,'父母来美机票2240'],
    [2025,4,893,1400,2500,'',2107,'车险961,宜家家具746,车库门修理400'],
    [2025,5,1884,1410,2500,'24hour季度费78,新百伦鞋325,东北医院100',1463,'车年费347,oil change+smog 250,车库门控制器866'],
    [2025,6,770,930,2500,'',1313,'恒屹生日party1000,瑄瑄出生补缴313'],
    [2025,7,1013,1440,2500,'',4195,'恒屹preschool150,岳母机票1300,项链1039,房屋保险1188,灰车减震器518'],
    [2025,8,1549,1100,2500,'24hour年费300,书包108',5263,'儿子回国机票1514,餐桌759,side table 287,after school学费2990'],
    [2025,9,1032,1100,2500,'',2463,'儿子眼科1300,手机1123'],
    [2025,10,193,1530,2500,'耳机200',1889,'回国费用1889'],
    [2025,11,1290,1700,2500,'鞋137,电影61,老师贺卡200,羽绒服187,架子鼓300',3037,'父母机票1657,车险998,儿子眼镜382'],
    [2025,12,1532,890,2500,'田宁鞋170,岳母鞋78,小灰车电池230,airbnb320',0,''],
    // 2026
    [2026,1,1370,845,2500,'泰国菜/中式自助/德州牛排270',1015,'白车机油560,dealer诊断325,凤凰城机票130'],
    [2026,2,1260,1600,2500,'衣服140,广式早茶170,年费95,美华恒屹衣服140',1100,'白车修理300,恒屹功夫比赛800'],
    [2026,3,904,1300,2500,'衣服234',8407,'车险1557,Tesla定金250,Tesla down payment 6000,refinance appraisal 600,恒屹学费630'],
  ];

  history.forEach(row => sheet.appendRow(row));
  Logger.log('导入完成：' + history.length + ' 条记录');
}

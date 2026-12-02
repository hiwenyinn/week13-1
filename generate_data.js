const XLSX = require('xlsx');
const path = require('path');

// Seeded pseudo-random generator for reproducible realistic data
let seed = 20250101;
function rand() {
  seed = (seed * 1664525 + 1013904223) % 4294967296;
  return seed / 4294967296;
}
function randInt(min, max) {
  return Math.floor(rand() * (max - min + 1)) + min;
}
function pick(arr) {
  return arr[Math.floor(rand() * arr.length)];
}

// ==========================================
// 1. Generate demo.xlsx (海運貨櫃物流大數據)
// ==========================================
const ports = [
  { '港口代碼': 'KHH', '港口名稱': '高雄港', '國家/地區': '台灣', '泊位數量': 26, '平均裝卸效率(TEU/小時)': 36, '基本港務費(USD)': 4200 },
  { '港口代碼': 'KEL', '港口名稱': '基隆港', '國家/地區': '台灣', '泊位數量': 14, '平均裝卸效率(TEU/小時)': 28, '基本港務費(USD)': 3600 },
  { '港口代碼': 'TXG', '港口名稱': '台中港', '國家/地區': '台灣', '泊位數量': 16, '平均裝卸效率(TEU/小時)': 30, '基本港務費(USD)': 3500 },
  { '港口代碼': 'SIN', '港口名稱': '新加坡港', '國家/地區': '新加坡', '泊位數量': 65, '平均裝卸效率(TEU/小時)': 45, '基本港務費(USD)': 6800 },
  { '港口代碼': 'SHA', '港口名稱': '上海港', '國家/地區': '中國', '泊位數量': 58, '平均裝卸效率(TEU/小時)': 44, '基本港務費(USD)': 6100 },
  { '港口代碼': 'PUS', '港口名稱': '釜山港', '國家/地區': '南韓', '泊位數量': 42, '平均裝卸效率(TEU/小時)': 39, '基本港務費(USD)': 5200 },
  { '港口代碼': 'LAX', '港口名稱': '洛杉磯港', '國家/地區': '美國', '泊位數量': 35, '平均裝卸效率(TEU/小時)': 31, '基本港務費(USD)': 7900 },
  { '港口代碼': 'RTM', '港口名稱': '鹿特丹港', '國家/地區': '荷蘭', '泊位數量': 48, '平均裝卸效率(TEU/小時)': 38, '基本港務費(USD)': 7400 }
];

const vessels = [
  { '船舶編號': 'V001', '船名': '長榮海運-長輝輪', '船型': '超大型貨櫃船(ULCV)', '載箱量(TEU)': 20000, '船齡(年)': 4, '所屬航商': '長榮海運' },
  { '船舶編號': 'V002', '船名': '陽明海運-陽明輪', '船型': '大型貨櫃船', '載箱量(TEU)': 14000, '船齡(年)': 6, '所屬航商': '陽明海運' },
  { '船舶編號': 'V003', '船名': '萬海航運-萬春輪', '船型': '巴拿馬極限型', '載箱量(TEU)': 4500, '船齡(年)': 8, '所屬航商': '萬海航運' },
  { '船舶編號': 'V004', '船名': '馬士基-北極星號', '船型': '超大型貨櫃船(ULCV)', '載箱量(TEU)': 18000, '船齡(年)': 5, '所屬航商': '馬士基' },
  { '船舶編號': 'V005', '船名': '達飛-凱旋輪', '船型': '大型貨櫃船', '載箱量(TEU)': 15000, '船齡(年)': 3, '所屬航商': '達飛海運' },
  { '船舶編號': 'V006', '船名': '長榮海運-長華輪', '船型': '支線型貨櫃船', '載箱量(TEU)': 2800, '船齡(年)': 11, '所屬航商': '長榮海運' }
];

const containerTypes = ['20呎標準櫃', '40呎標準櫃', '40呎高櫃', '冷凍冷藏櫃', '開頂特種櫃'];
const cargoCategories = ['電子零組件', '機械設備', '紡織成衣', '生鮮農產', '化工原料', '汽車零配件'];
const customsStatuses = ['已放行', '已放行', '已放行', '已放行', '查驗中', '補件待審'];

const orders = [];
const exceptions = [];
let excCounter = 1;

for (let i = 1; i <= 72; i++) {
  const month = ((i - 1) % 12) + 1;
  const day = randInt(1, 28);
  const dateStr = `2025-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  const origin = pick(ports.slice(0, 3)); // 台灣主要出口港: KHH, KEL, TXG
  const dest = pick(ports.slice(3));      // 國際主要目的港
  const vessel = pick(vessels);
  const cType = pick(containerTypes);
  const cargo = pick(cargoCategories);
  const teu = randInt(2, 45);
  const baseRate = dest['港口代碼'] === 'LAX' || dest['港口代碼'] === 'RTM' ? randInt(2200, 3800) : randInt(650, 1500);
  const freight = teu * baseRate;
  const delay = rand() < 0.32 ? randInt(1, 7) : 0;
  const status = delay > 3 ? pick(['查驗中', '補件待審', '已放行']) : '已放行';
  const orderId = `ORD-2025-${String(i).padStart(4, '0')}`;

  orders.push({
    '訂單編號': orderId,
    '航次日期': dateStr,
    '起運港代碼': origin['港口代碼'],
    '目的港代碼': dest['港口代碼'],
    '船舶編號': vessel['船舶編號'],
    '貨櫃類型': cType,
    '貨櫃數量(TEU)': teu,
    '運費總額(USD)': freight,
    '延誤天數': delay,
    '貨物類別': cargo,
    '通關狀態': status
  });

  if (delay > 0) {
    const excTypes = ['港口擁堵', '海關查驗', '天候海象惡劣', '文件申報異常', '碼頭設備維修'];
    exceptions.push({
      '事件編號': `EXC-${String(excCounter++).padStart(3, '0')}`,
      '訂單編號': orderId,
      '事件類型': pick(excTypes),
      '影響天數': delay,
      '額外成本(USD)': delay * randInt(180, 450)
    });
  }
}

const wbDemo = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wbDemo, XLSX.utils.json_to_sheet(ports), '港口主檔');
XLSX.utils.book_append_sheet(wbDemo, XLSX.utils.json_to_sheet(vessels), '船舶主檔');
XLSX.utils.book_append_sheet(wbDemo, XLSX.utils.json_to_sheet(orders), '航運訂單明細');
XLSX.utils.book_append_sheet(wbDemo, XLSX.utils.json_to_sheet(exceptions), '異常事件紀錄');
XLSX.writeFile(wbDemo, path.join(__dirname, 'demo.xlsx'));
console.log('Generated demo.xlsx successfully.');

// ==========================================
// 2. Generate ex.xlsx (亞太冷鏈與特種貨櫃營運練習檔)
// ==========================================
const routes = [
  { '航線代碼': 'R-AP1', '航線名稱': '台灣-日本關東冷鏈線', '航程天數': 4, '標準燃油消耗(噸)': 120 },
  { '航線代碼': 'R-AP2', '航線名稱': '台灣-新加坡東南亞線', '航程天數': 6, '標準燃油消耗(噸)': 185 },
  { '航線代碼': 'R-AP3', '航線名稱': '台灣-華南華東快線', '航程天數': 2, '標準燃油消耗(噸)': 65 },
  { '航線代碼': 'R-AP4', '航線名稱': '台灣-澳洲雪梨生鮮線', '航程天數': 12, '標準燃油消耗(噸)': 360 }
];

const tempGrades = ['超低溫(-25°C)', '標準冷藏(2°C~8°C)', '恆溫(15°C)', '一般乾櫃'];
const records = [];
for (let i = 1; i <= 60; i++) {
  const month = ((i - 1) % 12) + 1;
  const day = randInt(1, 28);
  const route = pick(routes);
  const temp = pick(tempGrades);
  const teu = randInt(5, 35);
  const fuel = Math.round(route['標準燃油消耗(噸)'] * (0.9 + rand() * 0.25));
  const onTime = rand() < 0.78 ? '準點' : '延誤';
  const ratePerTeu = temp.includes('超低溫') ? randInt(2100, 2900) : temp.includes('冷藏') ? randInt(1500, 2100) : randInt(750, 1300);
  const satisfaction = onTime === '準點' ? randInt(4, 5) : randInt(2, 4);

  records.push({
    '紀錄編號': `REC-${String(i).padStart(4, '0')}`,
    '發貨日期': `2025-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
    '航線代碼': route['航線代碼'],
    '貨櫃溫控等級': temp,
    '貨量(TEU)': teu,
    '實際燃油(噸)': fuel,
    '準點狀況': onTime,
    '運價(USD/TEU)': ratePerTeu,
    '客戶滿意度(1-5)': satisfaction
  });
}

const congestion = [];
const portNames = ['高雄港', '東京港', '新加坡港', '上海港', '雪梨港'];
for (let m = 1; m <= 12; m++) {
  const pName = pick(portNames);
  const waitHours = randInt(6, 42);
  congestion.push({
    '月份': `2025-${String(m).padStart(2, '0')}`,
    '港口名稱': pName,
    '平均等泊時間(小時)': waitHours,
    '擁堵等級': waitHours > 28 ? '高度擁堵' : waitHours > 16 ? '中度擁堵' : '順暢'
  });
}

const wbEx = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wbEx, XLSX.utils.json_to_sheet(routes), '航線基本資料');
XLSX.utils.book_append_sheet(wbEx, XLSX.utils.json_to_sheet(records), '貨櫃運輸紀錄');
XLSX.utils.book_append_sheet(wbEx, XLSX.utils.json_to_sheet(congestion), '港口擁堵指數');
XLSX.writeFile(wbEx, path.join(__dirname, 'ex.xlsx'));
console.log('Generated ex.xlsx successfully.');

const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType,
  PageBreak, Footer, Header, PageNumber, NumberFormat, ImageRun
} = require('docx');

const FONT = 'Microsoft JhengHei';
const MONO = 'Consolas';

function p(text, opts = {}) {
  return new Paragraph({
    spacing: { after: opts.after ?? 140, line: 320 },
    alignment: opts.align ?? AlignmentType.LEFT,
    pageBreakBefore: opts.pageBreakBefore ?? false,
    children: [
      new TextRun({
        text,
        font: opts.font ?? FONT,
        size: opts.size ?? 22, // 11pt
        bold: opts.bold ?? false,
        color: opts.color ?? '1E293B'
      })
    ]
  });
}

function h1(text, pageBreak = true) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    pageBreakBefore: pageBreak,
    spacing: { before: 120, after: 200 },
    children: [
      new TextRun({ text, font: FONT, size: 32, bold: true, color: '0F172A' })
    ]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 200, after: 120 },
    children: [
      new TextRun({ text, font: FONT, size: 26, bold: true, color: '0369A1' })
    ]
  });
}

function framedBox(title, lines) {
  const cellChildren = [
    new Paragraph({
      spacing: { after: 80 },
      children: [new TextRun({ text: `【${title}】`, font: FONT, size: 21, bold: true, color: '0369A1' })]
    }),
    ...lines.map(line => new Paragraph({
      spacing: { after: 40, line: 260 },
      children: [new TextRun({ text: line, font: MONO, size: 19, color: '0F172A' })]
    }))
  ];

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 12, color: '0284C7' },
              bottom: { style: BorderStyle.SINGLE, size: 12, color: '0284C7' },
              left: { style: BorderStyle.SINGLE, size: 24, color: '0284C7' },
              right: { style: BorderStyle.SINGLE, size: 12, color: '0284C7' }
            },
            margins: { top: 140, bottom: 140, left: 180, right: 180 },
            children: cellChildren
          })
        ]
      })
    ]
  });
}

function addImage(imgPath, caption) {
  if (!fs.existsSync(imgPath)) {
    return [p(`[圖片遺失: ${imgPath}]`, { color: 'DC2626' })];
  }
  const buf = fs.readFileSync(imgPath);
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 80 },
      children: [
        new ImageRun({
          data: buf,
          transformation: { width: 560, height: 320 }
        })
      ]
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 180 },
      children: [new TextRun({ text: caption, font: FONT, size: 20, bold: true, color: '475569' })]
    })
  ];
}

const shot1 = 'C:\\Users\\user\\.gemini\\antigravity\\brain\\43c5226c-e39e-436d-b904-04a5ec0263bd\\browser_sandbox\\screenshots\\step_6_shot_1.png';
const shot2 = 'C:\\Users\\user\\.gemini\\antigravity\\brain\\43c5226c-e39e-436d-b904-04a5ec0263bd\\browser_sandbox\\screenshots\\step_10_shot_1.png';
const shot3 = 'C:\\Users\\user\\.gemini\\antigravity\\brain\\39553aef-7840-4e4b-8906-9be373757250\\browser_evidence\\43c5226c-e39e-436d-b904-04a5ec0263bd\\final_step_16.png';

const doc = new Document({
  sections: [
    // Cover Page Section (No Page Number)
    {
      properties: { page: { margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
      children: [
        new Paragraph({ spacing: { before: 2200 } }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 240 },
          children: [new TextRun({ text: 'AI Agent 應用於航港物流產業', font: FONT, size: 48, bold: true, color: '0F172A' })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 400 },
          children: [new TextRun({ text: '基礎大數據分析與數位儀表板操作教學手冊', font: FONT, size: 40, bold: true, color: '0284C7' })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 1200 },
          children: [new TextRun({ text: '適用對象：航運行政人員 AI 初學者', font: FONT, size: 26, color: '475569' })]
        }),
        p('開發與執行環境：Windows 11 + Node.js + HTML5 + CSS3 + JavaScript + MS Excel', { align: AlignmentType.CENTER, size: 22 }),
        p('示範檔案：demo.xlsx / index.htm ｜ 練習檔案：ex.xlsx / index2.html ｜ 自動化腳本：run.bat', { align: AlignmentType.CENTER, size: 20, color: '64748B' }),
        p('編撰日期：2026 年 12 月', { align: AlignmentType.CENTER, size: 22, bold: true })
      ]
    },
    // Main Content Section (With Page Numbers)
    {
      properties: {
        page: {
          pageNumbers: { start: 1, formatType: NumberFormat.DECIMAL },
          margin: { top: 1200, bottom: 1200, left: 1200, right: 1200 }
        }
      },
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: 'AI Agent 航港物流大數據分析操作教學手冊', font: FONT, size: 18, color: '94A3B8' })]
            })
          ]
        })
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({ text: '第 ', font: FONT, size: 18, color: '64748B' }),
                new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, color: '64748B' }),
                new TextRun({ text: ' 頁 / 共 ', font: FONT, size: 18, color: '64748B' }),
                new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 18, color: '64748B' }),
                new TextRun({ text: ' 頁', font: FONT, size: 18, color: '64748B' })
              ]
            })
          ]
        })
      },
      children: [
        // 章節目錄
        h1('章節目錄', false),
        p('第 1 章　認識 AI Agent 與航港物流大數據分析基礎常識 .......................................... 2'),
        p('第 2 章　開發與操作環境安裝及佈署說明 (初學者指南) .......................................... 3'),
        p('第 3 章　情境案例與多工作表資料結構設計 (demo.xlsx) ........................................ 4'),
        p('第 4 章　AI Agent 提示詞撰寫技巧與完整範本 ..................................................... 5'),
        p('第 5 章　線上航港大數據數位儀表板實作與操作 (index.htm) ................................... 6'),
        p('第 6 章　進階練習專題：亞太冷鏈營運分析 (ex.xlsx & index2.html) ....................... 8'),
        p('第 7 章　參考資料與延伸閱讀 ........................................................................... 9'),

        // 圖表目錄
        h2('圖表目錄'),
        p('圖 1　index.htm 載入 demo.xlsx 後之 AI 資料識別與數位儀表板畫面 ...................... 6'),
        p('圖 2　index.htm 調整「起運港篩選」為高雄港 (KHH) 後之動態更新結果 ............... 7'),
        p('圖 3　index2.html 載入 ex.xlsx 後之亞太冷鏈營運分析儀表板畫面 ......................... 8'),

        // 第 1 章
        h1('第 1 章　認識 AI Agent 與航港物流大數據分析基礎常識', true),
        h2('1.1 什麼是 AI Agent（人工智慧代理人）？'),
        p('對於航運與物流行政人員而言，傳統的聊天機器人（如網頁版對話視窗）只能「回答問題」，您仍需手動複製程式碼、建立檔案、開啟終端機執行。而現代的 AI Agent 工具（例如 OpenAI Codex、Google Gemini CLI / Antigravity 等）則具備「自主執行任務」的能力：'),
        p('• 讀寫本機檔案：能直接讀取您的 Excel 資料檔，並自動撰寫 HTML、CSS、JavaScript 與批次檔。'),
        p('• 執行系統指令：能協助您安裝套件、啟動本機網站伺服器並進行測試驗證。'),
        p('• 迭代修正：當網頁出現錯誤時，AI Agent 能自行檢查並修復問題。'),
        h2('1.2 航港物流產業大數據分析必備常識'),
        p('在進行航港大數據分析前，行政人員需掌握以下核心指標與業務邏輯：'),
        p('1. TEU (Twenty-foot Equivalent Unit)：20 呎標準貨櫃單位，是衡量貨櫃船運力與港口吞吐量的國際標準。'),
        p('2. 港口裝卸效率 (TEU/小時)：橋式起重機每小時可裝卸的貨櫃數，直接影響船舶在港停留時間。'),
        p('3. 準點率與延誤天數：航運最重視船期準點率；延誤常引發「滯港費 (Demurrage)」與「額外倉儲成本」。'),
        p('4. 關聯式資料概念：實務上資料不會全塞在同一張表，而是拆分為「主檔（港口、船舶）」與「交易明細（訂單、異常事件）」，透過代碼（如港口代碼 KHH）彼此關聯。'),

        // 第 2 章
        h1('第 2 章　開發與操作環境安裝及佈署說明 (初學者指南)', true),
        h2('2.1 Windows 11 環境準備'),
        p('本教學採用最輕量、免安裝資料庫的純前端 + Node.js 靜態伺服器架構：'),
        p('1. 安裝 Node.js：前往官網 (https://nodejs.org/) 下載 LTS 長期支援版本並依預設步驟安裝。'),
        p('2. 驗證安裝：開啟 Windows「命令提示字元 (CMD)」或「PowerShell」，輸入以下指令確認版本：'),
        framedBox('指令：檢查 Node.js 版本', [
          'node -v',
          'npm -v'
        ]),
        h2('2.2 使用 run.bat 自動啟動與關閉網站'),
        p('為方便初學者操作，我們已建立 run.bat 自動化腳本，同時相容於 CMD 與 PowerShell 環境。您只需雙擊 run.bat，或在終端機輸入以下指令：'),
        framedBox('指令：啟動與關閉本機網站伺服器 (CMD / PowerShell 皆適用)', [
          '.\\run.bat          (開啟互動式選單)',
          '.\\run.bat start    (直接背景啟動 Port 8080 伺服器並開啟 index.htm)',
          '.\\run.bat stop     (直接關閉 Port 8080 伺服器，釋放系統資源)'
        ]),

        // 第 3 章
        h1('第 3 章　情境案例與多工作表資料結構設計 (demo.xlsx)', true),
        h2('3.1 情境故事：海運公司年度營運檢討'),
        p('小陳是台灣某海運公司的航運行政專員，年底主管要求整理 2025 全年度從台灣（高雄港、基隆港、台中港）出口至國際各大港口的 72 筆貨櫃訂單，找出「延誤率最高的航線」、「異常事件衍生的額外成本」，並評估「若明年運費調漲 10%~20% 對總營收的影響」。'),
        h2('3.2 多工作表關聯結構說明'),
        p('我們以 Excel 檔案 demo.xlsx 內的 4 張工作表模擬關聯式資料庫 (SQL Tables)：'),
        p('• 工作表 1【港口主檔】：主鍵為「港口代碼」(如 KHH 高雄港、LAX 洛杉磯港)，記錄泊位數量與裝卸效率。'),
        p('• 工作表 2【船舶主檔】：主鍵為「船舶編號」(如 V001)，記錄船名、船型、載箱量(TEU)與船齡。'),
        p('• 工作表 3【航運訂單明細】：核心交易表，透過「起運港代碼」、「目的港代碼」關聯港口主檔，透過「船舶編號」關聯船舶主檔，並記錄貨櫃類型、TEU、運費總額與延誤天數。'),
        p('• 工作表 4【異常事件紀錄】：透過「訂單編號」關聯訂單明細，記錄港口擁堵、海關查驗等事件類型與額外成本(USD)。'),

        // 第 4 章
        h1('第 4 章　AI Agent 提示詞撰寫技巧與完整範本', true),
        h2('4.1 給初學者的提示詞 (Prompt) 撰寫公式'),
        p('要讓 AI Agent 一次產出高品質的大數據分析網頁，提示詞應包含四個要素：「角色設定」、「資料結構說明」、「互動功能需求」、「視覺與技術規範」。'),
        h2('4.2 完整提示詞範本 (可直接複製使用)'),
        framedBox('提示詞範本：航港物流大數據分析數位儀表板 (index.htm)', [
          '請擔任資深航港物流大數據分析師與前端工程師，為我建立一個單頁式互動網頁 index.htm。',
          '1. 資料來源：請使用 SheetJS (xlsx.full.min.js) 讀取繁體中文 Excel 檔 demo.xlsx，',
          '   該檔案包含 4 張工作表：港口主檔、船舶主檔、航運訂單明細、異常事件紀錄。',
          '2. 支援「手動上傳檔案」與「一鍵載入 demo.xlsx」按鈕，載入後需自動解析並顯示各工作表欄位。',
          '3. 提供「AI 航港大數據分析建議」區塊，自動計算整體延誤率、最高風險目的港與異常總成本。',
          '4. 設計「參數調控區」：包含起運港、目的港、貨物類別下拉選單，以及「延誤天數門檻」與',
          '   「模擬運費調整 (%)」滑桿，調整時需即時連動更新 KPI 卡片與 4 張 Chart.js 圖表。'
        ]),

        // 第 5 章
        h1('第 5 章　線上航港大數據數位儀表板實作與操作 (index.htm)', true),
        h2('5.1 載入資料與 AI 自動診斷'),
        p('執行 run.bat 啟動伺服器後，瀏覽器會自動開啟 http://localhost:8080/index.htm。點擊右上角「一鍵載入 demo.xlsx」（或自行選擇檔案上傳），系統會立即解析繁體中文欄位並顯示 72 筆訂單、總貨櫃量 1,575 TEU 與模擬總營收 $2,563,082 USD。'),
        ...addImage(shot1, '圖 1　index.htm 載入 demo.xlsx 後之 AI 資料識別與數位儀表板畫面'),
        h2('5.2 數位儀表板參數調控實測'),
        p('當我們將「起運港篩選」切換為「KHH - 高雄港」時，儀表板會即時重新計算：篩選訂單數更新為 26 筆（佔 36.1%）、總貨量 582 TEU、平均延誤天數降為 0.62 天，所有圖表與下方訂單明細表皆同步更新。'),
        ...addImage(shot2, '圖 2　index.htm 調整「起運港篩選」為高雄港 (KHH) 後之動態更新結果'),

        // 第 6 章
        h1('第 6 章　進階練習專題：亞太冷鏈營運分析 (ex.xlsx & index2.html)', true),
        h2('6.1 練習題情境與資料集說明'),
        p('為讓初學者能舉一反三，我們準備了第二份練習檔 ex.xlsx，主題為「亞太冷鏈與特種貨櫃營運分析」，包含「航線基本資料」、「貨櫃運輸紀錄」(60 筆) 與「港口擁堵指數」三張工作表。'),
        h2('6.2 練習用參考提示詞'),
        framedBox('參考提示詞：亞太冷鏈營運分析儀表板 (index2.html)', [
          '請參考 index.htm 的架構，為練習檔 ex.xlsx 建立另一個互動式網頁 index2.html。',
          '需讀取「航線基本資料」、「貨櫃運輸紀錄」、「港口擁堵指數」，並提供航線、溫控等級、',
          '準點狀況篩選，以及「模擬燃油單價 (USD/噸)」與「最低客戶滿意度」滑桿，',
          '即時計算預估總運費營收與模擬燃油總成本。'
        ]),
        h2('6.3 練習網頁執行結果'),
        p('開啟 http://localhost:8080/index2.html 並載入 ex.xlsx，即可看到 60 筆冷鏈運輸紀錄、總貨量 1,147 TEU、預估總運費營收 $1,767,379 USD 與模擬燃油成本 $6,432,000 USD。'),
        ...addImage(shot3, '圖 3　index2.html 載入 ex.xlsx 後之亞太冷鏈營運分析儀表板畫面'),

        // 第 7 章
        h1('第 7 章　參考資料與延伸閱讀', true),
        p('1. SheetJS Community Edition 官方文件（Excel 前端解析技術）：https://docs.sheetjs.com/'),
        p('2. Chart.js 官方文件（互動式網頁圖表繪製）：https://www.chartjs.org/docs/latest/'),
        p('3. Node.js 官方網站（Windows 11 執行環境）：https://nodejs.org/'),
        p('4. UNCTAD (2024). Review of Maritime Transport — 航港物流與貨櫃運輸指標定義參考。')
      ]
    }
  ]
});

Packer.toBuffer(doc).then((buffer) => {
  const outPath = path.join(__dirname, '航港物流AI大數據分析操作教學手冊.docx');
  fs.writeFileSync(outPath, buffer);
  console.log('Generated Word document:', outPath);
});

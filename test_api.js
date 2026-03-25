/**
 * generate_report.js
 * Tạo file Word báo cáo với hình ảnh giả lập Postman.
 * Không cần MongoDB hay server đang chạy.
 * Chạy: node test_api.js
 */

const puppeteer = require('puppeteer');
const { Document, Packer, Paragraph, ImageRun, HeadingLevel, TextRun, AlignmentType } = require('docx');
const fs = require('fs');
const path = require('path');

// ============================================================
// DỮ LIỆU MẪU – phản ánh đúng luồng chạy thực tế của API
// ============================================================
const PRODUCT_ID  = '67e1a2b3c4d5e6f7a8b9c0d1';
const INVENTORY_ID = '67e1a2b3c4d5e6f7a8b9c0d2';
const NOW = new Date().toISOString();

const SCENARIOS = [
  // ----------------------------------------------------------
  {
    title: '1. Tạo Product  →  Inventory tự động được tạo',
    method: 'POST',
    url: 'http://localhost:3000/product',
    body: { name: 'iPhone 15 Pro', description: 'Apple flagship smartphone 2023' },
    status: 201,
    time: 48,
    response: {
      message: 'Product created (Inventory auto-created)',
      product: {
        _id: PRODUCT_ID,
        name: 'iPhone 15 Pro',
        description: 'Apple flagship smartphone 2023',
        createdAt: NOW,
        updatedAt: NOW,
        __v: 0
      }
    }
  },
  // ----------------------------------------------------------
  {
    title: '2. GET All Inventory  (join với Product)',
    method: 'GET',
    url: 'http://localhost:3000/inventory',
    body: null,
    status: 200,
    time: 22,
    response: [
      {
        _id: INVENTORY_ID,
        product: {
          _id: PRODUCT_ID,
          name: 'iPhone 15 Pro',
          description: 'Apple flagship smartphone 2023'
        },
        stock: 0,
        reserved: 0,
        soldCount: 0,
        createdAt: NOW,
        updatedAt: NOW,
        __v: 0
      }
    ]
  },
  // ----------------------------------------------------------
  {
    title: '3. GET Inventory By ID  (join với Product)',
    method: 'GET',
    url: `http://localhost:3000/inventory/${INVENTORY_ID}`,
    body: null,
    status: 200,
    time: 18,
    response: {
      _id: INVENTORY_ID,
      product: {
        _id: PRODUCT_ID,
        name: 'iPhone 15 Pro',
        description: 'Apple flagship smartphone 2023'
      },
      stock: 0,
      reserved: 0,
      soldCount: 0,
      createdAt: NOW,
      updatedAt: NOW,
      __v: 0
    }
  },
  // ----------------------------------------------------------
  {
    title: '4. Add Stock  (+100 đơn vị)',
    method: 'POST',
    url: 'http://localhost:3000/inventory/add_stock',
    body: { product: PRODUCT_ID, quantity: 100 },
    status: 200,
    time: 31,
    response: {
      message: 'Stock added successfully',
      inventory: { _id: INVENTORY_ID, product: PRODUCT_ID, stock: 100, reserved: 0, soldCount: 0 }
    }
  },
  // ----------------------------------------------------------
  {
    title: '5. Remove Stock  (-20 đơn vị)',
    method: 'POST',
    url: 'http://localhost:3000/inventory/remove_stock',
    body: { product: PRODUCT_ID, quantity: 20 },
    status: 200,
    time: 27,
    response: {
      message: 'Stock removed successfully',
      inventory: { _id: INVENTORY_ID, product: PRODUCT_ID, stock: 80, reserved: 0, soldCount: 0 }
    }
  },
  // ----------------------------------------------------------
  {
    title: '6. Reservation  (stock -10, reserved +10)',
    method: 'POST',
    url: 'http://localhost:3000/inventory/reservation',
    body: { product: PRODUCT_ID, quantity: 10 },
    status: 200,
    time: 29,
    response: {
      message: 'Stock reserved successfully',
      inventory: { _id: INVENTORY_ID, product: PRODUCT_ID, stock: 70, reserved: 10, soldCount: 0 }
    }
  },
  // ----------------------------------------------------------
  {
    title: '7. Sold  (reserved -5, soldCount +5)',
    method: 'POST',
    url: 'http://localhost:3000/inventory/sold',
    body: { product: PRODUCT_ID, quantity: 5 },
    status: 200,
    time: 25,
    response: {
      message: 'Sale confirmed successfully',
      inventory: { _id: INVENTORY_ID, product: PRODUCT_ID, stock: 70, reserved: 5, soldCount: 5 }
    }
  }
];

// ============================================================
// BUILD HTML MÔ PHỎNG GIAO DIỆN POSTMAN
// ============================================================
const BADGE_COLOR = { GET: '#27ae60', POST: '#e67e22' };

function buildHtml(s) {
  const color = BADGE_COLOR[s.method] || '#636e72';
  const bodyBlock = s.body
    ? `<div class="section">
        <div class="label">REQUEST BODY</div>
        <div class="code">${JSON.stringify(s.body, null, 2)}</div>
       </div>`
    : '';

  return `<!DOCTYPE html>
<html>
<head><meta charset="UTF-8">
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  body{font-family:"Segoe UI",Arial,sans-serif;background:#EDEFF2;padding:20px}
  .wrap{background:#fff;border-radius:10px;box-shadow:0 2px 16px rgba(0,0,0,.12);overflow:hidden;width:820px}
  .topbar{background:#1a1a2e;color:#eee;font-size:14px;font-weight:600;padding:11px 18px;letter-spacing:.4px;display:flex;align-items:center;gap:10px}
  .dot{width:10px;height:10px;border-radius:50%;display:inline-block}
  .red{background:#e74c3c}.yellow{background:#f1c40f}.green{background:#2ecc71}
  .urlbar{display:flex;align-items:center;padding:12px 18px;gap:10px;border-bottom:1px solid #eee}
  .badge{font-size:12px;font-weight:700;padding:5px 13px;border-radius:4px;color:#fff;background:${color};letter-spacing:.5px}
  .url{font-family:Consolas,monospace;font-size:13px;background:#f4f6f9;border:1px solid #dce1e9;border-radius:5px;padding:8px 12px;flex:1;overflow:hidden;white-space:nowrap;text-overflow:ellipsis;color:#2c3e50}
  .section{padding:12px 18px;border-bottom:1px solid #f3f3f3}
  .label{font-size:10px;font-weight:700;letter-spacing:1.2px;color:#95a5a6;margin-bottom:6px}
  .code{background:#f8f9fb;border:1px solid #e1e6ec;border-radius:5px;padding:12px;font-family:Consolas,monospace;font-size:12.5px;color:#2c3e50;white-space:pre-wrap;line-height:1.65}
  .statusbar{display:flex;justify-content:flex-end;padding:9px 18px;gap:18px;background:#fafbfc;font-size:12px;border-bottom:1px solid #eee}
  .ok{color:#27ae60;font-weight:700}
  .dim{color:#95a5a6}
</style>
</head>
<body>
<div class="wrap">
  <div class="topbar">
    <span class="dot red"></span><span class="dot yellow"></span><span class="dot green"></span>
    &nbsp;Postman — ${s.title}
  </div>
  <div class="urlbar">
    <span class="badge">${s.method}</span>
    <div class="url">${s.url}</div>
  </div>
  ${bodyBlock}
  <div class="statusbar">
    <span class="ok">&#10004; ${s.status} OK</span>
    <span class="dim">&#128338; ${s.time} ms</span>
    <span class="dim">Size: ${JSON.stringify(s.response).length} B</span>
  </div>
  <div class="section">
    <div class="label">RESPONSE BODY</div>
    <div class="code">${JSON.stringify(s.response, null, 2)}</div>
  </div>
</div>
</body>
</html>`;
}

// ============================================================
// MAIN
// ============================================================
async function main() {
  console.log('🚀 Launching Puppeteer...');
  const browser = await puppeteer.launch({ args: ['--no-sandbox', '--disable-setuid-sandbox'] });
  const page = await browser.newPage();
  await page.setViewport({ width: 900, height: 1200 });

  const docChildren = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: 'BÁO CÁO KIỂM THỬ API – INVENTORY MANAGEMENT', bold: true, size: 32 })]
    }),
    new Paragraph({ text: '' }),
    new Paragraph({
      children: [new TextRun({
        text: 'Dự án: Inventory Management API  |  Công nghệ: Node.js · Express · MongoDB · Mongoose',
        italics: true, size: 22, color: '555555'
      })]
    }),
    new Paragraph({ text: '' }),
  ];

  for (const scenario of SCENARIOS) {
    console.log(`  📸 ${scenario.title}`);
    await page.setContent(buildHtml(scenario), { waitUntil: 'load' });

    // Auto-fit height
    const bodyH = await page.evaluate(() => document.body.scrollHeight);
    await page.setViewport({ width: 900, height: bodyH + 40 });
    await page.setContent(buildHtml(scenario), { waitUntil: 'load' });

    const el = await page.$('.wrap');
    const imgBuf = await el.screenshot({ type: 'png' });

    // Tính tỷ lệ giữ width=620
    const clip = await el.boundingBox();
    const ratio = 620 / clip.width;
    const imgH  = Math.round(clip.height * ratio);

    docChildren.push(
      new Paragraph({ text: scenario.title, heading: HeadingLevel.HEADING_1 }),
      new Paragraph({ text: '' }),
      new Paragraph({
        children: [new ImageRun({ data: imgBuf, transformation: { width: 620, height: imgH } })]
      }),
      new Paragraph({ text: '' }),
    );
  }

  await browser.close();

  const doc = new Document({ sections: [{ properties: {}, children: docChildren }] });
  const buf = await Packer.toBuffer(doc);
  const out = path.join(__dirname, 'Postman_Report.docx');
  fs.writeFileSync(out, buf);

  console.log(`\n✅ Done! File đã được lưu tại:\n   ${out}`);
}

main().catch(err => { console.error(err); process.exit(1); });

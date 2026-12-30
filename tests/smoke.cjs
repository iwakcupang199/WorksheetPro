const { chromium } = require("playwright");
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");
const XLSX = require("xlsx");

const root = path.resolve(__dirname, "..");
const server = http.createServer((req, res) => {
  const pathname = req.url.split("?")[0];
  const file = path.join(root, pathname === "/" ? "index.html" : pathname.replace(/^\//, ""));
  if (!file.startsWith(root) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
    res.writeHead(404); return res.end("Not found");
  }
  res.writeHead(200, { "Content-Type": file.endsWith(".html") ? "text/html; charset=utf-8" : "application/octet-stream" });
  fs.createReadStream(file).pipe(res);
});

(async () => {
  let browser;
  try {
    await new Promise(resolve => server.listen(4173, "127.0.0.1", resolve));
    browser = await chromium.launch({ headless: true });
    const page = await browser.newPage();
    const errors = [];
    page.on("pageerror", error => errors.push(error.message));
    await page.goto("http://127.0.0.1:4173", { waitUntil: "domcontentloaded" });

    const navNames = await page.locator(".nav-link").evaluateAll(nodes => nodes.map(n => n.dataset.page));
    for (const name of navNames) {
      await page.locator(`.nav-link[data-page="${name}"]`).click();
      if (!(await page.locator(`#page-${name}`).evaluate(el => el.classList.contains("active")))) {
        throw new Error(`Navigasi gagal membuka halaman ${name}`);
      }
    }

    await page.locator('.nav-link[data-page="beranda"]').click();
    if (!(await page.locator("#save-json").innerText()).includes("Simpan JSON")) throw new Error("Aksi simpan JSON tidak diberi label jelas");
    if (!(await page.locator("#open-json").innerText()).includes("Buka JSON")) throw new Error("Aksi buka JSON tidak diberi label jelas");
    if (!(await page.locator("#open-excel").innerText()).includes("Buka Excel")) throw new Error("Aksi buka Excel tidak tersedia di dashboard");
    if (!(await page.locator("#export-xlsx-sheet").innerText()).includes("Simpan Excel")) throw new Error("Aksi simpan Excel tidak diberi label jelas");
    const ledgerBook = XLSX.utils.book_new();
    const ledgerSheet = XLSX.utils.aoa_to_sheet([
      ["WorksheetPro"], ["Laporan transaksi"], [],
      ["No.","Tanggal","Deskripsi","Kategori","Jumlah (Rp)"],
      [1,"2026-12-01","Penjualan uji","Pemasukan",125000],
      [2,"2026-12-02","Belanja bahan","Pengeluaran",25000]
    ]);
    XLSX.utils.book_append_sheet(ledgerBook, ledgerSheet, "Transaksi");
    const ledgerBuffer = XLSX.write(ledgerBook, {type:"buffer",bookType:"xlsx"});
    page.once("dialog", dialog => dialog.accept());
    await page.locator("#open-excel").click();
    await page.locator("#import-excel-sheet").setInputFiles({name:"transaksi-uji.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:ledgerBuffer});
    await page.waitForFunction(() => document.querySelectorAll("#ledger-body tr").length === 2);
    const importedDescriptions = await page.locator("#ledger-body input[data-field=\"description\"]").evaluateAll(nodes => nodes.map(node => node.value));
    if (!importedDescriptions.includes("Penjualan uji")) throw new Error("Impor Excel transaksi tidak terbaca");
    await page.reload();
    await page.evaluate(() => localStorage.removeItem("worksheetpro.transactions.v1"));
    await page.reload();

    await page.locator('.nav-link[data-page="produk"]').click();
    if (!(await page.locator("#import-products-button").isVisible())) throw new Error("Tombol Impor Excel tidak tampil di halaman Produk & Stok");
    await page.waitForFunction(() => !!window.XLSX, null, { timeout: 20000 });
    const importRows = [
      ["Kopi Susu Gula Aren 250ml","KOP-001","Minuman",8000,15000,24,5],
      ["Es Teh Lemon 500ml","TEH-001","Minuman",4000,9000,18,5],
      ["Brownies Cokelat","BRW-001","Makanan",12000,22000,3,5],
      ["Roti Cokelat","ROT-001","Makanan",5000,10000,0,4],
      ["Keripik Pisang 100gr","KRP-001","Camilan",7000,12000,15,5],
      ["Cookies Matcha","CKS-001","Camilan",9000,16000,2,5],
      ["Air Mineral 600ml","AM-001","Minuman",2500,5000,36,10],
      ["Paket Snack Hemat","SNK-001","Paket",15000,25000,8,3]
    ];
    const importBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(importBook, XLSX.utils.aoa_to_sheet([["Nama Produk","SKU","Kategori","Modal per Unit","Harga Jual","Stok Saat Ini","Batas Minimum Stok"], ...importRows]), "Produk");
    const importBuffer = XLSX.write(importBook, {type:"buffer",bookType:"xlsx"});
    await page.locator("#import-products-file").setInputFiles({name:"contoh_produk_worksheetpro.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:importBuffer});
    await page.locator("#product-body").getByText("Kopi Susu Gula Aren 250ml").waitFor();
    if ((await page.locator("#product-count").innerText()).trim() !== "8") throw new Error("Impor Excel tidak memasukkan 8 produk");
    if ((await page.locator("#low-stock-count").innerText()).trim() !== "2") throw new Error("Status stok menipis hasil impor tidak sesuai");
    if ((await page.locator("#out-stock-count").innerText()).trim() !== "1") throw new Error("Status stok habis hasil impor tidak sesuai");
    await page.reload();
    await page.locator('.nav-link[data-page="produk"]').click();
    await page.locator("#product-body").getByText("Kopi Susu Gula Aren 250ml").waitFor();
    if ((await page.locator("#product-count").innerText()).trim() !== "8") throw new Error("Data hasil impor Excel tidak tersimpan setelah reload");
    await page.evaluate(() => localStorage.removeItem("worksheetpro.products.v1"));
    await page.reload();
    await page.locator('.nav-link[data-page="produk"]').click();
    await page.locator("#product-name").fill("Produk Uji");
    await page.locator("#product-sku").fill("TEST-01");
    await page.locator("#product-category").fill("Makanan");
    await page.locator("#product-cost").fill("10000");
    await page.locator("#product-price").fill("15000");
    await page.locator("#product-stock").fill("3");
    await page.locator("#product-min-stock").fill("5");
    await page.locator("#save-product").click();
    await page.locator("#product-body").getByText("Produk Uji").waitFor();
    if (!(await page.locator("#low-stock-count").innerText()).includes("1")) throw new Error("Peringatan stok menipis tidak terhitung");
    if (!(await page.locator("#stock-alert-list").innerText()).includes("Stok menipis")) throw new Error("Panel peringatan stok menipis tidak tampil");
    if (!(await page.locator("#stock-value").innerText()).includes("30.000")) throw new Error("Nilai modal stok tidak sesuai");

    await page.locator('#product-body [data-product-edit]').click();
    await page.locator("#product-stock").fill("0");
    await page.locator("#save-product").click();
    if ((await page.locator("#out-stock-count").innerText()).trim() !== "1") throw new Error("Jumlah produk stok habis tidak terhitung");
    if (!(await page.locator("#stock-alert-list").innerText()).includes("Stok habis")) throw new Error("Peringatan stok habis tidak tampil");
    await page.locator("#stock-alert-list [data-product-edit]").evaluate(el => el.click());
    if ((await page.locator("#product-stock").inputValue()) !== "0") throw new Error("Tombol Atur stok tidak membuka produk yang benar");
    await page.locator("#product-stock").fill("12");
    await page.locator("#save-product").click();
    if (!(await page.locator("#stock-units").innerText()).includes("12")) throw new Error("Edit stok gagal");
    if ((await page.locator("#out-stock-count").innerText()).trim() !== "0") throw new Error("Peringatan stok habis tidak hilang setelah stok diperbarui");
    if (!(await page.locator("#stock-alert-list").innerText()).includes("Aman")) throw new Error("Status stok aman tidak diperbarui");

    await page.reload();
    await page.locator('.nav-link[data-page="produk"]').click();
    await page.locator("#product-body").getByText("Produk Uji").waitFor();
    await page.locator("#product-search").fill("tidak-ada");
    if (!(await page.locator("#product-empty-state").innerText()).includes("tidak ditemukan")) throw new Error("Pencarian produk gagal");
    await page.locator("#product-search").fill("");
    page.once("dialog", dialog => dialog.accept());
    await page.locator('[data-product-delete]').click();
    if (await page.locator("#product-count").innerText() !== "0") throw new Error("Hapus produk gagal");

    await page.locator('.nav-link[data-page="laba-rugi"]').click();
    await page.locator("#pl-revenue").fill("100000");
    await page.locator("#pl-cogs").fill("40000");
    await page.locator("#pl-operating").fill("10000");
    await page.locator("#pl-marketing").fill("0");
    if (!(await page.locator("#pl-net").innerText()).includes("50.000")) throw new Error("Kalkulator laba rugi tidak sesuai");

    await page.locator('.nav-link[data-page="produk"]').click();
    await page.locator("#product-name").fill("Produk Ekspor Dinamis");
    await page.locator("#product-sku").fill("DYN-001");
    await page.locator("#product-category").fill("Uji");
    await page.locator("#product-cost").fill("7000");
    await page.locator("#product-price").fill("12000");
    await page.locator("#product-stock").fill("9");
    await page.locator("#product-min-stock").fill("3");
    await page.locator("#save-product").click();
    await page.locator('.nav-link[data-page="laba-rugi"]').click();
    await page.locator("#pl-revenue").fill("200000");
    await page.locator("#pl-other").fill("10000");
    await page.locator("#pl-cogs").fill("80000");
    await page.locator("#pl-operating").fill("20000");
    await page.locator("#pl-marketing").fill("10000");
    await page.locator("#pl-other-cost").fill("5000");
    await page.locator("#pl-tax").fill("10");
    await page.locator('.nav-link[data-page="beranda"]').click();
    const firstDownloadPromise = page.waitForEvent("download");
    await page.locator("#download-all-in-one").click();
    const firstDownload = await firstDownloadPromise;
    const firstPath = path.join(root, "all-in-one-test-1.xlsx");
    await firstDownload.saveAs(firstPath);
    const firstBook = XLSX.readFile(firstPath);
    if (firstBook.SheetNames.join("|") !== "Dashboard|Petunjuk|Transaksi|Produk|Laba Rugi|Analisis") throw new Error("Sheet All in One tidak lengkap atau urutannya salah");
    const firstProducts = XLSX.utils.sheet_to_json(firstBook.Sheets.Produk, {header:1, defval:""});
    if (!firstProducts.some(row => row[0] === "Produk Ekspor Dinamis" && row[3] === 7000 && row[4] === 12000 && row[5] === 9)) throw new Error("Excel All in One tidak memuat data produk terbaru");
    const firstProfit = XLSX.utils.sheet_to_json(firstBook.Sheets["Laba Rugi"], {header:1, defval:""});
    if (!firstProfit.some(row => row[0] === "Laba bersih" && row[1] === 85500)) throw new Error("Excel All in One tidak memuat hasil laba-rugi dinamis yang benar");
    await page.locator('.nav-link[data-page="laba-rugi"]').click();
    await page.locator("#pl-revenue").fill("400000");
    await page.locator('.nav-link[data-page="beranda"]').click();
    const secondDownloadPromise = page.waitForEvent("download");
    await page.locator("#download-all-in-one").click();
    const secondDownload = await secondDownloadPromise;
    const secondPath = path.join(root, "all-in-one-test-2.xlsx");
    await secondDownload.saveAs(secondPath);
    const secondBook = XLSX.readFile(secondPath);
    const secondProfit = XLSX.utils.sheet_to_json(secondBook.Sheets["Laba Rugi"], {header:1, defval:""});
    if (!secondProfit.some(row => row[0] === "Laba bersih" && row[1] === 265500)) throw new Error("Unduhan kedua tidak berubah setelah input laba-rugi diubah");
    fs.unlinkSync(firstPath); fs.unlinkSync(secondPath);

    await page.locator('.nav-link[data-page="persentase"]').click();
    await page.locator("#pct-rate").fill("10");
    await page.locator("#pct-base").fill("200000");
    if (!(await page.locator("#pct-result").innerText()).includes("20.000")) throw new Error("Kalkulator persentase tidak sesuai");

    await page.locator('.nav-link[data-page="bisnis"]').click();
    await page.locator("#markup-cost").fill("10000");
    await page.locator("#markup-rate").fill("50");
    if (!(await page.locator("#markup-result").innerText()).includes("15.000")) throw new Error("Kalkulator markup tidak sesuai");

    await page.locator('.nav-link[data-page="aritmatika"]').click();
    await page.locator('[data-key="2"]').click();
    await page.locator('[data-key="+"]').click();
    await page.locator('[data-key="3"]').click();
    await page.locator('[data-key="="]').click();
    if ((await page.locator("#calc-value").innerText()).trim() !== "5") throw new Error("Kalkulator aritmatika tidak sesuai");

    if (errors.length) throw new Error("Browser error: " + errors.join(" | "));
    console.log("PASS: navigasi, pemisahan aksi JSON/Excel dashboard, impor Excel transaksi, impor Excel 8 produk, status stok dari impor, persistensi impor, CRUD produk, stok menipis/habis, aksi atur stok, status aman, pencarian, kalkulator, tanpa page error.");
  } finally {
    if (browser) await browser.close();
    server.close();
  }
})().catch(error => { console.error(error); process.exit(1); });

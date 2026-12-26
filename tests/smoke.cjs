const { chromium } = require("playwright");
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");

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
    console.log("PASS: navigasi, CRUD produk, stok menipis, stok habis, aksi atur stok, status aman, persistensi, pencarian, laba-rugi, persentase, markup, aritmatika, tanpa page error.");
  } finally {
    if (browser) await browser.close();
    server.close();
  }
})().catch(error => { console.error(error); process.exit(1); });

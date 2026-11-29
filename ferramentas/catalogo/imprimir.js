// Passa uma página HTML a PDF com o Chromium do Playwright.
// Uso: node imprimir.js <url do html> <pdf de saída> <largura> <altura>
const { chromium } = require("playwright");

(async () => {
  const [url, saida, largura, altura] = process.argv.slice(2);
  const browser = await chromium.launch();
  const page = await browser.newPage();
  await page.goto(url, { waitUntil: "networkidle" });
  await page.evaluate(() => document.fonts.ready);
  await page.pdf({ path: saida, width: largura, height: altura, printBackground: true, preferCSSPageSize: true });
  await browser.close();
})();

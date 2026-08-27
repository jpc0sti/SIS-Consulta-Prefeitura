const path = require('path');
const puppeteer = require('puppeteer-extra');
const StealthPlugin = require('puppeteer-extra-plugin-stealth');

puppeteer.use(StealthPlugin());

async function criarNavegador() {
  const browser = await puppeteer.launch({
    headless: false,
    executablePath: 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    // Aponta para uma pasta local dentro do projeto
    userDataDir: path.join(__dirname, '../dados_sessao'),
    defaultViewport: null,
    args: ['--start-maximized']
  });

  const page = (await browser.pages())[0] || await browser.newPage();
  return { browser, page };
}

module.exports = { criarNavegador };
const path = require('path');
const ExcelJS = require('exceljs');
const { criarNavegador } = require('./stealth_config');

const CAMINHO_PLANILHA = path.join(__dirname, '../dados/SIS RI e PREF.xlsx');
const ABA_PLANILHA = 'Prefeitura';
const LINHA_INICIAL = 3;

// O formulário do Atende.net é carregado dentro de um iframe (URL contém
// "/embed/data/"), então precisamos aguardar esse frame existir e conter
// o campo "numero" antes de tentar preenchê-lo.
async function esperarFrameDoFormulario(page, timeout = 20000) {
  const inicio = Date.now();
  while (Date.now() - inicio < timeout) {
    for (const frame of page.frames()) {
      if (frame.url().includes('/embed/data/')) {
        const campo = await frame.$('input[name="numero"]').catch(() => null);
        if (campo) return frame;
      }
    }
    await new Promise(r => setTimeout(r, 500));
  }
  throw new Error('Frame do formulário não encontrado dentro do tempo limite.');
}

// Depois de clicar em "Confirmar", o site tanto pode abrir os resultados
// (aba "Linha do Tempo") quanto mostrar um modal de erro (processo inválido/
// não encontrado, com um botão "Ok"). Espera por qualquer um dos dois, para
// não deixar o modal de erro travado bloqueando as próximas linhas.
async function esperarAbaOuModalDeErro(page, seletorAba, seletorBotaoOk, timeout = 20000) {
  const inicio = Date.now();
  while (Date.now() - inicio < timeout) {
    for (const frame of page.frames()) {
      const aba = await frame.$(seletorAba).catch(() => null);
      if (aba) return { tipo: 'aba', frame };

      const botaoOk = await frame.$(seletorBotaoOk).catch(() => null);
      if (botaoOk) return { tipo: 'erro', frame };
    }
    await new Promise(r => setTimeout(r, 500));
  }
  throw new Error(`Nem a aba "${seletorAba}" nem o modal de erro foram encontrados dentro do tempo limite.`);
}

function valorCelula(ws, endereco) {
  const valor = ws.getCell(endereco).value;
  return valor === null || valor === undefined ? '' : String(valor).trim();
}

// Lista todos os processos a partir de LINHA_INICIAL, parando na primeira
// linha em que a coluna "Processo" (C) estiver vazia — essa é a "última linha".
async function listarProcessos() {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(CAMINHO_PLANILHA);
  const ws = wb.getWorksheet(ABA_PLANILHA);

  const processos = [];
  let linha = LINHA_INICIAL;
  let numero = valorCelula(ws, `C${linha}`);
  while (numero) {
    processos.push({
      linha,
      numero,
      ano: valorCelula(ws, `D${linha}`),
      codigoVerificador: valorCelula(ws, `E${linha}`)
    });
    linha++;
    numero = valorCelula(ws, `C${linha}`);
  }
  return processos;
}

async function salvarResultadoNaPlanilha(linha, data, situacao) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(CAMINHO_PLANILHA);
  const ws = wb.getWorksheet(ABA_PLANILHA);
  ws.getCell(`G${linha}`).value = data;
  ws.getCell(`I${linha}`).value = situacao;
  await wb.xlsx.writeFile(CAMINHO_PLANILHA);
}

// Limpa o campo por completo e digita o novo valor por cima, do jeito que um
// usuário faria — necessário porque o campo é um componente com
// máscara/validação que não reage bem a alterações diretas de DOM (ex.:
// elemento.value = ''). O Ctrl+A sozinho às vezes deixa resquícios do valor
// anterior, então também "varremos" o campo com Backspace/Delete extras.
async function preencherCampo(page, frame, selector, valor) {
  await frame.click(selector);
  await page.keyboard.down('Control');
  await page.keyboard.press('a');
  await page.keyboard.up('Control');
  await page.keyboard.press('Backspace');
  for (let i = 0; i < 25; i++) {
    await page.keyboard.press('Backspace');
    await page.keyboard.press('Delete');
  }
  await frame.type(selector, valor, { delay: 100 });
}

// Cada andamento da "Linha do Tempo" é um ".card_historico_base", com campos
// identificados por um "span_label" (ex.: "Data do Movimento:", "Usuário:",
// "Observação:", "Parecer:") logo antes do "span_info" correspondente. Cada
// card pode ter campos diferentes dependendo do tipo de andamento, então
// buscamos pelo texto do label em vez de depender de posição/estilo. O
// primeiro card é sempre o mais recente.
async function extrairUltimoAndamento(abaFrame) {
  const primeiroCard = await abaFrame.$('.card_historico_base');
  if (!primeiroCard) return null;

  const resultado = await abaFrame.$eval('.card_historico_base', card => {
    const pegarPorLabel = (labelTexto) => {
      const label = Array.from(card.querySelectorAll('.span_label'))
        .find(l => l.textContent.trim() === labelTexto);
      return label && label.nextElementSibling ? label.nextElementSibling.textContent.trim() : '';
    };
    return {
      dataMovimento: pegarPorLabel('Data do Movimento:'),
      observacao: pegarPorLabel('Observação:')
    };
  });

  if (!resultado.dataMovimento) return null;

  return {
    data: resultado.dataMovimento.split(' ')[0],
    mensagem: resultado.observacao
  };
}

async function iniciarAutomacao() {
  const processos = await listarProcessos();
  if (processos.length === 0) {
    console.log(`Nenhum processo encontrado a partir da linha ${LINHA_INICIAL}.`);
    return;
  }
  console.log(`${processos.length} processo(s) encontrado(s), da linha ${LINHA_INICIAL} até a linha ${processos[processos.length - 1].linha}.`);

  const { browser, page } = await criarNavegador();

  try {
    // 1. Acessa o portal da prefeitura
    await page.goto('https://saobentodosul.atende.net/autoatendimento/servicos/consulta-de-processo-digital/detalhar/1', {
      waitUntil: 'networkidle2'
    });

    await new Promise(r => setTimeout(r, 2000));

    // 2. Marcar o Checkbox "exibicaoAviso"
    try {
      const selectorCheckbox = '#exibicaoAviso';
      await page.waitForSelector(selectorCheckbox, { timeout: 4000 });

      // Verifica se já não está marcado antes de clicar
      const isChecked = await page.$eval(selectorCheckbox, el => el.checked);
      if (!isChecked) {
        await page.click(selectorCheckbox);
        console.log('Checkbox #exibicaoAviso marcado com sucesso!');
      }
    } catch (err) {
      console.log('Checkbox #exibicaoAviso não foi encontrado ou já estava pronto.');
    }

    // 3. Tratar pop-up de aviso se existir
    try {
      const selectorFechar = 'i[title="Fechar Aviso"]';
      await page.waitForSelector(selectorFechar, { timeout: 3000 });
      await page.click(selectorFechar);
      console.log('Pop-up de aviso fechado!');
    } catch (err) {
      // Segue o fluxo
    }

    await new Promise(r => setTimeout(r, 10000));

    const seletorAbaLinhaDoTempo = 'span[data-content="Linha do Tempo"]';
    const seletorBotaoOk = 'button[name="ok"]';

    // 4. Processa cada linha da planilha, reaproveitando a mesma tela: os
    // campos continuam visíveis após a consulta, então só limpamos e
    // reescrevemos com os dados da próxima linha em vez de recarregar a página.
    for (const processo of processos) {
      console.log(`--- Linha ${processo.linha}: processo ${processo.numero}/${processo.ano} ---`);

      if (!processo.numero || !processo.ano || !processo.codigoVerificador) {
        console.log(`Linha ${processo.linha}: Número, Ano ou Código Verificador em branco. Pulando para a próxima linha.`);
        continue;
      }

      try {
        const formFrame = await esperarFrameDoFormulario(page, 20000);

        await preencherCampo(page, formFrame, 'input[name="numero"]', processo.numero);
        console.log(`Número preenchido: ${processo.numero}`);

        await preencherCampo(page, formFrame, 'input[name="ano"]', processo.ano);
        console.log(`Ano preenchido: ${processo.ano}`);

        await preencherCampo(page, formFrame, 'input[name="codigo_verificador"]', processo.codigoVerificador);
        console.log(`Código Verificador preenchido: ${processo.codigoVerificador}`);

        // 5. Clicar no botão "Confirmar"
        await formFrame.waitForSelector('button[name="confirmar"]', { timeout: 5000 });
        await formFrame.click('button[name="confirmar"]');
        console.log('Botão "Confirmar" clicado!');

        // 6. Clicar na aba "Linha do Tempo" (ou tratar o modal de erro, se
        // o site retornar que o processo é inválido/não encontrado)
        const resultado = await esperarAbaOuModalDeErro(page, seletorAbaLinhaDoTempo, seletorBotaoOk, 20000);
        if (resultado.tipo === 'erro') {
          await resultado.frame.click(seletorBotaoOk);
          console.log(`Linha ${processo.linha}: o site retornou um erro (processo inválido/não encontrado). Botão "Ok" clicado, seguindo para a próxima linha.`);
          continue;
        }

        const abaFrame = resultado.frame;
        await abaFrame.click(seletorAbaLinhaDoTempo);
        console.log('Aba "Linha do Tempo" clicada!');

        // 7. Extrair o andamento mais recente
        await abaFrame.waitForSelector('.card_historico_base', { timeout: 10000 });
        await new Promise(r => setTimeout(r, 4000));
        const andamento = await extrairUltimoAndamento(abaFrame);

        if (andamento) {
          console.log(`Último andamento: ${andamento.data} - ${andamento.mensagem}`);
          await salvarResultadoNaPlanilha(processo.linha, andamento.data, andamento.mensagem);
          console.log(`Linha ${processo.linha} da planilha atualizada com sucesso!`);
        } else {
          console.log(`Linha ${processo.linha}: não foi possível identificar o último andamento na Linha do Tempo.`);
        }

      } catch (err) {
        console.error(`Erro ao processar a linha ${processo.linha}:`, err.message);
      }
    }
  } finally {
    // Fecha o navegador ao final (mesmo se algo falhar) para não deixar a
    // sessão travada, o que impediria a próxima execução de abrir o Chrome.
    await browser.close();
  }
}

iniciarAutomacao();
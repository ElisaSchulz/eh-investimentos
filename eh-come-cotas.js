/* Extratos → Excel, modo "XP Come-Cotas" (eh-cliente-dashboard.html).
 *
 * Lê o "Extrato de Cotista Consolidado" da XP (PDF com a movimentação de cada fundo no mês)
 * e devolve as linhas "Antecipação de IR (Come-Cotas)". O come-cotas não passa pela conta
 * corrente, então não aparece no Extrato de Conta Depósito: por isso este leitor à parte.
 * A saída tem as mesmas colunas do modo XP (CNPJ, Data Mov., Data Liq., Histórico, Valor,
 * Saldo, Tipo), uma aba por cliente.
 *
 * O PDF tem marca d'água em diagonal (código do assessor e data). O PDF.js devolve esses
 * pedaços como texto girado; são descartados pela matriz de transformação.
 *
 * Usa do dashboard: pdfjsLib (PDF.js 3.x).
 */
(function () {
  // Linhas de texto por página: itens na mesma altura viram uma linha, células ordenadas por X
  async function ccExtractPages(file) {
    const buf = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
    const pages = [];
    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      pages.push(ccLinesFromItems(tc.items));
    }
    return pages;
  }

  function ccLinesFromItems(items) {
    const rows = [];
    for (const it of items) {
      if (!it.str || !it.str.trim()) continue;
      const t = it.transform;
      if (Math.abs(t[1]) > 0.01 || Math.abs(t[2]) > 0.01) continue; // marca d'água girada
      const y = Math.round(t[5]);
      let row = rows.find(r => Math.abs(r.y - y) <= 2);
      if (!row) { row = { y, cells: [] }; rows.push(row); }
      row.cells.push({ x: t[4], s: it.str.replace(/ /g, ' ').replace(/\s+/g, ' ').trim() });
    }
    rows.sort((a, b) => b.y - a.y);
    return rows.map(r => r.cells.sort((a, b) => a.x - b.x).map(c => c.s).filter(Boolean));
  }

  const RE_DATA = /^\d{2}\/\d{2}\/\d{4}$/;
  const RE_NUM = /^-?[\d.]+,\d+$/;
  const num = s => parseFloat(String(s).replace(/\./g, '').replace(',', '.'));
  // Cabeçalho repetido no alto de cada página e rótulos que não são nome de fundo
  const RE_TOPO = /^(Extrato de Cotista|Consolidado|Movimenta[çc][ãa]o de |Emiss[ãa]o:|Emitido pelo)/i;
  const RE_ROTULO = /^(POSI[ÇC][ÃA]O CONSOLIDADA|Posi[çc][ãa]o de Investimentos|Total |Corte de IR|Rendimento |Saldo |Fundo$|Aplica[çc][ãa]o$)/i;

  function ccTipo(h) {
    const u = h.toUpperCase();
    if (/COME.?COTAS/.test(u)) return 'Come-Cotas';
    if (u.includes('RESGATE')) return 'Resgate';
    if (u.includes('AMORTIZ')) return 'Amortização';
    if (u.includes('APLICA')) return 'Integralização';
    return 'Outro';
  }

  // pages: array de páginas; cada página = array de linhas; cada linha = array de células (texto)
  function ccParse(pages) {
    const out = { cliente: '', conta: '', periodo: '', movimentos: [] };
    let fundo = '', naTabela = false;
    // Linhas de texto simples logo antes do cabeçalho "Data Mov." (atravessa a quebra de página,
    // porque o nome do fundo pode ficar no pé de uma página e a tabela começar na seguinte)
    let anteriores = [];
    for (const linhas of pages) {
      for (const cells of linhas) {
        const txt = cells.join(' ');
        if (!out.periodo) { const m = txt.match(/Movimenta[çc][ãa]o de (\d{2}\/\d{2}\/\d{4}) a (\d{2}\/\d{2}\/\d{4})/i); if (m) out.periodo = m[1] + ' a ' + m[2]; }
        if (!out.cliente && cells.length === 1) {
          const m = txt.match(/^([A-ZÀ-Ý][A-ZÀ-Ý' .]+?)\s+-\s+(\d{4,})$/);
          if (m) { out.cliente = m[1].replace(/\s+/g, ' ').trim(); out.conta = m[2]; continue; }
        }
        if (RE_TOPO.test(txt) || (out.cliente && txt.startsWith(out.cliente + ' - '))) continue;

        if (/^Data Mov\.?$/i.test(cells[0])) {
          // Nome do fundo = linha(s) de texto logo acima do cabeçalho (nomes longos podem quebrar em 2)
          const nome = anteriores.slice(-2).filter(l => !RE_ROTULO.test(l)).join(' ').trim();
          if (nome) fundo = nome;
          naTabela = true; anteriores = []; continue;
        }
        if (/^Total Aplicado/i.test(txt)) naTabela = false;

        if (naTabela && RE_DATA.test(cells[0]) && RE_DATA.test(cells[1] || '') && cells.length >= 9) {
          // Data Mov. | Cotização | Histórico | Cota | Quantidade | Valor Bruto | IR | IOF | Valor Líquido
          const nums = cells.slice(-6);
          if (nums.every(n => RE_NUM.test(n))) {
            const historico = cells.slice(2, cells.length - 6).join(' ').trim();
            out.movimentos.push({
              fundo, dataMov: cells[0], dataCotizacao: cells[1], historico, tipo: ccTipo(historico),
              cota: num(nums[0]), quantidade: num(nums[1]), bruto: num(nums[2]), ir: num(nums[3]),
              iof: num(nums[4]), liquido: num(nums[5]),
            });
            anteriores = []; continue;
          }
        }
        // Guarda linhas que podem ser o nome do próximo fundo (texto sem números de tabela)
        if (cells.length === 1 && !RE_ROTULO.test(txt) && !RE_NUM.test(txt)) anteriores.push(txt);
        else anteriores = [];
      }
    }
    return out;
  }

  window.ccExtractPages = ccExtractPages;
  window.ccLinesFromItems = ccLinesFromItems;
  window.ccParse = ccParse;
})();

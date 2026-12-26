/**
 * Lista de presentes: Laura e Vitor
 *
 * Este código fica dentro da planilha do Google (Extensões > Apps Script).
 *
 * 1. Rode a função "configurar" uma vez. Ela cria as abas Itens e Reservas.
 * 2. Implante como App da Web (executar como: você; acesso: qualquer pessoa).
 * 3. Cole o endereço que termina em /exec no começo do index.html.
 *
 * No dia a dia, vocês só mexem na planilha:
 * - Aba Itens: edite, acrescente ou apague presentes. Quantidade 0 esconde o item.
 * - Aba Reservas: mostra quem vai dar o quê. Apagar a linha libera o presente.
 *   Se alguém avisar pessoalmente, escreva o nome e o presente em uma linha nova.
 */

var ABA_ITENS = 'Itens';
var ABA_RESERVAS = 'Reservas';
var COLUNAS_ITENS = ['Item', 'Categoria', 'Descrição', 'Faixa de preço', 'Quantidade', 'Foto', 'Link', 'ID'];
var COLUNAS_RESERVAS = ['Data', 'Nome', 'Presente', 'Código', 'ID'];

// Item, categoria, quantidade
var ITENS_INICIAIS = [
  ['Forma de assar', 'Preparar', 1],
  ['Escorredor de massas', 'Preparar', 1],
  ['Forma de pizza', 'Preparar', 1],
  ['Fatiador de pizza', 'Preparar', 1],
  ['Colher de pau', 'Preparar', 1],
  ['Espremedor de alho', 'Preparar', 1],
  ['Forma de gelo', 'Preparar', 1],
  ['Descanso de panela', 'Preparar', 1],
  ['Avental de cozinha', 'Preparar', 1],
  ['Canecas', 'Servir', 1],
  ['Xícaras', 'Servir', 1],
  ['Jogo de copos', 'Servir', 1],
  ['Jarra de suco', 'Servir', 1],
  ['Garrafa térmica', 'Servir', 1],
  ['Bolsa térmica', 'Servir', 1],
  ['Bandeja', 'Servir', 1],
  ['Queijeira', 'Servir', 1],
  ['Petisqueira', 'Servir', 1],
  ['Toalha de mesa', 'Servir', 1],
  ['Jogos americanos', 'Servir', 1],
  ['Fruteira', 'Organizar', 1],
  ['Porta-ovos', 'Organizar', 1],
  ['Porta-tempero', 'Organizar', 1],
  ['Porta-papel-toalha', 'Organizar', 1],
  ['Porta-pão', 'Organizar', 1],
  ['Puxa-saco', 'Organizar', 1],
  ['Lixinho de cozinha', 'Organizar', 1],
  ['Pano de prato', 'Limpar', 3],
  ['Pano de chão', 'Limpar', 2],
  ['Vassoura', 'Limpar', 1],
  ['Rodo', 'Limpar', 1],
  ['Pá', 'Limpar', 1],
  ['Balde', 'Limpar', 1],
  ['Mop', 'Limpar', 1],
  ['Varal de chão', 'Limpar', 1],
  ['Tábua de passar', 'Limpar', 1],
  ['Tapete de cozinha', 'Decorar', 1],
  ['Passadeira de cozinha', 'Decorar', 1],
  ['Tapete de banheiro', 'Decorar', 1],
  ['Capacho de porta', 'Decorar', 1],
  ['Cortina', 'Decorar', 1],
  ['Relógio de parede', 'Decorar', 1]
];

/** Rode uma vez. Pode rodar de novo sem medo: não apaga nada que já exista. */
function configurar() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();

  var itens = planilha.getSheetByName(ABA_ITENS);
  if (!itens) {
    itens = planilha.insertSheet(ABA_ITENS);
    // Texto puro, para o Google não transformar "40-70" em data.
    itens.getRange('A:D').setNumberFormat('@');
    itens.getRange('F:H').setNumberFormat('@');
    var linhas = ITENS_INICIAIS.map(function (i) {
      return [i[0], i[1], '', '', i[2], '', '', criarId_(i[0])];
    });
    itens.getRange(1, 1, 1, COLUNAS_ITENS.length).setValues([COLUNAS_ITENS]);
    itens.getRange(2, 1, linhas.length, COLUNAS_ITENS.length).setValues(linhas);
    formatarCabecalho_(itens, COLUNAS_ITENS.length);
  }

  var reservas = planilha.getSheetByName(ABA_RESERVAS);
  if (!reservas) {
    reservas = planilha.insertSheet(ABA_RESERVAS);
    reservas.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
    reservas.getRange('B:E').setNumberFormat('@');
    reservas.getRange(1, 1, 1, COLUNAS_RESERVAS.length).setValues([COLUNAS_RESERVAS]);
    formatarCabecalho_(reservas, COLUNAS_RESERVAS.length);
  }
}

function formatarCabecalho_(aba, colunas) {
  aba.getRange(1, 1, 1, colunas).setFontWeight('bold').setBackground('#E8C9C5');
  aba.setFrozenRows(1);
  aba.setColumnWidth(1, 190);
  aba.setColumnWidth(2, 170);
  aba.setColumnWidth(3, 230);
}

/** Abrir o endereço /exec no navegador mostra a lista. Serve para testar. */
function doGet() {
  return responder_(atender_({ acao: 'listar' }));
}

function doPost(e) {
  var pedido;
  try {
    pedido = JSON.parse(e.postData.contents);
  } catch (erro) {
    return responder_({ ok: false, motivo: 'pedido-invalido' });
  }
  return responder_(atender_(pedido || {}));
}

function responder_(dados) {
  return ContentService.createTextOutput(JSON.stringify(dados))
    .setMimeType(ContentService.MimeType.JSON);
}

function atender_(pedido) {
  // Um pedido por vez: duas pessoas não conseguem levar o último item juntas.
  var trava = LockService.getScriptLock();
  try {
    trava.waitLock(15000);
  } catch (erro) {
    return { ok: false, motivo: 'ocupado' };
  }
  try {
    var resultado = { ok: true };
    if (pedido.acao === 'reservar') resultado = reservar_(pedido);
    else if (pedido.acao === 'desistir') resultado = desistir_(pedido);
    else if (pedido.acao !== 'listar') return { ok: false, motivo: 'pedido-invalido' };

    SpreadsheetApp.flush();
    var reservas = lerReservas_();
    resultado.itens = listaPublica_(lerItens_(), reservas);
    resultado.minhas = minhasReservas_(reservas, pedido.codigos);
    return resultado;
  } finally {
    trava.releaseLock();
  }
}

function reservar_(pedido) {
  var nome = limparNome_(pedido.nome);
  var codigo = String(pedido.codigo || '');
  if (nome.length < 2) return { ok: false, motivo: 'sem-nome' };
  if (!/^[A-Za-z0-9-]{16,64}$/.test(codigo)) return { ok: false, motivo: 'pedido-invalido' };

  var reservas = lerReservas_();
  // Se a internet caiu e a pessoa tentou de novo, a reserva não se repete.
  if (reservas.some(function (r) { return r.codigo === codigo; })) return { ok: true };

  var item = lerItens_().filter(function (i) { return i.id === pedido.id; })[0];
  if (!item || contarReservas_(item, reservas) >= item.quantidade) {
    return { ok: false, motivo: 'esgotado' };
  }

  var aba = abaObrigatoria_(ABA_RESERVAS);
  var linha = aba.getLastRow() + 1;
  var colunas = posicoes_(aba.getDataRange().getDisplayValues()[0], COLUNAS_RESERVAS, ABA_RESERVAS);
  var valores = [new Date(), nome, item.item, codigo, item.id];
  COLUNAS_RESERVAS.forEach(function (coluna, n) {
    aba.getRange(linha, colunas[coluna] + 1).setValue(valores[n]);
  });
  return { ok: true };
}

function desistir_(pedido) {
  var codigo = String(pedido.codigo || '');
  if (!codigo) return { ok: false, motivo: 'pedido-invalido' };
  var reserva = lerReservas_().filter(function (r) { return r.codigo === codigo; })[0];
  if (reserva) abaObrigatoria_(ABA_RESERVAS).deleteRow(reserva.linha);
  return { ok: true };
}

/** O que o site recebe. Os nomes de quem reservou nunca saem da planilha. */
function listaPublica_(itens, reservas) {
  return itens.filter(function (i) { return i.quantidade > 0; }).map(function (i) {
    return {
      id: i.id,
      item: i.item,
      categoria: i.categoria,
      descricao: i.descricao,
      preco: i.preco,
      foto: i.foto,
      link: i.link,
      quantidade: i.quantidade,
      faltam: Math.max(0, i.quantidade - contarReservas_(i, reservas))
    };
  });
}

function minhasReservas_(reservas, codigos) {
  if (!Array.isArray(codigos)) return [];
  return reservas.filter(function (r) {
    return r.codigo && codigos.indexOf(r.codigo) !== -1;
  }).map(function (r) {
    return { codigo: r.codigo, id: r.id, item: r.presente };
  });
}

function contarReservas_(item, reservas) {
  return reservas.filter(function (r) {
    // Linha escrita à mão não tem ID: vale o nome do presente.
    return r.id ? r.id === item.id : criarId_(r.presente) === criarId_(item.item);
  }).length;
}

function lerItens_() {
  var aba = abaObrigatoria_(ABA_ITENS);
  var usados = {};
  var linhas = aba.getDataRange().getDisplayValues();
  var c = posicoes_(linhas[0], COLUNAS_ITENS, ABA_ITENS);
  var itens = [];

  for (var n = 1; n < linhas.length; n++) {
    var l = linhas[n];
    var nome = l[c['Item']].trim();
    if (!nome) continue;

    // Item novo ou linha copiada: ganha um ID próprio.
    var id = l[c['ID']].trim();
    if (!id || usados[id]) {
      var base = criarId_(nome), numero = 2;
      id = base;
      while (usados[id] || existeId_(linhas, c['ID'], id, n)) id = base + '-' + numero++;
      aba.getRange(n + 1, c['ID'] + 1).setValue(id);
    }
    usados[id] = true;

    var texto = l[c['Quantidade']].trim();
    var quantidade = texto === '' ? 1 : parseInt(texto, 10);
    itens.push({
      id: id,
      item: nome,
      categoria: l[c['Categoria']].trim() || 'Outros',
      descricao: l[c['Descrição']].trim(),
      preco: l[c['Faixa de preço']].trim(),
      foto: l[c['Foto']].trim(),
      link: l[c['Link']].trim(),
      quantidade: isNaN(quantidade) ? 1 : Math.max(0, quantidade)
    });
  }
  return itens;
}

function existeId_(linhas, coluna, id, menosEsta) {
  return linhas.some(function (l, n) { return n > 0 && n !== menosEsta && l[coluna].trim() === id; });
}

function lerReservas_() {
  var linhas = abaObrigatoria_(ABA_RESERVAS).getDataRange().getDisplayValues();
  var c = posicoes_(linhas[0], COLUNAS_RESERVAS, ABA_RESERVAS);
  return linhas.map(function (l, n) {
    return {
      linha: n + 1,
      presente: l[c['Presente']].trim(),
      codigo: l[c['Código']].trim(),
      id: l[c['ID']].trim()
    };
  }).filter(function (r) { return r.linha > 1 && (r.presente || r.id); });
}

function posicoes_(cabecalho, nomes, aba) {
  var posicoes = {};
  nomes.forEach(function (nome) {
    var p = cabecalho.map(function (t) { return t.trim(); }).indexOf(nome);
    if (p === -1) throw new Error('Falta a coluna "' + nome + '" na aba ' + aba + '.');
    posicoes[nome] = p;
  });
  return posicoes;
}

function abaObrigatoria_(nome) {
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nome);
  if (!aba) throw new Error('Falta a aba ' + nome + '. Rode a função "configurar".');
  return aba;
}

function limparNome_(nome) {
  // Tira sinais do começo para o nome nunca virar fórmula na planilha.
  return String(nome || '').replace(/\s+/g, ' ').replace(/^[\s=+\-@']+/, '').trim().slice(0, 60);
}

function criarId_(texto) {
  return String(texto).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'item';
}

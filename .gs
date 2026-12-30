/**
 * CONFIGURAÇÕES PRINCIPAIS
 */
const ADMIN_SENHA = 'admin123';
const ABA_CARDAPIO = 'Cardapio';
const PROP_PEDIDOS = 'AP_STORE_PEDIDOS_JSON';
const PROP_LOGO = 'AP_STORE_LOGO_DATA_URL';

function doGet(e) {
  const view = (e && e.parameter && e.parameter.view) ? String(e.parameter.view).toLowerCase() : 'cardapio';
  const template = HtmlService.createTemplateFromFile('Index');
  template.viewInicial = view === 'cozinha' ? 'cozinha' : 'cardapio';

  return template
    .evaluate()
    .setTitle(view === 'cozinha' ? 'Cozinha • AP Store' : 'Cardápio Digital • AP Store')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const acao = String(body.acao || '');
    let resposta;

    switch (acao) {
      case 'config':
        resposta = obterConfigInicial();
        break;
      case 'registrarPedido':
        resposta = registrarPedido(body.dadosPedido || body);
        break;
      case 'consultarPedidos':
        resposta = consultarPedidosCliente(body.codigos || [], body.telefone || '');
        break;
      case 'autenticarAdmin':
        resposta = autenticarAdmin(body.senha || '');
        break;
      case 'listarPedidosCozinha':
        resposta = listarPedidosCozinha(body.senha || '');
        break;
      case 'atualizarStatusPedido':
        resposta = atualizarStatusPedido(body.senha || '', body.numeroPedido || '', body.novoStatus || '');
        break;
      case 'salvarItem':
        resposta = salvarItemCardapio(body.senha || '', body.item || {});
        break;
      case 'alternarStatus':
        resposta = alternarStatusItem(body.senha || '', body.id, Boolean(body.ativo));
        break;
      case 'excluirItem':
        resposta = excluirItemCardapio(body.senha || '', body.id);
        break;
      case 'salvarLogo':
        resposta = salvarLogoMarca(body.senha || '', body.logoDataUrl || '');
        break;
      default:
        resposta = { sucesso: false, mensagem: 'Ação inválida: ' + acao };
    }

    return ContentService
      .createTextOutput(JSON.stringify(resposta))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (erro) {
    return ContentService
      .createTextOutput(JSON.stringify({ sucesso: false, mensagem: 'Erro na API: ' + erro.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getItensIniciais_() {
  return [
    {
      id: 1,
      categoria: 'Pizzas',
      nome: 'Pizza Margherita Especial',
      descricao: 'Molho de tomate pelati, mussarela de búfala fresca, manjericão e azeite extravirgem.',
      preco: 49.90,
      imagem: 'https://images.unsplash.com/photo-1574071318508-1cdbab80d002?auto=format&fit=crop&w=600&q=80',
      ativo: true
    },
    {
      id: 2,
      categoria: 'Pizzas',
      nome: 'Pizza Calabresa Artesanal',
      descricao: 'Calabresa defumada fatiada fina, cebola roxa caramelizada, mussarela e orégano fresco.',
      preco: 52.00,
      imagem: 'https://images.unsplash.com/photo-1534308983496-4fabb1a015ee?auto=format&fit=crop&w=600&q=80',
      ativo: true
    },
    {
      id: 3,
      categoria: 'Massas',
      nome: 'Espaguete à Bolonhesa',
      descricao: 'Massa grano duro ao dente com ragu de carne cozido lentamente em molho rústico de tomates.',
      preco: 42.50,
      imagem: 'https://images.unsplash.com/photo-1551183053-bf91a1d81141?auto=format&fit=crop&w=600&q=80',
      ativo: true
    },
    {
      id: 4,
      categoria: 'Saladas',
      nome: 'Salada Caesar Clássica',
      descricao: 'Alface americana crocante, frango grelhado, croutons artesanais, lascas de parmesão e molho caesar.',
      preco: 32.00,
      imagem: 'https://images.unsplash.com/photo-1550304943-4f24f54ddde9?auto=format&fit=crop&w=600&q=80',
      ativo: true
    },
    {
      id: 5,
      categoria: 'Sobremesas',
      nome: 'Petit Gâteau de Chocolate',
      descricao: 'Bolinho quente de chocolate meio amargo com recheio cremoso e bola de sorvete de baunilha.',
      preco: 24.90,
      imagem: 'https://images.unsplash.com/photo-1624353365286-3f8d62daad51?auto=format&fit=crop&w=600&q=80',
      ativo: true
    }
  ];
}

function getAbaCardapio_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return null;

  let sheet = ss.getSheetByName(ABA_CARDAPIO);
  if (!sheet) {
    sheet = ss.insertSheet(ABA_CARDAPIO);
    sheet.appendRow(['ID', 'Categoria', 'Nome', 'Descricao', 'Preco', 'Imagem', 'Ativo']);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
    const iniciais = getItensIniciais_();
    sheet.getRange(2, 1, iniciais.length, 7).setValues(
      iniciais.map(item => [
        item.id, item.categoria, item.nome, item.descricao, item.preco, item.imagem, item.ativo ? 'SIM' : 'NAO'
      ])
    );
  }
  return sheet;
}

function lerTodosItens_() {
  const sheet = getAbaCardapio_();
  if (!sheet) return getItensIniciais_();

  const dados = sheet.getDataRange().getValues();
  if (dados.length <= 1) return [];

  const itens = [];
  for (let i = 1; i < dados.length; i++) {
    const row = dados[i];
    if (!row[0] && !row[2]) continue;
    itens.push({
      id: Number(row[0]),
      categoria: String(row[1] || ''),
      nome: String(row[2] || ''),
      descricao: String(row[3] || ''),
      preco: Number(row[4]) || 0,
      imagem: String(row[5] || ''),
      ativo: String(row[6]).toUpperCase() !== 'NAO'
    });
  }
  return itens;
}

function obterConfigInicial() {
  const props = PropertiesService.getScriptProperties();
  return {
    itens: lerTodosItens_().filter(i => i.ativo),
    logoDataUrl: props.getProperty(PROP_LOGO) || ''
  };
}

function autenticarAdmin(senha) {
  if (String(senha || '') !== ADMIN_SENHA) {
    return { sucesso: false, mensagem: 'Senha de administrador incorreta.' };
  }
  return {
    sucesso: true,
    itens: lerTodosItens_(),
    pedidos: lerPedidosProp_(),
    logoDataUrl: PropertiesService.getScriptProperties().getProperty(PROP_LOGO) || ''
  };
}

function listarPedidosCozinha(senha) {
  if (String(senha || '') !== ADMIN_SENHA) {
    return { sucesso: false, mensagem: 'Acesso não autorizado.' };
  }
  return {
    sucesso: true,
    pedidos: lerPedidosProp_(),
    logoDataUrl: PropertiesService.getScriptProperties().getProperty(PROP_LOGO) || ''
  };
}

function salvarLogoMarca(senha, logoDataUrl) {
  if (String(senha || '') !== ADMIN_SENHA) {
    return { sucesso: false, mensagem: 'Acesso não autorizado.' };
  }
  const props = PropertiesService.getScriptProperties();
  if (logoDataUrl) {
    props.setProperty(PROP_LOGO, String(logoDataUrl));
  } else {
    props.deleteProperty(PROP_LOGO);
  }
  return { sucesso: true, mensagem: 'Logo da marca atualizada!' };
}

function salvarItemCardapio(senha, item) {
  if (String(senha || '') !== ADMIN_SENHA) {
    return { sucesso: false, mensagem: 'Acesso não autorizado.' };
  }

  const sheet = getAbaCardapio_();
  if (!sheet) {
    return { sucesso: false, mensagem: 'Vincule o projeto a uma Planilha Google para persistir o cardápio.' };
  }

  const nome = String(item.nome || '').trim();
  const categoria = String(item.categoria || '').trim();
  const descricao = String(item.descricao || '').trim();
  const preco = Number(item.preco);
  const imagem = String(item.imagem || '').trim() || 'https://images.unsplash.com/photo-1546069901-ba9599a7e63c?auto=format&fit=crop&w=600&q=80';
  const ativoStr = item.ativo === false ? 'NAO' : 'SIM';

  if (!nome || !categoria || isNaN(preco) || preco <= 0) {
    return { sucesso: false, mensagem: 'Preencha nome, categoria e preço válido.' };
  }

  const dados = sheet.getDataRange().getValues();
  if (item.id) {
    for (let i = 1; i < dados.length; i++) {
      if (Number(dados[i][0]) === Number(item.id)) {
        sheet.getRange(i + 1, 1, 1, 7).setValues([[Number(item.id), categoria, nome, descricao, preco, imagem, ativoStr]]);
        return { sucesso: true, mensagem: 'Item atualizado!', itens: lerTodosItens_() };
      }
    }
  }

  let maiorId = 0;
  for (let i = 1; i < dados.length; i++) {
    const idAtual = Number(dados[i][0]) || 0;
    if (idAtual > maiorId) maiorId = idAtual;
  }
  sheet.appendRow([maiorId + 1, categoria, nome, descricao, preco, imagem, ativoStr]);
  return { sucesso: true, mensagem: 'Item adicionado!', itens: lerTodosItens_() };
}

function alternarStatusItem(senha, id, ativo) {
  if (String(senha || '') !== ADMIN_SENHA) {
    return { sucesso: false, mensagem: 'Acesso não autorizado.' };
  }
  const sheet = getAbaCardapio_();
  if (!sheet) return { sucesso: false, mensagem: 'Sem planilha vinculada.' };

  const dados = sheet.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (Number(dados[i][0]) === Number(id)) {
      sheet.getRange(i + 1, 7).setValue(ativo ? 'SIM' : 'NAO');
      return { sucesso: true, mensagem: ativo ? 'Item ativado.' : 'Item desativado.', itens: lerTodosItens_() };
    }
  }
  return { sucesso: false, mensagem: 'Item não encontrado.' };
}

function excluirItemCardapio(senha, id) {
  if (String(senha || '') !== ADMIN_SENHA) {
    return { sucesso: false, mensagem: 'Acesso não autorizado.' };
  }
  const sheet = getAbaCardapio_();
  if (!sheet) return { sucesso: false, mensagem: 'Sem planilha vinculada.' };

  const dados = sheet.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (Number(dados[i][0]) === Number(id)) {
      sheet.deleteRow(i + 1);
      return { sucesso: true, mensagem: 'Item excluído.', itens: lerTodosItens_() };
    }
  }
  return { sucesso: false, mensagem: 'Item não encontrado.' };
}

function lerPedidosProp_() {
  const raw = PropertiesService.getScriptProperties().getProperty(PROP_PEDIDOS);
  if (!raw) return [];
  try {
    return JSON.parse(raw);
  } catch (e) {
    return [];
  }
}

function registrarPedido(dadosPedido) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const numeroPedido = 'PED-' + Math.floor(100000 + Math.random() * 900000);
    const dataHora = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm:ss');

    const pedido = {
      numeroPedido: numeroPedido,
      dataHora: dataHora,
      status: 'Novo',
      cliente: dadosPedido.cliente,
      telefone: dadosPedido.telefone,
      endereco: dadosPedido.endereco,
      pagamento: dadosPedido.pagamento,
      observacoes: dadosPedido.observacoes || '',
      total: Number(dadosPedido.total) || 0,
      itens: dadosPedido.itens || []
    };

    const pedidos = lerPedidosProp_();
    pedidos.unshift(pedido);
    PropertiesService.getScriptProperties().setProperty(PROP_PEDIDOS, JSON.stringify(pedidos.slice(0, 100)));

    return { sucesso: true, numeroPedido: numeroPedido, dataHora: dataHora };
  } catch (erro) {
    return { sucesso: false, mensagem: 'Falha ao registrar pedido: ' + erro.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function atualizarStatusPedido(senha, numeroPedido, novoStatus) {
  if (String(senha || '') !== ADMIN_SENHA) {
    return { sucesso: false, mensagem: 'Acesso não autorizado.' };
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const pedidos = lerPedidosProp_();
    const atualizado = pedidos.map(p =>
      p.numeroPedido === numeroPedido ? Object.assign({}, p, { status: novoStatus }) : p
    );
    PropertiesService.getScriptProperties().setProperty(PROP_PEDIDOS, JSON.stringify(atualizado));
    return { sucesso: true, pedidos: atualizado };
  } catch (erro) {
    return { sucesso: false, mensagem: 'Falha ao atualizar status: ' + erro.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function consultarPedidosCliente(codigos, telefone) {
  const listaCodigos = Array.isArray(codigos)
    ? codigos.map(c => String(c || '').trim().toUpperCase()).filter(Boolean)
    : [];
  const foneDigitos = String(telefone || '').replace(/\D/g, '');

  const pedidos = lerPedidosProp_();
  const encontrados = pedidos.filter(p => {
    const pCod = String(p.numeroPedido || '').toUpperCase();
    const pFone = String(p.telefone || '').replace(/\D/g, '');
    const matchCodigo = listaCodigos.includes(pCod);
    const matchFone = foneDigitos.length >= 8 && pFone.endsWith(foneDigitos.slice(-8));
    return matchCodigo || matchFone;
  });

  return { sucesso: true, pedidos: encontrados.slice(0, 15) };
}

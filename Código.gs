function doGet(e) 
{
  const email        = Session.getActiveUser().getEmail();
  const planilha     = SpreadsheetApp.getActiveSpreadsheet();
  const abaPresencas = planilha.getSheetByName("Presença");
  const abaDados     = planilha.getSheetByName("Dados Membros");

  if (!email || !abaPresencas || !abaDados) 
  {
    return HtmlService.createHtmlOutput("Erro: verifique o e-mail ou as abas da planilha.");
  }

  const dadosRelacao = getDadosRelacao(abaDados);
  const dadosUsuario = dadosRelacao[email] || null;

  if (!dadosUsuario) 
  {
    // Primeiro acesso: formulário completo (nome, chave, observação)
    const template = HtmlService.createTemplateFromFile('formulario');
    template.email = email;
    return template.evaluate().setTitle('Cadastro e comentário');
  } 
  else 
  {
    // Usuário já cadastrado: mostrar apenas formulário de comentário
    const template = HtmlService.createTemplateFromFile('formComentario');
    template.email = email;
    template.nome  = dadosUsuario.nome;
    template.chave = dadosUsuario.chave || '';
    return template.evaluate().setTitle('Adicionar comentário');
  }
}

// Retorna objeto { email: { nome: "Fulano", chave: "123" } }
function getDadosRelacao(abaDados) 
{
  const ultimaLinha = abaDados.getLastRow();
  let dados = {};
  if (ultimaLinha > 1) {
    const valores = abaDados.getRange(2, 1, ultimaLinha - 1, 3).getValues(); // email, nome, chave
    valores.forEach(row => {
      const email = row[0];
      const nome  = row[1];
      const chave = row[2];
      if (email) dados[email] = { nome: nome, chave: chave };
    });
  }
  return dados;
}

function organizarDataCelula(value) 
{
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), "dd/MM/yyyy");
  return value ? value.toString() : "";
}

// Registra entrada ou saída com colunas: Nome | Dia | Entrada | Saída | Chave | Observação
function registrarPresenca(nome, chave, observacao, abaPresencas) 
{
  const agora       = new Date();
  const dataHoje    = Utilities.formatDate(agora, Session.getScriptTimeZone(), "dd/MM/yyyy");
  const horaAtual   = Utilities.formatDate(agora, Session.getScriptTimeZone(), "HH:mm:ss");
  const ultimaLinha = Math.max(abaPresencas.getLastRow(), 1);

  if (ultimaLinha > 1) 
  {
    const dadosPresencas = abaPresencas.getRange(2, 1, ultimaLinha - 1, 6).getValues();
    for (let i = 0; i < dadosPresencas.length; i++) 
    {
      const [nomeLinha, dataLinhaBruta, horaEntrada, horaSaida, chaveLinha, obsLinha] = dadosPresencas[i];
      const dataLinha = organizarDataCelula(dataLinhaBruta);

      if (nomeLinha === nome && dataLinha === dataHoje) 
      {
        // Caso 1: Entrada feita, Saída em branco -> preenche saída e adiciona observação
        if (!horaSaida) 
        {
          abaPresencas.getRange(i + 2, 4).setValue(horaAtual); // coluna D
          if (observacao && observacao.trim() !== "") 
          {
            const atual = obsLinha ? obsLinha.toString() : "";
            const novo  = atual ? (atual + "\n" + observacao) : observacao;
            abaPresencas.getRange(i + 2, 6).setValue(novo);
          }
          return "Horário de saída registrado para: " + nome;
        }
        // Caso 2: Entrada e Saída já existem -> cria nova linha para nova entrada
        break;
      }
    }
  }

  // Caso 3: Nova linha (primeira vez do dia ou terceira execução em diante)
  abaPresencas.insertRowBefore(2);
  abaPresencas.getRange(2, 1, 1, 6).setValues([[nome, dataHoje, horaAtual, "", chave || "", observacao || ""]]);
  return "Horário de entrada registrado para: " + nome;
}

// Salva nome e chave na Dados Membros e registra presença (usado no primeiro cadastro)
function salvarMembro(email, nome, chave, observacao) 
{
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const abaDados = planilha.getSheetByName("Dados Membros");
  
  abaDados.appendRow([email, nome, chave || ""]); // adiciona dados do nomo usuário

  const abaPresencas = planilha.getSheetByName("Presença");
  return registrarPresenca(nome, chave, observacao, abaPresencas);
}

// Salva apenas comentário (usado nas execuções seguintes) — encontra nome/chave e chama registrarPresenca
function salvarComentario(email, observacao) 
{
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const abaDados = planilha.getSheetByName("Dados Membros");
  const dados    = getDadosRelacao(abaDados);
  const usuario  = dados[email];

  if (!usuario) {return "Erro: usuário não encontrado na relação. Reabra o link e cadastre seu nome.";}

  const nome         = usuario.nome;
  const chave        = usuario.chave || "";
  
  const abaPresencas = planilha.getSheetByName("Presença");
  return registrarPresenca(nome, chave, observacao, abaPresencas);
}

// =================================================================
// ⚙️ PAINEL DE CONFIGURAÇÃO INDIVIDUAL DO COLABORADOR (NIBOSENSE)
// =================================================================
const CONFIG_USUARIO = {
  nomeAnalista: "Nome do Analista",
  emailAnalista: "analista@exemplo.com",
  dominioInterno: "@empresa",
  idPastaTranscricoes: "SEU_ID_DE_PASTA_AQUI",
  tokenHubspot: "SEU_TOKEN_HUBSPOT_AQUI",
  geminiApiKey: "SUA_CHAVE_GEMINI_AQUI",
  ownerIdFixa: "SEU_OWNER_ID_AQUI",

  termosIgnorarAgenda: [
    "almoço", "almoco", "interno", "break", "pausa", "intervalo",
    "stand up", "alinhamento", "jornada", "banca", "imersão", "hackaton", "daily", "sync"
  ],

  prefixosReuniao: [
    "R1", "R2", "R3", "R4", "Acomp", "Acompanhamento", "Reunião", "Reuniao", "Treinamento", "Kickoff", "WhatsApp"
  ]
};

// =================================================================
// 🚀 FUNÇÃO PRINCIPAL DE SINCRONIZAÇÃO NIBOSENSE
// =================================================================
function rodarSincronizacaoNiboSense() {
  Logger.log("====== INICIANDO NIBOSENSE (Drive -> Agenda -> Gemini -> HubSpot) ======");

  var pasta;
  try {
    pasta = DriveApp.getFolderById(CONFIG_USUARIO.idPastaTranscricoes);
  } catch (e) {
    Logger.log("⚠️ Erro ao acessar a pasta pelo ID: " + e.message);
    return;
  }

  var arquivos = pasta.getFiles();

  while (arquivos.hasNext()) {
    var arquivo = arquivos.next();
    var nomeArquivo = arquivo.getName();

    var desc = arquivo.getDescription() || "";
    if (desc.indexOf("NIBOSENSE_PROCESSADO") !== -1 || nomeArquivo.indexOf("✅") !== -1) {
      Logger.log("⏩ Arquivo já processado anteriormente: " + nomeArquivo);
      continue;
    }

    Logger.log("\n📝 Processando arquivo: \"" + nomeArquivo + "\"");

    var textoTranscricao = extrairTextoInteligente(arquivo);

    if (!textoTranscricao || textoTranscricao.trim().length === 0) {
      Logger.log("⏩ Ignorando arquivo de mídia ou sem texto. Passando para o próximo...");
      continue;
    }

    Logger.log("📄 Caracteres lidos: " + textoTranscricao.length);

    // Aplica o visto (✅) no nome do arquivo
    if (nomeArquivo.indexOf("✅") === -1) {
      try {
        arquivo.setName("✅ " + nomeArquivo);
      } catch (e) {
        Logger.log("⚠️ Erro ao aplicar o visto no arquivo: " + e.message);
      }
    }

    // 2. Extrai data/hora e busca na Agenda
    var dataReuniao = arquivo.getLastUpdated();
    var dadosEvento = buscarEventoNaAgendaCS(dataReuniao, nomeArquivo);

    if (!dadosEvento) {
      Logger.log("⏩ Reunião interna ou evento não encontrado na Agenda. Pulando.");
      marcarArquivoComoProcessado(arquivo);
      continue;
    }

    Logger.log("📅 Reunião de Cliente Identificada: \"" + dadosEvento.titulo + "\"");
    Logger.log("✉️ E-mail do Cliente Encontrado: " + (dadosEvento.emailCliente || "Não identificado"));

    // 3. Busca Card no HubSpot (busca de Contato -> Negócio)
    var dealId = buscarDealNoHubspotPorEmailOuNome(dadosEvento.emailCliente, dadosEvento.titulo, textoTranscricao);

    if (!dealId) {
      Logger.log("⚠️ Card do cliente não localizado no HubSpot para: " + dadosEvento.titulo);
      continue;
    }

    // 4. Análise com Gemini
    var analiseJson = analisarComGeminiNiboSense(textoTranscricao, dadosEvento.titulo);
    if (!analiseJson) {
      Logger.log("❌ Falha na geração da análise pelo Gemini.");
      continue;
    }

    // 5. Publicação no HubSpot
    var sucesso = publicarNoHubspot(analiseJson, dealId);
    if (sucesso) {
      marcarArquivoComoProcessado(arquivo);
      Logger.log("✅ Processo concluído com sucesso no Card ID: " + dealId);
    }
  }

  Logger.log("====== SINCRONIZAÇÃO CONCLUÍDA ======");
}

// ============================================================
// 📅 BUSCA EVENTO NA AGENDA DO CS
// ============================================================
function buscarEventoNaAgendaCS(dataReuniao, nomeArquivo) {
  var emailCS = CONFIG_USUARIO.emailAnalista;
  var cal = CalendarApp.getCalendarById(emailCS);
  if (!cal) {
    Logger.log("⚠️ Calendário não encontrado para: " + emailCS);
    cal = CalendarApp.getDefaultCalendar();
  }

  var dataHoraInicio = extrairDataHoraNomeArquivo(nomeArquivo) || dataReuniao;
  var inicioJanela = new Date(dataHoraInicio.getTime() - (15 * 60 * 1000));
  var fimJanela = new Date(dataHoraInicio.getTime() + (30 * 60 * 1000));

  var eventos = cal.getEvents(inicioJanela, fimJanela);
  var dominioInterno = (CONFIG_USUARIO.dominioInterno || "@empresa").toLowerCase();

  for (var i = 0; i < eventos.length; i++) {
    var evt = eventos[i];
    if (evt.isAllDayEvent()) continue;

    var titulo = evt.getTitle().trim();
    var tituloLower = titulo.toLowerCase();

    var ehInterno = CONFIG_USUARIO.termosIgnorarAgenda.some(function(termo) {
      return tituloLower.indexOf(termo.toLowerCase()) !== -1;
    });

    if (ehInterno) {
      Logger.log("⏩ Ignorado evento interno por título: " + titulo);
      continue;
    }

    var convidados = evt.getGuestList();
    var emailCliente = null;
    var apenasInternos = true;

    for (var j = 0; j < convidados.length; j++) {
      var emailG = convidados[j].getEmail().toLowerCase();
      if (emailG.indexOf(dominioInterno) === -1 && emailG.indexOf("resource.calendar.google") === -1) {
        apenasInternos = false;
        emailCliente = emailG;
        break;
      }
    }

    if (apenasInternos && convidados.length > 0) {
      Logger.log("⏩ Ignorado evento com apenas convidados internos: " + titulo);
      continue;
    }

    return {
      titulo: titulo,
      emailCliente: emailCliente
    };
  }

  return null;
}

function extrairDataHoraNomeArquivo(nomeArquivo) {
  if (!nomeArquivo) return null;
  var match = nomeArquivo.match(/(\d{4})[\/\-](\d{2})[\/\-](\d{2})\s+(\d{2}):(\d{2})/);
  if (match) {
    var isoStr = match[1] + "-" + match[2] + "-" + match[3] + "T" + match[4] + ":" + match[5] + ":00-03:00";
    return new Date(isoStr);
  }
  return null;
}

// =================================================================
// 🎯 HUBSPOT - BUSCA CARD DE DEAL (PRIORIDADE TOTAL PARA PRODUTO)
// =================================================================
function buscarDealNoHubspotPorEmailOuNome(emailCliente, tituloEvento, textoTranscricao) {
  var urlSearchDeal = "https://api.hubapi.com/crm/v3/objects/deals/search";
  var ownerId = CONFIG_USUARIO.ownerIdFixa;

  if (emailCliente) {
    try {
      var urlContactSearch = "https://api.hubapi.com/crm/v3/objects/contacts/search";
      var payloadContact = {
        filterGroups: [{ filters: [{ propertyName: "email", operator: "EQ", value: emailCliente }] }]
      };

      var respContact = chamarHubSpot("POST", urlContactSearch, payloadContact);
      if (respContact && respContact.results && respContact.results.length > 0) {
        var contactId = respContact.results[0].id;

        var payloadDealContact = {
          filterGroups: [
            {
              filters: [
                { propertyName: "associations.contact", operator: "EQ", value: contactId },
                { propertyName: "hubspot_owner_id", operator: "EQ", value: ownerId }
              ]
            }
          ],
          sorts: [{ propertyName: "hs_lastmodifieddate", direction: "DESCENDING" }],
          limit: 10
        };

        var respDeals = chamarHubSpot("POST", urlSearchDeal, payloadDealContact);
        if (respDeals && respDeals.results && respDeals.results.length > 0) {
          var deals = respDeals.results;

          if (deals.length === 1) {
            Logger.log("🎯 Card único localizado via E-mail + Proprietário! Deal ID: " + deals[0].id);
            return deals[0].id;
          }

          Logger.log("⚠️ Cliente possui " + deals.length + " cards ativos. Analisando produto exato...");

          var tituloLower = (tituloEvento || "").toLowerCase();
          var transcricaoLower = (textoTranscricao ? textoTranscricao.substring(0, 10000).toLowerCase() : "");

          // NÍVEL 1: Prioridade MÁXIMA para nome do PRODUTO no Título
          for (var i = 0; i < deals.length; i++) {
            var dealName = (deals[i].properties.dealname || "").toLowerCase();

            // 1.1 WhatsApp
            var ehDealWpp = dealName.indexOf("whatsapp") !== -1 || dealName.indexOf("wpp") !== -1;
            var ehTituloWpp = tituloLower.indexOf("whatsapp") !== -1 || tituloLower.indexOf("wpp") !== -1;
            if (ehDealWpp && ehTituloWpp) {
              Logger.log("🎯 Card WhatsApp identificado com precisão pelo TÍTULO: " + deals[i].properties.dealname);
              return deals[i].id;
            }

            // 1.2 Módulo A
            var ehDealModA = dealName.indexOf("modulo a") !== -1 || dealName.indexOf("módulo a") !== -1;
            var ehTituloModA = tituloLower.indexOf("modulo a") !== -1 || tituloLower.indexOf("módulo a") !== -1;
            if (ehDealModA && ehTituloModA) {
              Logger.log("🎯 Card Módulo A identificado com precisão pelo TÍTULO: " + deals[i].properties.dealname);
              return deals[i].id;
            }

            // 1.3 Módulo B (se o título trouxer explicitamente o nome do produto)
            var ehDealModB = dealName.indexOf("modulo b") !== -1 || dealName.indexOf("módulo b") !== -1;
            var ehTituloModB = tituloLower.indexOf("modulo b") !== -1 || tituloLower.indexOf("módulo b") !== -1;
            if (ehDealModB && ehTituloModB) {
              Logger.log("🎯 Card Módulo B identificado com precisão pelo TÍTULO: " + deals[i].properties.dealname);
              return deals[i].id;
            }
          }

          // NÍVEL 2: Se NÃO tem outro produto no título, busca por etapas (R1, R2, R3, Onboarding)
          var temOutroProdutoNoTitulo = tituloLower.indexOf("whatsapp") !== -1 || tituloLower.indexOf("wpp") !== -1 ||
            tituloLower.indexOf("modulo a") !== -1 || tituloLower.indexOf("módulo a") !== -1;

          if (!temOutroProdutoNoTitulo) {
            for (var i = 0; i < deals.length; i++) {
              var dealName = (deals[i].properties.dealname || "").toLowerCase();
              if (dealName.indexOf("modulo b") !== -1 || dealName.indexOf("módulo b") !== -1) {
                var stageKeywords = ["r1", "r2", "r3", "r4", "onboarding"];
                for (var k = 0; k < stageKeywords.length; k++) {
                  if (tituloLower.indexOf(stageKeywords[k]) !== -1) {
                    Logger.log("🎯 Card Módulo B identificado por Etapa (" + stageKeywords[k] + "): " + deals[i].properties.dealname);
                    return deals[i].id;
                  }
                }
              }
            }
          }

          // NÍVEL 3: Análise via conteúdo da TRANSCRIÇÃO (se o título for genérico)
          for (var i = 0; i < deals.length; i++) {
            var dealName = (deals[i].properties.dealname || "").toLowerCase();

            if ((dealName.indexOf("whatsapp") !== -1) && (transcricaoLower.indexOf("whatsapp") !== -1 || transcricaoLower.indexOf("bot") !== -1)) {
              Logger.log("🎯 Card WhatsApp identificado pela TRANSCRIÇÃO: " + deals[i].properties.dealname);
              return deals[i].id;
            }
            if ((dealName.indexOf("modulo a") !== -1 || dealName.indexOf("módulo a") !== -1) && (transcricaoLower.indexOf("modulo a") !== -1 || transcricaoLower.indexOf("módulo a") !== -1)) {
              Logger.log("🎯 Card Módulo A identificado pela TRANSCRIÇÃO: " + deals[i].properties.dealname);
              return deals[i].id;
            }
          }

          // Fallback final: Card modificado mais recentemente
          Logger.log("⚠️ Título e Transcrição genéricos. Usando o Card modificado mais recentemente: " + deals[0].properties.dealname);
          return deals[0].id;
        }
      }
    } catch (e) {
      Logger.log("⚠️ Erro na busca por e-mail no HubSpot: " + e.message);
    }
  }

  return null;
}

// =================================================================
// 🧠 ANÁLISE IA GEMINI (Estrutura Completa e Regras Rígidas)
// =================================================================
function analisarComGeminiNiboSense(textoTranscricao, tituloEvento) {
  var key = (CONFIG_USUARIO.geminiApiKey || "").trim();
  if (!key) {
    Logger.log("❌ Chave da API do Gemini não configurada.");
    return null;
  }

  var nomeCS = (CONFIG_USUARIO.nomeAnalista || "CS").trim();
  var textoProcessar = textoTranscricao.length > 50000 ? textoTranscricao.substring(0, 50000) : textoTranscricao;

  var promptText =
    "Você é um especialista em Customer Success.\n" +
    "Sua tarefa é analisar a transcrição da reunião e gerar um JSON estruturado seguindo rigorosamente o padrão solicitado.\n\n" +

    "TÍTULO DA REUNIÃO: " + (tituloEvento || "Não informado") + "\n\n" +

    "DIRETRIZES DE EXTRAÇÃO DOS CAMPOS:\n" +
    "1. 'etapaReuniao': Identifique a etapa (ex: Onboarding, R1, R2, R3, etc.) EXTRAINDO DIRETAMENTE do TÍTULO DA REUNIÃO ou do áudio. Se o título começar com 'R3', registre a etapa exata de R3. Nunca force R1 se o título ou transcrição indicarem outra etapa.\n" +
    "2. 'riscoChurn': Avalie o risco ('Baixo', 'Médio', 'Alto').\n" +
    "3. 'resumoExecutivo': Escreva um texto fluido, rico e detalhado (15 a 20 linhas totais), dividido em 3 a 4 parágrafos curtos separados por quebra dupla (\\n\\n).\n" +
    "4. 'principaisPontos': Array com 3 a 5 tópicos curtos sobre os principais alinhamentos práticos. OBRIGATÓRIO: Se o cliente responder ou mencionar durante a reunião, inclua tópicos específicos registrando a QUANTIDADE DE CLIENTES que o escritório atende e o TAMANHO DA EQUIPE dele.\n" +
    "5. 'oQueMaisGostou': Array de 2 a 4 destaques positivos citados pelo cliente.\n" +
    "6. 'oQueMenosGostou': Array de dores ou dificuldades do sistema.\n" +
    "7. 'sugestoesProduto': Array focado EXCLUSIVAMENTE em sugestões de melhoria para o sistema ([Produto]: ...). Se não houver, retorne [].\n" +
    "8. 'temaProximaReuniao': Apenas o nome do módulo principal da próxima call.\n" +
    "9. 'pautaProximaCall': Array de tópicos específicos combinados para a próxima reunião.\n" +
    "10. 'pendenciasCliente': Lista detalhada das tarefas operacionais e documentos cobrados.\n" +
    "11. 'acoesCS': Próximas tarefas atribuídas ao CS " + nomeCS + " (deve incluir envio da gravação da reunião).\n" +
    "12. 'mensagensWhatsapp': Array com 1 ou 2 opções de MENSAGENS DE LEMBRETE PRÉ-REUNIÃO (para enviar 1 dia antes da próxima call, lembrando o horário e de checar os deveres de casa. Não usar agradecimento pós-reunião aqui).\n" +
    "13. 'emailFollowUp': Rascunho de e-mail estritamente narrativo em parágrafos (SEM listas numeradas tipo 1, 2, 3).\n\n" +

    "FORMATO JSON OBRIGATÓRIO (retorne APENAS JSON puro, sem markdown):\n" +
    "{\n" +
    '  "etapaReuniao": "...",\n' +
    '  "riscoChurn": "Baixo",\n' +
    '  "resumoExecutivo": "Parágrafo 1...\\n\\nParágrafo 2...",\n' +
    '  "principaisPontos": ["Ponto 1", "Ponto 2"],\n' +
    '  "oQueMaisGostou": ["Ponto positivo 1"],\n' +
    '  "oQueMenosGostou": ["Ponto de atenção 1"],\n' +
    '  "sugestoesProduto": [],\n' +
    '  "temaProximaReuniao": "...",\n' +
    '  "pautaProximaCall": ["Tópico 1"],\n' +
    '  "pendenciasCliente": ["Tarefa 1"],\n' +
    '  "acoesCS": ["Ação CS 1"],\n' +
    '  "mensagensWhatsapp": ["Mensagem 1"],\n' +
    '  "emailFollowUp": "Assunto: Resumo da Reunião...\\n\\nOlá, [Nome]!\\n\\nMuito obrigada pela participação...\\n\\nNa reunião de hoje, realizamos...\\n\\nPara o nosso próximo encontro...\\n\\nNossa próxima reunião ficou confirmada para...\\n\\nCaso tenha qualquer dúvida...\\n\\nAbraços,\\n' + nomeCS + '"\n' +
    "}\n\n" +

    "TRANSCRIÇÃO DA REUNIÃO:\n" + textoProcessar;

  var payload = {
    contents: [{ parts: [{ text: promptText }] }],
    generationConfig: { temperature: 0.1 }
  };

  var modelos = ["gemini-3.6-flash", "gemini-3.5-flash", "gemini-3.5-flash-lite"];

  for (var i = 0; i < modelos.length; i++) {
    var modeloAtual = modelos[i];
    var url = "https://generativelanguage.googleapis.com/v1beta/models/" + modeloAtual + ":generateContent?key=" + encodeURIComponent(key);

    for (var tentativa = 1; tentativa <= 2; tentativa++) {
      try {
        Logger.log("🧠 Chamando Gemini (" + modeloAtual + ") - Tentativa " + tentativa + "/2...");
        var response = UrlFetchApp.fetch(url, {
          method: "POST",
          contentType: "application/json",
          headers: { "x-goog-api-key": key },
          payload: JSON.stringify(payload),
          muteHttpExceptions: true
        });

        if (response.getResponseCode() === 200) {
          var json = JSON.parse(response.getContentText());
          if (json.candidates && json.candidates[0].content && json.candidates[0].content.parts[0].text) {
            var respTexto = json.candidates[0].content.parts[0].text
              .replace(/```json/gi, "")
              .replace(/```/g, "")
              .trim();
            return JSON.parse(respTexto);
          }
        } else if (response.getResponseCode() === 503 || response.getResponseCode() === 429) {
          Utilities.sleep(4000);
        } else {
          break;
        }
      } catch (e) {
        break;
      }
    }
  }

  return null;
}

// =================================================================
// 📌 PUBLICAÇÃO DA NOTA HUBSPOT
// =================================================================
function publicarNoHubspot(arg1, arg2) {
  if (!arg1 || !arg2) return false;

  // Auto-detecta se os parâmetros vieram invertidos
  var dealId, analise;
  if (typeof arg1 === "object" && (arg1.resumoExecutivo || arg1.etapaReuniao)) {
    analise = arg1;
    dealId = arg2;
  } else {
    dealId = arg1;
    analise = arg2;
  }

  var strDeal = JSON.stringify(dealId);
  var matchLongo = strDeal.match(/\d{5,12}/);
  var dealIdTexto = matchLongo ? matchLongo[0] : String(dealId).replace(/\D/g, "");

  if (!dealIdTexto) {
    Logger.log("❌ Deal ID numérico não localizado.");
    return false;
  }

  var etapa = analise.etapaReuniao || "Não informada";
  var risco = analise.riscoChurn || "Baixo";

  var bolaRisco = "🟢";
  var riscoLower = String(risco).toLowerCase();
  if (riscoLower.indexOf("médio") !== -1 || riscoLower.indexOf("medio") !== -1) {
    bolaRisco = "🟡";
  } else if (riscoLower.indexOf("alto") !== -1) {
    bolaRisco = "🔴";
  }

  var resumoTexto = analise.resumoExecutivo || "Resumo não disponível.";
  var resumoHtml = resumoTexto.split(/\n\n+/).map(function(p) {
    return "<p style='margin-bottom: 12px; line-height: 1.6; text-align: justify;'>" + p.trim() + "</p>";
  }).join("");

  var pontosList = analise.principaisPontos || analise.pontosAlinhamento || [];
  var pontosHtml = pontosList.map(function(item) {
    return "<li style='margin-bottom: 6px;'>" + item + "</li>";
  }).join("");

  var maisGostouHtml = (analise.oQueMaisGostou || []).map(function(item) {
    return "<li style='margin-bottom: 6px;'>✅ " + item + "</li>";
  }).join("");

  var menosGostouHtml = (analise.oQueMenosGostou || []).map(function(item) {
    return "<li style='margin-bottom: 6px;'>⚠️ " + item + "</li>";
  }).join("");

  var sugestoesList = (analise.sugestoesProduto || []);
  var conteudoCaixaAmarela = "";

  if (sugestoesList.length > 0) {
    conteudoCaixaAmarela = "<ul style='padding-left: 20px; margin-bottom: 0;'>" +
      sugestoesList.map(function(item) { return "<li style='margin-bottom: 6px;'>💡 " + item + "</li>"; }).join("") +
      "</ul>";
  } else {
    conteudoCaixaAmarela = "<p style='margin: 0; color: #555; font-size: 13px;'>Nenhuma sugestão enviada</p>";
  }

  var caixaAmarelaHtml =
    "<div style='background-color: #fffde7; border-left: 4px solid #fbc02d; padding: 12px 16px; margin: 16px 0; border-radius: 4px;'>" +
      "<h4 style='margin-top: 0; color: #f57f17; font-size: 15px; margin-bottom: 6px;'>💡 Sugestão para o Time de Produto:</h4>" +
      conteudoCaixaAmarela +
    "</div>";

  var temaProxima = analise.temaProximaReuniao || "A alinhar";
  var pautaProxima = (analise.pautaProximaCall || []).map(function(item) {
    return "<li style='margin-bottom: 6px;'>🎯 " + item + "</li>";
  }).join("");

  var pendenciasHtml = (analise.pendenciasCliente || []).map(function(item) {
    return "<li style='margin-bottom: 6px;'>" + item + "</li>";
  }).join("");

  var acoesCsList = Array.isArray(analise.acoesCS) ? analise.acoesCS.slice() : [];
  var jaTemGravacao = acoesCsList.some(function(item) {
    return String(item).toLowerCase().indexOf("gravação") !== -1 || String(item).toLowerCase().indexOf("gravacao") !== -1;
  });

  if (!jaTemGravacao) {
    acoesCsList.unshift("Enviar o link da gravação da reunião.");
  }

  var acoesCsHtml = acoesCsList.map(function(item) {
    return "<li style='margin-bottom: 6px;'>" + item + "</li>";
  }).join("");

  var wppList = (analise.mensagensWhatsapp || []);
  var wppHtml = wppList.map(function(msg) {
    return "<p style='margin-bottom: 8px;'>💬 <i>\"" + msg + "\"</i></p>";
  }).join("");

  var emailTxt = (analise.emailFollowUp || analise.rascunhoEmail || "").replace(/\n/g, "<br>");

  var notaBody =
    "<h2>📌 Análise da Reunião - NiboSense</h2>" +
    "<p style='font-size: 14px;'><b>Etapa:</b> " + etapa + " / <b>Risco de Churn:</b> " + bolaRisco + " <i>" + risco + "</i></p>" +
    "<hr>" +
    "<h3>📄 Resumo Executivo</h3>" +
    resumoHtml +
    "<br>" +

    "<h3>🎯 Principais Pontos & Alinhamentos</h3>" +
    "<ul style='padding-left: 20px;'>" + (pontosHtml || "<li>Nenhum ponto específico registrado.</li>") + "</ul>" +
    "<br>" +

    "<h3>💡 Percepção do Cliente & Dores (Feedback)</h3>" +
    "<p><b>O que o cliente MAIS gostou:</b></p>" +
    "<ul style='padding-left: 20px;'>" + (maisGostouHtml || "<li>✅ Nenhum destaque específico.</li>") + "</ul>" +

    "<p><b>Dificuldades / Dores do Sistema:</b></p>" +
    "<ul style='padding-left: 20px;'>" + (menosGostouHtml || "<li>⚠️ Nenhuma dificuldade reportada.</li>") + "</ul>" +

    caixaAmarelaHtml +

    "<h3>📌 Tema da Próxima Reunião</h3>" +
    "<p style='margin-bottom: 8px; font-size: 14px; color: #444;'><b>Foco do Encontro:</b> <i>" + temaProxima + "</i></p>" +
    "<ul style='padding-left: 20px;'>" + (pautaProxima || "<li>🎯 Pauta a ser definida.</li>") + "</ul>" +
    "<br>" +

    "<h3>🚀 Próximos Passos</h3>" +
    "<p><b>📌 Pendências do Cliente:</b></p>" +
    "<ul style='padding-left: 20px;'>" + (pendenciasHtml || "<li>Nenhuma pendência registrada.</li>") + "</ul>" +

    "<p><b>🛠️ Próximas Ações da CS:</b></p>" +
    "<ul style='padding-left: 20px;'>" + acoesCsHtml + "</ul>" +
    "<br>" +

    "<div style='background-color: #e8f5e9; border-left: 4px solid #4caf50; padding: 12px 16px; margin: 16px 0; border-radius: 4px;'>" +
      "<h4 style='margin-top: 0; color: #2e7d32; font-size: 15px; margin-bottom: 8px;'>📱 Sugestão de Mensagem para WhatsApp <span style='font-weight: normal; font-size: 12px; color: #555;'>(Lembrete Pré-Reunião / Envio antes do próximo encontro)</span></h4>" +
      (wppHtml || "<p style='margin: 0; font-size: 13px; color: #555;'>💬 <i>\"Olá! Passando para lembrar do nosso próximo encontro. Qualquer dúvida, estou à disposição!\"</i></p>") +
    "</div>" +

    "<div style='background-color: #f4f8fb; border-left: 4px solid #2196f3; padding: 12px 16px; margin: 16px 0; border-radius: 4px;'>" +
      "<h4 style='margin-top: 0; color: #1565c0; font-size: 15px; margin-bottom: 8px;'>✉️ Rascunho de E-mail de Follow-up</h4>" +
      "<div style='font-family: inherit; font-size: 13px; line-height: 1.6; color: #333;'>" + emailTxt + "</div>" +
    "</div>";

  // ETAPA 1: Criação da nota
  var urlNote = "https://api.hubapi.com/crm/v3/objects/notes";
  var payloadSimples = {
    properties: {
      hs_note_body: notaBody,
      hs_timestamp: new Date().toISOString()
    }
  };

  var resSimples = chamarHubSpot("POST", urlNote, payloadSimples);

  var noteId = null;
  if (resSimples) {
    if (typeof resSimples.getContentText === "function") {
      try { noteId = JSON.parse(resSimples.getContentText()).id; } catch (e) {}
    } else if (typeof resSimples === "object") {
      noteId = resSimples.id || (resSimples.properties ? resSimples.properties.hs_object_id : null);
    }
  }

  if (!noteId) {
    Logger.log("❌ Falha ao criar a nota no HubSpot.");
    return false;
  }

  // ETAPA 2: Associação ao Deal
  var urlAssoc = "https://api.hubapi.com/crm/v3/objects/notes/" + noteId + "/associations/deals/" + dealIdTexto + "/note_to_deal";
  chamarHubSpot("PUT", urlAssoc, null);

  Logger.log("📌 Nota publicada e vinculada ao Deal " + dealIdTexto + " com SUCESSO!");
  return true;
}

// ============================================================
// 🔌 REQUISIÇÃO AUXILIAR HUBSPOT
// ============================================================
function chamarHubSpot(metodo, url, payload) {
  var token = CONFIG_USUARIO.tokenHubspot || "";

  if (!token) {
    Logger.log("❌ Token do HubSpot não foi encontrado no CONFIG_USUARIO.");
    return null;
  }

  var options = {
    method: metodo,
    contentType: "application/json",
    headers: { Authorization: "Bearer " + token.trim() },
    muteHttpExceptions: true
  };

  if (payload) options.payload = JSON.stringify(payload);

  var res = UrlFetchApp.fetch(url, options);
  if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) {
    return JSON.parse(res.getContentText());
  } else {
    Logger.log("⚠️ Erro na resposta do HubSpot (Status " + res.getResponseCode() + "): " + res.getContentText());
  }
  return null;
}

// ============================================================
// 🏷️ MARCAR ARQUIVO COM VISTO NO NOME E DESCRIÇÃO
// ============================================================
function marcarArquivoComoProcessado(arquivo) {
  try {
    arquivo.setDescription("NIBOSENSE_PROCESSADO");
    var nomeAtual = arquivo.getName();
    if (nomeAtual.indexOf("✅") === -1) {
      arquivo.setName("✅ " + nomeAtual);
    }
    Logger.log("🏷️ Arquivo marcado com visto: " + arquivo.getName());
  } catch (e) {
    Logger.log("⚠️ Erro ao marcar arquivo: " + e.message);
  }
}

// =================================================================
// 📄 EXTRAÇÃO DE TEXTO INTELIGENTE (Com Trava de Vídeo/Tamanho)
// =================================================================
function extrairTextoInteligente(arquivo) {
  try {
    var mime = arquivo.getMimeType();
    var nome = arquivo.getName();
    var tamanhoMB = arquivo.getSize() / (1024 * 1024);

    // 1. Ignora Vídeos, Áudios e Arquivos com mais de 10MB
    if (mime.indexOf("video") !== -1 || mime.indexOf("audio") !== -1 || tamanhoMB > 10) {
      Logger.log("⏩ Arquivo ignorado por ser mídia ou grande demais (" + nome + " - " + tamanhoMB.toFixed(1) + "MB)");
      return "";
    }

    // 2. Google Docs nativo
    if (mime === MimeType.GOOGLE_DOCS) {
      return DocumentApp.openById(arquivo.getId()).getBody().getText();
    }
    // 3. Arquivo de texto puro (TXT)
    else if (mime === MimeType.PLAIN_TEXT) {
      return arquivo.getBlob().getDataAsString();
    }
    // 4. Outros documentos (apenas se menor que 10MB)
    else {
      Logger.log("🔄 Documento não-nativo. Convertendo temporariamente para extrair texto...");
      var url = "https://www.googleapis.com/drive/v3/files/" + arquivo.getId() + "/copy";
      var token = ScriptApp.getOAuthToken();

      var payload = { mimeType: MimeType.GOOGLE_DOCS };
      var options = {
        method: "POST",
        headers: { "Authorization": "Bearer " + token },
        contentType: "application/json",
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      };

      var res = UrlFetchApp.fetch(url, options);
      if (res.getResponseCode() === 200) {
        var tempFile = JSON.parse(res.getContentText());
        var textoExtraido = DocumentApp.openById(tempFile.id).getBody().getText();
        DriveApp.getFileById(tempFile.id).setTrashed(true);
        return textoExtraido;
      }
    }
  } catch (e) {
    Logger.log("⚠️ Erro na leitura inteligente do arquivo: " + e.message);
  }
  return "";
}

# NiboSense — Análise de Reuniões e Integração com CRM (Google Apps Script)

Script em Google Apps Script que lê transcrições de reuniões no Google Drive, cruza informações com a Google Agenda, gera um resumo estruturado com a API Gemini e publica notas formatadas no HubSpot CRM.

## Funcionalidades
- Leitura inteligente de transcrições (Google Docs, TXT e documentos convertidos temporariamente) com bloqueio de arquivos de mídia ou muito grandes.
- Identificação do evento na agenda e filtragem de reuniões internas.
- Busca do negócio/card correspondente no CRM e análise estruturada em JSON via Gemini.
- Publicação de nota formatada em HTML e vinculação automática ao registro do negócio.

## Configuração
1. Crie um repositório no GitHub e adicione este script (ex.: `nibosense.gs`) e este `README.md`.
2. No Google Apps Script, configure os campos de `CONFIG_USUARIO` (ID da pasta, tokens/chaves, proprietário e termos de filtro).
3. Execute `rodarSincronizacaoNiboSense` manualmente uma vez para autorizar as permissões e configure um acionador de tempo se desejar execução periódica.

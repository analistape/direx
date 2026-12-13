# Direx · Consulta da Diretoria

Aplicativo web (abre no navegador do celular) para a Diretoria Geral de Monitoramento dos Contratos de Gestão (DGMCG/SES-PE) fazer perguntas sobre contratos de gestão, termos aditivos, leis, pareceres da CTAI e pagamentos às OSS. A resposta mostra de onde veio cada informação, vira PDF e pode ser enviada por WhatsApp ou e-mail.

## Como funciona

- **Tela** (`index.html`): fica aqui no GitHub Pages.
- **Motor** (`apps-script/Code.gs`): roda no Google Apps Script com a conta da DGMCG. Ele:
  - lê as pastas do Drive "LEIS E DECRETOS" e "PDF PARECERES CTAI" e monta um índice numa planilha;
  - busca a cada 6 horas os dados de pagamento do GAOCG (SOF, notas de empenho, recibos e cadastro das unidades);
  - responde às perguntas com IA (Gemini), usando só esses documentos e dados;
  - gera o PDF da resposta.

## Chaves (nunca no código)

Ficam em Apps Script > Configurações do projeto > Propriedades do script:

| Propriedade | O que é |
|---|---|
| `GEMINI_API_KEY` | chave da IA (Gemini) |
| `GAOCG_CHAVE` | chave de leitura da API do GAOCG |
| `PIN` | código de acesso da tela |

## Instalação do motor

1. Crie um projeto em script.google.com e cole `apps-script/Code.gs`.
2. Em Serviços, adicione **Drive API**.
3. Preencha as Propriedades do script.
4. Rode `configurar` e autorize.
5. Implantar > Nova implantação > App da Web: executar como **Eu**, acesso **Qualquer pessoa**.
6. Copie a URL `/exec` e cole em `index.html`, na linha `var API = '...'`.

Desenvolvido por Cleuton Vieira.

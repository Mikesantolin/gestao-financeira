# Controle Financeiro: guia de instalação e uso

Planilha: https://docs.google.com/spreadsheets/d/17W1C9746jMe3I3MbCltKR0i-w9YPEz5449PUQsec9YY/edit

## 1. Instalar o script (uma vez, cerca de 10 minutos)

1. Abra a planilha e vá em **Extensões > Apps Script**.
2. Apague o conteúdo do arquivo `Código.gs`, cole o conteúdo de `Codigo.gs` (desta pasta) e clique em **Salvar**.
3. Em **Configurações do projeto** (ícone de engrenagem), defina o fuso horário como `(GMT-03:00) São Paulo`.
4. Volte para a planilha e recarregue a página. Vai aparecer o menu **Controle Financeiro**.
5. **Controle Financeiro > Configurar acesso ao Pluggy**: informe o Client ID, o Client Secret e o Item ID da conexão do Santander no MeuPluggy. Na primeira vez o Google pede autorização: revise as permissões e aceite (o aviso "app não verificado" é normal para scripts pessoais: Avançado > Acessar).
6. **Controle Financeiro > Testar conexão**: confere se as contas (conta corrente e cartão) aparecem.
7. **Controle Financeiro > Sincronizar agora**: importa os últimos 180 dias (ajustável em Config).
8. **Controle Financeiro > Instalar automações**: sincronização diária, resumo semanal e fechamento mensal.

### Onde achar o Item ID
No painel da Pluggy (dashboard.pluggy.ai), na sua aplicação, a conexão feita com o MeuPluggy aparece como um *item*. O ID é um código no formato `xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx`.

## 2. Primeira conferência (depois da 1ª sincronização)

- **Sinais do cartão:** na aba Lançamentos, compras do cartão devem aparecer com valor negativo. Se aparecerem positivas, mude *Inverter sinal do cartão de crédito* para **Sim** na aba Config, apague as linhas do cartão e sincronize de novo.
- **Pagamento de fatura:** o pagamento da fatura pela conta corrente deve cair em *Pagamento de fatura* (grupo Ignorar), senão o gasto conta duas vezes. Se a descrição usada pelo Santander for outra, adicione uma regra.
- **Sem categoria:** filtre a coluna Categoria por *Sem categoria* e escolha a categoria certa na lista. Para não repetir, crie regras na aba Regras e use **Recategorizar "Sem categoria"**.

## 3. Preencher

- **Config:** salário líquido, dia do recebimento e e-mail para alertas.
- **Categorias:** o orçamento mensal de cada categoria (depois de ver 1 a 3 meses de histórico).
- **Projeção:** contas fixas e recorrentes (troque a linha de exemplo).

## 4. Como cada aba funciona

| Aba | Para que serve |
|---|---|
| Orçamento | Mês atual: renda, essenciais x ajustáveis, comparação com 50/30/20 e situação por categoria |
| Dashboard | Últimos 12 meses por grupo, gráfico e gastos por categoria mês a mês |
| Lançamentos | Todas as transações. Colunas A a I vêm do script; J a M são calculadas |
| Categorias | Lista de categorias, grupo, orçamento e natureza (Fixo/Variável) |
| Regras | Palavras-chave para categorizar. A primeira regra que combinar vence |
| Projeção | Próximos 6 meses: renda, contas fixas, parcelas e média de gastos variáveis |
| Parcelas | Parcelas futuras do cartão, recalculadas a cada sincronização |
| Metas | Para a fase de metas |
| Config | Parâmetros e status da última sincronização |

## 5. Rotina

- **Automático:** sincronização diária (7h), alerta por e-mail quando uma categoria chega a 80% e a 100% do orçado, resumo toda segunda (8h) e fechamento no dia 1 (9h).
- **Você, por semana (5 min):** revisar os *Sem categoria*.
- **Você, por mês (15 min):** ler o fechamento e ajustar orçamentos.
- **Venda de bens (ex.: carro):** classifique como *Receita extraordinária*, assim ela não infla a renda mensal.

## 6. Próximas fases

- Fase 2: chatbot no Telegram para consultas.
- Fase 3: metas financeiras.
- Fase 4: planilha da sua esposa e visão do casal.

## Segurança

- As credenciais ficam nas propriedades do usuário do script, não na planilha.
- O consentimento do Open Finance tem validade. Quando vencer, renove pelo app do Santander/MeuPluggy. A aba Config mostra o erro se a sincronização falhar.
- Para revogar tudo: remova as automações, apague as credenciais (Configurar acesso) e revogue o consentimento no app do Santander.

# Minhas Finanças

App pessoal de controle de ganhos e gastos (painel com gráficos, lançamentos, calendário de contas, calculadora e metas).

- **Front-end:** este repositório, publicado no GitHub Pages.
- **Dados:** ficam na planilha Google "Controle Financeiro", acessada por uma API em Google Apps Script (`apps-script/Code.gs`).
- **Acesso:** toda leitura e gravação exige a chave de acesso, digitada uma vez em cada aparelho e guardada só nele (localStorage). A chave **não** está neste repositório.

Nenhum dado financeiro é salvo no GitHub.

## Metas

A aba **Metas** acompanha quanto já foi guardado para cada objetivo, o % da meta e a previsão pelo plano mensal.

- Na planilha, o script cria as abas **Metas** (uma linha por meta: valor alvo, prazo, aporte mensal, início e rendimento ao mês) e **Aportes** (cada aporte, retirada ou rendimento). Para criar as abas: menu da planilha > *Criar abas de metas*, ou rodando `setup`.
- Um aporte pode ir também para o extrato como gasto na categoria "Caixinha Nubank". Ao excluir o aporte, esse lançamento sai junto.
- Depois de mudar o `Code.gs`, é preciso colar o código no editor do Apps Script e publicar uma nova versão da mesma implantação (Implantar > Gerenciar implantações > Editar > Nova versão), para o endereço da API continuar o mesmo.

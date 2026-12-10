# ME42 - Exclusão em massa de itens de Solicitação de Cotação (RFQ)

Macro VBA ligada ao Excel que elimina itens de RFQs enviadas ao Ariba via transação ME42 (SAP GUI Scripting).

## Arquivos

| Arquivo | O que é |
|---|---|
| `ME42_Exclusao_Massa_Modelo.xlsx` | Planilha modelo (aba `Exclusao_RFQ` + aba `Instrucoes`) |
| `ME42_Exclusao_Massa.bas` | Módulo VBA para importar no Excel (Alt+F11 > Arquivo > Importar) |
| `me42_gravacao_original.vbs` | Gravação original do SAP GUI usada como base (1 RFQ, 1 item) |

## Instalação

1. Abrir o modelo e salvar como `.xlsm`.
2. Alt+F11 > Arquivo > Importar arquivo > `ME42_Exclusao_Massa.bas`.
3. Desenvolvedor > Inserir > Botão (Controle de Formulário) > atribuir `ExcluirItensCotacao`.
   Sem a guia Desenvolvedor: Inserir > Formas > botão direito > Atribuir macro. Ou Alt+F8.

## Uso

- Coluna A: nº da cotação (texto). Coluna B: item (10, 20...). Uma linha por item.
- `B2 = S`: modo teste, só confere se a RFQ abre e o item existe, não altera nada.
- `B2 = N`: elimina e grava. Cada RFQ é aberta e gravada uma única vez.
- Resultado nas colunas C (Status), D (Mensagem SAP), E (Data/hora).
- Linhas com `OK - Eliminado` são puladas em reexecuções.

## Pré-requisitos

- SAP GUI aberto e logado, scripting habilitado (RZ11 `sapgui/user_scripting = TRUE`).
- A macro usa a primeira janela da primeira conexão SAP.

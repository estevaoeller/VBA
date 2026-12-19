# Macros VBA para Excel e Word

Coleção de macros VBA para automatizar rotinas recorrentes no Microsoft 365: calibração de modelos econômico-financeiros no Excel (GoalSeek e Solver) e padronização de relatórios no Word.

Os módulos `.bas` são a fonte versionada. O add-in `MacrosEE.xlam` reúne as macros do Excel para uso no dia a dia.

## Estrutura

```text
.
├── addins/
│   └── MacrosEE.xlam
├── excel/
│   ├── mef/
│   │   ├── ModeloMEF.bas          Contraprestação e taxa por GoalSeek e Solver; cenários
│   │   └── CenariosWACC.bas       Execução em lote de cenários de WACC
│   └── utilitarios/
│       └── AuditarDependentes.bas Auditoria de dependentes internos e externos
├── word/
│   ├── TabelaNormalizar.bas       Padroniza a tabela selecionada
│   ├── RodapeFonte.bas            Normaliza parágrafos de fonte abaixo de tabelas e figuras
│   ├── RodapeFonteFGV.bas         Insere "Fonte: Elaboração própria" e formata
│   └── ParagrafoJunto.bas         Aplica "manter com o próximo"
└── _arquivo/                      Versões superadas, mantidas só como referência
```

## Principais macros

| Arquivo | Macro | Função |
| --- | --- | --- |
| `excel/mef/ModeloMEF.bas` | `CALC_CP_GS`, `CALC_TJ_GS`, `CALC_CPeTJ_GS` | Calculam contraprestação e/ou taxa por GoalSeek. |
| `excel/mef/ModeloMEF.bas` | `CALC_CP_SV`, `CALC_TJ_SV`, `CALC_CPeTJ_SV` | Cálculos equivalentes com o Solver. |
| `excel/mef/ModeloMEF.bas` | `Rodar_Cenarios` | Percorre cenários e copia resultados para a tabela de controle. |
| `excel/mef/CenariosWACC.bas` | `ExecutarCenariosWACC` | Executa cenários de WACC e registra tempo e resultados. |
| `excel/utilitarios/AuditarDependentes.bas` | `AuditarDependentes` | Gera a aba `Auditoria` com os dependentes de um intervalo. |
| `word/TabelaNormalizar.bas` | `Macro_TABELA_NORMALIZAR` | Padroniza fonte, alinhamento, espaçamento e cabeçalho da tabela. |
| `word/RodapeFonte.bas` | `MACRO_RODAPE_NORMALIZAR` | Normaliza parágrafos de fonte e rodapé. |
| `word/RodapeFonteFGV.bas` | `MACRO_RODAPE_FONTE_FGV` | Insere o texto da fonte e aplica a formatação. |
| `word/ParagrafoJunto.bas` | `MACRO_JUNTO_PROX` | Mantém o parágrafo junto ao próximo. |

## Como usar

### Importar um módulo

1. Abra o Excel ou o Word e pressione `Alt + F11`.
2. No projeto desejado, clique com o botão direito em `Modules` e escolha `Import File...`.
3. Selecione o `.bas` correspondente.
4. Salve o arquivo como habilitado para macros (`.xlsm`, `.docm`).

### Usar o add-in do Excel

1. `Arquivo > Opções > Suplementos`.
2. Em `Gerenciar: Suplementos do Excel`, clique em `Ir...` e depois em `Procurar...`.
3. Selecione `addins/MacrosEE.xlam` e ative-o na lista.

## Requisitos

- Excel e/ou Word com suporte a VBA e macros habilitadas.
- Solver ativado no Excel para as rotinas `_SV` (`SolverReset`, `SolverOk`, `SolverSolve`).

## Cuidados antes de executar

- Faça uma cópia do arquivo antes de rodar macros que alteram células, tabelas ou formatação.
- Várias macros dependem de nomes de abas e endereços de células (`Resultados`, `H37`, `D45`, `H41`, `G41`, `B59:B73`, entre outros). Confira se o layout do modelo bate antes de rodar.
- Em macros com GoalSeek ou Solver, confirme que as fórmulas calculam corretamente antes de rodar em lote.

## Convenções do repositório

- Um módulo por arquivo, e o nome do arquivo igual ao `Attribute VB_Name`.
- Os `.bas` ficam em ANSI (cp1252) com fim de linha CRLF, como o editor do VBA exporta e importa. O `.gitattributes` garante isso.
- Dois módulos não podem definir a mesma macro, senão a importação conflita.
- Ao alterar uma macro no editor, exporte o módulo de novo, revise o diff e atualize este README se o comportamento mudar.

## Licença

A definir.

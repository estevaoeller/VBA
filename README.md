# Macros VBA para Excel e Word

Coleção de macros VBA para automatizar rotinas recorrentes no Microsoft 365: calibração de modelos econômico-financeiros no Excel (GoalSeek e Solver) e padronização de relatórios no Word.

Os módulos `.bas` são a fonte versionada. O add-in `MacrosEE.xlam` reúne as macros do Excel para uso no dia a dia.

## Estrutura

```text
.
├── addins/
│   └── MacrosEE.xlam
├── excel/
│   ├── mef/                              Modelo econômico-financeiro (MEF)
│   │   ├── CalculoCP_TJ.bas              Contraprestação e taxa por GoalSeek e Solver (motor único)
│   │   ├── ConvergenciaCP_TJ.bas         CP+TJ até convergir, com botão de parar
│   │   ├── CalculoCP_Secante.bas         CP+TJ por secante (experimental)
│   │   ├── Sensibilidade.bas             Grades de sensibilidade Opex x Capex (versão 3)
│   │   └── CenariosWACC.bas              Cenários de WACC em lote
│   └── utilitarios/
│       ├── PreparoParaEnvio.bas          Tudo no A1 com zoom 100%, checklist de envio, cópia datada
│       ├── AmbienteExcel.bas             Restaurar ambiente, alternar cálculo, recalcular tudo
│       ├── AuditoriaModelo.bas           Erros, fórmulas inconsistentes, constantes em fórmulas, vínculos, inventário
│       ├── AuditoriaDependentes.bas      Dependentes da seleção, na mesma aba e em outras abas
│       ├── FerramentasSelecao.bas        Converter em valores, copiar endereço, escala R$ / mil / milhões
│       ├── FerramentasVBA.bas            Exportar e importar módulos VBA da pasta de trabalho
│       └── NomesOcultos.bas              Torna visíveis os nomes definidos ocultos
├── word/
│   ├── TabelaNormalizar.bas              Padroniza a tabela selecionada
│   ├── RodapeFonte.bas                   Normaliza parágrafos de fonte
│   ├── RodapeFonteFGV.bas                Insere "Fonte: Elaboração própria" e formata
│   ├── ParagrafoJunto.bas                Aplica "manter com o próximo"
│   ├── RevisaoTexto.bas                  Localizar travessões, intervalos com "a", limpar espaços
│   └── PreparoParaEnvioWord.bas          Atualizar campos, checklist de envio, início com zoom 100%
├── _arquivo/                             Versões superadas, só como referência
└── LICENSE
```

## Principais macros

### Excel: modelo (MEF)

| Arquivo | Macro | Função |
| --- | --- | --- |
| `excel/mef/CalculoCP_TJ.bas` | `CALC_CPeTJ_GS` | Principal. Alterna GoalSeek na contraprestação (`H41`, VPL `D45` a zero) e na taxa (`G41`, ativo `D46` a zero), até 5 ciclos, parando antes se os dois resíduos ficarem abaixo de 0,01. |
| `excel/mef/CalculoCP_TJ.bas` | `CALC_CP_GS`, `CALC_TJ_GS` | GoalSeek só da contraprestação ou só da taxa. |
| `excel/mef/CalculoCP_TJ.bas` | `CALC_CP_SV`, `CALC_TJ_SV`, `CALC_CPeTJ_SV` | Equivalentes com o Solver. |
| `excel/mef/CalculoCP_TJ.bas` | `ZerarVPLeTJ` (função) | Para outras macros: calibra CP e TJ na aba informada, sem histórico. |
| `excel/mef/ConvergenciaCP_TJ.bas` | `CALC_CP_TJ_CONVERGE`, `PararConvergenciaCPTJ` | Repete CP e TJ até a tolerância, com GoalSeek ou Solver, e permite parar. |
| `excel/mef/CalculoCP_Secante.bas` | `CALC_CP_GS___` | Mesmo objetivo por secante e falsa posição, com cálculo manual. Experimental. |
| `excel/mef/Sensibilidade.bas` | `RodarSensibilidade` | Acha os blocos da aba `Sensibilidade` (`Calculado em:` na coluna F) e preenche as grades, com Opex nas linhas (`D90`) e Capex nas colunas (`D91`). No bloco de VCPM, resolve a contraprestação para VPL zero em cada célula. |
| `excel/mef/CenariosWACC.bas` | `ExecutarCenariosWACC` | Executa cenários de WACC na aba ativa e registra tempo e resultados. Usa `ZerarVPLeTJ`. |

### Excel: utilitários

| Arquivo | Macro | Função |
| --- | --- | --- |
| `PreparoParaEnvio.bas` | `TudoNoA1_Zoom100` | Em cada aba visível: A1 selecionada, rolagem no topo, zoom 100%. Desagrupa abas e termina na primeira. |
| `PreparoParaEnvio.bas` | `TudoNoA1_Zoom100_MantemAbaAtiva` | O mesmo, voltando para a aba em que você estava. |
| `PreparoParaEnvio.bas` | `ChecklistEnvioExcel` | Abas ocultas, vínculos externos, células com erro, cálculo manual, autor. Oferece rodar o "Tudo no A1". |
| `PreparoParaEnvio.bas` | `SalvarCopiaDatada` | `SaveCopyAs` com `_aammdd_hhmm` no nome, sem trocar o arquivo aberto. |
| `AmbienteExcel.bas` | `RestaurarAmbiente` | Desfaz tela congelada, eventos desligados, cálculo manual e barra de status presa. |
| `AmbienteExcel.bas` | `AlternarCalculo`, `CalcularTudoAgora` | Automático/manual e recálculo completo com tempo. |
| `AuditoriaModelo.bas` | `ProcurarErros` | Células com `#REF!`, `#DIV/0!`, `#N/D` etc., por aba. |
| `AuditoriaModelo.bas` | `FormulasInconsistentes` | Fórmula (em R1C1) diferente dos dois vizinhos iguais, ou valor digitado no meio de fórmulas. |
| `AuditoriaModelo.bas` | `ConstantesEmFormulas` | Números soltos dentro de fórmulas (ex.: `=A1*1,05`). Tolera 0, 1, 2, 12, 100 e 1000. |
| `AuditoriaModelo.bas` | `ListarVinculosExternos` | Fontes, células e nomes que apontam para outros arquivos. |
| `AuditoriaModelo.bas` | `InventarioAbas` | Uma linha por aba: visibilidade, área usada, fórmulas, constantes, erros, proteção. |
| `AuditoriaDependentes.bas` | `AuditarDependentes` | Dependentes da seleção, na mesma aba e em outras abas. |
| `FerramentasSelecao.bas` | `ConverterEmValores`, `CopiarEnderecoCompleto` | Fórmulas em valores (com confirmação) e endereço `Aba!A1` na área de transferência. |
| `FerramentasSelecao.bas` | `EscalaUnidade`, `EscalaMil`, `EscalaMilhoes`, `EscalaCiclar` | Formato de número em unidade, mil ou milhões, sem mudar o valor. |
| `FerramentasVBA.bas` | `ExportarModulosVBA`, `ImportarModulosVBA` | Guarda e restaura os módulos de uma pasta de trabalho. |
| `NomesOcultos.bas` | `ReexibirNomesOcultos` | Reexibe nomes definidos ocultos. |

As macros de `AuditoriaModelo` só leem: o relatório sai em uma pasta de trabalho nova, não salva.

### Word

| Arquivo | Macro | Função |
| --- | --- | --- |
| `word/TabelaNormalizar.bas` | `Macro_TABELA_NORMALIZAR` | Padroniza fonte, alinhamento, espaçamento e cabeçalho da tabela. |
| `word/RodapeFonte.bas` | `MACRO_RODAPE_NORMALIZAR` | Normaliza parágrafos de fonte e rodapé. |
| `word/RodapeFonteFGV.bas` | `MACRO_RODAPE_FONTE_FGV` | Insere o texto da fonte e aplica a formatação. |
| `word/ParagrafoJunto.bas` | `MACRO_JUNTO_PROX` | Mantém o parágrafo junto ao próximo. |
| `word/RevisaoTexto.bas` | `LocalizarTravessoes` | Vai ao próximo travessão e informa quantos existem. Não troca nada. |
| `word/RevisaoTexto.bas` | `IntervaloNumericoComA` | Números ligados por travessão curto viram `10 a 20`, com contagem e confirmação. |
| `word/RevisaoTexto.bas` | `LimparEspacos` | Espaços duplicados e espaços no fim do parágrafo. Um Ctrl+Z desfaz tudo. |
| `word/PreparoParaEnvioWord.bas` | `AtualizarTodosOsCampos` | Campos, sumários, cabeçalhos e rodapés; avisa se sobrou "Erro!". |
| `word/PreparoParaEnvioWord.bas` | `ChecklistEnvioWord` | Alterações registradas, comentários, autor, campos com erro; oferece atualizar e ir ao início. |
| `word/PreparoParaEnvioWord.bas` | `InicioDoDocumento_Zoom100` | Cursor no início e zoom 100%. |

As macros `CALC_*` registram o histórico em `Resultados!B59:B73`. As células usadas ficam todas nas constantes do topo de `CalculoCP_TJ.bas`: se o layout mudar, é lá que se ajusta. O Solver é chamado por `Application.Run`, então o projeto compila mesmo sem a referência ao `SOLVER.XLAM`; basta o suplemento estar ativo.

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
- Solver ativado no Excel para as rotinas `_SV`.
- Para `FerramentasVBA.bas`: no Excel, ligar `Confiar no acesso ao modelo de objeto do projeto do VBA` (Central de Confiabilidade).

## Cuidados antes de executar

- Faça uma cópia do arquivo antes de rodar macros que alteram células, tabelas ou formatação.
- Várias macros dependem de nomes de abas e endereços de células (`Resultados`, `H37`, `D45`, `H41`, `G41`, `B59:B73`, entre outros). Confira se o layout do modelo bate antes de rodar.
- Em macros com GoalSeek ou Solver, confirme que as fórmulas calculam corretamente antes de rodar em lote.

## Convenções do repositório

- Um módulo por arquivo, e o nome do arquivo igual ao `Attribute VB_Name`.
- Os `.bas` ficam em ANSI (cp1252) com fim de linha CRLF, como o editor do VBA exporta e importa. O `.gitattributes` garante isso.
- Dois módulos não podem definir a mesma macro, senão a importação conflita. O nome do módulo também não pode ser igual ao de uma macro dentro dele (impede `Application.Run`).
- Ao alterar uma macro no editor, exporte o módulo de novo, revise o diff e atualize este README se o comportamento mudar.

## Licença

MIT. Veja `LICENSE`.

## Notas de versão

**`Sensibilidade` versão 3 (20/12/2026)** (não testada no Excel; a v2 está em `_arquivo/SensibilidadeV2.bas`):

- Choques passam de `D8` e `D9` para `D90` (Opex, linhas) e `D91` (Capex, colunas), as células que `Premissas!H51` e `H49` leem na aba refeita. A v2 gravava em `D8`, que guarda a fórmula do canto do bloco de VPL, e a devolvia como valor fixo.
- Antes de rodar, confere os rótulos `C90` ("Opex") e `C91` ("Capex") e se `D90` e `D91` estão em zero; se não, para sem alterar nada.
- Bloco de VCPM: em cada célula, a contraprestação (`Resultados!H41`) é ajustada pelo método da secante até o VPL (`Resultados!D13`) ficar abaixo de R$ 1 em módulo, com a taxa do ativo financeiro (`G41`) fixa. Na v2 esse bloco repetia a VCPM da base. Nos demais blocos, a VCPM fica na base.
- Ao terminar ou cancelar, `D90`, `D91` e `H41` voltam ao estado original (fórmula como fórmula) e o modo de cálculo é restaurado.
- Teste sugerido: bloco de VCPM com 1 passo de 20% numa cópia do MEF, comparando os cantos e o centro com a grade gravada pelo motor Python.

**Revisão de dezembro de 2026** (macros novas e revisão das existentes; ainda não importadas no MEF v13):

- `CalculoCP_TJ`: seis rotinas de ~55 linhas viraram um motor único com as células em constantes. Saem `VPLZERO` e `VPLZERO_SOLVER` (não escreviam histórico e nunca apareceram nele). O GoalSeek agora confere se convergiu; o histórico traz ciclos e resíduos; a espera de 1 segundo e o laço de uma volta foram removidos; o estado da tela é restaurado em caso de erro.
- `CenariosWACC`: usava células do layout antigo (`D13`, `H42`, `D36`, `G42`) e quebrava ao cancelar a caixa de entrada. Agora usa o motor de `CalculoCP_TJ`, valida a entrada, aceita Esc e restaura o modo de cálculo. Confira `Y60`, `AB60:AD60` e `AE`, que não puderam ser verificados no modelo.
- `Sensibilidade`: passa a devolver o modo de cálculo que estava ligado (antes forçava Automático).
- `AuditoriaDependentes` (antes `AuditarDependentes`): a lógica de setas nunca listava dependentes de outras abas. Agora lê as fórmulas das outras abas. Gera relatório em pasta de trabalho nova, sem mexer no modelo, e trabalha sobre a seleção em vez de um intervalo fixo.
- Módulos renomeados para não coincidir com o nome da macro: `AuditarDependentes` virou `AuditoriaDependentes` e `ReexibirNomesOcultos` virou `NomesOcultos`. Os nomes das macros não mudaram.

# Projeto Copart

Aplicacao em Python para conferir descontos de coparticipacao de assistencia medica.

## Como usar

1. Instale a dependencia:

```powershell
pip install -r requirements.txt
```

2. Abra a interface:

```powershell
python main.py
```

3. Selecione:

- a planilha `9507_GERAL`, usada para a coluna **Copart enviada**;
- a planilha `Copart Geral`, usada para matricula, nome e descontos das rubricas de coparticipacao; quando os anos estiverem separados por abas, todas as abas com layout de Copart serao lidas;
- a planilha de `afastamentos`, usada para validar retornos que justificam desconto acumulado;
- a pasta onde o relatorio sera salvo.
- a planilha de `reembolsados`, usada para abater reembolsos ja processados;
- a base de `ativos`, que prevalece quando a matricula tambem existe no historico de desligados;
- a base de `desligados`, usada apenas para listar pessoas fora da base de ativos.

O periodo padrao comeca em `01/2021`. Quando o campo **Fim** fica em branco, o sistema usa automaticamente a competencia mais atual encontrada nas bases 9507 e copart. Nas bases historicas atuais, isso fecha em `mai/26`.

## Regra aplicada

- **Matricula e nome**: planilha `copart`, colunas `Nº pessoal` e `Nome do empregado ou candidato`.
- **Copart enviada**: planilha `9507`, coluna `Valor Co-participação`, agrupada por matricula e mes de vigencia.
- **Desconto**: planilha `Copart Geral`, usando todas as abas com layout de Copart, a coluna `Rubrica salarial` e a coluna `Montante`. Entram como desconto real as rubricas `3155`, `3157`, `3161`, `3162`, `3234`, `3239`, `3250`, `3252`, `3254`, `3302` e `9329`, alem de eventuais novas rubricas que nao sejam detalhe `9C...`, `9330`, `9332` nem ignoradas.
- **Boleto de copart**: a rubrica `9329` representa boleto lancado/emitido e nao abate a divida sozinha. A rubrica `9332` representa boleto pago e abate o saldo na propria competencia. Assim, quando existe copart enviada ou acumulada e parte foi descontada em folha, o boleto pago complementa esse abatimento; se passar da divida, o excesso entra como saldo negativo/reembolso.
- **9C como detalhe**: as rubricas `9CBH`, `9CDA`, `9CDC`, `9CDD`, `9CDE`, `9CHP`, `9CND`, `9CPO`, `9CQA` e `9CSP` representam saldo detalhado por operadora. Elas aparecem no detalhe do relatorio como `Acumulo informado`, mas nao entram na coluna `Desconto`.
- **9330 como fonte contabil do sistema**: a rubrica `9330` agrega os saldos das rubricas `9C...` por operadora e alimenta a coluna `Acumulo mes Seguinte Sistema`; ela nao entra na coluna `Desconto`.
- **Odonto fora do calculo**: rubrica `3166` nao entra nos descontos; na base `9507`, linhas com `Tipo plano` igual a `IODO` tambem sao ignoradas.
- **Jan/21 a jun/21 sem impacto de reembolso quando nao ha base conhecida**: nesse periodo inicial, descontos sem `Copart enviada` ou `Acumulo mes anterior` sao exibidos, mas nao entram na soma que gera saldo negativo/reembolso, pois o historico anterior das bases esta incompleto. Quando ja existe envio/acumulo no proprio calculo, a diferenca e apurada normalmente. A partir de jul/21, a regra normal passa a valer.
- **Competencia do desconto**: a coluna `Data de pagamento` e convertida para o mes anterior. Exemplo: pagamento em novembro entra como `out/25`.
- **Acumulo mes seguinte**: valor esperado pelo calculo do relatorio: `Copart enviada + Acumulo mes anterior - Pagamento efetivo`. O pagamento efetivo considera desconto de folha, remove boleto apenas lancado (`9329`) e soma boleto pago (`9332`).
- **Acumulo mes Seguinte Sistema**: valor que veio do sistema pela rubrica `9330`, exibido ao lado do acumulado esperado para conferencia.
- **Divergencia de acumulo**: quando `Acumulo mes Seguinte Sistema` vem preenchido e nao bate com o `Acumulo mes seguinte` calculado, a linha fica destacada e a situacao mostra `Divergencia acumulado sistema`.
- **Saldo negativo**: quando o `Acumulo mes seguinte` fica negativo, esse valor vira reembolso devido ao colaborador e nao entra no `Acumulo mes anterior` do mes seguinte.
- **Saldo pendente**: quando sobra saldo positivo ao final do periodo, o resultado fica como `Saldo pendente`, indicando copart enviada que ainda nao foi abatida por desconto.
- **Afastamento**: quando um desconto alto ocorre no mes de retorno ou no mes seguinte ao retorno de afastamento, o excesso negativo e tratado como descarga retroativa justificada e nao vira reembolso.
- **Ativo x desligado**: se a matricula esta na base de ativos, a pessoa e tratada como `Ativo`, mesmo que tambem exista na base historica de desligados. A pessoa so entra como `Desligado` quando nao aparece na base de ativos.

## Resultado final

- `Reembolsar`: o saldo final ficou negativo, indicando desconto maior que a divida.
- `Nada a fazer - reembolsado`: houve saldo negativo em algum mes, mas o saldo final nao esta negativo.
- `Nada a fazer`: nao foi encontrado saldo negativo.

O arquivo gerado possui:

- `Resumo`: uma linha por colaborador ativo, com status cadastral, resultado final e valor a reembolsar.
- `Desligados`: lista separada de matricula, nome e data de desligamento para pessoas encontradas nas bases analisadas, mas fora da base de ativos.
- `Relatorio visual`: historico mensal dos ativos a partir do primeiro mes com movimentacao relevante. Meses vazios antes da primeira movimentacao nao aparecem; depois do inicio do historico, o acompanhamento segue mes a mes ate a competencia final. Valores de reembolso e resultado final aparecem apenas na linha em que o problema foi identificado. Quando o volume passa do limite de linhas do Excel, o relatorio visual e dividido em abas numeradas.

Na aba `Relatorio visual`, digite nome ou matricula em `N2`; a celula `O2` gera um link para a primeira ocorrencia encontrada.

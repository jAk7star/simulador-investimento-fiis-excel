# Simulador de Investimento em Fundos Imobiliários (FIIs)

Quem começa a investir em Fundos Imobiliários geralmente esbarra nas mesmas dúvidas: *quanto preciso guardar por mês? Em quanto tempo chego lá? Quanto isso vai me render de aluguel mensal?* Em vez de fazer contas soltas toda vez que o salário cai, esta planilha funciona como um pequeno aplicativo: você preenche seus números em poucos campos e enxerga o plano completo na hora, sem precisar mexer em nenhuma fórmula.

> **Importante:** todos os valores que aparecem no arquivo (`Salário de R$ 5.000,00`, `Aporte de R$ 1.500,00`, `Taxa de 0,85% ao mês`) são apenas exemplos para demonstração.

---

## O que a planilha responde (e onde olhar)

Logo na primeira tela (`Simulador_FIIs`), o bloco principal responde às cinco perguntas essenciais de quem está planejando a carteira:

1. **Quanto investir por mês?** — Você informa em `D6:E6` (`aporte`).
2. **Por quantos anos?** — Você escolhe o prazo em `D7:E7` (`prazo_anos`).
3. **Qual a taxa de rendimento mensal?** — Puxada automaticamente das configurações (`D8:E8`, vinculada a `J8`).
4. **Quanto de patrimônio vai acumular?** — Calculado em `D9:E9`.
5. **Quanto vai receber de dividendos por mês?** — Calculado em `D10:E10`.

Abaixo desse resumo, a planilha abre três visões práticas:
- **Cenários de 2 a 30 anos (`B13:E19`)**: mostra como o tempo acelera o resultado para o mesmo aporte mensal.
- **Divisão por perfil (`B21:E30`)**: você escolhe entre *Conservador*, *Moderado* ou *Arrojado* na lista suspensa (`C22`) e vê quanto dinheiro vai para cada um dos 6 tipos de FIIs.
- **Reinvestir vs. Sacar (`B32:E36`)**: compara o patrimônio final de quem reinveste os dividendos todos os meses contra quem prefere sacar a renda mensal desde o início.

---

## Como as contas funcionam por baixo dos panos

### O efeito do tempo com `VF`
Para descobrir o patrimônio acumulado (`D9`, `J9` e na tabela de cenários `D15:D19`), a planilha usa a função **Valor Futuro (`VF`)**:

```excel
=VF(taxa_mensal; prazo_anos*12; -aporte)
```

Ela pega a taxa mensal, multiplica os anos por 12 para contar em meses e aplica o aporte mensal (com sinal negativo, que é o padrão do Excel para saídas de caixa).

### A divisão por perfil com `PROCV` e chave composta
Na aba de apoio `Base_Perfis`, cada linha combina o nome do perfil com o tipo de fundo na coluna `A` (`=B2&"|"&C2`), formando uma chave única como `Moderado|Tijolo - Logística`.

Na tela principal, a coluna `C` monta essa mesma chave usando o perfil que você escolheu na lista (`perfil_escolhido&"|"&B24`), e o `PROCV` traz o percentual exato:

```excel
=PROCV(C24; tabela_perfis; 4; FALSO)
```

Assim, basta trocar o perfil na lista para a tabela inteira e o gráfico de pizza se ajustarem sozinhos.

---

## Intervalos nomeados utilizados

Para evitar fórmulas cheias de endereços difíceis de ler (como `$D$6` ou `Base_Perfis!$A$2:$D$19`), os campos principais receberam nomes claros:

- `aporte` (`Simulador_FIIs!$D$6`) — quanto você investe por mês
- `prazo_anos` (`Simulador_FIIs!$D$7`) — duração do plano em anos
- `taxa_mensal` (`Simulador_FIIs!$J$8`) — rendimento mensal esperado da carteira
- `salario` (`Simulador_FIIs!$J$6`) — salário mensal de referência
- `sugestao_aporte` (`Simulador_FIIs!$J$7`) — cálculo automático de 30% do salário
- `perfil_escolhido` (`Simulador_FIIs!$C$22`) — perfil selecionado na lista suspensa
- `tabela_perfis` (`Base_Perfis!$A$2:$D$19`) — tabela de apoio com os percentuais

---

## Percentuais de cada perfil

Os pesos abaixo são **exemplos didáticos** para testar a ferramenta (não são recomendação de investimento) e cada coluna fecha em **100%**:

| Tipo de Fundo Imobiliário | Conservador | Moderado | Arrojado |
|---|---|---|---|
| Papel - CRI / Recebíveis | 35% | 25% | 10% |
| Tijolo - Logística | 25% | 25% | 25% |
| Tijolo - Shoppings | 15% | 20% | 20% |
| Fundo de Fundos (FOF) | 15% | 10% | 10% |
| Tijolo - Lajes Corporativas | 5% | 10% | 20% |
| Fiagro / Híbrido | 5% | 10% | 15% |
| **Total** | **100%** | **100%** | **100%** |

---

## O que foi adicionado além do modelo base

1. **Gráfico de Pizza dinâmico** para visualizar na hora como o aporte se divide entre os 6 tipos de FIIs conforme o perfil escolhido.
2. **Gráfico de Colunas** comparando o crescimento do patrimônio nos cenários de 2, 5, 10, 20 e 30 anos.
3. **Simulação paralela com 30% do salário** no bloco de Configurações Globais, mostrando quanto você acumularia se seguisse a regra dos 30%.
4. **Comparativo Reinvestimento vs. Saque** para deixar visível o peso dos juros compostos no longo prazo.
5. **Geração automatizada via Python** com o script [`gerar_simulador.py`](gerar_simulador.py), caso queira recriar ou adaptar a planilha [`simulador_fiis.xlsx`](simulador_fiis.xlsx) rapidamente.

---

## Prints da ferramenta em funcionamento

Mesma simulação (`Aporte = R$ 1.500,00`, `Prazo = 10 anos`, `Taxa = 0,85% a.m.`) comparando dois perfis na lista suspensa:

### Perfil Moderado
![Simulador FIIs - Perfil Moderado](screenshots/simulador_moderado.png)

### Perfil Conservador
![Simulador FIIs - Perfil Conservador](screenshots/simulador_conservador.png)


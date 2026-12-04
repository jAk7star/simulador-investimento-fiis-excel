# Simulador de Investimento em Fundos Imobiliários (FIIs) no Excel

Planilha interativa com visual de aplicativo desenvolvida em Excel para simular o acúmulo de patrimônio, a renda passiva mensal (dividendos) e a alocação do aporte em **6 tipos de Fundos Imobiliários**, de acordo com o perfil de investidor selecionado.

> **Nota:** Todos os valores presentes no arquivo (`Salário Mensal = R$ 5.000,00`, `Aporte = R$ 1.500,00`, `Taxa = 0,85% a.m.`) são dados fictícios de exemplo.

---

## 1. As 5 Perguntas de Negócio (e onde cada resposta aparece)

Na aba **`Simulador_FIIs`**, o bloco **1. Simulador Principal** responde diretamente às cinco perguntas:

| # | Pergunta de Negócio | Célula | Tipo |
|---|---|---|---|
| 1 | **Quanto investir por mês?** | `D6:E6` (`aporte`) | Entrada do usuário (ex: R$ 1.500,00) |
| 2 | **Por quantos anos?** | `D7:E7` (`prazo_anos`) | Entrada do usuário (ex: 10 anos) |
| 3 | **Qual a taxa de rendimento mensal?** | `D8:E8` (`=taxa_mensal`) | Calculada / vinculada às Configurações Globais (`J8`, ex: 0,85% a.m.) |
| 4 | **Quanto de patrimônio vai acumular?** | `D9:E9` | Calculada com `VF` (`=VF(taxa_mensal; prazo_anos*12; -aporte)`) |
| 5 | **Quanto vai receber de dividendos por mês?** | `D10:E10` | Calculada (`=D9*taxa_mensal`) |

---

## 2. Como `VF` e `PROCV` entram nos cálculos

### Função `VF` (Valor Futuro)
Utilizada tanto no **Simulador Principal** (`D9`) quanto na tabela de **Projeção de Cenários (2 a 30 anos)** (`D15:D19`) e na **Simulação com Aporte Sugerido de 30%** (`J9`):
```excel
=VF(taxa_mensal; prazo_anos*12; -aporte)
```
- **`taxa`**: `taxa_mensal` (rendimento mensal da carteira).
- **`nper`**: `prazo_anos * 12` (total de meses do investimento).
- **`pgto`**: `-aporte` (valor negativo por convenção de fluxo de caixa/saída mensal).

### Função `PROCV` com Chave Composta
Na aba de apoio **`Base_Perfis`**, a coluna `A` cria uma **chave composta** unindo o perfil e o tipo de FII:
```excel
=B2&"|"&C2
```
Exemplo: `Moderado|Tijolo - Logística`.

Na aba principal **`Simulador_FIIs`** (linhas `24` a `29`), a coluna `C` monta a mesma chave dinâmica usando o intervalo nomeado `perfil_escolhido` (`C22`), e a coluna `D` busca o percentual exato com `PROCV`:
```excel
=PROCV(C24; tabela_perfis; 4; FALSO)
```
Em seguida, a coluna `E` multiplica o percentual pelo `aporte` mensal (`=aporte*D24`).

---

## 3. Intervalos Nomeados Criados

| Nome | Referência | Finalidade |
|---|---|---|
| `aporte` | `Simulador_FIIs!$D$6` | Valor do aporte mensal informado |
| `prazo_anos` | `Simulador_FIIs!$D$7` | Prazo da simulação em anos |
| `taxa_mensal` | `Simulador_FIIs!$J$8` | Taxa de rendimento mensal da carteira |
| `salario` | `Simulador_FIIs!$J$6` | Salário mensal de referência |
| `sugestao_aporte` | `Simulador_FIIs!$J$7` | Sugestão de aporte equivalente a 30% do salário |
| `perfil_escolhido` | `Simulador_FIIs!$C$22` | Perfil selecionado na lista suspensa (Validação de Dados) |
| `tabela_perfis` | `Base_Perfis!$A$2:$D$19` | Tabela de apoio com chave composta, perfil, tipo de FII e percentual |

---

## 4. Percentuais por Perfil de Investidor

Os percentuais abaixo são **exemplos didáticos** (não constituem recomendação de investimento) e cada perfil soma exatamente **100%**:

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

## 5. Evoluções em relação à ferramenta base

Além da estrutura principal, foram adicionadas as seguintes melhorias:
1. **Gráfico de Pizza dinâmico** com a divisão do aporte entre os 6 tipos de FIIs, atualizado automaticamente ao trocar o perfil na lista suspensa.
2. **Gráfico de Colunas** comparando o patrimônio acumulado nos cenários de 2, 5, 10, 20 e 30 anos.
3. **Segunda simulação automática** no bloco de Configurações Globais comparando o patrimônio e os dividendos obtidos caso o usuário utilize a **sugestão de aporte de 30% do salário** (`sugestao_aporte`).
4. **Reprodutibilidade via Python**: o script [`gerar_simulador.py`](gerar_simulador.py) gera toda a planilha [`simulador_fiis.xlsx`](simulador_fiis.xlsx) de forma automatizada.

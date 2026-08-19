# Simulador de Investimentos em Excel

Projeto desenvolvido durante o bootcamp **Santander — Excel com IA e Claude**, disponibilizado pela [DIO](https://www.dio.me/). O objetivo é aplicar recursos intermediários e avançados do Microsoft Excel na construção de um simulador educacional de investimentos, reunindo projeção patrimonial, estimativa de dividendos e sugestão de distribuição mensal entre diferentes tipos de Fundos de Investimento Imobiliário (FIIs).

> **Aviso:** este projeto possui finalidade exclusivamente educacional. Os resultados são simulações matemáticas baseadas nos dados informados pelo usuário e não constituem recomendação de investimento. Os percentuais de alocação utilizados foram sugeridos pelo professor durante o curso e não foram definidos a partir de uma avaliação financeira individual.

## Objetivos do projeto

- Calcular uma sugestão de aporte mensal a partir do salário informado.
- Projetar o patrimônio acumulado com aportes mensais e juros compostos.
- Estimar dividendos mensais com base no patrimônio projetado e no rendimento informado.
- Comparar resultados em horizontes de 2, 5, 10, 20 e 30 anos.
- Permitir a seleção entre perfis Conservador, Moderado e Agressivo.
- Sugerir a distribuição do aporte entre seis categorias de FIIs.
- Apresentar visualmente a composição sugerida da carteira.
- Aplicar boas práticas de organização, validação, formatação e reutilização de fórmulas no Excel.

## Arquivo do projeto

- [`simulador-de-investimentos.xlsx`](./simulador-de-investimentos.xlsx): planilha principal do simulador.

## Estrutura da pasta de trabalho

A pasta de trabalho contém duas planilhas:

| Planilha | Visibilidade | Finalidade |
| --- | --- | --- |
| `Simulador` | Visível | Interface utilizada para inserir premissas, visualizar projeções, escolher o perfil e consultar a alocação sugerida. |
| `Base_Perfis` | Oculta | Base auxiliar com as combinações de perfil, tipo de FII e percentual sugerido usadas nas buscas da planilha principal. |

O arquivo não possui macros, tabelas dinâmicas ou conexões com fontes externas. Os cálculos são realizados exclusivamente por fórmulas do Excel.

## Como utilizar

Na aba `Simulador`, preencha as células de entrada na coluna D:

1. Informe o salário em `D11`.
2. Informe o rendimento da carteira em `D12`.
3. Consulte em `D13` a sugestão de investimento equivalente a 30% do salário.
4. Informe em `D16` o valor que será investido mensalmente.
5. Informe em `D17` o prazo desejado, em anos.
6. Informe em `D18` a taxa de rendimento mensal esperada.
7. Consulte o patrimônio acumulado em `D19` e a estimativa de dividendos mensais em `D20`.
8. Em `C31`, selecione um dos perfis disponíveis na lista suspensa.
9. Consulte a distribuição percentual e financeira sugerida entre os tipos de FII.

As taxas devem ser inseridas no formato percentual. Por exemplo, `1%` deve ser digitado como `1%`, e não como `1`.

## Entradas, cálculos e resultados

| Célula | Tipo | Descrição |
| --- | --- | --- |
| `D11` | Entrada | Salário informado pelo usuário. |
| `D12` | Entrada | Rendimento da carteira usado na estimativa de dividendos. |
| `D13` | Fórmula | Sugestão de investimento correspondente a 30% do salário. |
| `D16` | Entrada | Aporte mensal efetivamente escolhido. |
| `D17` | Entrada | Prazo da simulação, em anos. |
| `D18` | Entrada | Taxa de rendimento mensal usada na projeção. |
| `D19` | Fórmula | Patrimônio acumulado ao fim do prazo escolhido. |
| `D20` | Fórmula | Estimativa de dividendos mensais sobre o patrimônio acumulado. |
| `C23:C27` | Fórmulas | Patrimônio estimado nos cenários de 2, 5, 10, 20 e 30 anos. |
| `D23:D27` | Fórmulas | Dividendos estimados para cada cenário de tempo. |
| `C31` | Entrada validada | Perfil selecionado: Conservador, Moderado ou Agressivo. |
| `C32` | Fórmula | Replica o aporte mensal para alimentar a alocação da carteira. |
| `C35:C40` | Fórmulas | Percentuais sugeridos recuperados da base auxiliar. |
| `D35:D40` | Fórmulas | Valor em reais destinado a cada categoria de FII. |
| `D41` | Fórmula | Soma dos valores distribuídos entre as seis categorias. |

## Fórmulas utilizadas

### Sugestão de investimento

```excel
=D11*30%
```

Calcula uma sugestão didática equivalente a 30% do salário informado.

### Patrimônio acumulado

```excel
=FV(Taxa_mensal;Quantos_anos*12;Aporte_mensal*-1)
```

A função financeira `VF` calcula o valor futuro de uma sequência de aportes mensais constantes:

- `Taxa_mensal`: taxa aplicada a cada período mensal;
- `Quantos_anos*12`: conversão do prazo de anos para meses;
- `Aporte_mensal*-1`: aporte registrado como saída de caixa para que o resultado futuro seja apresentado como valor positivo.

A fórmula não considera aporte inicial, impostos, inflação, taxas administrativas, variações de rentabilidade ou aportes realizados no início do período.

### Dividendos mensais estimados

```excel
=D19*rendimento_carteira
```

Aplica ao patrimônio acumulado o percentual informado como rendimento da carteira. Para manter coerência com o resultado “Dividendos mensais”, o rendimento informado deve representar uma taxa mensal.

### Cenários de tempo

```excel
=FV($D$18;$A24*12;$D$16*-1)
```

A fórmula é repetida em `C23:C27`, usando os prazos auxiliares 2, 5, 10, 20 e 30 anos registrados em `A24:A28`. As referências absolutas preservam a taxa e o aporte ao copiar a fórmula entre os cenários.

Os dividendos de cada cenário são calculados por:

```excel
=C23*$D$12
```

### Construção da chave de busca

Na aba oculta `Base_Perfis`, as fórmulas em `A5:A22` concatenam o perfil e o tipo de FII:

```excel
=B5&" - "&C5
```

O resultado produz chaves como `Conservador - Papel`, utilizadas para localizar o percentual correspondente.

### Busca dos percentuais sugeridos

```excel
=VLOOKUP($C$31&" - "&B35;Planilha2!A:D;4;0)
```

A função `PROCV` em versões localizadas do Excel — combina o perfil selecionado com o tipo de FII e realiza uma busca exata na quarta coluna da base auxiliar.

### Conversão do percentual em valor

```excel
=C35*$C$32
```

Multiplica o percentual sugerido pelo aporte mensal para calcular o valor destinado a cada categoria.

### Conferência da distribuição

```excel
=SUM(D35:D40)
```

Soma todos os valores distribuídos. Como cada perfil totaliza 100%, o resultado deve ser igual ao aporte mensal informado.

## Intervalos nomeados

Foram criados seis nomes para tornar as fórmulas mais legíveis e fáceis de auditar:

| Nome | Referência | Utilização |
| --- | --- | --- |
| `Salario` | `Simulador!$D$11` | Salário informado. |
| `rendimento_carteira` | `Simulador!$D$12` | Taxa aplicada à estimativa de dividendos. |
| `sugestao` | `Simulador!$D$13` | Sugestão calculada de aporte. |
| `Aporte_mensal` | `Simulador!$D$16` | Valor investido a cada mês. |
| `Quantos_anos` | `Simulador!$D$17` | Prazo principal da simulação. |
| `Taxa_mensal` | `Simulador!$D$18` | Taxa mensal usada no cálculo do valor futuro. |

## Perfis e alocação sugerida

Os percentuais abaixo foram fornecidos pelo professor como premissas didáticas do projeto:

| Tipo de FII | Conservador | Moderado | Agressivo |
| --- | ---: | ---: | ---: |
| Papel | 30% | 32% | 50% |
| Tijolo | 50% | 35% | 10% |
| Híbridos | 10% | 8% | 5% |
| FOFs | 10% | 5% | 5% |
| Desenvolvimento | 0% | 10% | 20% |
| Hotelarias | 0% | 10% | 10% |
| **Total** | **100%** | **100%** | **100%** |

A seleção do perfil é controlada por uma validação de dados do tipo lista na célula `C31`. A aba `Base_Perfis` permanece oculta para proteger a experiência do usuário e separar a interface da base de parâmetros.

## Recursos de Excel aplicados

- Função financeira `FV`/`VF` para projeção com juros compostos.
- `VLOOKUP`/`PROCV` com correspondência exata.
- Concatenação de textos para criação de chave composta.
- Função `SUM`/`SOMA` para conferência da alocação.
- Referências absolutas e relativas.
- Intervalos nomeados.
- Validação de dados com lista suspensa.
- Proteção da planilha principal, mantendo bloqueadas as células de fórmulas e liberadas somente as células destinadas à entrada do usuário.
- Formatação monetária em reais.
- Formatação percentual.
- Células mescladas para cabeçalhos e seções.
- Ocultação de planilha auxiliar.
- Gráfico de pizza vinculado aos percentuais do perfil selecionado.
- Inserção de imagens e elementos visuais de navegação.

## Formatação e experiência de uso

A interface utiliza uma identidade visual em tons de verde, cinza, preto e branco, coerente com o tema financeiro. A organização visual separa o simulador em quatro blocos:

1. **Configurações:** salário, rendimento e sugestão de investimento.
2. **Investimento mensal:** aporte, prazo, taxa, patrimônio e dividendos.
3. **Cenários:** comparação dos resultados em diferentes horizontes.
4. **Perfil:** seleção do perfil e detalhamento da alocação por tipo de FII.

Outros recursos de apresentação incluem:

- título visual “Simulador de Investimento”;
- cabeçalhos com preenchimentos contrastantes;
- destaque em negrito para os principais resultados;
- valores monetários exibidos com duas casas decimais;
- percentuais exibidos sem casas decimais;
- linhas de separação entre os grupos de perfis na base auxiliar;
- linhas de grade ocultas na interface principal;
- gráfico de pizza com rótulos percentuais e legenda por categoria.

### Proteção das fórmulas

A aba `Simulador` está protegida para evitar alterações acidentais na lógica do arquivo. As células que contêm fórmulas permanecem bloqueadas, enquanto as células de entrada `D11`, `D12`, `D16`, `D17`, `D18` e `C31` estão desbloqueadas para preenchimento e interação.

A proteção foi configurada **sem senha**, pois o arquivo é um projeto educacional e de portfólio. Dessa forma, o usuário pode consultar ou desproteger a planilha para estudar sua construção, mas recebe uma camada inicial de segurança contra edições involuntárias.

## Lógica do fluxo de dados

```mermaid
flowchart TD
    A[Entradas do usuário] --> B[Projeção com FV]
    B --> C[Patrimônio acumulado]
    C --> D[Dividendos estimados]
    E[Perfil selecionado] --> F[Busca na base auxiliar]
    F --> G[Percentual por tipo de FII]
    G --> H[Valor por categoria]
    G --> I[Gráfico de composição]
```

## Premissas e limitações

- A rentabilidade é tratada como constante durante todo o período.
- Os aportes mensais são considerados constantes.
- A simulação não contempla aporte inicial.
- Não são considerados inflação, impostos, taxas, custos de operação ou oscilações de mercado.
- O simulador não escolhe ativos específicos; apenas distribui o aporte entre categorias de FIIs.
- O cálculo de dividendos é uma estimativa linear sobre o patrimônio projetado.
- O resultado depende da periodicidade correta das taxas informadas.
- Os perfis e percentuais são premissas educacionais sugeridas pelo professor, não uma recomendação personalizada.
- As células numéricas de entrada não possuem validações de limite mínimo ou máximo; valores vazios, textuais ou incoerentes podem gerar erros de cálculo.
- O arquivo foi desenvolvido para uso no Microsoft Excel; compatibilidade visual e funcional pode variar em outros editores de planilhas.

## Possíveis melhorias futuras

- Adicionar validação para impedir prazos ou aportes negativos.
- Criar mensagens para orientar o preenchimento das taxas.
- Usar `IFERROR`/`SEERRO` na busca dos perfis e nos principais cálculos.
- Incluir aporte inicial opcional.
- Comparar rentabilidade nominal e rentabilidade real descontada da inflação.
- Permitir cenários otimista, base e pessimista.
- Adicionar uma tabela mensal de evolução patrimonial.
- Criar gráfico de crescimento do patrimônio ao longo do tempo.
- Separar o total aportado dos rendimentos acumulados.
- Incluir uma célula de verificação para confirmar que a soma dos percentuais é igual a 100%.

## Aprendizados demonstrados

Este projeto demonstra capacidade de:

- traduzir regras de negócio em fórmulas auditáveis;
- estruturar entradas, cálculos, parâmetros e resultados;
- utilizar funções financeiras e de busca;
- criar uma interface interativa com validação de dados;
- proteger a lógica da solução sem impedir o uso das células de entrada;
- transformar percentuais em uma sugestão financeira detalhada;
- organizar uma base auxiliar para alimentar cálculos dinâmicos;
- comunicar resultados por meio de formatação e visualização de dados;
- documentar premissas e limitações de um modelo financeiro.

## Tecnologias

- Microsoft Excel
- Fórmulas financeiras
- Validação de dados
- Visualização de dados
- Git e GitHub para versionamento e publicação

## Autoria e contexto acadêmico

Desenvolvido por **Júlia Senna Campos** como projeto prático do bootcamp **Santander — Excel com IA e Claude**, oferecido pela DIO.

As regras de distribuição dos perfis de investimento foram sugeridas pelo professor durante o curso. O projeto foi documentado e organizado para apresentação em portfólio profissional.

## Licença

Este repositório é disponibilizado para fins educacionais e de portfólio. Caso deseje adotar uma licença formal de código aberto, inclua posteriormente um arquivo `LICENSE` e atualize esta seção com a licença escolhida.

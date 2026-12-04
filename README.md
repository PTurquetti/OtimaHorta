# ÓtimaHorta

Sistema de Apoio à Decisão (SAD) para a programação de rotação de culturas em canteiros domésticos voltados ao autoconsumo familiar.

O sistema gera um cronograma anual de plantios e colheitas que indica **o que plantar, onde e quando**, respeitando a rotação de famílias botânicas, as janelas de plantio de cada hortaliça e a área disponível. O plano é obtido por um modelo de Programação Linear Inteira Mista (PLIM) que maximiza o valor, a preços de varejo, da produção efetivamente consumida pela família, com termos que incentivam a variedade e a regularidade das colheitas e penalizam o excedente.

Este repositório acompanha o Trabalho de Conclusão de Curso *Sistema de Apoio à Decisão para Programação de Rotação de Culturas em Canteiros Domésticos com Foco no Autoconsumo Familiar por Otimização Matemática* (Bacharelado em Sistemas de Informação, ICMC/USP, 2026), de Paulo Henrique Vedovatto Turquetti, sob orientação da Profa. Dra. Maristela Oliveira dos Santos.

## Funcionalidades

- Configuração do canteiro (comprimento, largura e número de subáreas), dos pesos da função objetivo e dos parâmetros do *solver* (tempo limite e *gap* de otimalidade).
- Seleção das hortaliças desejadas e da demanda mensal da família para cada uma.
- Geração do cronograma de plantio por otimização.
- Visualização dos resultados em abas:
  - **Resumo**: indicadores de desempenho e gráficos mensais de atendimento da demanda, excedente e produção, em kg ou R$;
  - **Hortaliças**: desempenho de cada hortaliça ao longo do ano;
  - **Mapa do canteiro**: estado de cada subárea em um mês escolhido;
  - **Matriz de cultivo**: sequência de cultivos de cada subárea no ano;
  - **Entradas**: parâmetros usados na geração do cronograma.
- Salvamento dos cronogramas gerados e comparação lado a lado de dois a quatro cronogramas.
- Consulta, edição e cadastro de hortaliças na base de dados, com opção de restaurar os dados originais.

## Requisitos

- Python 3.11 ou superior (desenvolvido e testado com Python 3.14)
- Bibliotecas listadas em `requirements.txt`: Streamlit, pandas, openpyxl, PuLP e HiGHS (`highspy`), com as versões usadas no desenvolvimento

O sistema roda localmente e usa apenas ferramentas gratuitas e de código aberto. Não é necessária licença de *solver* comercial.

## Instalação e execução

Na pasta do projeto, instale as dependências:

```bash
pip install -r requirements.txt
```

Em seguida, inicie o sistema:

```bash
streamlit run app.py
```

O sistema abre no navegador, normalmente em `http://localhost:8501`.

Se os comandos `pip` ou `streamlit` não forem reconhecidos, use `python -m pip install -r requirements.txt` e `python -m streamlit run app.py`.

## Estrutura do projeto

| Arquivo | Descrição |
|---|---|
| `app.py` | Interface do sistema, desenvolvida com Streamlit |
| `cronograma.py` | Módulo de otimização: preparação dos dados, construção do modelo com PuLP, resolução com HiGHS e geração do cronograma e dos indicadores |
| `Hortalicas dados reais - FINAL.xlsx` | Base de dados original das hortaliças (*backup*), nunca alterada pelo sistema |
| `requirements.txt` | Dependências do projeto, com as versões testadas |
| `.streamlit/config.toml` | Tema visual da interface (modo claro e cores do sistema) |

Arquivos criados durante o uso:

| Arquivo | Descrição |
|---|---|
| `Hortalicas - em uso.xlsx` | Cópia da base de dados usada pelo sistema, que recebe as edições e as hortaliças cadastradas pelo usuário. É criada automaticamente na primeira execução e pode ser restaurada a partir do *backup* |
| `modelos/` | Um arquivo `.json` por cronograma gerado, com as entradas, os indicadores e o plano de cultivo |

## Base de dados

A base contém 51 entradas, correspondentes a 46 espécies de hortaliças (alface, cenoura, brócolos, couve-flor e repolho têm variantes de inverno e de verão). Os parâmetros de cultivo seguem as recomendações para a **região Sudeste** do Brasil, com base em publicações da Embrapa, e os preços de varejo foram obtidos ou estimados a partir de séries do IEA-SP, da Conab (Prohort) e da CEAGESP, referentes a set/2025 a ago/2026.

Para usar o sistema em outra região ou com preços atualizados, edite os dados pela própria interface.

## Uso do módulo de otimização sem a interface

O modelo pode ser chamado diretamente em Python:

```python
import pandas as pd
from cronograma import catalogo_da_planilha, gerar_cronograma

catalogo = catalogo_da_planilha(pd.read_excel("Hortalicas dados reais - FINAL.xlsx"))
resultado = gerar_cronograma(
    catalogo,
    comprimento=5, largura=2, n_subareas=8,
    demanda={"Alface": 1.5, "Tomate": 2.0, "Cenoura": 1.5},   # kg/mês
    alpha=0.1, beta=0.1, gamma=0.2,
    tempo_limite=300, tolerancia=0.01,
)
print(resultado["status"], resultado["metricas"])
```

## Limitações

- O plano é anual e circular: as colheitas do início do ano que dependem de plantios do ano anterior não ocorrem no primeiro ano de uso.
- Cada subárea recebe uma única cultura por vez, e a produção é estimada pela produtividade por metro quadrado.
- O modelo não considera clima, irrigação, nutrientes do solo, sombreamento, mão de obra ou custos.
- Em instâncias grandes (muitas subáreas e hortaliças), o *solver* pode atingir o tempo limite antes de comprovar a solução ótima.

"""
ÓtimaHorta — interface mínima de integração com o modelo de otimização.

Como rodar (na pasta deste arquivo):
    python -m pip install -r requirements.txt
    python -m streamlit run app.py
"""

from __future__ import annotations

import datetime as dt
import json
import math
import shutil
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st

from cronograma import area_por_planta, catalogo_da_planilha, gerar_cronograma, produto_de

PASTA = Path(__file__).resolve().parent
PLANILHA_BACKUP = PASTA / "Hortalicas dados reais - FINAL.xlsx"   # nunca é alterada pelo app
PLANILHA = PASTA / "Hortalicas - em uso.xlsx"                      # cópia usada pelo modelo e editada na ficha
PASTA_MODELOS = PASTA / "modelos"   # um arquivo .json por modelo gerado
COLUNAS_GRADE = 6   # hortaliças por linha na grade

# Demanda sugerida (kg/mês) quando a hortaliça é ligada; as demais começam em 1 kg/mês
DEMANDA_PADRAO = {
    "Cenoura": 2.0, "Alface": 1.0, "Brócolos": 1.0, "Tomate": 3.0, "Abobrinha": 1.5, "Pimentão": 0.5,
    "Couve": 1.0, "Cebolinha": 0.2, "Rabanete": 0.5, "Beterraba": 1.5, "Batata-doce": 2.0, "Alho": 0.3,
}

# Paleta: creme (fundo), verde-folha (principal), terracota (destaque)
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;600;700;800&display=swap');

:root {
    --creme: #faf7f2;
    --areia: #f1ebe0;
    --borda: #e6dfd2;
    --texto: #2d2a26;
    --suave: #8a8277;
    --verde: #3d6b45;
    --verde-claro: #eaf2e6;
    --terracota: #c0692b;
}

div[role="dialog"] *:not([data-testid="stIconMaterial"]),
.stApp, .stApp p, .stApp label, .stApp input, .stApp button, .stApp h1, .stApp h2, .stApp h3,
.stApp div, .stApp span:not([data-testid="stIconMaterial"]) { font-family: 'Nunito', sans-serif; }
.stApp { background: var(--creme); color: var(--texto); }
header[data-testid="stHeader"] { background: transparent; }
.block-container { padding: 2.2rem 3rem 3rem; max-width: 1200px; }

/* ---------- barra lateral ---------- */
section[data-testid="stSidebar"] { background: var(--areia); border-right: 1px solid var(--borda); }
section[data-testid="stSidebar"] .block-container { padding-top: 1.5rem; }
.sb-marca { font-size: 1.35rem; font-weight: 800; letter-spacing: 0.02em; margin-bottom: 0.2rem; }
.sb-titulo { font-size: 0.95rem; font-weight: 700; color: var(--texto); margin: 0.2rem 0 0.6rem; }
.grupo { font-size: 0.7rem; font-weight: 700; letter-spacing: 0.12em; text-transform: uppercase;
         color: var(--terracota); margin: 1.1rem 0 0.2rem; }
.resumo-area { display: flex; gap: 1.4rem; margin: 0.1rem 0 0.2rem; }
.resumo-area .rotulo { font-size: 0.68rem; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase;
                       color: var(--suave); }
.resumo-area .valor { font-size: 1.05rem; font-weight: 800; color: var(--verde); line-height: 1.2; }

/* ---------- campos numéricos ---------- */
.stNumberInput div[data-baseweb="input"] { background: #fff; border: 1px solid var(--borda);
                                           border-radius: 8px; }
.stNumberInput div[data-baseweb="input"] > div { background: #fff; }
.stNumberInput button { background: #fff !important; }
.stNumberInput label p { font-size: 0.82rem; color: var(--texto); }

/* ---------- cabeçalho ---------- */
.marca { font-size: 2.6rem; font-weight: 800; letter-spacing: 0.01em; line-height: 1; }
.marca .otima, .sb-marca .otima { color: var(--terracota); }
.marca .horta, .sb-marca .horta { color: var(--verde); }
.subtitulo { color: var(--suave); font-size: 1rem; margin: 0.4rem 0 1.8rem; }

.secao { display: flex; align-items: baseline; gap: 0.6rem; margin: 1.4rem 0 0.7rem; }
.secao .num { background: var(--verde); color: #fff; font-weight: 800; font-size: 0.75rem;
              width: 1.4rem; height: 1.4rem; border-radius: 50%; display: inline-flex;
              align-items: center; justify-content: center; }
.secao .nome { font-size: 1.1rem; font-weight: 700; }
.secao .info { font-size: 0.85rem; color: var(--suave); }

/* ---------- caixas das hortaliças ---------- */
[class*="st-key-caixa_"] { background: #fff; border: 1px solid var(--borda); border-radius: 10px;
                           padding: 0 0.6rem; height: 2.7rem; justify-content: center; overflow: hidden;
                           transition: border-color .15s, background .15s, box-shadow .15s; }
[class*="st-key-caixa_"]:hover { box-shadow: 0 2px 8px rgba(60, 50, 30, .08); }
[class*="st-key-caixa_"]:has(input:checked) { background: var(--verde-claro); border-color: var(--verde); }
[class*="st-key-caixa_"] label { width: 100%; min-width: 0; }
[class*="st-key-caixa_"] label > div:last-child { min-width: 0; }
[class*="st-key-caixa_"] label p { font-size: 0.74rem; font-weight: 600; letter-spacing: 0.03em;
                                   white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
div[data-testid="stHorizontalBlock"]:has([class*="st-key-caixa_"]) { margin-bottom: -0.45rem; }
[class*="st-key-caixa_"] div[data-testid="stHorizontalBlock"] { gap: 0.2rem; flex-wrap: nowrap; }
[class*="st-key-caixa_"] div[data-testid="stColumn"]:last-child { flex: 0 0 1.6rem !important;
                                                                  min-width: 1.6rem !important; }
[class*="st-key-info_"] button { background: transparent; border: none; padding: 0; min-height: 1.6rem;
                                 width: 1.6rem; color: var(--suave); border-radius: 50%; }
[class*="st-key-info_"] button:hover { color: var(--terracota); background: rgba(192, 105, 43, .08); }
[class*="st-key-info_"] button:focus:not(:active) { color: var(--suave); border: none; box-shadow: none; }

/* ---------- ficha da hortaliça ---------- */
.ficha-familia { display: inline-block; background: var(--verde-claro); color: var(--verde); font-weight: 700;
                 font-size: 0.8rem; padding: 0.2rem 0.7rem; border-radius: 999px; margin-bottom: 0.6rem; }
.ficha-rotulo { font-size: 0.68rem; font-weight: 700; letter-spacing: 0.1em; text-transform: uppercase;
                color: var(--suave); margin: 0.9rem 0 0.35rem; }
.meses { display: grid; grid-template-columns: repeat(12, 1fr); gap: 4px; }
.meses div { text-align: center; font-size: 0.72rem; font-weight: 700; padding: 0.4rem 0; border-radius: 6px;
             background: var(--areia); color: var(--suave); }
.meses div.on { background: var(--verde); color: #fff; }
.cards { display: grid; grid-template-columns: repeat(3, 1fr); gap: 0.6rem; }
.card { background: var(--creme); border: 1px solid var(--borda); border-radius: 10px; padding: 0.6rem 0.8rem; }
.card .r { font-size: 0.68rem; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase;
           color: var(--suave); }
.card .v { font-size: 1.15rem; font-weight: 800; color: var(--texto); line-height: 1.3; }
.card .d { font-size: 0.75rem; color: var(--suave); }
.ficha-editado { display: inline-block; background: #fbeee3; color: var(--terracota); font-weight: 700;
                 font-size: 0.8rem; padding: 0.2rem 0.7rem; border-radius: 999px; margin-bottom: 0.6rem; }
.ficha-criada { display: inline-block; background: #e6eef8; color: #3b5f8a; font-weight: 700;
                font-size: 0.8rem; padding: 0.2rem 0.7rem; border-radius: 999px; margin-bottom: 0.6rem; }
div[role="dialog"] .stTextInput div[data-baseweb="input"], div[role="dialog"] div[data-baseweb="select"] > div {
    background: #fff; border-color: var(--borda); border-radius: 8px; }
/* ---------- lista de modelos ---------- */
.st-key-lista_modelos { background: var(--areia); border: 1px solid var(--borda); border-radius: 12px;
                        padding: 0.8rem; gap: 0.6rem; }
[class*="st-key-modelo_"] { background: #fff; border: 1px solid var(--borda); border-radius: 10px;
                            padding: 0.55rem 0.7rem 0.55rem 1rem; box-shadow: 0 1px 3px rgba(60, 50, 30, .06); }
/* colunas dos botões com largura fixa, encostadas à direita, com espaço entre elas */
[class*="st-key-modelo_"] div[data-testid="stHorizontalBlock"] { gap: 0.6rem; flex-wrap: nowrap; }
[class*="st-key-modelo_"] div[data-testid="stColumn"]:nth-child(2) { flex: 0 0 7.5rem !important;
                                                                     min-width: 7.5rem !important; }
[class*="st-key-modelo_"] div[data-testid="stColumn"]:nth-child(3) { flex: 0 0 10.5rem !important;
                                                                     min-width: 10.5rem !important; }
.mod-nome { font-weight: 800; font-size: 0.98rem; }
.mod-info { font-size: 0.8rem; color: var(--suave); margin-top: 0.1rem; }
.mod-pct { display: inline-block; font-weight: 800; font-size: 0.8rem; padding: 0.1rem 0.55rem; border-radius: 999px;
           background: var(--verde-claro); color: var(--verde); margin-left: 0.4rem; }
.mod-pct.medio { background: #fbf1dc; color: #a2760f; }
.mod-pct.baixo { background: #fbe6e1; color: #a33a24; }
/* mesmo padrão dos outros botões: pílula; excluir = contorno vermelho, ver = verde cheio */
[class*="st-key-del_"] button, [class*="st-key-ver_"] button {
    width: 100%; border-radius: 999px; font-weight: 700; padding: 0.45rem 0.9rem; }
[class*="st-key-del_"] button { background: #fff; color: #7a2418; border: 1.5px solid #c9a59f; }
[class*="st-key-del_"] button:hover { background: #fbe9e6; color: #7a2418; border-color: #7a2418; }
[class*="st-key-ver_"] button { background: var(--verde); color: #fff; border: 1.5px solid var(--verde);
                                box-shadow: 0 3px 10px rgba(61, 107, 69, .2); }
[class*="st-key-ver_"] button:hover { background: #335c3a; color: #fff; border-color: #335c3a; }
.vazio-lista { color: var(--suave); font-size: 0.9rem; padding: 0.6rem 0.4rem; }

/* ---------- janela de resultados ---------- */
.mapa { display: grid; grid-template-columns: 4.2rem repeat(12, 1fr); gap: 3px; font-size: 0.66rem; }
.mapa .cab { text-align: center; font-weight: 700; color: var(--suave); padding: 0.2rem 0; }
.mapa .sub { font-weight: 700; color: var(--suave); display: flex; align-items: center; }
.mapa .cel { border-radius: 5px; padding: 0.3rem 0.15rem; text-align: center; font-weight: 700; color: #2d2a26;
             white-space: nowrap; overflow: hidden; text-overflow: ellipsis; min-height: 2.4rem; }
.mapa .cel .ic { font-size: 0.7rem; line-height: 1; margin-bottom: 0.15rem; }
.mapa .cel.vz { background: var(--creme); color: #c9c1b4; border: 1px dashed var(--borda);
                display: flex; align-items: center; justify-content: center; }
.mapa .cel.cu { opacity: 0.7; }
.legenda { display: flex; flex-wrap: wrap; gap: 0.35rem 0.9rem; margin-top: 0.8rem; font-size: 0.78rem; }
.legenda span.q { display: inline-block; width: 0.8rem; height: 0.8rem; border-radius: 3px; margin-right: 0.3rem;
                  vertical-align: -0.1rem; }
/* gráfico mensal */
.gm { display: grid; grid-template-columns: repeat(12, 1fr); gap: 6px; background: #fff; border: 1px solid var(--borda);
      border-radius: 10px; padding: 0.8rem 0.8rem 0.5rem; }
.gm-col { display: flex; flex-direction: column; align-items: center; }
.gm-val { font-size: 0.7rem; font-weight: 700; color: var(--texto); margin-bottom: 0.2rem; }
.gm-trilho { width: 100%; max-width: 2.4rem; height: 110px; background: var(--areia); border-radius: 6px;
             display: flex; align-items: flex-end; overflow: hidden; }
.gm-barra { width: 100%; border-radius: 6px 6px 0 0; }
.gm-mes { font-size: 0.7rem; font-weight: 700; color: var(--suave); margin-top: 0.3rem; }
/* gráfico de linhas */
.gl-caixa { background: #fff; border: 1px solid var(--borda); border-radius: 10px; padding: 0.7rem 0.9rem 0.3rem; }
.gl { width: 100%; height: auto; display: block; overflow: visible; }
.gl .grade { stroke: var(--areia); stroke-width: 1; }
.gl .eixo { fill: var(--suave); font-size: 12px; font-weight: 700; }
.gl circle:hover { r: 7; }
.gl-leg { display: flex; flex-wrap: wrap; gap: 0.3rem 1.1rem; font-size: 0.78rem; font-weight: 700; margin-bottom: 0.3rem; }
.gl-leg .ln { display: inline-block; width: 1.4rem; vertical-align: middle; margin-right: 0.35rem; }
.gl-unid { margin-left: auto; color: var(--suave); font-weight: 600; }
/* seletor kg | R$ do gráfico de linhas: alinhado com o título, pequeno, no padrão pílula */
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) { margin-top: 1.1rem; margin-bottom: -0.4rem; }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) .ficha-rotulo { margin: 0; }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) div[data-testid="stColumn"]:last-child > div { align-items: flex-end; }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) [data-testid="stButtonGroup"] { justify-content: flex-end; }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) [data-testid="stButtonGroup"] button {
    min-height: 1.7rem; height: 1.7rem; padding: 0 0.85rem; font-size: 0.75rem; font-weight: 700;
    background: #fff; color: var(--suave); border-color: var(--borda); }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) [data-testid="stButtonGroup"] button:first-child { border-radius: 999px 0 0 999px; }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) [data-testid="stButtonGroup"] button:last-child { border-radius: 0 999px 999px 0; }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) button[data-testid="stBaseButton-segmented_controlActive"] {
    background: var(--verde); color: #fff; border-color: var(--verde); }
:is(.st-key-linha_unidade, .st-key-linha_cmp, .st-key-linha_cmp_hort) button[data-testid="stBaseButton-segmented_controlActive"] p { color: #fff; }
/* tabela por hortaliça */
table.th { width: 100%; border-collapse: separate; border-spacing: 0; background: #fff; border: 1px solid var(--borda);
           border-radius: 10px; overflow: hidden; font-size: 0.82rem; }
table.th th { background: var(--areia); color: var(--suave); font-size: 0.68rem; font-weight: 700; letter-spacing: 0.04em;
              text-transform: uppercase; text-align: left; padding: 0.5rem 0.6rem; line-height: 1.25; }
table.th td { padding: 0.5rem 0.6rem; border-top: 1px solid var(--borda); vertical-align: top; }
table.th .n { text-align: right; white-space: nowrap; }
table.th tr.th-fora td { background: #fdf9f2; color: var(--suave); }
.th-motivo { font-size: 0.74rem; color: #a2760f; margin-top: 0.15rem; max-width: 22rem; line-height: 1.35; }
.th-pct { display: flex; align-items: center; gap: 0.4rem; min-width: 7rem; }
.th-trilho { flex: 1; height: 0.45rem; background: var(--areia); border-radius: 999px; overflow: hidden; }
.th-trilho div { height: 100%; border-radius: 999px; }
.th-pct span { font-weight: 700; font-size: 0.78rem; min-width: 2.4rem; text-align: right; }
/* mapa de calor de consumo */
.hc { display: grid; grid-template-columns: 7rem repeat(12, 1fr); gap: 3px; font-size: 0.7rem; }
.hc .cab { text-align: center; font-weight: 700; color: var(--suave); }
.hc .nome { font-weight: 700; display: flex; align-items: center; white-space: nowrap; overflow: hidden;
            text-overflow: ellipsis; }
.hc .cel { text-align: center; font-weight: 700; padding: 0.35rem 0; border-radius: 4px; }
.hc .cel.vazio { background: var(--creme); color: #c9c1b4; border: 1px dashed var(--borda); }
.hc .cel sup { font-size: 0.6rem; }
table.th tr.th-total td { background: var(--areia); border-top: 2px solid #d8cfbf; font-weight: 700; }
.th-sub { font-size: 0.72rem; font-weight: 600; color: var(--suave); margin-top: 0.1rem; }
.hc .nome.total { margin-top: 0.4rem; }
.hc .cel.total { margin-top: 0.4rem; background: #fff; border: 2px solid; font-weight: 800; }
.hc-leg { font-size: 0.74rem; color: var(--suave); margin-top: 0.5rem; }
/* calendário: aviso, seletor de mês e diagrama do canteiro */
.aviso-cal { background: var(--verde-claro); color: var(--verde); border-radius: 8px; padding: 0.5rem 0.8rem;
             font-size: 0.85rem; margin-bottom: 0.6rem; }
.st-key-seletor_mes { background: #fff; border: 1px solid var(--borda); border-radius: 999px; padding: 0.3rem 0.4rem; }
.st-key-seletor_mes div[data-testid="stHorizontalBlock"] { gap: 0.2rem; flex-wrap: nowrap; }
.st-key-seletor_mes div[data-testid="stColumn"] { min-width: 0 !important; }
.st-key-seletor_mes button { border: none; background: transparent; border-radius: 999px; min-height: 2.1rem;
                             padding: 0 0.2rem; color: var(--suave); font-weight: 700; box-shadow: none; }
.st-key-seletor_mes button p { font-size: 0.85rem; white-space: nowrap; overflow: visible; }
.st-key-seletor_mes button:hover { background: var(--areia); color: var(--texto); }
.st-key-seletor_mes [class*="st-key-mesativo_"] button { background: var(--verde); color: #fff; }
.st-key-seletor_mes [class*="st-key-mesativo_"] button p { color: #fff; }
.st-key-seletor_mes [class*="st-key-navmes_"] button { color: var(--verde); font-size: 0.9rem; }
.cal-titulo { font-size: 1.45rem; font-weight: 800; margin: 0.9rem 0 0.5rem; }
/* canteiro: moldura de madeira e fundo de terra; cartões brancos com a cor da hortaliça */
.canteiro { border: 9px solid #9a7550; border-radius: 12px; background: #e8dcc6; padding: 0.75rem;
            box-shadow: inset 0 2px 6px rgba(80, 55, 25, .18); }
.cc-grade { display: grid; gap: 0.65rem; }
.cc { background: #fff; border-radius: 10px; padding: 0.7rem 0.8rem 0.75rem; border-top: 6px solid var(--cor);
      box-shadow: 0 1px 4px rgba(60, 45, 25, .12); min-height: 8.2rem; display: flex; flex-direction: column; }
.cc.livre { background: rgba(255, 255, 255, .45); border: 2px dashed #b9a586; box-shadow: none; }
.cc-topo { display: flex; align-items: center; gap: 0.5rem; margin-bottom: 0.55rem; flex-wrap: wrap; }
.cc-num { background: var(--cor, #d8cbb5); color: #2d2a26; font-weight: 800; font-size: 0.85rem; width: 1.6rem;
          height: 1.6rem; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; }
.cc-nome { font-weight: 800; font-size: 1.02rem; line-height: 1.15; flex: 1; min-width: 6rem; }
.cc-fase { font-size: 0.7rem; font-weight: 800; padding: 0.15rem 0.55rem; border-radius: 999px; white-space: nowrap; }
.cc-fase.pl { background: var(--verde-claro); color: var(--verde); }
.cc-fase.co { background: #fbf1dc; color: #9a6a06; }
.cc-fase.pc { background: #fbf1dc; color: #9a6a06; }
.cc-fase.cu { background: var(--areia); color: var(--suave); }
.cc-prog { height: 0.4rem; background: var(--areia); border-radius: 999px; overflow: hidden; }
.cc-prog div { height: 100%; background: var(--cor); filter: saturate(1.6) brightness(.85); border-radius: 999px; }
.cc-ciclo { font-size: 0.74rem; color: var(--suave); margin-top: 0.3rem; line-height: 1.35; }
.cc-kg { margin-top: auto; padding-top: 0.5rem; font-size: 0.8rem; }
.cc-kg b { font-size: 0.95rem; }
.cc-sobra { color: #9a6a06; }
.cc-rec { font-size: 0.76rem; color: #7a6a52; line-height: 1.4; }
.cc-medida { font-size: 0.75rem; color: var(--suave); margin-top: 0.4rem; }
.st-key-botao_usar_demanda button { background: #fff; color: var(--verde); border: 1.5px solid var(--verde);
                                    border-radius: 999px; font-weight: 700; margin-top: 0.9rem; }
.st-key-botao_usar_demanda button:hover { background: var(--verde-claro); color: var(--verde); border-color: var(--verde); }
/* comparação de modelos */
.st-key-botao_comparar { margin-top: 1.2rem; }
/* mesmo visual do botão GERAR CRONOGRAMA */
.st-key-botao_comparar button { background: var(--verde); color: #fff; border: none; border-radius: 999px;
                                font-weight: 800; letter-spacing: 0.08em; padding: 0.75rem 1rem;
                                box-shadow: 0 4px 14px rgba(61, 107, 69, .25); }
.st-key-botao_comparar button:hover { background: #335c3a; color: #fff; }
.st-key-botao_comparar button:disabled { background: #b9c4b8; color: #fff; box-shadow: none; }
.cmp-cor { display: inline-block; width: 0.7rem; height: 0.7rem; border-radius: 3px; margin-right: 0.35rem;
           vertical-align: -0.05rem; }
table.th td.cmp-melhor { color: var(--verde); font-weight: 800; background: var(--verde-claro); }
table.th tr.cmp-difere td { background: #fdf6ea; font-weight: 700; }
table.th tr.th-total.cmp-difere td { background: #fbefd9; }
table.th td.cmp-na { color: #c0b8ab; font-size: 0.75rem; }
.faixa-canteiro { display: flex; flex-wrap: wrap; gap: 0.6rem 2.2rem; background: #fff; border: 1px solid var(--borda);
                  border-left: 5px solid #9a7550; border-radius: 10px; padding: 0.6rem 1rem; margin-top: 0.4rem; }
.faixa-canteiro .rotulo { font-size: 0.66rem; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase;
                          color: var(--suave); }
.faixa-canteiro .valor { font-size: 1.05rem; font-weight: 800; color: var(--texto); }
.alerta { background: #fbf1dc; color: #7d5a0b; border-radius: 8px; padding: 0.5rem 0.8rem; font-size: 0.82rem;
          margin-top: 0.5rem; }
.fonte { font-size: 0.72rem; color: var(--suave); margin-top: 0.9rem; line-height: 1.4; }

.st-key-botao_nova button { background: #fff; color: var(--verde); border: 1.5px solid var(--verde);
                           border-radius: 999px; font-weight: 700; margin-bottom: 0.6rem; }
.st-key-botao_nova button:hover { background: var(--verde-claro); color: var(--verde); border-color: var(--verde); }

.st-key-botao_restaurar button { background: #fff; color: #7a2418; border: 1.5px solid #c9a59f;
                                border-radius: 999px; font-weight: 700; margin-bottom: 0.6rem; }
.st-key-botao_restaurar button:hover { background: #fbe9e6; color: #7a2418; border-color: #7a2418; }
.st-key-botao_restaurar button:disabled { color: #bdb5aa; border-color: var(--borda); background: #fff; }
/* ---------- quadro de demanda ---------- */
.st-key-painel_demanda { background: #fff; border: 1px solid var(--borda); border-radius: 12px;
                         padding: 1.1rem 1.2rem 0.6rem; }
.st-key-painel_demanda .stNumberInput div[data-baseweb="input"] { background: var(--creme); }
.st-key-painel_demanda .stNumberInput div[data-baseweb="input"] > div,
.st-key-painel_demanda .stNumberInput button { background: var(--creme) !important; }

/* ---------- botão ---------- */
.st-key-linha_gerar { margin-top: 1.6rem; }
.st-key-linha_gerar .stTextInput div[data-baseweb="input"] { background: #fff; border: 1px solid var(--borda);
                                                             border-radius: 999px; padding: 0 0.5rem; }
.st-key-botao_gerar button { background: var(--verde); color: #fff; border: none; border-radius: 999px;
                             font-weight: 800; letter-spacing: 0.08em; padding: 0.75rem 1rem;
                             box-shadow: 0 4px 14px rgba(61, 107, 69, .25); }
.st-key-botao_gerar button:hover { background: #335c3a; color: #fff; }
.st-key-botao_gerar button:disabled { background: #b9c4b8; box-shadow: none; }
</style>
"""


def garantir_planilha_em_uso() -> None:
    """Cria a planilha em uso como cópia do backup, se ainda não existir."""
    if not PLANILHA.exists():
        shutil.copy2(PLANILHA_BACKUP, PLANILHA)


def carregar_planilha(caminho: Path) -> pd.DataFrame:
    """Lê a planilha (refaz a leitura só quando o arquivo muda)."""
    return _ler_planilha(str(caminho), caminho.stat().st_mtime).copy()


def _valor_celula(valor):
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        return None
    return valor.item() if hasattr(valor, "item") else valor   # numpy -> tipo do Python


def gravar_hortalica(id_: int, valores: dict) -> None:
    """Grava os valores na linha da hortaliça na planilha em uso (só as células alteradas; mantém a formatação)."""
    wb, ws, colunas, linhas_id = _abrir_em_uso()
    if id_ not in linhas_id:
        raise ValueError(f"Hortaliça de id {id_} não encontrada na planilha em uso.")
    for coluna, valor in valores.items():
        ws.cell(linhas_id[id_], colunas[coluna]).value = _valor_celula(valor)
    _salvar_em_uso(wb)


def _abrir_em_uso():
    wb = openpyxl.load_workbook(PLANILHA)
    ws = wb.worksheets[0]
    colunas = {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}
    linhas_id = {int(ws.cell(r, colunas["id"]).value): r for r in range(2, ws.max_row + 1)
                 if ws.cell(r, colunas["id"]).value not in (None, "")}
    return wb, ws, colunas, linhas_id


def _salvar_em_uso(wb) -> None:
    try:
        wb.save(PLANILHA)
    except PermissionError:
        raise PermissionError(f"Não foi possível salvar: feche a planilha “{PLANILHA.name}” no Excel e tente de novo.")


def adicionar_hortalica(valores: dict) -> int:
    """Acrescenta uma linha na planilha em uso, com id novo (maior que todos do backup e da planilha em uso)."""
    wb, ws, colunas, linhas_id = _abrir_em_uso()
    ids_backup = set(carregar_planilha(PLANILHA_BACKUP)["id"])
    novo_id = max(set(linhas_id) | ids_backup) + 1
    linha = max(linhas_id.values()) + 1
    for coluna, valor in {"id": novo_id, **valores}.items():
        if coluna in colunas:
            ws.cell(linha, colunas[coluna]).value = _valor_celula(valor)
    _salvar_em_uso(wb)
    return novo_id


def excluir_hortalica(id_: int) -> None:
    wb, ws, _, linhas_id = _abrir_em_uso()
    ws.delete_rows(linhas_id[id_])
    _salvar_em_uso(wb)


def secao(num: int, nome: str, info: str = "") -> None:
    st.markdown(f'<div class="secao"><span class="num">{num}</span><span class="nome">{nome}</span>'
                f'<span class="info">{info}</span></div>', unsafe_allow_html=True)


@st.cache_data
def _ler_planilha(caminho: str, modificado_em: float) -> pd.DataFrame:
    df = pd.read_excel(caminho)
    df.columns = df.columns.str.strip()
    return df


MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]


def br(valor, casas: int = 2) -> str:
    """Número no padrão brasileiro; texto (ex.: '90-110') passa direto."""
    if isinstance(valor, str) or pd.isna(valor):
        return "—" if valor is None or (not isinstance(valor, str) and pd.isna(valor)) else str(valor)
    return f"{valor:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def meses_plantio(inicio: int, fim: int) -> set:
    if inicio <= fim:   # início == fim: um único mês; 1..12: ano inteiro
        return set(range(inicio, fim + 1))
    return set(range(inicio, 13)) | set(range(1, fim + 1))


def html_variante(v: pd.Series) -> str:
    janela = meses_plantio(int(v["inicio janela temporal (mes)"]), int(v["fim janela temporal (mes)"]))
    meses = "".join(f'<div class="{"on" if m in janela else ""}">{MESES[m - 1]}</div>' for m in range(1, 13))

    def meses_txt(n):
        n = int(n)
        return f"{n} mês" if n == 1 else f"{n} meses"

    def card(rotulo, valor, detalhe=""):
        return f'<div class="card"><div class="r">{rotulo}</div><div class="v">{valor}</div><div class="d">{detalhe}</div></div>'

    cards = "".join([
        card("1ª colheita", meses_txt(v["meses até a 1ª colheita"]),
             f'{br(v["Início de colheita após plantio (dias)"])} dias após o plantio'),
        card("Colheita", meses_txt(v["duração da colheita (meses)"]), br(v["tipo de colheita"])),
        card("Tempo na terra", meses_txt(v["tempo total na terra (meses)"])),
        card("Produtividade", f'{br(v["produtividade total do ciclo (kg/m²)"])} kg/m²',
             f'{br(v["produtividade por mês de colheita (kg/m²/mês)"], 3)} kg/m² por mês de colheita'),
        card("Espaçamento", f'{br(v["espacamento (mxm)"])} m', "entre linhas × entre plantas"),
        card("Preço varejo", f'R$ {br(v["valor comercial varejo (R$/kg)"])}', "por kg"),
    ])
    fonte = v["observações / origem dos dados"]
    fonte = f'<div class="fonte"><b>Fontes:</b> {fonte}</div>' if isinstance(fonte, str) and fonte.strip() else ""
    return (f'<div class="ficha-rotulo">Época de plantio</div><div class="meses">{meses}</div>'
            f'<div class="ficha-rotulo">Ciclo e produção</div><div class="cards">{cards}</div>{fonte}')


# Colunas que podem ser editadas na ficha (as derivadas são recalculadas ao salvar)
EDITAVEIS = [
    "familia", "inicio janela temporal (mes)", "fim janela temporal (mes)",
    "Início de colheita após plantio (dias)", "meses até a 1ª colheita", "duração da colheita (meses)",
    "tipo de colheita", "espacamento (mxm)", "produtividade total do ciclo (kg/m²)",
    "valor comercial varejo (R$/kg)",
]
DERIVADAS = ["tempo total na terra (meses)", "produtividade por mês de colheita (kg/m²/mês)"]


def texto(valor) -> str:
    return "" if valor is None or (not isinstance(valor, str) and pd.isna(valor)) else str(valor)


def foi_editada(id_: int) -> bool:
    atual = carregar_planilha(PLANILHA).set_index("id").loc[id_, EDITAVEIS]
    original = carregar_planilha(PLANILHA_BACKUP).set_index("id")
    if id_ not in original.index:          # hortaliça que só existe na planilha em uso
        return False
    original = original.loc[id_, EDITAVEIS]
    return any(str(a) != str(o) for a, o in zip(atual, original))


def familias_existentes() -> list:
    return sorted(set(carregar_planilha(PLANILHA_BACKUP)["familia"].dropna())
                  | set(carregar_planilha(PLANILHA)["familia"].dropna()))


def campos_hortalica(v: dict, prefixo: str) -> dict:
    """Campos do formulário (edição e cadastro). Devolve os valores no formato das colunas da planilha."""
    def k(nome):
        return f"{prefixo}_{nome}"

    c1, c2 = st.columns(2)
    familias = familias_existentes()
    familia = c1.selectbox("Família botânica", familias, key=k("familia"),
                           index=familias.index(v["familia"]) if v.get("familia") in familias else None,
                           placeholder="Escolha a família")
    tipos = ["Única", "Parcelada"]
    tipo = c2.selectbox("Tipo de colheita", tipos, key=k("tipo"),
                        index=tipos.index(v["tipo de colheita"]) if v.get("tipo de colheita") in tipos else 0)

    st.markdown('<div class="ficha-rotulo">Época de plantio</div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    inicio = c1.selectbox("Primeiro mês", range(1, 13), key=k("inicio"),
                          index=int(v.get("inicio janela temporal (mes)", 1)) - 1, format_func=lambda m: MESES[m - 1])
    fim = c2.selectbox("Último mês", range(1, 13), key=k("fim"),
                       index=int(v.get("fim janela temporal (mes)", 12)) - 1, format_func=lambda m: MESES[m - 1])

    st.markdown('<div class="ficha-rotulo">Ciclo e produção</div>', unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    ate = c1.number_input("Meses até a 1ª colheita", 1, 12, int(v.get("meses até a 1ª colheita", 3)), key=k("ate"))
    duracao = c2.number_input("Meses de colheita", 1, 12, int(v.get("duração da colheita (meses)", 1)),
                              key=k("duracao"))
    dias = c3.text_input("Dias até a colheita (opcional)", texto(v.get("Início de colheita após plantio (dias)")),
                         key=k("dias"), placeholder="ex.: 90-110")
    c1, c2, c3 = st.columns(3)
    prod = c1.number_input("Produtividade do ciclo (kg/m²)", 0.0, 100.0,
                           float(v.get("produtividade total do ciclo (kg/m²)", 1.0)), 0.1, format="%.3f",
                           key=k("prod"))
    espac = c2.text_input("Espaçamento (m × m)", texto(v.get("espacamento (mxm)")), key=k("espac"),
                          placeholder="ex.: 0,3x0,3")
    preco = c3.number_input("Preço varejo (R$/kg)", 0.0, 1000.0,
                            float(v.get("valor comercial varejo (R$/kg)", 5.0)), 0.5, format="%.2f", key=k("preco"))
    st.caption("Tempo na terra (meses até a 1ª colheita + meses de colheita − 1) e produtividade por mês "
               "(produtividade do ciclo ÷ meses de colheita) são calculados ao salvar.")
    return {
        "familia": familia, "tipo de colheita": tipo,
        "inicio janela temporal (mes)": inicio, "fim janela temporal (mes)": fim,
        "meses até a 1ª colheita": ate, "duração da colheita (meses)": duracao,
        "Início de colheita após plantio (dias)": dias.strip(),
        "produtividade total do ciclo (kg/m²)": prod, "espacamento (mxm)": espac.strip(),
        "valor comercial varejo (R$/kg)": preco,
        "tempo total na terra (meses)": ate + duracao - 1,
        "produtividade por mês de colheita (kg/m²/mês)": prod / duracao,
    }


def erros_hortalica(valores: dict) -> list:
    erros = []
    if not valores["familia"]:
        erros.append("Escolha a família botânica (usada na regra de rotação).")
    if valores["tempo total na terra (meses)"] > 12:
        erros.append("A cultura ficaria mais de 12 meses na terra (meses até a colheita + meses de colheita − 1).")
    if valores["espacamento (mxm)"] and area_por_planta(valores["espacamento (mxm)"]) is None:
        erros.append("Espaçamento inválido. Use o formato linhas x plantas, ex.: 0,8x0,4.")
    return erros


def formulario_variante(v: pd.Series) -> None:
    """Formulário de edição de uma variante; ao salvar, grava na planilha em uso."""
    id_ = int(v["id"])
    no_backup = id_ in set(carregar_planilha(PLANILHA_BACKUP)["id"])
    with st.form(f"form_{id_}", border=False):
        valores = campos_hortalica(v.to_dict(), f"ed{id_}")
        st.caption(f"As alterações são gravadas em “{PLANILHA.name}”. O backup “{PLANILHA_BACKUP.name}” "
                   "não é alterado." if no_backup else
                   "Hortaliça cadastrada por você: não existe no backup, então pode ser excluída.")
        b1, b2 = st.columns(2)
        salvar = b1.form_submit_button("Salvar alterações", type="primary", use_container_width=True)
        if no_backup:
            restaurar, excluir = b2.form_submit_button("Restaurar dados originais", use_container_width=True), False
        else:
            restaurar, excluir = False, b2.form_submit_button("Excluir hortaliça", use_container_width=True)

    try:
        if restaurar:
            backup = carregar_planilha(PLANILHA_BACKUP)
            gravar_hortalica(id_, backup.loc[backup["id"] == id_, EDITAVEIS + DERIVADAS].iloc[0].to_dict())
            st.session_state["aviso"] = f"Dados originais de {v['nome']} restaurados do backup."
            st.rerun()
        if excluir:
            excluir_hortalica(id_)
            st.session_state["aviso"] = f"{v['nome']} excluída."
            st.rerun()
        if salvar:
            erros = erros_hortalica(valores)
            for e in erros:
                st.error(e)
            if not erros:
                gravar_hortalica(id_, valores)
                st.session_state["aviso"] = f"Dados de {v['nome']} salvos na planilha em uso."
                st.rerun()
    except PermissionError as e:
        st.error(str(e))


def restaurar_backup() -> None:
    """Apaga a planilha em uso; ela é recriada como cópia do backup."""
    try:
        PLANILHA.unlink(missing_ok=True)
    except PermissionError:
        raise PermissionError(f"Não foi possível restaurar: feche a planilha “{PLANILHA.name}” no Excel e tente de novo.")
    garantir_planilha_em_uso()


def confirmar_restauracao() -> None:
    def conteudo():
        backup = carregar_planilha(PLANILHA_BACKUP)
        em_uso = carregar_planilha(PLANILHA)
        criadas = em_uso[~em_uso["id"].isin(backup["id"])]["nome"].tolist()
        editadas = [n for i, n in zip(em_uso["id"], em_uso["nome"]) if i in set(backup["id"]) and foi_editada(int(i))]
        st.write("Todas as hortaliças voltam ao estado da planilha de backup. Isso não pode ser desfeito.")
        if editadas:
            st.markdown(f"**Perdem as edições:** {', '.join(editadas)}")
        if criadas:
            st.markdown(f"**São excluídas:** {', '.join(criadas)}")
        c1, c2 = st.columns(2)
        if c1.button("Cancelar", use_container_width=True):
            st.rerun()
        if c2.button("Restaurar", type="primary", use_container_width=True):
            try:
                restaurar_backup()
            except PermissionError as e:
                st.error(str(e))
                return
            st.session_state["aviso"] = "Hortaliças restauradas a partir do backup."
            st.rerun()
    st.dialog("Restaurar todas as hortaliças?")(conteudo)()


def nova_hortalica() -> None:
    """Janela de cadastro de uma hortaliça nova (gravada na planilha em uso)."""
    def conteudo():
        with st.form("form_nova", border=False):
            nome = st.text_input("Nome", max_chars=40, placeholder="ex.: Pak choi ou Alface de verão")
            st.caption("Para uma versão sazonal de uma hortaliça que já existe, termine o nome com "
                       "“de inverno” ou “de verão”: ela aparece junto da original.")
            valores = campos_hortalica({}, "nova")
            fonte = st.text_input("Observações (opcional)", placeholder="")
            cadastrar = st.form_submit_button("Adicionar hortaliça", type="primary", use_container_width=True)
        if cadastrar:
            nome = " ".join(nome.split())
            erros = erros_hortalica(valores)
            existentes = {str(n).strip().lower() for n in carregar_planilha(PLANILHA)["nome"]}
            if not nome:
                erros.insert(0, "Informe o nome da hortaliça.")
            elif nome.lower() in existentes:
                erros.insert(0, f"Já existe uma hortaliça chamada “{nome}”.")
            for e in erros:
                st.error(e)
            if not erros:
                try:
                    adicionar_hortalica({"nome": nome, "observações / origem dos dados": fonte.strip(), **valores})
                except PermissionError as e:
                    st.error(str(e))
                    return
                st.session_state["aviso"] = f"{nome} adicionada."
                st.rerun()
    st.dialog("Nova hortaliça", width="large")(conteudo)()


def ficha_variante(v: pd.Series) -> None:
    id_ = int(v["id"])
    selo = '<span class="ficha-familia">' + str(v["familia"]) + "</span>"
    if id_ not in set(carregar_planilha(PLANILHA_BACKUP)["id"]):
        selo += ' <span class="ficha-criada">criada por você</span>'
    elif foi_editada(id_):
        selo += ' <span class="ficha-editado">editado</span>'
    c1, c2 = st.columns([3, 1], vertical_alignment="center")
    c1.markdown(selo, unsafe_allow_html=True)
    editando = c2.toggle("Editar dados", key=f"editar_{id_}")
    if editando:
        formulario_variante(v)
    else:
        st.markdown(html_variante(v), unsafe_allow_html=True)


def abrir_ficha(produto: str) -> None:
    """Janela com os dados da hortaliça (uma aba por variante sazonal, se houver)."""
    def conteudo():
        df = carregar_planilha(PLANILHA)
        variantes = df[df["nome"].map(produto_de) == produto]
        if len(variantes) == 1:
            ficha_variante(variantes.iloc[0])
        else:
            for aba, (_, v) in zip(st.tabs(list(variantes["nome"])), variantes.iterrows()):
                with aba:
                    ficha_variante(v)
    st.dialog(produto, width="large")(conteudo)()


def grade_hortalicas(produtos: list) -> list:
    """Grade de toggles montada linha a linha (para as caixas ficarem alinhadas); devolve as ligadas."""
    n_ligadas = sum(st.session_state.get(f"tg_{p}", False) for p in produtos)
    c_tit, c_rest, c_bt = st.columns([3.2, 1, 1], vertical_alignment="bottom")
    with c_tit:
        secao(1, "Hortaliças que deseja cultivar", f"{n_ligadas} de {len(produtos)} selecionadas")
    with c_bt.container(key="botao_nova"):
        if st.button(":material/add: Nova hortaliça", use_container_width=True):
            nova_hortalica()
    with c_rest.container(key="botao_restaurar"):
        alterada = not carregar_planilha(PLANILHA).equals(carregar_planilha(PLANILHA_BACKUP))
        if st.button(":material/restore: Restaurar backup", use_container_width=True, disabled=not alterada,
                     help="Volta todas as hortaliças ao estado do backup" if alterada
                     else "As hortaliças já estão iguais ao backup"):
            confirmar_restauracao()
    escolhidas, ficha_aberta = [], None
    for inicio in range(0, len(produtos), COLUNAS_GRADE):
        colunas = st.columns(COLUNAS_GRADE, gap="small")
        for col, p in zip(colunas, produtos[inicio:inicio + COLUNAS_GRADE]):
            with col.container(key=f"caixa_{p}"):
                c_toggle, c_info = st.columns([5, 1], gap="small", vertical_alignment="center")
                padrao = {} if f"tg_{p}" in st.session_state else {"value": False}
                if c_toggle.toggle(p.upper(), key=f"tg_{p}", **padrao):
                    escolhidas.append(p)
                if c_info.button(":material/info:", key=f"info_{p}", help=f"Ver dados de {p}"):
                    ficha_aberta = p
    if ficha_aberta:
        abrir_ficha(ficha_aberta)
    return escolhidas


def painel_demanda(escolhidas: list) -> dict:
    """Um campo por hortaliça ligada, em 4 colunas; o quadro cresce conforme a seleção."""
    secao(2, "Demanda mensal", "quanto a família consome de cada hortaliça (kg/mês)")
    demanda = {}
    with st.container(key="painel_demanda"):
        if not escolhidas:
            st.caption("Ative alguma hortaliça para informar a demanda.")
        colunas = st.columns(4)
        for k, p in enumerate(escolhidas):
            padrao = {} if f"dem_{p}" in st.session_state else {"value": DEMANDA_PADRAO.get(p, 1.0)}
            demanda[p] = colunas[k % 4].number_input(p, min_value=0.0, step=0.1, key=f"dem_{p}", **padrao)
    return demanda


def barra_variaveis() -> dict:
    """Variáveis do modelo na barra lateral, uma abaixo da outra."""
    with st.sidebar:
        st.markdown('<div class="sb-titulo">Variáveis do modelo</div>', unsafe_allow_html=True)

        st.markdown('<div class="grupo">Canteiro</div>', unsafe_allow_html=True)
        c1, c2 = st.columns(2)
        comprimento = c1.number_input("Comprimento (m)", 0.2, 50.0, 5.0, 0.5)
        largura = c2.number_input("Largura (m)", 0.2, 50.0, 2.0, 0.5)
        n_subareas = st.number_input("Nº de subáreas", 1, 20, 8, 1)
        area = comprimento * largura
        st.markdown(f'<div class="resumo-area">'
                    f'<div><div class="rotulo">Área total</div><div class="valor">{area:.2f} m²</div></div>'
                    f'<div><div class="rotulo">Por subárea</div><div class="valor">{area / n_subareas:.2f} m²</div></div>'
                    f'</div>'.replace(".", ","), unsafe_allow_html=True)

        st.markdown('<div class="grupo">Pesos do objetivo</div>', unsafe_allow_html=True)
        alpha = st.number_input("α · variedade", 0.0, 1.0, 0.3, 0.05)
        beta = st.number_input("β · regularidade", 0.0, 1.0, 0.3, 0.05)
        gamma = st.number_input("γ · desperdício", 0.0, 1.0, 0.3, 0.05)

        st.markdown('<div class="grupo">Solver</div>', unsafe_allow_html=True)
        c1, c2 = st.columns(2)
        tempo_min = c1.number_input("Tempo (min)", 0.5, 30.0, 1.0, 0.5, format="%.1f")
        tempo_limite = int(round(tempo_min * 60))   # o solver recebe segundos
        gap_pct = c2.number_input("Gap (%)", 0.0, 50.0, 1.0, 0.5, format="%.1f",
                                  help="Distância máxima aceita entre a solução encontrada e a ótima. "
                                       "Valores maiores deixam a otimização mais rápida.")
        tolerancia = gap_pct / 100   # o solver recebe a fração (1% -> 0.01)
    return dict(comprimento=comprimento, largura=largura, n_subareas=int(n_subareas),
                alpha=alpha, beta=beta, gamma=gamma, tempo_limite=tempo_limite, tolerancia=tolerancia)


# =============================================================================================
# Modelos salvos (arquivos .json na pasta "modelos")
# =============================================================================================

CORES = ["#a8c5a0", "#e8b38a", "#c9b6e4", "#f2d48f", "#9fc7d6", "#e6a6a6", "#b8d69a", "#d9b99b",
         "#a6b8e6", "#f0c2d8", "#c7d9b0", "#e0c98f", "#9ed3c0", "#d7a9c9", "#bcc4a2", "#f1b77e"]


def nome_padrao() -> str:
    n = len(list(PASTA_MODELOS.glob("*.json"))) if PASTA_MODELOS.exists() else 0
    return f"Cronograma {n + 1}"


def salvar_modelo(resultado: dict, entradas: dict, demanda: dict, nome: str = "", catalogo: list | None = None) -> str:
    PASTA_MODELOS.mkdir(exist_ok=True)
    agora = dt.datetime.now()
    id_ = agora.strftime("%Y%m%d-%H%M%S")
    modelo = {"id": id_, "nome": nome.strip() or nome_padrao(), "criado_em": agora.isoformat(timespec="seconds"),
              "entradas": entradas, "demanda": demanda, "resultado": resultado,
              "catalogo": catalogo or []}   # dados das hortaliças usados nesta otimização
    (PASTA_MODELOS / f"{id_}.json").write_text(json.dumps(modelo, ensure_ascii=False, indent=1, default=str),
                                               encoding="utf-8")
    return id_


def listar_modelos() -> list:
    if not PASTA_MODELOS.exists():
        return []
    modelos = []
    for arq in sorted(PASTA_MODELOS.glob("*.json"), reverse=True):   # mais recentes primeiro
        try:
            modelos.append(json.loads(arq.read_text(encoding="utf-8")))
        except (OSError, json.JSONDecodeError):
            continue
    return modelos


def renomear_modelo(id_: str, nome: str) -> None:
    arq = PASTA_MODELOS / f"{id_}.json"
    modelo = json.loads(arq.read_text(encoding="utf-8"))
    modelo["nome"] = nome.strip()
    arq.write_text(json.dumps(modelo, ensure_ascii=False, indent=1, default=str), encoding="utf-8")


def excluir_modelo(id_: str) -> None:
    (PASTA_MODELOS / f"{id_}.json").unlink(missing_ok=True)


def confirmar_exclusao(modelo: dict) -> None:
    def conteudo():
        st.write(f"O **{modelo['nome']}** será apagado definitivamente.")
        c1, c2 = st.columns(2)
        if c1.button("Cancelar", use_container_width=True):
            st.rerun()
        if c2.button("Excluir", type="primary", use_container_width=True):
            excluir_modelo(modelo["id"])
            st.session_state["aviso"] = f"{modelo['nome']} excluído."
            st.rerun()
    st.dialog("Excluir cronograma?")(conteudo)()


def lista_modelos(modelos: list) -> tuple:
    """Cartões dos modelos salvos; devolve (ação, modelo) do botão clicado."""
    secao(3, "Seus cronogramas", f"{len(modelos)} salvo(s)" if modelos else "")
    acao = (None, None)
    with st.container(key="lista_modelos"):
        if not modelos:
            st.markdown('<div class="vazio-lista">Nenhum cronograma ainda. Escolha as hortaliças e clique em '
                        '<b>GERAR CRONOGRAMA</b>.</div>', unsafe_allow_html=True)
        for m in modelos:
            res, ent = m["resultado"], m["entradas"]
            pct = res["metricas"].get("pct_demanda", 0)
            classe = "" if pct >= 80 else ("medio" if pct >= 50 else "baixo")
            data = dt.datetime.fromisoformat(m["criado_em"]).strftime("%d/%m/%Y às %H:%M")
            info = (f'{data} · {len(m["demanda"])} hortaliças · {br(ent["comprimento"] * ent["largura"], 1)} m² · '
                    f'{ent["n_subareas"]} subáreas')
            with st.container(key=f"modelo_{m['id']}"):
                c_txt, c_del, c_ver = st.columns([10, 1, 1], vertical_alignment="center")
                c_txt.markdown(f'<div class="mod-nome">{m["nome"]}<span class="mod-pct {classe}">'
                               f'{br(pct, 0)}% da demanda (em R$)</span></div><div class="mod-info">{info}</div>',
                               unsafe_allow_html=True)
                if c_del.button(":material/delete: Excluir", key=f"del_{m['id']}", use_container_width=True):
                    acao = ("excluir", m)
                if c_ver.button(":material/bar_chart: Ver resultados", key=f"ver_{m['id']}", use_container_width=True):
                    acao = ("ver", m)
    return acao


def html_mapa(mapa: list) -> str:
    """Grade subárea × mês colorida pela hortaliça (🌱 plantio, 🧺 colheita)."""
    produtos = sorted({c["produto"] for c in mapa if c["produto"]})
    cor = {p: CORES[k % len(CORES)] for k, p in enumerate(produtos)}
    subareas = sorted({c["subarea"] for c in mapa})
    por_celula = {(c["subarea"], c["mes"]): c for c in mapa}
    partes = ['<div class="mapa"><div></div>'] + [f'<div class="cab">{m}</div>' for m in MESES]
    for l in subareas:
        partes.append(f'<div class="sub">Subárea {l}</div>')
        for j in range(1, 13):
            c = por_celula[l, j]
            if not c["produto"]:
                partes.append('<div class="cel vz">·</div>')
                continue
            icone = {"plantio": "🌱", "colheita": "🧺", "plantio_colheita": "🌱🧺"}.get(c["fase"], "&nbsp;")
            classe = "cel cu" if c["fase"] == "cultivo" else "cel"
            partes.append(f'<div class="{classe}" style="background:{cor[c["produto"]]}" '
                          f'title="{c["variante"]} ({c["fase"].replace("_", " e ")})"><div class="ic">{icone}</div>{c["produto"]}</div>')
    partes.append("</div>")
    legenda = "".join(f'<span><span class="q" style="background:{cor[p]}"></span>{p}</span>' for p in produtos)
    return "".join(partes) + f'<div class="legenda">{legenda}<span>🌱 plantio · 🧺 colheita</span></div>'


GLOSSARIO = ('<div class="hc-leg"><b>Demanda atendida</b>: parte da colheita que supre a demanda da família no mês (nunca passa da demanda). O que é colhido além disso é <b>excedente</b>, já que o modelo não guarda estoque de um mês para o outro. Colhido = demanda atendida + excedente.</div>')


def fmt_tempo(segundos: float) -> str:
    """75 -> '1 min 15 s'; 120 -> '2 min'; 0,5 -> '0,5 s'."""
    segundos = float(segundos)
    if segundos < 60:
        return f"{br(segundos, 1)} s"
    minutos, resto = divmod(int(round(segundos)), 60)
    return f"{minutos} min" + (f" {resto} s" if resto else "")


def casas_eixo(passo: float) -> int:
    """Casas decimais para os rótulos do eixo não se repetirem (passo 0,5 -> 1 casa; 0,05 -> 2)."""
    return 0 if passo >= 1 else (1 if passo >= 0.1 else 2)


def cor_pct(pct: float) -> str:
    return "var(--verde)" if pct >= 80 else ("#d4a017" if pct >= 50 else "#c0563b")


def html_grafico_mensal(atendimento: list) -> str:
    """Barras de % da demanda atendida em cada mês (linha tracejada = 100%)."""
    barras = []
    for a in atendimento:
        pct = max(0.0, min(float(a["pct"]), 100.0))
        barras.append(f'<div class="gm-col" title="{MESES[a["mes"] - 1]}: {br(a["pct"], 1)}% da demanda do mês, em valor (R$)">'
                      f'<div class="gm-val">{br(a["pct"], 0)}%</div>'
                      f'<div class="gm-trilho"><div class="gm-barra" style="height:{pct}%;background:{cor_pct(pct)}">'
                      f'</div></div><div class="gm-mes">{MESES[a["mes"] - 1]}</div></div>')
    return f'<div class="gm">{"".join(barras)}</div>'


def precos_modelo(modelo: dict) -> dict:
    """R$/kg de cada hortaliça usado no modelo (média das variantes, como no cronograma.py)."""
    catalogo = modelo.get("catalogo") or catalogo_da_planilha(carregar_planilha(PLANILHA))
    soma, n = {}, {}
    for v in catalogo:
        soma[v["produto"]] = soma.get(v["produto"], 0) + float(v["preco_kg"])
        n[v["produto"]] = n.get(v["produto"], 0) + 1
    return {p: soma[p] / n[p] for p in soma}


def html_grafico_producao(consumo: list, preco: dict, unidade: str = "kg") -> str:
    """Linhas mensais de colhido, demanda atendida, excedente e demanda (tracejada), em kg ou em R$."""
    em_rs = unidade == "R$"
    series = {k: [0.0] * 12 for k in ("colhido", "consumido", "excedente", "demanda")}
    exc_rs = [0.0] * 12
    for c in consumo:
        j = c["mes"] - 1
        fator = preco.get(c["produto"], 0) if em_rs else 1.0
        series["colhido"][j] += c["colhido_kg"] * fator
        series["consumido"][j] += c["consumido_kg"] * fator
        series["demanda"][j] += c["demanda_kg"] * fator
        series["excedente"][j] += c["excedente_kg"] * fator
        exc_rs[j] += c["excedente_kg"] * preco.get(c["produto"], 0)
    fmt = (lambda v, casas=2: f"R$ {br(v, casas)}") if em_rs else (lambda v, casas=1: f"{br(v, casas)} kg")
    estilo = {   # rótulo, cor, tracejado
        "colhido": ("Colhido", "#3d6b45", ""),
        "consumido": ("Demanda atendida", "#8fb573", ""),
        "excedente": ("Excedente", "#d9a441", ""),
        "demanda": ("Demanda", "#8a8277", "6 5"),
    }
    L, R, T, B, W, H = (70 if em_rs else 46), 14, 12, 30, 1000, 250          # margens e tamanho do desenho
    topo = max(max(v) for v in series.values()) or 1
    passo = 10 ** len(str(int(topo))) / 20                # escala "redonda" do eixo y (até 6 divisões)
    while topo / passo > 6:
        passo *= 2
    topo = passo * (int(topo / passo) + 1)
    x = lambda j: L + j * (W - L - R) / 11
    y = lambda v: T + (H - T - B) * (1 - v / topo)

    partes = [f'<svg viewBox="0 0 {W} {H}" class="gl">']
    k = 0.0
    while k <= topo + 1e-9:                                # grade horizontal e rótulos do eixo y
        partes.append(f'<line x1="{L}" x2="{W - R}" y1="{y(k):.1f}" y2="{y(k):.1f}" class="grade"/>'
                      f'<text x="{L - 8}" y="{y(k) + 4:.1f}" class="eixo" text-anchor="end">{("R$ " if em_rs else "") + br(k, casas_eixo(passo))}</text>')
        k += passo
    for j in range(12):
        partes.append(f'<text x="{x(j):.1f}" y="{H - 8}" class="eixo" text-anchor="middle">{MESES[j]}</text>')
    for nome in ("demanda", "colhido", "consumido", "excedente"):
        rotulo, cor, traco = estilo[nome]
        pts = " ".join(f"{x(j):.1f},{y(v):.1f}" for j, v in enumerate(series[nome]))
        partes.append(f'<polyline points="{pts}" fill="none" stroke="{cor}" stroke-width="{2 if traco else 3}" '
                      f'stroke-dasharray="{traco}" stroke-linejoin="round" stroke-linecap="round"/>')
        if not traco:
            for j, v in enumerate(series[nome]):
                partes.append(f'<circle cx="{x(j):.1f}" cy="{y(v):.1f}" r="4.5" fill="#fff" stroke="{cor}" '
                              f'stroke-width="2.5"><title>{MESES[j]} · {rotulo}: {fmt(v)}</title></circle>')
    partes.append("</svg>")
    legenda = "".join(
        f'<span><span class="ln" style="border-top:3px {"dashed" if traco else "solid"} {cor}"></span>{rotulo}</span>'
        for rotulo, cor, traco in estilo.values())
    total_kg = sum(c["excedente_kg"] for c in consumo)
    return (f'<div class="gl-caixa"><div class="gl-leg">{legenda}<span class="gl-unid">{unidade} por mês</span></div>'
            f'{"".join(partes)}</div>'
            f'<div class="hc-leg">Excedente no ano: {br(total_kg, 1)} kg, que valeriam R$ {br(sum(exc_rs))} no varejo · '
            f'passe o mouse sobre os pontos para ver os valores.</div>')


def motivos_fora(modelo: dict) -> dict:
    """Motivo provável de cada hortaliça que ficou fora do plano (deduzido dos dados, não do solver)."""
    res, ent, demanda = modelo["resultado"], modelo["entradas"], modelo["demanda"]
    fora = res.get("nao_plantadas", [])
    if not fora:
        return {}
    catalogo = modelo.get("catalogo") or catalogo_da_planilha(carregar_planilha(PLANILHA))
    area_sub = ent["comprimento"] * ent["largura"] / ent["n_subareas"]

    gamma = float(ent.get("gamma", 0))

    def valor_por_mes(v):
        """R$ líquido por mês em que a cultura ocupa uma subárea, como na função objetivo:
        demanda atendida (limitada pela demanda) menos gamma × excedente."""
        kg = float(v["prod_mes_kg_m2"]) * area_sub
        consumo = min(kg, demanda.get(v["produto"], 0))
        liquido = (consumo - gamma * (kg - consumo)) * float(v["preco_kg"])
        return liquido * int(v["duracao_colheita"]) / int(v["meses_na_terra"])

    plantadas = {r["produto"] for r in res.get("resumo_hortalicas", []) if r["colhido_kg"] > 0}
    ref = [valor_por_mes(v) for v in catalogo if v["produto"] in plantadas]
    media = sum(ref) / len(ref) if ref else 0
    motivos = {}
    for p in fora:
        variantes = [v for v in catalogo if v["produto"] == p]
        if not variantes:
            continue
        esp = [area_por_planta(v.get("espacamento_m2")) for v in variantes]
        if all(e is not None and e > area_sub for e in esp):
            motivos[p] = (f"não cabe na subárea: uma planta precisa de {br(min(esp))} m² e cada subárea tem "
                          f"{br(area_sub)} m².")
            continue
        if all(float(v["prod_mes_kg_m2"]) <= 0 for v in variantes):
            motivos[p] = "produtividade zero no catálogo."
            continue
        v = max(variantes, key=valor_por_mes)
        colheita = "1 mês" if int(v["duracao_colheita"]) == 1 else f"{v['duracao_colheita']} meses"
        kg = float(v["prod_mes_kg_m2"]) * area_sub
        dem = demanda.get(p, 0)
        if valor_por_mes(v) <= 0:
            motivos[p] = (f"cada colheita renderia {br(kg, 1)} kg por subárea para uma demanda de {br(dem, 1)} kg/mês. "
                          f"Com o peso de desperdício γ = {br(gamma)}, a penalidade pela sobra supera o valor do que "
                          f"atenderia da demanda.")
        elif media and valor_por_mes(v) < media:
            sobra = " (já descontada a penalidade pela sobra)" if kg > dem and gamma > 0 else ""
            motivos[p] = (f"ocuparia uma subárea por {v['meses_na_terra']} meses para colher em {colheita}, rendendo "
                          f"R$ {br(valor_por_mes(v))} por mês de terra{sobra}, contra R$ {br(media)} em média nas "
                          f"hortaliças plantadas. O modelo preferiu usar o espaço com outras hortaliças.")
        else:
            motivos[p] = ("rende bem por área, mas não coube no plano. Provavelmente a época de plantio ou a rotação de "
                          "famílias conflitou com as hortaliças escolhidas.")
    return motivos


def html_tabela_hortalicas(resumo: list, motivos: dict, preco: dict) -> str:
    linhas = []
    for r in sorted(resumo, key=lambda r: -r["pct_demanda_atendida"]):
        pct = float(r["pct_demanda_atendida"])
        fora = r["colhido_kg"] <= 0
        nome = f'<b>{r["produto"]}</b>'
        if fora:
            nome += f'<div class="th-motivo">Fora do plano (motivo provável): {motivos.get(r["produto"], "sem colheita no plano.")}</div>'
        linhas.append(
            f'<tr class="{"th-fora" if fora else ""}"><td>{nome}</td>'
            f'<td><div class="th-pct"><div class="th-trilho"><div style="width:{min(pct, 100)}%;background:{cor_pct(pct)}">'
            f'</div></div><span>{br(pct, 0)}%</span></div></td>'
            f'<td class="n">{br(r["demanda_anual_kg"], 1)}</td><td class="n">{br(r["colhido_kg"], 1)}</td>'
            f'<td class="n">{br(r["consumido_kg"], 1)}</td><td class="n">{br(r["excedente_kg"], 1)}</td>'
            f'<td class="n">{r["meses_com_colheita"]}</td><td class="n">{r["meses_demanda_atendida"]}</td>'
            f'<td class="n">R$ {br(r["valor_consumido_rs"])}</td></tr>')
    # linha de total: kg somados; % em valor (R$), como no Resumo, e em kg ao lado
    dem_kg = sum(r["demanda_anual_kg"] for r in resumo)
    con_kg = sum(r["consumido_kg"] for r in resumo)
    dem_rs = sum(r["demanda_anual_kg"] * preco.get(r["produto"], 0) for r in resumo)
    con_rs = sum(r["valor_consumido_rs"] for r in resumo)
    pct_rs = 100 * con_rs / dem_rs if dem_rs else 0
    pct_kg = 100 * con_kg / dem_kg if dem_kg else 0
    linhas.append(
        f'<tr class="th-total"><td><b>Total</b><div class="th-sub">% em valor (R$) · em kg: {br(pct_kg, 0)}%</div></td>'
        f'<td><div class="th-pct"><div class="th-trilho"><div style="width:{min(pct_rs, 100)}%;background:{cor_pct(pct_rs)}">'
        f'</div></div><span>{br(pct_rs, 0)}%</span></div></td>'
        f'<td class="n">{br(dem_kg, 1)}</td><td class="n">{br(sum(r["colhido_kg"] for r in resumo), 1)}</td>'
        f'<td class="n">{br(con_kg, 1)}</td><td class="n">{br(sum(r["excedente_kg"] for r in resumo), 1)}</td>'
        f'<td class="n">–</td><td class="n">–</td><td class="n">R$ {br(con_rs)}</td></tr>')
    cab = ("<tr><th>Hortaliça</th><th>% da demanda</th><th class='n'>Demanda<br>(kg/ano)</th>"
           "<th class='n'>Colhido<br>(kg)</th><th class='n'>Demanda<br>atendida (kg)</th><th class='n'>Excedente<br>(kg)</th>"
           "<th class='n'>Meses com<br>colheita</th><th class='n'>Meses<br>100%</th><th class='n'>Economia</th></tr>")
    return (f'<table class="th">{cab}{"".join(linhas)}</table>'
            '<div class="hc-leg">% da demanda de cada hortaliça = demanda atendida ÷ demanda. Para uma hortaliça só, '
            'o resultado é o mesmo em kg ou em R$ (o preço por kg se cancela). No total, que soma hortaliças diferentes, '
            'a % é em valor (R$), como no Resumo.</div>')


def html_calor_consumo(consumo: list, preco: dict) -> str:
    """Hortaliça × mês: cor = % da demanda do mês que foi atendida; passe o mouse para ver os kg."""
    total = {}
    for c in consumo:
        total[c["produto"]] = total.get(c["produto"], 0) + c["consumido_kg"] / (c["demanda_kg"] or 1)
    produtos = sorted(total, key=lambda p: -total[p])   # mesma ordem da tabela (mais atendidas primeiro)
    celula = {(c["produto"], c["mes"]): c for c in consumo}
    partes = ['<div class="hc"><div></div>'] + [f'<div class="cab">{m}</div>' for m in MESES]
    for p in produtos:
        partes.append(f'<div class="nome">{p}</div>')
        for j in range(1, 13):
            c = celula[p, j]
            pct = 100 * c["consumido_kg"] / c["demanda_kg"] if c["demanda_kg"] else 0
            sobra = c["excedente_kg"] > max(0.01, 0.02 * c["demanda_kg"])   # ignora sobras de arredondamento
            dica = (f'{p}, {MESES[j - 1]}: demanda {br(c["demanda_kg"])} kg · colhido {br(c["colhido_kg"])} kg · '
                    f'demanda atendida {br(c["consumido_kg"])} kg · excedente {br(c["excedente_kg"])} kg')
            if pct <= 0.5:
                partes.append(f'<div class="cel vazio" title="{dica}">–</div>')
            else:
                alfa = 0.25 + 0.75 * min(pct, 100) / 100
                partes.append(f'<div class="cel" title="{dica}" style="background:rgba(61,107,69,{alfa:.2f});'
                              f'color:{"#fff" if alfa > 0.6 else "#2d2a26"}">{br(pct, 0)}{"<sup>+</sup>" if sobra else ""}</div>')
    # linha de total do mês: % em valor (R$), igual ao gráfico do Resumo
    partes.append('<div class="nome total">Total (R$)</div>')
    for j in range(1, 13):
        do_mes = [c for c in consumo if c["mes"] == j]
        dem_rs = sum(c["demanda_kg"] * preco.get(c["produto"], 0) for c in do_mes)
        con_rs = sum(c["consumido_kg"] * preco.get(c["produto"], 0) for c in do_mes)
        dem_kg = sum(c["demanda_kg"] for c in do_mes)
        con_kg = sum(c["consumido_kg"] for c in do_mes)
        pct = 100 * con_rs / dem_rs if dem_rs else 0
        dica = (f'Total de {MESES[j - 1]}: demanda atendida de R$ {br(con_rs)} em R$ {br(dem_rs)} ({br(pct, 1)}% em valor) · '
                f'{br(con_kg, 1)} kg de {br(dem_kg, 1)} kg ({br(100 * con_kg / dem_kg if dem_kg else 0, 1)}% em kg)')
        partes.append(f'<div class="cel total" title="{dica}" style="border-color:{cor_pct(pct)};color:{cor_pct(pct)}">'
                      f'{br(pct, 0)}%</div>')
    partes.append("</div>")
    return ("".join(partes) + '<div class="hc-leg">Número = % da demanda do mês atendida (igual em kg ou em R$) · '
            'Total = todas as hortaliças, em valor (R$) · '
            '<sup>+</sup> = sobrou colheita naquele mês · passe o mouse para ver os kg.</div>')


MESES_LONGOS = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
                "outubro", "novembro", "dezembro"]


def _passo(mes: int, delta: int) -> int:
    return (mes - 1 + delta) % 12 + 1


def estado_canteiro(res: dict, mes: int) -> list:
    """Para cada subárea no mês: o que ocupa, desde quando, até quando, colheita e excedente do mês."""
    mapa = {(c["subarea"], c["mes"]): c for c in res["mapa"]}
    subareas = sorted({c["subarea"] for c in res["mapa"]})
    colheita = {}
    for e in res["calendario"]:
        if e["acao"] == "colher":   # só a colheita da cultura que ocupa a subárea no mês
            colheita[e["subarea"], e["mes"], e["variante"]] = colheita.get((e["subarea"], e["mes"], e["variante"]), 0) + (e["kg"] or 0)
    colhido_prod = {(c["produto"], c["mes"]): c["colhido_kg"] for c in res["consumo"]}
    excedente_prod = {(c["produto"], c["mes"]): c["excedente_kg"] for c in res["consumo"]}
    vazios = {(v["subarea"], m): v for v in res.get("vazios", []) for m in v["meses"]}
    inicio_fase = ("plantio", "plantio_colheita")
    estado = []
    for l in subareas:
        c = mapa[l, mes]
        item = {"subarea": l, "produto": c["produto"], "variante": c["variante"], "fase": c["fase"]}
        if c["produto"]:
            # volta até o mês do plantio e avança até o último mês ocupado por este mesmo plantio
            ini, n = mes, 0
            while mapa[l, ini]["fase"] not in inicio_fase and n < 12:
                ini, n = _passo(ini, -1), n + 1
            fim, n = mes, 0
            while n < 11:
                prox = mapa[l, _passo(fim, 1)]
                if prox["variante"] != c["variante"] or prox["fase"] in inicio_fase:
                    break
                fim, n = _passo(fim, 1), n + 1
            kg = colheita.get((l, mes, c["variante"]), 0)
            total = colhido_prod.get((c["produto"], mes), 0)
            exc = excedente_prod.get((c["produto"], mes), 0) * kg / total if total else 0
            item.update(plantio=ini, ate=fim, kg=kg, excedente=exc)
        else:
            item["recomendacao"] = vazios.get((l, mes), {}).get("texto", "")
        estado.append(item)
    return estado


def html_canteiro(res: dict, ent: dict, mes: int) -> str:
    """Desenho do canteiro (vista de cima) no mês: um cartão por subárea."""
    estado = estado_canteiro(res, mes)
    produtos = sorted({c["produto"] for c in res["mapa"] if c["produto"]})
    cor = {p: CORES[k % len(CORES)] for k, p in enumerate(produtos)}   # mesmas cores da matriz de cultivo
    comp, larg = max(ent["comprimento"], ent["largura"]), min(ent["comprimento"], ent["largura"])
    n = len(estado)
    alvo = max(1, min(4, n, math.ceil(math.sqrt(n * comp / larg))))   # grade parecida com o formato do canteiro
    colunas = min((c for c in (alvo - 1, alvo, alvo + 1) if 1 <= c <= min(4, n)),   # sem sobrar espaço vazio
                  key=lambda c: (c * math.ceil(n / c) - n, abs(c - alvo)))
    etiquetas = {"plantio": ("🌱 Plantio", "pl"), "colheita": ("🧺 Colheita", "co"),
                 "plantio_colheita": ("🌱 Plantio e 🧺 colheita", "pc"), "cultivo": ("Em cultivo", "cu")}
    cartoes = []
    for e in estado:
        num = f'<span class="cc-num">{e["subarea"]}</span>'
        if not e["produto"]:
            rec = f'<div class="cc-rec">{e["recomendacao"]}</div>' if e.get("recomendacao") else ""
            cartoes.append(f'<div class="cc livre"><div class="cc-topo">{num}<span class="cc-nome">Livre</span></div>'
                           f'{rec}</div>')
            continue
        rotulo, classe = etiquetas.get(e["fase"], ("", "cu"))
        total = (e["ate"] - e["plantio"]) % 12 + 1          # meses que este plantio fica na terra
        atual = (mes - e["plantio"]) % 12 + 1               # em que mês do ciclo está
        colheita = ""
        if e["kg"]:
            sobra = f'<span class="cc-sobra">· {br(e["excedente"], 1)} kg sobram</span>' if e["excedente"] > 0.05 else ""
            colheita = f'<div class="cc-kg"><b>{br(e["kg"], 1)} kg</b> colhidos no fim do mês {sobra}</div>'
        cartoes.append(
            f'<div class="cc" style="--cor:{cor[e["produto"]]}">'
            f'<div class="cc-topo">{num}<span class="cc-nome">{e["variante"]}</span>'
            f'<span class="cc-fase {classe}">{rotulo}</span></div>'
            f'<div class="cc-prog"><div style="width:{100 * atual / total:.0f}%"></div></div>'
            f'<div class="cc-ciclo">Mês {atual} de {total} · plantada no início de {MESES[e["plantio"] - 1].lower()} · '
            f'sai no fim de {MESES[e["ate"] - 1].lower()}</div>{colheita}</div>')
    return (f'<div class="canteiro"><div class="cc-grade" style="grid-template-columns:repeat({colunas}, 1fr)">'
            f'{"".join(cartoes)}</div></div>'
            f'<div class="cc-medida">Canteiro de {br(comp, 1)} m × {br(larg, 1)} m · {n} subáreas de '
            f'{br(comp * larg / n)} m² (disposição das subáreas meramente ilustrativa)</div>')


def html_acoes_mes(res: dict, mes: int) -> str:
    """Ações do mês: primeiro os plantios (início do mês), depois as colheitas (fim do mês)."""
    acoes = [e for e in res["calendario"] if e["mes"] == mes]
    acoes.sort(key=lambda e: (e["acao"] != "plantar", e["subarea"]))
    if not acoes:
        return '<div class="vazio-lista">Nenhum plantio ou colheita neste mês.</div>'
    linhas = "".join(
        f'<tr><td>{"🌱 Plantar" if e["acao"] == "plantar" else "🧺 Colher"}</td>'
        f'<td class="n">{e["subarea"]}</td><td>{e["variante"]}</td>'
        f'<td class="n">{br(e["kg"], 2) + " kg" if e["kg"] else "–"}</td></tr>' for e in acoes)
    return ('<table class="th"><tr><th>Ação</th><th class="n">Subárea</th><th>Hortaliça</th>'
            f'<th class="n">Colheita</th></tr>{linhas}</table>')


def card(rotulo: str, valor: str, detalhe: str = "") -> str:
    return f'<div class="card"><div class="r">{rotulo}</div><div class="v">{valor}</div><div class="d">{detalhe}</div></div>'


def usar_demanda(demanda: dict) -> list:
    """Copia a demanda de um modelo para a tela principal (liga as hortaliças e preenche os kg/mês).
    Devolve as hortaliças que não existem mais na planilha em uso."""
    existentes = {produto_de(n) for n in carregar_planilha(PLANILHA)["nome"]}
    for p in existentes:
        st.session_state[f"tg_{p}"] = p in demanda
    for p, q in demanda.items():
        if p in existentes:
            st.session_state[f"dem_{p}"] = float(q)
    return [p for p in demanda if p not in existentes]


def abrir_modelo(modelo: dict) -> None:
    """Janela com os resultados de um modelo salvo."""
    res, ent = modelo["resultado"], modelo["entradas"]
    m = res["metricas"]

    def conteudo():
        data = dt.datetime.fromisoformat(modelo["criado_em"]).strftime("%d/%m/%Y às %H:%M")
        c_nome, c_bt = st.columns([4, 1], vertical_alignment="bottom")
        novo_nome = c_nome.text_input("Nome do cronograma", modelo["nome"], max_chars=60, key=f"nome_{modelo['id']}")
        if c_bt.button("Renomear", use_container_width=True, key=f"renomear_{modelo['id']}",
                       disabled=not novo_nome.strip() or novo_nome.strip() == modelo["nome"]):
            renomear_modelo(modelo["id"], novo_nome)
            st.session_state["aviso"] = f"Cronograma renomeado para “{novo_nome.strip()}”."
            st.rerun()
        st.markdown(f'<span class="ficha-familia">{res["mensagem"]}</span>'
                    f'<div class="mod-info">Gerado em {data} · resolvido em {fmt_tempo(m.get("tempo_s", 0))}</div>',
                    unsafe_allow_html=True)
        resumo, hort, canteiro, matriz, entr = st.tabs(["Resumo", "Hortaliças", "Mapa do canteiro", "Matriz de cultivo",
                                                        "Entradas"])

        with resumo:
            demanda_kg_ano = 12 * sum(modelo["demanda"].values())
            pct_kg = 100 * m.get("consumido_total_kg", 0) / demanda_kg_ano if demanda_kg_ano else 0
            n_total = len(modelo["demanda"])                       # hortaliças com demanda
            n_fora = len(set(res.get("nao_plantadas", [])))       # sem colheita no plano (inclui as que não cabem)
            cards = "".join([
                card("Demanda atendida (em R$)", f'{br(m["pct_demanda"], 1)}%',
                     f'em valor, no ano · em kg: {br(pct_kg, 1)}%'),
                card("Atendimento no pior mês (em R$)", f'{br(m["pct_pior_mes"], 1)}%',
                     f'em {MESES[int(m["mes_pior"]) - 1]}, em valor'),
                card("Economia estimada", f'R$ {br(m["valor_consumido_rs"])}',
                     f'valor da demanda atendida, de R$ {br(m.get("producao_bruta_rs", 0))} colhidos'),
                card("Colhido no ano", f'{br(m["colhido_total_kg"], 1)} kg',
                     f'{br(m.get("consumido_total_kg", 0), 1)} kg de demanda atendida · {br(m["excedente_total_kg"], 1)} kg de excedente'),
                card("Aproveitamento", f'{br(m["pct_aproveitamento"], 1)}%',
                     f'do colhido atende a demanda · excedente vale R$ {br(m.get("valor_excedente_rs", 0))}'),
                card("Ocupação", f'{br(m["pct_area_ocupada"], 1)}%', "do canteiro ao longo do ano"),
                card("Hortaliças por mês", br(m["hortalicas_por_mes"], 1), "colhidas, em média"),
                card("Famílias por mês", br(m["familias_por_mes"], 1), "colhidas, em média"),
                card("Hortaliças no plano", f'{n_total - n_fora} de {n_total}',
                     "todas as escolhidas entraram no plano" if not n_fora else
                     f'{n_fora} {"ficou" if n_fora == 1 else "ficaram"} de fora (motivo na aba Hortaliças)'),
            ])
            area = ent["comprimento"] * ent["largura"]
            canteiro_html = "".join(
                f'<div><div class="rotulo">{r}</div><div class="valor">{v}</div></div>' for r, v in [
                    ("Canteiro", f'{br(ent["comprimento"], 1)} m × {br(ent["largura"], 1)} m'),
                    ("Área total", f"{br(area)} m²"),
                    ("Subáreas", str(ent["n_subareas"])),
                    ("Área por subárea", f'{br(area / ent["n_subareas"])} m²'),
                ])
            st.markdown(f'<div class="faixa-canteiro">{canteiro_html}</div>'
                        f'<div class="ficha-rotulo">Indicadores</div><div class="cards">{cards}</div>'
                        + GLOSSARIO,
                        unsafe_allow_html=True)
            for a in res["avisos"]:
                st.markdown(f'<div class="alerta">⚠️ {a}</div>', unsafe_allow_html=True)
            if res.get("atendimento_mensal"):
                st.markdown('<div class="ficha-rotulo">Demanda atendida em cada mês (em valor, R$)</div>'
                            + html_grafico_mensal(res["atendimento_mensal"]), unsafe_allow_html=True)
            if res.get("consumo"):
                with st.container(key="linha_unidade"):
                    c_tit, c_unid = st.columns([1, 1], vertical_alignment="center")
                    c_tit.markdown('<div class="ficha-rotulo">Colhido, demanda atendida e excedente em cada mês</div>',
                                   unsafe_allow_html=True)
                    with c_unid:
                        unidade = st.segmented_control("Unidade", ["kg", "R$"], default="kg",
                                                       key=f"unid_{modelo['id']}", label_visibility="collapsed")
                st.markdown(html_grafico_producao(res["consumo"], precos_modelo(modelo), unidade or "kg"),
                            unsafe_allow_html=True)

        with hort:
            if res.get("consumo"):
                # mais atendidas primeiro, como na tabela
                ordem = sorted(res["resumo_hortalicas"], key=lambda r: -r["pct_demanda_atendida"])
                produtos = [r["produto"] for r in ordem]
                tipos = {"colhido": "Colhido", "consumido": "Demanda atendida", "excedente": "Excedente"}
                st.markdown('<div class="ficha-rotulo">Evolução mensal de uma hortaliça</div>', unsafe_allow_html=True)
                with st.container(key="linha_cmp_hort"):
                    c_h, c_t, c_u = st.columns([1.4, 1.6, 0.6], vertical_alignment="bottom")
                    produto = c_h.selectbox("Hortaliça", produtos, key=f"res_hort_produto_{modelo['id']}",
                                            label_visibility="collapsed")
                    with c_t:
                        tipo = st.segmented_control("Tipo", list(tipos), format_func=tipos.get, default="colhido",
                                                    key=f"res_hort_tipo_{modelo['id']}",
                                                    label_visibility="collapsed") or "colhido"
                    with c_u:
                        unidade_h = st.segmented_control("Unidade", ["kg", "R$"], default="kg",
                                                         key=f"res_hort_unid_{modelo['id']}",
                                                         label_visibility="collapsed") or "kg"
                serie = series_hortalica(modelo, produto, tipo, unidade_h)
                demanda_h = series_hortalica(modelo, produto, "demanda", unidade_h)
                st.markdown(html_linhas_modelos([{**modelo, "nome": f"{tipos[tipo]} de {produto}"}], unidade=unidade_h,
                                                series=[serie], cores=["#3d6b45"], demandas=[demanda_h])
                            + f'<div class="hc-leg">{tipos[tipo]} de {produto} em cada mês. Linha pontilhada = demanda '
                              f'de {produto} (o modelo não guarda estoque: o que passa da demanda num mês vira '
                              f'excedente).</div>', unsafe_allow_html=True)
            st.markdown('<div class="ficha-rotulo">Resumo anual por hortaliça</div>'
                        + html_tabela_hortalicas(res["resumo_hortalicas"], motivos_fora(modelo), precos_modelo(modelo)),
                        unsafe_allow_html=True)
            if res.get("consumo"):
                st.markdown('<div class="ficha-rotulo">Atendimento por hortaliça e mês</div>'
                            + html_calor_consumo(res["consumo"], precos_modelo(modelo)), unsafe_allow_html=True)

        with matriz:   # grade subárea × mês do ano inteiro
            st.markdown(html_mapa(res["mapa"]), unsafe_allow_html=True)

        with canteiro:   # estado do canteiro mês a mês + ações do mês
            chave = f"mes_sel_{modelo['id']}"
            if chave not in st.session_state:
                st.session_state[chave] = 1   # sempre abre em janeiro
            def ir_para(m):
                st.session_state[chave] = m

            with st.container(key="seletor_mes"):
                atual = st.session_state[chave]
                cols = st.columns([0.7] + [1] * 12 + [0.7], gap="small")
                cols[0].button("◀", key="navmes_ant", help="Mês anterior", use_container_width=True,
                               on_click=ir_para, args=(_passo(atual, -1),))
                cols[-1].button("▶", key="navmes_prox", help="Próximo mês", use_container_width=True,
                                on_click=ir_para, args=(_passo(atual, 1),))
                for j in range(1, 13):
                    cols[j].button(MESES[j - 1], key=f"{'mesativo' if j == atual else 'mesbt'}_{j}",
                                   use_container_width=True, on_click=ir_para, args=(j,))
            mes = st.session_state[chave]
            st.markdown(f'<div class="cal-titulo">{MESES_LONGOS[mes - 1].capitalize()}</div>'
                        + html_canteiro(res, ent, mes)
                        + f'<div class="ficha-rotulo">Ações de {MESES_LONGOS[mes - 1]}</div>'
                        + '<div class="aviso-cal">🌱 O modelo assume que plantios são feitos no <b>início</b> do mês e as '
                          '🧺 colheitas no <b>fim</b> do mês.</div>'
                        + html_acoes_mes(res, mes), unsafe_allow_html=True)

        with entr:
            cards = "".join([
                card("Canteiro", f'{br(ent["comprimento"], 1)} × {br(ent["largura"], 1)} m',
                     f'{ent["n_subareas"]} subáreas'),
                card("Pesos", f'α {br(ent["alpha"])} · β {br(ent["beta"])} · γ {br(ent["gamma"])}',
                     "variedade · regularidade · desperdício"),
                card("Solver", f'até {fmt_tempo(ent["tempo_limite"])}', f'gap {br(100 * ent["tolerancia"], 1)}%'),
            ])
            st.markdown(f'<div class="ficha-rotulo">Variáveis do modelo</div><div class="cards">{cards}</div>',
                        unsafe_allow_html=True)
            st.markdown('<div class="ficha-rotulo">Demanda mensal</div>', unsafe_allow_html=True)
            linhas = "".join(f'<tr><td>{p}</td><td class="n">{br(q, 2)} kg/mês</td></tr>'
                             for p, q in sorted(modelo["demanda"].items()))
            total = sum(modelo["demanda"].values())
            st.markdown(f'<table class="th"><tr><th>Hortaliça</th><th class="n">Demanda</th></tr>{linhas}'
                        f'<tr class="th-total"><td><b>Total</b></td><td class="n">{br(total, 2)} kg/mês</td></tr>'
                        '</table>', unsafe_allow_html=True)
            _, c_bt, _ = st.columns([1.3, 1, 1.3])
            with c_bt.container(key="botao_usar_demanda"):
                usar = st.button(":material/input: Usar esta demanda", use_container_width=True,
                                 help="Liga estas hortaliças na tela principal e preenche as quantidades")
            if usar:   # aplicada no começo da próxima execução, antes de os campos da tela principal existirem
                st.session_state["demanda_pendente"] = (modelo["nome"], dict(modelo["demanda"]))
                st.rerun()   # fecha a janela e atualiza a tela principal

    st.dialog(modelo["nome"], width="large")(conteudo)()


# =============================================================================================
# Comparação de modelos
# =============================================================================================

CORES_MODELOS = ["#3d6b45", "#c0692b", "#3b5f8a", "#a2760f"]


def series_mensais(modelo: dict, metrica: str, unidade: str) -> list:
    """12 valores mensais de um modelo: demanda atendida (% da demanda), excedente ou produção, em kg ou R$."""
    preco = precos_modelo(modelo)
    soma = {k: [0.0] * 12 for k in ("consumido", "demanda", "excedente", "colhido")}
    for c in modelo["resultado"]["consumo"]:
        fator = preco.get(c["produto"], 0) if unidade == "R$" else 1.0
        for k in soma:
            soma[k][c["mes"] - 1] += c[f"{k}_kg"] * fator
    if metrica == "consumo":
        return [100 * con / dem if dem else 0 for con, dem in zip(soma["consumido"], soma["demanda"])]
    if metrica == "aproveitamento":   # % do colhido que é consumido; sem colheita no mês = sem valor (None)
        return [100 * con / col if col > 1e-6 else None for con, col in zip(soma["consumido"], soma["colhido"])]
    return soma["excedente" if metrica == "excedente" else "colhido"]


def aproveitamento_anual(modelo: dict, unidade: str) -> float:
    """Demanda atendida ÷ colhido no ano inteiro (em kg ou R$)."""
    preco = precos_modelo(modelo)
    fator = (lambda p: preco.get(p, 0)) if unidade == "R$" else (lambda p: 1.0)
    col = sum(c["colhido_kg"] * fator(c["produto"]) for c in modelo["resultado"]["consumo"])
    con = sum(c["consumido_kg"] * fator(c["produto"]) for c in modelo["resultado"]["consumo"])
    return 100 * con / col if col else 0


def series_hortalica(modelo: dict, produto: str, tipo: str, unidade: str) -> list | None:
    """12 valores mensais de uma hortaliça num modelo (colhido, demanda atendida ou excedente); None se ela não estava lá."""
    linhas = [c for c in modelo["resultado"]["consumo"] if c["produto"] == produto]
    if not linhas:
        return None
    fator = precos_modelo(modelo).get(produto, 0) if unidade == "R$" else 1.0
    valores = [0.0] * 12
    for c in linhas:
        valores[c["mes"] - 1] = c[f"{tipo}_kg"] * fator
    return valores


def html_linhas_modelos(modelos: list, metrica: str = "consumo", unidade: str = "R$", series: list | None = None,
                        cores: list | None = None, demandas: list | None = None, rotulo_serie: str = "") -> str:
    """Uma linha por modelo, mês a mês: % da demanda atendida, excedente ou produção (kg ou R$).
    Com 'series', desenha os valores dados (sempre absolutos, em kg ou R$).
    A linha pontilhada de cada modelo é a média mensal; com 'demandas', passa a ser a demanda do modelo."""
    cores = cores or [CORES_MODELOS[i % len(CORES_MODELOS)] for i in range(len(modelos))]
    if series is None:
        series = [series_mensais(m, metrica, unidade) for m in modelos]
    else:
        metrica = "valores"
    if metrica in ("consumo", "aproveitamento"):
        topo, passo = 100, 25
        rotulo_eixo = lambda v: f"{v:g}%"
        if metrica == "consumo":
            fmt = lambda v: f"{br(v, 1)}% da demanda"
            unid_txt = f"% da demanda (em {unidade})"
        else:
            fmt = lambda v: f"{br(v, 1)}% aproveitado"
            unid_txt = f"% do colhido que atende a demanda (em {unidade})"
    else:
        topo = max(max((v for v in sr if v is not None), default=0) for sr in series + (demandas or [])) or 1
        passo = 10 ** len(str(int(topo))) / 20
        while topo / passo > 6:
            passo *= 2
        topo = passo * (int(topo / passo) + 1)
        casas = casas_eixo(passo)
        rotulo_eixo = (lambda v: f"R$ {br(v, casas)}") if unidade == "R$" else (lambda v: br(v, casas))
        fmt = (lambda v: f"R$ {br(v)}") if unidade == "R$" else (lambda v: f"{br(v, 1)} kg")
        unid_txt = f"{unidade} por mês"
    L, R, T, B, W, H = (70 if unidade == "R$" and metrica not in ("consumo", "aproveitamento") else 46), 14, 12, 30, 1000, 230
    x = lambda j: L + j * (W - L - R) / 11
    y = lambda v: T + (H - T - B) * (1 - min(max(v, 0), topo) / topo)
    partes = [f'<svg viewBox="0 0 {W} {H}" class="gl">']
    k = 0.0
    while k <= topo + 1e-9:
        partes.append(f'<line x1="{L}" x2="{W - R}" y1="{y(k):.1f}" y2="{y(k):.1f}" class="grade"/>'
                      f'<text x="{L - 8}" y="{y(k) + 4:.1f}" class="eixo" text-anchor="end">{rotulo_eixo(k)}</text>')
        k += passo
    for j in range(12):
        partes.append(f'<text x="{x(j):.1f}" y="{H - 8}" class="eixo" text-anchor="middle">{MESES[j]}</text>')
    legenda = []
    for i, (m, valores) in enumerate(zip(modelos, series)):   # pontilhadas primeiro, para ficarem atrás das linhas
        cor = cores[i]
        if demandas:          # demanda do modelo em cada mês (sem estoque: o que sobra num mês não vale no outro)
            pts = " ".join(f"{x(j):.1f},{y(v):.1f}" for j, v in enumerate(demandas[i]))
            partes.append(f'<polyline points="{pts}" fill="none" stroke="{cor}" stroke-opacity="0.45" stroke-width="2.5" '
                          f'stroke-dasharray="3 6" stroke-linecap="round">'
                          f'<title>{m["nome"]} · demanda: {fmt(demandas[i][0])} por mês</title></polyline>')
            continue
        media = aproveitamento_anual(m, unidade) if metrica == "aproveitamento" else sum(valores) / 12
        partes.append(f'<line x1="{L}" x2="{W - R}" y1="{y(media):.1f}" y2="{y(media):.1f}" stroke="{cor}" '
                      f'stroke-opacity="0.45" stroke-width="2.5" stroke-dasharray="3 6" stroke-linecap="round">'
                      f'<title>{m["nome"]} · média mensal: {fmt(media)}</title></line>')
    for i, (m, valores) in enumerate(zip(modelos, series)):
        cor = cores[i]
        trecho = []
        for j, v in enumerate(valores + [None]):      # quebra a linha nos meses sem valor
            if v is not None:
                trecho.append(f"{x(j):.1f},{y(v):.1f}")
                continue
            if trecho:
                partes.append(f'<polyline points="{" ".join(trecho)}" fill="none" stroke="{cor}" stroke-width="3" '
                              f'stroke-linejoin="round"/>')
            trecho = []
        for j, v in enumerate(valores):
            if v is None:
                continue
            partes.append(f'<circle cx="{x(j):.1f}" cy="{y(v):.1f}" r="4.5" fill="#fff" stroke="{cor}" stroke-width="2.5">'
                          f'<title>{m["nome"]} · {MESES[j]}: {fmt(v)}</title></circle>')
        if demandas:   # legenda separada: total do que está no gráfico (linha cheia) e demanda (pontilhada)
            dem_mes = demandas[i][0]
            legenda.append(f'<span><span class="ln" style="border-top:3px solid {cor}"></span>{m["nome"]}'
                           f'{" · " + rotulo_serie if rotulo_serie else ""}: {fmt(sum(valores))} no ano</span>'
                           f'<span><span class="ln" style="border-top:3px dotted {cor};opacity:.6"></span>'
                           f'{"Demanda" if len(modelos) == 1 else "demanda"}: {fmt(dem_mes)}/mês '
                           f'({fmt(12 * dem_mes)} no ano)</span>')
            continue
        elif metrica == "aproveitamento":
            total = f" · {br(aproveitamento_anual(m, unidade), 1)}% no ano"
        else:
            total = f" · média {fmt(sum(valores) / 12).replace(' da demanda', '')}/mês"
        if metrica not in ("consumo", "aproveitamento"):
            total += f" · {fmt(sum(valores))} no ano"
        legenda.append(f'<span><span class="ln" style="border-top:3px solid {cor}"></span>{m["nome"]}{total}</span>')
    partes.append("</svg>")
    return (f'<div class="gl-caixa"><div class="gl-leg">{"".join(legenda)}<span class="gl-unid">{unid_txt}</span>'
            f'</div>{"".join(partes)}</div>')


def html_tabela_comparacao(modelos: list) -> str:
    """Indicadores lado a lado; o melhor valor de cada linha fica destacado."""
    def pct_kg(m):
        dem = 12 * sum(m["demanda"].values())
        return 100 * m["resultado"]["metricas"].get("consumido_total_kg", 0) / dem if dem else 0

    # (rótulo, função que extrai o valor, formato, melhor = "max" | "min" | None)
    linhas = [
        ("Demanda atendida (em R$)", lambda m: m["resultado"]["metricas"]["pct_demanda"], lambda v: f"{br(v, 1)}%", "max"),
        ("Demanda atendida (em kg)", pct_kg, lambda v: f"{br(v, 1)}%", "max"),
        ("Atendimento no pior mês (em R$)", lambda m: m["resultado"]["metricas"]["pct_pior_mes"], lambda v: f"{br(v, 1)}%", "max"),
        ("Economia estimada", lambda m: m["resultado"]["metricas"]["valor_consumido_rs"], lambda v: f"R$ {br(v)}", "max"),
        ("Colhido no ano", lambda m: m["resultado"]["metricas"]["colhido_total_kg"], lambda v: f"{br(v, 1)} kg", None),
        ("Demanda atendida no ano", lambda m: m["resultado"]["metricas"].get("consumido_total_kg", 0),
         lambda v: f"{br(v, 1)} kg", "max"),
        ("Excedente", lambda m: m["resultado"]["metricas"]["excedente_total_kg"], lambda v: f"{br(v, 1)} kg", "min"),
        ("Valor do excedente", lambda m: m["resultado"]["metricas"].get("valor_excedente_rs", 0),
         lambda v: f"R$ {br(v)}", "min"),
        ("Aproveitamento", lambda m: m["resultado"]["metricas"]["pct_aproveitamento"], lambda v: f"{br(v, 1)}%", "max"),
        ("Ocupação do canteiro", lambda m: m["resultado"]["metricas"]["pct_area_ocupada"], lambda v: f"{br(v, 1)}%", None),
        ("Hortaliças colhidas por mês", lambda m: m["resultado"]["metricas"]["hortalicas_por_mes"],
         lambda v: br(v, 1), "max"),
        ("Famílias colhidas por mês", lambda m: m["resultado"]["metricas"]["familias_por_mes"], lambda v: br(v, 1), "max"),
        ("Plantios", lambda m: m["resultado"]["metricas"]["n_plantios"], lambda v: str(int(v)), None),
        ("Hortaliças fora do plano", lambda m: len(m["resultado"].get("nao_plantadas", [])), lambda v: str(int(v)), "min"),
        ("Tempo de solução", lambda m: m["resultado"]["metricas"].get("tempo_s", 0), fmt_tempo, None),
    ]
    cab = "<tr><th>Indicador</th>" + "".join(
        f'<th class="n"><span class="cmp-cor" style="background:{CORES_MODELOS[i % 4]}"></span>{m["nome"]}</th>'
        for i, m in enumerate(modelos)) + "</tr>"
    corpo = []
    for rotulo, valor, fmt, melhor in linhas:
        vals = [valor(m) for m in modelos]
        alvo = (max(vals) if melhor == "max" else min(vals)) if melhor else None
        destaque = alvo is not None and len(set(round(v, 6) for v in vals)) > 1
        celulas = "".join(f'<td class="n{" cmp-melhor" if destaque and abs(v - alvo) < 1e-9 else ""}">{fmt(v)}</td>'
                          for v in vals)
        corpo.append(f"<tr><td>{rotulo}</td>{celulas}</tr>")
    status = "".join(f'<td class="n">{"ótimo" if m["resultado"]["status"] == "otimo" else "tempo limite"}</td>'
                     for m in modelos)
    corpo.append(f"<tr><td>Status do solver</td>{status}</tr>")
    return f'<table class="th">{cab}{"".join(corpo)}</table>'


def html_entradas_comparacao(modelos: list) -> str:
    linhas = [
        ("Canteiro", lambda m, e: f'{br(e["comprimento"], 1)} × {br(e["largura"], 1)} m'),
        ("Subáreas", lambda m, e: f'{e["n_subareas"]} de {br(e["comprimento"] * e["largura"] / e["n_subareas"])} m²'),
        ("α · variedade", lambda m, e: br(e["alpha"])),
        ("β · regularidade", lambda m, e: br(e["beta"])),
        ("γ · desperdício", lambda m, e: br(e["gamma"])),
        ("Tempo limite", lambda m, e: fmt_tempo(e["tempo_limite"])),
        ("Hortaliças escolhidas", lambda m, e: str(len(m["demanda"]))),
        ("Demanda total", lambda m, e: f'{br(sum(m["demanda"].values()), 1)} kg/mês'),
    ]
    cab = "<tr><th>Entrada</th>" + "".join(f'<th class="n">{m["nome"]}</th>' for m in modelos) + "</tr>"
    corpo = []
    for rotulo, f in linhas:
        vals = [f(m, m["entradas"]) for m in modelos]
        difere = len(set(vals)) > 1
        corpo.append(f'<tr class="{"cmp-difere" if difere else ""}"><td>{rotulo}</td>'
                     + "".join(f'<td class="n">{v}</td>' for v in vals) + "</tr>")
    return (f'<table class="th">{cab}{"".join(corpo)}</table>'
            '<div class="hc-leg">Linhas destacadas = entradas que mudam entre os cronogramas.</div>')


def html_demanda_comparacao(modelos: list) -> str:
    """Demanda (kg/mês) de cada hortaliça em cada modelo; linhas destacadas = demanda diferente entre os modelos."""
    produtos = sorted(set().union(*(m["demanda"] for m in modelos)))
    cab = "<tr><th>Hortaliça</th>" + "".join(f'<th class="n">{m["nome"]}</th>' for m in modelos) + "</tr>"
    corpo = []
    for p in produtos:
        vals = [m["demanda"].get(p) for m in modelos]
        difere = len({round(v, 4) if v is not None else None for v in vals}) > 1
        celulas = "".join(f'<td class="n">{br(v, 2)} kg/mês</td>' if v is not None else '<td class="n cmp-na">fora do cronograma</td>'
                          for v in vals)
        corpo.append(f'<tr class="{"cmp-difere" if difere else ""}"><td>{p}</td>{celulas}</tr>')
    somas = [sum(m["demanda"].values()) for m in modelos]
    totais = "".join(f'<td class="n">{br(v, 2)} kg/mês</td>' for v in somas)
    difere = " cmp-difere" if len({round(v, 4) for v in somas}) > 1 else ""
    corpo.append(f'<tr class="th-total{difere}"><td><b>Total</b></td>{totais}</tr>')
    return (f'<table class="th">{cab}{"".join(corpo)}</table>'
            '<div class="hc-leg">Linhas destacadas = hortaliças com demanda diferente entre os cronogramas '
            '(ou que ficaram fora de algum deles).</div>')


def html_hortalicas_comparacao(modelos: list) -> str:
    """% da demanda de cada hortaliça em cada modelo (– = não estava no modelo)."""
    por_modelo = [{r["produto"]: r["pct_demanda_atendida"] for r in m["resultado"]["resumo_hortalicas"]}
                  for m in modelos]
    produtos = sorted(set().union(*por_modelo), key=lambda p: -max(d.get(p, -1) for d in por_modelo))
    cab = "<tr><th>Hortaliça</th>" + "".join(f'<th>{m["nome"]}</th>' for m in modelos) + "</tr>"
    corpo = []
    for p in produtos:
        celulas = []
        for d in por_modelo:
            if p not in d:
                celulas.append('<td class="cmp-na">fora do cronograma</td>')
                continue
            v = float(d[p])
            celulas.append(f'<td><div class="th-pct"><div class="th-trilho"><div style="width:{min(v, 100)}%;'
                           f'background:{cor_pct(v)}"></div></div><span>{br(v, 0)}%</span></div></td>')
        corpo.append(f"<tr><td><b>{p}</b></td>{''.join(celulas)}</tr>")
    return f'<table class="th">{cab}{"".join(corpo)}</table>'


def abrir_comparacao(modelos: list) -> None:
    def conteudo():
        rotulos = {m["id"]: f'{m["nome"]} · {dt.datetime.fromisoformat(m["criado_em"]).strftime("%d/%m %H:%M")}'
                   for m in modelos}
        ids = st.multiselect("Cronogramas para comparar (de 2 a 4)", list(rotulos), default=[m["id"] for m in modelos[:2]],
                             format_func=rotulos.get, max_selections=4, key="comparar_ids")
        escolhidos = [m for m in modelos if m["id"] in ids]
        if len(escolhidos) < 2:
            st.info("Escolha pelo menos dois cronogramas.")
            return
        ind, mensal, hort, entr = st.tabs(["Indicadores", "Análise gráfica", "Hortaliças", "Entradas"])
        with ind:
            st.markdown('<div class="ficha-rotulo">Indicadores</div>' + html_tabela_comparacao(escolhidos)
                        + GLOSSARIO
                        + '<div class="hc-leg">Em verde, o melhor valor de cada indicador.</div>',
                        unsafe_allow_html=True)
        with mensal:
            nomes = {"consumo": "Demanda atendida", "excedente": "Excedente", "producao": "Produção total",
                     "aproveitamento": "Aproveitamento"}
            with st.container(key="linha_cmp"):
                c_tit, c_met, c_uni = st.columns([1, 2.1, 0.5], vertical_alignment="center")
                with c_met:
                    metrica = st.segmented_control("Medida", list(nomes), format_func=nomes.get, default="consumo",
                                                   key="cmp_metrica", label_visibility="collapsed") or "consumo"
                with c_uni:
                    unidade = st.segmented_control("Unidade", ["kg", "R$"], default="R$", key="cmp_unidade",
                                                   label_visibility="collapsed") or "R$"
                titulos = {"consumo": "Demanda atendida em cada mês", "excedente": "Excedente em cada mês",
                           "producao": "Produção total em cada mês", "aproveitamento": "Aproveitamento em cada mês"}
                c_tit.markdown(f'<div class="ficha-rotulo">{titulos[metrica]}</div>', unsafe_allow_html=True)
            if metrica == "consumo":
                nota = ("Demanda atendida em % da demanda do mês: em kg conta só a quantidade; em R$ cada "
                        "hortaliça pesa pelo seu preço (é o que o modelo otimiza). Linhas pontilhadas = média mensal "
                        "de cada cronograma.")
            elif metrica == "aproveitamento":
                nota = ("Aproveitamento = demanda atendida ÷ colhido no mês. Meses sem colheita ficam sem ponto. "
                        "Linhas pontilhadas = aproveitamento do ano inteiro de cada cronograma.")
            else:
                nota = ("Passe o mouse sobre os pontos para ver os valores; o total do ano está na legenda. "
                        "Linhas pontilhadas = média mensal de cada cronograma.")
            st.markdown(html_linhas_modelos(escolhidos, metrica, unidade) + f'<div class="hc-leg">{nota}</div>',
                        unsafe_allow_html=True)
        with hort:
            produtos = sorted(set().union(*({c["produto"] for c in m["resultado"]["consumo"]} for m in escolhidos)))
            tipos = {"colhido": "Colhido", "consumido": "Demanda atendida", "excedente": "Excedente"}
            st.markdown('<div class="ficha-rotulo">Evolução mensal de uma hortaliça</div>', unsafe_allow_html=True)
            with st.container(key="linha_cmp_hort"):
                c_h, c_t, c_u = st.columns([1.4, 1.6, 0.6], vertical_alignment="bottom")
                produto = c_h.selectbox("Hortaliça", produtos, key="cmp_hort_produto", label_visibility="collapsed")
                with c_t:
                    tipo = st.segmented_control("Tipo", list(tipos), format_func=tipos.get, default="colhido",
                                                key="cmp_hort_tipo", label_visibility="collapsed") or "colhido"
                with c_u:
                    unidade_h = st.segmented_control("Unidade", ["kg", "R$"], default="kg", key="cmp_hort_unid",
                                                     label_visibility="collapsed") or "kg"
            com_dado = [(m, series_hortalica(m, produto, tipo, unidade_h)) for m in escolhidos]
            presentes = [(m, sr) for m, sr in com_dado if sr is not None]
            ausentes = [m["nome"] for m, sr in com_dado if sr is None]
            if presentes:
                nota = (f"{tipos[tipo]} de {produto} em cada mês. Linhas pontilhadas = demanda de {produto} em cada "
                        f"cronograma (o modelo não guarda estoque: o que passa da demanda num mês vira excedente).")
                if ausentes:
                    nota += f" {produto} está fora do cronograma em: {', '.join(ausentes)}."
                cores = [CORES_MODELOS[i % len(CORES_MODELOS)] for i, (_, sr) in enumerate(com_dado) if sr is not None]
                st.markdown(html_linhas_modelos([m for m, _ in presentes], unidade=unidade_h,
                                                series=[sr for _, sr in presentes], cores=cores,
                                                rotulo_serie=tipos[tipo].lower(),
                                                demandas=[series_hortalica(m, produto, "demanda", unidade_h)
                                                          for m, _ in presentes])
                            + f'<div class="hc-leg">{nota}</div>', unsafe_allow_html=True)
            st.markdown('<div class="ficha-rotulo">% da demanda por hortaliça</div>'
                        + html_hortalicas_comparacao(escolhidos), unsafe_allow_html=True)
        with entr:
            st.markdown('<div class="ficha-rotulo">Entradas de cada cronograma</div>'
                        + html_entradas_comparacao(escolhidos)
                        + '<div class="ficha-rotulo">Demanda de cada cronograma</div>'
                        + html_demanda_comparacao(escolhidos), unsafe_allow_html=True)
    st.dialog("Comparar cronogramas", width="large")(conteudo)()


def main() -> None:
    st.set_page_config(page_title="ÓtimaHorta", page_icon="🥬", layout="wide", initial_sidebar_state="expanded")
    st.markdown(CSS, unsafe_allow_html=True)
    st.markdown('<div class="marca"><span class="otima">ÓTIMA</span><span class="horta">HORTA</span></div>'
                '<div class="subtitulo">Planejamento de horta doméstica com rotação de cultura</div>',
                unsafe_allow_html=True)

    if not PLANILHA_BACKUP.exists():
        st.error(f"Planilha de backup não encontrada: {PLANILHA_BACKUP.name}. Coloque-a na mesma pasta do app.py.")
        st.stop()
    garantir_planilha_em_uso()
    planilha = carregar_planilha(PLANILHA)
    if "demanda_pendente" in st.session_state:
        nome_modelo, demanda_copiada = st.session_state.pop("demanda_pendente")
        ignoradas = usar_demanda(demanda_copiada)
        st.session_state["aviso"] = f"Demanda do {nome_modelo} copiada para a tela principal." + (
            f" Não estão mais na planilha: {', '.join(ignoradas)}." if ignoradas else "")
    if "aviso" in st.session_state:
        st.toast(st.session_state.pop("aviso"), icon="✅")
    produtos = sorted(dict.fromkeys(produto_de(n) for n in planilha["nome"]))

    entradas = barra_variaveis()
    escolhidas = grade_hortalicas(produtos)
    demanda = painel_demanda(escolhidas)
    demanda = {p: q for p, q in demanda.items() if q > 0}

    if st.session_state.pop("limpar_nome", False):
        st.session_state["nome_modelo"] = ""
    with st.container(key="linha_gerar"):
        _, c_nome, c_bt, _ = st.columns([0.7, 1.6, 1, 0.7], vertical_alignment="bottom")
        nome = c_nome.text_input("Nome do cronograma", key="nome_modelo", max_chars=60,
                                 placeholder=f"{nome_padrao()} (deixe vazio para usar este)")
        with c_bt.container(key="botao_gerar"):
            clicou = st.button("GERAR CRONOGRAMA", use_container_width=True, disabled=not demanda)
    abrir = None
    if clicou:
        with st.spinner(f"Otimizando (até {fmt_tempo(entradas['tempo_limite'])})..."):
            catalogo = catalogo_da_planilha(planilha)
            resultado = gerar_cronograma(catalogo, demanda=demanda, **entradas)
        if resultado["status"] in ("erro_entrada", "sem_solucao"):
            st.error(resultado["mensagem"])
        else:
            abrir = salvar_modelo(resultado, entradas, demanda, nome, catalogo)   # abre o modelo recém-gerado
            st.session_state["limpar_nome"] = True

    modelos = listar_modelos()
    acao, escolhido = lista_modelos(modelos)
    _, c_cmp, _ = st.columns([1.5, 1, 1.5])
    with c_cmp.container(key="botao_comparar"):
        comparar = st.button("COMPARAR CRONOGRAMAS", use_container_width=True,
                             disabled=len(modelos) < 2,
                             help=None if len(modelos) >= 2 else "Gere pelo menos dois cronogramas para comparar")
    if acao == "excluir":
        confirmar_exclusao(escolhido)
    elif acao == "ver":
        abrir_modelo(escolhido)
    elif comparar:
        abrir_comparacao(modelos)
    elif abrir:
        abrir_modelo(next(m for m in modelos if m["id"] == abrir))

if __name__ == "__main__":
    main()

from __future__ import annotations
import os
import re
import unicodedata
import zipfile
import shutil
from datetime import datetime, date
from typing import Dict, List, Tuple, Optional, Any
from dotenv import load_dotenv

import requests
import pandas as pd

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
from reportlab.lib.pagesizes import A4, A3, A2, A1, A0, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm, mm
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.platypus import (
    HRFlowable, PageBreak, Paragraph, SimpleDocTemplate,
    Spacer, Table, TableStyle, Image, KeepTogether,
)
from reportlab.graphics.shapes import Drawing
from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.lib.colors import white


from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

META_ANUAL = 540
META_MENSAL_ESPERADA = META_ANUAL / 12


MESES_PT = {
    1: "Janeiro", 2: "Fevereiro", 3: "Marco", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro",
}
MESES_UP  = {k: v.upper() for k, v in MESES_PT.items()}
MESES_ABV = {1: "Jan", 2: "Fev", 3: "Mar", 4: "Abr", 5: "Mai", 6: "Jun",
             7: "Jul", 8: "Ago", 9: "Set", 10: "Out", 11: "Nov", 12: "Dez"}

LISTA_URGS: List[str] = [
    "01ª URG - Belo Horizonte",
    "02ª URG - Guanhães",
    "03ª URG - Pará de Minas",
    "04ª URG - Barbacena",
    "05ª URG - Ubá",
    "06ª URG - Montes Claros",
    "07ª URG - Araxá",
    "08ª URG - Diamantina",
    "09ª URG - Curvelo",
    "10ª URG - Varginha",
    "11ª URG - Uberlândia",
    "12ª URG - Itabira",
    "13ª URG - Brasília de Minas",
    "14ª URG - Patos de Minas",
    "15ª URG - Poços de Caldas",
    "16ª URG - Oliveira",
    "17ª URG - Ponte Nova",
    "18ª URG - Monte Carmelo",
    "19ª URG - Itajubá",
    "20ª URG - Formiga",
    "21ª URG - Jequitinhonha",
    "22ª URG - Araçuaí",
    "23ª URG - Gov. Valadares",
    "24ª URG - Passos",
    "25ª URG - Uberaba",
    "26ª URG - Paracatu",
    "27ª URG - Pedra Azul",
    "28ª URG - Teófilo Otoni",
    "29ª URG - Manhumirim",
    "30ª URG - Juiz de Fora",
    "31ª URG - Ituiutaba",
    "32ª URG - Janaúba",
    "33ª URG - Pirapora",
    "34ª URG - Salinas",
    "35ª URG - Abaeté",
    "36ª URG - Arinos",
    "37ª URG - Januária",
    "38ª URG - Capelinha",
    "39ª URG - João Pinheiro",
    "40ª URG - Cel. Fabriciano",
    "SEDE - BH",
]

C_VERM  = colors.HexColor("#CC0000")
C_VERDE = colors.HexColor("#1A7A1A")
C_CAB   = colors.HexColor("#D9D9D9")
C_TOT   = colors.HexColor("#BFBFBF")
C_ALT   = colors.HexColor("#F5F5F5")
C_BRNC  = colors.white
C_PRT   = colors.black

load_dotenv()


ARCGIS_USER = os.getenv("ARCGIS_USER")
ARCGIS_PASS = os.getenv("ARCGIS_PASS")


TOKEN_URL = (
    "https://observatorio.infraestrutura.mg.gov.br"
    "/portal/sharing/rest/generateToken"
)
DATA_URL = (
    "https://observatorio.infraestrutura.mg.gov.br"
    "/server/rest/services/Hosted"
    "/service_04d5deeeb44e4382a50837b642782982/FeatureServer/0/query"
)

dataAtual = datetime.now().strftime("%d/%m/%Y")
textoDataAtual = f"Relatório gerado em {dataAtual}"



def _df_vazio() -> pd.DataFrame:
    """Retorna um DataFrame vazio com todas as colunas esperadas pelo sistema."""
    return pd.DataFrame(columns=[
        "data_acao", "data_cadastro", "usuario_responsavel", "usuario",
        "tipo_acao", "tipo_label", "reg_label", "regional", "municipio",
        "n_pessoas_orientadas_educadas", "qtd_material_distribuido",
        "ano", "mes", "dias_atraso", "atrasado",
    ])


def _obter_token() -> str:
    """Obtém token de autenticação ArcGIS."""
    response = requests.post(TOKEN_URL, data={
        "username": ARCGIS_USER,
        "password": ARCGIS_PASS,
        "client":   "referer",
        "referer":  "https://observatorio.infraestrutura.mg.gov.br",
        "f":        "json"
    }, timeout=30)
    data = response.json()
    if "token" not in data:
        raise RuntimeError(f"Falha na autenticacao: {data}")
    return data["token"]


def carregar_dados() -> pd.DataFrame:
    """Carrega dados do ArcGIS. Em caso de falha de conexão ou dados ausentes,
    retorna um DataFrame vazio para que os relatórios sejam gerados sem dados."""
    import logging
    try:
        token = _obter_token()
    except Exception as e:
        logging.warning(f"[carregar_dados] Falha ao obter token ArcGIS: {e}. Retornando dados vazios.")
        return _df_vazio()

    try:
        response = requests.get(DATA_URL, params={
            "where":          "1=1",
            "outFields":      "*",
            "f":              "json",
            "token":          token,
            "returnGeometry": "false"
        }, timeout=60)
        payload = response.json()
    except Exception as e:
        logging.warning(f"[carregar_dados] Falha ao buscar dados ArcGIS: {e}. Retornando dados vazios.")
        return _df_vazio()

    if "features" not in payload or not payload["features"]:
        logging.warning("[carregar_dados] Nenhuma feature retornada pela API. Retornando dados vazios.")
        return _df_vazio()

    df = pd.DataFrame([f["attributes"] for f in payload["features"]])
    return _normalizar_dataframe(df)


def _normalizar_dataframe(df: pd.DataFrame) -> pd.DataFrame:

    df["data_acao"] = pd.to_datetime(df["data_acao"], unit="ms", errors="coerce")
    df = df[df["data_acao"].notna()].copy()

    if "data_cadastro" in df.columns:
        df["data_cadastro"] = pd.to_datetime(df["data_cadastro"], unit="ms", errors="coerce")
    else:
        df["data_cadastro"] = pd.NaT

    df["usuario"] = df.get("usuario_responsavel", None)

    df = df[df["tipo_acao"].notna() & (df["tipo_acao"].astype(str).str.strip() != "")].copy()

    for col in ["n_pessoas_orientadas_educadas", "qtd_material_distribuido"]:
        df[col] = pd.to_numeric(df.get(col, 0), errors="coerce").fillna(0).astype(int)

    COLUNAS_VEICULOS = [
        "numero_veiculos_passeio_blitz",
        "n_veiculos_passageiros_blitz",
        "n_veiculos_carga_blitz",
        "numero_veiculos_moto_blitz",
    ]
    
    for coluna in COLUNAS_VEICULOS:
        df[coluna] = pd.to_numeric(
            df.get(coluna, 0),
            errors="coerce"
        ).fillna(0).astype(int)
    
    df["veiculos"] = df[COLUNAS_VEICULOS].sum(axis=1)

    

    df["tipo_label"] = df["tipo_acao"].apply(_padronizar_tipo_acao)
    df["reg_label"]  = df.apply(_extrair_regional, axis=1)
    df["ano"]        = df["data_acao"].dt.year
    df["mes"]        = df["data_acao"].dt.month

    df["dias_atraso"] = (df["data_cadastro"] - df["data_acao"]).dt.days
    df["atrasado"]    = df["dias_atraso"] > 0
    df["dias_atraso"] = df["dias_atraso"].fillna(0).astype(int)
    df["atrasado"]    = df["atrasado"].fillna(False)

    return df.reset_index(drop=True)


def _padronizar_tipo_acao(valor: str) -> str:
    mapa = {
        "blitz":             "Comando educativo (blitz)",
        "comando_educativo": "Comando educativo (blitz)",
        "curso":             "Curso",
        "palestra":          "Palestra",
        "carreata":          "Carreata",
        "panfletagem":       "Panfletagem",
        "evento":            "Evento Educativo",
        "teatro":            "Teatro Educativo",
        "seminario":         "Seminário",
        "workshop":          "Workshop",
        "exposicao":         "Exposição imersiva (simulação)",
        "intervencao_mobilizacao": "Intervenção/Mobilização",
        "stand_educativo_feira": "Stand Educativo/Feira",
        "divulgacao": "Divulgação <br/>(internet; mídias; redes sociais; faixas)",
        "reuniao": "Reunião",
        "transitolandia": "Transitolândia",
        "capacitacao_professores": "Capacitação de Professores",
        "aperfeicoamento_servidor": "Aperfeiçoamento/treinamento",
        "estagio": "Estágio não-remunerado",


     
    }
    valor_normalizado = str(valor).lower().strip()
    for chave, label in mapa.items():
        if chave in valor_normalizado:
            return label
    return str(valor).strip().title()


def _extrair_regional(row: pd.Series) -> str:
    regional = str(row.get("regional", "")).strip()
    if regional and regional.lower() not in ("nan", "none", ""):
        partes = regional.split(" - ")
        if len(partes) == 2:
            return f"{partes[0].replace(' URG', '').strip()} - {partes[1].strip()}"
        return regional
    municipio = str(row.get("municipio", "")).strip()
    if municipio and municipio.lower() not in ("nan", "none", ""):
        return municipio
    return "Sede"



def _normalizar_texto_urg(valor: Any) -> str:
    """Normaliza nome da URG/regional para comparação consistente."""
    if valor is None or pd.isna(valor):
        return ""
    texto = str(valor).strip()
    if not texto or texto.lower() in ("nan", "none"):
        return ""
    partes = re.split(r"\s*-\s*", texto, maxsplit=1)
    if len(partes) == 2:
        prefixo = re.sub(r"\s+urg\b", "", partes[0], flags=re.IGNORECASE).strip()
        return f"{prefixo} - {partes[1].strip()}".lower()
    return texto.lower()


def _slug_urg(urg: Optional[str]) -> str:
    """Gera sufixo seguro para nome de arquivo quando há filtro de URG."""
    if not urg or not str(urg).strip():
        return ""
    normalizado = unicodedata.normalize("NFKD", str(urg).strip())
    sem_acentos = normalizado.encode("ascii", "ignore").decode("ascii")
    slug = re.sub(r"[^A-Za-z0-9]+", "_", sem_acentos).strip("_")
    return f"_{slug}" if slug else ""


def _sufixo_titulo_urg(urg: Optional[str], html: bool = False) -> str:
    """Retorna sufixo de título indicando a URG filtrada, ou string vazia se geral."""
    if not urg or not str(urg).strip():
        return ""
    urg_limpa = str(urg).strip()
    if html:
        return f' — <font color="#CC0000">{urg_limpa}</font>'
    return f" — {urg_limpa}"


def filtrar_por_urg(df: pd.DataFrame, urg: Optional[str] = None) -> pd.DataFrame:
    """Filtra o DataFrame por URG/Regional, quando informada (não obrigatório)."""
    if not urg or not str(urg).strip() or df.empty:
        return df.copy()
    alvo = _normalizar_texto_urg(urg)
    if not alvo:
        return df.copy()

    col_regional = (
        df["regional"].apply(_normalizar_texto_urg)
        if "regional" in df.columns
        else pd.Series("", index=df.index)
    )
    col_reg_label = (
        df["reg_label"].apply(_normalizar_texto_urg)
        if "reg_label" in df.columns
        else pd.Series("", index=df.index)
    )
    mascara = (col_regional == alvo) | (col_reg_label == alvo)
    return df[mascara].reset_index(drop=True)


def filtrar_por_periodo(df: pd.DataFrame, ano: Optional[int] = None,
                        mes: Optional[int] = None,
                        urg: Optional[str] = None) -> pd.DataFrame:
    """Filtra o DataFrame por ano, mês e/ou URG."""
    df_f = df.copy()
    if ano is not None:
        df_f = df_f[df_f["ano"] == int(ano)]
    if mes is not None:
        df_f = df_f[df_f["mes"] == int(mes)]
    if urg is not None and str(urg).strip():
        df_f = filtrar_por_urg(df_f, urg)
    return df_f.reset_index(drop=True)


class DadosAgregados:
   

    def __init__(self, df: pd.DataFrame, urg: Optional[str] = None):
        self.urg            = urg.strip() if urg and str(urg).strip() else None
        self.df_original    = filtrar_por_urg(df, self.urg) if self.urg else df
        self._cache_mensal  = {}
        self._cache_anual   = {}
        self._cache_acumulado = {}

    def get_mensal(self, ano: int, mes: int) -> pd.DataFrame:
        key = (ano, mes)
        if key not in self._cache_mensal:
            self._cache_mensal[key] = filtrar_por_periodo(self.df_original, ano, mes)
        return self._cache_mensal[key]

    def get_anual(self, ano: int) -> pd.DataFrame:
        if ano not in self._cache_anual:
            self._cache_anual[ano] = filtrar_por_periodo(self.df_original, ano)
        return self._cache_anual[ano]

    def get_acumulado(self, ano: int, mes: int) -> pd.DataFrame:
        key = (ano, mes)
        if key not in self._cache_acumulado:
            df_ano = self.get_anual(ano)
            df_ac  = df_ano[df_ano["mes"] <= mes] if not df_ano.empty else df_ano
            self._cache_acumulado[key] = df_ac.reset_index(drop=True)
        return self._cache_acumulado[key]


MARGEM_HORIZONTAL_PDF = 0.8 * cm
FRAME_PADDING_HORIZONTAL = 12  # Padding padrão (6pt esq + 6pt dir) do Frame no SimpleDocTemplate
TAMANHOS_PAGINA_PAISAGEM = [
    landscape(A4),
    landscape(A3),
    landscape(A2),
    landscape(A1),
    landscape(A0),
]


def _texto_plano(texto: Any) -> str:
    """Remove tags HTML simples (ex.: <br/>) para exibição em gráficos e Excel."""
    if texto is None:
        return ""
    limpo = re.sub(r"<br\s*/?>", " ", str(texto), flags=re.IGNORECASE)
    limpo = re.sub(r"<[^>]+>", "", limpo)
    return re.sub(r"\s+", " ", limpo).strip()


def _largura_util_pagina(pagesize: Tuple[float, float]) -> float:
    """Retorna a largura útil real dentro do Frame do SimpleDocTemplate."""
    return pagesize[0] - 2 * MARGEM_HORIZONTAL_PDF - FRAME_PADDING_HORIZONTAL


def _escolher_pagesize_para_largura(largura_necessaria: float) -> Tuple[float, float]:
    """Escolhe o menor tamanho de folha paisagem capaz de acomodar a tabela sem cortes."""
    for tamanho in TAMANHOS_PAGINA_PAISAGEM:
        if _largura_util_pagina(tamanho) >= largura_necessaria:
            return tamanho
    altura_base = landscape(A0)[1]
    largura_custom = largura_necessaria + 2 * MARGEM_HORIZONTAL_PDF + FRAME_PADDING_HORIZONTAL + 1.0 * cm
    return (largura_custom, altura_base)


def _paragrafo(texto: str, tamanho: float = 8, alinhamento: str = "CENTER",
               negrito: bool = False, cor=colors.black) -> Paragraph:
    texto_fmt = "" if (texto is None or str(texto).lower() in ("nan", "none") or texto == 0) else str(texto)
    # splitLongWords=0 sem wordWrap="CJK" garante que palavras em português nunca sejam partidas no meio.
    estilo = ParagraphStyle(
        "custom",
        fontName="Helvetica-Bold" if negrito else "Helvetica",
        fontSize=tamanho,
        alignment=TA_CENTER if alinhamento == "CENTER" else TA_LEFT,
        leading=tamanho * 1.15,
        splitLongWords=0,
        textColor=cor,
    )
    return Paragraph(texto_fmt, estilo)


def _valor_formatado(valor: Any) -> str:
    if valor and int(valor) != 0:
        return str(int(valor))
    return ""


def _valor_negrito(valor: Any, tamanho: float = 7.5) -> Paragraph:
    return _paragrafo(f"<b>{_valor_formatado(valor)}</b>", tamanho=tamanho)


def cabecalho_der_mg(linha3: str, largura_util: Optional[float] = None) -> Table:
    estilo = ParagraphStyle(
        "header",
        fontName="Helvetica-Bold",
        fontSize=10,
        alignment=TA_CENTER,
        leading=14,
        splitLongWords=0,
    )

    texto = Paragraph(
        f"""
        <b>
        DER-MG<br/>
        GERÊNCIA DE EDUCAÇÃO PARA O TRÂNSITO - DO/GET<br/>
        {linha3}
        </b>
        """,
        estilo,
    )

    logo = Image("logomarca-der-edificacoes-cor-reduzida.png")
    logo.drawWidth = 2.7 * cm
    logo.drawHeight = 2.2 * cm

    largura_max = largura_util if largura_util is not None else _largura_util_pagina(landscape(A4))
    largura_logo = 3.2 * cm
    largura_linha3 = stringWidth(_texto_plano(linha3), "Helvetica-Bold", 10) + 1.2 * cm
    largura_texto = min(
        max(18.0 * cm, largura_linha3),
        max(14.0 * cm, largura_max - 2 * largura_logo),
    )

    tabela = Table(
        [[logo, texto, ""]],
        colWidths=[largura_logo, largura_texto, largura_logo],
    )

    tabela.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (0, 0), "CENTER"),
        ("ALIGN", (1, 0), (1, 0), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))

    return tabela


def frase_educativa(ano: int) -> Paragraph:
    return Paragraph(
        f'No ano de {ano}, a Gerencia de Controle de Infracoes (GCI) esta enviando as autuacoes e '
        f'penalidades cometidas pelos usuarios do transito em todo o Estado de Minas Gerais com a '
        f'seguinte frase educativa: <i>"Desacelere. Seu bem maior e a vida".</i>',
        ParagraphStyle("frase", fontName="Helvetica", fontSize=7,
                       alignment=TA_JUSTIFY, leading=10),
    )


def rodape_pdf() -> list:
    return [
        Spacer(1, 5 * mm),
        HRFlowable(width="100%", thickness=0.5, color=colors.grey),
        Paragraph(
            f"Última atualização: {date.today().strftime('%d/%m/%Y')}",
            ParagraphStyle("rodape", fontName="Helvetica-Oblique",
                           fontSize=7, alignment=TA_CENTER),
        ),
    ]


def criar_documento_pdf(caminho: str, pagesize: Optional[Tuple[float, float]] = None):
    return SimpleDocTemplate(
        caminho,
        pagesize     = pagesize or landscape(A2),
        leftMargin   = MARGEM_HORIZONTAL_PDF,
        rightMargin  = MARGEM_HORIZONTAL_PDF,
        topMargin    = 1.2 * cm,
        bottomMargin = 1.5 * cm,
    )


def _subcolunas_para_tipo(tipo: str) -> List[Tuple[str, str]]:
    if tipo == "Comando educativo (blitz)":
        return [
            ("Ações", "acoes"),
            ("Pessoas", "pessoas"),
            ("Veículos", "veiculos"),
            ("Mat. distribuído", "divulg"),
        ]
    return [
        ("Ações", "acoes"),
        ("Pessoas", "pessoas"),
        ("Mat. distribuído", "divulg"),
    ]


def _calcular_larguras_minimas_tabela(
    df_base: pd.DataFrame,
    ano: int,
    agrupar_por: str = "reg_label",
    fs_grupo: float = 7.0,
    fs_sub: float = 6.5,
    fs_corpo: float = 7.5,
    pad_h: float = 2.0,
    folga: float = 3.0,
) -> Tuple[List[str], List[str], List[float]]:
    """Calcula a largura mínima exata de cada coluna para evitar quebras nos cabeçalhos e cortes horizontais."""
    tipos = sorted(df_base["tipo_label"].dropna().unique()) if not df_base.empty else []
    labels = sorted(df_base[agrupar_por].dropna().unique()) if not df_base.empty else []
    extra_celula = 2 * pad_h + folga

    largura_label = max(
        3.6 * cm,
        stringWidth(str(ano), "Helvetica-Bold", 8.0) + extra_celula,
        stringWidth("TOTAL", "Helvetica-Bold", fs_corpo) + extra_celula,
        max(
            (stringWidth(str(lbl), "Helvetica", fs_corpo) + extra_celula for lbl in labels),
            default=0.0,
        ),
    )

    if not tipos:
        return tipos, labels, [largura_label]

    larguras: List[float] = [largura_label]
    for tipo in tipos:
        subset_tipo = df_base[df_base["tipo_label"] == tipo]
        subcols = _subcolunas_para_tipo(tipo)
        larguras_sub: List[float] = []

        for titulo_sub, chave in subcols:
            w_titulo = stringWidth(titulo_sub, "Helvetica-Bold", fs_sub) + extra_celula
            if chave == "acoes":
                max_val = len(subset_tipo)
            elif chave == "pessoas":
                max_val = int(subset_tipo["n_pessoas_orientadas_educadas"].sum())
            elif chave == "veiculos":
                max_val = int(subset_tipo["veiculos"].sum())
            else:
                max_val = int(subset_tipo["qtd_material_distribuido"].sum())
            w_val = (
                stringWidth(_valor_formatado(max_val), "Helvetica-Bold", fs_corpo) + extra_celula
                if max_val else 0.0
            )
            larguras_sub.append(max(w_titulo, w_val))

        partes_titulo = [
            p.strip().upper()
            for p in re.split(r"<br\s*/?>", tipo, flags=re.IGNORECASE)
            if p.strip()
        ]
        w_grupo = (
            max(stringWidth(p, "Helvetica-Bold", fs_grupo) for p in partes_titulo) + extra_celula
            if partes_titulo else 0.0
        )

        soma_sub = sum(larguras_sub)
        if w_grupo > soma_sub and larguras_sub:
            acrescimo = (w_grupo - soma_sub) / len(larguras_sub)
            larguras_sub = [w + acrescimo for w in larguras_sub]

        larguras.extend(larguras_sub)

    return tipos, labels, larguras


def _largura_necessaria_tabela(df_base: pd.DataFrame, ano: int,
                               agrupar_por: str = "reg_label") -> float:
    if df_base.empty:
        return 0.0
    _, _, larguras_min = _calcular_larguras_minimas_tabela(df_base, ano, agrupar_por)
    return sum(larguras_min)


def tabela_acoes_educativas(df_base: pd.DataFrame, ano: int,
                            agrupar_por: str = "reg_label",
                            largura_util: Optional[float] = None) -> Tuple[Table, Dict]:
    fs_grupo = 7.0
    fs_sub = 6.5
    fs_corpo = 7.5
    pad_h = 2.0

    tipos, labels, larguras_min = _calcular_larguras_minimas_tabela(
        df_base, ano, agrupar_por,
        fs_grupo=fs_grupo, fs_sub=fs_sub, fs_corpo=fs_corpo, pad_h=pad_h,
    )

    if largura_util is None:
        largura_util = _largura_util_pagina(_escolher_pagesize_para_largura(sum(larguras_min)))

    largura_alvo = largura_util - 0.5  # Margem numérica de segurança (0.5pt)
    soma_min = sum(larguras_min)

    if soma_min <= largura_alvo and len(larguras_min) > 1:
        # Expande proporcionalmente para preencher a largura útil sem estourar a folha
        label_min = larguras_min[0]
        dados_min = larguras_min[1:]
        soma_dados_min = sum(dados_min)
        label_w = min(max(label_min, 4.4 * cm), largura_alvo * 0.25)
        espaco_dados = largura_alvo - label_w
        fator_dados = espaco_dados / soma_dados_min if soma_dados_min > 0 else 1.0
        larguras_colunas = [label_w] + [w * fator_dados for w in dados_min]
    elif soma_min > largura_alvo and soma_min > 0:
        # Fallback defensivo caso largura_util explícita seja menor que a largura mínima
        fator = largura_alvo / soma_min
        larguras_colunas = [w * fator for w in larguras_min]
        fs_grupo = max(4.5, fs_grupo * fator)
        fs_sub = max(4.5, fs_sub * fator)
        fs_corpo = max(5.0, fs_corpo * fator)
        pad_h = max(1.0, pad_h * fator)
    else:
        larguras_colunas = larguras_min

    linha1 = [_paragrafo(f"<b>{ano}</b>", tamanho=min(8.0, fs_corpo + 0.5), negrito=True)]
    linha2 = [_paragrafo("")]

    for tipo in tipos:
        subcols = _subcolunas_para_tipo(tipo)
        titulo_html = re.sub(r"<br\s*/?>", "<br/>", tipo.upper(), flags=re.IGNORECASE)
        linha1 += [_paragrafo(f"<b>{titulo_html}</b>", tamanho=fs_grupo, negrito=True)] + [""] * (len(subcols) - 1)
        linha2 += [_paragrafo(f"<b>{sub_titulo}</b>", tamanho=fs_sub, negrito=True) for sub_titulo, _ in subcols]

    linhas = [linha1, linha2]
    totais = {tipo: {"acoes": 0, "pessoas": 0, "veiculos": 0, "divulg": 0} for tipo in tipos}

    for label in labels:
        subset_label = df_base[df_base[agrupar_por] == label] if not df_base.empty else df_base
        linha = [_paragrafo(label, tamanho=fs_corpo, alinhamento="LEFT")]
        for tipo in tipos:
            subset_tipo = subset_label[subset_label["tipo_label"] == tipo] if not subset_label.empty else subset_label
            acoes = len(subset_tipo)
            pessoas = int(subset_tipo["n_pessoas_orientadas_educadas"].sum()) if not subset_tipo.empty else 0
            divulg = int(subset_tipo["qtd_material_distribuido"].sum()) if not subset_tipo.empty else 0
            if tipo == "Comando educativo (blitz)":
                veiculos = int(subset_tipo["veiculos"].sum()) if not subset_tipo.empty else 0
                linha += [
                    _valor_formatado(acoes),
                    _valor_formatado(pessoas),
                    _valor_formatado(veiculos),
                    _valor_formatado(divulg),
                ]
                totais[tipo]["veiculos"] += veiculos
            else:
                linha += [
                    _valor_formatado(acoes),
                    _valor_formatado(pessoas),
                    _valor_formatado(divulg),
                ]
            totais[tipo]["acoes"] += acoes
            totais[tipo]["pessoas"] += pessoas
            totais[tipo]["divulg"] += divulg
        linhas.append(linha)

    linha_total = [_paragrafo("<b>TOTAL</b>", tamanho=fs_corpo, negrito=True)]
    for tipo in tipos:
        t = totais[tipo]
        if tipo == "Comando educativo (blitz)":
            linha_total += [
                _valor_negrito(t["acoes"], tamanho=fs_corpo),
                _valor_negrito(t["pessoas"], tamanho=fs_corpo),
                _valor_negrito(t["veiculos"], tamanho=fs_corpo),
                _valor_negrito(t["divulg"], tamanho=fs_corpo),
            ]
        else:
            linha_total += [
                _valor_negrito(t["acoes"], tamanho=fs_corpo),
                _valor_negrito(t["pessoas"], tamanho=fs_corpo),
                _valor_negrito(t["divulg"], tamanho=fs_corpo),
            ]
    linhas.append(linha_total)

    estilo = TableStyle([
        ("BOX",        (0, 0), (-1, -1), 1,   C_PRT),
        ("INNERGRID",  (0, 0), (-1, -1), 0.4, C_PRT),
        ("BACKGROUND", (0, 0), (-1,  1), C_CAB),
        ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
        ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND", (0,-1), (-1, -1), C_TOT),
        ("FONTNAME",   (0, 0), (-1,  1), "Helvetica-Bold"),
        ("FONTSIZE",   (0, 0), (-1, -1), fs_corpo),
        ("TOPPADDING",    (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("LEFTPADDING",   (0, 0), (-1, -1), pad_h),
        ("RIGHTPADDING",  (0, 0), (-1, -1), pad_h),
    ])
    col = 1

    for tipo in tipos:
        if tipo == "Comando educativo (blitz)":
            estilo.add("SPAN", (col, 0), (col + 3, 0))
            col += 4
        else:
            estilo.add("SPAN", (col, 0), (col + 2, 0))
            col += 3
    for i in range(2, len(linhas) - 1):
        if i % 2 == 0:
            estilo.add("BACKGROUND", (0, i), (-1, i), C_ALT)

    tabela = Table(linhas, colWidths=larguras_colunas, repeatRows=2)
    tabela.setStyle(estilo)
    return tabela, totais


def bloco_metas(totais: Dict) -> Table:
    total_acoes   = sum(v["acoes"]   for v in totais.values())
    total_pessoas = sum(v["pessoas"] for v in totais.values())
    percentual    = total_acoes / META_ANUAL * 100 if META_ANUAL else 0

    dados = [
        [_paragrafo("<b>TOTALIZADOR GERAL</b>", tamanho=9, negrito=True), "", "",
         _paragrafo(f"<b>META ANUAL: {META_ANUAL}</b>", tamanho=8, negrito=True)],
        [_paragrafo("<b>TIPO DE AÇÃO</b>", negrito=True),
         _paragrafo("<b>AÇÕES</b>",        negrito=True),
         _paragrafo("<b>PESSOAS</b>",      negrito=True),
         _paragrafo("<b>% DA META</b>",    negrito=True)],
    ]
    for tipo, v in totais.items():
        perc_tipo = v["acoes"] / META_ANUAL * 100 if META_ANUAL else 0
        dados.append([
            _paragrafo(tipo, tamanho=8),
            _paragrafo(_valor_formatado(v["acoes"]),   tamanho=8),
            _paragrafo(_valor_formatado(v["pessoas"]), tamanho=8),
            _paragrafo(f"{perc_tipo:.1f}%",            tamanho=8),
        ])
    dados.append([
        _paragrafo("<b>TOTAL ACUMULADO</b>", negrito=True),
        _paragrafo(f"<b>{total_acoes}</b>",  negrito=True),
        _paragrafo(f"<b>{total_pessoas}</b>", negrito=True),
        _paragrafo(f"<b>{percentual:.1f}%</b>", negrito=True),
    ])

    tabela = Table(dados, colWidths=[7*cm, 4*cm, 5*cm, 5*cm])
    tabela.setStyle(TableStyle([
        ("GRID",       (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
        ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND", (0, 0), (-1,  1), C_VERM),
        ("TEXTCOLOR",  (0, 0), (-1,  1), colors.white),
        ("SPAN",       (0, 0), ( 2,  0)),
        ("BACKGROUND", (0,-1), (-1, -1), C_TOT),
    ]))
    return tabela


def grafico_barras_simples(totais: Dict, largura: int = 380, altura: int = 150,
                           largura_max: Optional[float] = None) -> Drawing:
    categorias_raw = list(totais.keys())
    categorias = [_texto_plano(t) for t in categorias_raw]
    valores    = [totais[t]["acoes"] for t in categorias_raw]

    largura_desejada = max(largura, len(categorias) * 42 + 90)
    if largura_max is not None:
        largura_efetiva = min(int(largura_max - 1.0 * cm), largura_desejada)
    else:
        largura_efetiva = largura_desejada
    largura_efetiva = max(240, largura_efetiva)

    inclinado = len(categorias) > 4
    margem_inferior = 75 if inclinado else 35
    desenho   = Drawing(largura_efetiva, altura + margem_inferior + 15)
    bar_chart = VerticalBarChart()
    bar_chart.x      = 55
    bar_chart.y      = margem_inferior
    bar_chart.height = altura
    bar_chart.width  = largura_efetiva - 75
    bar_chart.data   = [valores] if valores else [[0]]
    bar_chart.strokeColor = C_PRT
    bar_chart.categoryAxis.categoryNames  = [
        (c[:26] + "…") if len(c) > 27 else c for c in categorias
    ]
    bar_chart.categoryAxis.labels.fontSize = 6.5 if len(categorias) > 8 else 7
    bar_chart.categoryAxis.labels.angle    = 30 if inclinado else 15
    bar_chart.categoryAxis.labels.boxAnchor = "ne"
    bar_chart.categoryAxis.labels.dy       = -2
    bar_chart.valueAxis.valueMin  = 0
    bar_chart.valueAxis.valueMax  = max(valores) + max(1, max(valores) // 5) if valores else 10
    bar_chart.valueAxis.labels.fontSize = 7
    bar_chart.bars[0].fillColor = C_VERM
    desenho.add(bar_chart)
    return desenho


def construir_story_padrao(titulo: Table, df_base: pd.DataFrame,
                           ano: int, agrupar_por: str = "reg_label",
                           largura_util: Optional[float] = None) -> list:
    story = [titulo, Spacer(1, 4 * mm)]
    if df_base.empty:
        story.append(_paragrafo("Sem dados para o periodo selecionado.", tamanho=10))
        story.extend(rodape_pdf())
        return story

    if largura_util is None:
        largura_util = _largura_util_pagina(
            _escolher_pagesize_para_largura(_largura_necessaria_tabela(df_base, ano, agrupar_por))
        )

    tabela, totais = tabela_acoes_educativas(df_base, ano, agrupar_por, largura_util=largura_util)
    story.append(tabela)
    story.append(Spacer(1, 5 * mm))
    # story.append(frase_educativa(ano))
    story.append(Spacer(1, 5 * mm))

    bloco_meta  = bloco_metas(totais)
    tabela_meta = Table([[bloco_meta]], colWidths=[largura_util])
    tabela_meta.setStyle(TableStyle([("ALIGN", (0, 0), (0, 0), "CENTER")]))
    story.append(tabela_meta)
    story.append(Spacer(1, 8 * mm))

    grafico        = grafico_barras_simples(totais, largura_max=largura_util)
    tabela_grafico = Table([[grafico]], colWidths=[largura_util])
    tabela_grafico.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(KeepTogether([
        _paragrafo("DISTRIBUIÇÃO DE AÇÕES POR TIPO", tamanho=8, negrito=True),
        Spacer(1, 2 * mm),
        tabela_grafico,
    ]))
    story.extend(rodape_pdf())
    return story




def criar_pasta_mes(base_dir: str, ano: int, mes: int) -> str:
    nome_pasta   = f"{mes:02d}_{MESES_PT[mes]}"
    caminho_pasta = os.path.join(base_dir, str(ano), nome_pasta)
    os.makedirs(caminho_pasta, exist_ok=True)
    return caminho_pasta


def pdf_mensal(dados: DadosAgregados, ano: int, mes: int, diretorio_base: str) -> str:
    df_mensal = dados.get_mensal(ano, mes)
    pasta_mes = criar_pasta_mes(diretorio_base, ano, mes)
    nome_arquivo = f"Relatorio_Mensal_{MESES_PT[mes]}_{ano}{_slug_urg(dados.urg)}.pdf"
    caminho = os.path.join(pasta_mes, nome_arquivo)

    pagesize = _escolher_pagesize_para_largura(_largura_necessaria_tabela(df_mensal, ano))
    largura_util = _largura_util_pagina(pagesize)

    titulo = cabecalho_der_mg(
        f'RELATÓRIO GERAL DE AÇÕES EDUCATIVAS — '
        f'<font color="#CC0000">{MESES_UP[mes]} / {ano}</font>'
        f'{_sufixo_titulo_urg(dados.urg, html=True)}'
        f'<font color="#000000"> | {textoDataAtual}</font>',
        largura_util=largura_util,
    )
    criar_documento_pdf(caminho, pagesize=pagesize).build(
        construir_story_padrao(titulo, df_mensal, ano, largura_util=largura_util)
    )

    return caminho


def pdf_acumulado(dados: DadosAgregados, ano: int, mes: int, diretorio_base: str) -> str:
    df_acumulado = dados.get_acumulado(ano, mes)
    pasta_mes    = criar_pasta_mes(diretorio_base, ano, mes)
    nome_arquivo = f"Relatorio_Acumulado_{ano}_{mes:02d}{_slug_urg(dados.urg)}.pdf"
    caminho      = os.path.join(pasta_mes, nome_arquivo)

    pagesize = _escolher_pagesize_para_largura(_largura_necessaria_tabela(df_acumulado, ano))
    largura_util = _largura_util_pagina(pagesize)

    titulo = cabecalho_der_mg(
        f'RELATORIO ACUMULADO DE AÇÕES EDUCATIVAS — '
        f'<font color="#CC0000">ACUMULADO {MESES_UP[1]} A {MESES_UP[mes]} / {ano}</font>'
        f'{_sufixo_titulo_urg(dados.urg, html=True)}'
        f'<font color="#000000"> | {textoDataAtual}</font>',
        largura_util=largura_util,
    )
    criar_documento_pdf(caminho, pagesize=pagesize).build(
        construir_story_padrao(titulo, df_acumulado, ano, largura_util=largura_util)
    )
    return caminho


def pdf_anual(dados: DadosAgregados, ano: int, diretorio_base: str, pasta_temp: str = None) -> str:
    df_anual = dados.get_anual(ano)
    nome_arquivo = f"Relatorio_Anual_{ano}{_slug_urg(dados.urg)}.pdf"
    if pasta_temp:
        os.makedirs(pasta_temp, exist_ok=True)
        caminho = os.path.join(pasta_temp, nome_arquivo)
    else:
        caminho = os.path.join(diretorio_base, str(ano), nome_arquivo)
        os.makedirs(os.path.dirname(caminho), exist_ok=True)

    pagesize = _escolher_pagesize_para_largura(_largura_necessaria_tabela(df_anual, ano))
    largura_util = _largura_util_pagina(pagesize)

    titulo = cabecalho_der_mg(
        f'RELATORIO ANUAL DE AÇÕES EDUCATIVAS — '
        f'<font color="#CC0000">{ano}</font>'
        f'{_sufixo_titulo_urg(dados.urg, html=True)}'
        f'<font color="#000000"> | {textoDataAtual}</font>',
        largura_util=largura_util,
    )
    criar_documento_pdf(caminho, pagesize=pagesize).build(
        construir_story_padrao(titulo, df_anual, ano, largura_util=largura_util)
    )
    return caminho


def pdf_metas(dados: DadosAgregados, ano: int, diretorio_base: str, pasta_temp: str = None) -> str:
    nome_arquivo = f"Relatorio_Metas_{ano}{_slug_urg(dados.urg)}.pdf"
    if pasta_temp:
        os.makedirs(pasta_temp, exist_ok=True)
        caminho = os.path.join(pasta_temp, nome_arquivo)
    else:
        caminho = os.path.join(diretorio_base, str(ano), nome_arquivo)
        os.makedirs(os.path.dirname(caminho), exist_ok=True)

    pagesize = landscape(A4)
    largura_util = _largura_util_pagina(pagesize)
    documento = criar_documento_pdf(caminho, pagesize=pagesize)
    story     = []
    titulo    = cabecalho_der_mg(
        f'ACOMPANHAMENTO DE METAS — '
        f'<font color="#CC0000">{ano} | META: {META_ANUAL} AÇÕES</font>'
        f'{_sufixo_titulo_urg(dados.urg, html=True)}'
        f'<font color="#000000"> | {textoDataAtual}</font>',
        largura_util=largura_util,
    )
    story.append(titulo)
    story.append(Spacer(1, 5 * mm))

    cabecalho = [
        _paragrafo("<b>MÊS</b>",            negrito=True),
        _paragrafo("<b>AÇÕES NO MÊS</b>",   negrito=True),
        _paragrafo("<b>PESSOAS</b>",         negrito=True),
        _paragrafo("<b>ACUMULADO</b>",       negrito=True),
        _paragrafo("<b>META ESPERADA</b>",   negrito=True),
        _paragrafo("<b>DIFERENÇA</b>",       negrito=True),
        _paragrafo("<b>% META</b>",          negrito=True),
    ]
    linhas            = [cabecalho]
    acumulado         = 0
    dados_percentuais = []

    for mes in range(1, 13):
        df_mes        = dados.get_mensal(ano, mes)
        acoes_mes     = len(df_mes)
        pessoas       = int(df_mes["n_pessoas_orientadas_educadas"].sum()) if not df_mes.empty else 0
        acumulado    += acoes_mes
        meta_esp_ac   = META_MENSAL_ESPERADA * mes
        diferenca     = acumulado - meta_esp_ac
        percentual    = acumulado / META_ANUAL * 100

        dados_percentuais.append(round(percentual, 1))

        cor_dif  = C_VERDE if diferenca >= 0 else C_VERM
        cor_perc = C_VERDE if percentual >= 50 else C_VERM

        linhas.append([
            _paragrafo(MESES_PT[mes], tamanho=8),
            _paragrafo(_valor_formatado(acoes_mes) or "-", tamanho=8),
            _paragrafo(_valor_formatado(pessoas)   or "-", tamanho=8),
            _paragrafo(str(acumulado),                     tamanho=8, negrito=(acoes_mes > 0)),
            _paragrafo(f"{int(meta_esp_ac)}",              tamanho=8),
            _paragrafo(f"{'+' if diferenca >= 0 else ''}{int(diferenca)}", tamanho=8, cor=cor_dif),
            _paragrafo(f"{percentual:.1f}%", tamanho=8, negrito=True, cor=cor_perc),
        ])

    total_acoes   = len(dados.get_anual(ano))
    total_pessoas = int(dados.get_anual(ano)["n_pessoas_orientadas_educadas"].sum()) if not dados.get_anual(ano).empty else 0
    linhas.append([
        _paragrafo("<b>TOTAL</b>",                             negrito=True),
        _paragrafo(f"<b>{total_acoes}</b>",                    negrito=True),
        _paragrafo(f"<b>{total_pessoas}</b>",                  negrito=True),
        _paragrafo(f"<b>{total_acoes}</b>",                    negrito=True),
        _paragrafo(f"<b>{META_ANUAL}</b>",                     negrito=True),
        _paragrafo(f"<b>{total_acoes - META_ANUAL:+d}</b>",    negrito=True),
        _paragrafo(f"<b>{total_acoes / META_ANUAL * 100:.1f}%</b>", negrito=True),
    ])

    est = TableStyle([
        ("BOX",        (0, 0), (-1, -1), 1,   C_PRT),
        ("INNERGRID",  (0, 0), (-1, -1), 0.4, C_PRT),
        ("BACKGROUND", (0, 0), (-1,  0), C_VERM),
        ("TEXTCOLOR",  (0, 0), (-1,  0), colors.white),
        ("BACKGROUND", (0,-1), (-1, -1), C_TOT),
        ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
        ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE",   (0, 0), (-1, -1), 8),
        ("TOPPADDING",    (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ])
    for i in range(1, len(linhas) - 1):
        if i % 2 == 0:
            est.add("BACKGROUND", (0, i), (-1, i), C_ALT)

    tabela = Table(linhas, colWidths=[3.9*cm, 4.0*cm, 4.2*cm, 3.9*cm, 4.1*cm, 3.6*cm, 3.7*cm])
    tabela.setStyle(est)
    story.append(tabela)
    story.append(Spacer(1, 5 * mm))

    desenho   = Drawing(420, 145)
    bar_chart = VerticalBarChart()
    bar_chart.x      = 55;  bar_chart.y      = 22
    bar_chart.height = 105; bar_chart.width  = 340
    bar_chart.data   = [dados_percentuais]
    bar_chart.strokeColor = C_PRT
    bar_chart.categoryAxis.categoryNames   = [MESES_ABV[m] for m in range(1, 13)]
    bar_chart.categoryAxis.labels.fontSize = 7
    bar_chart.valueAxis.valueMin           = 0
    bar_chart.valueAxis.valueMax           = max(max(dados_percentuais) + 10, 110) if dados_percentuais else 110
    bar_chart.valueAxis.labels.fontSize    = 7
    bar_chart.valueAxis.labelTextFormat    = "%g%%"
    bar_chart.bars[0].fillColor            = C_VERM
    desenho.add(bar_chart)

    tabela_grafico = Table([[desenho]], colWidths=[largura_util])
    tabela_grafico.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story.append(KeepTogether([
        _paragrafo("EVOLUCAO DO % DE META ATINGIDA (ACUMULADO MENSAL)", tamanho=8, negrito=True),
        Spacer(1, 3 * mm),
        tabela_grafico,
    ]))
    story.extend(rodape_pdf())
    documento.build(story)
    return caminho


def pdf_regional(dados: DadosAgregados, ano: int, diretorio_base: str, pasta_temp: str = None) -> str:
    nome_arquivo = f"Relatorio_Regional_{ano}{_slug_urg(dados.urg)}.pdf"
    if pasta_temp:
        os.makedirs(pasta_temp, exist_ok=True)
        caminho = os.path.join(pasta_temp, nome_arquivo)
    else:
        caminho = os.path.join(diretorio_base, str(ano), nome_arquivo)
        os.makedirs(os.path.dirname(caminho), exist_ok=True)

    meses_com_dados = [
        (mes, dados.get_mensal(ano, mes))
        for mes in range(1, 13)
    ]
    meses_com_dados = [(m, df_m) for m, df_m in meses_com_dados if not df_m.empty]

    largura_max = max(
        (_largura_necessaria_tabela(df_m, ano) for _, df_m in meses_com_dados),
        default=0.0,
    )
    pagesize = _escolher_pagesize_para_largura(largura_max)
    largura_util = _largura_util_pagina(pagesize)

    documento = criar_documento_pdf(caminho, pagesize=pagesize)
    story     = []
    primeiro  = True

    for mes, df_mensal in meses_com_dados:
        if not primeiro:
            story.append(PageBreak())
        primeiro = False
        titulo = cabecalho_der_mg(
            f'RELATORIO DE AÇÕES EDUCATIVAS — '
            f'<font color="#CC0000">{MESES_UP[mes]} / {ano}</font>'
            f'{_sufixo_titulo_urg(dados.urg, html=True)}'
            f'<font color="#000000"> | {textoDataAtual}</font>',
            largura_util=largura_util,
        )
        story.extend(construir_story_padrao(titulo, df_mensal, ano, largura_util=largura_util))

    if not story:
        story.append(_paragrafo(f"Sem dados para {ano}.", tamanho=10))
        story.extend(rodape_pdf())

    documento.build(story)
    return caminho


def pdf_sem_regional(dados: DadosAgregados, ano: int, diretorio_base: str, pasta_temp: str = None) -> str:
    df_anual = dados.get_anual(ano).copy()
    df_anual["reg_label"] = "TOTAL GERAL"
    nome_arquivo = f"Relatorio_SemRegional_{ano}{_slug_urg(dados.urg)}.pdf"

    if pasta_temp:
        os.makedirs(pasta_temp, exist_ok=True)
        caminho = os.path.join(pasta_temp, nome_arquivo)
    else:
        caminho = os.path.join(diretorio_base, str(ano), nome_arquivo)
        os.makedirs(os.path.dirname(caminho), exist_ok=True)

    pagesize = _escolher_pagesize_para_largura(_largura_necessaria_tabela(df_anual, ano))
    largura_util = _largura_util_pagina(pagesize)

    titulo = cabecalho_der_mg(
        f'RELATORIO ANUAL SEM REGIONAL — '
        f'<font color="#CC0000">{ano}</font>'
        f'{_sufixo_titulo_urg(dados.urg, html=True)}'
        f'<font color="#000000"> | {textoDataAtual}</font>',
        largura_util=largura_util,
    )
    criar_documento_pdf(caminho, pagesize=pagesize).build(
        construir_story_padrao(titulo, df_anual, ano, largura_util=largura_util)
    )
    return caminho


def _estilo_borda(estilo="thin"):
    lado = Side(style=estilo)
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def _configurar_impressao_excel(ws) -> None:
    """Configura a aba do Excel para impressão em paisagem ajustada a 1 página de largura."""
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _cabecalho_excel(ws, celula, valor, fundo="CC0000", letra="FFFFFF", tamanho=9, wrap_text=False):
    cel = ws[celula]
    cel.value      = valor
    cel.font       = Font(bold=True, size=tamanho, color=letra, name="Arial")
    cel.fill       = PatternFill("solid", fgColor=fundo)
    cel.alignment  = Alignment(horizontal="center", vertical="center", wrap_text=wrap_text)
    cel.border     = _estilo_borda()


def _celula_excel(ws, celula, valor, negrito=False, fundo="FFFFFF",
                  alinhamento="center", formato=None):
    cel = ws[celula]
    cel.value      = valor
    cel.font       = Font(bold=negrito, size=9, name="Arial")
    cel.fill       = PatternFill("solid", fgColor=fundo)
    cel.alignment  = Alignment(horizontal=alinhamento, vertical="center")
    cel.border     = _estilo_borda()
    if formato:
        cel.number_format = formato


def _aba_mensal_excel(wb: Workbook, dados: DadosAgregados, ano: int, mes: int):
    df_mensal = dados.get_mensal(ano, mes)
    ws = wb.create_sheet("Relatorio Mensal")
    tipos  = sorted(df_mensal["tipo_label"].dropna().unique()) if not df_mensal.empty else []
    labels = sorted(df_mensal["reg_label"].dropna().unique())  if not df_mensal.empty else []

    num_cols = 1 + len(tipos) * 3 + (1 if "Comando educativo (blitz)" in tipos else 0)
    ultima_col  = get_column_letter(num_cols)
    ws.merge_cells(f"A1:{ultima_col}1")
    cel = ws["A1"]
    cel.value     = f"RELATORIO MENSAL — {MESES_UP.get(mes, mes)}/{ano}{_sufixo_titulo_urg(dados.urg)}"
    cel.font      = Font(bold=True, size=12, color="CC0000", name="Arial")
    cel.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=1)
    _cabecalho_excel(ws, "A2", "Regional/Municipio", fundo="D9D9D9", letra="000000")

    col = 2
    larguras_subcol: Dict[int, float] = {}
    largura_sub_base = {
        "Ações": 10.0,
        "Pessoas": 12.0,
        "Veículos": 12.0,
        "Mat. distribuído": 19.0,
    }
    for tipo in tipos:
        tipo_texto = _texto_plano(tipo)
        subcols = [titulo for titulo, _ in _subcolunas_para_tipo(tipo)]
        ws.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col + len(subcols) - 1)
        _cabecalho_excel(ws, f"{get_column_letter(col)}2", tipo_texto, fundo="D9D9D9", letra="000000")

        larguras_grupo = [largura_sub_base.get(sub, 12.0) for sub in subcols]
        largura_necessaria_grupo = len(tipo_texto) * 1.15 + 4.0
        if largura_necessaria_grupo > sum(larguras_grupo):
            extra = (largura_necessaria_grupo - sum(larguras_grupo)) / len(larguras_grupo)
            larguras_grupo = [w + extra for w in larguras_grupo]

        for idx_sub, sub in enumerate(subcols):
            ci = col + idx_sub
            _cabecalho_excel(ws, f"{get_column_letter(ci)}3", sub, fundo="D9D9D9", letra="000000", tamanho=8)
            larguras_subcol[ci] = larguras_grupo[idx_sub]

        col += len(subcols)
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 20

    totais = {
        t: {
            "a": 0,
            "p": 0,
            "v": 0,
            "d": 0
        }
        for t in tipos
    }
    for idx, label in enumerate(labels):
        linha      = idx + 4
        cor_fundo  = "FFF2F2" if idx % 2 else "FFFFFF"
        _celula_excel(ws, f"A{linha}", label, fundo=cor_fundo, alinhamento="left")
        col = 2
        for tipo in tipos:
            subset = df_mensal[(df_mensal["reg_label"] == label) & (df_mensal["tipo_label"] == tipo)] if not df_mensal.empty else df_mensal
            acoes = len(subset)

            pessoas = (
                int(subset["n_pessoas_orientadas_educadas"].sum())
                if not subset.empty else 0
            )

            divulg = (
                int(subset["qtd_material_distribuido"].sum())
                if not subset.empty else 0
            )

            if tipo == "Comando educativo (blitz)":
                veiculos = (
                    int(subset["veiculos"].sum())
                    if not subset.empty else 0
                )
            else:
                veiculos = 0
            
            totais[tipo]["a"] += acoes
            totais[tipo]["p"] += pessoas
            totais[tipo]["v"] += veiculos
            totais[tipo]["d"] += divulg

            if tipo == "Comando educativo (blitz)":
                valores = [
                    acoes or None,
                    pessoas or None,
                    veiculos or None,
                    divulg or None
                ]

            else:

                valores = [
                    acoes or None,
                    pessoas or None,
                    divulg or None
                ]
            for valor in valores:
                _celula_excel(
                    ws,
                    f"{get_column_letter(col)}{linha}",
                    valor,
                    fundo=cor_fundo
                )
                col += 1

    linha_total = len(labels) + 4
    _celula_excel(ws, f"A{linha_total}", "TOTAL", negrito=True, fundo="BFBFBF")
    col = 2
    for tipo in tipos:
        t = totais[tipo]

        if tipo == "Comando educativo (blitz)":
            valores = [
                t["a"] or None,
                t["p"] or None,
                t["v"] or None,
                t["d"] or None
            ]
        else:
            valores = [
                t["a"] or None,
                t["p"] or None,
                t["d"] or None
            ]

        for valor in valores:
            _celula_excel(
                ws,
                f"{get_column_letter(col)}{linha_total}",
                valor,
                negrito=True,
                fundo="BFBFBF"
            )
            col += 1

    ws.column_dimensions["A"].width = 24
    for ci, largura_ci in larguras_subcol.items():
        ws.column_dimensions[get_column_letter(ci)].width = round(largura_ci, 1)
    ws.freeze_panes = "A4"

    # ==========================================================
    # TOTALIZADOR GERAL / METAS
    # ==========================================================
    
    linha_meta = linha_total + 3
    
    # Cabeçalho do totalizador
    ws.merge_cells(
        start_row=linha_meta,
        start_column=1,
        end_row=linha_meta,
        end_column=3
    )
    
    _cabecalho_excel(
        ws,
        f"A{linha_meta}",
        "TOTALIZADOR GERAL",
        fundo="CC0000",
        letra="FFFFFF",
        tamanho=10
    )
    
    _celula_excel(
        ws,
        f"D{linha_meta}",
        f"META ANUAL: {META_ANUAL}",
        negrito=True,
        fundo="CC0000",
        alinhamento="center"
    )
    
    # Cabeçalho das colunas
    linha_cab = linha_meta + 1
    
    for coluna, valor in enumerate(
        ["TIPO DE AÇÃO", "AÇÕES", "PESSOAS", "% DA META"],
        start=1
    ):
        _cabecalho_excel(
            ws,
            f"{get_column_letter(coluna)}{linha_cab}",
            valor,
            fundo="CC0000",
            letra="FFFFFF",
            tamanho=9
        )
    
    # Dados do totalizador
    linha = linha_cab + 1
    
    total_acoes = 0
    total_pessoas = 0
    
    for tipo in tipos:
    
        # Dados do tipo
        subset_tipo = df_mensal[
            df_mensal["tipo_label"] == tipo
        ]
    
        acoes = len(subset_tipo)
    
        pessoas = (
            int(subset_tipo["n_pessoas_orientadas_educadas"].sum())
            if not subset_tipo.empty
            else 0
        )
    
        percentual = (
            acoes / META_ANUAL
            if META_ANUAL
            else 0
        )
    
        total_acoes += acoes
        total_pessoas += pessoas
    
        _celula_excel(
            ws,
            f"A{linha}",
            _texto_plano(tipo),
            alinhamento="left"
        )
    
        _celula_excel(
            ws,
            f"B{linha}",
            acoes or None
        )
    
        _celula_excel(
            ws,
            f"C{linha}",
            pessoas or None
        )
    
        _celula_excel(
            ws,
            f"D{linha}",
            percentual,
            formato="0.0%"
        )
    
        linha += 1
    
    # Total acumulado
    percentual_total = (
        total_acoes / META_ANUAL
        if META_ANUAL
        else 0
    )
    
    _celula_excel(
        ws,
        f"A{linha}",
        "TOTAL ACUMULADO",
        negrito=True,
        fundo="BFBFBF",
        alinhamento="left"
    )
    
    _celula_excel(
        ws,
        f"B{linha}",
        total_acoes,
        negrito=True,
        fundo="BFBFBF"
    )
    
    _celula_excel(
        ws,
        f"C{linha}",
        total_pessoas,
        negrito=True,
        fundo="BFBFBF"
    )
    
    _celula_excel(
        ws,
        f"D{linha}",
        percentual_total,
        negrito=True,
        fundo="BFBFBF",
        formato="0.0%"
    )
    
    # Larguras (preservando o maior valor necessário entre a tabela principal e o totalizador)
    maior_texto_col_a = max(
        [len("Regional/Municipio"), len("TOTAL ACUMULADO")]
        + [len(str(lbl)) for lbl in labels]
        + [len(_texto_plano(t)) for t in tipos]
    )
    ws.column_dimensions["A"].width = max(32, maior_texto_col_a + 4)
    for col_idx, minimo in [(2, 12.0), (3, 14.0), (4, 14.0)]:
        letra = get_column_letter(col_idx)
        atual = ws.column_dimensions[letra].width or 0.0
        ws.column_dimensions[letra].width = max(atual, minimo)
    _configurar_impressao_excel(ws)


def _aba_anual_excel(wb: Workbook, dados: DadosAgregados, ano: int):
    ws = wb.create_sheet("Anual por Mes")
    ws.merge_cells("A1:F1")
    cel = ws["A1"]
    cel.value     = f"RELATORIO ANUAL — {ano}{_sufixo_titulo_urg(dados.urg)}"
    cel.font      = Font(bold=True, size=12, color="CC0000", name="Arial")
    cel.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    for i, cab in enumerate(["Mês", "Total Ações", "Pessoas Orientadas", "Divulgações", "Meta Esperada", "% da Meta"]):
        _cabecalho_excel(ws, f"{get_column_letter(i + 1)}2", cab)
    ws.row_dimensions[2].height = 28

    acumulado_acoes = 0
    for idx, mes in enumerate(range(1, 13)):
        linha    = idx + 3
        df_mes   = dados.get_mensal(ano, mes)
        acoes    = len(df_mes)
        pessoas  = int(df_mes["n_pessoas_orientadas_educadas"].sum()) if not df_mes.empty else 0
        divulg   = int(df_mes["qtd_material_distribuido"].sum())      if not df_mes.empty else 0
        acumulado_acoes += acoes
        meta_esp  = META_MENSAL_ESPERADA * mes
        percentual = acumulado_acoes / META_ANUAL if META_ANUAL else 0
        cor_fundo  = "FFF2F2" if idx % 2 else "FFFFFF"

        _celula_excel(ws, f"A{linha}", MESES_PT[mes], fundo=cor_fundo, alinhamento="left")
        _celula_excel(ws, f"B{linha}", acoes   or None, fundo=cor_fundo)
        _celula_excel(ws, f"C{linha}", pessoas or None, fundo=cor_fundo)
        _celula_excel(ws, f"D{linha}", divulg  or None, fundo=cor_fundo)
        _celula_excel(ws, f"E{linha}", int(meta_esp),   fundo=cor_fundo)
        _celula_excel(ws, f"F{linha}", percentual if acoes > 0 else None, fundo=cor_fundo, formato="0.0%")

    linha_total = 15
    _celula_excel(ws, f"A{linha_total}", "TOTAL ANUAL", negrito=True, fundo="BFBFBF", alinhamento="left")
    _celula_excel(ws, f"B{linha_total}", f"=SUM(B3:B{linha_total - 1})", negrito=True, fundo="BFBFBF")
    _celula_excel(ws, f"C{linha_total}", f"=SUM(C3:C{linha_total - 1})", negrito=True, fundo="BFBFBF")
    _celula_excel(ws, f"D{linha_total}", f"=SUM(D3:D{linha_total - 1})", negrito=True, fundo="BFBFBF")

    ws.column_dimensions["A"].width = 16
    for ci in range(2, 7):
        ws.column_dimensions[get_column_letter(ci)].width = 22
    ws.freeze_panes = "A3"
    _configurar_impressao_excel(ws)


def _aba_regional_excel(wb: Workbook, dados: DadosAgregados, ano: int):
    df_anual = dados.get_anual(ano)
    ws = wb.create_sheet("Por Regional")
    ws.merge_cells("A1:N1")
    cel = ws["A1"]
    cel.value     = f"AÇÕES EDUCATIVAS POR REGIONAL — {ano}{_sufixo_titulo_urg(dados.urg)}"
    cel.font      = Font(bold=True, size=12, color="CC0000", name="Arial")
    cel.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    for i, cab in enumerate(["Regional"] + [MESES_ABV[m] for m in range(1, 13)] + ["TOTAL"]):
        _cabecalho_excel(ws, f"{get_column_letter(i + 1)}2", cab)
    ws.row_dimensions[2].height = 18

    regionais   = sorted(df_anual["reg_label"].dropna().unique()) if not df_anual.empty else []
    linha_atual = 3

    for metrica_nome, metrica_key in [("N de Ações", "a"), ("Pessoas Orientadas", "p"), ("Divulgações", "d")]:
        ws.merge_cells(f"A{linha_atual}:N{linha_atual}")
        cel = ws[f"A{linha_atual}"]
        cel.value     = metrica_nome
        cel.font      = Font(bold=True, size=10, name="Arial")
        cel.fill      = PatternFill("solid", fgColor="D9D9D9")
        cel.alignment = Alignment(horizontal="left", vertical="center")
        cel.border    = _estilo_borda()
        ws.row_dimensions[linha_atual].height = 16
        linha_atual += 1

        totais_mes = {m: 0 for m in range(1, 13)}
        for idx, regional in enumerate(regionais):
            cor_fundo  = "FFF2F2" if idx % 2 else "FFFFFF"
            df_reg     = df_anual[df_anual["reg_label"] == regional] if not df_anual.empty else df_anual
            _celula_excel(ws, f"A{linha_atual}", regional, fundo=cor_fundo, alinhamento="left")

            total_reg = 0
            for col_idx, mes in enumerate(range(1, 13)):
                df_mes = filtrar_por_periodo(df_reg, mes=mes) if not df_reg.empty else df_reg
                if metrica_key == "a":
                    valor = len(df_mes)
                elif metrica_key == "p":
                    valor = int(df_mes["n_pessoas_orientadas_educadas"].sum()) if not df_mes.empty else 0
                else:
                    valor = int(df_mes["qtd_material_distribuido"].sum())      if not df_mes.empty else 0
                _celula_excel(ws, f"{get_column_letter(col_idx + 2)}{linha_atual}", valor or None, fundo=cor_fundo)
                total_reg    += valor
                totais_mes[mes] += valor

            _celula_excel(ws, f"N{linha_atual}", total_reg or None, negrito=True, fundo=cor_fundo)
            linha_atual += 1

        _celula_excel(ws, f"A{linha_atual}", "TOTAL", negrito=True, fundo="BFBFBF")
        total_geral = 0
        for col_idx, mes in enumerate(range(1, 13)):
            _celula_excel(ws, f"{get_column_letter(col_idx + 2)}{linha_atual}",
                          totais_mes[mes] or None, negrito=True, fundo="BFBFBF")
            total_geral += totais_mes[mes]
        _celula_excel(ws, f"N{linha_atual}", total_geral or None, negrito=True, fundo="BFBFBF")
        linha_atual += 2

    ws.column_dimensions["A"].width = 28
    for ci in range(2, 15):
        ws.column_dimensions[get_column_letter(ci)].width = 10
    ws.freeze_panes = "B3"
    _configurar_impressao_excel(ws)


def _aba_metas_excel(wb: Workbook, dados: DadosAgregados, ano: int):
    ws = wb.create_sheet("Metas")
    ws.merge_cells("A1:G1")
    cel = ws["A1"]
    cel.value     = f"ACOMPANHAMENTO DE METAS — {ano} | META: {META_ANUAL} AÇÕES{_sufixo_titulo_urg(dados.urg)}"
    cel.font      = Font(bold=True, size=12, color="CC0000", name="Arial")
    cel.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    for i, cab in enumerate(["Mes", "Ações no Mes", "Pessoas", "Acumulado", "Meta Esperada", "Diferenca", "% da Meta"]):
        _cabecalho_excel(ws, f"{get_column_letter(i + 1)}2", cab)
    ws.row_dimensions[2].height = 28

    acumulado = 0
    for idx, mes in enumerate(range(1, 13)):
        linha    = idx + 3
        df_mes   = dados.get_mensal(ano, mes)
        acoes_mes = len(df_mes)
        pessoas   = int(df_mes["n_pessoas_orientadas_educadas"].sum()) if not df_mes.empty else 0
        acumulado += acoes_mes
        meta_esp  = META_MENSAL_ESPERADA * mes
        diferenca = acumulado - meta_esp
        percentual = acumulado / META_ANUAL if META_ANUAL else 0
        cor_fundo  = "FFF2F2" if idx % 2 else "FFFFFF"

        _celula_excel(ws, f"A{linha}", MESES_PT[mes], fundo=cor_fundo, alinhamento="left")
        _celula_excel(ws, f"B{linha}", acoes_mes or None, fundo=cor_fundo)
        _celula_excel(ws, f"C{linha}", pessoas   or None, fundo=cor_fundo)
        _celula_excel(ws, f"D{linha}", acumulado,         fundo=cor_fundo)
        _celula_excel(ws, f"E{linha}", int(meta_esp),     fundo=cor_fundo)
        _celula_excel(ws, f"F{linha}", f"{'+' if diferenca >= 0 else ''}{int(diferenca)}", fundo=cor_fundo)
        _celula_excel(ws, f"G{linha}", percentual, fundo=cor_fundo, formato="0.0%")

    linha_total = 15
    total_acoes = len(dados.get_anual(ano))
    _celula_excel(ws, f"A{linha_total}", "TOTAL ANUAL", negrito=True, fundo="BFBFBF", alinhamento="left")
    _celula_excel(ws, f"B{linha_total}", total_acoes or None, negrito=True, fundo="BFBFBF")
    _celula_excel(ws, f"D{linha_total}", total_acoes or None, negrito=True, fundo="BFBFBF")
    _celula_excel(ws, f"E{linha_total}", META_ANUAL,          negrito=True, fundo="BFBFBF")
    _celula_excel(ws, f"F{linha_total}", total_acoes - META_ANUAL, negrito=True, fundo="BFBFBF")
    _celula_excel(ws, f"G{linha_total}", total_acoes / META_ANUAL if META_ANUAL else 0,
                  negrito=True, fundo="BFBFBF", formato="0.0%")

    ws.column_dimensions["A"].width = 16
    for ci in range(2, 8):
        ws.column_dimensions[get_column_letter(ci)].width = 18
    _configurar_impressao_excel(ws)

    chart = BarChart()
    chart.type     = "col"
    chart.grouping = "clustered"
    chart.title    = "Ações Acumuladas vs Meta Esperada"
    chart.y_axis.title = "Quantidade"
    chart.x_axis.title = "Mes"
    chart.style  = 10
    chart.width  = 20
    chart.height = 12
    data_ref = Reference(ws, min_col=4, min_row=2, max_row=linha_total - 1)
    cats_ref = Reference(ws, min_col=1, min_row=3, max_row=linha_total - 1)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws.add_chart(chart, "I3")


def gerar_excel_mensal(dados: DadosAgregados, ano: int, mes: int, diretorio_base: str) -> str:

    wb = Workbook()
    wb.remove(wb.active)

    _aba_mensal_excel(wb, dados, ano, mes)
    _aba_anual_excel(wb, dados, ano)
    _aba_regional_excel(wb, dados, ano)
    _aba_metas_excel(wb, dados, ano)

    pasta_mes    = criar_pasta_mes(diretorio_base, ano, mes)
    nome_arquivo = f"Relatorios_DER_MG_{MESES_PT[mes]}_{ano}{_slug_urg(dados.urg)}.xlsx"
    caminho      = os.path.join(pasta_mes, nome_arquivo)
    wb.save(caminho)
    return caminho


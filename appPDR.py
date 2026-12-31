# -*- coding: utf-8 -*-
"""Calculadora do Piso Dinâmico de Referência (PDR) — proposta em estudo.
Instalação: python -m pip install "streamlit>=1.40" "reportlab>=4.0"
Execução: python -m streamlit run app_piso_dinamico_referencia.py
Testes: python app_piso_dinamico_referencia.py --test
Fonte metodológica: Piso_Dinamico_de_Referencia.docx e Minuta SEI nº 15502433.
A geração do PDF é local; nenhuma informação cadastrada é transmitida pelo código.
"""
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from math import isfinite, sqrt
from typing import Optional
import base64
import csv
from datetime import datetime, timedelta, timezone
from pathlib import Path
from xml.sax.saxutils import escape
import io
import sys
import unittest

RMIN_UNIFORME = 0.0001  # 0,01%; NÃO é 0,01 em base decimal.
GRAVIDADES = {"Leve": 1, "Média": 3, "Grave": 5}
MINUTA = "Minuta de RI, SEI nº 15502433 — obrigações gerais"

# Pares (mínimo, máximo), em R$, na ordem leve, média e grave.
RASA = {
    "Grande": ((1200, 12_000_000), (2500, 25_000_000), (5000, 50_000_000)),
    "Média-grande": ((1000, 10_000_000), (2000, 20_000_000), (3000, 30_000_000)),
    "Média": ((500, 2_500_000), (1250, 6_250_000), (2500, 12_500_000)),
    "Pequena": ((160, 400_000), (320, 800_000), (640, 1_600_000)),
    "Micro": ((110, 27_500), (220, 55_000), (440, 110_000)),
    "Pessoa física": ((110, 10_000), (220, 20_000), (440, 30_000)),
}
TABELA4 = {
    "Grande": RASA["Média-grande"],
    "Média": RASA["Média"],
    "Pequena": RASA["Pequena"],
    "Micro": RASA["Micro"],
    "Outros": RASA["Pessoa física"],
    "Pessoa física / MEI": RASA["Pessoa física"],
}
# Tabela 1 da minuta: um grau fixo por característica, sem repetição.
CRITICIDADES = {
    "a": (4, "Uso inadequado dos recursos de numeração"),
    "b": (4, "Potencial impacto negativo sobre serviços, entes e instituições públicos"),
    "c": (1, "Envolve outros setores da atividade econômica"),
    "d": (2, "Afeta relacionamento internacional"),
    "e": (3, "Potencial repercussão sobre o ambiente competitivo setorial"),
    "f": (4, "Envolve segurança cibernética, infraestruturas críticas, proteção de dados e privacidade"),
}
INDICE = {g: i for i, g in enumerate(GRAVIDADES)}
REGIME_ROL = "ROL disponível e aplicável"
REGIME_T4 = "ROL indisponível ou inaplicável"
MENSURAVEL = "Mensurável"
INTEGRAL = "Integral comprovado / obrigação indivisível"
NAO_MENSURAVEL = "Não mensurável"
METODO_UNIDADES = "Menor unidade em universo de unidades equivalentes"
METODO_PROPORCAO = "Menor proporção objetivamente identificável"
METODO_UNIFORME = "Sem referência objetiva — Rmin uniforme de 0,01%"


def brl(value):
    if value is None:
        return "Não determinado"
    cents = Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return "R$ " + f"{cents:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def num(value, digits=8):
    if value and abs(value) < 10**(-digits):
        return f"{value:.6e}".replace(".", ",")
    formatted = f"{value:,.{digits}f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return formatted.rstrip("0").rstrip(",") if digits else formatted


def pct(value):
    return num(value * 100, 12) + "%"


def finite_nonnegative(value, name):
    value = float(value)
    if not isfinite(value) or value < 0:
        raise ValueError(f"{name}: informe um número finito e não negativo.")
    return value


def fracao(value, name, positive=False):
    value = finite_nonnegative(value, name)
    if value > 1 or (positive and value == 0):
        raise ValueError(f"{name}: o coeficiente deve estar {'acima de zero e ' if positive else ''}entre 0 e 1.")
    return value


def inteiro(value, name, minimo=0):
    value = finite_nonnegative(value, name)
    if int(value) != value or value < minimo:
        raise ValueError(f"{name}: informe um inteiro maior ou igual a {minimo}.")
    return int(value)


def portes_por_rol(rol):
    """Retorna as categorias admissíveis para a leitura literal do Anexo.
    Nas lacunas de redação (centavos, R$ 2 bi), devolve os portes adjacentes
    para seleção expressa. NÃO cria regra automática para esses casos.
    """
    r = Decimal(str(finite_nonnegative(rol, "ROL")))
    for lower, upper, porte in [
        (Decimal(0), Decimal(1_199_999), "Micro"),
        (Decimal(1_200_000), Decimal(10_499_999), "Pequena"),
        (Decimal(10_500_000), Decimal(59_999_999), "Média"),
        (Decimal(60_000_000), Decimal(1_999_999_999), "Média-grande"),
    ]:
        if lower <= r <= upper:
            return (porte,)
    if r > Decimal(2_000_000_000):
        return ("Grande",)
    for low, high, a, b in [
        (1_199_999, 1_200_000, "Micro", "Pequena"),
        (10_499_999, 10_500_000, "Pequena", "Média"),
        (59_999_999, 60_000_000, "Média", "Média-grande"),
        (1_999_999_999, 2_000_000_000, "Média-grande", "Grande"),
    ]:
        if low < r <= high:
            return (a, b)
    raise ValueError("Não foi possível enquadrar a ROL.")


def grau_ofensa(gravidade, alto_poder, criterios=()):
    if gravidade not in GRAVIDADES:
        raise ValueError("Gravidade inválida.")
    criterios = tuple(criterios)
    if set(criterios) - set(CRITICIDADES) or len(set(criterios)) != len(criterios):
        raise ValueError("Criticidades inválidas ou repetidas.")
    if criterios and (gravidade != "Grave" or not alto_poder):
        raise ValueError("A majoração do FOfensa exige infração grave e de alto poder ofensivo.")
    return 1 + sum(CRITICIDADES[c][0] for c in criterios)


def rmin_por_unidades(n):
    return 1.0 / inteiro(n, "Número de unidades equivalentes", 1)


def desc_por_unidades(total, descumpridas):
    n = inteiro(total, "Total de unidades", 1)
    d = inteiro(descumpridas, "Unidades descumpridas")
    if d > n:
        raise ValueError("Unidades descumpridas não podem exceder o total.")
    return d / n


def limites(tabela, porte, gravidade):
    return tabela[porte][INDICE[gravidade]]


@dataclass(frozen=True)
class Resultado:
    vinicial: float
    vref: float
    meses_considerados: int
    ftempo: float
    fgrav: int
    fofensa: int
    k: float
    fdesc: Optional[float]
    rmin: Optional[float]
    incremento: float
    vbase: float
    original: Optional[float]

    @property
    def mensuravel(self):
        return self.fdesc is not None


def calcular(vinicial, vref, meses, gravidade, fofensa, *, fdesc=None, rmin=None):
    """Cálculo puro, sem arredondar fatores intermediários.
    Só um argumento (fdesc ou rmin) deve ser informado.
    Se FDesc for desconhecido, Rmin é referência sancionatória, não uma
    estimativa da extensão da infração. Não há piso sobre FDesc mensurado.
    """
    vi = finite_nonnegative(vinicial, "VInicial")
    vr = finite_nonnegative(vref, "VRef")
    n = max(1, inteiro(meses, "Meses completos"))
    if gravidade not in GRAVIDADES:
        raise ValueError("Gravidade inválida.")
    fg = GRAVIDADES[gravidade]
    fo = inteiro(fofensa, "FOfensa", 1)
    if fo > 1 + sum(v[0] for v in CRITICIDADES.values()) or (fg != 5 and fo != 1):
        raise ValueError("FOfensa incompatível com os critérios da minuta.")
    if (fdesc is None) == (rmin is None):
        raise ValueError("Informe FDesc mensurável OU Rmin de referência, nunca ambos.")
    d = fracao(fdesc, "FDesc") if fdesc is not None else None
    rm = fracao(rmin, "Rmin", positive=True) if rmin is not None else None
    ft = sqrt(n)
    # K é o coeficiente angular na acepção do documento consolidado.
    k = vr * ft * fg * fo
    inc = k * (d if d is not None else rm)
    vb = vi + inc
    if not all(isfinite(v) for v in (k, inc, vb)):
        raise ValueError("Valores excedem a faixa numérica de cálculo.")
    return Resultado(vi, vr, n, ft, fg, fo, k, d, rm, inc, vb, vb if d is not None else None)


def exportar_csv(registros):
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";")
    writer.writerow(["Parâmetro", "Valor"])
    writer.writerows(registros)
    return buf.getvalue().encode("utf-8-sig")


EXEMPLOS = [
    (1, 31_500_000, "Grave", 0, (), .5, 16_531.22),
    (2, 180_000_000, "Grave", 2, (), .8, 78_894.66),
    (3, 8_000_000_000, "Média", 2, (), .3, 116_342.00),
    (4, 11_000_000_000, "Grave", 1, ("e",), .9, 1_892_855.93),
]


def resultados_exemplos():
    for i, rol, g, t, c, d, esperado in EXEMPLOS:
        porte = portes_por_rol(rol)[0]
        vi, _ = limites(RASA, porte, g)
        r = calcular(vi, sqrt(rol), t, g, grau_ofensa(g, bool(c), c), fdesc=d)
        p = calcular(vi, sqrt(rol), t, g, r.fofensa, rmin=RMIN_UNIFORME)
        yield i, esperado, r, p


# Imagem de referência da marca Anatel recuperada para o cabeçalho do relatório
# (reprodução disponibilizada em https://seeklogo.com/free-vector-logos/anatel).
# Para uso institucional, pode-se colocar o arquivo de marca oficial
# "logo_anatel.png" ao lado deste script; ele terá prioridade sobre a imagem embutida.
# A imagem padrão fica embutida para que o aplicativo funcione sem internet
# e sem depender de um segundo arquivo.
_LOGO_ANATEL_B64 = (
    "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"
)


def logo_anatel():
    """Imagem local prioritária ou marca embutida; sem requisições externas."""
    local = Path(__file__).resolve().with_name("logo_anatel.png")
    if local.is_file():
        from reportlab.lib.utils import ImageReader
        try:
            image = ImageReader(str(local))
            image.getSize()
            return image
        except (OSError, ValueError):
            pass
    from reportlab.lib.utils import ImageReader
    return ImageReader(io.BytesIO(base64.b64decode(_LOGO_ANATEL_B64)))


def registrar(entradas, parametro, valor, justificativa="Não se aplica"):
    """Inclui uma linha rastreável na memória, para a tela e o relatório."""
    entradas.append((parametro, str(valor), str(justificativa).strip() or "Não informada"))


def exportar_memoria_csv(entradas, resultado, fonte_limites, minimo, maximo):
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";")
    writer.writerow(["Parâmetro", "Valor", "Justificativa / critério"])
    writer.writerows(entradas)
    r = resultado
    writer.writerows([
        ("VRef", num(r.vref, 10), ""),
        ("FTempo", num(r.ftempo, 10), ""),
        ("FGrav", r.fgrav, ""),
        ("FOfensa", r.fofensa, ""),
        ("K", num(r.k, 10), "VRef × FTempo × FGrav × FOfensa"),
        ("VInicial", brl(r.vinicial), ""),
        ("Parcela variável", brl(r.incremento), "K × FDesc" if r.mensuravel else "K × Rmin"),
        ("VBase", brl(r.vbase), "Valor-base antes das etapas posteriores de dosimetria"),
        ("Fonte dos limites", fonte_limites, ""),
        ("Mínimo", brl(minimo), ""),
        ("Máximo", brl(maximo), ""),
    ])
    return buf.getvalue().encode("utf-8-sig")


def gerar_relatorio_pdf(resultado, entradas, *, fonte_limites, minimo, maximo,
                       pendencias=(), processo="", entidade=""):
    """Cria relatório A4 em memória, a partir dos MESMOS dados exibidos na tela.

    As justificativas são inseridas como texto, nunca interpretadas como HTML.
    O documento é memória de cálculo da proposta de PDR, não ato sancionador.
    """
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, LongTable, Table, TableStyle,
        KeepTogether,
    )

    r = resultado
    buffer = io.BytesIO()
    W, H = A4
    margem = 37
    largura = W - 2 * margem
    navy = colors.HexColor("#17394B")
    teal = colors.HexColor("#087E80")
    text = colors.HexColor("#243946")
    muted = colors.HexColor("#526773")
    faint = colors.HexColor("#D6E1E4")
    bg = colors.HexColor("#F0F5F5")
    warn_bg = colors.HexColor("#FFF6E5")
    warn = colors.HexColor("#79520B")
    branco = colors.white

    estilo = {
        "normal": ParagraphStyle("Normal", fontName="Helvetica", fontSize=9.4,
                                 leading=13, textColor=text, spaceAfter=5),
        "small": ParagraphStyle("Small", fontName="Helvetica", fontSize=8.3,
                                leading=11.5, textColor=muted, spaceAfter=4),
        "section": ParagraphStyle("Section", fontName="Helvetica-Bold", fontSize=12,
                                  leading=16, textColor=teal, spaceBefore=12,
                                  spaceAfter=6, keepWithNext=True),
        "cell": ParagraphStyle("Cell", fontName="Helvetica", fontSize=8.7,
                               leading=12, textColor=text, splitLongWords=True),
        "key": ParagraphStyle("Key", fontName="Helvetica-Bold", fontSize=8.7,
                              leading=12, textColor=navy, splitLongWords=True),
        "head": ParagraphStyle("Head", fontName="Helvetica-Bold", fontSize=9,
                               leading=12, textColor=branco),
        "formula": ParagraphStyle("Formula", fontName="Helvetica", fontSize=10.4,
                                  leading=15.5, textColor=navy, spaceAfter=4),
        "amount": ParagraphStyle("Amount", fontName="Helvetica-Bold", fontSize=11,
                                 leading=15, textColor=text, alignment=TA_RIGHT),
        "total": ParagraphStyle("Total", fontName="Helvetica-Bold", fontSize=13,
                                leading=17, textColor=branco, alignment=TA_RIGHT),
        "total_label": ParagraphStyle("TotalLabel", fontName="Helvetica-Bold",
                                      fontSize=11, leading=15, textColor=branco),
        "warning": ParagraphStyle("Warning", fontName="Helvetica", fontSize=8.8,
                                  leading=12, textColor=warn, spaceAfter=2),
    }

    def clean(value):
        # Filtra caracteres de controle que não pertencem à linguagem de marcação.
        return escape("".join(c for c in str(value) if c in "\n\t" or ord(c) >= 32)).replace("\n", "<br/>")

    def p(value, style="normal"):
        return Paragraph(clean(value), estilo[style])

    def math(markup, style="formula"):
        # Somente expressões constantes ou números formatados são montados em markup.
        return Paragraph(markup, estilo[style])

    def titulo(s):
        return p(s, "section")

    def table_input(rows):
        data = [[p("PARÂMETRO", "head"), p("VALOR / ENQUADRAMENTO", "head"),
                 p("JUSTIFICATIVA / CRITÉRIO", "head")]]
        for nome, valor, justificativa in rows:
            data.append([p(nome, "key"), p(valor, "cell"), p(justificativa, "cell")])
        tab = LongTable(data, colWidths=[113, 151, largura-264], repeatRows=1,
                        splitByRow=1, splitInRow=1, hAlign="LEFT")
        tab.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), navy),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [branco, bg]),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 7),
            ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ("LINEBELOW", (0, 0), (-1, -1), .35, faint),
        ]))
        return tab

    doc = SimpleDocTemplate(buffer, pagesize=A4, leftMargin=margem, rightMargin=margem,
                            topMargin=93, bottomMargin=49,
                            title="Memória de cálculo - Piso Dinâmico de Referência",
                            author="Calculadora PDR - proposta em estudo")
    img = logo_anatel()
    iw, ih = img.getSize()
    # Área reservada para a marca à direita; respeita a proporção da marca.
    max_w, max_h = 125, 43
    fator = min(max_w/iw, max_h/ih)
    img_w, img_h = iw*fator, ih*fator
    data = datetime.now(timezone(timedelta(hours=-3))).strftime("%d/%m/%Y")

    def pagina(canvas, documento):
        canvas.saveState()
        canvas.setFillColor(navy)
        canvas.setFont("Helvetica-Bold", 15)
        canvas.drawString(margem, H-38, "MEMÓRIA DE CÁLCULO")
        canvas.setFillColor(muted)
        canvas.setFont("Helvetica", 9)
        canvas.drawString(margem, H-54, "Piso Dinâmico de Referência | Obrigações gerais")
        canvas.drawImage(img, W-margem-img_w, H-23-img_h,
                         width=img_w, height=img_h, mask="auto")
        canvas.setStrokeColor(teal)
        canvas.setLineWidth(1.2)
        canvas.line(margem, H-70, W-margem, H-70)
        canvas.setStrokeColor(faint)
        canvas.setLineWidth(.5)
        canvas.line(margem, 34, W-margem, 34)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(muted)
        canvas.drawString(margem, 22, f"Proposta em estudo  |  {data}  |  Não constitui decisão sancionadora")
        canvas.drawRightString(W-margem, 22, f"Página {documento.page}")
        canvas.restoreState()

    story = []
    if processo.strip():
        story.append(math(f"<b>Processo:</b> {clean(processo)}", "normal"))
    if entidade.strip():
        story.append(math(f"<b>Entidade:</b> {clean(entidade)}", "normal"))
    story.append(p("Referência: Piso Dinâmico de Referência (PDR), proposta de aprimoramento da "
                   "metodologia da Minuta de Resolução Interna SEI nº 15502433.", "small"))

    # 1. Valores de entrada e fundamentações vêm antes do equacionamento.
    story.append(titulo("1. Parâmetros de entrada e justificativas"))
    story.append(table_input(entradas))
    if pendencias:
        story.append(Spacer(1, 8))
        avisos = [math("<b>Ressalvas / pendências de fundamentação</b>", "warning")]
        avisos.extend(p("- " + x, "warning") for x in pendencias)
        # Uma tabela de uma coluna dá destaque sem impedir a quebra de página.
        aviso = LongTable([[a] for a in avisos], colWidths=[largura], hAlign="LEFT",
                          splitByRow=1, splitInRow=1)
        aviso.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), warn_bg),
                                   ("LINEBEFORE", (0, 0), (0, -1), 2, warn),
                                   ("LEFTPADDING", (0, 0), (-1, -1), 9),
                                   ("RIGHTPADDING", (0, 0), (-1, -1), 9),
                                   ("TOPPADDING", (0, 0), (-1, -1), 4),
                                   ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
        story.append(aviso)

    # 2. Fórmulas com índices subscritos, conforme a proposta consolidada.
    formulas = [titulo("2. Fórmulas da metodologia e memória de cálculo")]
    formulas.append(math(
        "V<sub>Ref</sub> = √(ROL anual) ou √(teto de multa grave da Tabela 4, quando aplicável)"))
    formulas.append(math(
        "F<sub>Tempo</sub> = √(n), sendo n = máx(1, meses completos)"))
    formulas.append(math(
        "F<sub>Grav</sub> = 1 (leve), 3 (média) ou 5 (grave)"))
    formulas.append(math(
        "F<sub>Ofensa</sub> = 1 + soma das criticidades aplicáveis (somente infração grave e de alto poder ofensivo)"))
    formulas.append(math(
        "<b>K = V<sub>Ref</sub> × F<sub>Tempo</sub> × F<sub>Grav</sub> × F<sub>Ofensa</sub></b>"))
    formulas.append(math(
        "V<sub>Base</sub> = V<sub>Inicial</sub> + K × F<sub>Desc</sub> "
        "<font size='8.6'>(F<sub>Desc</sub> mensurável; fórmula original)</font>"))
    formulas.append(math(
        "V<sub>PDR</sub> = V<sub>Inicial</sub> + K × R<sub>min</sub>; "
        "V<sub>Base</sub> = V<sub>PDR</sub> "
        "<font size='8.6'>(F<sub>Desc</sub> não mensurável)</font>"))
    formulas.append(math(
        "R<sub>min</sub> = 1/N (unidades equivalentes e individualizáveis), "
        "ou menor proporção objetiva; subsidiariamente, 1/10.000 = 0,0001 = 0,01%."))
    formulas.append(p("A referência mínima é empregada somente quando a extensão da infração "
                   "não pode ser mensurada com segurança; não constitui presunção "
                   "do percentual efetivo de descumprimento.", "small"))
    formulas.append(Spacer(1, 4))
    coef = r.fdesc if r.mensuravel else r.rmin
    nome_coef = "F<sub>Desc</sub>" if r.mensuravel else "R<sub>min</sub>"
    rotulo_coef = "Percentual comprovado" if r.mensuravel else "Referência mínima de intensidade sancionatória"
    calculo = [
        math(f"<b>Aplicação aos dados informados</b>", "normal"),
        math(f"V<sub>Ref</sub> = {clean(num(r.vref, 10))}"),
        math(f"F<sub>Tempo</sub> = √({r.meses_considerados}) = {clean(num(r.ftempo, 10))}; "
             f"F<sub>Grav</sub> = {r.fgrav}; F<sub>Ofensa</sub> = {r.fofensa}"),
        math(f"K = {clean(num(r.vref, 10))} × {clean(num(r.ftempo, 10))} × {r.fgrav} × {r.fofensa} "
             f"= <b>{clean(num(r.k, 10))}</b>"),
        math(f"{nome_coef} = {clean(pct(coef))} ({clean(num(coef, 14))}) "
             f"<font size='8.6'>- {clean(rotulo_coef)}</font>"),
        math(f"Parcela variável = K × {nome_coef} = {clean(brl(r.incremento))}"),
        math(f"V<sub>Base</sub> = {clean(brl(r.vinicial))} + {clean(brl(r.incremento))} "
             f"= <b>{clean(brl(r.vbase))}</b>"),
        p("Fatores exibidos com até dez casas decimais (coeficiente com até catorze). "
          "O cálculo usa os valores sem arredondamento intermediário; a apresentação monetária é em centavos.", "small"),
    ]
    story.append(KeepTogether(formulas + calculo))

    # 3. Resultado: valor inicial, parcela variável e total.
    bloco = [titulo("3. Resultado do cálculo")]
    data_resultado = [
        [math("Valor inicial da multa (V<sub>Inicial</sub>)", "key"), p(brl(r.vinicial), "amount")],
        [math(f"Parcela variável (K × {nome_coef})", "key"), p(brl(r.incremento), "amount")],
        [math("VALOR-BASE TOTAL (V<sub>Base</sub>)", "total_label"), p(brl(r.vbase), "total")],
    ]
    tabela_resultado = Table(data_resultado, colWidths=[largura*.60, largura*.40], hAlign="LEFT")
    tabela_resultado.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 1), bg),
        ("BACKGROUND", (0, 2), (-1, 2), navy),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("LINEBELOW", (0, 0), (-1, 1), .5, faint),
    ]))
    bloco.append(tabela_resultado)
    bloco.append(Spacer(1, 7))
    if not r.mensuravel:
        bloco.append(p("Valor-base original específico: indeterminável sem FDesc. "
                       "O resultado acima corresponde ao PDR, não a uma estimativa do descumprimento.", "small"))
    bloco.append(p(f"Limites de referência: {brl(minimo)} a {brl(maximo)} ({fonte_limites}).", "small"))
    if not minimo <= r.vbase <= maximo:
        bloco.append(p("O valor-base calculado está fora dos limites de referência. "
                       "O enquadramento nos limites deve ocorrer nas etapas posteriores da dosimetria.", "warning"))
    bloco.append(p("O valor-base não inclui circunstâncias agravantes e atenuantes nem a aplicação "
                   "final dos limites mínimos e máximos. O aplicativo não verifica a prova da infração, "
                   "o nexo causal ou o enquadramento jurídico.", "small"))
    story.append(KeepTogether(bloco))
    doc.build(story, onFirstPage=pagina, onLaterPages=pagina)
    return buffer.getvalue()


def app():
    import streamlit as st

    # Streamlit moderno usa width; versões anteriores usam use_container_width.
    versao = tuple(int(x) for x in st.__version__.split(".")[:2])
    largura_ui = {"width": "stretch"} if versao >= (1, 50) else {"use_container_width": True}

    st.set_page_config(page_title="Piso Dinâmico de Referência", page_icon="⚖️",
                       layout="wide", initial_sidebar_state="expanded")
    st.title("Calculadora do Piso Dinâmico de Referência")
    st.caption("Obrigações gerais · Proposta de aprimoramento da Minuta SEI nº 15502433")

    # Barra lateral estritamente informativa: sem links e sem navegação por abas.
    with st.sidebar:
        st.header("Piso Dinâmico de Referência")
        st.write("O PDR permite calcular o valor-base quando a infração está comprovada, "
                 "mas sua extensão não é mensurável com suficiente segurança. "
                 "Nos casos mensuráveis, preserva integralmente a metodologia original.")
        st.latex(r"K=V_{Ref}\times F_{Tempo}\times F_{Grav}\times F_{Ofensa}")
        st.latex(r"V_{Base}=\begin{cases}V_{Inicial}+K\,F_{Desc},&F_{Desc}\text{ mensurável}\\[3pt]"
                 r"V_{Inicial}+K\,R_{min},&F_{Desc}\text{ não mensurável}\end{cases}")
        st.divider()
        st.subheader("Determinação da referência mínima")
        st.markdown("**Critério preferencial:** menor unidade proporcional objetivamente identificável "
                    "a partir das características da obrigação. Para unidades equivalentes e individualizáveis:")
        st.latex(r"R_{min}=\frac{1}{N}")
        st.markdown("**Critério subsidiário:** quando não houver referência mínima objetiva, aplica-se "
                    "a referência uniforme extraída das relações mínimo/máximo das tabelas examinadas.")
        st.latex(r"R_{min}=\frac{1}{10\,000}=0{,}0001=0{,}01\%")
        st.caption("A referência uniforme não varia por porte ou gravidade: tais diferenciações já "
                   "estão incorporadas ao coeficiente angular K.")
        st.divider()
        st.subheader("Condições de aplicação")
        st.markdown(
            "- **Parcial mensurável:** percentual objetivamente apurado.\n"
            "- **Integral ou indivisível:** FDesc = 1, comprovada a infração.\n"
            "- **Não mensurável com referência objetiva:** menor unidade proporcional fundamentada nos autos.\n"
            "- **Não mensurável sem referência objetiva:** referência uniforme de 0,01%, "
            "justificada a impossibilidade de mensuração."
        )
        st.info("O PDR não presume a extensão do descumprimento nem substitui a comprovação da ocorrência da infração. "
                "A calculadora determina apenas o valor-base, antes das agravantes, atenuantes e limites finais.")

    # Identificação facultativa para impressão da memória de cálculo.
    with st.expander("Identificação do relatório (opcional)", expanded=False):
        ident1, ident2 = st.columns(2)
        with ident1:
            processo = st.text_input("Número do processo / referência", key="processo")
        with ident2:
            entidade = st.text_input("Entidade autuada", key="entidade")

    entrada, saida = st.columns([1, 1.05], gap="large")
    pendencias, entradas = [], []
    with entrada:
        st.subheader("1. Enquadramento econômico")
        regime = st.radio("Disponibilidade da ROL anual", [REGIME_ROL, REGIME_T4], key="regime")
        rol = None
        motivo_rol = ""
        nota_vi = ""
        justificativa_porte = ""
        fonte_rol = ""
        if regime == REGIME_ROL:
            rol = st.number_input("ROL anual aplicável (R$)", min_value=0.0, value=31_500_000.0,
                                  step=100_000.0, format="%.2f", key="rol")
            fonte_rol = st.text_input("Fonte / referência da ROL (opcional para simulação)",
                                      key="fonte_rol", placeholder="Ex.: documento contábil, data ou SEI")
            st.caption("Informe a ROL mais recente disponível e pertinente à infração, observada a disciplina do RASA.")
            candidatos = portes_por_rol(rol)
            if len(candidatos) == 2:
                st.warning("O valor informado situa-se em uma lacuna literal entre faixas do Anexo do RASA. "
                           "Selecione e fundamente o enquadramento.")
                porte = st.selectbox("Porte (enquadramento a confirmar)", candidatos,
                                     index=None, key="porte_lacuna")
                justificativa_porte = st.text_area("Fundamentação do enquadramento", key="just_lacuna")
                if porte is None:
                    st.stop()
                if not justificativa_porte.strip():
                    pendencias.append("Fundamentar o enquadramento da ROL na lacuna entre faixas.")
            else:
                porte = candidatos[0]
                justificativa_porte = "Classificação pela ROL anual, conforme as faixas do Anexo do RASA."
            tabela = RASA
            fonte_limites = "Anexo do RASA"
            vref = sqrt(rol)
            origem_vref = "Raiz quadrada da ROL anual"
            if rol == 0:
                st.warning("ROL efetivamente igual a zero implica VRef = 0; não confunda valor zero com informação indisponível.")
                pendencias.append("ROL declarada igual a zero: confirmar que não se trata de indisponibilidade.")
            registrar(entradas, "Regime econômico", regime, "ROL utilizada como parâmetro econômico.")
            registrar(entradas, "ROL anual", brl(rol), fonte_rol or "Fonte documental não informada (simulação).")
            if not fonte_rol.strip():
                pendencias.append("Identificar a fonte documental da ROL utilizada.")
        else:
            tipo = st.selectbox("Natureza / enquadramento", [
                "Entidade empresarial", "Outros (sem fins lucrativos / órgãos públicos)", "Pessoa física / MEI"
            ], key="tipo_entidade")
            if tipo == "Entidade empresarial":
                cnpj = st.radio("Porte constante do CNPJ", ["ME", "EPP", "Demais"], index=2, horizontal=True)
                if cnpj == "ME":
                    porte = "Micro"
                    justificativa_porte = "Porte constante do CNPJ: ME."
                elif cnpj == "EPP":
                    porte = "Pequena"
                    justificativa_porte = "Porte constante do CNPJ: EPP."
                else:
                    setor = st.selectbox("Setor da atividade", ["Comércio e serviços", "Indústria"])
                    empregados = st.number_input("Número de empregados apurado", min_value=0,
                                                 value=100, step=1)
                    limite_emp = 100 if setor == "Comércio e serviços" else 500
                    porte = "Grande" if empregados >= limite_emp else "Média"
                    justificativa_porte = f"CNPJ: Demais; {setor}; {empregados} empregados (Tabela 2 da minuta)."
                    st.caption("Observe a notificação prevista no item 4.3.3.5 da minuta.")
            else:
                porte = "Outros" if tipo.startswith("Outros") else "Pessoa física / MEI"
                justificativa_porte = tipo
            motivo_rol = st.text_area("Motivo da indisponibilidade / inaplicabilidade da ROL",
                                      key="motivo_rol", placeholder="Registros consultados ou razão da inaplicabilidade")
            detalhe_porte = st.text_input("Referência documental do enquadramento (opcional)", key="detalhe_porte")
            if detalhe_porte.strip():
                justificativa_porte += "; " + detalhe_porte.strip()
            if not motivo_rol.strip():
                pendencias.append("Justificar a indisponibilidade ou inaplicabilidade da ROL.")
            tabela = TABELA4
            fonte_limites = "Tabela 4 da minuta"
            teto_grave = TABELA4[porte][2][1]
            vref = sqrt(teto_grave)
            origem_vref = f"Raiz quadrada do teto de multa grave da Tabela 4 ({brl(teto_grave)})"
            registrar(entradas, "Regime econômico", regime, motivo_rol or "Não informada (simulação).")
            registrar(entradas, "Natureza da entidade", tipo, justificativa_porte)
            if porte == "Pessoa física / MEI":
                ressalva_pf = ("Para pessoa física/MEI, a simulação estende o critério de VRef da Tabela 4; "
                               "o item 4.3 não disciplina expressamente o VRef dessa categoria.")
                st.warning(ressalva_pf)
                pendencias.append(ressalva_pf)
        st.markdown(f"**Porte apurado:** {porte}")
        registrar(entradas, "Porte econômico", porte, justificativa_porte)
        registrar(entradas, "VRef", num(vref, 10), origem_vref)

        st.subheader("2. Gravidade e ofensividade")
        gravidade = st.selectbox("Gradação da infração", list(GRAVIDADES), index=2)
        just_grav = st.text_area("Fundamentação da gradação (opcional para simulação)",
                                key="just_grav", placeholder="Circunstâncias do caso e enquadramento no RASA")
        st.caption(f"FGrav = {GRAVIDADES[gravidade]} · A gradação deve estar fundamentada conforme o RASA.")
        minimo, maximo = limites(tabela, porte, gravidade)

        if regime == REGIME_ROL:
            vinicial = minimo
            fonte_vi = "Anexo do RASA"
        elif porte == "Grande":
            escolha_vi = st.radio("Origem do VInicial", [
                "Anexo do RASA — leitura literal do item 4.2.2",
                "Tabela 4 — cenário alternativo de simulação"
            ], key="vi_grande")
            vinicial = RASA[porte][INDICE[gravidade]][0] if escolha_vi.startswith("Anexo") else minimo
            fonte_vi = escolha_vi
            nota_vi = ("O item 4.2.2 remete ao Anexo do RASA, mas os limites substitutivos de grande porte "
                       "na Tabela 4 são diferentes. A escolha não altera VRef nem os limites finais.")
            st.warning(nota_vi)
        elif porte == "Outros":
            vinicial = minimo
            fonte_vi = "Tabela 4 — hipótese de operacionalização para Outros"
            nota_vi = "Sem grupo específico no Anexo do RASA, usa-se o mínimo da Tabela 4 como hipótese de simulação de VInicial."
            st.info(nota_vi)
        else:
            vinicial = minimo
            fonte_vi = "Tabela 4; mínimo coincidente com o grupo correspondente do RASA"

        st.markdown(f"**VInicial tabelado: {brl(vinicial)}**")
        motivo_vi = ""
        fonte_vi_tabelado = fonte_vi
        vi_tabelado = vinicial
        with st.expander("Simulação com VInicial informado manualmente"):
            override = st.checkbox("Substituir o VInicial tabelado", key="vi_manual")
            if override:
                vinicial = st.number_input("VInicial da simulação (R$)", min_value=0.0,
                                            value=float(vinicial), step=100.0, format="%.2f", key="vi_valor")
                motivo_vi = st.text_area("Justificativa da substituição", key="vi_motivo")
                fonte_vi = "Valor manual — apenas simulação"
                pendencias.append("VInicial foi alterado manualmente: resultado é apenas cenário de simulação.")
                if not motivo_vi.strip():
                    pendencias.append("Informar a justificativa da substituição manual de VInicial.")

        registrar(entradas, "Gradação da infração", f"{gravidade} (FGrav = {GRAVIDADES[gravidade]})",
                  just_grav or "Gradação indicada pelo usuário; fundamentação não informada (simulação).")
        if not just_grav.strip():
            pendencias.append("Fundamentar a gradação atribuída à infração.")
        just_vi = f"Fonte: {fonte_vi}."
        if override:
            just_vi += f" Valor tabelado: {brl(vi_tabelado)} ({fonte_vi_tabelado})."
            just_vi += " Justificativa: " + (motivo_vi.strip() or "Não informada.")
        if nota_vi:
            just_vi += " " + nota_vi
        registrar(entradas, "VInicial", brl(vinicial), just_vi)

        alto = False
        criterios = []
        just_ofensa = ""
        if gravidade == "Grave":
            alto = st.checkbox("Infração de alto poder ofensivo", key="alto")
            if alto:
                st.caption("Selecione as características comprovadas. Os graus abaixo são os fixados pela Tabela 1.")
                for letra, (peso, descricao) in CRITICIDADES.items():
                    if st.checkbox(f"{letra}) {descricao} — grau {peso}", key=f"criterio_{letra}"):
                        criterios.append(letra)
                just_ofensa = st.text_area("Fundamentação das criticidades selecionadas",
                                           key="just_ofensa",
                                           placeholder="Descreva os elementos comprobatórios e referências nos autos.")
                if not criterios:
                    st.warning("Nenhuma característica selecionada: FOfensa permanece igual a 1.")
                    pendencias.append("Alto poder ofensivo indicado sem característica selecionada; FOfensa mantido em 1.")
                elif not just_ofensa.strip():
                    pendencias.append("Fundamentar as criticidades selecionadas.")
        fo = grau_ofensa(gravidade, alto, criterios)
        st.markdown(f"**FOfensa = {fo}**" + (" (1 + " + " + ".join(str(CRITICIDADES[c][0]) for c in criterios) + ")"
                                             if criterios else ""))
        texto_ofensa = "\n".join(f"{c}) {CRITICIDADES[c][1]} — grau {CRITICIDADES[c][0]}"
                                  for c in criterios)
        criterio_ofensa = ("Grave e de alto poder ofensivo." if alto else
                           "Sem majoração: não caracterizada a hipótese de aplicação do fator de ofensa.")
        if texto_ofensa:
            criterio_ofensa += "\n" + texto_ofensa
        if alto and just_ofensa.strip():
            criterio_ofensa += "\nFundamentação: " + just_ofensa.strip()
        elif alto:
            criterio_ofensa += "\nFundamentação não informada."
        registrar(entradas, "Ofensividade / criticidades", f"FOfensa = {fo}", criterio_ofensa)

        st.subheader("3. Duração da infração")
        tempo_conhecido = st.checkbox("Duração identificada", value=True, key="tempo_conhecido")
        meses = st.number_input("Meses completos de descumprimento", min_value=0, value=1,
                                step=1, key="meses") if tempo_conhecido else 0
        just_tempo = st.text_area("Referência do período / justificativa (opcional para simulação)",
                                  key="just_tempo",
                                  placeholder="Datas, diligências, ou motivo da ausência de informação.")
        st.caption("Item 4.2.5 e exemplos da minuta: meses completos; mínimo 1, inclusive quando não há informação de duração.")
        st.markdown(f"**FTempo = √{max(1, meses)} = {num(sqrt(max(1, meses)))}**")
        texto_tempo = (f"{meses} meses completos; n = {max(1, meses)}" if tempo_conhecido else
                       "Duração não identificada; n = 1")
        criterio_tempo = "Contagem de meses completos, observado o mínimo de um mês."
        if just_tempo.strip():
            criterio_tempo += " " + just_tempo.strip()
        elif not tempo_conhecido:
            criterio_tempo += " Motivo da ausência de informação não informado."
            pendencias.append("Justificar a ausência de informação sobre a duração.")
        registrar(entradas, "Duração da infração", texto_tempo, criterio_tempo)

        st.subheader("4. Extensão do descumprimento")
        st.caption("A ocorrência da infração deve estar comprovada. Havendo verificações sucessivas, "
                   "utilize o percentual mais recente associado ao período correspondente.")
        modo = st.radio("Situação apurada", [MENSURAVEL, INTEGRAL, NAO_MENSURAVEL], key="modo")
        d = rm = None
        motivo_desc = ""
        ev_infracao = st.text_area("Comprovação da ocorrência da infração (opcional para simulação)",
                                    key=f"ev_{modo}", placeholder="Informe os documentos ou elementos probatórios.")
        registrar(entradas, "Hipótese de descumprimento", modo, ev_infracao or
                  "Elementos probatórios não informados (simulação).")
        if not ev_infracao.strip():
            pendencias.append("Inserir referência aos elementos comprobatórios da ocorrência da infração.")

        if modo == MENSURAVEL:
            modo_med = st.radio("Método de mensuração", ["Percentual comprovado", "Contagem de unidades equivalentes"],
                                 key="modo_med")
            if modo_med == "Percentual comprovado":
                perc = st.number_input("Percentual de descumprimento (%)", min_value=0.0,
                                        max_value=100.0, value=50.0, step=0.01,
                                        format="%.8f", key="fdesc_pct")
                d = perc/100.0
                motivo_desc = "Percentual objetivamente apurado informado pelo usuário."
            else:
                n = st.number_input("Total de unidades exigidas", min_value=1, value=100, step=1, key="n_med")
                nd = st.number_input("Unidades efetivamente descumpridas", min_value=0, value=50,
                                     step=1, key="nd_med")
                if nd > n:
                    st.error("O número de unidades descumpridas não pode superar o universo da obrigação.")
                    st.stop()
                d = desc_por_unidades(n, nd)
                motivo_desc = f"{nd} de {n} unidades equivalentes (quociente de descumprimento)."
            just_med = st.text_area("Fundamentação da mensuração (opcional para simulação)",
                                    key="ev_med", placeholder="Elementos objetivos, universo e apuração do percentual.")
            if just_med.strip():
                motivo_desc += "\n" + just_med.strip()
            else:
                pendencias.append("Referenciar a fundamentação da mensuração do percentual informado.")
            st.markdown(f"**FDesc = {pct(d)} ({num(d, 14)})**")
            if d == 0:
                st.warning("FDesc igual a zero não demonstra descumprimento. Resultado apenas matemático.")
                pendencias.append("FDesc igual a zero: resultado matemático, não constitui fundamento para multar.")
            registrar(entradas, "FDesc", f"{pct(d)} ({num(d, 14)})", motivo_desc)
            registrar(entradas, "Rmin", "Não se aplica", "A fórmula original é integralmente preservada.")
        elif modo == INTEGRAL:
            d = 1.0
            st.success("FDesc = 100% (1). Preserva-se o cálculo original.")
            just_integral = st.text_area("Fundamentação do descumprimento integral ou da indivisibilidade",
                                         key="ev_integral",
                                         placeholder="Comprovação da integralidade ou da natureza indivisível.")
            motivo_desc = "Descumprimento integral comprovado ou obrigação indivisível descumprida (item 4.2.4.1)."
            if just_integral.strip():
                motivo_desc += "\n" + just_integral.strip()
            else:
                pendencias.append("Fundamentar a integralidade do descumprimento ou a indivisibilidade da obrigação.")
            registrar(entradas, "FDesc", "100% (1)", motivo_desc)
            registrar(entradas, "Rmin", "Não se aplica", "A fórmula original é integralmente preservada.")
        else:
            st.info("FDesc permanece indeterminado. O Rmin é referência de intensidade sancionatória, não percentual presumido.")
            imposs = st.text_area("Justificativa da impossibilidade de mensurar o FDesc",
                                   key="imposs_med", placeholder="Diligências realizadas, indisponibilidade de dados ou limitações.")
            registrar(entradas, "FDesc", "Não mensurável", imposs or "Justificativa não informada.")
            if not imposs.strip():
                pendencias.append("Justificar a impossibilidade de mensurar o FDesc.")
            metodo_rmin = st.radio("Referência mínima disponível", [
                METODO_UNIDADES, METODO_PROPORCAO, METODO_UNIFORME
            ], index=None, key="rmin_modo")
            if metodo_rmin is None:
                st.info("Selecione a referência mínima objetiva, se disponível; caso contrário, o critério subsidiário.")
                st.stop()
            if metodo_rmin == METODO_UNIDADES:
                n_rmin = st.number_input("Universo de unidades equivalentes e individualizáveis", min_value=1,
                                          value=100, step=1, key="n_rmin")
                rm = rmin_por_unidades(n_rmin)
                motivo_desc = f"Menor unidade proporcional: Rmin = 1/{n_rmin}."
                if n_rmin == 1:
                    st.warning("Se a obrigação for indivisível e seu descumprimento estiver comprovado, selecione a hipótese integral.")
                    pendencias.append("Rmin = 1: verificar se o enquadramento correto é descumprimento integral/indivisível.")
                fundamento_rmin = st.text_area("Fundamentação do universo e da equivalência das unidades",
                                               key="fund_rmin_unidades")
            elif metodo_rmin == METODO_PROPORCAO:
                p_rmin = st.number_input("Menor proporção objetivamente identificável (%)", min_value=0.0,
                                          max_value=100.0, value=0.01, step=0.01,
                                          format="%.10f", key="rmin_obj_pct")
                if p_rmin <= 0:
                    st.error("A referência objetiva deve ser estritamente positiva.")
                    st.stop()
                rm = p_rmin/100.0
                motivo_desc = "Menor proporção de descumprimento objetivamente identificável a partir da obrigação."
                fundamento_rmin = st.text_area("Fundamentação da menor proporção objetiva",
                                               key="fund_rmin_prop")
                if rm == 1:
                    st.warning("Rmin = 100%: verifique se a obrigação é indivisível ou o descumprimento integral.")
                    pendencias.append("Rmin = 1: verificar se o enquadramento correto é integral/indivisível.")
            else:
                rm = RMIN_UNIFORME
                motivo_desc = ("Referência uniforme subsidiária: 1/10.000 = 0,0001 = 0,01%. "
                               "Menor razão mínimo/máximo para a mesma combinação de porte e gravidade "
                               "nas tabelas examinadas.")
                fundamento_rmin = st.text_area("Justificativa da inexistência de referência mínima objetiva",
                                               key="fund_rmin_uniforme")
            if not fundamento_rmin.strip():
                pendencias.append("Fundamentar a referência mínima objetiva ou justificar a referência uniforme subsidiária.")
            else:
                motivo_desc += "\n" + fundamento_rmin.strip()
            st.markdown(f"**Rmin = {pct(rm)} ({num(rm, 14)})**")
            registrar(entradas, "Rmin", f"{pct(rm)} ({num(rm, 14)})", motivo_desc)
            if pendencias:
                st.caption("As pendências de fundamentação serão identificadas no relatório de simulação.")

        try:
            resultado = calcular(vinicial, vref, meses, gravidade, fo, fdesc=d, rmin=rm)
        except ValueError as erro:
            st.error(str(erro))
            st.stop()

    # Tela única: o resultado acompanha a atualização dos campos.
    with saida:
        st.subheader("Resultado")
        st.caption("Valor-base, antes das circunstâncias agravantes e atenuantes e da aplicação final dos limites.")
        st.metric("Valor-base total (VBase)", brl(resultado.vbase))
        a, b = st.columns(2)
        a.metric("VInicial", brl(resultado.vinicial))
        b.metric("Parcela variável", brl(resultado.incremento))
        if resultado.mensuravel:
            st.success("Resultado idêntico ao da fórmula original.")
            st.latex(r"V_{Base}=V_{Inicial}+K\times F_{Desc}")
        else:
            st.info("Piso Dinâmico de Referência. O valor-base original específico é indeterminável sem FDesc.")
            st.latex(r"V_{Base}=V_{Inicial}+K\times R_{min}")
        st.latex(rf"K={resultado.vref:.8g}\times {resultado.ftempo:.8g}\times "
                 rf"{resultado.fgrav}\times {resultado.fofensa}")

        st.markdown("#### Memória de cálculo")
        regs = [
            ("Regime econômico", regime),
            ("Porte", porte),
            ("ROL anual", brl(rol) if rol is not None else "Indisponível ou inaplicável"),
            ("VInicial", brl(resultado.vinicial)),
            ("VRef", num(resultado.vref, 10)),
            ("FTempo", num(resultado.ftempo, 10)),
            ("FGrav", str(resultado.fgrav)),
            ("FOfensa", str(resultado.fofensa)),
            ("K = VRef × FTempo × FGrav × FOfensa", num(resultado.k, 10)),
            ("FDesc", pct(d) if d is not None else "Não mensurável"),
            ("Rmin", pct(rm) if rm is not None else "Não se aplica"),
            ("Parcela variável", brl(resultado.incremento)),
            ("VBase", brl(resultado.vbase)),
        ]
        st.dataframe([{"Parâmetro": k, "Valor": v} for k, v in regs],
                     hide_index=True, **largura_ui)
        with st.expander("Parâmetros e justificativas do relatório"):
            st.dataframe([{"Parâmetro": k, "Valor": v, "Justificativa / critério": j}
                          for k, v, j in entradas], hide_index=True, **largura_ui)

        st.markdown("#### Limites de referência")
        st.caption(f"Fonte: {fonte_limites}.")
        c1, c2 = st.columns(2)
        c1.metric("Mínimo", brl(minimo))
        c2.metric("Máximo", brl(maximo))
        if not minimo <= resultado.vbase <= maximo:
            st.warning("O valor-base está fora dos limites. O ajuste final deve ocorrer após agravantes e atenuantes.")
        else:
            st.caption("Valor-base dentro dos limites, antes das etapas posteriores da dosimetria.")

        st.divider()
        st.markdown("#### Relatório da memória de cálculo")
        if pendencias:
            with st.expander("Ressalvas / pendências de fundamentação"):
                for item in pendencias:
                    st.write("• " + item)
            st.caption("O relatório identifica as pendências e permanece destinado à simulação.")
        try:
            pdf = gerar_relatorio_pdf(
                resultado, entradas, fonte_limites=fonte_limites,
                minimo=minimo, maximo=maximo, pendencias=pendencias,
                processo=processo, entidade=entidade
            )
            st.download_button("Gerar relatório em PDF", data=pdf,
                               file_name="relatorio_calculo_PDR.pdf",
                               mime="application/pdf", type="primary",
                               key="baixar_pdf", **largura_ui)
        except ImportError:
            st.error("Para gerar o PDF, instale o ReportLab: python -m pip install reportlab")
        except (OSError, ValueError) as exc:
            st.error(f"Não foi possível gerar o relatório PDF: {exc}")
        st.download_button("Exportar memória de cálculo (CSV)",
                           exportar_memoria_csv(entradas, resultado, fonte_limites, minimo, maximo),
                           file_name="memoria_calculo_PDR.csv", mime="text/csv",
                           key="baixar_csv", **largura_ui)
        st.caption("O grupo 7 do RASA (administradores ou controladores) não integra esta calculadora. "
                   "O relatório não substitui a instrução processual nem a decisão sancionadora.")


class TestePDR(unittest.TestCase):
    def test_quatro_exemplos(self):
        for i, esperado, r, p in resultados_exemplos():
            with self.subTest(exemplo=i):
                self.assertAlmostEqual(r.vbase, esperado, places=2)
                self.assertEqual(r.original, r.vbase)
                self.assertIsNone(p.original)
                self.assertAlmostEqual(p.vbase, r.vinicial + r.k * RMIN_UNIFORME)

    def test_preservacao_em_toda_faixa(self):
        for g in GRAVIDADES:
            for d in (0, 0.0000001, 0.00005, 0.0001, .01, .5, 1):
                for rol in (1_000, 1e6, 1e8, 1e10):
                    for meses in (0, 1, 7, 100):
                        for fo in ((1,4,19) if g == "Grave" else (1,)):
                            r = calcular(2500,sqrt(rol),meses,g,fo,fdesc=d)
                            self.assertAlmostEqual(r.vbase, 2500+sqrt(rol)*GRAVIDADES[g]*d*sqrt(max(1,meses))*fo,
                                                   delta=1e-6)
    def test_rmin_objetivo_uniforme(self):
        p=calcular(2500,10000,1,"Média",1,rmin=rmin_por_unidades(100))
        self.assertEqual(p.vbase,2800)
        q=calcular(2500,10000,1,"Média",1,rmin=RMIN_UNIFORME)
        self.assertEqual(q.vbase,2503)
        self.assertIsNone(q.fdesc)
        self.assertEqual(desc_por_unidades(100,27),.27)
        self.assertLess(calcular(2500,10000,1,"Média",1,fdesc=.00005).vbase,q.vbase)
    def test_monotonicidade(self):
        a=calcular(2500,10000,1,"Leve",1,rmin=RMIN_UNIFORME)
        b=calcular(2500,10000,1,"Média",1,rmin=RMIN_UNIFORME)
        c=calcular(2500,10000,1,"Grave",1,rmin=RMIN_UNIFORME)
        self.assertTrue(a.vbase < b.vbase < c.vbase)
        for r in (calcular(2500,20000,1,"Leve",1,rmin=RMIN_UNIFORME),
                  calcular(2500,10000,4,"Leve",1,rmin=RMIN_UNIFORME)):
            self.assertGreater(r.vbase,a.vbase)
    def test_validacao(self):
        for kwargs in ({}, {"fdesc":.5,"rmin":.01}, {"rmin":0}, {"fdesc":1.2}, {"fdesc":-1}):
            with self.assertRaises(ValueError):
                calcular(2500,10000,1,"Grave",1,**kwargs)
        with self.assertRaises(ValueError): calcular(2500,10000,1,"Média",4,fdesc=.5)
        with self.assertRaises(ValueError): grau_ofensa("Grave",True,("e","e"))
        with self.assertRaises(ValueError): desc_por_unidades(50,51)
        with self.assertRaises(ValueError): rmin_por_unidades(0)
        self.assertEqual(grau_ofensa("Grave",True,tuple(CRITICIDADES)),19)
    def test_enquadramento(self):
        self.assertEqual(portes_por_rol(31_500_000),("Média",))
        self.assertEqual(portes_por_rol(2_000_000_000),("Média-grande","Grande"))
        self.assertEqual(portes_por_rol(1_199_999.50),("Micro","Pequena"))
        self.assertEqual(portes_por_rol(1_200_000),("Pequena",))
        self.assertEqual(portes_por_rol(2_000_000_000.01),("Grande",))
        self.assertEqual(TABELA4["Grande"][2],(3000,30_000_000))
        self.assertEqual(min(lo/hi for tab in (RASA,TABELA4) for vals in tab.values() for lo,hi in vals),RMIN_UNIFORME)


    def test_k_conforme_documento(self):
        r = calcular(2500, 1000, 7, "Grave", 4, fdesc=.27)
        self.assertAlmostEqual(r.k, 1000 * sqrt(7) * 5 * 4)
        self.assertAlmostEqual(r.incremento, r.k * .27)
        self.assertIsNone(r.rmin)

    def test_pdf(self):
        try:
            import reportlab
        except ImportError:
            self.skipTest("ReportLab não instalado.")
        for r in (calcular(2500, 10000, 1, "Média", 1, fdesc=.2),
                  calcular(2500, 10000, 1, "Média", 1, rmin=RMIN_UNIFORME)):
            entradas = [("Porte econômico", "Média", "ROL & critérios <documentais>"),
                        ("Hipótese", "Mensurável" if r.mensuravel else "Não mensurável",
                         "Justificativa de teste"),
                        ("FDesc", pct(r.fdesc) if r.mensuravel else "Não mensurável",
                         "Documentação processual")]
            pdf = gerar_relatorio_pdf(r, entradas, fonte_limites="Anexo do RASA",
                                       minimo=1250, maximo=6_250_000)
            self.assertTrue(pdf.startswith(b"%PDF-"))
            self.assertGreater(len(pdf), 5000)


if __name__ == "__main__":
    if "--test" in sys.argv[1:]:
        unittest.main(argv=[sys.argv[0]], verbosity=2)
    else:
        app()

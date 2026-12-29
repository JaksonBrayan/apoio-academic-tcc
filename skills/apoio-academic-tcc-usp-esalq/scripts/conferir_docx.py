#!/usr/bin/env python3
"""Conferencia deterministica de um .docx contra as normas do MBA USP/ESALQ.

Le o documento do aluno, aplica apenas as regras com tipo Deterministica de
references/regras.json e grava uma copia do documento com um comentario nativo
do Word em cada problema. O texto de cada comentario e o campo comentario da
regra, sem alteracao. Imprime um relatorio com os achados e com as regras que
nao puderam ser conferidas no .docx.

Uso
    python conferir_docx.py trabalho.docx --etapa final
    python conferir_docx.py trabalho.docx --etapa projeto --saida revisado.docx --json

Etapas aceitas: projeto, preliminar, final.
Dependencia: python-docx 1.2 ou superior (pip install "python-docx>=1.2").
Nada e enviado para fora da maquina. O script so le e grava arquivos locais.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

try:
    import docx
    from docx.document import Document as _DocCls
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.shared import Emu, Pt
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except ImportError:  # pragma: no cover
    sys.exit("python-docx nao esta instalado. Rode: pip install \"python-docx>=1.2\"")

TEM_COMENTARIO = hasattr(_DocCls, "add_comment")  # python-docx 1.2 ou superior

AUTOR = "Apoio Academic"
INICIAIS = "AA"
ASSINATURA = "Apoio Academic | apoioacademic.com.br"
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

CM = 360000  # EMU por centimetro
A4_W, A4_H = 21.0 * CM, 29.7 * CM
TOL_PAGINA = 0.2 * CM
MARGEM = 2.5 * CM
TOL_MARGEM = 0.05 * CM
RECUO = 1.25 * CM
TOL_RECUO = 0.05 * CM

MESES_ABREV = "jan|fev|mar|abr|jun|jul|ago|set|out|nov|dez"
MESES_EXT = "janeiro|fevereiro|março|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro"
STOP = set("a o as os de da do das dos e em no na nos nas um uma para por com sem sobre entre ao aos à às pelo pela pelos pelas sua seu suas seus que".split())
PAISES_EN = {"usa", "us", "uk", "brazil", "united states", "united kingdom", "england", "eua"}
ROMANOS = re.compile(r"^(?=[MDCLXVI])M*(C[MD]|D?C{0,3})(X[CL]|L?X{0,3})(I[XV]|V?I{0,3})$")

# ---------------------------------------------------------------------------
# Titulos de secao previstos (deteccao.json, elemento Titulo de secao) e
# lista fechada por etapa (regra R160, templates oficiais da etapa).
TITULOS = {
    "introducao": "INTRO", "consideracoes iniciais": "INTRO",
    "objetivo": "OBJETIVO", "objetivos": "OBJETIVO",
    "metodologia": "METODO", "material e metodos": "METODO", "materiais e metodos": "METODO",
    "metodologia ou material e metodos": "METODO",
    "implementacao de algoritmo de machine learning": "METODO",
    "implementacao de algoritmos de machine learning": "METODO",
    "implementacao de algoritmo(s) de machine learning": "METODO",
    "resultados e discussao": "RESULT", "resultados preliminares": "RESULT", "resultados": "RESULT",
    "resultados esperados": "RESESP",
    "cronograma de atividades": "CRONO", "cronograma": "CRONO",
    "conclusao": "CONCL", "conclusoes": "CONCL", "conclusao(oes)": "CONCL",
    "consideracoes finais": "CONCL", "conclusao(oes) ou consideracoes finais": "CONCL",
    "conclusao ou consideracoes finais": "CONCL",
    "agradecimento": "AGRAD", "agradecimentos": "AGRAD",
    "referencias": "REF", "referencias bibliograficas": "REF",
}
ROTULOS_RESUMO = {"resumo": "pt", "sumario executivo": "pt", "resumo (ou sumario executivo)": "pt",
                  "abstract": "tr", "resumen": "tr", "executive summary": "tr", "sumario ejecutivo": "tr"}
PREVISTOS = {
    "projeto": {"INTRO", "OBJETIVO", "METODO", "RESESP", "CRONO", "REF", "APEND"},
    "preliminar": {"INTRO", "METODO", "RESULT", "CONCL", "AGRAD", "REF", "APEND"},
    "final": {"INTRO", "METODO", "RESULT", "CONCL", "AGRAD", "REF", "APEND"},
}
VEDADOS = re.compile(r"^(problema( de pesquisa)?|justificativa|objetivos? (geral|especificos?)|"
                     r"referencial teorico|revisao (de|da) literatura|fundamentacao teorica|hipoteses?)$")
SECOES_TEXTUAIS = {"INTRO", "OBJETIVO", "METODO", "RESULT", "RESESP", "CONCL", "AGRAD", "APEND"}

# Trechos de instrucao dos templates oficiais (regras R071 e R142).
MARCADORES_TEMPLATE = [
    "atenção: antes de enviar o arquivo", "remova todas as instruções originais",
    "o resumo é uma descrição geral do trabalho", "inserir até cinco palavras",
    "nome completo aluno", "nome completo orientador", "nome@email.com", "00000-000",
    "nome da empresa ou instituição (opcional)", "título do trabalho de conclusão de curso",
    "título do projeto de pesquisa", "título em inglês ou espanhol (opcional)",
    "abstract ou resumen (opcional)", "keywords ou palabras clave: (opcional)",
    "agradecimento (opcional", "apêndice ou anexo (opcional)",
    "o título da seção", "neste tópico deve", "nos resultados esperados deve ser feita",
    "o cronograma de atividades é o planejamento", "o objetivo é o que se pretende alcançar",
    "o projeto de pesquisa deve ser redigido seguindo", "este tópico deve ser redigido",
    "os tccs dos cursos de especialização usp/esalq devem apresentar",
    "o título deve expressar de forma concisa",
]
CAMPOS_PROJETO = ("aluno(a):", "orientador(a):", "curso:")


def sem_acento(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def norm(s: str) -> str:
    s = sem_acento(s).lower().strip()
    s = re.sub(r"\s+", " ", s)
    return s.strip(" .:;")


def norm_titulo(s: str) -> str:
    n = norm(s)
    n2 = re.sub(r"\s*\([^)]*opcional[^)]*\)", "", n).strip()
    return n2


def palavras(s: str) -> list[str]:
    return re.findall(r"[0-9A-Za-zÀ-ÿ]+(?:[-'’][0-9A-Za-zÀ-ÿ]+)*", s)


def trecho(s: str, n: int = 70) -> str:
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[: n - 3] + "..."


# ---------------------------------------------------------------------------
# Resolucao de formatacao efetiva (paragrafo, estilos, docDefaults, tema).
class Formatos:
    def __init__(self, doc):
        self.doc = doc
        st = doc.styles.element
        dd = st.find(qn("w:docDefaults"))
        self.def_rpr = dd.find(qn("w:rPrDefault") + "/" + qn("w:rPr")) if dd is not None else None
        self.def_ppr = dd.find(qn("w:pPrDefault") + "/" + qn("w:pPr")) if dd is not None else None
        self.tema = self._fontes_tema()

    def _fontes_tema(self):
        fontes = {}
        try:
            for rel in self.doc.part.rels.values():
                if rel.reltype.endswith("/theme"):
                    from lxml import etree
                    root = etree.fromstring(rel.target_part.blob)
                    for chave, tag in (("major", "majorFont"), ("minor", "minorFont")):
                        el = root.find(f".//{{{NS_A}}}{tag}/{{{NS_A}}}latin")
                        if el is not None:
                            fontes[chave] = el.get("typeface")
        except Exception:
            pass
        return fontes

    @staticmethod
    def _cadeia_estilo(style):
        while style is not None:
            yield style
            style = style.base_style

    def _rfonts_nome(self, rfonts):
        if rfonts is None:
            return None
        nome = rfonts.get(qn("w:ascii"))
        if nome:
            return nome
        tema = rfonts.get(qn("w:asciiTheme"))
        if tema:
            return self.tema.get("major" if "major" in tema.lower() else "minor")
        return None

    def fonte_run(self, run, par):
        if run.font.name:
            return run.font.name
        rpr = run._r.rPr
        if rpr is not None:
            n = self._rfonts_nome(rpr.find(qn("w:rFonts")))
            if n:
                return n
        estilos = []
        if run.style is not None and run.style.name != "Default Paragraph Font":
            estilos += list(self._cadeia_estilo(run.style))
        if par is not None and par.style is not None:
            estilos += list(self._cadeia_estilo(par.style))
        for s in estilos:
            if s.font.name:
                return s.font.name
            el = s.element.rPr
            if el is not None:
                n = self._rfonts_nome(el.find(qn("w:rFonts")))
                if n:
                    return n
        if self.def_rpr is not None:
            return self._rfonts_nome(self.def_rpr.find(qn("w:rFonts")))
        return None

    def tamanho_run(self, run, par):
        if run.font.size:
            return run.font.size.pt
        estilos = []
        if run.style is not None and run.style.name != "Default Paragraph Font":
            estilos += list(self._cadeia_estilo(run.style))
        if par is not None and par.style is not None:
            estilos += list(self._cadeia_estilo(par.style))
        for s in estilos:
            if s.font.size:
                return s.font.size.pt
        if self.def_rpr is not None:
            sz = self.def_rpr.find(qn("w:sz"))
            if sz is not None:
                return int(sz.get(qn("w:val"))) / 2
        return 10.0

    def negrito_run(self, run, par):
        if run.bold is not None:
            return run.bold
        estilos = []
        if run.style is not None and run.style.name != "Default Paragraph Font":
            estilos += list(self._cadeia_estilo(run.style))
        if par is not None and par.style is not None:
            estilos += list(self._cadeia_estilo(par.style))
        for s in estilos:
            if s.font.bold is not None:
                return s.font.bold
        return False

    def italico_run(self, run, par):
        if run.italic is not None:
            return run.italic
        if par is not None and par.style is not None:
            for s in self._cadeia_estilo(par.style):
                if s.font.italic is not None:
                    return s.font.italic
        return False

    @staticmethod
    def cor_run(run):
        try:
            cor = run.font.color
            if cor is not None and cor.type is not None and cor.rgb is not None:
                return str(cor.rgb)
        except Exception:
            pass
        return None

    def _pf_cadeia(self, par):
        yield par.paragraph_format
        if par.style is not None:
            for s in self._cadeia_estilo(par.style):
                yield s.paragraph_format

    def alinhamento(self, par):
        for pf in self._pf_cadeia(par):
            if pf.alignment is not None:
                return pf.alignment
        if self.def_ppr is not None:
            jc = self.def_ppr.find(qn("w:jc"))
            if jc is not None:
                v = jc.get(qn("w:val"))
                return {"both": WD_ALIGN_PARAGRAPH.JUSTIFY, "center": WD_ALIGN_PARAGRAPH.CENTER,
                        "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(v, WD_ALIGN_PARAGRAPH.LEFT)
        return WD_ALIGN_PARAGRAPH.LEFT

    def recuo_primeira(self, par):
        for pf in self._pf_cadeia(par):
            if pf.first_line_indent is not None:
                return int(pf.first_line_indent)
        if self.def_ppr is not None:
            ind = self.def_ppr.find(qn("w:ind"))
            if ind is not None:
                fl = ind.get(qn("w:firstLine"))
                hg = ind.get(qn("w:hanging"))
                if fl:
                    return int(fl) * 635
                if hg:
                    return -int(hg) * 635
        return 0

    def entrelinhas(self, par):
        """Devolve o multiplo de entrelinhas (1.0, 1.5) ou None quando exato/minimo."""
        for pf in self._pf_cadeia(par):
            if pf.line_spacing is not None:
                regra = pf.line_spacing_rule
                if isinstance(pf.line_spacing, float) or regra in (WD_LINE_SPACING.SINGLE, WD_LINE_SPACING.ONE_POINT_FIVE,
                                                                   WD_LINE_SPACING.DOUBLE, WD_LINE_SPACING.MULTIPLE):
                    try:
                        return float(pf.line_spacing)
                    except Exception:
                        return None
                return None
        if self.def_ppr is not None:
            sp = self.def_ppr.find(qn("w:spacing"))
            if sp is not None and sp.get(qn("w:line")):
                regra = sp.get(qn("w:lineRule"), "auto")
                if regra == "auto":
                    return int(sp.get(qn("w:line"))) / 240
                return None
        return 1.0

    def espaco(self, par, qual):
        for pf in self._pf_cadeia(par):
            v = getattr(pf, qual)
            if v is not None:
                return int(v)
        if self.def_ppr is not None:
            sp = self.def_ppr.find(qn("w:spacing"))
            if sp is not None:
                v = sp.get(qn("w:before" if qual == "space_before" else "w:after"))
                if v:
                    return int(v) * 635
        return 0


# ---------------------------------------------------------------------------
class Bloco:
    def __init__(self, idx, obj):
        self.idx = idx
        self.obj = obj
        self.tabela = isinstance(obj, Table)
        self.texto = "" if self.tabela else obj.text.strip()
        self.secao = None  # chave de secao (INTRO, METODO...)
        self.papel = None  # TITULO_SECAO, SUBTITULO, LEG_FIG, TIT_TAB, FONTE, NOTA, IMAGEM, EQUACAO, CORPO...
        self.chave = None  # chave de titulo quando papel == TITULO_SECAO
        el = obj._tbl if self.tabela else obj._p
        self.imagem = bool(list(el.iter(qn("w:drawing")))) or bool(list(el.iter(qn("w:pict"))))
        self.grafico = bool(list(el.iter(f"{{{NS_C}}}chart")))
        self.foto = bool(list(el.iter(f"{{{NS_PIC}}}pic")))
        self.equacao = bool(list(el.iter(f"{{{NS_M}}}oMath")))
        if self.equacao and not self.tabela:
            # python-docx omite o texto OMML; junta w:t e m:t para ler a numeracao
            self.texto = "".join(x.text or "" for x in el.iter() if x.tag in (qn("w:t"), f"{{{NS_M}}}t")).strip()
        self.lista = (not self.tabela) and el.pPr is not None and el.pPr.numPr is not None
        self.quebra = (not self.tabela) and (
            any(br.get(qn("w:type")) == "page" for br in el.iter(qn("w:br")))
            or (el.pPr is not None and el.pPr.find(qn("w:sectPr")) is not None))


class Conferencia:
    def __init__(self, caminho, etapa, regras, max_por_regra):
        self.caminho = Path(caminho)
        self.doc = docx.Document(str(caminho))
        self.etapa = etapa
        self.fmt = Formatos(self.doc)
        self.max = max_por_regra
        self.regras = {r["id"]: r for r in regras
                       if r["tipo"] == "Determinística" and self.aplica(r["etapa"])}
        self.achados = []           # (id, bloco, detalhe)
        self.contagem = defaultdict(int)
        self.nao_conferidas = {}    # id -> motivo
        self.observacoes = []
        self._comentados = set()
        self.blocos = self._ler_blocos()
        self._estruturar()

    # ------------------------------------------------------------------ util
    def aplica(self, etapa_regra):
        e = etapa_regra.lower()
        if e == "todas":
            return True
        if e == "preliminar e final":
            return self.etapa in ("preliminar", "final")
        return e == self.etapa

    def _ler_blocos(self):
        blocos = []
        corpo = self.doc.element.body

        def visitar(pai):
            for el in pai.iterchildren():
                if el.tag == qn("w:p"):
                    blocos.append(Bloco(len(blocos), Paragraph(el, self.doc)))
                elif el.tag == qn("w:tbl"):
                    blocos.append(Bloco(len(blocos), Table(el, self.doc)))
                elif el.tag == qn("w:sdt"):
                    c = el.find(qn("w:sdtContent"))
                    if c is not None:
                        visitar(c)
        visitar(corpo)
        return blocos

    def achar(self, rid, bloco, detalhe=""):
        if rid not in self.regras:
            return
        chave = (rid, bloco.idx if bloco is not None else -1)
        if chave in self._comentados:
            return
        self._comentados.add(chave)
        self.contagem[rid] += 1
        self.achados.append((rid, bloco, detalhe))

    def nao_conferida(self, rid, motivo):
        if rid in self.regras:
            self.nao_conferidas[rid] = motivo

    def prox(self, i, passo=1, pular_vazios=True):
        j = i + passo
        while 0 <= j < len(self.blocos):
            b = self.blocos[j]
            if not pular_vazios or b.tabela or b.texto or b.imagem or b.equacao:
                return b
            j += passo
        return None

    def prox_texto(self, i, passo=-1):
        j = i + passo
        while 0 <= j < len(self.blocos):
            b = self.blocos[j]
            if not b.tabela and b.texto and not b.imagem:
                return b
            j += passo
        return None

    def paragrafos(self, *secoes, papeis=None):
        for b in self.blocos:
            if b.tabela:
                continue
            if secoes and b.secao not in secoes:
                continue
            if papeis and b.papel not in papeis:
                continue
            yield b

    def runs_texto(self, par):
        return [r for r in par.runs if r.text.strip()]

    def todo_negrito(self, par):
        rs = self.runs_texto(par)
        return bool(rs) and all(self.fmt.negrito_run(r, par) for r in rs)

    # ------------------------------------------------------------ estrutura
    def _estruturar(self):
        secao = "FRENTE"
        self.titulos = []
        self.rotulo_resumo = None
        self.rotulo_trad = None
        self.kw = []
        for b in self.blocos:
            if b.tabela:
                b.secao = secao
                continue
            t = b.texto
            n = norm_titulo(t)
            curto = 0 < len(palavras(t)) <= 9
            if curto and n in ROTULOS_RESUMO and not b.equacao:
                b.papel = "ROTULO_RESUMO"
                if ROTULOS_RESUMO[n] == "pt" and self.rotulo_resumo is None:
                    self.rotulo_resumo = b
                    secao = "RESUMO"
                else:
                    self.rotulo_trad = b
                    secao = "RESUMO_TRAD"
                b.secao = secao
                continue
            if re.match(r"^(palavras[- ]chaves?|keywords|palabras clave)\b", norm(t)):
                b.papel = "PALAVRAS_CHAVE"
                b.secao = secao
                self.kw.append(b)
                continue
            chave = None
            if curto:
                n2 = re.sub(r"^\d+(\.\d+)*\.?\s*", "", n)
                if n2 in TITULOS:
                    chave = TITULOS[n2]
                elif re.match(r"^(apendice|anexo)s?\b", n2) and not re.match(r"^(apendice|anexo) [a-z]\b.*\b(apresenta|mostra|contem)\b", n2):
                    chave = "APEND"
            if chave and not re.match(r"^(figura|tabela|fonte|nota)\b", n):
                b.papel = "TITULO_SECAO"
                b.chave = chave
                secao = chave
                b.secao = secao
                self.titulos.append(b)
                continue
            b.secao = secao
        # papeis dos demais paragrafos
        for b in self.blocos:
            if b.tabela or b.papel:
                continue
            t = b.texto
            if b.equacao:
                b.papel = "EQUACAO"
            elif b.imagem and len(palavras(t)) <= 3:
                b.papel = "IMAGEM"
            elif re.match(r"^Figura\s+\d+", t):
                b.papel = "LEG_FIG"
            elif re.match(r"^Tabela\s+\d+", t):
                b.papel = "TIT_TAB"
            elif re.match(r"^Quadro\s+\d+", t):
                b.papel = "QUADRO"
            elif re.match(r"^Fonte\b", t):
                b.papel = "FONTE"
            elif re.match(r"^Notas?\b", t) and b.secao in SECOES_TEXTUAIS:
                b.papel = "NOTA"
            elif not t:
                b.papel = "VAZIO"
            elif b.secao in ("METODO", "RESULT", "INTRO", "CONCL", "APEND", "OBJETIVO", "RESESP") and \
                    self.todo_negrito(b.obj) and len(palavras(t)) <= 15 and not t.endswith((".", ":")):
                b.papel = "SUBTITULO"
            else:
                b.papel = "CORPO"
        # frente: titulo, autores, enderecos
        frente = [b for b in self.blocos if b.secao == "FRENTE" and not b.tabela and b.texto]
        self.titulo = None
        self.autores = None
        self.enderecos = []
        corte = None
        for i, b in enumerate(frente):
            if b.quebra and corte is None and self.titulo is not None:
                corte = i
        if self.rotulo_resumo is not None:
            # segundo titulo: paragrafo nao vazio imediatamente anterior ao rotulo Resumo
            self.titulo2 = self.prox_texto(self.rotulo_resumo.idx, -1)
            if self.titulo2 is not None and self.titulo2.secao == "FRENTE":
                pass
        else:
            self.titulo2 = None
        for b in frente:
            if b is self.titulo2:
                continue
            nt = norm(b.texto)
            if nt.startswith(CAMPOS_PROJETO):
                continue
            al = self.fmt.alinhamento(b.obj)
            if self.titulo is None:
                if al == WD_ALIGN_PARAGRAPH.CENTER or self.todo_negrito(b.obj):
                    self.titulo = b
                    b.papel = "TITULO"
                continue
            if self.autores is None and self.etapa != "projeto":
                if al == WD_ALIGN_PARAGRAPH.CENTER:
                    self.autores = b
                    b.papel = "AUTORES"
                continue
            if self.autores is not None and b.idx > self.autores.idx and (
                    self.titulo2 is None or b.idx < self.titulo2.idx):
                self.enderecos.append(b)
                b.papel = "ENDERECO"
        if self.titulo2 is not None:
            self.titulo2.papel = "TITULO2"
        self.folha_rosto = [b for b in frente if self.titulo2 is None or b.idx < self.titulo2.idx]
        self.resumo = [b for b in self.blocos if b.secao == "RESUMO" and not b.tabela and b.texto
                       and b.papel not in ("ROTULO_RESUMO", "PALAVRAS_CHAVE")]
        for b in self.resumo:
            b.papel = "RESUMO"

    def secao_de(self, bloco):
        return bloco.secao

    # --------------------------------------------------------------- regras
    def conferir(self):
        self.r_pagina()
        self.r_fontes_corpo()
        self.r_alinhamento_recuo_espaco()
        self.r_titulos_secao()
        self.r_figuras()
        self.r_tabelas()
        self.r_quadros()
        self.r_equacoes()
        self.r_folha_rosto()
        self.r_resumo()
        self.r_introducao_conclusao()
        self.r_agradecimentos()
        self.r_referencias_citacoes()
        self.r_texto()
        self.r_siglas()
        self.r_apendices()
        self.r_etica()
        self.r_template()
        self.r_estrutura()
        for rid, motivo in (("R013", "Extensão em páginas só é confiável no PDF renderizado."),
                            ("R084", "Extensão da Introdução só é confiável no PDF renderizado."),
                            ("R136", "Continuidade da paginação só é confiável no PDF renderizado."),
                            ("R143", "A entrega em Word e PDF com o nome completo não se confere dentro do .docx.")):
            self.nao_conferida(rid, motivo)

    def ancora_doc(self):
        for b in self.blocos:
            if not b.tabela and b.texto:
                return b
        return self.blocos[0] if self.blocos else None

    def r_pagina(self):
        for i, s in enumerate(self.doc.sections):
            w, h = s.page_width, s.page_height
            if w and h and (abs(w - A4_W) > TOL_PAGINA or abs(h - A4_H) > TOL_PAGINA):
                self.achar("R001", self.ancora_doc(), f"seção {i + 1}")
            margens = [s.top_margin, s.bottom_margin, s.left_margin, s.right_margin]
            if any(m is not None and abs(m - MARGEM) > TOL_MARGEM for m in margens):
                cm = ", ".join(f"{(m or 0) / CM:.2f}" for m in margens)
                self.achar("R002", self.ancora_doc(), f"seção {i + 1}, margens {cm} cm")
        # paginacao (R007) e fonte do numero (R004)
        tem_campo = False
        for s in self.doc.sections:
            rodapes = [s.footer]
            if s.different_first_page_header_footer:
                rodapes.append(s.first_page_footer)
            for rod in rodapes:
                if rod.is_linked_to_previous and rod is not s.footer:
                    continue
                for p in rod.paragraphs:
                    instr = "".join(x.text or "" for x in p._p.iter(qn("w:instrText")))
                    simples = [f.get(qn("w:instr")) or "" for f in p._p.iter(qn("w:fldSimple"))]
                    if "PAGE" in instr.upper() or any("PAGE" in x.upper() for x in simples):
                        tem_campo = True
                        al = self.fmt.alinhamento(p)
                        if al not in (WD_ALIGN_PARAGRAPH.RIGHT,):
                            self.achar("R007", self.ancora_doc(), "número de página fora do canto inferior externo")
                        tamanhos = {self.fmt.tamanho_run(r, p) for r in p.runs}
                        if tamanhos and any(abs(t - 9) > 0.1 for t in tamanhos):
                            self.achar("R004", self.ancora_doc(), "número de página fora de Arial 9")
            if s.different_first_page_header_footer:
                fp = s.first_page_footer
                txt = "".join(x.text or "" for x in fp._element.iter(qn("w:instrText")))
                if "PAGE" not in txt.upper() and not any("PAGE" in (f.get(qn("w:instr")) or "").upper()
                                                         for f in fp._element.iter(qn("w:fldSimple"))):
                    self.achar("R007", self.ancora_doc(), "primeira página sem número")
            pg = s._sectPr.find(qn("w:pgNumType"))
            if pg is not None and pg.get(qn("w:start")) not in (None, "1"):
                self.achar("R007", self.ancora_doc(), "contagem não começa em 1")
        if not tem_campo:
            self.achar("R007", self.ancora_doc(), "rodapé sem campo de número de página")
        # notas de rodape (R004)
        try:
            for rel in self.doc.part.rels.values():
                if rel.reltype.endswith("/footnotes"):
                    from lxml import etree
                    root = etree.fromstring(rel.target_part.blob)
                    for fn in root.iter(qn("w:footnote")):
                        if fn.get(qn("w:type")) in ("separator", "continuationSeparator"):
                            continue
                        for sz in fn.iter(qn("w:sz")):
                            if sz.get(qn("w:val")) not in ("18",):
                                self.achar("R004", self.ancora_doc(), "nota de rodapé fora de Arial 9")
                                break
        except Exception:
            pass

    def _checa_fonte(self, b, rid, tamanho):
        p = b.obj
        for r in self.runs_texto(p):
            nome = self.fmt.fonte_run(r, p)
            tam = self.fmt.tamanho_run(r, p)
            cor = self.fmt.cor_run(r)
            if (nome and nome.lower() != "arial") or abs(tam - tamanho) > 0.1 or (cor and cor.upper() not in ("000000",)):
                self.achar(rid, b, f"{nome or '?'} {tam:g} pt" + (f" cor {cor}" if cor else ""))
                return

    def r_fontes_corpo(self):
        for b in self.paragrafos(papeis={"CORPO", "SUBTITULO", "TITULO_SECAO", "RESUMO", "TITULO", "TITULO2", "AUTORES"}):
            self._checa_fonte(b, "R003", 11)
        for b in self.enderecos:
            self._checa_fonte(b, "R004", 9)
        for b in self.paragrafos(papeis={"LEG_FIG", "TIT_TAB", "FONTE", "NOTA"}):
            self._checa_fonte(b, "R035", 11)

    def r_alinhamento_recuo_espaco(self):
        J = WD_ALIGN_PARAGRAPH.JUSTIFY
        corpo = list(self.paragrafos(*SECOES_TEXTUAIS, papeis={"CORPO"}))
        apos_eq = {self.prox(b.idx).idx for b in self.blocos if b.papel == "EQUACAO" and self.prox(b.idx)}
        for b in corpo:
            if b.lista or b.idx in apos_eq:
                continue
            if self.fmt.alinhamento(b.obj) != J:
                self.achar("R005", b)
            rec = self.fmt.recuo_primeira(b.obj)
            if abs(rec - RECUO) > TOL_RECUO:
                self.achar("R008", b, f"recuo {rec / CM:.2f} cm")
            esp = self.fmt.entrelinhas(b.obj)
            if esp is None or abs(esp - 1.5) > 0.05:
                self.achar("R017", b, f"entrelinhas {esp if esp else 'exato'}")
        for b in self.resumo:
            if self.fmt.recuo_primeira(b.obj) > TOL_RECUO:
                self.achar("R009", b)
        for b in self.paragrafos("REF", papeis={"CORPO", "SUBTITULO"}):
            if self.fmt.recuo_primeira(b.obj) > TOL_RECUO:
                self.achar("R009", b)
        for b in self.folha_rosto:
            esp = self.fmt.entrelinhas(b.obj)
            if esp is not None and esp > 1.05:
                self.achar("R015", b, f"entrelinhas {esp}")
        bloco_resumo = ([self.titulo2] if self.titulo2 else []) + self.resumo + \
                       [b for b in self.kw if b.secao == "RESUMO"]
        for b in bloco_resumo:
            esp = self.fmt.entrelinhas(b.obj)
            if esp is not None and esp > 1.05:
                self.achar("R016", b, f"entrelinhas {esp}")
        elems = list(self.paragrafos(papeis={"LEG_FIG", "TIT_TAB", "FONTE", "NOTA"})) + \
                list(self.paragrafos("REF", papeis={"CORPO"}))
        for b in elems:
            esp = self.fmt.entrelinhas(b.obj)
            if esp is not None and esp > 1.05:
                self.achar("R018", b, f"entrelinhas {esp}")
        for b in self.paragrafos(papeis={"LEG_FIG", "TIT_TAB", "FONTE", "NOTA"}):
            if self.fmt.espaco(b.obj, "space_before") > Pt(0.5) or self.fmt.espaco(b.obj, "space_after") > Pt(0.5):
                self.achar("R019", b, "espaçamento antes ou depois")
        for b in self.paragrafos(papeis={"LEG_FIG", "FONTE"}):
            j = b.idx + 1
            vazio = False
            while j < len(self.blocos) and not self.blocos[j].tabela and not self.blocos[j].texto \
                    and not self.blocos[j].imagem:
                vazio = True
                j += 1
            if vazio and j < len(self.blocos) and self.blocos[j].papel in ("FONTE", "NOTA"):
                self.achar("R019", b, "linha vazia dentro do conjunto")
        for b in self.paragrafos("REF", papeis={"CORPO"}):
            if self.fmt.alinhamento(b.obj) not in (WD_ALIGN_PARAGRAPH.LEFT, None):
                self.achar("R006", b)

    def _titulo_ok(self, b):
        p = b.obj
        problemas = []
        if not self.todo_negrito(p):
            problemas.append("sem negrito")
        if self.fmt.alinhamento(p) not in (WD_ALIGN_PARAGRAPH.LEFT, None):
            problemas.append("fora da esquerda")
        if abs(self.fmt.recuo_primeira(p)) > TOL_RECUO or (p.paragraph_format.left_indent or 0) > TOL_RECUO:
            problemas.append("com recuo")
        if b.lista or re.match(r"^\d+(\.\d+)*\.?\s", b.texto):
            problemas.append("numerado")
        if b.texto.isupper() and len(b.texto) > 3:
            problemas.append("caixa alta")
        return problemas

    def r_titulos_secao(self):
        mapa = {"INTRO": "R080", "METODO": "R088", "RESULT": "R096", "CONCL": "R105"}
        for b in self.titulos:
            if b.chave == "APEND":
                continue
            probs = self._titulo_ok(b)
            rid = mapa.get(b.chave, "R010")
            if b.chave == "AGRAD":
                rid = "R112" if probs else rid
            if b.chave in ("METODO", "RESULT"):
                ws = [w for w in palavras(b.texto) if w.lower() not in STOP]
                if any(w[0].islower() for w in ws):
                    probs.append("iniciais minúsculas")
            if probs:
                self.achar(rid, b, ", ".join(probs))
        for b in self.paragrafos(papeis={"SUBTITULO"}):
            rid = "R093" if b.secao == "METODO" else "R011"
            rec = self.fmt.recuo_primeira(b.obj)
            probs = []
            if abs(rec - RECUO) > TOL_RECUO:
                probs.append(f"recuo {rec / CM:.2f} cm")
            if rid == "R093" and (b.lista or re.match(r"^\d+(\.\d+)*\.?\s", b.texto)):
                probs.append("numerado")
            if probs:
                self.achar(rid, b, ", ".join(probs))

    # ------------------------------------------------------------- figuras
    def r_figuras(self):
        for b in self.blocos:
            if b.tabela or b.papel != "IMAGEM":
                continue
            seg = self.prox(b.idx)
            ant = self.prox(b.idx, -1)
            if ant is not None and ant.papel == "TIT_TAB" and not b.grafico:
                self.achar("R042", b, "tabela colada como imagem")
                continue
            if b.texto and re.fullmatch(r"\(\d+\)", b.texto.strip()):
                self.achar("R057", b, "equação como imagem")
                continue
            if seg is None or seg.papel != "LEG_FIG" or not re.match(r"^Figura\s+\d+\.\s", seg.texto):
                if ant is not None and ant.papel == "LEG_FIG":
                    self.achar("R028", b, "legenda acima da figura")
                else:
                    self.achar("R028", b, "legenda ausente ou fora do padrão Figura N.")
                num = None
            else:
                num = re.match(r"^Figura\s+(\d+)", seg.texto).group(1)
                if seg.texto.rstrip().endswith("."):
                    self.achar("R029", seg)
                if b.foto and not b.grafico and re.search(r"gr[aá]fico", seg.texto, re.I):
                    self.achar("R040", b, "gráfico inserido como imagem")
                fonte = self.prox(seg.idx)
                if fonte is None or fonte.papel != "FONTE":
                    if fonte is not None and fonte.papel == "NOTA":
                        self.achar("R034", fonte, "nota antes da fonte")
                    self.achar("R030", seg)
                else:
                    self._checa_fonte_elemento(fonte, "R031", "R032", "R033")
                    nota = self.prox(fonte.idx)
                    if nota is not None and nota.papel == "NOTA" and nota.texto.rstrip().endswith("."):
                        self.achar("R034", nota, "nota com ponto final")
            chamada = self.prox_texto(b.idx, -1)
            alvo = rf"Figuras?\s+(\d+\s*(,|e|a)\s*)*{num}\b" if num else r"Figuras?\s+\d+"
            if chamada is None or chamada.papel in ("LEG_FIG", "FONTE", "NOTA", "TITULO_SECAO") or \
                    not re.search(alvo, chamada.texto):
                self.achar("R027", b)

    def _checa_fonte_elemento(self, fonte, r_ponto, r_secao, r_autor):
        t = fonte.texto.rstrip()
        if t.endswith(".") and not t.endswith("et al."):
            self.achar(r_ponto, fonte)
        corpo = re.sub(r"^Fontes?\s*:?\s*", "", t).strip()
        proprio = re.search(r"originais da pesquisa|elabora(do|ção)|autoria pr[oó]pria|pr[oó]prio autor|o autor|a autora|os autores",
                            corpo, re.I)
        if proprio:
            if fonte.secao == "METODO" and not re.search(r"^Dados originais da pesquisa", corpo):
                self.achar(r_secao, fonte, "use Dados originais da pesquisa")
            elif fonte.secao == "RESULT" and not re.search(r"^Resultados originais da pesquisa", corpo):
                self.achar(r_secao, fonte, "use Resultados originais da pesquisa")
            elif fonte.secao not in ("METODO", "RESULT") and not re.search(r"originais da pesquisa", corpo):
                self.achar(r_secao, fonte, "use a expressão prevista na norma")
        else:
            if not re.search(r"\(\d{4}[a-z]?(,\s*\d{4}[a-z]?)*\)", corpo):
                self.achar(r_autor, fonte, "fonte de terceiros fora do formato autor (ano)")

    # ------------------------------------------------------------- tabelas
    def r_tabelas(self):
        for b in self.blocos:
            if not b.tabela:
                continue
            if b.secao in ("FRENTE", "CRONO") or b.equacao:
                continue
            tab = b.obj
            texto_tab = " ".join(c.text for row in tab.rows for c in row.cells)
            if not texto_tab.strip():
                continue
            titulo = self.prox(b.idx, -1)
            num = None
            if titulo is None or titulo.tabela or titulo.papel != "TIT_TAB" or not re.match(r"^Tabela\s+\d+\.\s", titulo.texto):
                self.achar("R043", b)
            else:
                num = re.match(r"^Tabela\s+(\d+)", titulo.texto).group(1)
                if titulo.texto.rstrip().endswith("."):
                    self.achar("R044", titulo)
            fonte = self.prox(b.idx)
            if fonte is None or fonte.tabela or fonte.papel != "FONTE":
                if fonte is not None and not fonte.tabela and fonte.papel == "NOTA":
                    self.achar("R047", fonte, "nota antes da fonte")
                self.achar("R045", b)
            else:
                self._checa_fonte_elemento(fonte, "R046", "R045", "R045")
                nota = self.prox(fonte.idx)
                if nota is not None and not nota.tabela and nota.papel == "NOTA" and nota.texto.rstrip().endswith("."):
                    self.achar("R047", nota, "nota com ponto final")
            ref_tit = titulo if (titulo is not None and not titulo.tabela and titulo.papel == "TIT_TAB") else b
            chamada = self.prox_texto(ref_tit.idx, -1)
            alvo = rf"Tabelas?\s+(\d+\s*(,|e|a)\s*)*{num}\b" if num else r"Tabelas?\s+\d+"
            if chamada is None or chamada.papel in ("FONTE", "NOTA", "TITULO_SECAO") or not re.search(alvo, chamada.texto):
                self.achar("R041", b)
            self._formato_tabela(b)
            if b.secao == "INTRO":
                self.achar("R082", b, "tabela na Introdução")
            if b.secao == "CONCL":
                self.achar("R107", b, "tabela na Conclusão")
        for b in self.paragrafos(papeis={"TIT_TAB", "FONTE", "NOTA"}):
            esp = self.fmt.entrelinhas(b.obj)
            if esp is not None and esp > 1.05:
                self.achar("R051", b)

    def _formato_tabela(self, b):
        tab = b.obj
        fonte_ruim = negrito = cor = esp_ruim = False
        alin = []
        for ri, row in enumerate(tab.rows):
            for ci, cell in enumerate(row.cells):
                tcpr = cell._tc.tcPr
                if tcpr is not None:
                    shd = tcpr.find(qn("w:shd"))
                    if shd is not None and (shd.get(qn("w:fill")) or "auto").upper() not in ("AUTO", "FFFFFF", "NONE"):
                        cor = True
                for p in cell.paragraphs:
                    txt = p.text.strip()
                    if not txt:
                        continue
                    for r in self.runs_texto(p):
                        nome = self.fmt.fonte_run(r, p)
                        if (nome and nome.lower() != "arial") or abs(self.fmt.tamanho_run(r, p) - 11) > 0.1 \
                                or (self.fmt.cor_run(r) or "000000").upper() != "000000":
                            fonte_ruim = True
                        if self.fmt.negrito_run(r, p):
                            negrito = True
                    e = self.fmt.entrelinhas(p)
                    if e is not None and e > 1.05:
                        esp_ruim = True
                    al = self.fmt.alinhamento(p)
                    numerico = bool(re.fullmatch(r"[-+]?[\d.]+(,\d+)?%?", txt.replace(" ", "")))
                    if ci == 0 and ri > 0 and al not in (WD_ALIGN_PARAGRAPH.LEFT, None, WD_ALIGN_PARAGRAPH.JUSTIFY):
                        alin.append("primeira coluna")
                    elif ri == 0 and ci > 0 and al != WD_ALIGN_PARAGRAPH.CENTER:
                        alin.append("cabeçalho")
                    elif ri > 0 and ci > 0 and numerico and al != WD_ALIGN_PARAGRAPH.RIGHT:
                        alin.append("números")
        if fonte_ruim:
            self.achar("R048", b)
        if negrito:
            self.achar("R053", b)
        if cor:
            self.achar("R052", b)
        if esp_ruim:
            self.achar("R051", b)
        if alin:
            self.achar("R049", b, ", ".join(sorted(set(alin))))
        # bordas
        tblpr = tab._tbl.tblPr
        ruins = set()
        bordas = tblpr.find(qn("w:tblBorders")) if tblpr is not None else None
        if bordas is not None:
            for lado in ("left", "right", "insideV", "insideH", "start", "end"):
                el = bordas.find(qn(f"w:{lado}"))
                if el is not None and el.get(qn("w:val")) not in ("nil", "none"):
                    ruins.add(lado)
        elif tab.style is not None and tab.style.name in ("Table Grid", "Tabela com grade"):
            ruins.add("grade")
        for row in tab.rows:
            for cell in row.cells:
                tcpr = cell._tc.tcPr
                tcb = tcpr.find(qn("w:tcBorders")) if tcpr is not None else None
                if tcb is not None:
                    for lado in ("left", "right", "start", "end", "insideV"):
                        el = tcb.find(qn(f"w:{lado}"))
                        if el is not None and el.get(qn("w:val")) not in ("nil", "none"):
                            ruins.add(lado)
        if ruins:
            self.achar("R050", b, "bordas " + ", ".join(sorted(ruins)))

    def r_quadros(self):
        for b in self.blocos:
            if b.tabela:
                continue
            if b.papel == "QUADRO" or (b.papel == "CORPO" and re.search(r"\bQuadros?\s+\d+", b.texto)):
                self.achar("R056", b)
                if b.secao == "INTRO":
                    self.achar("R082", b, "quadro na Introdução")
                if b.secao == "CONCL":
                    self.achar("R107", b, "quadro na Conclusão")

    # ------------------------------------------------------------ equacoes
    def r_equacoes(self):
        eqs = [b for b in self.blocos if not b.tabela and b.papel == "EQUACAO"]
        numeros = []
        for b in eqs:
            p = b.obj
            m = re.search(r"\((\d+)\)\s*$", b.texto)
            if m:
                numeros.append(int(m.group(1)))
            if self.fmt.alinhamento(p) != WD_ALIGN_PARAGRAPH.RIGHT or not m:
                self.achar("R061", b, "sem alinhamento à direita" if m else "sem número entre parênteses")
            fontes = set()
            for r in p._p.iter(f"{{{NS_M}}}r"):
                rpr = r.find(qn("w:rPr"))
                rf = rpr.find(qn("w:rFonts")) if rpr is not None else None
                fontes.add((rf.get(qn("w:ascii")) if rf is not None else None) or "Cambria Math")
            if fontes and any(f.lower() != "arial" for f in fontes):
                self.achar("R060", b, "fonte " + ", ".join(sorted(fontes)))
            ant = self.prox_texto(b.idx, -1)
            if ant is None or not re.search(r"\b(eq|form)\.\s*\(\d+\)", ant.texto):
                self.achar("R059", b)
            seg = self.prox(b.idx)
            if seg is None or seg.tabela or not seg.texto or not seg.texto[0].islower():
                self.achar("R062", b)
        if eqs:
            corpo = " ".join(b.texto for b in self.blocos if not b.tabela and b.papel == "CORPO")
            citadas = [int(x) for x in re.findall(r"\b(?:eq|form)\.\s*\((\d+)\)", corpo)]
            fora = re.search(r"\b[Ee]qua[çc][ãa]o\s*\(?\d+\)?|\b[Ff][óo]rmula\s*\(?\d+\)?", corpo)
            if numeros and (numeros != list(range(1, len(numeros) + 1)) or not citadas or fora or
                            any(n not in citadas for n in numeros)):
                self.achar("R058", eqs[0], "numeração ou chamada fora do padrão eq. (1)")

    # -------------------------------------------------------- folha de rosto
    def r_folha_rosto(self):
        t = self.titulo
        if t is None:
            self.nao_conferida("R064", "Título não reconhecido na folha de rosto.")
            return
        ws = palavras(t.texto)
        if len(ws) > 15:
            self.achar("R064", t, f"{len(ws)} palavras")
        if re.match(r"^(estudo|influ[eê]ncia|elabora[cç][aã]o|efeito|an[aá]lise)s?\s+(de|da|do|das|dos)\b", t.texto, re.I):
            self.achar("R065", t)
        probs = []
        if not self.todo_negrito(t.obj):
            probs.append("sem negrito")
        if self.fmt.alinhamento(t.obj) != WD_ALIGN_PARAGRAPH.CENTER:
            probs.append("não centralizado")
        sig = [w for w in ws[1:] if w.lower() not in STOP and len(w) > 3]
        if t.texto.isupper() or (sig and sum(w[0].isupper() for w in sig) / len(sig) > 0.6):
            probs.append("maiúsculas")
        if probs:
            self.achar("R066", t, ", ".join(probs))
        if self.etapa == "projeto":
            for b in self.folha_rosto:
                nt = norm(b.texto)
                for campo in CAMPOS_PROJETO:
                    if nt.startswith(campo.rstrip(":")) and len(nt) <= len(campo) + 1:
                        self.achar("R071", b, "campo vazio")
            for rid in ("R067", "R068", "R069"):
                self.nao_conferida(rid, "O template do Projeto identifica aluno, orientador e curso em campos próprios, sem bloco de autores.")
            return
        a = self.autores
        if a is None:
            self.nao_conferida("R067", "Bloco de autores não reconhecido.")
            return
        sem_sup = re.sub(r"\s*[\d¹²³⁴⁵*]+\s*(?=;|$)", "", a.texto)
        nomes = [n.strip() for n in re.split(r";", sem_sup) if n.strip()]
        if len(nomes) < 2 or a.texto.rstrip().endswith(".") or "," in sem_sup or \
                any(len(palavras(n)) < 2 for n in nomes):
            self.achar("R067", a)
        sups = []
        for r in a.obj.runs:
            if r.font.superscript and r.text.strip():
                sups.append(r.text.strip())
        sup_txt = "".join(sups)
        asteriscos = a.texto.count("*")
        numeros_sup = re.findall(r"\d", sup_txt)
        if len(numeros_sup) < len(nomes) or asteriscos != 1 or ("*" in a.texto and nomes and
                                                                 "*" not in a.texto.split(";")[0]):
            self.achar("R068", a)
        if self.enderecos:
            ult = self.enderecos[-1]
            todo = " ".join(e.texto for e in self.enderecos)
            if ult.texto.rstrip().endswith(".") or any(self.fmt.alinhamento(e.obj) not in (WD_ALIGN_PARAGRAPH.LEFT, None)
                                                       for e in self.enderecos) \
                    or "autor correspondente" not in todo.lower():
                self.achar("R069", ult)
        for b in self.folha_rosto:
            nt = b.texto.lower()
            if any(m in nt for m in ("nome completo aluno", "nome completo orientador", "nome@email.com",
                                     "00000-000", "nome da empresa ou instituição")):
                self.achar("R071", b, "marcador do template")

    # ---------------------------------------------------------------- resumo
    def r_resumo(self):
        if self.etapa == "projeto":
            return
        rot = self.rotulo_resumo
        if rot is None:
            if self.etapa == "final":
                self.achar("R072", self.titulo or self.ancora_doc(), "Resumo não encontrado")
            else:
                for rid in ("R072", "R073", "R074", "R075", "R078", "R079", "R081"):
                    self.nao_conferida(rid, "Resumo ausente. Ele é opcional nos Resultados Preliminares.")
            return
        if self.titulo2 is None or self.titulo2.papel != "TITULO2" or \
                self.fmt.alinhamento(self.titulo2.obj) != WD_ALIGN_PARAGRAPH.CENTER:
            self.achar("R072", rot, "título não repetido antes do Resumo")
        probs = []
        if not self.todo_negrito(rot.obj) or rot.texto.isupper() or \
                self.fmt.alinhamento(rot.obj) not in (WD_ALIGN_PARAGRAPH.LEFT, None):
            self.achar("R074", rot)
        kw = [b for b in self.kw if b.secao == "RESUMO"]
        if kw:
            k = kw[0]
            rs = self.runs_texto(k.obj)
            if not rs or not self.fmt.negrito_run(rs[0], k.obj) or k.texto.split(":")[0].isupper():
                self.achar("R074", k)
        corpo = self.resumo
        if corpo:
            n = sum(len(palavras(b.texto)) for b in corpo)
            if len(corpo) > 1 or n > 250 or any(self.fmt.recuo_primeira(b.obj) > TOL_RECUO for b in corpo):
                self.achar("R075", corpo[0], f"{n} palavras em {len(corpo)} parágrafo(s)")
            for b in corpo:
                if self._citacoes(b.texto):
                    self.achar("R073", b)
        if kw:
            k = kw[0]
            conteudo = re.sub(r"^[^:]*:\s*", "", k.texto).strip()
            termos = [x.strip() for x in re.split(r";", conteudo.rstrip(".")) if x.strip()]
            tit = {norm(w) for w in palavras(self.titulo2.texto if self.titulo2 else (self.titulo.texto if self.titulo else ""))
                   if norm(w) not in STOP and len(w) >= 4}
            repetidas = [x for x in termos if any(norm(w) in tit for w in palavras(x) if len(w) >= 4 and norm(w) not in STOP)]
            if not (3 <= len(termos) <= 5) or not conteudo.endswith(".") or ("," in conteudo and ";" not in conteudo) or repetidas:
                self.achar("R078", k, f"{len(termos)} termos" + (f", repetem o título: {', '.join(repetidas)}" if repetidas else ""))
        if self.rotulo_trad is not None:
            ant = self.prox_texto(self.rotulo_trad.idx, -1)
            if not kw or self.rotulo_trad.idx < kw[0].idx or ant is None or ant.papel == "PALAVRAS_CHAVE":
                self.achar("R079", self.rotulo_trad)
        intro = next((b for b in self.titulos if b.chave == "INTRO"), None)
        if intro is not None and kw:
            ultimo_kw = max(b.idx for b in self.kw)
            entre = [b for b in self.blocos[ultimo_kw + 1:intro.idx] if not b.tabela and b.texto]
            if intro.idx < kw[0].idx or (entre and self.rotulo_trad is None):
                self.achar("R081", intro)

    # ----------------------------------------------------- intro e conclusao
    def r_introducao_conclusao(self):
        for b in self.blocos:
            if b.secao == "INTRO" and not b.tabela:
                if b.lista or re.match(r"^\s*([•▪\-–]|[a-z]\)|\d+\))\s", b.texto):
                    self.achar("R082", b, "marcador")
                if b.papel == "IMAGEM":
                    self.achar("R082", b, "figura")
            if b.secao == "CONCL" and not b.tabela:
                if b.papel == "IMAGEM":
                    self.achar("R107", b, "figura")
                if b.papel in ("CORPO", "SUBTITULO") and self._citacoes(b.texto):
                    self.achar("R106", b)

    def r_agradecimentos(self):
        ps = [b for b in self.paragrafos("AGRAD", papeis={"CORPO"})]
        if ps:
            chars = sum(len(b.texto) for b in ps)
            if len(ps) > 1 or chars > 3 * 95:
                self.achar("R112", ps[0], f"cerca de {max(1, round(chars / 95))} linhas")
            self.observacoes.append("R112 mede três linhas por estimativa de caracteres. Confirme no PDF.")

    # ------------------------------------------------ citacoes e referencias
    RX_NOME = r"[A-ZÀ-Ý][\wÀ-ÿ'’\-]+(?:\s+(?:de|da|do|dos|das|van|von|del|la|le|di|Mac|Mc)?\s*[A-ZÀ-Ý][\wÀ-ÿ'’\-]+)*"

    def _citacoes(self, texto):
        """Extrai citacoes autor-ano. Devolve lista de (sobrenome1, [anos], forma, trecho)."""
        res = []
        ano = r"(?:\d{4}[a-z]?|n\.d\.|no prelo)"
        narr = re.finditer(rf"({self.RX_NOME})(?:\s+e\s+({self.RX_NOME})|\s+et\s+al\.?)?(?:\s+\[[A-Z0-9]+\])?\s+\(({ano}(?:\s*,\s*(?:{ano}|[a-z]))*)\)", texto)
        for m in narr:
            anos = re.findall(r"\d{4}[a-z]?|n\.d\.|no prelo", m.group(3))
            res.append((m.group(1), anos, "narrativa", m.group(0)))
        for m in re.finditer(r"\(([^()]*?\b(?:\d{4}[a-z]?|n\.d\.)\b[^()]*?)\)", texto):
            for parte in m.group(1).split(";"):
                parte = parte.strip()
                mm = re.match(rf"^(?:{self.RX_NOME}\s+)*?(?:\[([A-Z0-9]+)\]|({self.RX_NOME}))(?:\s+e\s+{self.RX_NOME}|\s+et\s+al\.?)?\s*,\s*({ano}(?:\s*,\s*(?:{ano}|[a-z]))*)$", parte)
                if mm:
                    nome = mm.group(1) or mm.group(2)
                    anos = re.findall(r"\d{4}[a-z]?|n\.d\.|no prelo", mm.group(3))
                    res.append((nome, anos, "parentetica", parte))
        return res

    def _entradas_ref(self):
        ents = []
        for b in self.paragrafos("REF", papeis={"CORPO", "SUBTITULO"}):
            t = b.texto
            sigla = re.search(r"^[^.]*?\[([A-Z0-9]+)\]", t)
            sobren = re.split(r"[,.\[]", t, 1)[0].strip()
            anom = re.search(r"\.\s*(\d{4}[a-z]?|n\.d\.|no prelo)\.", t) or re.search(r"\b(\d{4}[a-z]?)\b", t)
            ents.append({"bloco": b, "sobrenome": sobren, "sigla": sigla.group(1) if sigla else None,
                         "ano": anom.group(1) if anom else None, "texto": t})
        return ents

    def r_referencias_citacoes(self):
        ents = self._entradas_ref()
        # R113 ordem alfabetica
        chaves = [norm(e["sobrenome"]) for e in ents]
        for i in range(1, len(chaves)):
            if chaves[i] < chaves[i - 1]:
                self.achar("R113", ents[i]["bloco"], f"{ents[i]['sobrenome']} depois de {ents[i - 1]['sobrenome']}")
                break
        # R114 fonte, negrito, italico
        for e in ents:
            p = e["bloco"].obj
            for r in self.runs_texto(p):
                nome = self.fmt.fonte_run(r, p)
                if (nome and nome.lower() != "arial") or abs(self.fmt.tamanho_run(r, p) - 11) > 0.1 or self.fmt.negrito_run(r, p):
                    self.achar("R114", e["bloco"], "fonte ou negrito")
                    break
                if self.fmt.italico_run(r, p) and not re.fullmatch(r"\s*[A-Z][a-z]+(\s+[a-z]+)?(\s+spp?\.)?\s*[,.]?\s*", r.text):
                    self.achar("R114", e["bloco"], "itálico fora de nome científico")
                    break
        # R118 R119 R120
        for e in ents:
            t = e["texto"]
            artigo = re.search(r"\d+\s*\(\d+[^)]*\)\s*:\s*\d+", t)
            online = re.search(r"https?://|www\.", t, re.I)
            if artigo and (online or re.search(r"\bdoi\b", t, re.I)) and not re.search(r"online", t, re.I):
                self.achar("R119", e["bloco"])
            if online and not artigo:
                if not re.search(r"Dispon[ií]vel em", t) or not re.search(
                        rf"Acesso em:?\s*\d{{1,2}}\s+(({MESES_ABREV})\.|maio)\s+\d{{4}}", t):
                    self.achar("R120", e["bloco"])
            if not artigo and not online and re.search(r"\b\d+ed\.|Editora|In:", t):
                fim = norm(t.rstrip(". ").split(",")[-1])
                if fim in PAISES_EN:
                    self.achar("R118", e["bloco"], f"país {fim}")
                elif t.count(",") >= 2 and not re.search(r",\s*[A-Z]{2},\s*[A-ZÀ-Ý][\wÀ-ÿ ]+\.?\s*$", t) and \
                        not re.search(r",\s*[A-ZÀ-Ý][\wÀ-ÿ ]+,\s*[A-ZÀ-Ý][\wÀ-ÿ ]+\.?\s*$", t):
                    self.achar("R118", e["bloco"], "local fora do padrão cidade, estado, país")
        # citacoes no texto
        corpo = [b for b in self.blocos if not b.tabela and b.secao in SECOES_TEXTUAIS and
                 b.papel in ("CORPO", "FONTE", "NOTA", "SUBTITULO")]
        siglas_def = set(re.findall(r"\[([A-Z0-9]{2,})\]", " ".join(b.texto for b in self.blocos if not b.tabela)))
        citadas = []
        for b in corpo:
            t = b.texto
            cits = self._citacoes(t)
            for nome, anos, forma, tr in cits:
                citadas.append((nome, anos, b))
            # R124 estilo
            if re.search(r"\[\d+(?:[,–-]\s*\d+)*\]", t) or re.search(r"\([A-ZÀ-Ý][\wÀ-ÿ]+(?:\s+et al\.)?\s+\d{4}\)", t):
                self.achar("R124", b)
            # R125 sobrenome em caixa alta
            for m in re.finditer(r"\(([A-ZÀ-Ý]{3,})(?:\s+et al\.)?,\s*\d{4}|\b([A-ZÀ-Ý]{3,})(?:\s+et al\.)?\s+\(\d{4}\)", t):
                nome = m.group(1) or m.group(2)
                if nome not in siglas_def:
                    self.achar("R125", b, nome)
            # R126 apud
            if re.search(r"\bapud\b", t, re.I):
                self.achar("R126", b)
            # R127 citacao direta
            for m in re.finditer(r"[“\"]([^”\"]{20,})[”\"]", t):
                n_pal = len(palavras(m.group(1)))
                perto = t[max(0, m.start() - 80):m.end() + 60]
                com_autor = re.search(r"\(\s*\d{4}[a-z]?\s*\)|,\s*\d{4}[a-z]?\s*[,)]|p\.\s*\d+", perto)
                if (n_pal >= 6 and com_autor) or n_pal >= 25:
                    self.achar("R127", b)
                    break
            # R128 separadores
            if re.search(rf"{self.RX_NOME}\s+(&|and|y)\s+{self.RX_NOME},?\s*\(?\d{{4}}", t) or \
                    re.search(r"\bet\s+al\b(?!\.)", t) or re.search(r"\be\s+col\.", t) or \
                    re.search(rf"\({self.RX_NOME};\s*{self.RX_NOME},\s*\d{{4}}\)", t):
                self.achar("R128", b)
            else:
                for r in b.obj.runs:
                    if "et al" in r.text and self.fmt.italico_run(r, b.obj):
                        self.achar("R128", b, "et al. em itálico")
                        break
            # R129 parentetica abrindo frase
            if re.search(r"(^|[.!?]\s+)\([A-ZÀ-Ý][^()]*\d{4}\)\s+[a-zà-ÿ]", t):
                self.achar("R129", b)
            # R130 e R131 grupos
            for m in re.finditer(r"\(([^()]*\d{4}[^()]*;[^()]*)\)", t):
                partes = [p.strip() for p in m.group(1).split(";")]
                info = []
                for p in partes:
                    multi = bool(re.search(r"\s+e\s+|et al", p))
                    info.append((multi, norm(p.split(",")[0].split(" e ")[0].replace(" et al.", ""))))
                if any(info[i][0] and not info[i + 1][0] for i in range(len(info) - 1)):
                    self.achar("R130", b, "obra de um autor depois de obra de vários autores")
                else:
                    simples = [x[1] for x in info if not x[0]]
                    if simples != sorted(simples):
                        self.achar("R130", b, "fora da ordem alfabética")
            for nome, anos, forma, tr in cits:
                nums = [int(a[:4]) for a in anos if a[:4].isdigit()]
                if nums != sorted(nums):
                    self.achar("R131", b, tr)
        # R115 e R116 cruzamento
        if not ents:
            if citadas:
                self.nao_conferida("R115", "Seção Referências não encontrada.")
            return
        idx_ref = defaultdict(list)
        for e in ents:
            for chave in {norm(e["sobrenome"]), norm(e["sigla"] or "")}:
                if chave:
                    idx_ref[chave].append(e)
        usadas = set()
        for nome, anos, b in citadas:
            cand = idx_ref.get(norm(nome), [])
            if not cand:
                # sobrenome composto (Assaf Neto) ou palavra anterior capturada (Segundo Ballou)
                toks = nome.split()
                for i in range(len(toks)):
                    cand = idx_ref.get(norm(" ".join(toks[i:])), []) or idx_ref.get(norm(toks[i]), [])
                    if cand:
                        break
            if not cand:
                self.achar("R115", b, f"citação sem referência: {nome}")
                continue
            for a in anos:
                exato = [e for e in cand if (e["ano"] or "") == a]
                if exato:
                    usadas.update(id(e) for e in exato)
                else:
                    sem_sufixo = [e for e in cand if (e["ano"] or "")[:4] == a[:4]]
                    if sem_sufixo:
                        usadas.update(id(e) for e in sem_sufixo)
                        if a != (sem_sufixo[0]["ano"] or ""):
                            self.achar("R116", b, f"{nome} {a}")
                    else:
                        self.achar("R116", b, f"{nome} {a} sem referência com esse ano")
                        usadas.update(id(e) for e in cand)
        for e in ents:
            if id(e) not in usadas:
                self.achar("R115", e["bloco"], f"referência não citada: {e['sobrenome']}")
        vistos = defaultdict(list)
        for e in ents:
            if e["ano"]:
                vistos[(norm(e["sobrenome"]), e["ano"])].append(e)
        for (s, a), lst in vistos.items():
            if len(lst) > 1:
                self.achar("R116", lst[1]["bloco"], f"{s} {a} repetido sem sufixo")

    # ------------------------------------------------------------ texto geral
    def r_texto(self):
        corpo = [b for b in self.blocos if not b.tabela and b.secao in SECOES_TEXTUAIS and b.papel == "CORPO"]
        for b in corpo:
            t = b.texto
            if re.search(r"\b\d{1,2}h(?!\d{2}min)(\d{1,2})?(min)?\b", t) and not re.search(r"\b\d{2}h\d{2}min\b", t) \
                    or re.search(r"\b\d{2}h\d{2}(?!min)\b", t) \
                    or re.search(r"(?:\b[àa]s|\bdas|\bat[ée]|\bentre)\s+([01]?\d|2[0-3]):[0-5]\d\b", t) \
                    or re.search(r"\b\d(h|:)\d{2}", t):
                self.achar("R023", b)
            if re.search(r"\b\d{1,2}/\d{1,2}/\d{2,4}\b", t) or \
                    re.search(rf"\b\d{{1,2}}\s+de\s+({MESES_EXT})\s+de\s+\d{{4}}", t, re.I) or \
                    re.search(rf"\b\d{{1,2}}\s+({MESES_ABREV})\s+\d{{4}}", t) or \
                    re.search(r"\b\d{1,2}\s+mai\.\s+\d{4}", t):
                self.achar("R024", b)

    def r_siglas(self):
        excecoes = {"USP", "ESALQ", "MBA", "TCC"} | set(getattr(self, "excecoes_siglas", set()))
        ordem = [b for b in self.blocos if not b.tabela and b.secao in SECOES_TEXTUAIS and
                 b.papel in ("CORPO", "SUBTITULO", "LEG_FIG", "TIT_TAB", "NOTA")]
        primeira = {}
        definidas = {}
        usos = defaultdict(int)
        for b in ordem:
            t = b.texto
            for m in re.finditer(r"\[([A-Z][A-Z0-9]{1,})\]", t):
                definidas.setdefault(m.group(1), b)
            limpo = re.sub(r"\([^()]*\d{4}[^()]*\)", " ", t)  # tira citacoes autor-ano
            for m in re.finditer(r"(?<![\[\w])([A-Z][A-Z0-9]{1,}s?)(?![\]\w])", limpo):
                s = m.group(1)
                s = s[:-1] if s.endswith("s") and s[:-1].isupper() else s
                if s in excecoes or ROMANOS.match(s) or len(s) < 2 or not re.search(r"[A-Z].*[A-Z]", s):
                    continue
                usos[s] += 1
                primeira.setdefault(s, b)
        for s, b in primeira.items():
            d = definidas.get(s)
            if d is None:
                self.achar("R026", b, f"{s} sem definição")
            elif d.idx > b.idx:
                self.achar("R025", b, f"{s} usada antes da definição")
        for s, d in definidas.items():
            if usos.get(s, 0) == 0 and d.papel == "CORPO":
                self.achar("R026", d, f"{s} definida e não reutilizada")
        self.observacoes.append("R025 e R026 usam uma lista mínima de exceções (USP, ESALQ, MBA, TCC e algarismos romanos). "
                                "Siglas de uso corrente podem gerar falso positivo.")

    def r_apendices(self):
        aps = [b for b in self.titulos if b.chave == "APEND"]
        for b in aps:
            t = b.texto.strip()
            if norm(t) in ("apendice", "anexo", "apendices", "anexos"):
                continue
            if not re.match(r"^(Apêndice|Anexo) [A-Z]\. \S", t):
                self.achar("R134", b)
        # numeracao reinicia
        for ap in aps:
            prox_tit = next((x.idx for x in self.titulos if x.idx > ap.idx), len(self.blocos))
            for papel, rx in (("LEG_FIG", r"^Figura\s+(\d+)"), ("TIT_TAB", r"^Tabela\s+(\d+)")):
                primeiro = next((x for x in self.blocos[ap.idx:prox_tit] if not x.tabela and x.papel == papel), None)
                if primeiro is not None and re.match(rx, primeiro.texto).group(1) != "1":
                    self.achar("R135", primeiro)

    def r_etica(self):
        rx_caae = re.compile(r"\b\d{8}\.\d\.\d{4}\.\d{4}\b")
        for b in self.blocos:
            if b.tabela or not b.texto:
                continue
            t = b.texto
            mencao = re.search(r"\bCAAE\b|aprovad[oa]s?\s+pel[oa]\s+(Comit[eê]|CEP|CEUA|CEAP)|parecer consubstanciado", t, re.I)
            if mencao and not rx_caae.search(t):
                self.achar("R139", b, "menção ética sem número de CAAE")
            elif rx_caae.search(t):
                self.observacoes.append(f"R139 encontrou um número de CAAE em '{trecho(t, 50)}'. Confira com o certificado.")

    def r_template(self):
        for b in self.blocos:
            if b.tabela:
                continue
            tl = b.texto.lower()
            if not tl:
                continue
            if any(m in tl for m in MARCADORES_TEMPLATE) or re.search(r"\.{20,}", tl):
                self.achar("R142", b, "texto do template")
                if b in self.folha_rosto:
                    self.achar("R071", b, "marcador do template")
                continue
            for m in re.finditer(r"\[([^\]]+)\]|\{([^}]+)\}", b.texto):
                dentro = m.group(1) or m.group(2)
                if re.search(r"[a-zà-ÿ]", dentro) and not re.fullmatch(r"[A-Z][A-Za-z0-9]*", dentro) and dentro != "...":
                    self.achar("R142", b, f"marcador {m.group(0)}")
                    break
        try:
            if any(rel.reltype.endswith("/comments") for rel in self.doc.part.rels.values()):
                n = sum(1 for _ in self.doc.comments) if hasattr(self.doc, "comments") else 0
                if n:
                    self.achar("R142", self.ancora_doc(), f"{n} comentário(s) já existente(s) no documento")
        except Exception:
            pass

    def r_estrutura(self):
        previstos = PREVISTOS[self.etapa]
        for b in self.titulos:
            if b.chave not in previstos:
                self.achar("R160", b, f"seção {b.texto} fora do template da etapa")
        for b in self.blocos:
            if b.tabela or not b.texto:
                continue
            if b.papel in ("SUBTITULO", "CORPO") and len(palavras(b.texto)) <= 5 and self.todo_negrito(b.obj) \
                    and VEDADOS.match(norm(b.texto)):
                self.achar("R160", b, f"seção {b.texto} fora do template")

    # ---------------------------------------------------------------- saida
    def ancora_runs(self, bloco):
        if bloco is None:
            return None
        if bloco.tabela:
            for row in bloco.obj.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        rs = [r for r in p.runs if r.text]
                        if rs:
                            return rs[0], rs[-1]
            ant = self.prox(bloco.idx, -1)
            return self.ancora_runs(ant) if ant is not None and not ant.tabela else None
        rs = [r for r in bloco.obj.runs if r.text] or bloco.obj.runs
        if not rs:
            rs = [bloco.obj.add_run("")]
        return rs[0], rs[-1]

    def gravar(self, saida):
        if not TEM_COMENTARIO:
            self.observacoes.append("A versão instalada do python-docx não grava comentários. O relatório saiu completo, "
                                    "mas o arquivo comentado não foi gerado. Atualize com pip install -U \"python-docx>=1.2\".")
            return 0
        por_regra = defaultdict(int)
        gravados = 0
        for rid, bloco, detalhe in self.achados:
            por_regra[rid] += 1
            if por_regra[rid] > self.max:
                continue
            ancora = self.ancora_runs(bloco)
            if ancora is None:
                continue
            ini, fim = ancora
            corpo = self.regras[rid]["comentario"] + "\n" + ASSINATURA
            self.doc.add_comment([ini, fim] if ini is not fim else ini, text=corpo,
                                 author=AUTOR, initials=INICIAIS)
            gravados += 1
        self.doc.save(str(saida))
        return gravados

    def relatorio(self):
        itens = []
        for rid, bloco, detalhe in self.achados:
            r = self.regras[rid]
            local = "Documento" if bloco is None else (
                f"{nome_secao(bloco.secao)}, tabela" if bloco.tabela else f"{nome_secao(bloco.secao)}, \"{trecho(bloco.texto) or '(elemento sem texto)'}\"")
            itens.append({"id": rid, "localizacao": local, "requisito": r["regra"], "gravidade": r["severidade"],
                          "correcao": r["corrigir"], "comentario": r["comentario"], "fonte": r["fonte"],
                          "edicao": r["edicao"], "detalhe": detalhe})
        ordem = {"Crítico": 0, "Ajustar": 1, "Recomendação": 2}
        itens.sort(key=lambda x: (ordem.get(x["gravidade"], 3), x["id"]))
        return {"arquivo": self.caminho.name, "etapa": self.etapa,
                "regras_aplicadas": sorted(self.regras), "achados": itens,
                "contagem_por_regra": dict(sorted(self.contagem.items())),
                "nao_conferidas": self.nao_conferidas, "observacoes": sorted(set(self.observacoes)),
                "limite_de_comentarios_por_regra": self.max}


NOMES = {"FRENTE": "Folha de rosto", "RESUMO": "Resumo", "RESUMO_TRAD": "Resumo traduzido", "INTRO": "Introdução",
         "OBJETIVO": "Objetivo", "METODO": "Metodologia", "RESULT": "Resultados", "RESESP": "Resultados Esperados",
         "CRONO": "Cronograma", "CONCL": "Conclusão", "AGRAD": "Agradecimentos", "REF": "Referências",
         "APEND": "Apêndices e Anexos", None: "Documento"}


def nome_secao(chave):
    return NOMES.get(chave, chave or "Documento")


def texto_relatorio(rel):
    linhas = [f"Conferência determinística de {rel['arquivo']} (etapa {rel['etapa']})", ""]
    if not rel["achados"]:
        linhas.append("Nenhum problema encontrado nas regras determinísticas conferidas.")
    for i, a in enumerate(rel["achados"], 1):
        linhas.append(f"{i}. [{a['gravidade']}] {a['id']} | {a['localizacao']}")
        linhas.append(f"   Requisito {a['requisito']}")
        linhas.append(f"   Correção {a['correcao']}")
        linhas.append(f"   Fonte {a['fonte']}, edição {a['edicao']}" + (f" | {a['detalhe']}" if a["detalhe"] else ""))
    if rel["nao_conferidas"]:
        linhas += ["", "Regras determinísticas não conferidas no .docx"]
        for rid, motivo in sorted(rel["nao_conferidas"].items()):
            linhas.append(f"- {rid} {motivo}")
    if rel["observacoes"]:
        linhas += ["", "Observações"] + [f"- {o}" for o in rel["observacoes"]]
    linhas += ["", f"Comentários gravados no documento até {rel['limite_de_comentarios_por_regra']} por regra. "
                   "A contagem completa está acima."]
    return "\n".join(linhas)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Conferência determinística de TCC MBA USP/ESALQ")
    ap.add_argument("docx", help="arquivo .docx do aluno")
    ap.add_argument("--etapa", required=True, choices=["projeto", "preliminar", "final"])
    ap.add_argument("--saida", help="arquivo de saída com comentários (padrão: <nome>_conferido.docx)")
    ap.add_argument("--regras", help="caminho de regras.json (padrão: ../references/regras.json)")
    ap.add_argument("--json", action="store_true", help="imprime o relatório em JSON")
    ap.add_argument("--max-por-regra", type=int, default=5, help="limite de comentários gravados por regra")
    ap.add_argument("--excecoes-siglas", default="", help="siglas a ignorar, separadas por vírgula")
    a = ap.parse_args(argv)

    entrada = Path(a.docx)
    if not entrada.exists() or entrada.suffix.lower() != ".docx":
        sys.exit("Informe um arquivo .docx existente.")
    regras_path = Path(a.regras) if a.regras else Path(__file__).resolve().parent.parent / "references" / "regras.json"
    regras = json.loads(regras_path.read_text(encoding="utf-8"))["regras"]
    conf = Conferencia(entrada, a.etapa, regras, a.max_por_regra)
    conf.excecoes_siglas = {s.strip().upper() for s in a.excecoes_siglas.split(",") if s.strip()}
    conf.conferir()
    saida = Path(a.saida) if a.saida else entrada.with_name(entrada.stem + "_conferido.docx")
    n = conf.gravar(saida)
    rel = conf.relatorio()
    rel["saida"] = str(saida) if TEM_COMENTARIO else None
    rel["comentarios_gravados"] = n
    if a.json:
        print(json.dumps(rel, ensure_ascii=False, indent=1))
    else:
        print(texto_relatorio(rel))
        if TEM_COMENTARIO:
            print(f"\nArquivo com comentários gravado em {saida}")


if __name__ == "__main__":
    main()

import base64
import io
import json
import mimetypes
import os
import re
import tempfile
from collections import defaultdict
from datetime import datetime

import streamlit as st
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from openai import OpenAI
from PIL import Image as PILImage
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

st.set_page_config(
    page_title="Gerador de Laudos da Geovanna",
    layout="wide",
)


def obter_api_key() -> str:
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key
    try:
        secret_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
        if secret_key:
            return secret_key
    except Exception:
        pass
    return ""


API_KEY = obter_api_key()
if not API_KEY:
    st.error(
        "Chave GEMINI_API_KEY não configurada. Adicione-a em Settings → Secrets no "
        "Streamlit Community Cloud ou na variável de ambiente GEMINI_API_KEY."
    )
    st.stop()

modelo = OpenAI(
    api_key=API_KEY,
    base_url="https://generativelanguage.googleapis.com/v1beta/openai/",
)

SYSTEM_PROMPT = """
Você é um Arquiteto e Urbanista / Engenheiro Diagnóstico sênior, especialista em Inspeção Predial
conforme a Norma de Inspeção Predial do IBAPE e a ABNT NBR 5674.

Analise as fotografias da vistoria e os dados fornecidos e responda EXCLUSIVAMENTE com um JSON válido
(sem markdown ```json, sem comentários fora do JSON e SEM NOTAÇÃO LATEX como $, \\text, \\times).

Estrutura obrigatória do JSON:
{
  "introducao": "string",
  "metodologia_complemento": "string",
  "fotos": [
    {
      "numero": 1,
      "arquivo": "nome_arquivo.jpg",
      "sistema": "Fachada e revestimentos externos | Estrutura | Cobertura e telhado | Instalações | Outros",
      "local": "string",
      "nao_conformidade": "string",
      "causa_provavel": "string",
      "classificacao_tipo": "Anomalia | Falha",
      "classificacao_subtipo": "Funcional | Endógena | Exógena | Natural | Planejamento | Execução | Operacional | Gerencial",
      "criticidade": "Crítico | Regular | Mínimo",
      "g": 6,
      "u": 6,
      "t": 8,
      "recomendacao_tecnica": "string"
    }
  ],
  "avaliacao_manutencao_texto": "string",
  "avaliacao_manutencao_status": "Atende | Atende parcialmente | Não atende",
  "avaliacao_uso_status": "Uso regular | Uso irregular",
  "recomendacoes_gerais": ["string"],
  "conclusao_texto": "string",
  "grau_risco_global": "Crítico | Regular | Mínimo",
  "responsabilidades_texto": "string"
}

Regras:
- Use apenas escalas GUT válidas: 1, 3, 6, 8 ou 10.
- Nunca invente patologias invisíveis nas fotos. Se não houver anomalia aparente, registre
  "Vista geral / Sem não conformidade aparente" com criticidade "Mínimo" e g=1, u=1, t=1.
"""


def bytes_para_data_url(conteudo: bytes, nome_arquivo: str) -> str:
    mime_type, _ = mimetypes.guess_type(nome_arquivo)
    if not mime_type:
        mime_type = "image/jpeg"
    b64 = base64.b64encode(conteudo).decode("utf-8")
    return f"data:{mime_type};base64,{b64}"


def limpar_texto(texto: str) -> str:
    texto = str(texto or "")
    texto = texto.replace("\\times", "×")
    texto = re.sub(r"\\text\{([^}]*)\}", r"\1", texto)
    texto = texto.replace("$$", "").replace("$", "")
    return texto.strip()


def esc(texto: str) -> str:
    t = limpar_texto(texto)
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def extrair_json(resposta: str) -> dict:
    limpo = resposta.strip()
    limpo = re.sub(r"^```(?:json)?\s*", "", limpo)
    limpo = re.sub(r"\s*```$", "", limpo)
    try:
        return json.loads(limpo)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", limpo, re.DOTALL)
        if not match:
            raise ValueError("A resposta do modelo não veio em formato JSON válido.")
        return json.loads(match.group(0))


def ordinal_pt(n: int) -> str:
    return f"{n}º"


# ---------------------------------------------------------
# FUNÇÕES AUXILIARES PARA WORD (.DOCX)
# ---------------------------------------------------------
def set_cell_background(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_page_number_field(paragraph):
    run = paragraph.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    run_sep = paragraph.add_run(" / ")
    run_sep.font.size = Pt(8)
    run_sep.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    run_tot = paragraph.add_run()
    fldChar4 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText2 = parse_xml(r'<w:instrText %s xml:space="preserve"> NUMPAGES </w:instrText>' % nsdecls("w"))
    fldChar5 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar6 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run_tot._r.append(fldChar4)
    run_tot._r.append(instrText2)
    run_tot._r.append(fldChar5)
    run_tot._r.append(fldChar6)
    run_tot.font.size = Pt(8)
    run_tot.font.color.rgb = RGBColor(0x55, 0x55, 0x55)


def gerar_docx_bytes(d: dict, meta: dict, fotos_info: list[dict]) -> bytes:
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Arial"
    style_normal.font.size = Pt(9.5)
    style_normal.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)

    edificacao = meta.get("nome_imovel") or "Edificação"
    data_hora = meta.get("data_vistoria") or ""
    nivel = meta.get("nivel_inspecao") or ""

    header = section.header
    hp = header.paragraphs[0]
    hp.paragraph_format.space_after = Pt(4)
    hr1 = hp.add_run(f"{data_hora}    Laudo Técnico de Inspeção Predial ({nivel})    |    {edificacao}")
    hr1.font.size = Pt(8)
    hr1.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    footer = section.footer
    ftbl = footer.add_table(rows=1, cols=2, width=Cm(18.0))
    ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    p_left = ftbl.cell(0, 0).paragraphs[0]
    r_left = p_left.add_run("IBAPE / ABNT NBR 5674")
    r_left.font.size = Pt(8)
    r_left.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    p_right = ftbl.cell(0, 1).paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_page_number_field(p_right)

    def add_sec_title(texto: str):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run(texto)
        r.bold = True
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0x11, 0x18, 0x27)
        return p

    pt = doc.add_paragraph()
    pt.paragraph_format.space_after = Pt(4)
    rt = pt.add_run("LAUDO TÉCNICO DE INSPEÇÃO PREDIAL")
    rt.bold = True
    rt.font.size = Pt(18)
    rt.font.color.rgb = RGBColor(0x11, 0x18, 0x27)

    ps1 = doc.add_paragraph()
    ps1.paragraph_format.space_after = Pt(2)
    rs1 = ps1.add_run(limpar_texto(meta.get("nome_imovel") or "Edificação"))
    rs1.bold = True
    rs1.font.size = Pt(12)
    rs1.font.color.rgb = RGBColor(0x37, 0x41, 0x51)

    ps2 = doc.add_paragraph()
    ps2.paragraph_format.space_after = Pt(12)
    rs2 = ps2.add_run(limpar_texto(meta.get("endereco") or ""))
    rs2.font.size = Pt(11)
    rs2.font.color.rgb = RGBColor(0x37, 0x41, 0x51)

    add_sec_title("1. INTRODUÇÃO")
    doc.add_paragraph(limpar_texto(d.get("introducao", "")))

    add_sec_title("2. CONSIDERAÇÕES INICIAIS")
    dados_ini = [
        ("Imóvel / Edificação", limpar_texto(meta.get("nome_imovel") or "-")),
        ("Cliente", limpar_texto(f"{meta.get('cliente') or '-'} ({meta.get('cliente_tipo')})")),
        ("Tipo de Imóvel", limpar_texto(meta.get("tipo_imovel") or "-")),
        ("Endereço", limpar_texto(meta.get("endereco") or "-")),
        ("Idade aproximada", limpar_texto(meta.get("idade") or "-")),
        ("Pavimentos", limpar_texto(meta.get("pavimentos") or "-")),
        ("Data da vistoria", limpar_texto(meta.get("data_vistoria") or "")),
        ("Nível de inspeção", limpar_texto(meta.get("nivel_inspecao") or "")),
        ("Responsável técnico", limpar_texto(f"{meta.get('responsavel') or '-'} {meta.get('registro') or ''}".strip())),
        ("Observações", limpar_texto(meta.get("obs") or "Nenhuma")),
    ]
    t_ini = doc.add_table(rows=len(dados_ini), cols=2)
    t_ini.style = "Table Grid"
    t_ini.autofit = False
    for i, (k, v) in enumerate(dados_ini):
        c0, c1 = t_ini.cell(i, 0), t_ini.cell(i, 1)
        c0.width = Cm(5.0)
        c1.width = Cm(13.0)
        set_cell_background(c0, "F9FAFB")
        set_cell_margins(c0, top=60, bottom=60, left=100, right=100)
        set_cell_margins(c1, top=60, bottom=60, left=100, right=100)
        rk = c0.paragraphs[0].add_run(k)
        rk.bold = True
        rk.font.size = Pt(9)
        rv = c1.paragraphs[0].add_run(v)
        rv.font.size = Pt(9)

    add_sec_title("3. METODOLOGIA")
    pm = doc.add_paragraph()
    pm.add_run(
        "A inspeção baseia-se na verificação visual e no registro fotográfico dos sistemas construtivos, "
        "de acordo com as diretrizes do IBAPE e da NBR 5674. Esta inspeção foi realizada no "
    )
    rm_n = pm.add_run(limpar_texto(meta.get("nivel_inspecao") or ""))
    rm_n.bold = True
    pm.add_run(". " + limpar_texto(d.get("metodologia_complemento", "")))

    for titulo_risco, desc_risco in [
        ("Grau de risco crítico:", " danos contra saúde/segurança, perda excessiva de desempenho."),
        ("Grau de risco regular:", " perda parcial de desempenho e funcionalidade, deterioração precoce."),
        ("Grau de risco mínimo:", " pequenas perdas de desempenho, principalmente estéticas."),
    ]:
        pr = doc.add_paragraph("• ")
        rr = pr.add_run(titulo_risco)
        rr.bold = True
        pr.add_run(desc_risco)
    doc.add_paragraph("A priorização segue o método GUT (Gravidade × Urgência × Tendência).")

    doc.add_page_break()
    add_sec_title("4. RELATÓRIO FOTOGRÁFICO E NÃO CONFORMIDADES")

    fotos_dados = d.get("fotos", [])
    itens_gut = []
    temp_files = []

    try:
        for idx, item in enumerate(fotos_dados, start=1):
            num = item.get("numero", idx)
            g = int(item.get("g", 1))
            u = int(item.get("u", 1))
            t = int(item.get("t", 1))
            gut_total = g * u * t
            desc_nc = limpar_texto(item.get("nao_conformidade", ""))
            sistema = limpar_texto(item.get("sistema", "Outros"))
            local = limpar_texto(item.get("local", "-"))
            rec = limpar_texto(item.get("recomendacao_tecnica", "-"))
            crit = limpar_texto(item.get("criticidade", "Mínimo"))
            classif = (
                f"{limpar_texto(item.get('classificacao_tipo', 'Anomalia'))} · "
                f"{limpar_texto(item.get('classificacao_subtipo', ''))}"
            )

            itens_gut.append(
                {
                    "numero": num,
                    "descricao": desc_nc,
                    "sistema": sistema,
                    "criticidade": crit,
                    "gut": gut_total,
                }
            )

            card = doc.add_table(rows=4, cols=3)
            card.style = "Table Grid"
            card.autofit = False

            c_head = card.cell(0, 0).merge(card.cell(0, 2))
            set_cell_background(c_head, "F3F4F6")
            set_cell_margins(c_head, top=60, bottom=60, left=100, right=100)
            ph = c_head.paragraphs[0]
            ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rh = ph.add_run(f"FOTO Nº {num}")
            rh.bold = True
            rh.font.size = Pt(9.5)

            c_nc_lbl = card.cell(1, 0)
            c_nc_val = card.cell(1, 1).merge(card.cell(1, 2))
            set_cell_margins(c_nc_lbl, top=60, bottom=60, left=100, right=100)
            set_cell_margins(c_nc_val, top=60, bottom=60, left=100, right=100)
            rlbl = c_nc_lbl.paragraphs[0].add_run("Não conformidade")
            rlbl.bold = True
            rlbl.font.size = Pt(8.5)
            rval = c_nc_val.paragraphs[0].add_run(desc_nc)
            rval.font.size = Pt(8.5)

            c_img = card.cell(2, 0)
            c_det = card.cell(2, 1).merge(card.cell(2, 2))
            c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            c_det.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(c_img, top=80, bottom=80, left=80, right=80)
            set_cell_margins(c_det, top=80, bottom=80, left=100, right=100)

            foto_info = fotos_info[idx - 1] if idx - 1 < len(fotos_info) else None
            p_img = c_img.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if foto_info and foto_info.get("bytes"):
                suffix = os.path.splitext(foto_info["nome"])[1] or ".jpg"
                tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
                tmp.write(foto_info["bytes"])
                tmp.close()
                temp_files.append(tmp.name)

                with PILImage.open(tmp.name) as im:
                    w, h = im.size
                escala = min(8.0 / w, 5.2 / h)
                p_img.add_run().add_picture(tmp.name, width=Cm(w * escala), height=Cm(h * escala))
            else:
                p_img.add_run("Sem imagem").font.size = Pt(8.5)

            p_det = c_det.paragraphs[0]
            for lbl, val in [("Sistema: ", sistema), ("Local: ", local), ("Recomendação técnica: ", rec)]:
                r_l = p_det.add_run(lbl)
                r_l.bold = True
                r_l.font.size = Pt(8.5)
                r_v = p_det.add_run(val + ("\n\n" if lbl != "Recomendação técnica: " else ""))
                r_v.font.size = Pt(8.5)

            rodape_itens = [
                ("Classificação: ", classif),
                ("Criticidade: ", crit),
                ("GUT: ", f"{gut_total} ({g}×{u}×{t})"),
            ]
            for c_i, (lbl, val) in enumerate(rodape_itens):
                cell_r = card.cell(3, c_i)
                set_cell_background(cell_r, "F9FAFB")
                set_cell_margins(cell_r, top=60, bottom=60, left=80, right=80)
                pr = cell_r.paragraphs[0]
                rl = pr.add_run(lbl)
                rl.bold = True
                rl.font.size = Pt(8.5)
                rv = pr.add_run(val)
                rv.font.size = Pt(8.5)

            larguras = [Cm(8.6), Cm(4.7), Cm(4.7)]
            for row in card.rows:
                row.cells[0].width = larguras[0]

            doc.add_paragraph().paragraph_format.space_after = Pt(6)

        doc.add_page_break()
        add_sec_title("5. INDICAÇÃO DE PRIORIDADE")
        p51 = doc.add_paragraph()
        p51.add_run("5.1 Geral").bold = True

        ordenados = sorted(itens_gut, key=lambda x: x["gut"], reverse=True)
        t_gut = doc.add_table(rows=1 + len(ordenados), cols=4)
        t_gut.style = "Table Grid"
        headers_gut = ["Descrição", "Ordem", "GUT", "Foto"]
        widths_gut = [Cm(11.5), Cm(2.0), Cm(2.2), Cm(2.3)]
        for ci, h_txt in enumerate(headers_gut):
            c = t_gut.cell(0, ci)
            c.width = widths_gut[ci]
            set_cell_background(c, "E5E7EB")
            set_cell_margins(c, top=60, bottom=60, left=80, right=80)
            p = c.paragraphs[0]
            if ci > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(h_txt)
            r.bold = True
            r.font.size = Pt(8.5)

        for pos, it in enumerate(ordenados, start=1):
            vals = [it["descricao"], ordinal_pt(pos), str(it["gut"]), str(it["numero"])]
            for ci, v_txt in enumerate(vals):
                c = t_gut.cell(pos, ci)
                c.width = widths_gut[ci]
                set_cell_margins(c, top=50, bottom=50, left=80, right=80)
                p = c.paragraphs[0]
                if ci > 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(v_txt)
                r.font.size = Pt(8.5)

        doc.add_paragraph().paragraph_format.space_after = Pt(4)
        p52 = doc.add_paragraph()
        p52.add_run("5.2 Separado por sistemas").bold = True

        por_sistema = defaultdict(list)
        for pos, it in enumerate(ordenados, start=1):
            por_sistema[it["sistema"]].append((pos, it))

        widths_s = [Cm(11.5), Cm(2.0), Cm(2.7), Cm(1.8)]
        for sist, lista_s in por_sistema.items():
            t_s = doc.add_table(rows=1 + len(lista_s), cols=4)
            t_s.style = "Table Grid"
            for ci, h_txt in enumerate([sist, "Ordem", "Criticidade", "Foto"]):
                c = t_s.cell(0, ci)
                c.width = widths_s[ci]
                set_cell_background(c, "F3F4F6")
                set_cell_margins(c, top=50, bottom=50, left=80, right=80)
                p = c.paragraphs[0]
                if ci > 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(h_txt)
                r.bold = True
                r.font.size = Pt(8.5)

            for ri, (pos, it) in enumerate(lista_s, start=1):
                vals = [it["descricao"], ordinal_pt(pos), it["criticidade"], str(it["numero"])]
                for ci, v_txt in enumerate(vals):
                    c = t_s.cell(ri, ci)
                    c.width = widths_s[ci]
                    set_cell_margins(c, top=50, bottom=50, left=80, right=80)
                    p = c.paragraphs[0]
                    if ci > 0:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    r = p.add_run(v_txt)
                    r.font.size = Pt(8.5)
            doc.add_paragraph().paragraph_format.space_after = Pt(2)

        add_sec_title("6. AVALIAÇÃO DA MANUTENÇÃO")
        doc.add_paragraph(limpar_texto(d.get("avaliacao_manutencao_texto", "")))
        p6 = doc.add_paragraph("A manutenção é classificada como: ")
        r6 = p6.add_run(limpar_texto(d.get("avaliacao_manutencao_status", "")))
        r6.bold = True
        p6.add_run(".")

        add_sec_title("7. AVALIAÇÃO DAS CONDIÇÕES DE USO")
        doc.add_paragraph(limpar_texto(d.get("avaliacao_uso_status", "Uso regular.")))

        add_sec_title("8. RECOMENDAÇÕES GERAIS E DE SUSTENTABILIDADE")
        for rec in d.get("recomendacoes_gerais", []):
            doc.add_paragraph(f"• {limpar_texto(rec)}")

        add_sec_title("9. CONCLUSÃO")
        doc.add_paragraph(limpar_texto(d.get("conclusao_texto", "")))
        p9 = doc.add_paragraph()
        p9.add_run("Grau de risco global: ").bold = True
        p9.add_run(limpar_texto(d.get("grau_risco_global", "")))

        add_sec_title("10. RESPONSABILIDADES E RESSALVAS")
        doc.add_paragraph(limpar_texto(d.get("responsabilidades_texto", "")))
        p_ass = doc.add_paragraph()
        p_ass.paragraph_format.space_before = Pt(12)
        p_ass.add_run(f"{meta.get('data_vistoria') or ''}\n")
        r_resp = p_ass.add_run(limpar_texto(meta.get("responsavel") or "Responsável Técnico"))
        r_resp.bold = True
        p_ass.add_run(f"\n{limpar_texto(meta.get('registro') or '')}")

        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()
    finally:
        for path in temp_files:
            try:
                os.remove(path)
            except OSError:
                pass


# ---------------------------------------------------------
# FUNÇÕES PARA PDF (REPORTLAB)
# ---------------------------------------------------------
class CanvasNumerado(rl_canvas.Canvas):
    def __init__(self, *args, meta_pdf=None, **kwargs):
        super().__init__(*args, **kwargs)
        self._meta_pdf = meta_pdf or {}
        self._estados_paginas = []

    def showPage(self):
        self._estados_paginas.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._estados_paginas)
        for estado in self._estados_paginas:
            self.__dict__.update(estado)
            self._desenhar_cabecalho_rodape_final(total)
            super().showPage()
        super().save()

    def _desenhar_cabecalho_rodape_final(self, total_paginas: int):
        self.saveState()
        largura, altura = A4
        edificacao = self._meta_pdf.get("nome_imovel") or "Edificação"
        data_hora = self._meta_pdf.get("data_vistoria") or ""
        nivel = self._meta_pdf.get("nivel_inspecao") or ""

        self.setFont("Helvetica", 8)
        self.setFillColor(colors.HexColor("#555555"))
        self.drawString(
            1.5 * cm,
            altura - 1.0 * cm,
            f"{data_hora}    Laudo Técnico de Inspeção Predial ({nivel})",
        )
        self.drawRightString(largura - 1.5 * cm, altura - 1.0 * cm, edificacao)

        self.drawString(1.5 * cm, 1.0 * cm, "IBAPE / ABNT NBR 5674")
        self.drawRightString(
            largura - 1.5 * cm,
            1.0 * cm,
            f"{self._pageNumber} / {total_paginas}",
        )
        self.restoreState()


def gerar_pdf_bytes(d: dict, meta: dict, fotos_info: list[dict]) -> bytes:
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=1.5 * cm,
        rightMargin=1.5 * cm,
        topMargin=1.8 * cm,
        bottomMargin=1.8 * cm,
    )
    styles = getSampleStyleSheet()
    st_titulo = ParagraphStyle(
        "T", parent=styles["Heading1"], fontSize=18, textColor=colors.HexColor("#111827"), spaceAfter=4
    )
    st_sub = ParagraphStyle(
        "S", parent=styles["Normal"], fontSize=12, textColor=colors.HexColor("#374151"), spaceAfter=14
    )
    st_sec = ParagraphStyle(
        "Sec", parent=styles["Heading2"], fontSize=12, textColor=colors.HexColor("#111827"), spaceBefore=12, spaceAfter=6
    )
    st_body = ParagraphStyle(
        "B", parent=styles["Normal"], fontSize=9.5, leading=13, textColor=colors.HexColor("#1F2937"), spaceAfter=5
    )
    st_cell = ParagraphStyle(
        "C", parent=styles["Normal"], fontSize=8.5, leading=11.5, textColor=colors.HexColor("#111827")
    )
    st_bold = ParagraphStyle("CB", parent=st_cell, fontName="Helvetica-Bold")

    elementos = [
        Paragraph("LAUDO TÉCNICO DE INSPEÇÃO PREDIAL", st_titulo),
        Paragraph(
            esc(meta.get("nome_imovel") or "Edificação"),
            ParagraphStyle("E", parent=st_sub, fontName="Helvetica-Bold", spaceAfter=2),
        ),
        Paragraph(esc(meta.get("endereco") or ""), st_sub),
    ]

    elementos.append(Paragraph("1. INTRODUÇÃO", st_sec))
    elementos.append(Paragraph(esc(d.get("introducao", "")), st_body))

    elementos.append(Paragraph("2. CONSIDERAÇÕES INICIAIS", st_sec))
    dados_ini = [
        ["Imóvel / Edificação", esc(meta.get("nome_imovel") or "-")],
        ["Cliente", esc(f"{meta.get('cliente') or '-'} ({meta.get('cliente_tipo')})")],
        ["Tipo de Imóvel", esc(meta.get("tipo_imovel") or "-")],
        ["Endereço", esc(meta.get("endereco") or "-")],
        ["Idade aproximada", esc(meta.get("idade") or "-")],
        ["Pavimentos", esc(meta.get("pavimentos") or "-")],
        ["Data da vistoria", esc(meta.get("data_vistoria") or "")],
        ["Nível de inspeção", esc(meta.get("nivel_inspecao") or "")],
        [
            "Responsável técnico",
            esc(f"{meta.get('responsavel') or '-'} {meta.get('registro') or ''}".strip()),
        ],
        ["Observações", esc(meta.get("obs") or "Nenhuma")],
    ]
    t_ini = Table(dados_ini, colWidths=[5 * cm, 13 * cm])
    t_ini.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F9FAFB")),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("PADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    elementos.append(t_ini)

    elementos.append(Paragraph("3. METODOLOGIA", st_sec))
    met_texto = (
        "A inspeção baseia-se na verificação visual e no registro fotográfico dos sistemas construtivos, "
        "de acordo com as diretrizes do IBAPE e da NBR 5674. Esta inspeção foi realizada no "
        f"<b>{esc(meta.get('nivel_inspecao') or '')}</b>. " + esc(d.get("metodologia_complemento", ""))
    )
    elementos.append(Paragraph(met_texto, st_body))
    elementos.append(
        Paragraph("• <b>Grau de risco crítico:</b> danos contra saúde/segurança, perda excessiva de desempenho.", st_body)
    )
    elementos.append(
        Paragraph(
            "• <b>Grau de risco regular:</b> perda parcial de desempenho e funcionalidade, deterioração precoce.",
            st_body,
        )
    )
    elementos.append(
        Paragraph(
            "• <b>Grau de risco mínimo:</b> pequenas perdas de desempenho, principalmente estéticas.", st_body
        )
    )
    elementos.append(Paragraph("A priorização segue o método GUT (Gravidade × Urgência × Tendência).", st_body))

    elementos.append(PageBreak())
    elementos.append(Paragraph("4. RELATÓRIO FOTOGRÁFICO E NÃO CONFORMIDADES", st_sec))

    fotos_dados = d.get("fotos", [])
    itens_gut = []
    temp_files = []

    try:
        for idx, item in enumerate(fotos_dados, start=1):
            num = item.get("numero", idx)
            g = int(item.get("g", 1))
            u = int(item.get("u", 1))
            t = int(item.get("t", 1))
            gut_total = g * u * t
            desc_nc = limpar_texto(item.get("nao_conformidade", ""))
            sistema = limpar_texto(item.get("sistema", "Outros"))
            local = limpar_texto(item.get("local", "-"))
            rec = limpar_texto(item.get("recomendacao_tecnica", "-"))
            crit = limpar_texto(item.get("criticidade", "Mínimo"))
            classif = (
                f"{limpar_texto(item.get('classificacao_tipo', 'Anomalia'))} · "
                f"{limpar_texto(item.get('classificacao_subtipo', ''))}"
            )

            itens_gut.append(
                {
                    "numero": num,
                    "descricao": desc_nc,
                    "sistema": sistema,
                    "criticidade": crit,
                    "gut": gut_total,
                }
            )

            foto_info = fotos_info[idx - 1] if idx - 1 < len(fotos_info) else None
            cel_img = Paragraph("Sem imagem", st_cell)
            if foto_info and foto_info.get("bytes"):
                suffix = os.path.splitext(foto_info["nome"])[1] or ".jpg"
                tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
                tmp.write(foto_info["bytes"])
                tmp.close()
                temp_files.append(tmp.name)

                with PILImage.open(tmp.name) as im:
                    w, h = im.size
                escala = min(8.2 * cm / w, 5.2 * cm / h)
                cel_img = RLImage(tmp.name, width=w * escala, height=h * escala)

            dir_texto = Paragraph(
                f"<b>Sistema:</b> {esc(sistema)}<br/><br/>"
                f"<b>Local:</b> {esc(local)}<br/><br/>"
                f"<b>Recomendação técnica:</b> {esc(rec)}",
                st_cell,
            )

            card = Table(
                [
                    [Paragraph(f"<b>FOTO Nº {num}</b>", ParagraphStyle("FH", parent=st_bold, alignment=1)), ""],
                    [Paragraph("<b>Não conformidade</b>", st_bold), Paragraph(esc(desc_nc), st_cell)],
                    [cel_img, dir_texto],
                ],
                colWidths=[8.8 * cm, 9.2 * cm],
            )
            rodape_card = Table(
                [
                    [
                        Paragraph(f"<b>Classificação:</b> {esc(classif)}", st_cell),
                        Paragraph(f"<b>Criticidade:</b> {esc(crit)}", st_cell),
                        Paragraph(f"<b>GUT:</b> {gut_total} ({g}×{u}×{t})", st_cell),
                    ]
                ],
                colWidths=[6.0 * cm, 6.0 * cm, 6.0 * cm],
            )
            estilo_borda = [
                ("GRID", (0, 0), (-1, -1), 0.7, colors.HexColor("#9CA3AF")),
                ("SPAN", (0, 0), (1, 0)),
                ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#F3F4F6")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("PADDING", (0, 0), (-1, -1), 6),
            ]
            card.setStyle(TableStyle(estilo_borda))
            rodape_card.setStyle(
                TableStyle(
                    [
                        ("GRID", (0, 0), (-1, -1), 0.7, colors.HexColor("#9CA3AF")),
                        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F9FAFB")),
                        ("PADDING", (0, 0), (-1, -1), 6),
                    ]
                )
            )
            elementos.append(KeepTogether([card, rodape_card, Spacer(1, 0.45 * cm)]))

        elementos.append(PageBreak())
        elementos.append(Paragraph("5. INDICAÇÃO DE PRIORIDADE", st_sec))
        elementos.append(Paragraph("5.1 Geral", st_bold))

        ordenados = sorted(itens_gut, key=lambda x: x["gut"], reverse=True)
        linhas_gut = [["Descrição", "Ordem", "GUT", "Foto"]]
        for pos, it in enumerate(ordenados, start=1):
            linhas_gut.append(
                [
                    Paragraph(esc(it["descricao"]), st_cell),
                    ordinal_pt(pos),
                    str(it["gut"]),
                    str(it["numero"]),
                ]
            )
        t_gut = Table(linhas_gut, colWidths=[11.5 * cm, 2.0 * cm, 2.2 * cm, 2.3 * cm], repeatRows=1)
        t_gut.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E5E7EB")),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("ALIGN", (1, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("PADDING", (0, 0), (-1, -1), 5),
                ]
            )
        )
        elementos.append(t_gut)
        elementos.append(Spacer(1, 0.4 * cm))

        elementos.append(Paragraph("5.2 Separado por sistemas", st_bold))
        por_sistema = defaultdict(list)
        for pos, it in enumerate(ordenados, start=1):
            por_sistema[it["sistema"]].append((pos, it))

        for sist, lista_s in por_sistema.items():
            linhas_s = [[Paragraph(f"<b>{esc(sist)}</b>", st_cell), "Ordem", "Criticidade", "Foto"]]
            for pos, it in lista_s:
                linhas_s.append(
                    [
                        Paragraph(esc(it["descricao"]), st_cell),
                        ordinal_pt(pos),
                        esc(it["criticidade"]),
                        str(it["numero"]),
                    ]
                )
            t_s = Table(linhas_s, colWidths=[11.5 * cm, 2.0 * cm, 2.7 * cm, 1.8 * cm], repeatRows=1)
            t_s.setStyle(
                TableStyle(
                    [
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F3F4F6")),
                        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
                        ("PADDING", (0, 0), (-1, -1), 4),
                    ]
                )
            )
            elementos.append(t_s)
            elementos.append(Spacer(1, 0.25 * cm))

        elementos.append(Paragraph("6. AVALIAÇÃO DA MANUTENÇÃO", st_sec))
        elementos.append(Paragraph(esc(d.get("avaliacao_manutencao_texto", "")), st_body))
        elementos.append(
            Paragraph(
                f"A manutenção é classificada como: <b>{esc(d.get('avaliacao_manutencao_status', ''))}</b>.",
                st_body,
            )
        )

        elementos.append(Paragraph("7. AVALIAÇÃO DAS CONDIÇÕES DE USO", st_sec))
        elementos.append(Paragraph(esc(d.get("avaliacao_uso_status", "Uso regular.")), st_body))

        elementos.append(Paragraph("8. RECOMENDAÇÕES GERAIS E DE SUSTENTABILIDADE", st_sec))
        for rec in d.get("recomendacoes_gerais", []):
            elementos.append(Paragraph(f"• {esc(rec)}", st_body))

        elementos.append(Paragraph("9. CONCLUSÃO", st_sec))
        elementos.append(Paragraph(esc(d.get("conclusao_texto", "")), st_body))
        elementos.append(Paragraph(f"<b>Grau de risco global:</b> {esc(d.get('grau_risco_global', ''))}", st_body))

        elementos.append(Paragraph("10. RESPONSABILIDADES E RESSALVAS", st_sec))
        elementos.append(Paragraph(esc(d.get("responsabilidades_texto", "")), st_body))
        elementos.append(Spacer(1, 0.5 * cm))
        elementos.append(
            Paragraph(
                f"{meta.get('data_vistoria') or ''}<br/>"
                f"<b>{esc(meta.get('responsavel') or 'Responsável Técnico')}</b><br/>"
                f"{esc(meta.get('registro') or '')}",
                st_body,
            )
        )

        doc.build(
            elementos,
            canvasmaker=lambda *args, **kwargs: CanvasNumerado(*args, meta_pdf=meta, **kwargs),
        )
    finally:
        for path in temp_files:
            try:
                os.remove(path)
            except OSError:
                pass

    return buffer.getvalue()


def consultar_modelo(historico: list) -> str:
    try:
        resp = modelo.chat.completions.create(
            messages=historico,
            model="gemini-flash-lite-latest",
            response_format={"type": "json_object"},
        )
        return resp.choices[0].message.content or ""
    except Exception as e:
        return json.dumps({"erro": str(e)}, ensure_ascii=False)


def gerar_arquivo_laudo(dados: dict, meta: dict, fotos_info: list[dict], formato: str):
    if formato == "Word (.docx)":
        st.session_state.arquivo_bytes = gerar_docx_bytes(dados, meta, fotos_info)
        st.session_state.arquivo_ext = "docx"
        st.session_state.arquivo_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    else:
        st.session_state.arquivo_bytes = gerar_pdf_bytes(dados, meta, fotos_info)
        st.session_state.arquivo_ext = "pdf"
        st.session_state.arquivo_mime = "application/pdf"


if "historico_mensagens" not in st.session_state:
    st.session_state.historico_mensagens = [{"role": "system", "content": SYSTEM_PROMPT}]
if "log_ui" not in st.session_state:
    st.session_state.log_ui = []
if "ultimo_laudo_dados" not in st.session_state:
    st.session_state.ultimo_laudo_dados = None
if "fotos_vistoria" not in st.session_state:
    st.session_state.fotos_vistoria = []
if "arquivo_bytes" not in st.session_state:
    st.session_state.arquivo_bytes = None
if "arquivo_ext" not in st.session_state:
    st.session_state.arquivo_ext = "pdf"
if "arquivo_mime" not in st.session_state:
    st.session_state.arquivo_mime = "application/pdf"

st.title("Gerador de Laudos da Geovanna")
st.subheader("Dados do imóvel - Inspeção Predial (IBAPE / NBR 5674)")

with st.expander("Abrir Formulário - Dados do Imóvel", expanded=False):
    nome_imovel = st.text_input("NOME DO IMÓVEL", placeholder="Ex.: Apartamento 302, Ed. Aurora")

    c1, c2 = st.columns(2)
    with c1:
        cliente = st.text_input("CLIENTE")
    with c2:
        cliente_tipo = st.selectbox(
            "CLIENTE É",
            ["Proprietário", "Síndico", "Locatário", "Administradora", "Outro"],
            index=0,
        )

    tipo_imovel = st.selectbox(
        "TIPO DE IMÓVEL",
        [
            "Apartamento",
            "Casa",
            "Comercial",
            "Condomínio Horizontal",
            "Condomínio Vertical",
            "Galpão",
            "Outro",
        ],
        index=0,
    )
    endereco = st.text_input("ENDEREÇO")

    c3, c4 = st.columns(2)
    with c3:
        idade = st.text_input("IDADE APROXIMADA", placeholder="Ex.: 15 anos")
    with c4:
        pavimentos = st.text_input("PAVIMENTOS", placeholder="Ex.: térreo + 1")

    c5, c6 = st.columns(2)
    with c5:
        data_vistoria = st.text_input("DATA DA VISTORIA", value=datetime.now().strftime("%d/%m/%Y"))
    with c6:
        nivel_inspecao = st.selectbox(
            "NÍVEL DE INSPEÇÃO (COMPLEXIDADE)",
            [
                "Nível 1 · análise expedita (fotos)",
                "Nível 2 · média complexidade",
                "Nível 3 · alta complexidade",
            ],
            index=0,
        )

    c7, c8 = st.columns(2)
    with c7:
        responsavel = st.text_input("RESPONSÁVEL TÉCNICO")
    with c8:
        registro = st.text_input("REGISTRO (CAU/CREA)", placeholder="CAU A00000-0")

    obs = st.text_area("OBSERVAÇÕES", height=70, placeholder="Histórico, reformas, relatos do cliente...")

st.subheader("Fotos da Vistoria")
uploads = st.file_uploader(
    "Adicionar Fotos",
    type=["jpg", "jpeg", "png", "webp", "bmp"],
    accept_multiple_files=True,
)
if uploads:
    nomes_existentes = {f["nome"] for f in st.session_state.fotos_vistoria}
    for up in uploads:
        if up.name not in nomes_existentes:
            st.session_state.fotos_vistoria.append({"nome": up.name, "bytes": up.getvalue()})
            nomes_existentes.add(up.name)

col_f1, col_f2 = st.columns([3, 1])
with col_f1:
    if st.session_state.fotos_vistoria:
        for i, f in enumerate(st.session_state.fotos_vistoria, start=1):
            st.caption(f"FOTO Nº {i}: {f['nome']}")
    else:
        st.caption("Nenhuma foto adicionada.")
with col_f2:
    if st.button("Limpar Fotos", use_container_width=True):
        st.session_state.fotos_vistoria = []
        st.session_state.arquivo_bytes = None
        st.rerun()

meta_atual = {
    "nome_imovel": nome_imovel.strip(),
    "cliente": cliente.strip(),
    "cliente_tipo": cliente_tipo,
    "tipo_imovel": tipo_imovel,
    "endereco": endereco.strip(),
    "idade": idade.strip(),
    "pavimentos": pavimentos.strip(),
    "data_vistoria": data_vistoria.strip(),
    "nivel_inspecao": nivel_inspecao,
    "responsavel": responsavel.strip(),
    "registro": registro.strip(),
    "obs": obs.strip(),
}

st.subheader("Formato de Exportação")
formato_saida = st.radio(
    "Escolha o formato do laudo:",
    ["PDF", "Word (.docx)"],
    horizontal=True,
)

col_a1, col_a2 = st.columns([1, 1])
with col_a1:
    gerar_clicked = st.button("GERAR LAUDO", type="primary", use_container_width=True)
with col_a2:
    exportar_clicked = st.button(f"Preparar {formato_saida} para Download", use_container_width=True)

if gerar_clicked:
    if not st.session_state.fotos_vistoria:
        st.warning("Adicione ao menos uma foto da vistoria.")
    else:
        meta_prompt = (
            f"DADOS DA EDIFICAÇÃO E VISTORIA:\n"
            f"- Nome do Imóvel: {meta_atual['nome_imovel'] or 'Não informado'}\n"
            f"- Cliente: {meta_atual['cliente'] or 'Não informado'} ({meta_atual['cliente_tipo']})\n"
            f"- Tipo de Imóvel: {meta_atual['tipo_imovel']}\n"
            f"- Endereço: {meta_atual['endereco'] or 'Não informado'}\n"
            f"- Idade aproximada: {meta_atual['idade'] or 'Não informada'}\n"
            f"- Pavimentos: {meta_atual['pavimentos'] or 'Não informado'}\n"
            f"- Data da vistoria: {meta_atual['data_vistoria']}\n"
            f"- NÍVEL DE INSPEÇÃO / COMPLEXIDADE DE ANÁLISE: {meta_atual['nivel_inspecao']}\n"
            f"- Responsável técnico: {meta_atual['responsavel'] or 'Não informado'}\n"
            f"- Registro: {meta_atual['registro'] or 'Não informado'}\n"
            f"- Observações/Relatos: {meta_atual['obs'] or 'Nenhuma observação informada'}\n\n"
            f"ORIENTAÇÃO DE RIGOR TÉCNICO:\n"
            f"Realize a análise fotográfica seguindo as diretrizes de complexidade do '{meta_atual['nivel_inspecao']}':\n"
        )
        if "Nível 1" in meta_atual["nivel_inspecao"]:
            meta_prompt += "- Nível 1 (Expedita): Concentre-se no registro imediato e evidente das não conformidades visíveis nas fotos, classificações diretas e orientações básicas.\n"
        elif "Nível 2" in meta_atual["nivel_inspecao"]:
            meta_prompt += "- Nível 2 (Média complexidade): Aprofunde as possíveis causas prováveis, inter-relação entre sistemas afetados, correlação entre manifestações patológicas e recomendações técnicas específicas baseadas em normas.\n"
        elif "Nível 3" in meta_atual["nivel_inspecao"]:
            meta_prompt += "- Nível 3 (Alta complexidade): Detalhe exaustivamente as hipóteses patológicas, fatores desencadeantes (endógenos/exógenos), criticidade sistêmica, análise normativa estrita (NBR 5674 e correlatas), ensaios ou investigações complementares sugeridas nas recomendações.\n"

        conteudo = [{"type": "text", "text": meta_prompt}]
        for idx, foto in enumerate(st.session_state.fotos_vistoria, start=1):
            conteudo.append({"type": "text", "text": f"FOTO Nº {idx} ({foto['nome']}):"})
            conteudo.append(
                {
                    "type": "image_url",
                    "image_url": {"url": bytes_para_data_url(foto["bytes"], foto["nome"])},
                }
            )

        st.session_state.log_ui.append(
            ("Você", f"[Gerar laudo - {meta_atual['nivel_inspecao']}] {len(st.session_state.fotos_vistoria)} foto(s)")
        )
        st.session_state.historico_mensagens.append({"role": "user", "content": conteudo})

        with st.spinner("Analisando fotos e estruturando laudo técnico..."):
            resposta = consultar_modelo(list(st.session_state.historico_mensagens))

        try:
            dados = extrair_json(resposta)
            if "erro" in dados:
                st.session_state.log_ui.append(("Assistente", f"Erro: {dados['erro']}"))
            else:
                st.session_state.ultimo_laudo_dados = dados
                st.session_state.historico_mensagens.append({"role": "assistant", "content": resposta})
                resumo = (
                    f"Laudo estruturado com {len(dados.get('fotos', []))} foto(s).\n"
                    f"Nível de análise aplicado: {meta_atual['nivel_inspecao']}\n"
                    f"Manutenção: {dados.get('avaliacao_manutencao_status', '-')}\n"
                    f"Uso: {dados.get('avaliacao_uso_status', '-')}\n"
                    f"Grau de risco global: {dados.get('grau_risco_global', '-')}\n"
                    f"Formato gerado: {formato_saida}."
                )
                st.session_state.log_ui.append(("Assistente", resumo))
                gerar_arquivo_laudo(
                    dados, meta_atual, st.session_state.fotos_vistoria, formato_saida
                )
        except Exception as e:
            st.session_state.log_ui.append(("Assistente", f"Falha ao interpretar JSON ({e}):\n{resposta}"))

if exportar_clicked:
    if not st.session_state.ultimo_laudo_dados:
        st.info("Gere um laudo estruturado antes de exportar.")
    else:
        gerar_arquivo_laudo(
            st.session_state.ultimo_laudo_dados,
            meta_atual,
            st.session_state.fotos_vistoria,
            formato_saida,
        )

if st.session_state.arquivo_bytes:
    label_ext = "Word (.docx)" if st.session_state.arquivo_ext == "docx" else "PDF"
    st.download_button(
        label=f"Baixar {label_ext} do Laudo",
        data=st.session_state.arquivo_bytes,
        file_name=f"laudo_inspecao_{datetime.now().strftime('%Y%m%d_%H%M')}.{st.session_state.arquivo_ext}",
        mime=st.session_state.arquivo_mime,
        use_container_width=True,
    )

st.divider()
for autor, msg in st.session_state.log_ui:
    st.markdown(f"**{autor}:**")
    st.text(msg)

with st.form("form_ajuste", clear_on_submit=True):
    st.caption(
        "Use este campo para refinar o laudo já gerado (corrigir locais, criticidade, "
        "classificações ou ajustar o tom do texto) sem reenviar as fotos."
    )
    with st.expander("Exemplos de uso prático", expanded=False):
        st.markdown(
            "- *\"Na foto 2, o local é a fachada sul e a criticidade deve ser Regular.\"*\n"
            "- *\"Deixe a conclusão e as recomendações gerais mais objetivas, voltadas para síndico.\"*\n"
            "- *\"Revise a classificação da foto 1 para Falha de execução e ajuste a recomendação citando manutenção preventiva.\"*"
        )
    ajuste = st.text_input("Ajustes/Instruções extras:")
    enviar_ajuste = st.form_submit_button("Enviar Ajuste")

if enviar_ajuste and ajuste.strip():
    texto = ajuste.strip()
    st.session_state.log_ui.append(("Você", texto))
    st.session_state.historico_mensagens.append({"role": "user", "content": texto})

    with st.spinner("Analisando fotos e estruturando laudo técnico..."):
        resposta = consultar_modelo(list(st.session_state.historico_mensagens))

    try:
        dados = extrair_json(resposta)
        if "erro" in dados:
            st.session_state.log_ui.append(("Assistente", f"Erro: {dados['erro']}"))
        else:
            st.session_state.ultimo_laudo_dados = dados
            st.session_state.historico_mensagens.append({"role": "assistant", "content": resposta})
            resumo = (
                f"Laudo estruturado com {len(dados.get('fotos', []))} foto(s).\n"
                f"Nível de análise aplicado: {meta_atual['nivel_inspecao']}\n"
                f"Manutenção: {dados.get('avaliacao_manutencao_status', '-')}\n"
                f"Uso: {dados.get('avaliacao_uso_status', '-')}\n"
                f"Grau de risco global: {dados.get('grau_risco_global', '-')}\n"
                f"Formato gerado: {formato_saida}."
            )
            st.session_state.log_ui.append(("Assistente", resumo))
            gerar_arquivo_laudo(
                dados, meta_atual, st.session_state.fotos_vistoria, formato_saida
            )
    except Exception as e:
        st.session_state.log_ui.append(("Assistente", f"Falha ao interpretar JSON ({e}):\n{resposta}"))
    st.rerun()
```[cite: 1, 2]

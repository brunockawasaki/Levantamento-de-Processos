# -*- coding: utf-8 -*-
"""Modelo novo de Regimento (RE.GG.PRO.001 Rev01 v3, 17 secoes; Reuniao de gestao x Comite).

Dois usos:

  python montar_modelo_regimento.py oficial  <modelo baixado.docx> <saida_oficial.docx>
      Recoloca no Controle de emissao as linhas Revisor e Validador (decisao do Bruno, 08/12/2026).

  python montar_modelo_regimento.py modelos  <oficial.docx> <saida_comite.docx> <saida_gestao.docx>
      Gera os DOIS modelos com marcadores {{...}} que o formulario usa:
        - Comite: as secoes 5, 6, 9, 10 e 11 (somente Comite) ficam com marcadores;
        - Reuniao de gestao: essas 5 secoes ficam com o titulo e o texto "Nao aplicavel a Reuniao de gestao"
          (regra do proprio modelo, para preservar a numeracao e as remissoes entre secoes).
      Em os dois: os textos de instrucao (cinza e italico) saem; capa, cabecalho e rodape recebem marcadores;
      o Controle de emissao fica com UMA linha (revisao 00, Elaboracao inicial) e as 4 etapas.

Marcadores (todos preenchidos pelo formulario):
  capa/cabecalho/rodape: {{TITULO}} {{SIGLA_EMPRESA}} {{SIGLA_SETOR}} {{DATA_DOC}} {{ELABORADOR}} {{APROVADOR}} {{EMPRESAS}}
  1 {{OBJETIVO}}   2 {{APLICACAO}}   3 {{VIG_PERM}} {{VIG_TEMP}}   4 {{AREA_ITEM}}
  5 {{COM_TIPO_1}} {{COM_TIPO_2}} {{INST_1}} {{INST_2}} {{INST_3}} {{INSTRUMENTO}}
  6 {{ESCOPO_TEMA}}/{{ESCOPO_LIMITE}}   {{FORA_TEMA}}/{{FORA_PERTENCE}}
  7 {{COORD}} {{SECR}} {{MEMBRO}} {{CONVIDADO}}
  8 {{GOV_CONVOCACAO}} {{GOV_PERIODICIDADE}} {{GOV_FORMATO}} {{MATERIAL_RESP}} {{MATERIAL_ANTEC}} {{ATA_LOCAL}}
  8.1 {{PAUTA_N}} {{PAUTA_TEMA}} {{PAUTA_TIPO}} {{PAUTA_TEMPO}}  {{TEMPO_ENC}} {{TEMPO_IND}} {{TEMPO_NOVOS}}
  9 {{PRAZO_RECOMENDACAO}}   12 {{INPUT}}...   13 {{OUTPUT}}...   14 {{FERRAMENTA}}   16 {{REFERENCIA_ITEM}}
"""
import sys, os, re, copy, zipfile, shutil
import docx
from docx.oxml.ns import qn
from docx.oxml import parse_xml

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
ARIAL = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/></w:rPr>'


def ptext(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def is_instrucao(p):
    """Texto de instrucao do modelo: todas as runs com texto em cinza 7F7F7F e italico."""
    achou = False
    for r in p.iter(qn("w:r")):
        t = "".join(x.text or "" for x in r.iter(qn("w:t")))
        if not t.strip():
            continue
        rp = r.find(qn("w:rPr"))
        if rp is None:
            return False
        c = rp.find(qn("w:color"))
        if c is None or (c.get(qn("w:val")) or "").upper() != "7F7F7F" or rp.find(qn("w:i")) is None:
            return False
        achou = True
    return achou


def set_text(p_el, text):
    """Deixa o paragrafo com 1 so run (mantendo o rPr da 1a run com texto) e o texto dado."""
    runs = [r for r in p_el.findall(qn("w:r"))]
    base = None
    for r in runs:
        if "".join(x.text or "" for x in r.iter(qn("w:t"))).strip():
            base = r
            break
    if base is None:
        base = runs[0]
    for r in runs:
        if r is not base:
            p_el.remove(r)
    for ch in list(base):
        if ch.tag != qn("w:rPr"):
            base.remove(ch)
    rp = base.find(qn("w:rPr"))
    if rp is not None:
        for tag in ("w:i", "w:iCs"):
            for x in rp.findall(qn(tag)):
                rp.remove(x)
    t = base.makeelement(qn("w:t"), {})
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    base.append(t)


def cell_p(cell, i):
    return cell.paragraphs[i]._p


def runs_com_quebras(linhas):
    """Runs Arial separadas por <w:br/> (formato usado na tabela Controle de emissao)."""
    out = []
    for i, l in enumerate(linhas):
        br = "<w:br/>" if i else ""
        out.append('<w:r %s>%s%s<w:t xml:space="preserve">%s</w:t></w:r>' % (W, ARIAL, br, l))
    return out


def set_cell_linhas(cell, linhas):
    p = cell.paragraphs[0]._p
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    for r in p.findall(qn("w:r")):
        p.remove(r)
    for r in runs_com_quebras(linhas):
        p.append(parse_xml(r))


def ach_p(d, comeca):
    for p in d.element.body.findall(qn("w:p")):
        if ptext(p).strip().startswith(comeca):
            return p
    raise SystemExit("Nao achei o paragrafo: " + comeca)


def ach_tab(d, cabecalho):
    for t in d.tables:
        if t.rows[0].cells[0].text.strip().upper().startswith(cabecalho):
            return t
    raise SystemExit("Nao achei a tabela: " + cabecalho)


# ----------------------------------------------------------------- 1) modelo oficial com Revisor e Validador
def oficial(src, dst):
    d = docx.Document(src)
    t = d.tables[-1]
    if not t.rows[0].cells[1].text.strip().startswith("Etapa"):
        raise SystemExit("Ultima tabela nao e o Controle de emissao")
    for row in t.rows[1:]:
        datas = [x.strip() for x in re.findall(r"<w:t[^>]*>([^<]*)</w:t>", row.cells[3]._tc.xml)]
        if len(datas) != 2:
            raise SystemExit("Esperava 2 datas por linha, achei %s" % datas)
        set_cell_linhas(row.cells[1], ["Elaboração:", "Revisor: Bruno Kawasaki", "Validador: Carlos Vargas", "Aprovação:"])
        set_cell_linhas(row.cells[3], [datas[0], "DD/MM/AAAA", "DD/MM/AAAA", datas[1]])
    d.save(dst)
    print("ok ->", dst)


# ----------------------------------------------------------------- 2) modelos com marcadores
SECOES_SO_COMITE = [  # (titulo da secao, titulo da secao seguinte)
    ("NATUREZA E ALÇADA", "ESCOPO"),
    ("ESCOPO", "COMPOSIÇÃO, PAPÉIS"),
    ("QUÓRUM E DECISÃO", "CONFLITO DE INTERESSES"),
    ("CONFLITO DE INTERESSES", "ESCALADA"),
    ("ESCALADA", "ENTRADAS DO PROCESSO"),
]


def bullet_de(d, token):
    """Paragrafo com marcador (bullet) preto, copiado de uma regra de funcionamento do proprio modelo."""
    modelo = ach_p(d, "A participação remota conta como presença")
    novo = copy.deepcopy(modelo)
    set_text(novo, token)
    return novo


def troca_por_bullet(d, comeca, token):
    alvo = ach_p(d, comeca)
    alvo.addprevious(bullet_de(d, token))
    alvo.getparent().remove(alvo)


def constroi(oficial_docx, dst_tmp, comite):
    d = docx.Document(oficial_docx)
    body = d.element.body

    # instrucoes (cinza e italico) saem
    for p in list(body.findall(qn("w:p"))):
        if is_instrucao(p):
            body.remove(p)
    if any(is_instrucao(p) for p in body.iter(qn("w:p"))):
        raise SystemExit("Sobrou texto de instrucao")

    # capa: titulo
    n = 0
    for p in body.iter(qn("w:p")):
        if ptext(p).strip() == "TÍTULO DE REGIMENTO":
            set_text(p, "{{TITULO}}")
            n += 1
    assert n == 2, "titulos da capa: %d" % n

    # 1 e 2
    set_text(ach_p(d, "[Descrever o objetivo"), "{{OBJETIVO}}")
    set_text(ach_p(d, "[Indicar a empresa"), "{{APLICACAO}}")

    # 3 classificacao
    t3 = ach_tab(d, "CAMPO")
    assert t3.rows[1].cells[0].text.strip().startswith("Tipo de fórum")
    pf = t3.rows[1].cells[1].paragraphs
    assert len(pf) == 2
    set_text(pf[0]._p, "(   ) Reunião de gestão" if comite else "(X) Reunião de gestão")
    set_text(pf[1]._p, "(X) Comitê" if comite else "(   ) Comitê")
    assert t3.rows[2].cells[0].text.strip().startswith("Vigência")
    pv = t3.rows[2].cells[1].paragraphs
    assert len(pv) == 2
    set_text(pv[0]._p, "{{VIG_PERM}}")
    set_text(pv[1]._p, "{{VIG_TEMP}}")

    # 4 areas, 16 referencias
    troca_por_bullet(d, "[Informar as áreas", "{{AREA_ITEM}}")
    troca_por_bullet(d, "[Relacionar as normas", "{{REFERENCIA_ITEM}}")

    if comite:
        # 5 natureza e alcada
        t5 = None
        for t in d.tables:
            if t.rows[1].cells[0].text.strip().startswith("Tipo de Comitê"):
                t5 = t
        assert t5 is not None
        p1 = t5.rows[1].cells[1].paragraphs
        assert len(p1) == 2
        set_text(p1[0]._p, "{{COM_TIPO_1}}")
        set_text(p1[1]._p, "{{COM_TIPO_2}}")
        p2 = t5.rows[2].cells[1].paragraphs
        assert len(p2) == 3, "instancia superior: %d paragrafos" % len(p2)
        for i, tk in enumerate(("{{INST_1}}", "{{INST_2}}", "{{INST_3}}")):
            set_text(p2[i]._p, tk)
        set_text(cell_p(t5.rows[3].cells[1], 0), "{{INSTRUMENTO}}")
        # 6 escopo
        te = ach_tab(d, "TEMAS TRATADOS")
        set_text(cell_p(te.rows[1].cells[0], 0), "{{ESCOPO_TEMA}}")
        set_text(cell_p(te.rows[1].cells[1], 0), "{{ESCOPO_LIMITE}}")
        for extra in list(te.rows)[2:]:
            extra._tr.getparent().remove(extra._tr)
        tf = ach_tab(d, "FORA DO ESCOPO")
        set_text(cell_p(tf.rows[1].cells[0], 0), "{{FORA_TEMA}}")
        set_text(cell_p(tf.rows[1].cells[1], 0), "{{FORA_PERTENCE}}")
        # 9 prazo da recomendacao
        p = ach_p(d, "Comitê consultivo: o Coordenador")
        set_text(p, ptext(p).replace("[XX]", "{{PRAZO_RECOMENDACAO}}"))
        assert "{{PRAZO_RECOMENDACAO}}" in ptext(p)
    else:
        # Reuniao de gestao: as secoes so de Comite NAO existem no documento (decisao do Bruno, 08/12/2026:
        # "nao precisa ter o nao aplicavel, e so nao ter"). A numeracao dos titulos e automatica; as remissoes
        # escritas no texto fixo ("secao 14", "secao 15", "8.1") sao corrigidas no fim desta funcao.
        for ini, fim in SECOES_SO_COMITE:
            h = ach_p(d, ini)
            prox = ach_p(d, fim)
            el = h.getnext()
            while el is not None and el is not prox:
                nx = el.getnext()
                body.remove(el)
                el = nx
            body.remove(h)

    # 7 composicao
    tc = ach_tab(d, "FUNÇÃO")
    esperado = ["Coordenador", "Secretário", "Membro", "Convidado"]
    for row, esp, tk in zip(tc.rows[1:5], esperado, ("{{COORD}}", "{{SECR}}", "{{MEMBRO}}", "{{CONVIDADO}}")):
        assert row.cells[0].text.strip().startswith(esp), row.cells[0].text
        set_text(cell_p(row.cells[1], 0), tk)

    # 8 governanca
    tg = ach_tab(d, "ITEM")
    esperado = ["Convocação", "Periodicidade", "Formato", "Pauta", "Registro"]
    for row, esp in zip(tg.rows[1:6], esperado):
        assert row.cells[0].text.strip().startswith(esp), row.cells[0].text
    set_text(cell_p(tg.rows[1].cells[1], 0), "{{GOV_CONVOCACAO}}")
    set_text(cell_p(tg.rows[2].cells[1], 0), "{{GOV_PERIODICIDADE}}")
    set_text(cell_p(tg.rows[3].cells[1], 0), "{{GOV_FORMATO}}")
    pp = cell_p(tg.rows[4].cells[1], 0)
    assert "Pauta padrão conforme 8.1" in ptext(pp)
    set_text(pp, "Pauta padrão conforme 8.1. Material de apoio enviado por {{MATERIAL_RESP}} com {{MATERIAL_ANTEC}} de antecedência.")
    pa = cell_p(tg.rows[5].cells[1], 0)
    assert "Ata registrada em" in ptext(pa)
    set_text(pa, "Ata registrada em {{ATA_LOCAL}}.")

    # 8.1 pauta
    tp = None
    for t in d.tables:
        cs = t.rows[0].cells
        if len(cs) == 4 and cs[1].text.strip().startswith("DESCRIÇÃO") and cs[3].text.strip().startswith("TEMPO"):
            tp = t
    assert tp is not None and len(tp.rows) == 7
    def so_min(row, tk):
        c = row.cells[3]
        assert "[XX] min" in c.text, c.text
        set_text(cell_p(c, 0), tk + " min")
    so_min(tp.rows[2], "{{TEMPO_ENC}}")
    so_min(tp.rows[3], "{{TEMPO_IND}}")
    so_min(tp.rows[6], "{{TEMPO_NOVOS}}")
    r4 = tp.rows[4]
    assert r4.cells[0].text.strip() == "4"
    for c, tk in zip(r4.cells, ("{{PAUTA_N}}", "{{PAUTA_TEMA}}", "{{PAUTA_TIPO}}", "{{PAUTA_TEMPO}}")):
        set_text(cell_p(c, 0), tk)
    r5 = tp.rows[5]
    assert r5.cells[0].text.strip() == "..."
    r5._tr.getparent().remove(r5._tr)

    if not comite:
        # Reuniao de gestao: o que e "somente Comite" nao aparece (decisao do Bruno, 08/12/2026).
        # Pauta sem o item 1 (quorum): os demais itens fixos sobem um numero.
        assert tp.rows[1].cells[0].text.strip() == "1" and "somente Comit" in tp.rows[1].cells[1].text
        tp.rows[1]._tr.getparent().remove(tp.rows[1]._tr)
        for linha, n in ((tp.rows[1], "1"), (tp.rows[2], "2")):
            set_text(cell_p(linha.cells[0], 0), n)
        # a frase fixa dos Encaminhamentos cita o item da pauta (encaminhamentos anteriores): era o 2, passa a ser o 1
        pe = ach_p(d, "Todo encaminhamento é registrado em ata")
        assert "item 2 da pauta" in ptext(pe)
        set_text(pe, ptext(pe).replace("item 2 da pauta", "item 1 da pauta"))
        # indicador "Presenca (somente Comite)"
        ti = ach_tab(d, "INDICADOR")
        achou = False
        for linha in list(ti.rows):
            if linha.cells[0].text.strip().startswith("Presença") and "somente Comit" in linha.cells[0].text:
                linha._tr.getparent().remove(linha._tr)
                achou = True
        assert achou, "indicador Presenca nao achado"

    # 12 e 13 entradas e saidas
    for cab, toks in (("INPUT", ["{{INPUT}}", "{{INPUT_DESC}}", "{{INPUT_RESP}}"]),
                      ("OUTPUT", ["{{OUTPUT}}", "{{OUTPUT_DESC}}", "{{OUTPUT_RESP}}"])):
        t = ach_tab(d, cab)
        for c, tk in zip(t.rows[1].cells, toks):
            set_text(cell_p(c, 0), tk)
        for extra in list(t.rows)[2:]:
            extra._tr.getparent().remove(extra._tr)

    # 14 ferramenta
    p = ach_p(d, "Ferramenta de acompanhamento")
    set_text(p, re.sub(r"\[[^\]]*\]", "{{FERRAMENTA}}", ptext(p)))
    assert "{{FERRAMENTA}}" in ptext(p)

    # titulos logo depois de lista com marcador: evita o Word "colar" o titulo no ultimo item
    for titulo in ("GOVERNANÇA E OPERACIONALIZAÇÃO", "ENTRADAS DO PROCESSO", "CONTROLE DE EMISSÃO", "COMPOSIÇÃO, PAPÉIS"):
        h = ach_p(d, titulo)
        ppr = h.find(qn("w:pPr"))
        for old in ppr.findall(qn("w:contextualSpacing")):
            ppr.remove(old)
        cs = parse_xml('<w:contextualSpacing %s w:val="0"/>' % W)
        ref = None
        for tag in ("w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
                    "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange"):
            ref = ppr.find(qn(tag))
            if ref is not None:
                break
        if ref is not None:
            ref.addprevious(cs)
        else:
            ppr.append(cs)

    # controle de emissao: 1 linha, revisao 00, Elaboracao inicial, 4 etapas
    ce = d.tables[-1]
    assert ce.rows[0].cells[1].text.strip().startswith("Etapa")
    for extra in list(ce.rows)[2:]:
        extra._tr.getparent().remove(extra._tr)
    row = ce.rows[1]
    set_text(cell_p(row.cells[0], 0), "00")
    set_cell_linhas(row.cells[1], ["Elaboração: {{ELABORADOR}}", "Revisor: Bruno Kawasaki", "Validador: Carlos Vargas", "Aprovação:"])
    set_text(cell_p(row.cells[2], 0), "Elaboração inicial")
    set_cell_linhas(row.cells[3], ["DD/MM/AAAA"] * 4)

    if not comite:
        # remissoes do texto fixo: sem as 5 secoes de Comite, as secoes seguem a numeracao automatica
        # (5 Composicao, 6 Governanca, 7 Entradas, 8 Saidas, 9 Encaminhamentos, 10 Indicadores, 11 Referencias, 12 Controle)
        novas = {"14": "9", "15": "10"}
        n_trocas = 0
        for p in list(body.iter(qn("w:p"))):
            t = ptext(p)
            if not re.search(r"seção \d+|\b8\.1\b", t):
                continue
            for velho in set(re.findall(r"seção (\d+)", t)):
                assert velho in novas, "remissao nao prevista: seção " + velho
            novo_t = re.sub(r"seção (\d+)", lambda m: "seção " + novas[m.group(1)], t)
            novo_t = re.sub(r"\b8\.1\b", "6.1", novo_t)
            if novo_t != t:
                set_text(p, novo_t)
                n_trocas += 1
        assert n_trocas == 4, "remissoes trocadas: %d (esperava 4)" % n_trocas

    d.save(dst_tmp)


def pos_processa(tmp, dst):
    """Capa, cabecalho e rodape (XML): marcadores no lugar dos campos de conteudo."""
    with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            dados = zin.read(item.filename)
            nome = item.filename
            if nome == "word/document.xml":
                x = dados.decode("utf-8")
                # controles de conteudo (listas, data, texto) viram texto simples
                x = re.sub(r"<w:sdt>(?:(?!<w:sdt>).)*?<w:sdtContent>(.*?)</w:sdtContent></w:sdt>", r"\1", x, flags=re.S)
                assert "<w:sdt>" not in x
                x = re.sub(r'<w:rStyle w:val="[^"]*(?:Reservado|Placeholder)[^"]*"/>', "", x)
                def sub(padrao, repl, esperado, nome_):
                    nonlocal x
                    x, n = re.subn(padrao, repl, x, flags=re.S)
                    assert n == esperado, "%s: esperava %d, achei %d" % (nome_, esperado, n)
                sub(r"<w:t>RE\.GG\.PRO\.001</w:t>", "<w:t>RE.{{SIGLA_EMPRESA}}.{{SIGLA_SETOR}}.XXX</w:t>", 2, "codigo da capa")
                sub(r"<w:t>03/11/2026</w:t>", "<w:t>{{DATA_DOC}}</w:t>", 2, "data da capa")
                sub(r"<w:t>Em aprovação</w:t>", "<w:t>Em elaboração</w:t>", 2, "status da capa")
                sub(r"(Elaborador: </w:t></w:r>.{0,400}?<w:t>)Clique ou toque aqui para inserir o texto\.(</w:t>)", r"\1{{ELABORADOR}}\2", 2, "elaborador")
                sub(r"(Aprovador: </w:t></w:r>.{0,400}?<w:t>)Clique ou toque aqui para inserir o texto\.(</w:t>)", r"\1{{APROVADOR}}\2", 2, "aprovador")
                sub(r"<w:t>GRUPO GADENS</w:t>", "<w:t>{{EMPRESAS}}</w:t>", 2, "empresas abrangidas")
                dados = x.encode("utf-8")
            elif re.match(r"word/header\d+\.xml$", nome):
                x = dados.decode("utf-8")
                for old, new, esp in (("<w:t>.GG.</w:t>", "<w:t>.{{SIGLA_EMPRESA}}.</w:t>", 1), ("<w:t>PRO</w:t>", "<w:t>{{SIGLA_SETOR}}</w:t>", 1),
                                      ("<w:t>.001</w:t>", "<w:t>.XXX</w:t>", 1), ("<w:t>01</w:t>", "<w:t>00</w:t>", 1),
                                      ("<w:t>03/11</w:t>", "<w:t>{{DATA_DOC}}</w:t>", 1), ("<w:t>/2026</w:t>", "<w:t></w:t>", 1)):
                    assert x.count(old) == esp, "cabecalho %s: %d" % (old, x.count(old))
                    x = x.replace(old, new)
                dados = x.encode("utf-8")
            elif re.match(r"word/footer\d+\.xml$", nome):
                x = dados.decode("utf-8")
                assert x.count("<w:t>1</w:t>") == 1 and x.count("<w:t>03/11/2026</w:t>") == 1
                x = x.replace("<w:t>1</w:t>", "<w:t>0</w:t>").replace("<w:t>03/11/2026</w:t>", "<w:t>{{DATA_DOC}}</w:t>")
                dados = x.encode("utf-8")
            zout.writestr(item, dados)


def modelos(oficial_docx, dst_comite, dst_gestao):
    for dst, comite in ((dst_comite, True), (dst_gestao, False)):
        tmp = dst + ".tmp"
        constroi(oficial_docx, tmp, comite)
        pos_processa(tmp, dst)
        os.remove(tmp)
        print("ok ->", dst)


if __name__ == "__main__":
    if len(sys.argv) == 4 and sys.argv[1] == "oficial":
        oficial(sys.argv[2], sys.argv[3])
    elif len(sys.argv) == 5 and sys.argv[1] == "modelos":
        modelos(sys.argv[2], sys.argv[3], sys.argv[4])
    else:
        raise SystemExit(__doc__)

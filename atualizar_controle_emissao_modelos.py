# -*- coding: utf-8 -*-
"""Leva o Controle de Emissao de um modelo OFICIAL (editado pelo Bruno) para o modelo COM MARCADORES (pedido de 07/12/2026).

O Controle de Emissao e a tabela "Revisao | Etapa | Itens Revisados | Data". Em 07/12/2026 o Bruno acrescentou nela as linhas
Revisor (POP, IT, Regimento) e Validador (POP e Regimento), cada uma com a sua data (DD/MM/AAAA).
Esta ferramenta copia as celulas "Etapa" e "Data" do modelo oficial para o modelo com marcadores, mantendo o marcador
{{ELABORADOR}} na linha "Elaboracao:". O resto do modelo com marcadores nao e tocado.

Uso: python atualizar_controle_emissao_modelos.py <oficial.docx> <modelo_com_marcadores.docx>
Pode rodar de novo (se ja estiver igual, nao faz nada). Depois, refazer os formularios (ver CLAUDE.md do G-Docs).
"""
import os, re, sys, zipfile


def tabela_controle(xml):
    """Devolve (inicio, fim) da tabela do Controle de Emissao (a unica com 'Elaboracao' no texto e 4 colunas)."""
    for t in re.finditer(r"<w:tbl>.*?</w:tbl>", xml, flags=re.S):
        tx = t.group(0)
        if "Elaboração" in re.sub(r"<[^>]+>", "", tx) and "Itens Revisados" in re.sub(r"<[^>]+>", "", tx):
            return t.start(), t.end()
    raise SystemExit("nao achei a tabela do Controle de Emissao")


def celulas_da_linha(tx):
    """Posicoes (inicio, fim) das celulas da 2a linha da tabela, relativas a tx."""
    linhas = [m for m in re.finditer(r"<w:tr[ >].*?</w:tr>", tx, flags=re.S)]
    assert len(linhas) == 2, "esperava 2 linhas, achei %d" % len(linhas)
    base = linhas[1].start()
    cels = [(base + m.start(), base + m.end()) for m in re.finditer(r"<w:tc>.*?</w:tc>", linhas[1].group(0), flags=re.S)]
    assert len(cels) == 4, "esperava 4 celulas, achei %d" % len(cels)
    return cels


def limpa_ids(cel):
    """Tira w14:paraId/textId copiados (podem repetir ids que ja existem no outro documento)."""
    return re.sub(r' w14:(?:paraId|textId)="[0-9A-Fa-f]+"', "", cel)


def processa(oficial, modelo):
    xo = zipfile.ZipFile(oficial).read("word/document.xml").decode("utf-8")
    io, fo = tabela_controle(xo)
    to = xo[io:fo]
    co = celulas_da_linha(to)
    etapa, datas = limpa_ids(to[co[1][0]:co[1][1]]), limpa_ids(to[co[3][0]:co[3][1]])
    # marcador do elaborador na primeira linha "Elaboração:"
    assert etapa.count("<w:t>Elaboração:</w:t>") == 1, "linha Elaboracao nao achada no oficial"
    etapa = etapa.replace("<w:t>Elaboração:</w:t>", "<w:t xml:space=\"preserve\">Elaboração: {{ELABORADOR}}</w:t>")

    tmp = modelo + ".tmp"
    mudou = False
    with zipfile.ZipFile(modelo) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            dados = zin.read(item.filename)
            if item.filename == "word/document.xml":
                xm = dados.decode("utf-8")
                im, fm = tabela_controle(xm)
                tm = xm[im:fm]
                cm = celulas_da_linha(tm)
                novo = tm[:cm[1][0]] + etapa + tm[cm[1][1]:cm[3][0]] + datas + tm[cm[3][1]:]   # posicoes todas da tabela original
                if novo != tm:
                    xm = xm[:im] + novo + xm[fm:]
                    dados = xm.encode("utf-8")
                    mudou = True
            zout.writestr(item, dados)
    if mudou:
        os.replace(tmp, modelo)
    else:
        os.remove(tmp)
    return mudou


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    print(os.path.basename(sys.argv[2]), "atualizado" if processa(sys.argv[1], sys.argv[2]) else "ja estava igual")

# -*- coding: utf-8 -*-
"""Monta o 'Formulario de Levantamento de Regimento' a partir do formulario de POP (modelo RE.GG.PRO.001 Rev01 v3).

Uso:
  python montar_formulario_regimento.py <formulario_POP.html> <modelo_COMITE.docx> <modelo_GESTAO.docx> <saida.html>

- <formulario_POP.html>: formulario interativo de POP (fonte do layout, voz, progresso, tema).
- <modelo_COMITE.docx> e <modelo_GESTAO.docx>: gerados por montar_modelo_regimento.py (embutidos no HTML em base64).
  O formulario escolhe o modelo pelo campo "Tipo de forum": Comite usa o primeiro; Reuniao de gestao usa o segundo
  (que traz "Nao aplicavel a Reuniao de gestao" nas secoes 5, 6, 9, 10 e 11).
- As perguntas so de Comite (secoes 5, 6 e 9) somem da tela quando o tipo e Reuniao de gestao.
- Os exemplos do botao "?" vem de Regimentos ja publicados (RE.GG.NNG.001 e outros); pergunta nova sem exemplo
  mostra so a explicacao ("Como preencher"), tirada do proprio modelo. Nada de exemplo inventado.
"""
import sys, re, json, base64


def rep(s, old, new):
    n = s.count(old)
    if n != 1:
        raise SystemExit("Trecho aparece %d vezes (esperava 1) no formulario de POP:\n%s" % (n, old[:220]))
    return s.replace(old, new)


def rep_re(s, pattern, new, flags=re.S):
    out, n = re.subn(pattern, lambda m: new, s, count=1, flags=flags)
    if n != 1:
        raise SystemExit("NAO ACHEI (regex) no formulario de POP:\n" + pattern[:220])
    return out


# ------------------------------------------------------------------ exemplos (RE.GG.NNG.001)
F = "RE.GG.NNG.001 · Comitês de Novos Negócios"
DD = "RE.IG.PJC.001 · Comitê de Due Diligence (Incorporadora Gadens)"
CE = "RE.GG.PJC.006 · Comitê Extraordinário de Revisão de Projeto (CERP)"
AN = "RE.CM.PJC.003 · Comitês de Anteprojeto (Make It)"
EXEMPLOS_ANTIGOS = {
    "q1": [
        {"fonte": F, "texto":
            "V0: Avaliar estrategicamente terrenos identificados como oportunidades de negócio, promovendo o alinhamento entre as áreas envolvidas e validando as premissas iniciais técnicas, comerciais, mercadológicas e econômico-financeiras que suportam a viabilidade preliminar do empreendimento.\n"
            "V2: Apresentar à Diretoria os resultados consolidados das análises realizadas na fase final de Due Diligence das oportunidades de aquisição ou permuta de terrenos."},
        {"fonte": DD, "texto": "Este regimento define o funcionamento dos Comitês de Desenvolvimento da Due Diligence da Incorporadora Gadens. Este Regimento tem como propósito garantir alinhamento entre setores, validação formal de entregas, registro de decisões e controle de riscos antes da passagem de fase."},
        {"fonte": CE, "texto": "Estabelecer o fluxo de amostragem e deliberação formal das alterações de projeto identificadas após o início de obra, por meio do Comitê Extraordinário de Revisão de Projeto (CERP), registrando as soluções alteradas, os itens modificados e os projetos revisados, e formalizando sua liberação para execução."},
    ],
    "q2": [
        {"fonte": F, "texto": "Esta etapa tem como finalidade concluir a análise técnica, financeira e operacional do empreendimento, permitindo a deliberação final da diretoria quanto à viabilidade do negócio e à decisão de prosseguir (“GO”) ou não prosseguir (“NO GO”) com a aquisição do terreno."},
        {"fonte": DD, "texto": "Este comitê é uma instância deliberativa e consultiva. Não substitui reuniões operacionais do dia a dia. Toda decisão relevante de escopo, custo, prazo ou risco deve ser registrada em ata e tratada formalmente neste fórum."},
        {"fonte": AN + " · Papéis (Diretoria de Incorporação)", "texto": "Deliberador. Aprova especificações e fachada; autoriza avanço ao PE"},
    ],
    "q3": [
        {"fonte": F, "texto": "Aplica-se às incorporadoras Gadens e Make It."},
        {"fonte": CE, "texto": "Este regimento aplica-se a todos os empreendimentos da Gadens Incorporadora e Make It Construtora, a partir do início de obra (pós Comitê EX / Fase EX)."},
        {"fonte": AN, "texto": "Este regimento aplica-se à Make It, abrangendo os setores de Incorporação, Arquitetura, Legalização, Projetos Complementares, Orçamentos, Planejamento, Gestão de Obras, Diretoria de Engenharia e Diretoria de Incorporação, envolvidos no ciclo de desenvolvimento da fase de Projeto Anteprojeto."},
    ],
    "q4": [
        {"fonte": F, "texto":
            "Novos Negócios (responsável por demandar, organizar e conduzir as etapas de V0 e V1)\n"
            "Incorporação Gadens e Make It (responsável por demandar, organizar e conduzir a etapa de V2)\n"
            "Comercial\nJurídico\nControladoria\nFinanceiro\nDiretoria"},
        {"fonte": CE, "texto": "Áreas envolvidas: Engenharia de Obra, Qualidade, Projetos Complementares, Arquitetura e Orçamentos."},
        {"fonte": DD, "texto": "As áreas envolvidas nos comitês são: Incorporação, Arquitetura e Legalização, Projetos Complementares, Orçamentos, Planejamento e Controle (acompanhamento), Diretoria de Engenharia, Diretoria de Incorporação e demais Diretorias."},
    ],
    "q5": [
        {"fonte": F, "texto":
            "A Etapa de V0, é recorrente em reuniões semanais, conduzidas pela área de Novos Negócios, responsável por organizar a pauta, consolidar os materiais e encaminhar previamente as informações necessárias às áreas participantes."},
        {"fonte": DD, "texto": "Incorporação, responsável pela convocação e pela ata, conforme a tabela de papéis do título 5 (Comitê Due)."},
        {"fonte": CE, "texto": "Analista de Projetos (Arquitetura / Complementares), responsável pela convocação, conforme a tabela de papéis do título 5. Convoca o comitê sob demanda, definindo data, pauta e participantes obrigatórios e condicionais."},
    ],
    "q6": [
        {"fonte": CE + " · Papéis (resumido)", "texto":
            "Engenheiro Residente: Obrigatório.\nRepresentante da Qualidade: Obrigatório.\nRepresentante de Orçamentos: Participação se necessário.\nGestor(a) de Projetos Complementares: Participação se necessário."},
    ],
    "q7": [
        {"fonte": F, "texto": "A Etapa de V0, será realizado semanalmente, às terças-feiras, das 9h às 10h, podendo ocorrer convocações extraordinárias conforme necessidade e disponibilidade das áreas envolvidas."},
        {"fonte": DD, "texto": "Não há periodicidade recorrente: este comitê ocorre uma única vez por empreendimento, nesta fase do ciclo de desenvolvimento."},
        {"fonte": CE, "texto": "Não há periodicidade fixa: o comitê é convocado sob demanda, sempre que houver alteração de projeto identificada em campo ou solicitada pela equipe técnica após o início de obra."},
    ],
    "q9": [
        {"fonte": F, "texto": "Reunião preferencialmente presencial, podendo ocorrer de forma virtual quando necessário."},
        {"fonte": DD, "texto": "Formato preferencialmente presencial trazendo o modelo online para exceções."},
        {"fonte": CE, "texto": "Preferencialmente presencial trazendo o modelo online para exceções."},
    ],
    "q10": [
        {"fonte": F, "texto": "A Etapa de V0: As oportunidades a serem avaliadas deverão ser previamente estruturadas pela área de Novos Negócios, contendo as premissas iniciais do negócio, incluindo informações do terreno, análise preliminar de mercado, estimativas iniciais de custos e demais dados relevantes para a avaliação da viabilidade preliminar."},
        {"fonte": DD, "texto":
            "Equipe e Projetistas Envolvidos (Responsabilidade: Incorporação e Projetos Complementares).\n"
            "Lista da equipe interna com analistas responsáveis por disciplina\n"
            "Lista de projetistas contratados ou em processo de contratação, por disciplina\n"
            "Status de gastos da Due Diligence: tabela por disciplina com valores comprometidos\n"
            "Linha do tempo da Due Diligence"},
        {"fonte": AN, "texto":
            "Status da Fase EP (Responsabilidade: Incorporação e Projetos Complementares).\n"
            "Confirmação dos itens aprovados no Comitê EP\n"
            "Pendências do EP: resolvidas ou justificativa formal de não atendimento"},
    ],
    "q11": [
        {"fonte": F, "texto": "A Etapa de V0 e V1: As decisões do comitê serão registradas em ata, elaborada pela área de Novos Negócios. Na V0, a ata conterá as principais premissas discutidas e a deliberação quanto à continuidade ou não da oportunidade."},
        {"fonte": DD, "texto": "Toda decisão relevante de escopo, custo, prazo ou risco deve ser registrada em ata."},
        {"fonte": CE, "texto": "Não há modelo de ata previamente padronizado. A ata deve conter, no mínimo: empreendimento e identificação da ocorrência; data, horário e participantes (com indicação de obrigatoriedade atendida); amostragem apresentada (item alterado, solução, disciplina e projeto revisado); classe da alteração (conforme PO 04.007); decisão do comitê (aprovado, aprovado com ressalvas ou reprovado); ações, responsáveis e prazos definidos; e data de liberação em CDE. A ata deve ser elaborada e distribuída pelo Analista responsável pela convocação em até 2 dias úteis após a reunião."},
    ],
    "q12": [
        {"fonte": DD + " · Saídas (Ata de reunião)", "texto": "Registro formal das deliberações, decisões, pendências e encaminhamentos do Comitê, distribuída em até 2 dias úteis após a reunião."},
        {"fonte": DD + " · Saídas (Prazos de devolução)", "texto": "Pendências abordadas em reunião por ausência de informação ou complemento. Deverá ser programada entrega aos participantes."},
    ],
    "q13": [
        {"fonte": F + " · Etapa de V0", "linhas": [
            ["Diretoria", "Avaliar a viabilidade econômico-financeira do negócio com base nas premissas apresentadas pelas áreas envolvidas, considerando indicadores de margem, exposição de caixa e demais aspectos estratégicos, deliberando sobre o avanço ou não da oportunidade."],
            ["Jurídico", "Identificar riscos jurídicos relacionados ao terreno, vendedores e/ou permutantes, bem como eventuais restrições contratuais;\nApresentar o resultado das consultas e certidões públicas relacionadas ao imóvel e às partes envolvidas, se aplicável."],
        ]},
        {"fonte": DD, "linhas": [
            ["Incorporação", "Responsável pela convocação e ata. Apresenta o empreendimento, viabilidade e decisões comerciais"],
            ["Gestão de Obras", "Participante consultivo. Validador técnico das soluções pré-concebidas em projeto e análise de riscos"],
            ["Diretoria de Engenharia", "Deliberador. Aprova e questiona soluções e estratégias"],
        ]},
        {"fonte": CE, "linhas": [
            ["Engenheiro Residente", "Obrigatório. Identificar ou relatar a alteração em obra; validar a viabilidade construtiva da solução revisada; formalizar a necessidade de revisão."],
            ["Representante de Orçamentos", "Participação se necessário. Apresentar o impacto financeiro da alteração, quando houver variação de custo."],
        ]},
    ],
    "q14": [
        {"fonte": F + " · Etapa de V0", "linhas": [
            ["Relatório de Engenharia", "Avaliação preliminar das condições técnicas do terreno, incluindo possíveis restrições construtivas.", "Engenharia"],
            ["Prazos Estimados", "Estimativa preliminar de prazos para aprovação de projetos e desenvolvimento do empreendimento.", "Incorporação"],
        ]},
        {"fonte": CE, "linhas": [
            ["Apontamento Construflow", "Referente à alteração identificada ou solicitada, cadastrado conforme PO 04.004.", "Solicitante (Engenheiro Residente / Analistas / Gestores)"],
            ["Pauta do comitê", "Com a amostragem a ser apresentada.", "Analista de Projetos (Arquitetura / Complementares)"],
        ]},
        {"fonte": AN, "linhas": [
            ["Orçamento do Anteprojeto", "Apresentação de custos de itens específicos.", "Orçamentos"],
        ]},
    ],
    "q15": [
        {"fonte": F + " · Etapa de V2", "linhas": [
            ["Decisão do Comitê (Go / No Go / Ajustes)", "Deliberação formal do comitê quanto à continuidade do empreendimento, podendo resultar em aprovação (Go), reprovação (No Go) ou solicitação de ajustes adicionais.", "Comitê"],
            ["Ata da Reunião", "Registro formal das discussões, premissas avaliadas e decisão tomada no comitê, garantindo rastreabilidade e governança do processo.", "Incorporação"],
        ]},
        {"fonte": DD, "linhas": [
            ["Decisão de Comitê Due", "Decisão da Diretoria sobre viabilidade e prosseguimento da aquisição do terreno.", "Diretoria de Incorporação e Diretoria de Engenharia"],
            ["Ata de reunião", "Registro formal das deliberações, decisões, pendências e encaminhamentos do Comitê, distribuída em até 2 dias úteis após a reunião.", "Analista responsável pela convocação"],
        ]},
        {"fonte": CE, "linhas": [
            ["Liberação em CDE", "Atualização do status do projeto revisado no Autodoc para “Liberado para Obra”, após deliberação favorável do comitê.", "Analista de Projetos Complementares / Arquitetura"],
        ]},
    ],
    "q16": [
        {"fonte": F, "texto": "Modelo de apresentação de oportunidade de terreno\nModelo de Ata padrão."},
        {"fonte": DD, "texto": "PO.IG.PJC.001 – Controle de Alterações de Projeto."},
        {"fonte": CE, "texto": "PO 04.004 – Apontamentos no Construflow;\nPO 04.007 – Escala de classificação de alterações (Épico, Marco, Estória ou Atividade)."},
    ],
}
EXEMPLOS_NOTAS_ANTIGAS = {
    "q1": "Quando a reunião tem etapas (como V0, V1 e V2 no Comitê de Novos Negócios), escreva um objetivo por etapa, começando pelo nome da etapa.",
    "q4": "Nos Regimentos publicados as áreas aparecem em uma frase corrida. Aqui, escreva uma por linha: o formulário monta a lista no Word.",
    "q6": "Nenhum Regimento publicado fixa um mínimo de presentes. O exemplo mostra como os Regimentos indicam quem é obrigatório e quem participa só se necessário. Esta pergunta existe para cobrir essa lacuna.",
    "q8": "Os Regimentos publicados não tratam desse ponto. Esta pergunta existe para cobrir essa lacuna. Se não houver regra, escreva \"não há regra\".",
    "q13": "Se a reunião tem etapas, repita a mesma área quantas vezes precisar e comece o texto com a etapa. Ex.: “V0 — avaliar …”.",
}


# exemplos (so os que continuam fazendo sentido no modelo novo): pergunta antiga -> pergunta nova
_MAPA = {"q1": "q1", "q2": "q2", "q3": "q3", "q4": "q6", "q5": "q17", "q7": "q18", "q9": "q19",
         "q10": "q23", "q11": "q22", "q14": "q28", "q15": "q29", "q16": "q31"}
EXEMPLOS = {novo: EXEMPLOS_ANTIGOS[velho] for velho, novo in _MAPA.items() if velho in EXEMPLOS_ANTIGOS}
EXEMPLOS_NOTAS = {
    "q1": "Quando a reunião tem etapas (como V0, V1 e V2 no Comitê de Novos Negócios), escreva um objetivo por etapa, começando pelo nome da etapa.",
    "q6": "Nos Regimentos publicados as áreas aparecem em uma frase corrida. Aqui, escreva uma por linha: o formulário monta a lista no Word.",
    "q23": "Exemplos de como os Regimentos publicados descrevem o que é tratado em cada reunião. Aqui, escreva um tema por linha e informe o tipo e o tempo.",
}

# ------------------------------------------------------------------ perguntas
QUESTIONS_JS = r'''  var QUESTIONS = [
    {id:"q1", num:1, title:"Para que existe esse fórum? O que ele quer alcançar e que problema resolve?",
      dica:'Escreva em 2 a 4 frases. Se a reunião tem etapas (ex.: V0, V1, V2), escreva uma etapa por linha, começando pelo nome dela.',
      label:"Regimento · Seção 1 — Objetivo", type:"text", required:true, autoGrow:true},
    {id:"q2", num:2, title:"O que o fórum decide? Quais respostas ele pode dar e como a decisão é tomada?",
      dica:'Ex.: aprovar (Go), reprovar (No Go) ou pedir ajustes. Diga quem tem a palavra final ou se vale a maioria. Se não houver decisão, escreva "não há decisão".',
      label:"Regimento · Seção 1 — Objetivo", type:"text", autoGrow:true},
    {id:"q3", num:3, title:"Para quais empresas e setores esse fórum vale?",
      dica:'Indique a empresa (Gadens, Make It ou ambas) e os setores envolvidos. Se o fórum atende as duas empresas, deixe claro se as decisões valem para ambas ou se são tomadas separadamente por empresa.',
      label:"Regimento · Seção 2 — Aplicação", type:"text", autoGrow:true},
    {id:"q4", num:4, title:"O fórum é permanente ou temporário?",
      dica:'Permanente: não tem data para acabar. Temporário: tem data de término.',
      label:"Regimento · Seção 3 — Classificação do fórum (vigência)", type:"text", choice:["Permanente","Temporário"]},
    {id:"q5", num:5, title:"Se é temporário, até quando vale?",
      dica:'Escreva a data no formato DD/MM/AAAA. Se o fórum é permanente, deixe em branco.',
      label:"Regimento · Seção 3 — Classificação do fórum (vigência)", type:"text"},
    {id:"q6", num:6, title:"Quais áreas estão envolvidas no fórum?",
      dica:'Uma área por linha. Pode indicar quais são obrigatórias e qual área organiza e conduz.',
      label:"Regimento · Seção 4 — Áreas envolvidas", type:"text", autoGrow:true},
    {id:"q7", num:7, title:"O Comitê é consultivo ou deliberativo?",
      dica:'Consultivo: o Comitê recomenda e quem decide é a instância superior. Deliberativo: o Comitê decide dentro da alçada que recebeu. Sem instrumento formal de delegação (pergunta abaixo), o Comitê é consultivo.',
      label:"Regimento · Seção 5 — Natureza e alçada (somente Comitê)", type:"text", choice:["Consultivo","Deliberativo"], comite:true},
    {id:"q8", num:8, title:"Quem é a instância superior do Comitê?",
      dica:'É quem decidiria o tema se o Comitê não existisse. Quando quem decide for uma pessoa, e não um colegiado, escolha "Outra" e informe o cargo na pergunta seguinte.',
      label:"Regimento · Seção 5 — Natureza e alçada (somente Comitê)", type:"text", choice:["Conselho","Diretoria","Outra"], comite:true},
    {id:"q9", num:9, title:"Se a instância superior é \"Outra\", qual é o órgão ou o cargo?",
      dica:'Só preencha se escolheu "Outra" na pergunta anterior.',
      label:"Regimento · Seção 5 — Natureza e alçada (somente Comitê)", type:"text", comite:true},
    {id:"q10", num:10, title:"Qual é o documento que dá a alçada ao Comitê?",
      dica:'Ex.: ata, política de alçadas ou outro. Esse documento também entra nas Referências. Se algum tema do Comitê pede verbos como "aprovar" ou "decidir" e não há esse documento, o Comitê é consultivo para o tema.',
      label:"Regimento · Seção 5 — Natureza e alçada (somente Comitê)", type:"text", autoGrow:true, comite:true},
    {id:"q11", num:11, title:"Quais temas o Comitê trata e qual é o limite ou alçada de cada um?",
      dica:'Um tema por linha. No limite, informe o valor ou o tipo de matéria.',
      label:"Regimento · Seção 6 — Escopo (somente Comitê)", type:"table", cellType:"textarea", comite:true,
      columns:["Tema tratado pelo Comitê","Limite / alçada"],
      example:["Aprovação de aditivo contratual","Até R$ 100 mil"]},
    {id:"q12", num:12, title:"Algum tema pode ser confundido com o escopo de outro fórum? Qual fórum cuida dele?",
      dica:'Só preencha se houver tema que possa ser confundido. Se não houver, deixe em branco: a tabela "Fora do escopo" sai do Word.',
      label:"Regimento · Seção 6 — Escopo (somente Comitê)", type:"table", cellType:"textarea", comite:true,
      columns:["Tema fora do escopo","Pertence a"],
      example:["Tema que parece do Comitê","Fórum ou instância responsável"]},
    {id:"q13", num:13, title:"Quem é o Coordenador do fórum? (nome e cargo)",
      dica:'Conduz o fórum, valida a pauta e consolida a ata. Em Comitê, reporta à instância superior e tem voto de desempate. Toda função precisa ter nome.',
      label:"Regimento · Seção 7 — Composição, papéis e responsabilidades", type:"text", required:true},
    {id:"q14", num:14, title:"Quem é o Secretário? (nome e cargo)",
      dica:'Convoca, circula o material de apoio, redige a ata, atualiza e cobra os encaminhamentos e apura os indicadores. O Secretário pode ser um dos membros.',
      label:"Regimento · Seção 7 — Composição, papéis e responsabilidades", type:"text"},
    {id:"q15", num:15, title:"Quem são os Membros / Participantes? (nome e cargo)",
      dica:'Um por linha. Em Comitê, o mínimo é de 3 membros com participação na decisão, e o máximo recomendado é de 7.',
      label:"Regimento · Seção 7 — Composição, papéis e responsabilidades", type:"text", autoGrow:true},
    {id:"q16", num:16, title:"Quem são os Convidados? (nome e cargo)",
      dica:'Um por linha. Convidado participa de pauta específica, sem participar das decisões. Se não houver, deixe em branco.',
      label:"Regimento · Seção 7 — Composição, papéis e responsabilidades", type:"text", autoGrow:true},
    {id:"q17", num:17, title:"Quem convoca os participantes e agenda a reunião?",
      dica:'Ex.: "A área de Novos Negócios convoca e organiza a pauta." Diga também se a reunião acontece quando alguém pede ou depois de outra etapa.',
      label:"Regimento · Seção 8 — Governança · Convocação/Agendamento", type:"text", autoGrow:true},
    {id:"q18", num:18, title:"Com que frequência a reunião acontece? Em que dia da semana e horário?",
      dica:'Informe a recorrência, o dia da semana, o horário e as exceções. Para reunião extraordinária, diga quem pode convocar e com que antecedência.',
      label:"Regimento · Seção 8 — Governança · Periodicidade", type:"text", autoGrow:true},
    {id:"q19", num:19, title:"A reunião é presencial, online ou híbrida? Existe alguma exceção?",
      dica:'Ex.: "Preferencialmente presencial, podendo ser online quando necessário."',
      label:"Regimento · Seção 8 — Governança · Formato", type:"text"},
    {id:"q20", num:20, title:"Quem envia o material de apoio da reunião?",
      dica:'Informe a área ou o cargo responsável. O modelo escreve: "Material de apoio enviado por [responsável] com [antecedência] de antecedência".',
      label:"Regimento · Seção 8 — Governança · Pauta/Material de Apoio", type:"text"},
    {id:"q21", num:21, title:"Com quanta antecedência o material de apoio é enviado?",
      dica:'Ex.: "2 dias úteis". Em Comitê, material enviado fora do prazo não é objeto de decisão, salvo concordância de todos os presentes.',
      label:"Regimento · Seção 8 — Governança · Pauta/Material de Apoio", type:"text"},
    {id:"q22", num:22, title:"Onde a ata é registrada? (local ou ferramenta)",
      dica:'Ex.: pasta do SharePoint, ClickUp. O modelo escreve: "Ata registrada em [local ou ferramenta]".',
      label:"Regimento · Seção 8 — Governança · Registro/Ata", type:"text"},
    {id:"q23", num:23, title:"Quais temas específicos entram na pauta? Qual o tipo e o tempo de cada um?",
      dica:'Um tema por linha. Tipo: Informação (comunicar), Debate (discutir sem decisão formal) ou Decisão (sair com algo decidido e registrado em ata). Tempo em minutos. Os itens fixos da pauta (quórum, encaminhamentos anteriores, indicadores e novos encaminhamentos) já vêm no modelo.',
      label:"Regimento · Seção 8.1 — Estrutura da pauta", type:"table", cellType:"textarea",
      columns:["Tema","Tipo (Informação / Debate / Decisão)","Tempo (min)"],
      example:["Avaliação das oportunidades","Decisão","30"]},
    {id:"q24", num:24, title:"Quantos minutos para os encaminhamentos da reunião anterior?",
      dica:'Só o número de minutos. É o item 2 da pauta.',
      label:"Regimento · Seção 8.1 — Estrutura da pauta", type:"text"},
    {id:"q25", num:25, title:"Quantos minutos para os indicadores do período?",
      dica:'Só o número de minutos. É o item 3 da pauta.',
      label:"Regimento · Seção 8.1 — Estrutura da pauta", type:"text"},
    {id:"q26", num:26, title:"Quantos minutos para os novos encaminhamentos (responsável e prazo)?",
      dica:'Só o número de minutos. É o último item da pauta.',
      label:"Regimento · Seção 8.1 — Estrutura da pauta", type:"text"},
    {id:"q27", num:27, title:"Em quantos dias úteis o Coordenador encaminha a recomendação à instância superior?",
      dica:'Só o número de dias úteis após a reunião. Vale para o Comitê consultivo.',
      label:"Regimento · Seção 9 — Quórum e decisão (somente Comitê)", type:"text", comite:true},
    {id:"q28", num:28, title:"O que precisa estar pronto para a reunião acontecer? Quem entrega?",
      dica:'Um item por linha: o que é, como ele é (bem resumido) e qual área entrega.',
      label:"Regimento · Seção 12 — Entradas do processo (Inputs)", type:"table", cellType:"textarea",
      columns:["Input","Descrição","Responsável"],
      example:["Estudo de Mercado","Análise de demanda, concorrência e potencial de venda.","Comercial"]},
    {id:"q29", num:29, title:"O que a reunião entrega no fim? Quem é responsável por cada item?",
      dica:'Um item por linha. Pense em: a decisão (ex.: Go / No Go / Ajustes), a ata e os próximos passos.',
      label:"Regimento · Seção 13 — Saídas do processo (Outputs)", type:"table", cellType:"textarea",
      columns:["Output","Descrição","Responsável"],
      example:["Ata da Reunião","Registro das discussões e da decisão tomada.","Incorporação"]},
    {id:"q30", num:30, title:"Em que ferramenta os encaminhamentos são acompanhados?",
      dica:'Ex.: ata, ClickUp ou outra.',
      label:"Regimento · Seção 14 — Encaminhamentos", type:"text"},
    {id:"q31", num:31, title:"Existe algum documento, modelo, norma ou procedimento que o fórum usa como base?",
      dica:'Um por linha. Ex.: "Modelo de Ata padrão"; "PO.GG.PRO.002 - Regras de elaboração de documento". Em Comitê, o documento que dá a alçada (pergunta 10) entra sozinho. Se não houver, escreva "não há".',
      label:"Regimento · Seção 16 — Referências", type:"text", autoGrow:true},
    {id:"q32", num:32, title:"Tem mais alguma coisa que quem for escrever o Regimento precisa saber?",
      dica:"Exceções, casos em que a reunião muda, problemas que já aconteceram, ideias de melhoria — tudo ajuda. Isso não vai para o Word.",
      label:null, type:"text"}
  ];
'''

# ------------------------------------------------------------------ funcoes do tipo de forum (antes do progresso)
TIPO_JS = r'''  // ---------- Tipo de fórum (Reunião de gestão x Comitê) ----------
  function valorQ(id){ var el = document.getElementById(id); return el ? String(el.value || "").trim() : ""; }
  function tipoForum(){ return valorQ("id_tipo_forum"); }
  function ehComite(){ return tipoForum() === "Comitê"; }
  function visivel(q){ return !q.comite || ehComite(); }
  function aplicaTipo(){
    var c = ehComite(), n = 0;
    QUESTIONS.forEach(function(q){
      var b = container.querySelector('[data-block="' + q.id + '"]');
      if(q.comite && b) b.style.display = c ? "" : "none";
      if(!visivel(q)) return;
      n++; q.num = n;
      var s = b ? b.querySelector(".qn") : null;
      if(s) s.textContent = String(n);
    });
    updateProgress();
  }
  document.getElementById("id_tipo_forum").addEventListener("change", function(){ aplicaTipo(); });
  container.addEventListener("change", function(e){
    if(e.target && e.target.tagName === "SELECT"){ scheduleSave(); updateProgress(); }
  });

'''

PROGRESSO_JS = '''  function updateProgress(){
    var vis = QUESTIONS.filter(visivel);
    var total = vis.length + 1;
    var filled = 0;
    if(isIdentificacaoFilled()) filled++;
    vis.forEach(function(q){ if(isQuestionFilled(q)) filled++; });
    var pct = Math.round((filled/total)*100);
    document.getElementById("progress-bar-fill").style.width = pct + "%";
    document.getElementById("progress-bar-label").textContent = pct + "% preenchido";
  }
'''

MISSING_JS = '''  function getMissingRequired(){
    var missing = [];
    [["id_nome","Nome de quem preenche"],["id_email","E-mail corporativo"],["id_setor","Área responsável pela reunião"],
     ["id_empresa","Empresa do Grupo"],["id_data","Data de preenchimento"],["id_tarefa","Nome da reunião ou comitê"],
     ["id_tipo_forum","Tipo de fórum"]].forEach(function(c){
      if(document.getElementById(c[0]).value.trim() === "") missing.push({label:c[1], el: document.getElementById(c[0])});
    });
    var q1 = document.getElementById("q1");
    if(q1.value.trim() === "") missing.push({label:"Pergunta " + qById["q1"].num + " — Objetivo do fórum", el: q1});
    var q13 = document.getElementById("q13");
    if(q13.value.trim() === "") missing.push({label:"Pergunta " + qById["q13"].num + " — Coordenador", el: q13});
    return missing;
  }
'''

# ------------------------------------------------------------------ motor do Word
ENGINE_JS = r'''function buildAplicacaoText(){
    var texto = valorQ("q3");
    if(texto) return texto;
    return valorQ("id_empresa");
  }

  function joinText(ids){
    return ids.map(function(id){ return (document.getElementById(id).value || "").trim(); })
              .filter(function(t){ return t !== ""; }).join("\n");
  }

  // Itens de lista: cada um termina em ";" e o ultimo em "."
  function punctuateItems(items){
    var clean = items.map(function(s){ return s.replace(/[\s.;,]+$/, ""); }).filter(function(s){ return s !== ""; });
    return clean.map(function(s, i){ return s + (i === clean.length - 1 ? "." : ";"); });
  }

  function soNumero(v){ var m = String(v || "").match(/\d+/); return m ? m[0] : "[XX]"; }
  function textoOu(v, vazio){ v = String(v || "").replace(/\s+/g, " ").trim(); return v || vazio; }
  function marca(on){ return on ? "(X) " : "(   ) "; }
  // texto dentro de uma frase do modelo (o marcador esta no meio do texto)
  function trocaInline(xml, token, valor){ return xml.split("{{" + token + "}}").join(escapeHtml(valor)); }
  function removeTabela(xml, token){
    var found = findEnclosingBlock(xml, "{{" + token + "}}", /<w:tbl(?=[ >])/, "</w:tbl>");
    if(!found) return xml;
    return xml.slice(0, found.start) + xml.slice(found.end);
  }

  function buildFilledDocumentXml(xml){
    var comite = ehComite();
    // Elaborador: o cabecalho e a tabela Controle de emissao usam o marcador {{ELABORADOR}}
    var nomeElab = String((document.getElementById("id_nome") || {}).value || "").replace(/\s+/g, " ").trim();
    xml = xml.split("{{ELABORADOR}}").join(escapeHtml(nomeElab || "(não informado)"));
    xml = marcadoresCabecalho(xml);   // {{SIGLA_SETOR}}, {{SIGLA_EMPRESA}}, {{DATA_DOC}}, {{APROVADOR}}
    xml = xml.split("{{EMPRESAS}}").join(escapeHtml(valorQ("id_empresa").toUpperCase()));
    xml = substituteSimpleToken(xml, "TITULO", document.getElementById("id_tarefa").value);
    xml = substituteSimpleToken(xml, "TITULO", document.getElementById("id_tarefa").value);

    // 1 e 2
    xml = fillToken(xml, "OBJETIVO", joinText(["q1","q2"]), "(não informado)");
    xml = fillToken(xml, "APLICACAO", buildAplicacaoText(), "(não informado)");
    // 3 classificacao: vigencia
    var perm = valorQ("q4") === "Permanente", temp = valorQ("q4") === "Temporário";
    var ate = (valorQ("q5").match(/\d{2}\/\d{2}\/\d{4}/) || [""])[0];
    xml = fillToken(xml, "VIG_PERM", marca(perm) + "Permanente", "");
    xml = fillToken(xml, "VIG_TEMP", marca(temp) + "Temporário, até " + (temp && ate ? ate : "[DD/MM/AAAA]"), "");
    // 4 areas
    var areas = punctuateItems(getTextLines("q6"));
    xml = substituteRepeatingParagraph(xml, "AREA_ITEM", areas.length ? areas : ["(não informado)"]);

    if(comite){
      // 5 natureza e alcada
      var tc = valorQ("q7"), inst = valorQ("q8");
      xml = fillToken(xml, "COM_TIPO_1", marca(tc === "Consultivo") + "Consultivo", "");
      xml = fillToken(xml, "COM_TIPO_2", marca(tc === "Deliberativo") + "Deliberativo", "");
      xml = fillToken(xml, "INST_1", marca(inst === "Conselho") + "Conselho", "");
      xml = fillToken(xml, "INST_2", marca(inst === "Diretoria") + "Diretoria", "");
      xml = fillToken(xml, "INST_3", marca(inst === "Outra") + "Outra: " + (inst === "Outra" ? textoOu(valorQ("q9"), "[informar órgão ou cargo]") : "[informar órgão ou cargo]"), "");
      xml = fillToken(xml, "INSTRUMENTO", valorQ("q10"), "(não informado)");
      // 6 escopo
      var esc = getTableRowsFiltered("q11");
      xml = substituteRepeatingRow(xml, ["ESCOPO_TEMA", "ESCOPO_LIMITE"], esc.length ? esc : [["(não informado)", "(não informado)"]]);
      var fora = getTableRowsFiltered("q12");
      if(fora.length) xml = substituteRepeatingRow(xml, ["FORA_TEMA", "FORA_PERTENCE"], fora);
      else xml = removeTabela(xml, "FORA_TEMA");
      // 9 prazo da recomendacao
      xml = trocaInline(xml, "PRAZO_RECOMENDACAO", soNumero(valorQ("q27")));
    }

    // 7 composicao
    xml = fillToken(xml, "COORD", valorQ("q13"), "(não informado)");
    xml = fillToken(xml, "SECR", valorQ("q14"), "(não informado)");
    var membros = getTextLines("q15").map(function(l){ return [l]; });
    xml = substituteRepeatingRow(xml, ["MEMBRO"], membros.length ? membros : [["(não informado)"]]);
    xml = substituteRepeatingRow(xml, ["CONVIDADO"], getTextLines("q16").map(function(l){ return [l]; }));

    // 8 governanca
    xml = fillToken(xml, "GOV_CONVOCACAO", valorQ("q17"), "(não informado)");
    xml = fillToken(xml, "GOV_PERIODICIDADE", valorQ("q18"), "(não informado)");
    xml = fillToken(xml, "GOV_FORMATO", valorQ("q19"), "(não informado)");
    xml = trocaInline(xml, "MATERIAL_RESP", textoOu(valorQ("q20"), "(não informado)"));
    xml = trocaInline(xml, "MATERIAL_ANTEC", textoOu(valorQ("q21"), "[XX]"));
    xml = trocaInline(xml, "ATA_LOCAL", textoOu(valorQ("q22").replace(/[.\s]+$/, ""), "(não informado)"));

    // 8.1 pauta
    xml = trocaInline(xml, "TEMPO_ENC", soNumero(valorQ("q24")));
    xml = trocaInline(xml, "TEMPO_IND", soNumero(valorQ("q25")));
    xml = trocaInline(xml, "TEMPO_NOVOS", soNumero(valorQ("q26")));
    var pauta = getTableRowsFiltered("q23").map(function(r, i){
      return [String(i + (comite ? 4 : 3)), textoOu(r[0], "(não informado)"), textoOu(r[1], "(não informado)"), soNumero(r[2]) + " min"];
    });
    if(!pauta.length) pauta = [[comite ? "4" : "3", "(não informado)", "(não informado)", "[XX] min"]];
    xml = substituteRepeatingRow(xml, ["PAUTA_N", "PAUTA_TEMA", "PAUTA_TIPO", "PAUTA_TEMPO"], pauta);

    // 12 e 13 entradas e saidas
    xml = substituteRepeatingRow(xml, ["INPUT", "INPUT_DESC", "INPUT_RESP"], getTableRowsFiltered("q28"));
    xml = substituteRepeatingRow(xml, ["OUTPUT", "OUTPUT_DESC", "OUTPUT_RESP"], getTableRowsFiltered("q29"));

    // 14 ferramenta de acompanhamento
    xml = trocaInline(xml, "FERRAMENTA", textoOu(valorQ("q30").replace(/[.\s]+$/, ""), "(não informado)"));

    // 16 referencias (em Comite, o instrumento de delegacao entra sozinho)
    var refs = getTextLines("q31");
    var instr = valorQ("q10").replace(/\s+/g, " ").trim();
    if(comite && instr && refs.join(" ").toLowerCase().indexOf(instr.toLowerCase()) < 0) refs.push(instr);
    refs = punctuateItems(refs);
    xml = substituteRepeatingParagraph(xml, "REFERENCIA_ITEM", refs.length ? refs : ["(não informado)"]);
    return xml;
  }
'''

# cada linha do texto vira um paragrafo (evita o espacamento esticado do texto justificado)
WT_JS = r'''  function fillToken(xml, token, value, emptyText){
    var lit = "{{" + token + "}}";
    var found = findEnclosingBlock(xml, lit, /<w:p(?=[ >])/, "</w:p>");
    if(!found) return xml;
    var lines = String(value || "").split(/\r?\n/).map(function(l){ return l.trim(); }).filter(function(l){ return l !== ""; });
    if(lines.length === 0) lines = [emptyText || ""];
    var tokenTag = new RegExp('<w:t[^>]*>' + escapeRegex(lit) + '</w:t>');
    var out = lines.map(function(l){
      return found.block.replace(tokenTag, function(){ return '<w:t xml:space="preserve">' + escapeHtml(l) + '</w:t>'; });
    }).join("");
    return xml.slice(0, found.start) + out + xml.slice(found.end);
  }

'''

EXEMPLOS_FONTE_JS = None

ID_TIPO_HTML = '''<input type="text" id="id_tarefa" placeholder="Ex.: Comitês de Novos Negócios" spellcheck="true">
      </div>
      <div class="id-field">
        <label for="id_tipo_forum">Tipo de fórum
          <span class="help-icon" tabindex="0">?<span class="tooltip-text">Comitê: decide ou recomenda formalmente sobre matéria que compromete a empresa, leva recomendação registrada a outra instância ou tem composição fixa de várias áreas sobre um tema transversal. Nos demais casos, Reunião de gestão. Presença de diretor, importância do tema, frequência ou nome atual do fórum não definem o tipo.</span></span>
          <span class="req-mark">*</span>
        </label>
        <select id="id_tipo_forum">
          <option value="" disabled selected>Selecione...</option>
          <option value="Reunião de gestão">Reunião de gestão</option>
          <option value="Comitê">Comitê</option>
        </select>
      </div>'''


def main(pop_html, modelo_comite, modelo_gestao, out_html):
    s = open(pop_html, encoding="utf-8").read()

    m = re.search(r'(var TEMPLATE_DOCX_B64\s*=\s*")([^"]*)(")', s)
    if not m:
        raise SystemExit("Nao achei TEMPLATE_DOCX_B64")
    s = s[:m.start(2)] + "<<B64>>" + s[m.end(2):m.end(3)] + ';\n  var TEMPLATE_DOCX_B64_GESTAO = "<<B64G>>"' + s[m.end(3):]

    # --- identidade
    s = rep_re(s, r"<title>.*?</title>", "<title>Levantamento de Regimento | Grupo Gadens</title>")
    s = rep(s, "<h1>G-Docs Formulário de Levantamento de Processo</h1>", "<h1>G-Docs Formulário de Levantamento de Regimento</h1>")
    s = rep_re(s, r"<p>Conte como o seu trabalho é feito.*?</p>",
               "<p>Conte como a reunião ou o comitê funciona — a equipe de Processos transforma em Regimento.</p>")
    s = rep(s, 'var STORAGE_KEY = "gadens_levantamento_pop_v1";', 'var STORAGE_KEY = "gadens_levantamento_re_v2";')
    s = rep(s, 'var THEME_KEY = "gadens_pop_theme";', 'var THEME_KEY = "gadens_re_theme";')

    s = rep_re(s, r'<div class="card instrucoes">.*?</ul>\s*</div>', '''<div class="card instrucoes">
    <h2>Antes de começar</h2>
    <p style="font-size:.92rem; margin:0 0 8px;">Este formulário ajuda você a escrever o Regimento — o documento oficial que explica como um fórum (reunião de gestão ou comitê) funciona: para que serve, quem participa, quando acontece e o que entrega. Você responde com as suas palavras; o formulário monta o Word no modelo oficial.</p>
    <ul>
      <li>Comece escolhendo o <b>tipo de fórum</b>. Se for Reunião de gestão, as perguntas que são só de Comitê (natureza e alçada, escopo e prazo da recomendação) não aparecem, e o Word sai com "Não aplicável a Reunião de gestão" nessas seções.</li>
      <li>Escreva como se estivesse explicando o fórum a um colega novo. Não precisa "escrever bonito".</li>
      <li>O botão "?" de cada pergunta explica como preencher e, quando existe, mostra um exemplo de Regimento já publicado.</li>
      <li>Se uma pergunta não se aplicar, escreva "não se aplica"; se não souber, escreva "não sei" e siga em frente.</li>
      <li>Nas tabelas, a linha cinza em itálico é só um exemplo — ela não é salva.</li>
      <li>Suas respostas ficam salvas neste computador enquanto você preenche. Gere o Word antes de fechar a página.</li>
    </ul>
  </div>''')
    s = rep(s, "Área Dona do Processo\n          <span class=\"help-icon\" tabindex=\"0\">?<span class=\"tooltip-text\">Área principal e executora majoritária do processo</span></span>",
               "Área responsável pela reunião\n          <span class=\"help-icon\" tabindex=\"0\">?<span class=\"tooltip-text\">Área que organiza e conduz a reunião ou comitê</span></span>")
    s = rep(s, 'placeholder="Ex.: Contas a receber"', 'placeholder="Ex.: Novos Negócios"')
    s = rep(s, 'Nome da tarefa ou rotina descrita\n          <span class="help-icon" tabindex="0">?<span class="tooltip-text">Título do documento</span></span>',
               'Nome da reunião ou comitê\n          <span class="help-icon" tabindex="0">?<span class="tooltip-text">Será o título do Regimento</span></span>')
    s = rep(s, '<input type="text" id="id_tarefa" placeholder="Use o nome pelo qual ela é conhecida no dia a dia" spellcheck="true">\n      </div>', ID_TIPO_HTML)
    s = rep_re(s, r'<div class="card terminou">.*?</div>', '''<div class="card terminou">
    <h2>Terminou?</h2>
    <p>Releia rapidinho suas respostas e clique em "Enviar Respostas (gerar Word)" — isso monta o rascunho do Regimento já no modelo oficial. Abra o Word, dê uma conferida e envie para a equipe de Processos.</p>
    <p>O número de sequência do código, as aprovações e o controle de emissão são preenchidos pela equipe de Processos/Qualidade — você não precisa se preocupar com essa parte.</p>
  </div>''')
    s = rep(s, "Grupo Gadens — Levantamento de Processo (base para POP)", "Grupo Gadens — Levantamento de Regimento")

    # --- perguntas
    s = rep_re(s, r"  var QUESTIONS = \[.*?\n  \];\n", QUESTIONS_JS)
    # numero da pergunta em um <span> (renumera sozinho quando o tipo de forum muda)
    s = rep(s, "htmlParts.push('<div class=\"section-bar\"><h3>' + q.num + '. ' + escapeHtml(q.title) +",
               "htmlParts.push('<div class=\"section-bar\"><h3><span class=\"qn\">' + q.num + '</span>. ' + escapeHtml(q.title) +")
    # pergunta de escolha (lista) no lugar da caixa de texto
    s = rep(s, "    if(q.type === \"text\"){\n      htmlParts.push('<div class=\"text-field-wrap\">');",
               "    if(q.choice){\n      htmlParts.push('<select id=\"' + q.id + '\" data-qid=\"' + q.id + '\"><option value=\"\">Selecione...</option>' +\n"
               "        q.choice.map(function(o){ return '<option value=\"' + escapeHtml(o) + '\">' + escapeHtml(o) + '</option>'; }).join('') + '</select>');\n"
               "    } else if(q.type === \"text\"){\n      htmlParts.push('<div class=\"text-field-wrap\">');")

    # --- tipo de forum: campo da identificacao (salvar, carregar, progresso, obrigatorios, exportacao)
    s = rep(s, 'var idFieldsIds = ["id_nome","id_email","id_setor","id_empresa","id_aprovador","id_data","id_tarefa"];',
               'var idFieldsIds = ["id_nome","id_email","id_setor","id_empresa","id_aprovador","id_data","id_tarefa","id_tipo_forum"];')
    s = rep(s, 'tarefa: document.getElementById("id_tarefa").value\n',
               'tarefa: document.getElementById("id_tarefa").value,\n        tipo_forum: document.getElementById("id_tipo_forum").value\n')
    s = rep(s, 'document.getElementById("id_tarefa").value = state.identificacao.tarefa || "";',
               'document.getElementById("id_tarefa").value = state.identificacao.tarefa || "";\n      document.getElementById("id_tipo_forum").value = state.identificacao.tipo_forum || "";')
    s = rep(s, '           document.getElementById("id_tarefa").value.trim() !== "";',
               '           document.getElementById("id_tarefa").value.trim() !== "" &&\n           document.getElementById("id_tipo_forum").value.trim() !== "";')
    s = rep_re(s, r"  function updateProgress\(\)\{.*?\n  \}\n", PROGRESSO_JS)
    s = rep(s, "  // ---------- Progresso ----------\n", TIPO_JS + "  // ---------- Progresso ----------\n")
    s = rep_re(s, r"  function getMissingRequired\(\)\{.*?\n    return missing;\n  \}\n", MISSING_JS)
    # rascunho de versao anterior (outras perguntas) nao pode ser carregado: o estado passa a ter "versao"
    s = rep(s, "    var state = {\n      identificacao: {", "    var state = {\n      versao: 2,\n      identificacao: {")
    s = rep(s, "      try{ state = JSON.parse(raw); }catch(err){ state = null; }\n    }",
               "      try{ state = JSON.parse(raw); }catch(err){ state = null; }\n      if(state && state.versao !== 2) state = null;\n    }")
    s = rep(s, '"Sem nome da tarefa"', '"Sem nome da reunião"')
    s = rep(s, 'lines.push("LEVANTAMENTO DE PROCESSO — BASE PARA POP");', 'lines.push("LEVANTAMENTO DE REGIMENTO");')
    s = rep(s, 'lines.push("Área Dona do Processo: "', 'lines.push("Área responsável pela reunião: "')
    s = rep(s, 'lines.push("Nome da tarefa ou rotina descrita: " + (document.getElementById("id_tarefa").value || "-"));',
               'lines.push("Nome da reunião ou comitê: " + (document.getElementById("id_tarefa").value || "-"));\n    lines.push("Tipo de fórum: " + (document.getElementById("id_tipo_forum").value || "-"));')
    s = rep(s, '    QUESTIONS.forEach(function(q){\n      lines.push("----------------------------------------");',
               '    QUESTIONS.forEach(function(q){\n      if(!visivel(q)) return;\n      lines.push("----------------------------------------");')
    s = rep(s, "  loadState();\n  updateProgress();", "  loadState();\n  aplicaTipo();\n  updateProgress();")

    # --- motor do Word
    s = rep_re(s, r"function buildAplicacaoText\(\)\{.*?\n  \}\n", "@@ENGINE@@\n")
    s = rep_re(s, r"  function buildFilledDocumentXml\(xml\)\{.*?\n    return xml;\n  \}\n", "")
    s = s.replace("@@ENGINE@@\n", ENGINE_JS)
    # quebras de linha dentro das celulas
    s = rep(s, "  function substituteSimpleToken(xml, token, value){", WT_JS + "  function substituteSimpleToken(xml, token, value){")
    s = rep(s, """          var re = new RegExp('<w:t[^>]*>' + escapeRegex("{{" + tok + "}}") + '</w:t>');
          var val = (rowValues[i] || "").trim();
          block = block.replace(re, '<w:t xml:space="preserve">' + escapeHtml(val) + '</w:t>');""",
               """          block = fillToken(block, tok, rowValues[i], "");""")
    # modelo certo conforme o tipo de forum
    s = rep(s, "      var templateBytes = base64ToUint8Array(TEMPLATE_DOCX_B64);",
               "      if(!tipoForum()) throw new Error(\"escolha o tipo de fórum (Reunião de gestão ou Comitê).\");\n"
               "      var templateBytes = base64ToUint8Array(ehComite() ? TEMPLATE_DOCX_B64 : TEMPLATE_DOCX_B64_GESTAO);")
    s = rep(s, 'var filename = "POP - " + tarefa', 'var filename = "Regimento - " + tarefa')
    s = rep(s, "Abra e revise antes de enviar à equipe de Processos. O código do documento já sai com a sigla da empresa e do setor; a equipe de Processos preenche o número de sequência (XXX), o fluxo Bizagi, as aprovações e o controle de emissão.",
               "Abra e revise antes de enviar à equipe de Processos. O código do documento já sai com a sigla da empresa e do setor; a equipe de Processos preenche o número de sequência (XXX), as aprovações e o controle de emissão.")

    # --- modo por voz
    s = rep(s, 'title:"Qual é a área dona do processo?", dica:"Exemplo: Contas a receber."',
               'title:"Qual é a área responsável pela reunião?", dica:"Exemplo: Novos Negócios."')
    s = rep(s, 'title:"Para qual empresa do grupo é esse processo?"', 'title:"Para qual empresa do grupo é essa reunião?"')
    s = rep(s, 'title:"Qual é o nome da tarefa ou rotina que você vai descrever?", dica:"Use o nome pelo qual ela é conhecida no dia a dia."',
               'title:"Qual é o nome da reunião ou comitê?", dica:"Esse nome será o título do Regimento."')
    s = rep(s, 'dica:"Esse nome será o título do Regimento.", label:"Identificação"}',
               'dica:"Esse nome será o título do Regimento.", label:"Identificação"},\n'
               '      {kind:"choice", field:"id_tipo_forum", title:"Esse fórum é uma Reunião de gestão ou um Comitê?", dica:"Comitê decide ou recomenda formalmente sobre matéria que compromete a empresa. Nos demais casos, é Reunião de gestão.", label:"Identificação"}')
    s = rep(s, 'return {kind: q.type === "table" ? "table" : "text", q:q,',
               'return {kind: q.choice ? "choice" : (q.type === "table" ? "table" : "text"), field: q.id, q:q,')
    # escolha generica (antes so servia para a empresa)
    s = rep(s, 'Array.prototype.forEach.call($("id_empresa").options, function(o){\n          if(!o.value) return;',
               'Array.prototype.forEach.call($(s.field).options, function(o){\n          if(!o.value) return;')
    s = rep(s, 'var opts = Array.prototype.filter.call($("id_empresa").options, function(o){ return o.value; });',
               'var opts = Array.prototype.filter.call($(STEPS[st.idx].field).options, function(o){ return o.value; });')
    s = rep(s, '      setVal($("id_empresa"), v);\n      elAnswer.value = v;\n      speak("Empresa " + v + " anotada.", nextStep);',
               '      setVal($(STEPS[st.idx].field), v);\n      elAnswer.value = v;\n      speak(v + " anotada.", nextStep);')
    s = rep(s, 'setHelp("Diga o nome da empresa ou toque numa das opções.");', 'setHelp("Diga uma das opções ou toque nela.");')
    s = rep(s, 'speak("Não encontrei essa empresa. Diga o nome de uma das opções que aparecem na tela.", listenForPhase);',
               'speak("Não encontrei essa opção. Diga uma das opções que aparecem na tela.", listenForPhase);')
    s = rep(s, 'speak("Qual empresa?", startChoice);', 'speak("Qual opção?", startChoice);')
    s = rep(s, 'setVal($("id_empresa"), ""); refreshAnswer();', 'setVal($(STEPS[st.idx].field), ""); refreshAnswer();')
    s = rep(s, "    function nextStep(){\n      if(st.idx + 1 >= STEPS.length) finishAll(); else enterStep(st.idx + 1);\n    }\n    function prevStep(){ enterStep(Math.max(0, st.idx - 1)); }",
               "    function ocultoStep(i){ var q = STEPS[i] && STEPS[i].q; return !!(q && !visivel(q)); }\n"
               "    function nextStep(){\n      var i = st.idx + 1;\n      while(i < STEPS.length && ocultoStep(i)) i++;\n      if(i >= STEPS.length) finishAll(); else enterStep(i);\n    }\n"
               "    function prevStep(){\n      var i = st.idx - 1;\n      while(i > 0 && ocultoStep(i)) i--;\n      enterStep(Math.max(0, i));\n    }")

    # --- exemplos
    s = rep_re(s, r"  var EXEMPLOS = \{.*?\n  var EXEMPLOS_NOTAS = \{.*?\};\n",
               "  var EXEMPLOS = " + json.dumps(EXEMPLOS, ensure_ascii=False) + ";\n  var EXEMPLOS_NOTAS = " + json.dumps(EXEMPLOS_NOTAS, ensure_ascii=False) + ";\n")
    s = rep(s, "// Cada exemplo é um trecho de POP já aprovado", "// Cada exemplo é um trecho de Regimento já aprovado")
    s = rep(s, '(lista.length > 1 ? "Exemplos de POPs já publicados" : "Exemplo de POP já publicado")',
               '(lista.length > 1 ? "Exemplos de Regimentos já publicados" : "Exemplo de Regimento já publicado")')

    b64c = base64.b64encode(open(modelo_comite, "rb").read()).decode("ascii")
    b64g = base64.b64encode(open(modelo_gestao, "rb").read()).decode("ascii")
    s = s.replace("<<B64>>", b64c).replace("<<B64G>>", b64g)
    open(out_html, "w", encoding="utf-8").write(s)
    print("ok ->", out_html, len(s), "bytes")


if __name__ == "__main__":
    if len(sys.argv) != 5:
        raise SystemExit(__doc__)
    main(*sys.argv[1:])

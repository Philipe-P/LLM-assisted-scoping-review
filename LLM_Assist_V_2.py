"""
================================================================================
SCREENING TOOL — TRIAGEM ITERATIVA ASSISTIDA POR IA PARA SCOPING REVIEWS
================================================================================


teste teste teste

Autor: Philipe Paschoal Luz Pereira | FMVZ-USP
Manuscrito: "Therapeutic immunobiologicals in veterinary medicine: a scoping
             review. Part I - Antibodies."

DESCRIÇÃO:
    Ferramenta interativa de linha de comando que implementa um protocolo de
    triagem de literatura científica com calibração iterativa humano-IA.
    Suporta triagem por título, abstract (coluna Excel) ou texto completo (PDF).

FLUXO DO PROGRAMA:
    1.  Carrega a planilha deduplicada
    2.  Usuário digita os critérios de elegibilidade
    3.  Usuário escolhe o modo: título / abstract / PDF
    4.  LLM roda N rodadas de triagem (padrão: 10 para títulos, 5 para demais)
    5.  Calcula kappa entre rodadas + distribuição de frequência das decisões
    6.  Revisão manual interativa de 10% (usuário digita y/n no terminal)
    7.  Calcula kappa humano-LLM e registra no log
    8.  Se kappa < threshold → calibra prompt e repete (mais 5 rodadas)
    9.  Valida com outros 10% para confirmar melhora
    10. Se kappa >= threshold → grava coluna de resultado na planilha original

DEPENDÊNCIAS:
    pip install anthropic pandas openpyxl pypdf

USO:
    python screening_tool.py

VARIÁVEL DE AMBIENTE:
    ANTHROPIC_API_KEY — sua chave de API da Anthropic
================================================================================
"""

import os
import sys
import json
import time
import random
import hashlib
import textwrap
from datetime import datetime
from pathlib import Path

import pandas as pd

# pypdf é opcional — só necessário para modo PDF
try:
    from pypdf import PdfReader
    PDF_DISPONIVEL = True
except ImportError:
    PDF_DISPONIVEL = False

from anthropic import Anthropic

# ============================================================
# CONSTANTES GLOBAIS
# ============================================================

MODELO_LLM           = "claude-sonnet-4-6"
TEMPERATURA          = 0          # Máxima reprodutibilidade
MAX_TOKENS           = 400
PAUSA_ENTRE_CHAMADAS = 0.8        # Segundos entre chamadas à API
THRESHOLD_KAPPA      = 0.80       # Kappa mínimo aceitável (substancial)
PROPORCAO_VALIDACAO  = 0.10       # 10% para validação humana
SEMENTE_ALEATORIA    = 42

N_RODADAS_TITULO     = 2         # Rodadas para triagem de títulos
N_RODADAS_ABSTRACT   = 5          # Rodadas para triagem de abstracts/PDFs
N_RODADAS_CALIBRACAO = 5          # Rodadas extras após calibração

VERSAO_PROMPT        = "1.0"
LOG_ARQUIVO          = "screening_log.txt"

# Largura do terminal para formatação
LARGURA_TERMINAL     = 72


# ============================================================
# UTILITÁRIOS DE INTERFACE (terminal)
# ============================================================

def linha(char="─", n=LARGURA_TERMINAL):
    """Imprime uma linha separadora."""
    print(char * n)

def titulo_secao(texto):
    """Imprime um cabeçalho de seção formatado."""
    print()
    linha("═")
    print(f"  {texto}")
    linha("═")

def subsecao(texto):
    """Imprime um subcabeçalho."""
    print()
    linha("─")
    print(f"  {texto}")
    linha("─")

def wrap(texto, indent=2):
    """Quebra texto longo para caber no terminal."""
    prefixo = " " * indent
    return textwrap.fill(str(texto), width=LARGURA_TERMINAL,
                         initial_indent=prefixo, subsequent_indent=prefixo)

def log(mensagem, arquivo=LOG_ARQUIVO):
    """Registra mensagem com timestamp no log e no terminal."""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    linha_log = f"[{ts}] {mensagem}"
    print(linha_log)
    with open(arquivo, "a", encoding="utf-8") as f:
        f.write(linha_log + "\n")

def perguntar(prompt, opcoes=None):
    """
    Faz uma pergunta ao usuário e retorna a resposta.
    Se opcoes fornecido, valida que a resposta está nas opções.
    """
    while True:
        if opcoes:
            resp = input(f"\n  {prompt} [{'/'.join(opcoes)}]: ").strip().lower()
            if resp in opcoes:
                return resp
            print(f"  → Por favor, responda com: {', '.join(opcoes)}")
        else:
            resp = input(f"\n  {prompt}: ").strip()
            if resp:
                return resp
            print("  → Resposta não pode ser vazia.")

def perguntar_multilinhas(prompt):
    """
    Coleta entrada de múltiplas linhas do usuário.
    Encerra quando o usuário digita uma linha vazia.
    """
    print(f"\n  {prompt}")
    print("  (Digite o texto. Pressione ENTER duas vezes para finalizar)\n")
    linhas = []
    while True:
        linha_input = input("  > ")
        if linha_input == "" and linhas:
            break
        linhas.append(linha_input)
    return "\n".join(linhas)


# ============================================================
# CÁLCULO ESTATÍSTICO
# ============================================================

def calcular_kappa(lista_a, lista_b):
    """
    Calcula Cohen's kappa entre duas listas de decisões binárias.

    Kappa mede concordância além do acaso.
    Interpretação (Landis & Koch, 1977):
        < 0.00  → sem concordância
        0.00 a 0.20 → leve
        0.21 a 0.40 → razoável
        0.41 a 0.60 → moderada
        0.60 a 0.80 → substancial
        0.81 a 1.00 → quase perfeita

    Filtra automaticamente pares com erros ou decisões inválidas.
    """
    pares = [(a, b) for a, b in zip(lista_a, lista_b)
             if a in ("incluir", "excluir") and b in ("incluir", "excluir")]

    if len(pares) < 2:
        return float("nan")

    n = len(pares)
    po = sum(1 for a, b in pares if a == b) / n

    p_inc_a = sum(1 for a, _ in pares if a == "incluir") / n
    p_inc_b = sum(1 for _, b in pares if b == "incluir") / n
    pe = (p_inc_a * p_inc_b) + ((1 - p_inc_a) * (1 - p_inc_b))

    return round((po - pe) / (1 - pe), 4) if pe != 1.0 else 1.0


def interpretar_kappa(k):
    """Retorna a interpretação textual do kappa."""
    if k < 0:    return "sem concordância"
    if k < 0.20: return "leve"
    if k < 0.40: return "razoável"
    if k < 0.60: return "moderada"
    if k < 0.80: return "substancial"
    return "quase perfeita"


def distribuicao_frequencia(matriz_decisoes):
    """
    Calcula a frequência com que cada artigo foi classificado como
    'incluir' entre todas as rodadas.

    Retorna dict: {indice_artigo: proporção_incluir}
    Útil para identificar artigos consensuais vs. borderline.
    """
    resultado = {}
    for idx, decisoes in enumerate(matriz_decisoes):
        validas = [d for d in decisoes if d in ("incluir", "excluir")]
        if validas:
            resultado[idx] = round(decisoes.count("incluir") / len(validas), 3)
        else:
            resultado[idx] = None
    return resultado


def decisao_por_maioria(decisoes):
    """
    Decisão final por maioria simples.
    Em caso de empate → 'revisar' (revisão humana obrigatória).
    """
    validas = [d for d in decisoes if d in ("incluir", "excluir")]
    if not validas:
        return "erro"
    inc = validas.count("incluir")
    exc = validas.count("excluir")
    if inc > exc:   return "incluir"
    if exc > inc:   return "excluir"
    return "revisar"


# ============================================================
# CARREGAMENTO DE DADOS
# ============================================================

def carregar_planilha(caminho):
    """
    Lê a planilha deduplicada.
    Detecta automaticamente o formato:
    - Se a aba 'deduplicate' existir, usa ela (formato do projeto atual)
    - Caso contrário, usa a primeira aba

    Retorna (DataFrame, nome_aba_usada)
    """
    wb_path = Path(caminho)
    if not wb_path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")

    xls = pd.ExcelFile(caminho)

    if "deduplicate" in xls.sheet_names:
        aba = "deduplicate"
        df_raw = pd.read_excel(caminho, sheet_name=aba, header=0)
        # A linha 0 contém os nomes reais das colunas neste formato
        real_cols = df_raw.iloc[0].tolist()
        df_raw.columns = [
            str(c).strip() if str(c) != "nan" else f"_col{i}"
            for i, c in enumerate(real_cols)
        ]
        df = df_raw.iloc[1:].reset_index(drop=True)
    else:
        aba = xls.sheet_names[0]
        df = pd.read_excel(caminho, sheet_name=aba)

    return df, aba


def listar_colunas(df):
    """Lista as colunas disponíveis com índice para o usuário escolher."""
    print()
    for i, col in enumerate(df.columns):
        amostra = df[col].dropna().iloc[0] if df[col].dropna().shape[0] > 0 else ""
        amostra_str = str(amostra)[:60].replace("\n", " ")
        print(f"  [{i:2d}] {col:<35} ex: {amostra_str}")


def selecionar_coluna(df, prompt):
    """
    Pede ao usuário para selecionar uma coluna por número ou nome.
    Retorna o nome da coluna selecionada.
    """
    listar_colunas(df)
    while True:
        resp = input(f"\n  {prompt} (número ou nome exato): ").strip()
        if resp.isdigit() and int(resp) < len(df.columns):
            return df.columns[int(resp)]
        if resp in df.columns:
            return resp
        print("  → Coluna não encontrada. Tente novamente.")


def extrair_texto_pdf(caminho_pdf):
    """
    Extrai texto de um arquivo PDF usando pypdf.
    Retorna string com o texto, ou string vazia em caso de erro.
    """
    if not PDF_DISPONIVEL:
        return ""
    try:
        reader = PdfReader(str(caminho_pdf))
        texto = "\n".join(
            page.extract_text() or "" for page in reader.pages
        )
        return texto[:8000]  # Limita para não exceder contexto da API
    except Exception as e:
        return ""


# ============================================================
# COMUNICAÇÃO COM A API
# ============================================================

def construir_prompt_sistema(criterios_inclusao, criterios_exclusao,
                              modo, versao=VERSAO_PROMPT):
    """
    Constrói o prompt do sistema com os critérios do usuário.
    O prompt é versionado e seu hash é registrado no log.

    Parâmetros:
        criterios_inclusao — texto digitado pelo usuário
        criterios_exclusao — texto digitado pelo usuário
        modo               — 'titulo', 'abstract' ou 'pdf'
        versao             — string de versão (ex: "1.0")
    """
    modos_instrucao = {
        "titulo":   "Avalie APENAS o título fornecido. Sem acesso ao abstract.",
        "abstract": "Avalie o título e o abstract fornecidos.",
        "pdf":      "Avalie o texto completo do artigo fornecido.",
    }

    return f"""Você é um assistente especializado em triagem de literatura científica
para revisões de escopo (scoping reviews) em medicina veterinária.
Versão do prompt: {versao}

SUA TAREFA:
Avaliar se um registro científico deve ser INCLUÍDO ou EXCLUÍDO de uma
revisão, com base nos critérios abaixo.

MODO DE TRIAGEM:
{modos_instrucao[modo]}

CRITÉRIOS DE INCLUSÃO:
{criterios_inclusao}

CRITÉRIOS DE EXCLUSÃO:
{criterios_exclusao}

INSTRUÇÕES OBRIGATÓRIAS:
- Em caso de dúvida, prefira INCLUIR (maximize sensibilidade)
- Não use conhecimento externo — avalie apenas o texto fornecido
- Responda EXCLUSIVAMENTE em JSON, sem texto adicional, sem markdown

FORMATO DA RESPOSTA (JSON estrito):
{{
  "decisao": "incluir" ou "excluir",
  "confianca": "alta", "media" ou "baixa",
  "justificativa": "uma frase curta explicando a decisão"
}}"""


def chamar_llm(cliente, prompt_sistema, titulo, conteudo):
    """
    Realiza uma chamada à API do Claude.

    Parâmetros:
        cliente        — instância Anthropic
        prompt_sistema — prompt construído com os critérios
        titulo         — título do artigo
        conteudo       — abstract ou texto completo (string)

    Retorna dict com decisao, confianca, justificativa.
    Em caso de erro retorna decisao='erro'.
    """
    msg_usuario = f"TÍTULO: {titulo}\n\nCONTEÚDO:\n{conteudo}"

    try:
        resp = cliente.messages.create(
            model=MODELO_LLM,
            max_tokens=MAX_TOKENS,
            temperature=TEMPERATURA,
            system=prompt_sistema,
            messages=[{"role": "user", "content": msg_usuario}]
        )

        texto = resp.content[0].text.strip()

        # Remove blocos markdown se o modelo os incluir
        if "```" in texto:
            partes = texto.split("```")
            for p in partes:
                p = p.strip()
                if p.startswith("json"):
                    p = p[4:].strip()
                if p.startswith("{"):
                    texto = p
                    break

        resultado = json.loads(texto)
        assert "decisao" in resultado
        return resultado

    except Exception as e:
        return {
            "decisao": "erro",
            "confianca": "N/A",
            "justificativa": f"Erro: {str(e)[:80]}"
        }


# ============================================================
# TRIAGEM EM LOTE (múltiplas rodadas)
# ============================================================

def rodar_triagem_lote(cliente, prompt_sistema, registros, n_rodadas, modo):
    """
    Executa N rodadas independentes de triagem sobre todos os registros.

    Cada rodada é completamente independente — o modelo não tem memória
    entre rodadas, garantindo avaliações realmente autônomas.

    Parâmetros:
        cliente        — instância Anthropic
        prompt_sistema — prompt com critérios
        registros      — lista de dicts com 'titulo' e 'conteudo'
        n_rodadas      — número de rodadas
        modo           — 'titulo', 'abstract' ou 'pdf'

    Retorna:
        matriz_decisoes — lista de listas: [registro][rodada] = decisao
        matriz_confianca
        matriz_justificativas
    """
    n = len(registros)
    # Inicializa matrizes: n_registros × n_rodadas
    matriz_d = [[None] * n_rodadas for _ in range(n)]
    matriz_c = [[None] * n_rodadas for _ in range(n)]
    matriz_j = [[None] * n_rodadas for _ in range(n)]

    for rodada in range(n_rodadas):
        log(f"Rodada {rodada+1}/{n_rodadas} iniciada ({n} registros)")

        for i, reg in enumerate(registros):
            res = chamar_llm(
                cliente,
                prompt_sistema,
                reg["titulo"],
                reg["conteudo"]
            )
            matriz_d[i][rodada] = res.get("decisao", "erro")
            matriz_c[i][rodada] = res.get("confianca", "N/A")
            matriz_j[i][rodada] = res.get("justificativa", "")

            # Progresso a cada 10 registros
            if (i + 1) % 10 == 0 or i == n - 1:
                print(f"    [{i+1}/{n}] OK", end="\r")

            time.sleep(PAUSA_ENTRE_CHAMADAS)

        print()  # Quebra de linha após barra de progresso
        log(f"Rodada {rodada+1} concluída.")

    return matriz_d, matriz_c, matriz_j


def calcular_estatisticas_rodadas(matriz_decisoes, n_rodadas):
    """
    Calcula kappas par a par entre todas as rodadas e
    retorna estatísticas consolidadas.

    Retorna dict com:
        kappas         — dict {par: valor}
        kappa_medio    — média de todos os kappas
        distribuicao   — proporção de 'incluir' por registro
        decisoes_finais — lista com decisão final por maioria
    """
    n_registros = len(matriz_decisoes)

    # Kappas par a par
    kappas = {}
    for i in range(n_rodadas):
        for j in range(i + 1, n_rodadas):
            col_i = [matriz_decisoes[r][i] for r in range(n_registros)]
            col_j = [matriz_decisoes[r][j] for r in range(n_registros)]
            k = calcular_kappa(col_i, col_j)
            kappas[f"R{i+1}xR{j+1}"] = k

    kappa_medio = round(
        sum(v for v in kappas.values() if v == v) /  # ignora NaN
        max(1, sum(1 for v in kappas.values() if v == v)), 4
    )

    dist = distribuicao_frequencia(matriz_decisoes)
    decisoes_finais = [
        decisao_por_maioria(matriz_decisoes[r]) for r in range(n_registros)
    ]

    return {
        "kappas": kappas,
        "kappa_medio": kappa_medio,
        "distribuicao": dist,
        "decisoes_finais": decisoes_finais,
    }


def imprimir_estatisticas(stats, n_rodadas):
    """Imprime um resumo estatístico das rodadas no terminal e no log."""
    subsecao("Estatísticas das rodadas do LLM")

    log(f"Kappa médio entre rodadas: {stats['kappa_medio']:.4f} "
        f"({interpretar_kappa(stats['kappa_medio'])})")

    for par, k in stats["kappas"].items():
        log(f"  Kappa {par}: {k:.4f}")

    decisoes = stats["decisoes_finais"]
    n_inc = decisoes.count("incluir")
    n_exc = decisoes.count("excluir")
    n_rev = decisoes.count("revisar")
    n_err = decisoes.count("erro")
    total = len(decisoes)

    log(f"Decisões finais (maioria de {n_rodadas} rodadas):")
    log(f"  Incluir:  {n_inc} ({n_inc/total*100:.1f}%)")
    log(f"  Excluir:  {n_exc} ({n_exc/total*100:.1f}%)")
    log(f"  Revisar:  {n_rev} (empate — revisão humana)")
    log(f"  Erro:     {n_err}")

    # Artigos borderline (entre 30% e 70% de 'incluir')
    borderline = [
        idx for idx, prop in stats["distribuicao"].items()
        if prop is not None and 0.3 < prop < 0.7
    ]
    log(f"Artigos borderline (decisão incerta): {len(borderline)}")


# ============================================================
# REVISÃO MANUAL INTERATIVA
# ============================================================

def selecionar_amostra_estratificada(decisoes_finais, proporcao, semente,
                                      excluir_indices=None):
    """
    Seleciona amostra aleatória estratificada por decisão do LLM.

    Estratificação garante que incluídos E excluídos sejam representados
    proporcionalmente — essencial para detectar falsos negativos.

    excluir_indices — set de índices já usados em rodadas anteriores
    """
    random.seed(semente)
    if excluir_indices is None:
        excluir_indices = set()

    indices_incluir = [i for i, d in enumerate(decisoes_finais)
                       if d == "incluir" and i not in excluir_indices]
    indices_excluir = [i for i, d in enumerate(decisoes_finais)
                       if d == "excluir" and i not in excluir_indices]

    n_inc = max(1, round(len(indices_incluir) * proporcao))
    n_exc = max(1, round(len(indices_excluir) * proporcao))

    amostra = (
        random.sample(indices_incluir, min(n_inc, len(indices_incluir))) +
        random.sample(indices_excluir, min(n_exc, len(indices_excluir)))
    )
    random.shuffle(amostra)
    return amostra


def revisao_manual_interativa(registros, indices_amostra,
                               decisoes_llm, modo):
    """
    Conduz a revisão manual interativa no terminal.

    Para cada artigo na amostra, mostra o conteúdo e pede y/n.
    Compara com a decisão do LLM e calcula o kappa.

    Retorna:
        decisoes_humanas — dict {indice: 'incluir'/'excluir'}
        kappa_humano_llm — float
    """
    subsecao(f"Revisão manual — {len(indices_amostra)} artigos")
    print(wrap("Para cada artigo abaixo, você irá digitar 'y' (incluir) ou 'n' (excluir)."))
    print(wrap("O LLM já avaliou estes artigos — sua avaliação será comparada com a dele."))
    input("\n  Pressione ENTER para começar...")

    decisoes_humanas = {}

    for num, idx in enumerate(indices_amostra, 1):
        reg = registros[idx]
        decisao_llm = decisoes_llm[idx]

        print()
        linha("─")
        print(f"  Artigo {num}/{len(indices_amostra)}")
        linha("─")
        print(wrap(f"TÍTULO: {reg['titulo']}"))

        if modo != "titulo" and reg["conteudo"]:
            # Mostra os primeiros 600 caracteres do conteúdo
            conteudo_curto = str(reg["conteudo"])[:600].replace("\n", " ")
            print()
            print(wrap(f"CONTEÚDO: {conteudo_curto}..."))

        print()
        resp = perguntar("Este artigo deve ser INCLUÍDO?", opcoes=["y", "n", "s"])
        # 's' = skip (pular sem registrar)

        if resp == "s":
            print("  → Pulado.")
            continue

        decisao_humana = "incluir" if resp == "y" else "excluir"
        decisoes_humanas[idx] = decisao_humana

        # Feedback imediato
        concordou = "✓ Concordância" if decisao_humana == decisao_llm else "✗ Discordância"
        print(f"  → Sua decisão: {decisao_humana.upper()} | LLM: {decisao_llm.upper()} | {concordou}")

    # Calcula kappa humano-LLM
    lista_humano = [decisoes_humanas[i] for i in indices_amostra
                    if i in decisoes_humanas]
    lista_llm    = [decisoes_llm[i]     for i in indices_amostra
                    if i in decisoes_humanas]

    kappa = calcular_kappa(lista_humano, lista_llm)

    subsecao("Resultado da revisão manual")
    concordancias = sum(1 for h, l in zip(lista_humano, lista_llm) if h == l)
    log(f"Artigos revisados: {len(lista_humano)}")
    log(f"Concordâncias: {concordancias} ({concordancias/max(1,len(lista_humano))*100:.1f}%)")
    log(f"Kappa humano-LLM: {kappa:.4f} ({interpretar_kappa(kappa)})")

    return decisoes_humanas, kappa


# ============================================================
# CALIBRAÇÃO DO PROMPT
# ============================================================

def calibrar_prompt(prompt_atual, criterios_inclusao, criterios_exclusao,
                    modo, discordancias_resumo):
    """
    Permite ao usuário refinar os critérios de elegibilidade após ver
    os casos de discordância. Gera um novo prompt com versão incrementada.

    O usuário pode:
        - Manter os critérios atuais (apenas rodar mais rodadas)
        - Editar os critérios de inclusão
        - Editar os critérios de exclusão
        - Editar ambos

    Retorna (novo_prompt, novos_criterios_inc, novos_criterios_exc, nova_versao)
    """
    subsecao("Calibração do prompt")
    print(wrap("O kappa humano-LLM ficou abaixo do threshold. Veja os casos de discordância:"))
    print()

    for i, caso in enumerate(discordancias_resumo[:5], 1):
        print(f"  [{i}] {str(caso['titulo'])[:70]}")
        print(f"       Humano: {caso['humano']} | LLM: {caso['llm']}")
        print()

    editar = perguntar(
        "Deseja editar os critérios antes de rodar mais rodadas?",
        opcoes=["s", "n"]
    )

    if editar == "n":
        # Só incrementa a versão para rastrear que houve nova rodada
        partes = VERSAO_PROMPT.split(".")
        nova_versao = f"{partes[0]}.{int(partes[-1])+1}"
        novo_prompt = construir_prompt_sistema(
            criterios_inclusao, criterios_exclusao, modo, nova_versao
        )
        return novo_prompt, criterios_inclusao, criterios_exclusao, nova_versao

    print()
    print("  Critérios de inclusão atuais:")
    print(wrap(criterios_inclusao, indent=4))

    editar_inc = perguntar("Editar critérios de INCLUSÃO?", opcoes=["s", "n"])
    if editar_inc == "s":
        criterios_inclusao = perguntar_multilinhas(
            "Digite os novos critérios de INCLUSÃO:"
        )

    print()
    print("  Critérios de exclusão atuais:")
    print(wrap(criterios_exclusao, indent=4))

    editar_exc = perguntar("Editar critérios de EXCLUSÃO?", opcoes=["s", "n"])
    if editar_exc == "s":
        criterios_exclusao = perguntar_multilinhas(
            "Digite os novos critérios de EXCLUSÃO:"
        )

    # Incrementa versão
    partes = VERSAO_PROMPT.split(".")
    nova_versao = f"{partes[0]}.{int(partes[-1])+1}"

    novo_prompt = construir_prompt_sistema(
        criterios_inclusao, criterios_exclusao, modo, nova_versao
    )

    log(f"Prompt calibrado. Nova versão: {nova_versao}")
    log(f"Hash do novo prompt: {hashlib.sha256(novo_prompt.encode()).hexdigest()[:12]}")

    return novo_prompt, criterios_inclusao, criterios_exclusao, nova_versao


# ============================================================
# GRAVAÇÃO DOS RESULTADOS
# ============================================================

def gravar_resultado_planilha(caminho_entrada, df_original, aba,
                               decisoes_finais, nome_coluna_resultado,
                               caminho_saida=None):
    """
    Adiciona a coluna de resultado na planilha e salva.

    Se caminho_saida não fornecido, cria um novo arquivo com sufixo
    '_resultado' para não sobrescrever o original.

    Parâmetros:
        caminho_entrada      — arquivo original
        df_original          — DataFrame lido
        aba                  — nome da aba
        decisoes_finais      — lista alinhada com o DataFrame
        nome_coluna_resultado — nome da nova coluna (ex: 'LLM_titulo_v1')
        caminho_saida        — caminho do arquivo de saída (opcional)
    """
    if caminho_saida is None:
        p = Path(caminho_entrada)
        caminho_saida = str(p.parent / f"{p.stem}_resultado{p.suffix}")

    df_resultado = df_original.copy()
    df_resultado[nome_coluna_resultado] = decisoes_finais

    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
        df_resultado.to_excel(writer, sheet_name=aba, index=False)

    log(f"Resultado gravado em: {caminho_saida}")
    log(f"Coluna adicionada: '{nome_coluna_resultado}'")
    return caminho_saida


def gravar_log_metadados(prompt_sistema, versao_prompt, modo,
                          n_rodadas, stats, kappa_humano_llm,
                          threshold_kappa, passou_threshold):
    """
    Registra todos os metadados metodológicos no log.
    Estes dados devem ser incluídos na seção Methods do artigo.
    """
    subsecao("Metadados metodológicos (para seção Methods)")
    log(f"Modelo LLM: {MODELO_LLM}")
    log(f"Temperatura: {TEMPERATURA}")
    log(f"Modo de triagem: {modo}")
    log(f"Versão do prompt: {versao_prompt}")
    log(f"Hash do prompt: {hashlib.sha256(prompt_sistema.encode()).hexdigest()[:16]}")
    log(f"Número de rodadas LLM: {n_rodadas}")
    log(f"Kappa médio entre rodadas LLM: {stats['kappa_medio']:.4f}")
    log(f"Kappa humano-LLM (validação): {kappa_humano_llm:.4f}")
    log(f"Threshold de kappa: {threshold_kappa}")
    log(f"Passou o threshold: {'SIM' if passou_threshold else 'NÃO'}")
    log(f"Proporção de validação humana: {PROPORCAO_VALIDACAO*100:.0f}%")
    log(f"Semente aleatória: {SEMENTE_ALEATORIA}")


# ============================================================
# FUNÇÃO PRINCIPAL — ORQUESTRAÇÃO DO FLUXO
# ============================================================

def main():
    titulo_secao("SCREENING TOOL — TRIAGEM ITERATIVA ASSISTIDA POR IA")
    print(wrap("Ferramenta de triagem de literatura para scoping reviews com "
               "calibração iterativa humano-IA."))

    # ----------------------------------------------------------
    # PASSO 1: Verificar chave de API
    # ----------------------------------------------------------
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        print()
        print(wrap("ERRO: Variável de ambiente ANTHROPIC_API_KEY não encontrada."))
        print(wrap("Configure com: export ANTHROPIC_API_KEY='sua-chave-aqui'"))
        sys.exit(1)

    cliente = Anthropic(api_key=api_key)
    log("Cliente Anthropic inicializado.")

    # ----------------------------------------------------------
    # PASSO 2: Carregar planilha
    # ----------------------------------------------------------
    subsecao("1. Carregamento da planilha")

    caminho = perguntar("Caminho da planilha Excel (ex: dados.xlsx)")
    df, aba = carregar_planilha(caminho)

    log(f"Planilha carregada: {caminho} | Aba: {aba} | {len(df)} registros")
    print(wrap(f"✓ {len(df)} registros carregados da aba '{aba}'"))

    # ----------------------------------------------------------
    # PASSO 3: Selecionar coluna de título
    # ----------------------------------------------------------
    subsecao("2. Identificação das colunas")
    print(wrap("Selecione a coluna que contém os TÍTULOS dos artigos:"))
    col_titulo = selecionar_coluna(df, "Número ou nome da coluna de TÍTULO")

    # ----------------------------------------------------------
    # PASSO 4: Escolher modo de triagem
    # ----------------------------------------------------------
    subsecao("3. Modo de triagem")
    print()
    print("  Opções disponíveis:")
    print("  [t] Título — usa apenas o título de cada artigo")
    print("  [a] Abstract — usa título + abstract de uma coluna da planilha")
    print("  [p] PDF — usa título + texto completo de PDFs em uma pasta")
    print()

    modo_opcao = perguntar("Modo de triagem", opcoes=["t", "a", "p"])
    modo_map = {"t": "titulo", "a": "abstract", "p": "pdf"}
    modo = modo_map[modo_opcao]

    col_abstract = None
    pasta_pdf = None

    if modo == "abstract":
        print(wrap("\nSelecione a coluna que contém os ABSTRACTS:"))
        col_abstract = selecionar_coluna(df, "Número ou nome da coluna de ABSTRACT")

    elif modo == "pdf":
        if not PDF_DISPONIVEL:
            print(wrap("ERRO: pypdf não instalado. Execute: pip install pypdf"))
            sys.exit(1)
        pasta_pdf = perguntar("Caminho da pasta com os arquivos PDF")
        if not Path(pasta_pdf).is_dir():
            print(wrap(f"ERRO: Pasta não encontrada: {pasta_pdf}"))
            sys.exit(1)
        print(wrap(f"✓ Pasta encontrada. PDFs serão associados pelo PMID ou título."))

    n_rodadas = N_RODADAS_TITULO if modo == "titulo" else N_RODADAS_ABSTRACT
    log(f"Modo selecionado: {modo} | Rodadas iniciais: {n_rodadas}")

    # ----------------------------------------------------------
    # PASSO 5: Critérios de elegibilidade
    # ----------------------------------------------------------
    subsecao("4. Critérios de elegibilidade")
    print(wrap("Você pode colar diretamente do seu protocolo de revisão."))

    criterios_inclusao = perguntar_multilinhas(
        "CRITÉRIOS DE INCLUSÃO (o que deve ser incluído?):"
    )
    criterios_exclusao = perguntar_multilinhas(
        "CRITÉRIOS DE EXCLUSÃO (o que deve ser excluído?):"
    )

    # ----------------------------------------------------------
    # PASSO 6: Preparar registros
    # ----------------------------------------------------------
    # Monta lista de dicts com titulo e conteudo para cada artigo
    registros = []
    col_pmid = next((c for c in df.columns if "pmid" in c.lower()), None)

    for idx, row in df.iterrows():
        titulo = str(row.get(col_titulo, "")).strip()

        if modo == "titulo":
            conteudo = ""

        elif modo == "abstract":
            conteudo = str(row.get(col_abstract, "")).strip()
            if conteudo in ("", "nan", "NaN"):
                conteudo = "(abstract não disponível)"

        else:  # PDF
            pmid = str(row.get(col_pmid, "")).strip() if col_pmid else ""
            # Tenta encontrar o PDF pelo PMID ou pelo título
            pdf_encontrado = False
            for ext in [".pdf", ".PDF"]:
                if pmid:
                    pdf_path = Path(pasta_pdf) / f"{pmid}{ext}"
                    if pdf_path.exists():
                        conteudo = extrair_texto_pdf(pdf_path)
                        pdf_encontrado = True
                        break
            if not pdf_encontrado:
                conteudo = "(PDF não encontrado — usando apenas título)"

        registros.append({"titulo": titulo, "conteudo": conteudo,
                           "pmid": str(row.get(col_pmid, idx)) if col_pmid else str(idx)})

    log(f"Registros preparados: {len(registros)}")

    # ----------------------------------------------------------
    # PASSO 7: Construir prompt e rodar triagem
    # ----------------------------------------------------------
    versao_atual = VERSAO_PROMPT
    prompt_atual = construir_prompt_sistema(
        criterios_inclusao, criterios_exclusao, modo, versao_atual
    )

    log(f"Hash do prompt inicial: {hashlib.sha256(prompt_atual.encode()).hexdigest()[:12]}")

    subsecao(f"5. Triagem LLM — {n_rodadas} rodadas (modo: {modo})")
    print(wrap(f"O LLM irá analisar {len(registros)} registros em {n_rodadas} "
               f"rodadas independentes. Isso pode levar alguns minutos."))
    input("\n  Pressione ENTER para iniciar a triagem...")

    matriz_d, matriz_c, matriz_j = rodar_triagem_lote(
        cliente, prompt_atual, registros, n_rodadas, modo
    )

    stats = calcular_estatisticas_rodadas(matriz_d, n_rodadas)
    imprimir_estatisticas(stats, n_rodadas)

    decisoes_atuais = stats["decisoes_finais"]

    # ----------------------------------------------------------
    # PASSO 8: Revisão manual — Amostra 1
    # ----------------------------------------------------------
    subsecao("6. Revisão manual — Amostra 1 (10%)")

    indices_amostra_1 = selecionar_amostra_estratificada(
        decisoes_atuais, PROPORCAO_VALIDACAO, SEMENTE_ALEATORIA
    )
    log(f"Amostra 1 selecionada: {len(indices_amostra_1)} artigos")

    decisoes_humanas_1, kappa_1 = revisao_manual_interativa(
        registros, indices_amostra_1, decisoes_atuais, modo
    )

    passou_threshold_1 = kappa_1 >= THRESHOLD_KAPPA

    # ----------------------------------------------------------
    # PASSO 9: Calibração iterativa (se kappa < threshold)
    # ----------------------------------------------------------
    kappa_final = kappa_1
    rodadas_total = n_rodadas

    if not passou_threshold_1:
        subsecao("7. Calibração necessária")
        log(f"Kappa {kappa_1:.4f} < threshold {THRESHOLD_KAPPA}. Iniciando calibração.")
        print(wrap(f"Kappa humano-LLM ({kappa_1:.4f}) está abaixo do mínimo "
                   f"aceitável ({THRESHOLD_KAPPA}). Vamos calibrar o prompt."))

        # Prepara resumo das discordâncias para mostrar ao usuário
        discordancias = [
            {
                "titulo": registros[i]["titulo"],
                "humano": decisoes_humanas_1[i],
                "llm": decisoes_atuais[i]
            }
            for i in indices_amostra_1
            if i in decisoes_humanas_1 and decisoes_humanas_1[i] != decisoes_atuais[i]
        ]

        prompt_atual, criterios_inclusao, criterios_exclusao, versao_atual = \
            calibrar_prompt(
                prompt_atual, criterios_inclusao, criterios_exclusao,
                modo, discordancias
            )

        # Roda mais rodadas com prompt calibrado
        subsecao(f"8. Rodadas de calibração ({N_RODADAS_CALIBRACAO} rodadas)")
        input(f"\n  Pressione ENTER para rodar mais {N_RODADAS_CALIBRACAO} rodadas...")

        matriz_d2, matriz_c2, matriz_j2 = rodar_triagem_lote(
            cliente, prompt_atual, registros, N_RODADAS_CALIBRACAO, modo
        )

        # Combina todas as rodadas para decisão final consolidada
        n_total = n_rodadas + N_RODADAS_CALIBRACAO
        matriz_combinada = [
            matriz_d[i] + matriz_d2[i] for i in range(len(registros))
        ]
        stats_2 = calcular_estatisticas_rodadas(matriz_combinada, n_total)
        imprimir_estatisticas(stats_2, n_total)

        decisoes_atuais = stats_2["decisoes_finais"]
        rodadas_total = n_total

        # Amostra 2 — diferente da primeira
        subsecao("9. Revisão manual — Amostra 2 (10%, diferente da 1ª)")

        indices_amostra_2 = selecionar_amostra_estratificada(
            decisoes_atuais,
            PROPORCAO_VALIDACAO,
            SEMENTE_ALEATORIA + 1,  # Semente diferente = amostra diferente
            excluir_indices=set(indices_amostra_1)
        )
        log(f"Amostra 2 selecionada: {len(indices_amostra_2)} artigos")

        decisoes_humanas_2, kappa_2 = revisao_manual_interativa(
            registros, indices_amostra_2, decisoes_atuais, modo
        )

        kappa_final = kappa_2
        passou_threshold_final = kappa_2 >= THRESHOLD_KAPPA

        log(f"Kappa amostra 1: {kappa_1:.4f} | Kappa amostra 2: {kappa_2:.4f}")
        if kappa_2 > kappa_1:
            log(f"✓ Melhora de {kappa_2 - kappa_1:.4f} após calibração.")
        else:
            log(f"⚠ Kappa não melhorou após calibração.")

        if not passou_threshold_final:
            print()
            print(wrap(f"⚠ Kappa ({kappa_2:.4f}) ainda abaixo do threshold ({THRESHOLD_KAPPA})."))
            print(wrap("Recomendamos revisar manualmente os artigos borderline ou "
                       "reformular os critérios antes de prosseguir."))
            continuar = perguntar(
                "Gravar resultado mesmo assim?", opcoes=["s", "n"]
            )
            if continuar == "n":
                log("Usuário optou por não gravar. Encerrando.")
                sys.exit(0)
    else:
        log(f"✓ Kappa {kappa_1:.4f} >= threshold {THRESHOLD_KAPPA}. Resultado aceito.")
        passou_threshold_final = True

    # ----------------------------------------------------------
    # PASSO 10: Gravar resultado na planilha
    # ----------------------------------------------------------
    subsecao("10. Gravação dos resultados")

    nome_coluna = f"LLM_{modo}_v{versao_atual}"
    print(wrap(f"A coluna '{nome_coluna}' será adicionada à planilha original."))

    caminho_saida = perguntar(
        f"Caminho do arquivo de saída (ENTER para padrão)",
    )
    if not caminho_saida or caminho_saida.strip() == "":
        caminho_saida = None

    # Alinha as decisões com o DataFrame (que pode ter mais linhas)
    decisoes_para_gravar = decisoes_atuais[:len(df)]
    while len(decisoes_para_gravar) < len(df):
        decisoes_para_gravar.append("sem_dado")

    arquivo_final = gravar_resultado_planilha(
        caminho, df, aba, decisoes_para_gravar,
        nome_coluna, caminho_saida
    )

    # ----------------------------------------------------------
    # PASSO 11: Registrar metadados no log
    # ----------------------------------------------------------
    gravar_log_metadados(
        prompt_atual, versao_atual, modo,
        rodadas_total, stats, kappa_final,
        THRESHOLD_KAPPA, passou_threshold_final
    )

    # ----------------------------------------------------------
    # RESUMO FINAL
    # ----------------------------------------------------------
    titulo_secao("TRIAGEM CONCLUÍDA")

    decisoes_final = decisoes_atuais
    n_inc = decisoes_final.count("incluir")
    n_exc = decisoes_final.count("excluir")
    n_rev = decisoes_final.count("revisar")

    print(wrap(f"Resultado final: {n_inc} incluídos | {n_exc} excluídos | {n_rev} para revisão"))
    print(wrap(f"Kappa humano-LLM final: {kappa_final:.4f} ({interpretar_kappa(kappa_final)})"))
    print(wrap(f"Planilha salva em: {arquivo_final}"))
    print(wrap(f"Log completo em: {LOG_ARQUIVO}"))
    print()
    print(wrap("Próximos passos sugeridos:"))
    print(wrap("  → Revise manualmente os artigos marcados como 'revisar'"))
    print(wrap("  → Baixe os PDFs dos artigos marcados como 'incluir'"))
    print(wrap("  → Use este log para redigir a seção Methods"))


# ============================================================
# PONTO DE ENTRADA
# ============================================================

if __name__ == "__main__":
    main()
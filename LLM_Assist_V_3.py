"""
================================================================================
SCREENING TOOL — TRIAGEM ITERATIVA ASSISTIDA POR IA PARA SCOPING REVIEWS
================================================================================

Autor: Philipe Paschoal Luz Pereira | FMVZ-USP
Manuscrito: "Therapeutic immunobiologicals in veterinary medicine: a scoping
             review. Part I - Antibodies."

VERSÃO 3.0 — Melhorias sobre V2:
    1. Navegação com confirmação e opção de voltar em etapas de configuração
    2. Modo abstract aceita pasta de PDFs (extrai primeiros chars) além de coluna
    3. Barra de progresso visual durante rodadas LLM
    4. Explicação explícita das teclas y/n/s na revisão manual
    5. Suporte a múltiplos revisores com cálculo de kappa inter-observadores
    6. Usuário decide se aceita o kappa preliminar (não há gate automático)
    7. Log iniciado desde o primeiro segundo, com registro de todas as interações
    8. Modo de triagem selecionado PRIMEIRO (antes de carregar arquivos)
    9. Log contém kappa e todos os dados brutos (CSV) de cada revisão manual

DESCRIÇÃO:
    Ferramenta interativa de linha de comando que implementa um protocolo de
    triagem de literatura científica com calibração iterativa humano-IA.
    Suporta triagem por título, abstract (coluna Excel ou pasta PDF) ou texto
    completo (PDF).

FLUXO DO PROGRAMA:
    1.  Inicializa log
    2.  Verifica chave de API
    3.  Usuário escolhe o modo: título / abstract / PDF
    4.  Usuário carrega os dados adequados ao modo escolhido
    5.  Usuário digita os critérios de elegibilidade
    6.  Confirmação geral antes de iniciar a triagem
    7.  LLM roda N rodadas de triagem (com barra de progresso)
    8.  Revisão manual interativa de 10% (múltiplos revisores suportados)
    9.  Calcula kappa humano-LLM; usuário decide se aceita ou calibra
    10. Se calibrar: mais rodadas + segunda revisão manual → usuário decide novamente
    11. Grava coluna de resultado na planilha
    12. Registra metadados completos (kappas, matrizes, CSV bruto) no log

DEPENDÊNCIAS:
    pip install anthropic pandas openpyxl pypdf

USO:
    python LLM_Assist_V_3.py

VARIÁVEL DE AMBIENTE:
    ANTHROPIC_API_KEY — sua chave de API da Anthropic
================================================================================
"""

import os
import sys
import csv
import io
import json
import time
import random
import hashlib
import textwrap
from datetime import datetime
from pathlib import Path
from itertools import combinations

import pandas as pd

# pypdf é opcional — só necessário para modos que usam PDF
try:
    from pypdf import PdfReader
    PDF_DISPONIVEL = True
except ImportError:
    PDF_DISPONIVEL = False

from anthropic import Anthropic


# ============================================================
# CONSTANTES GLOBAIS
# ============================================================

MODELO_LLM              = "claude-sonnet-4-6"
TEMPERATURA             = 0           # Máxima reprodutibilidade
MAX_TOKENS              = 400
PAUSA_ENTRE_CHAMADAS    = 0.8         # Segundos entre chamadas à API
THRESHOLD_KAPPA         = 0.80        # Referência de kappa aceitável (substancial)
PROPORCAO_VALIDACAO     = 0.10        # Proporção para validação humana (em Decimal)
SEMENTE_ALEATORIA       = 42

N_RODADAS_TITULO        = 2           # Rodadas para triagem de títulos
N_RODADAS_ABSTRACT      = 5           # Rodadas para triagem de abstracts/PDFs
N_RODADAS_CALIBRACAO    = 5           # Rodadas extras após calibração

N_REVISORES             = 1           # Número de revisores humanos (configurável)
ABSTRACT_PDF_MAX_CHARS  = 3000        # Chars extraídos de PDF no modo abstract

VERSAO_PROMPT           = "1.0"
LOG_ARQUIVO             = "screening_log.txt"

# Largura do terminal para formatação
LARGURA_TERMINAL        = 72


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


def log_interacao(pergunta, resposta, arquivo=LOG_ARQUIVO):
    """
    Registra uma interação usuário→programa NO ARQUIVO APENAS (não no terminal).
    Permite rastrear todo o histórico de decisões do usuário no log.
    """
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(arquivo, "a", encoding="utf-8") as f:
        f.write(f"[{ts}] [INTERAÇÃO] Pergunta: {pergunta}\n")
        f.write(f"[{ts}] [INTERAÇÃO] Resposta: {resposta}\n")


def perguntar(prompt, opcoes=None, registrar=True):
    """
    Faz uma pergunta ao usuário e retorna a resposta.
    Se opcoes fornecido, valida que a resposta está nas opções.
    registrar=False desativa o log da interação (para prompts internos).
    """
    while True:
        if opcoes:
            resp = input(f"\n  {prompt} [{'/'.join(opcoes)}]: ").strip().lower()
            if resp in opcoes:
                if registrar:
                    log_interacao(prompt, resp)
                return resp
            print(f"  → Por favor, responda com: {', '.join(opcoes)}")
        else:
            resp = input(f"\n  {prompt}: ").strip()
            if resp:
                if registrar:
                    log_interacao(prompt, resp)
                return resp
            print("  → Resposta não pode ser vazia.")


def perguntar_opcional(prompt, registrar=True):
    """
    Pergunta de resposta opcional — aceita ENTER sem texto (retorna string vazia).
    """
    resp = input(f"\n  {prompt}: ").strip()
    if registrar:
        log_interacao(prompt, resp if resp else "(vazio)")
    return resp


def perguntar_com_voltar(prompt, opcoes=None):
    """
    Como perguntar(), mas inclui 'v' como opção válida para voltar.
    Retorna a resposta (incluindo 'v' se o usuário escolher voltar).
    O chamador é responsável por verificar se o retorno é 'v'.
    """
    opcoes_com_voltar = list(opcoes) + ["v"] if opcoes else None
    sufixo_voltar = " | v=voltar"

    while True:
        if opcoes_com_voltar:
            exibir = opcoes_com_voltar[:-1]  # não exibe 'v' no conjunto principal
            resp = input(
                f"\n  {prompt} [{'/'.join(exibir)}{sufixo_voltar}]: "
            ).strip().lower()
            if resp in opcoes_com_voltar:
                if resp != "v":
                    log_interacao(prompt, resp)
                return resp
            print(f"  → Por favor, responda com: {', '.join(exibir)} ou 'v' para voltar")
        else:
            resp = input(f"\n  {prompt} (ou 'v' para voltar): ").strip()
            if resp.lower() == "v":
                return "v"
            if resp:
                log_interacao(prompt, resp)
                return resp
            print("  → Resposta não pode ser vazia (ou 'v' para voltar).")


def perguntar_multilinhas(prompt, registrar=True):
    """
    Coleta entrada de múltiplas linhas do usuário.
    Encerra quando o usuário digita uma linha vazia após pelo menos uma linha.
    Registra o conteúdo completo no log.
    """
    print(f"\n  {prompt}")
    print("  (Digite o texto. Pressione ENTER duas vezes para finalizar)\n")
    linhas = []
    while True:
        linha_input = input("  > ")
        if linha_input == "" and linhas:
            break
        linhas.append(linha_input)
    texto = "\n".join(linhas)
    if registrar:
        with open(LOG_ARQUIVO, "a", encoding="utf-8") as f:
            ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            f.write(f"[{ts}] [INTERAÇÃO] {prompt}\n")
            f.write(f"[{ts}] [CRITÉRIO] {texto}\n")
    return texto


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
    if k != k:  return "indeterminado (NaN)"
    if k < 0:   return "sem concordância"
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
    if inc > exc:  return "incluir"
    if exc > inc:  return "excluir"
    return "revisar"


def calcular_matriz_confusao(lista_humano, lista_llm):
    """
    Calcula TP, FP, FN, TN com 'incluir' como classe positiva.
    Referência: decisão humana. Predição: decisão do LLM.

    Retorna dict {TP, FP, FN, TN}.
    """
    tp = sum(1 for h, l in zip(lista_humano, lista_llm)
             if h == "incluir" and l == "incluir")
    fp = sum(1 for h, l in zip(lista_humano, lista_llm)
             if h == "excluir" and l == "incluir")
    fn = sum(1 for h, l in zip(lista_humano, lista_llm)
             if h == "incluir" and l == "excluir")
    tn = sum(1 for h, l in zip(lista_humano, lista_llm)
             if h == "excluir" and l == "excluir")
    return {"TP": tp, "FP": fp, "FN": fn, "TN": tn}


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
    Lança FileNotFoundError se o arquivo não existir.
    """
    wb_path = Path(caminho)
    if not wb_path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")

    xls = pd.ExcelFile(caminho)

    if "deduplicate" in xls.sheet_names:
        aba = "deduplicate"
        df_raw = pd.read_excel(caminho, sheet_name=aba, header=0)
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
    Retorna o nome da coluna selecionada, ou None se o usuário digitar 'v'.
    """
    listar_colunas(df)
    while True:
        resp = input(
            f"\n  {prompt} (número ou nome exato | 'v' para voltar): "
        ).strip()
        if resp.lower() == "v":
            return None
        if resp.isdigit() and int(resp) < len(df.columns):
            nome = df.columns[int(resp)]
            log_interacao(prompt, f"{resp} → {nome}")
            return nome
        if resp in df.columns:
            log_interacao(prompt, resp)
            return resp
        print("  → Coluna não encontrada. Tente novamente ou 'v' para voltar.")


def extrair_texto_pdf(caminho_pdf, max_chars=8000):
    """
    Extrai texto de um arquivo PDF usando pypdf.
    Retorna string com o texto (limitada a max_chars), ou string vazia em erro.
    """
    if not PDF_DISPONIVEL:
        return ""
    try:
        reader = PdfReader(str(caminho_pdf))
        texto = "\n".join(
            page.extract_text() or "" for page in reader.pages
        )
        return texto[:max_chars]
    except Exception:
        return ""


def construir_registros_de_pasta_pdf(pasta_pdf, df, col_titulo, col_pmid,
                                      max_chars=ABSTRACT_PDF_MAX_CHARS):
    """
    Constrói registros para triagem a partir de uma pasta de PDFs.
    Pode receber um DataFrame para metadados (título, PMID) ou None.

    Se df fornecido: associa PDFs a registros por PMID (nome do arquivo) ou
    título normalizado.
    Se df=None: cria registros diretamente dos arquivos PDF na pasta.

    max_chars — limite de caracteres extraídos (3000 para abstract, 8000 para PDF).

    Retorna lista de dicts: {'titulo': str, 'conteudo': str, 'pmid': str}
    """
    pasta = Path(pasta_pdf)
    pdfs_disponiveis = {p.stem.lower(): p for p in pasta.glob("*.pdf")}
    pdfs_disponiveis.update({p.stem.lower(): p for p in pasta.glob("*.PDF")})

    registros = []
    n_encontrados = 0

    if df is not None:
        for idx, row in df.iterrows():
            titulo = str(row.get(col_titulo, "")).strip()
            pmid   = str(row.get(col_pmid, "")).strip() if col_pmid else ""

            pdf_path = None
            # 1ª tentativa: nome do arquivo == PMID
            if pmid and pmid.lower() in pdfs_disponiveis:
                pdf_path = pdfs_disponiveis[pmid.lower()]
            else:
                # 2ª tentativa: título normalizado
                titulo_norm = "".join(c for c in titulo.lower()
                                      if c.isalnum() or c == " ")[:40].strip()
                for stem, path in pdfs_disponiveis.items():
                    stem_norm = "".join(c for c in stem
                                        if c.isalnum() or c == " ")
                    if titulo_norm and stem_norm.startswith(titulo_norm[:20]):
                        pdf_path = path
                        break

            if pdf_path:
                conteudo = extrair_texto_pdf(pdf_path, max_chars=max_chars)
                n_encontrados += 1
            else:
                conteudo = "(PDF não encontrado — usando apenas título)"

            registros.append({
                "titulo":  titulo,
                "conteudo": conteudo,
                "pmid":    pmid or str(idx)
            })
    else:
        # Sem planilha: usa os próprios PDFs como fonte de registros
        for stem, pdf_path in sorted(pdfs_disponiveis.items()):
            conteudo = extrair_texto_pdf(pdf_path, max_chars=max_chars)
            registros.append({
                "titulo":  stem,
                "conteudo": conteudo,
                "pmid":    stem
            })
            n_encontrados += 1

    log(f"PDFs associados/carregados: {n_encontrados}/{len(registros)} registros")
    return registros


# ============================================================
# COMUNICAÇÃO COM A API
# ============================================================

def construir_prompt_sistema(criterios_inclusao, criterios_exclusao,
                              modo, versao=VERSAO_PROMPT):
    """
    Constrói o prompt do sistema com os critérios do usuário.
    O prompt é versionado e seu hash é registrado no log.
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

def barra_progresso(atual, total, rodada, n_rodadas, largura=20):
    """
    Exibe uma barra de progresso ASCII in-place:
      Rodada 2/5: [████████░░░░░░░░░░░░] 40% (40/100 artigos)
    Usa carriage return em terminais interativos para sobrescrever a linha.
    """
    proporcao = atual / max(total, 1)
    preenchido = int(largura * proporcao)
    barra = "█" * preenchido + "░" * (largura - preenchido)
    pct = int(proporcao * 100)
    texto = (
        f"  Rodada {rodada}/{n_rodadas}: [{barra}] {pct}% "
        f"({atual}/{total} artigos)"
    )
    if sys.stdout.isatty():
        print(f"\r{texto}", end="", flush=True)
    else:
        # Ambiente não-interativo (pipe/arquivo): imprime só a cada 10 ou no fim
        if atual % 10 == 0 or atual == total:
            print(texto)


def rodar_triagem_lote(cliente, prompt_sistema, registros, n_rodadas, modo):
    """
    Executa N rodadas independentes de triagem sobre todos os registros.

    Retorna:
        matriz_decisoes    — lista de listas: [registro][rodada] = decisao
        matriz_confianca
        matriz_justificativas
    """
    n = len(registros)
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

            barra_progresso(i + 1, n, rodada + 1, n_rodadas)
            time.sleep(PAUSA_ENTRE_CHAMADAS)

        if sys.stdout.isatty():
            print()  # quebra a linha após a barra de progresso
        log(f"Rodada {rodada+1} concluída.")

    return matriz_d, matriz_c, matriz_j


def calcular_estatisticas_rodadas(matriz_decisoes, n_rodadas):
    """
    Calcula kappas par a par entre todas as rodadas e
    retorna estatísticas consolidadas.
    """
    n_registros = len(matriz_decisoes)

    kappas = {}
    for i in range(n_rodadas):
        for j in range(i + 1, n_rodadas):
            col_i = [matriz_decisoes[r][i] for r in range(n_registros)]
            col_j = [matriz_decisoes[r][j] for r in range(n_registros)]
            k = calcular_kappa(col_i, col_j)
            kappas[f"R{i+1}xR{j+1}"] = k

    kappa_medio = round(
        sum(v for v in kappas.values() if v == v) /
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
    Garante que incluídos E excluídos sejam representados proporcionalmente.
    excluir_indices — set de índices já usados em rodadas anteriores.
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


def revisao_manual_interativa(registros, indices_amostra, decisoes_llm, modo):
    """
    Conduz a revisão manual interativa no terminal para um único revisor.

    Retorna:
        decisoes_humanas — dict {indice: 'incluir'/'excluir'}
        kappa_humano_llm — float
    """
    print()
    print(wrap(f"  {len(indices_amostra)} artigos serão apresentados para revisão."))
    print()
    print("  Teclas disponíveis durante a revisão:")
    print("    y = incluir este artigo")
    print("    n = excluir este artigo")
    print("    s = pular (não registrar decisão para este artigo)")
    print()
    print(wrap("O LLM já avaliou estes artigos — sua avaliação será comparada."))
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
            conteudo_curto = str(reg["conteudo"])[:600].replace("\n", " ")
            print()
            print(wrap(f"CONTEÚDO: {conteudo_curto}..."))

        print()
        resp = perguntar(
            "Decisão: [y=incluir | n=excluir | s=pular] →",
            opcoes=["y", "n", "s"],
            registrar=True
        )

        if resp == "s":
            print("  → Pulado.")
            continue

        decisao_humana = "incluir" if resp == "y" else "excluir"
        decisoes_humanas[idx] = decisao_humana

        concordou = "✓ Concordância" if decisao_humana == decisao_llm else "✗ Discordância"
        print(
            f"  → Sua decisão: {decisao_humana.upper()} | "
            f"LLM: {decisao_llm.upper()} | {concordou}"
        )

    lista_humano = [decisoes_humanas[i] for i in indices_amostra
                    if i in decisoes_humanas]
    lista_llm    = [decisoes_llm[i]     for i in indices_amostra
                    if i in decisoes_humanas]

    kappa = calcular_kappa(lista_humano, lista_llm)

    subsecao("Resultado da revisão")
    concordancias = sum(1 for h, l in zip(lista_humano, lista_llm) if h == l)
    log(f"Artigos revisados: {len(lista_humano)}")
    log(f"Concordâncias: {concordancias} ({concordancias/max(1,len(lista_humano))*100:.1f}%)")
    log(f"Kappa humano-LLM: {kappa:.4f} ({interpretar_kappa(kappa)})")

    return decisoes_humanas, kappa


def revisao_multiplos_revisores(indices_amostra, registros, decisoes_llm,
                                 modo, n_revisores):
    """
    Executa a revisão manual para n_revisores revisores independentes.

    Cada revisor avalia a mesma amostra de forma independente.
    Quando n_revisores == 1, o comportamento é idêntico à função simples.

    Retorna:
        lista_decisoes_obs  — lista de n dicts {idx: 'incluir'/'excluir'}
        kappas_obs_llm      — lista de n floats (revisor_i vs LLM)
        kappas_inter_obs    — dict {(i,j): kappa} para todos os pares
        kappa_consenso      — kappa usando voto majoritário dos revisores vs LLM
    """
    lista_decisoes_obs = []
    kappas_obs_llm     = []

    for rev_num in range(1, n_revisores + 1):
        if n_revisores > 1:
            subsecao(f"Revisão manual — Revisor {rev_num}/{n_revisores}")
            print(wrap(
                f"Revisor {rev_num}: avalie os artigos de forma independente, "
                "sem consultar os outros revisores."
            ))
        else:
            subsecao("Revisão manual")

        decisoes, kappa = revisao_manual_interativa(
            registros, indices_amostra, decisoes_llm, modo
        )
        lista_decisoes_obs.append(decisoes)
        kappas_obs_llm.append(kappa)

    # Kappas inter-observadores (só relevante se n_revisores > 1)
    kappas_inter_obs = {}
    if n_revisores > 1:
        for (i, dec_i), (j, dec_j) in combinations(enumerate(lista_decisoes_obs), 2):
            # Intersecção dos índices revisados por ambos
            indices_comuns = set(dec_i.keys()) & set(dec_j.keys())
            if indices_comuns:
                la = [dec_i[k] for k in sorted(indices_comuns)]
                lb = [dec_j[k] for k in sorted(indices_comuns)]
                kappas_inter_obs[(i + 1, j + 1)] = calcular_kappa(la, lb)

    # Kappa de consenso (maioria dos revisores vs LLM)
    if n_revisores > 1:
        consenso = {}
        for idx in indices_amostra:
            votos = [d.get(idx) for d in lista_decisoes_obs if idx in d]
            if votos:
                consenso[idx] = decisao_por_maioria(votos)

        lista_cons  = [consenso[i] for i in indices_amostra if i in consenso]
        lista_llm_c = [decisoes_llm[i] for i in indices_amostra if i in consenso]
        kappa_consenso = calcular_kappa(lista_cons, lista_llm_c)
    else:
        kappa_consenso = kappas_obs_llm[0]

    return lista_decisoes_obs, kappas_obs_llm, kappas_inter_obs, kappa_consenso


def imprimir_resultados_revisores(kappas_obs_llm, kappas_inter_obs, n_revisores):
    """Exibe tabela resumida dos kappas dos revisores."""
    subsecao("Resultado da revisão manual — resumo de kappas")

    for i, k in enumerate(kappas_obs_llm, 1):
        log(f"  Revisor {i} vs LLM: {k:.4f} ({interpretar_kappa(k)})")

    if n_revisores > 1:
        log("  --- Kappa inter-observadores ---")
        for (i, j), k in kappas_inter_obs.items():
            log(f"  Revisor {i} vs Revisor {j}: {k:.4f} ({interpretar_kappa(k)})")

        # Kappa de consenso já foi exibido pelo chamador
        log(f"  Threshold de referência: {THRESHOLD_KAPPA} "
            f"(Landis & Koch, 1977 — nível 'substancial')")


# ============================================================
# CALIBRAÇÃO DO PROMPT
# ============================================================

def calibrar_prompt(prompt_atual, criterios_inclusao, criterios_exclusao,
                    modo, discordancias_resumo, versao_atual):
    """
    Permite ao usuário refinar os critérios de elegibilidade após ver
    os casos de discordância. Gera um novo prompt com versão incrementada.

    Retorna (novo_prompt, novos_criterios_inc, novos_criterios_exc, nova_versao)
    """
    subsecao("Calibração do prompt")
    print(wrap("Veja os casos de discordância entre revisores e LLM:"))
    print()

    for i, caso in enumerate(discordancias_resumo[:5], 1):
        print(f"  [{i}] {str(caso['titulo'])[:70]}")
        print(f"       Humano: {caso['humano']} | LLM: {caso['llm']}")
        print()

    editar = perguntar(
        "Deseja editar os critérios antes de rodar mais rodadas?",
        opcoes=["s", "n"]
    )

    # Incrementa versão usando versao_atual (não mais a constante global)
    partes = versao_atual.split(".")
    nova_versao = f"{partes[0]}.{int(partes[-1]) + 1}"

    if editar == "n":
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
    Se caminho_saida não fornecido, cria arquivo com sufixo '_resultado'.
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
                          n_rodadas, stats, kappas_obs_llm,
                          kappas_inter_obs, kappa_consenso,
                          threshold_kappa, passou_threshold,
                          registros, indices_amostra,
                          lista_decisoes_obs, decisoes_llm,
                          kappas_rodadas_llm=None,
                          n_revisores=1):
    """
    Registra todos os metadados metodológicos no log, incluindo:
    - Parâmetros do modelo e protocolo
    - Kappas inter-rodadas LLM
    - Kappas humano-LLM por revisor e inter-observadores
    - Matrizes de confusão
    - Tabela CSV bruta com todas as decisões individuais
    """
    arquivo = LOG_ARQUIVO

    def escrever(linha_txt):
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(arquivo, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] {linha_txt}\n")

    subsecao("Metadados metodológicos (para seção Methods)")
    log(f"Modelo LLM: {MODELO_LLM}")
    log(f"Temperatura: {TEMPERATURA}")
    log(f"Modo de triagem: {modo}")
    log(f"Versão do prompt: {versao_prompt}")
    log(f"Hash do prompt: {hashlib.sha256(prompt_sistema.encode()).hexdigest()[:16]}")
    log(f"Número de rodadas LLM: {n_rodadas}")
    log(f"Número de revisores humanos: {n_revisores}")
    log(f"Kappa médio entre rodadas LLM: {stats['kappa_medio']:.4f}")
    log(f"Threshold de kappa (referência): {threshold_kappa}")
    log(f"Resultado aceito: {'SIM' if passou_threshold else 'NÃO'}")
    log(f"Proporção de validação humana: {PROPORCAO_VALIDACAO*100:.0f}%")
    log(f"Semente aleatória: {SEMENTE_ALEATORIA}")

    # ---- Kappas inter-rodadas LLM ----
    with open(arquivo, "a", encoding="utf-8") as f:
        f.write("\n[KAPPAS_INTER_RODADAS_LLM]\n")
        if kappas_rodadas_llm:
            for par, k in kappas_rodadas_llm.items():
                f.write(f"  {par}: {k:.4f}\n")
        for par, k in stats["kappas"].items():
            f.write(f"  {par}: {k:.4f}\n")
        f.write(f"  Kappa médio: {stats['kappa_medio']:.4f}\n")

    # ---- Kappas humano-LLM por revisor ----
    with open(arquivo, "a", encoding="utf-8") as f:
        f.write("\n[KAPPAS_HUMANO_LLM]\n")
        for i, k in enumerate(kappas_obs_llm, 1):
            f.write(f"  Revisor {i} vs LLM: {k:.4f} ({interpretar_kappa(k)})\n")
        if n_revisores > 1:
            f.write(f"  Kappa consenso vs LLM: {kappa_consenso:.4f} "
                    f"({interpretar_kappa(kappa_consenso)})\n")

    # ---- Kappas inter-observadores ----
    if n_revisores > 1:
        with open(arquivo, "a", encoding="utf-8") as f:
            f.write("\n[KAPPAS_INTER_REVISORES]\n")
            for (i, j), k in kappas_inter_obs.items():
                f.write(f"  Revisor {i} vs Revisor {j}: {k:.4f} "
                        f"({interpretar_kappa(k)})\n")

    # ---- Matrizes de confusão (revisor vs LLM) ----
    with open(arquivo, "a", encoding="utf-8") as f:
        for rev_num, dec_obs in enumerate(lista_decisoes_obs, 1):
            lista_h = [dec_obs[i] for i in indices_amostra if i in dec_obs]
            lista_l = [decisoes_llm[i] for i in indices_amostra if i in dec_obs]
            if lista_h:
                mc = calcular_matriz_confusao(lista_h, lista_l)
                n_total = sum(mc.values())
                prec = mc["TP"] / max(1, mc["TP"] + mc["FP"])
                rec  = mc["TP"] / max(1, mc["TP"] + mc["FN"])
                f1   = 2 * prec * rec / max(1e-9, prec + rec)
                f.write(f"\n[MATRIZ_CONFUSAO] Revisor {rev_num} vs LLM\n")
                f.write(f"             LLM=incluir  LLM=excluir\n")
                f.write(f"  H=incluir  TP={mc['TP']:6d}     FP={mc['FP']:6d}\n")
                f.write(f"  H=excluir  FN={mc['FN']:6d}     TN={mc['TN']:6d}\n")
                f.write(f"  Precisão: {prec:.3f} | Recall: {rec:.3f} | F1: {f1:.3f}\n")

    # ---- Tabela CSV bruta ----
    with open(arquivo, "a", encoding="utf-8") as f:
        f.write("\n[RAW_DECISOES_CSV]\n")
        writer_buf = io.StringIO()
        cabecalho = (
            ["idx", "pmid", "titulo", "decisao_llm"] +
            [f"revisor_{i+1}" for i in range(n_revisores)]
        )
        cw = csv.writer(writer_buf, quoting=csv.QUOTE_MINIMAL)
        cw.writerow(cabecalho)
        for idx in sorted(indices_amostra):
            pmid   = registros[idx].get("pmid", "") if idx < len(registros) else ""
            titulo = registros[idx].get("titulo", "") if idx < len(registros) else ""
            d_llm  = decisoes_llm[idx] if idx < len(decisoes_llm) else ""
            linha_csv = [idx, pmid, titulo, d_llm]
            for dec_obs in lista_decisoes_obs:
                linha_csv.append(dec_obs.get(idx, "pulado"))
            cw.writerow(linha_csv)
        f.write(writer_buf.getvalue())


# ============================================================
# FUNÇÃO PRINCIPAL — ORQUESTRAÇÃO DO FLUXO
# ============================================================

def main():
    # ----------------------------------------------------------
    # LOG DESDE O INÍCIO — primeira ação antes de qualquer saída
    # ----------------------------------------------------------
    ts_inicio = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_ARQUIVO, "a", encoding="utf-8") as f:
        f.write(f"\n{'='*72}\n")
        f.write(f"NOVA SESSÃO INICIADA: {ts_inicio}\n")
        f.write(f"{'='*72}\n")

    titulo_secao("SCREENING TOOL v3 — TRIAGEM ITERATIVA ASSISTIDA POR IA")
    print(wrap("Ferramenta de triagem de literatura para scoping reviews com "
               "calibração iterativa humano-IA."))
    print(wrap(f"Log sendo gravado em: {LOG_ARQUIVO}"))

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
    # LOOP DE CONFIGURAÇÃO (permite reiniciar se necessário)
    # ----------------------------------------------------------
    # Variáveis preenchidas ao longo da configuração
    modo             = None
    fonte_abstract   = None   # 'coluna' ou 'pdf' (só para modo abstract)
    df               = None
    aba              = None
    caminho          = None
    col_titulo       = None
    col_abstract     = None
    pasta_pdf        = None
    col_pmid         = None
    criterios_inclusao  = None
    criterios_exclusao  = None

    reiniciar = True
    while reiniciar:
        reiniciar = False

        # ── PASSO 2: Modo de triagem (primeiro passo de configuração) ──
        subsecao("1. Modo de triagem")
        print()
        print("  Opções disponíveis:")
        print("  [t] Título — usa apenas o título de cada artigo")
        print("  [a] Abstract — usa título + abstract")
        print("  [p] PDF — usa título + texto completo de PDFs")
        print()

        modo_opcao = perguntar("Modo de triagem", opcoes=["t", "a", "p"])
        modo_map = {"t": "titulo", "a": "abstract", "p": "pdf"}
        modo = modo_map[modo_opcao]

        n_rodadas = N_RODADAS_TITULO if modo == "titulo" else N_RODADAS_ABSTRACT
        log(f"Modo selecionado: {modo} | Rodadas iniciais: {n_rodadas}")

        # ── PASSO 3a: Se abstract, escolher fonte ──
        fonte_abstract = "coluna"
        if modo == "abstract":
            print()
            print("  Fonte do abstract:")
            print("    [c] Coluna da planilha")
            print("    [p] Pasta de PDFs (extrai os primeiros "
                  f"{ABSTRACT_PDF_MAX_CHARS} caracteres de cada PDF)")
            resp_fonte = perguntar_com_voltar("Fonte do abstract", opcoes=["c", "p"])
            if resp_fonte == "v":
                reiniciar = True
                continue
            fonte_abstract = "coluna" if resp_fonte == "c" else "pdf"
            log(f"Fonte do abstract: {fonte_abstract}")

        # ── PASSO 3b: Verificar disponibilidade do pypdf se necessário ──
        precisa_pdf = (modo == "pdf") or (modo == "abstract" and fonte_abstract == "pdf")
        if precisa_pdf and not PDF_DISPONIVEL:
            print(wrap("ERRO: pypdf não instalado. Execute: pip install pypdf"))
            sys.exit(1)

        # ── PASSO 4: Carregar dados conforme modo + fonte ──
        subsecao("2. Carregamento dos dados")

        # -- Pasta de PDFs (para modo pdf ou abstract-pdf) --
        pasta_pdf = None
        if precisa_pdf:
            while True:
                resp_pasta = perguntar_com_voltar(
                    "Caminho da pasta com os arquivos PDF"
                )
                if resp_pasta == "v":
                    reiniciar = True
                    break
                if Path(resp_pasta).is_dir():
                    pasta_pdf = resp_pasta
                    log(f"Pasta de PDFs: {pasta_pdf}")
                    print(wrap(f"✓ Pasta encontrada."))
                    break
                print(wrap(f"  Pasta não encontrada: {resp_pasta}. Tente novamente."))
            if reiniciar:
                continue

        # -- Planilha (para titulo, abstract-coluna; opcional para demais) --
        df = None
        aba = None
        caminho = None
        usar_planilha = True

        if modo == "titulo" or (modo == "abstract" and fonte_abstract == "coluna"):
            # Planilha obrigatória
            while True:
                resp_camp = perguntar_com_voltar(
                    "Caminho da planilha Excel (ex: dados.xlsx)"
                )
                if resp_camp == "v":
                    reiniciar = True
                    break
                try:
                    df, aba = carregar_planilha(resp_camp)
                    caminho = resp_camp
                    log(f"Planilha carregada: {caminho} | Aba: {aba} | {len(df)} registros")
                    print(wrap(f"✓ {len(df)} registros carregados da aba '{aba}'"))
                    break
                except FileNotFoundError as e:
                    print(wrap(f"  Erro: {e}"))
                except Exception as e:
                    print(wrap(f"  Erro ao ler planilha: {e}"))
            if reiniciar:
                continue
        else:
            # Para modo pdf ou abstract-pdf, planilha é opcional (para metadados)
            resp_usa = perguntar(
                "Usar planilha para metadados adicionais (PMID, título)?",
                opcoes=["s", "n"]
            )
            if resp_usa == "s":
                while True:
                    resp_camp = perguntar_com_voltar(
                        "Caminho da planilha Excel"
                    )
                    if resp_camp == "v":
                        usar_planilha = False
                        break
                    try:
                        df, aba = carregar_planilha(resp_camp)
                        caminho = resp_camp
                        log(f"Planilha carregada: {caminho} | Aba: {aba} | {len(df)} registros")
                        print(wrap(f"✓ {len(df)} registros carregados da aba '{aba}'"))
                        break
                    except FileNotFoundError as e:
                        print(wrap(f"  Erro: {e}"))
                    except Exception as e:
                        print(wrap(f"  Erro ao ler planilha: {e}"))
            else:
                usar_planilha = False

        # -- Selecionar colunas (quando há planilha) --
        col_titulo   = None
        col_abstract = None
        col_pmid     = None

        if df is not None:
            # Detecta PMID automaticamente
            col_pmid = next(
                (c for c in df.columns if "pmid" in c.lower()), None
            )

            print(wrap("Selecione a coluna que contém os TÍTULOS dos artigos:"))
            while True:
                col_titulo = selecionar_coluna(df, "Número ou nome da coluna de TÍTULO")
                if col_titulo is None:
                    # usuário quis voltar — reinicia configuração
                    reiniciar = True
                    break
                break
            if reiniciar:
                continue

            if modo == "abstract" and fonte_abstract == "coluna":
                print(wrap("Selecione a coluna que contém os ABSTRACTS:"))
                while True:
                    col_abstract = selecionar_coluna(
                        df, "Número ou nome da coluna de ABSTRACT"
                    )
                    if col_abstract is None:
                        reiniciar = True
                        break
                    break
                if reiniciar:
                    continue

        # ── PASSO 5: Critérios de elegibilidade ──
        subsecao("3. Critérios de elegibilidade")
        print(wrap("Você pode colar diretamente do seu protocolo de revisão."))

        criterios_inclusao = perguntar_multilinhas(
            "CRITÉRIOS DE INCLUSÃO (o que deve ser incluído?):"
        )
        criterios_exclusao = perguntar_multilinhas(
            "CRITÉRIOS DE EXCLUSÃO (o que deve ser excluído?):"
        )

        # ── PASSO 6: Tela de confirmação ──
        subsecao("4. Confirmação antes de iniciar")
        print()
        print(f"  Modo de triagem : {modo}")
        if modo == "abstract":
            print(f"  Fonte do abstract: {fonte_abstract}")
        if caminho:
            print(f"  Planilha        : {caminho}")
        if col_titulo:
            print(f"  Col. título     : {col_titulo}")
        if col_abstract:
            print(f"  Col. abstract   : {col_abstract}")
        if pasta_pdf:
            print(f"  Pasta de PDFs   : {pasta_pdf}")
        if df is not None:
            print(f"  Registros       : {len(df)}")
        print(f"  Rodadas LLM     : {n_rodadas}")
        print(f"  Revisores       : {N_REVISORES}")
        print()
        print("  Critérios de inclusão:")
        for ln in criterios_inclusao.splitlines()[:3]:
            print(f"    {ln}")
        print("  Critérios de exclusão:")
        for ln in criterios_exclusao.splitlines()[:3]:
            print(f"    {ln}")
        print()

        confirmar = perguntar(
            "Confirmar e iniciar a triagem?",
            opcoes=["s", "v"]
        )
        if confirmar == "v":
            reiniciar = True
            continue

    # ----------------------------------------------------------
    # PASSO 7: Preparar registros
    # ----------------------------------------------------------
    log("Preparando registros para triagem...")

    if precisa_pdf:
        max_c = ABSTRACT_PDF_MAX_CHARS if (
            modo == "abstract" and fonte_abstract == "pdf"
        ) else 8000
        registros = construir_registros_de_pasta_pdf(
            pasta_pdf, df, col_titulo, col_pmid, max_chars=max_c
        )
    else:
        # Modo título ou abstract-coluna
        registros = []
        for idx, row in df.iterrows():
            titulo = str(row.get(col_titulo, "")).strip()

            if modo == "titulo":
                conteudo = ""
            else:  # abstract de coluna
                conteudo = str(row.get(col_abstract, "")).strip()
                if conteudo in ("", "nan", "NaN"):
                    conteudo = "(abstract não disponível)"

            pmid = str(row.get(col_pmid, idx)) if col_pmid else str(idx)
            registros.append({"titulo": titulo, "conteudo": conteudo, "pmid": pmid})

    log(f"Registros preparados: {len(registros)}")

    # ----------------------------------------------------------
    # PASSO 8: Construir prompt e rodar triagem LLM
    # ----------------------------------------------------------
    versao_atual = VERSAO_PROMPT
    prompt_atual = construir_prompt_sistema(
        criterios_inclusao, criterios_exclusao, modo, versao_atual
    )
    log(f"Hash do prompt inicial: {hashlib.sha256(prompt_atual.encode()).hexdigest()[:12]}")

    subsecao(f"5. Triagem LLM — {n_rodadas} rodadas (modo: {modo})")
    print(wrap(
        f"O LLM irá analisar {len(registros)} registros em {n_rodadas} "
        "rodadas independentes. Isso pode levar alguns minutos."
    ))
    input("\n  Pressione ENTER para iniciar a triagem...")

    matriz_d, matriz_c, matriz_j = rodar_triagem_lote(
        cliente, prompt_atual, registros, n_rodadas, modo
    )

    stats = calcular_estatisticas_rodadas(matriz_d, n_rodadas)
    imprimir_estatisticas(stats, n_rodadas)
    decisoes_atuais = stats["decisoes_finais"]

    # ----------------------------------------------------------
    # PASSO 9: Revisão manual — Amostra 1
    # ----------------------------------------------------------
    subsecao("6. Revisão manual — Amostra 1 (10%)")

    indices_amostra_1 = selecionar_amostra_estratificada(
        decisoes_atuais, PROPORCAO_VALIDACAO, SEMENTE_ALEATORIA
    )
    log(f"Amostra 1 selecionada: {len(indices_amostra_1)} artigos")

    lista_dec_1, kappas_llm_1, kappas_inter_1, kappa_consenso_1 = \
        revisao_multiplos_revisores(
            indices_amostra_1, registros, decisoes_atuais, modo, N_REVISORES
        )

    imprimir_resultados_revisores(kappas_llm_1, kappas_inter_1, N_REVISORES)

    # Kappa primário para decisão de calibração
    kappa_display_1 = kappa_consenso_1 if N_REVISORES > 1 else kappas_llm_1[0]
    decisoes_humanas_1 = lista_dec_1[0]  # Revisor 1 (para discordâncias)

    # ----------------------------------------------------------
    # PASSO 10: Usuário decide se aceita o kappa ou calibra
    # ----------------------------------------------------------
    subsecao("7. Avaliação do kappa e decisão de calibração")
    print()
    print(wrap(
        f"Kappa atual: {kappa_display_1:.4f} "
        f"({interpretar_kappa(kappa_display_1)})"
    ))
    print(wrap(
        f"Threshold de referência: {THRESHOLD_KAPPA} "
        f"(nível 'substancial', Landis & Koch, 1977)"
    ))
    print()

    aceitar_1 = perguntar(
        "Deseja aceitar este resultado e prosseguir sem calibração?",
        opcoes=["s", "n"]
    )
    passou_threshold_1 = (aceitar_1 == "s")
    log(f"Kappa amostra 1: {kappa_display_1:.4f} | Aceito pelo usuário: {passou_threshold_1}")

    # ----------------------------------------------------------
    # PASSO 11: Calibração iterativa (se usuário solicitou)
    # ----------------------------------------------------------
    kappa_final        = kappa_display_1
    kappas_llm_final   = kappas_llm_1
    kappas_inter_final = kappas_inter_1
    indices_amostra_final = indices_amostra_1
    lista_dec_final    = lista_dec_1
    rodadas_total      = n_rodadas
    passou_threshold_final = passou_threshold_1

    if not passou_threshold_1:
        subsecao("8. Calibração do prompt")
        log(f"Usuário solicitou calibração. Kappa: {kappa_display_1:.4f}")

        discordancias = [
            {
                "titulo": registros[i]["titulo"],
                "humano": decisoes_humanas_1.get(i, "não revisado"),
                "llm":    decisoes_atuais[i]
            }
            for i in indices_amostra_1
            if i in decisoes_humanas_1 and decisoes_humanas_1[i] != decisoes_atuais[i]
        ]

        prompt_atual, criterios_inclusao, criterios_exclusao, versao_atual = \
            calibrar_prompt(
                prompt_atual, criterios_inclusao, criterios_exclusao,
                modo, discordancias, versao_atual
            )

        subsecao(f"9. Rodadas de calibração ({N_RODADAS_CALIBRACAO} rodadas)")
        input(f"\n  Pressione ENTER para rodar mais {N_RODADAS_CALIBRACAO} rodadas...")

        matriz_d2, matriz_c2, matriz_j2 = rodar_triagem_lote(
            cliente, prompt_atual, registros, N_RODADAS_CALIBRACAO, modo
        )

        # Combina todas as rodadas
        n_total = n_rodadas + N_RODADAS_CALIBRACAO
        matriz_combinada = [
            matriz_d[i] + matriz_d2[i] for i in range(len(registros))
        ]
        stats_2 = calcular_estatisticas_rodadas(matriz_combinada, n_total)
        imprimir_estatisticas(stats_2, n_total)

        decisoes_atuais = stats_2["decisoes_finais"]
        rodadas_total   = n_total
        stats           = stats_2

        # Amostra 2 — diferente da primeira
        subsecao("10. Revisão manual — Amostra 2 (10%, diferente da 1ª)")

        indices_amostra_2 = selecionar_amostra_estratificada(
            decisoes_atuais,
            PROPORCAO_VALIDACAO,
            SEMENTE_ALEATORIA + 1,
            excluir_indices=set(indices_amostra_1)
        )
        log(f"Amostra 2 selecionada: {len(indices_amostra_2)} artigos")

        lista_dec_2, kappas_llm_2, kappas_inter_2, kappa_consenso_2 = \
            revisao_multiplos_revisores(
                indices_amostra_2, registros, decisoes_atuais, modo, N_REVISORES
            )

        imprimir_resultados_revisores(kappas_llm_2, kappas_inter_2, N_REVISORES)

        kappa_display_2 = kappa_consenso_2 if N_REVISORES > 1 else kappas_llm_2[0]

        log(f"Kappa amostra 1: {kappa_display_1:.4f} | "
            f"Kappa amostra 2: {kappa_display_2:.4f}")
        if kappa_display_2 > kappa_display_1:
            log(f"✓ Melhora de {kappa_display_2 - kappa_display_1:.4f} após calibração.")
        else:
            log("⚠ Kappa não melhorou após calibração.")

        # Usuário decide se aceita o novo kappa
        subsecao("11. Avaliação do kappa pós-calibração")
        print()
        print(wrap(
            f"Kappa pós-calibração: {kappa_display_2:.4f} "
            f"({interpretar_kappa(kappa_display_2)})"
        ))
        print(wrap(
            f"Kappa anterior: {kappa_display_1:.4f} | "
            f"Threshold de referência: {THRESHOLD_KAPPA}"
        ))
        print()

        aceitar_2 = perguntar(
            "Aceitar resultado final e gravar?", opcoes=["s", "n"]
        )
        passou_threshold_final = (aceitar_2 == "s")
        log(f"Resultado pós-calibração aceito: {passou_threshold_final}")

        if not passou_threshold_final:
            continuar = perguntar(
                "Gravar resultado mesmo assim?", opcoes=["s", "n"]
            )
            if continuar == "n":
                log("Usuário optou por não gravar. Encerrando.")
                sys.exit(0)
            passou_threshold_final = True  # gravará, mas marcado como não aceito

        kappa_final        = kappa_display_2
        kappas_llm_final   = kappas_llm_2
        kappas_inter_final = kappas_inter_2
        indices_amostra_final = indices_amostra_2
        lista_dec_final    = lista_dec_2
    else:
        log(f"✓ Usuário aceitou kappa {kappa_display_1:.4f} sem calibração.")

    # ----------------------------------------------------------
    # PASSO 12: Gravar resultado na planilha
    # ----------------------------------------------------------
    subsecao("12. Gravação dos resultados")

    nome_coluna = f"LLM_{modo}_v{versao_atual}"
    print(wrap(f"A coluna '{nome_coluna}' será adicionada à planilha original."))

    # Definir arquivo de saída
    if caminho:
        caminho_saida_resp = perguntar_opcional(
            f"Caminho do arquivo de saída (ENTER para padrão)"
        )
        caminho_saida = caminho_saida_resp if caminho_saida_resp else None

        # Alinha as decisões com o DataFrame
        decisoes_para_gravar = decisoes_atuais[:len(df)]
        while len(decisoes_para_gravar) < len(df):
            decisoes_para_gravar.append("sem_dado")

        arquivo_final = gravar_resultado_planilha(
            caminho, df, aba, decisoes_para_gravar,
            nome_coluna, caminho_saida
        )
    else:
        # Sem planilha: salva CSV
        nome_csv = f"resultado_triagem_{modo}_{versao_atual}.csv"
        caminho_saida_resp = perguntar_opcional(
            f"Caminho do arquivo CSV de saída (ENTER para '{nome_csv}')"
        )
        arquivo_final = caminho_saida_resp if caminho_saida_resp else nome_csv
        with open(arquivo_final, "w", encoding="utf-8", newline="") as f:
            cw = csv.writer(f)
            cw.writerow(["pmid", "titulo", nome_coluna])
            for reg, dec in zip(registros, decisoes_atuais):
                cw.writerow([reg["pmid"], reg["titulo"], dec])
        log(f"Resultado gravado em: {arquivo_final}")

    # ----------------------------------------------------------
    # PASSO 13: Registrar metadados completos no log
    # ----------------------------------------------------------
    gravar_log_metadados(
        prompt_atual, versao_atual, modo,
        rodadas_total, stats,
        kappas_obs_llm   = kappas_llm_final,
        kappas_inter_obs = kappas_inter_final,
        kappa_consenso   = kappa_final,
        threshold_kappa  = THRESHOLD_KAPPA,
        passou_threshold = passou_threshold_final,
        registros        = registros,
        indices_amostra  = indices_amostra_final,
        lista_decisoes_obs = lista_dec_final,
        decisoes_llm     = decisoes_atuais,
        kappas_rodadas_llm = stats["kappas"],
        n_revisores      = N_REVISORES
    )

    # ----------------------------------------------------------
    # RESUMO FINAL
    # ----------------------------------------------------------
    titulo_secao("TRIAGEM CONCLUÍDA")

    n_inc = decisoes_atuais.count("incluir")
    n_exc = decisoes_atuais.count("excluir")
    n_rev = decisoes_atuais.count("revisar")

    print(wrap(
        f"Resultado final: {n_inc} incluídos | {n_exc} excluídos | "
        f"{n_rev} para revisão"
    ))
    print(wrap(
        f"Kappa humano-LLM final: {kappa_final:.4f} "
        f"({interpretar_kappa(kappa_final)})"
    ))
    print(wrap(f"Arquivo de resultado: {arquivo_final}"))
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

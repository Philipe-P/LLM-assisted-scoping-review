"""
================================================================================
SCREENING TOOL — TRIAGEM ITERATIVA ASSISTIDA POR IA PARA SCOPING REVIEWS
================================================================================

Autor: Philipe Paschoal Luz Pereira | FMVZ-USP
Manuscrito: "Therapeutic immunobiologicals in veterinary medicine: a scoping
             review. Part I - Antibodies."

================================================================================
HISTÓRICO DE VERSÕES
================================================================================

  V1 (base):
    - Triagem por título com LLM (Claude)
    - N rodadas independentes + kappa inter-rodadas
    - Revisão manual de 10% da amostra
    - Calibração automática do prompt se kappa < 0.80
    - Gravação de resultado em coluna Excel

  V2:
    - Modos de triagem: título, abstract (coluna Excel), PDF completo
    - Múltiplas rodadas configuráveis por modo
    - Prompt versionado com hash SHA-256
    - Log com timestamp em arquivo .txt

  V3:
    - Modo de triagem selecionado PRIMEIRO (antes de carregar dados)
    - Abstract aceita pasta de PDFs além de coluna da planilha
    - Navegação com opção de voltar em todas as etapas de configuração
    - Tela de confirmação antes de iniciar a triagem
    - Barra de progresso ASCII visual durante rodadas LLM
    - Revisão manual com múltiplos revisores independentes (configurável)
    - Kappa inter-observadores + kappa de consenso entre revisores
    - Usuário decide se aceita kappa (sem gate automático)
    - Log iniciado desde o primeiro segundo da sessão
    - Log registra todas as interações do usuário
    - Log contém kappas detalhados, matrizes de confusão e CSV bruto

  V4 (atual):
    - Threshold de maioria configurável pelo usuário (padrão 50%, aceita 60/70/80%)
    - Coluna de frequência de inclusão (_freq) gerada para CADA versão do prompt
      (ex: LLM_titulo_v1.0, LLM_titulo_v1.0_freq, LLM_titulo_v1.1, LLM_titulo_v1.1_freq)
    - DataFrame de resultado construído progressivamente; gravado uma única vez no final
    - Geração automática de PPT com fluxograma editável do protocolo executado
      (salvo na mesma pasta da planilha/programa)
    - Revisores explicitamente numerados (Revisor 1, 2, ...) em todas as saídas

================================================================================
COMO FUNCIONA — EXPLICAÇÃO COMPLETA
================================================================================

  O QUE É ESTE PROGRAMA
  ─────────────────────
  Este programa implementa um protocolo semi-automatizado de triagem de
  literatura científica para revisões de escopo (scoping reviews) ou revisões
  sistemáticas. Ele usa um modelo de linguagem grande (LLM — Claude, da
  Anthropic) para fazer a triagem dos artigos de acordo com critérios de
  elegibilidade definidos pelo pesquisador, e valida os resultados por meio de
  revisão humana com cálculo de concordância estatística (kappa de Cohen).

  O programa resolve o principal gargalo das revisões: a triagem de centenas ou
  milhares de artigos é monótona, demorada e sujeita a erros quando feita
  manualmente. Com este programa, o LLM faz o trabalho pesado e o pesquisador
  foca na validação e calibração da triagem.

  PRÉ-REQUISITOS
  ──────────────
  Python 3.9+, bibliotecas:
      pip install anthropic pandas openpyxl pypdf python-pptx

  Chave de API da Anthropic configurada como variável de ambiente:
      export ANTHROPIC_API_KEY="sua-chave-aqui"   (Linux/Mac)
      set ANTHROPIC_API_KEY=sua-chave-aqui         (Windows CMD)

  MODOS DE TRIAGEM
  ────────────────
  [t] TÍTULO: O LLM avalia apenas o título de cada artigo. Rápido, mas menor
      precisão. Indicado para triagem inicial de bases grandes.
      Fonte de dados: coluna de título em planilha Excel.

  [a] ABSTRACT: O LLM avalia título + abstract. Muito mais preciso que só título.
      Fonte de dados: coluna de abstract em planilha Excel, OU pasta de PDFs
      (o programa extrai os primeiros 3000 caracteres de cada PDF).

  [p] PDF COMPLETO: O LLM avalia título + texto completo. Mais preciso ainda,
      mas mais lento e caro em tokens de API.
      Fonte de dados: pasta de PDFs (o programa extrai até 8000 caracteres).

  O PROTOCOLO PASSO A PASSO
  ─────────────────────────
  1. CONFIGURAÇÃO
     O usuário escolhe o modo de triagem, carrega os dados (planilha e/ou
     pasta de PDFs), seleciona as colunas relevantes e digita os critérios
     de elegibilidade (inclusão e exclusão). Também escolhe o threshold de
     maioria (padrão: 50%, mas pode ser 60%, 70% ou 80% das rodadas).
     Ao final, uma tela de confirmação exibe um resumo de tudo antes de
     iniciar para permitir correções.

  2. TRIAGEM LLM — N RODADAS INDEPENDENTES
     O LLM analisa cada artigo N vezes independentemente (sem memória entre
     chamadas). Para modo título: 2 rodadas por padrão. Para abstract/PDF: 5.
     Cada rodada produz uma decisão ("incluir" ou "excluir"), um nível de
     confiança ("alta", "media", "baixa") e uma justificativa curta.
     A temperatura do modelo é 0 (máxima reprodutibilidade), mas variações
     ainda ocorrem naturalmente — é justamente isso que as múltiplas rodadas
     medem.

  3. CONSENSO ENTRE RODADAS
     Após as N rodadas, o programa calcula:
     a) KAPPA INTER-RODADAS: kappa de Cohen entre cada par de rodadas
        (R1xR2, R1xR3, R2xR3, etc.). Kappa alto (>0.80) indica que o modelo
        está sendo consistente — suas decisões não dependem de variações
        aleatórias no texto gerado.
     b) DISTRIBUIÇÃO DE FREQUÊNCIA: para cada artigo, calcula a proporção de
        rodadas que disseram "incluir" (ex: 0.6 = 60% das rodadas incluíram).
        Artigos com frequência entre 30–70% são "borderline" — o modelo
        oscilou neles.
     c) DECISÃO FINAL POR MAIORIA: cada artigo recebe a decisão final com
        base no threshold configurado:
        - threshold=50%: se >50% das rodadas dizem "incluir" → INCLUIR
        - threshold=70%: se ≥70% das rodadas dizem "incluir" → INCLUIR
        - Em caso de empate ou zona cinza: REVISAR (vai para revisão humana)
        Artigos marcados como REVISAR são obrigatoriamente revisados no
        próximo passo.
     d) COLUNAS NA PLANILHA: para cada versão do prompt (v1.0, v1.1...),
        são geradas duas colunas:
        - LLM_{modo}_v1.0: a decisão final (incluir/excluir/revisar)
        - LLM_{modo}_v1.0_freq: a frequência de inclusão (0.0 a 1.0)
        A coluna _freq permite ao pesquisador filtrar artigos com alta
        certeza (freq=1.0) vs. artigos borderline (freq≈0.5).

  4. REVISÃO MANUAL INTERATIVA (10% ESTRATIFICADA)
     Uma amostra estratificada de 10% dos artigos é selecionada para revisão
     humana. "Estratificada" significa que a amostra inclui artigos de AMBAS
     as decisões (incluídos E excluídos pelo LLM), em proporção ao total de
     cada grupo. Isso é importante para detectar falsos negativos (artigos
     relevantes que o LLM excluiu incorretamente).
     Se N_REVISORES > 1, cada revisor avalia a mesma amostra de forma
     independente, sem consultar os outros. Cada revisor é identificado por
     número (Revisor 1, Revisor 2, etc.).
     Para cada artigo apresentado, o revisor digita:
       y = incluir  |  n = excluir  |  s = pular (sem decisão)

  5. CÁLCULO DE CONCORDÂNCIA (KAPPA HUMANO-LLM)
     Após a revisão manual, o programa calcula:
     - Kappa de cada Revisor_i vs. LLM
     - Kappa entre cada par de revisores (inter-observadores)
     - Kappa de consenso (maioria dos revisores) vs. LLM
     O kappa de Cohen mede concordância além do acaso. Escala (Landis & Koch):
       < 0.20 → leve | 0.21-0.40 → razoável | 0.41-0.60 → moderada
       0.61-0.80 → substancial | 0.81-1.00 → quase perfeita
     Um kappa ≥ 0.80 é considerado o mínimo para validação de triagem
     assistida por IA na literatura de metodologia de revisões.

  6. DECISÃO SOBRE CALIBRAÇÃO (USUÁRIO)
     O programa exibe o kappa obtido e o threshold de referência (0.80).
     O USUÁRIO decide se aceita o resultado ou prefere calibrar o prompt.
     Não há gate automático — é uma decisão metodológica do pesquisador.
     Se kappa estiver acima de 0.80: aceitar é a escolha natural.
     Se kappa estiver abaixo de 0.80: calibrar o prompt pode melhorar.
     Se o contexto da revisão permitir kappa menor: aceitar é válido desde
     que justificado na seção Methods.

  7. CALIBRAÇÃO DO PROMPT (SE SOLICITADA)
     O programa mostra os casos de discordância (artigos em que humano e
     LLM divergiram) e permite ao usuário editar os critérios de inclusão
     e/ou exclusão. Em seguida, roda N_RODADAS_CALIBRACAO novas rodadas com
     o prompt atualizado (versão v1.1). As novas rodadas são COMBINADAS com
     as anteriores para a decisão final consolidada. Uma segunda amostra de
     10% (diferente da primeira) é revisada manualmente para validar se o
     kappa melhorou.

  8. GRAVAÇÃO DOS RESULTADOS
     - Planilha Excel: colunas de decisão + frequência para cada versão
     - CSV (se sem planilha): arquivo com pmid, título e decisões
     - Log completo: todas as configurações, kappas, matrizes de confusão e
       tabela CSV bruta com cada decisão individual
     - PPT com fluxograma: diagrama de processo editável para publicação

  COMO CITAR NA SEÇÃO METHODS (template)
  ───────────────────────────────────────
  "A triagem foi realizada com auxílio do modelo de linguagem grande Claude
  [versão] (Anthropic), operado via Screening Tool v4 (Luz Pereira, 2025).
  O modelo analisou cada registro em [N] rodadas independentes no modo
  [título/abstract/texto completo], com temperatura 0, e a decisão final foi
  determinada por [threshold]% de concordância entre rodadas (κ inter-rodadas
  = [valor]). Uma amostra estratificada de 10% dos registros foi revisada
  manualmente por [N] revisor(es) para validação da concordância humano-IA
  (κ = [valor]). [Se calibrado:] O prompt foi calibrado após detecção de
  discordâncias significativas, e uma segunda amostra de validação confirmou
  melhora na concordância (κ pós-calibração = [valor]). Todos os parâmetros
  metodológicos, incluindo o hash SHA-256 do prompt, estão registrados no
  arquivo de log gerado pelo programa."

================================================================================
DEPENDÊNCIAS
================================================================================
    pip install anthropic pandas openpyxl pypdf python-pptx

USO:
    python LLM_Assist_V_4.py

VARIÁVEL DE AMBIENTE:
    ANTHROPIC_API_KEY — chave de API da Anthropic (obrigatória)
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

# pypdf — necessário para modos que usam PDF
try:
    from pypdf import PdfReader
    PDF_DISPONIVEL = True
except ImportError:
    PDF_DISPONIVEL = False

# python-pptx — necessário para geração do fluxograma PPT
try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.enum.shapes import MSO_CONNECTOR_TYPE
    PPT_DISPONIVEL = True
except ImportError:
    PPT_DISPONIVEL = False

from anthropic import Anthropic


# ============================================================
# CONSTANTES GLOBAIS
# ============================================================

MODELO_LLM              = "claude-sonnet-4-6"
TEMPERATURA             = 0           # Máxima reprodutibilidade
MAX_TOKENS              = 400
PAUSA_ENTRE_CHAMADAS    = 0.8         # Segundos entre chamadas à API
THRESHOLD_KAPPA         = 0.80        # Referência de kappa aceitável (substancial)
PROPORCAO_VALIDACAO     = 0.10        # Proporção para validação humana
SEMENTE_ALEATORIA       = 42

N_RODADAS_TITULO        = 2           # Rodadas para triagem de títulos
N_RODADAS_ABSTRACT      = 5           # Rodadas para triagem de abstracts/PDFs
N_RODADAS_CALIBRACAO    = 5           # Rodadas extras após calibração

N_REVISORES             = 1           # Revisores humanos (configurável)
ABSTRACT_PDF_MAX_CHARS  = 3000        # Chars extraídos para modo abstract-PDF
THRESHOLD_MAIORIA       = 0.5         # Padrão — sobrescrito durante setup

VERSAO_PROMPT           = "1.0"
LOG_ARQUIVO             = "screening_log.txt"
LARGURA_TERMINAL        = 72


# ============================================================
# UTILITÁRIOS DE INTERFACE (terminal)
# ============================================================

def linha(char="─", n=LARGURA_TERMINAL):
    print(char * n)

def titulo_secao(texto):
    print()
    linha("═")
    print(f"  {texto}")
    linha("═")

def subsecao(texto):
    print()
    linha("─")
    print(f"  {texto}")
    linha("─")

def wrap(texto, indent=2):
    prefixo = " " * indent
    return textwrap.fill(str(texto), width=LARGURA_TERMINAL,
                         initial_indent=prefixo, subsequent_indent=prefixo)

def log(mensagem, arquivo=LOG_ARQUIVO):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    linha_log = f"[{ts}] {mensagem}"
    print(linha_log)
    with open(arquivo, "a", encoding="utf-8") as f:
        f.write(linha_log + "\n")

def log_interacao(pergunta, resposta, arquivo=LOG_ARQUIVO):
    """Registra interação usuário→programa no arquivo (não no terminal)."""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(arquivo, "a", encoding="utf-8") as f:
        f.write(f"[{ts}] [INTERAÇÃO] Pergunta: {pergunta}\n")
        f.write(f"[{ts}] [INTERAÇÃO] Resposta: {resposta}\n")

def perguntar(prompt, opcoes=None, registrar=True):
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
    resp = input(f"\n  {prompt}: ").strip()
    if registrar:
        log_interacao(prompt, resp if resp else "(vazio)")
    return resp

def perguntar_com_voltar(prompt, opcoes=None):
    opcoes_com_voltar = list(opcoes) + ["v"] if opcoes else None
    sufixo_voltar = " | v=voltar"
    while True:
        if opcoes_com_voltar:
            exibir = opcoes_com_voltar[:-1]
            resp = input(
                f"\n  {prompt} [{'/'.join(exibir)}{sufixo_voltar}]: "
            ).strip().lower()
            if resp in opcoes_com_voltar:
                if resp != "v":
                    log_interacao(prompt, resp)
                return resp
            print(f"  → Responda com: {', '.join(exibir)} ou 'v' para voltar")
        else:
            resp = input(f"\n  {prompt} (ou 'v' para voltar): ").strip()
            if resp.lower() == "v":
                return "v"
            if resp:
                log_interacao(prompt, resp)
                return resp
            print("  → Não pode ser vazio (ou 'v' para voltar).")

def perguntar_multilinhas(prompt, registrar=True):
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
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(LOG_ARQUIVO, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] [INTERAÇÃO] {prompt}\n")
            f.write(f"[{ts}] [CRITÉRIO] {texto}\n")
    return texto

def pedir_threshold():
    """
    Pergunta ao usuário o threshold de maioria para decisão final.
    Retorna float entre 0.5 e 1.0.
    """
    print()
    print("  Threshold de maioria para decisão final:")
    print("    [1] 50% — maioria simples (padrão; mais sensível)")
    print("    [2] 60% — 60% das rodadas devem dizer 'incluir'")
    print("    [3] 70% — 70% das rodadas devem dizer 'incluir'")
    print("    [4] 80% — 80% das rodadas devem dizer 'incluir'")
    print("    [5] Valor personalizado (entre 0.50 e 1.00)")
    opcao = perguntar("Threshold", opcoes=["1", "2", "3", "4", "5"])
    mapa  = {"1": 0.5, "2": 0.6, "3": 0.7, "4": 0.8}
    if opcao in mapa:
        return mapa[opcao]
    # Opção 5 — valor personalizado
    while True:
        try:
            val = float(input("\n  Digite o valor (ex: 0.65): ").strip())
            if 0.5 <= val <= 1.0:
                log_interacao("Threshold personalizado", str(val))
                return round(val, 2)
            print("  → Valor deve estar entre 0.50 e 1.00.")
        except ValueError:
            print("  → Digite um número (ex: 0.65).")


# ============================================================
# CÁLCULO ESTATÍSTICO
# ============================================================

def calcular_kappa(lista_a, lista_b):
    """
    Calcula Cohen's kappa entre duas listas de decisões binárias.
    Interpretação (Landis & Koch, 1977):
      <0.20 leve | 0.21-0.40 razoável | 0.41-0.60 moderada
      0.61-0.80 substancial | 0.81-1.00 quase perfeita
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
    if k != k:    return "indeterminado (NaN)"
    if k < 0:     return "sem concordância"
    if k < 0.20:  return "leve"
    if k < 0.40:  return "razoável"
    if k < 0.60:  return "moderada"
    if k < 0.80:  return "substancial"
    return "quase perfeita"

def distribuicao_frequencia(matriz_decisoes):
    """Proporção de 'incluir' por artigo entre todas as rodadas."""
    resultado = {}
    for idx, decisoes in enumerate(matriz_decisoes):
        validas = [d for d in decisoes if d in ("incluir", "excluir")]
        if validas:
            resultado[idx] = round(decisoes.count("incluir") / len(validas), 3)
        else:
            resultado[idx] = None
    return resultado

def decisao_por_maioria(decisoes, threshold=0.5):
    """
    Decisão final com threshold configurável.
    threshold=0.5 → maioria simples (≥50% = incluir)
    threshold=0.7 → 70% das rodadas devem dizer 'incluir'
    Se nenhum threshold for atingido (zona cinza) → 'revisar'
    """
    validas = [d for d in decisoes if d in ("incluir", "excluir")]
    if not validas:
        return "erro"
    prop_inc = validas.count("incluir") / len(validas)
    if prop_inc >= threshold:
        return "incluir"
    if prop_inc <= (1.0 - threshold):
        return "excluir"
    return "revisar"

def calcular_matriz_confusao(lista_humano, lista_llm):
    """TP/FP/FN/TN com 'incluir' como classe positiva."""
    tp = sum(1 for h, l in zip(lista_humano, lista_llm) if h=="incluir" and l=="incluir")
    fp = sum(1 for h, l in zip(lista_humano, lista_llm) if h=="excluir" and l=="incluir")
    fn = sum(1 for h, l in zip(lista_humano, lista_llm) if h=="incluir" and l=="excluir")
    tn = sum(1 for h, l in zip(lista_humano, lista_llm) if h=="excluir" and l=="excluir")
    return {"TP": tp, "FP": fp, "FN": fn, "TN": tn}


# ============================================================
# CARREGAMENTO E PREPARAÇÃO DE DADOS
# ============================================================

def carregar_planilha(caminho):
    """
    Lê planilha Excel. Detecta aba 'deduplicate' automaticamente.
    Retorna (DataFrame, nome_aba).
    """
    wb_path = Path(caminho)
    if not wb_path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    xls = pd.ExcelFile(caminho)
    if "deduplicate" in xls.sheet_names:
        aba   = "deduplicate"
        df_raw = pd.read_excel(caminho, sheet_name=aba, header=0)
        real_cols = df_raw.iloc[0].tolist()
        df_raw.columns = [
            str(c).strip() if str(c) != "nan" else f"_col{i}"
            for i, c in enumerate(real_cols)
        ]
        df = df_raw.iloc[1:].reset_index(drop=True)
    else:
        aba = xls.sheet_names[0]
        df  = pd.read_excel(caminho, sheet_name=aba)
    return df, aba

def listar_colunas(df):
    print()
    for i, col in enumerate(df.columns):
        amostra = df[col].dropna().iloc[0] if df[col].dropna().shape[0] > 0 else ""
        amostra_str = str(amostra)[:60].replace("\n", " ")
        print(f"  [{i:2d}] {col:<35} ex: {amostra_str}")

def selecionar_coluna(df, prompt):
    """Retorna nome da coluna selecionada, ou None se usuário digitar 'v'."""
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
    if not PDF_DISPONIVEL:
        return ""
    try:
        reader = PdfReader(str(caminho_pdf))
        texto  = "\n".join(page.extract_text() or "" for page in reader.pages)
        return texto[:max_chars]
    except Exception:
        return ""

def construir_registros_de_pasta_pdf(pasta_pdf, df, col_titulo, col_pmid,
                                      max_chars=ABSTRACT_PDF_MAX_CHARS):
    """Constrói registros a partir de pasta de PDFs (com ou sem planilha)."""
    pasta = Path(pasta_pdf)
    pdfs_disponiveis = {p.stem.lower(): p for p in pasta.glob("*.pdf")}
    pdfs_disponiveis.update({p.stem.lower(): p for p in pasta.glob("*.PDF")})

    registros    = []
    n_encontrados = 0

    if df is not None:
        for idx, row in df.iterrows():
            titulo = str(row.get(col_titulo, "")).strip()
            pmid   = str(row.get(col_pmid, "")).strip() if col_pmid else ""
            pdf_path = None
            if pmid and pmid.lower() in pdfs_disponiveis:
                pdf_path = pdfs_disponiveis[pmid.lower()]
            else:
                titulo_norm = "".join(
                    c for c in titulo.lower() if c.isalnum() or c == " "
                )[:40].strip()
                for stem, path in pdfs_disponiveis.items():
                    stem_norm = "".join(c for c in stem if c.isalnum() or c == " ")
                    if titulo_norm and stem_norm.startswith(titulo_norm[:20]):
                        pdf_path = path
                        break
            if pdf_path:
                conteudo = extrair_texto_pdf(pdf_path, max_chars=max_chars)
                n_encontrados += 1
            else:
                conteudo = "(PDF não encontrado — usando apenas título)"
            registros.append({"titulo": titulo, "conteudo": conteudo,
                               "pmid": pmid or str(idx)})
    else:
        for stem, pdf_path in sorted(pdfs_disponiveis.items()):
            conteudo = extrair_texto_pdf(pdf_path, max_chars=max_chars)
            registros.append({"titulo": stem, "conteudo": conteudo, "pmid": stem})
            n_encontrados += 1

    log(f"PDFs associados/carregados: {n_encontrados}/{len(registros)} registros")
    return registros

def adicionar_colunas_resultado(df_resultado, stats, n_registros, nome_versao):
    """
    Adiciona ao DataFrame duas colunas para uma versão do prompt:
      - nome_versao       → decisão final (incluir/excluir/revisar/erro)
      - nome_versao_freq  → frequência de inclusão (0.0 a 1.0)
    """
    n = len(df_resultado)
    decisoes   = stats["decisoes_finais"][:n]
    frequencias = [stats["distribuicao"].get(i) for i in range(n)]

    while len(decisoes) < n:
        decisoes.append("sem_dado")
    while len(frequencias) < n:
        frequencias.append(None)

    df_resultado[nome_versao]            = decisoes
    df_resultado[f"{nome_versao}_freq"]  = frequencias
    return df_resultado


# ============================================================
# COMUNICAÇÃO COM A API
# ============================================================

def construir_prompt_sistema(criterios_inclusao, criterios_exclusao,
                              modo, versao=VERSAO_PROMPT):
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
        return {"decisao": "erro", "confianca": "N/A",
                "justificativa": f"Erro: {str(e)[:80]}"}


# ============================================================
# TRIAGEM EM LOTE (múltiplas rodadas)
# ============================================================

def barra_progresso(atual, total, rodada, n_rodadas, largura=20):
    """Barra de progresso ASCII in-place."""
    proporcao  = atual / max(total, 1)
    preenchido = int(largura * proporcao)
    barra = "█" * preenchido + "░" * (largura - preenchido)
    pct   = int(proporcao * 100)
    texto = (f"  Rodada {rodada}/{n_rodadas}: [{barra}] {pct}% "
             f"({atual}/{total} artigos)")
    if sys.stdout.isatty():
        print(f"\r{texto}", end="", flush=True)
    else:
        if atual % 10 == 0 or atual == total:
            print(texto)

def rodar_triagem_lote(cliente, prompt_sistema, registros, n_rodadas, modo):
    """Executa N rodadas independentes. Retorna (matriz_d, matriz_c, matriz_j)."""
    n       = len(registros)
    matriz_d = [[None] * n_rodadas for _ in range(n)]
    matriz_c = [[None] * n_rodadas for _ in range(n)]
    matriz_j = [[None] * n_rodadas for _ in range(n)]

    for rodada in range(n_rodadas):
        log(f"Rodada {rodada+1}/{n_rodadas} iniciada ({n} registros)")
        for i, reg in enumerate(registros):
            res = chamar_llm(cliente, prompt_sistema, reg["titulo"], reg["conteudo"])
            matriz_d[i][rodada] = res.get("decisao", "erro")
            matriz_c[i][rodada] = res.get("confianca", "N/A")
            matriz_j[i][rodada] = res.get("justificativa", "")
            barra_progresso(i + 1, n, rodada + 1, n_rodadas)
            time.sleep(PAUSA_ENTRE_CHAMADAS)
        if sys.stdout.isatty():
            print()
        log(f"Rodada {rodada+1} concluída.")
    return matriz_d, matriz_c, matriz_j

def calcular_estatisticas_rodadas(matriz_decisoes, n_rodadas, threshold=0.5):
    """
    Calcula kappas par a par, distribuição de frequência e decisão por maioria.
    O parâmetro threshold é passado para decisao_por_maioria().
    """
    n_registros = len(matriz_decisoes)
    kappas = {}
    for i in range(n_rodadas):
        for j in range(i + 1, n_rodadas):
            col_i = [matriz_decisoes[r][i] for r in range(n_registros)]
            col_j = [matriz_decisoes[r][j] for r in range(n_registros)]
            kappas[f"R{i+1}xR{j+1}"] = calcular_kappa(col_i, col_j)

    kappa_medio = round(
        sum(v for v in kappas.values() if v == v) /
        max(1, sum(1 for v in kappas.values() if v == v)), 4
    )
    dist = distribuicao_frequencia(matriz_decisoes)
    decisoes_finais = [
        decisao_por_maioria(matriz_decisoes[r], threshold)
        for r in range(n_registros)
    ]
    return {"kappas": kappas, "kappa_medio": kappa_medio,
            "distribuicao": dist, "decisoes_finais": decisoes_finais}

def imprimir_estatisticas(stats, n_rodadas, threshold=0.5):
    subsecao("Estatísticas das rodadas do LLM")
    log(f"Threshold de maioria: {threshold*100:.0f}%")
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
    log(f"Decisões finais (threshold {threshold*100:.0f}%, {n_rodadas} rodadas):")
    log(f"  Incluir:  {n_inc} ({n_inc/total*100:.1f}%)")
    log(f"  Excluir:  {n_exc} ({n_exc/total*100:.1f}%)")
    log(f"  Revisar:  {n_rev} (zona cinza / empate — revisão humana)")
    log(f"  Erro:     {n_err}")
    borderline = [idx for idx, prop in stats["distribuicao"].items()
                  if prop is not None and 0.3 < prop < 0.7]
    log(f"Artigos borderline (decisão incerta): {len(borderline)}")


# ============================================================
# REVISÃO MANUAL INTERATIVA
# ============================================================

def selecionar_amostra_estratificada(decisoes_finais, proporcao, semente,
                                      excluir_indices=None):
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
    Revisão manual para um único revisor.
    Retorna (decisoes_humanas dict, kappa float).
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
        reg        = registros[idx]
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
        resp = perguntar("Decisão: [y=incluir | n=excluir | s=pular] →",
                         opcoes=["y", "n", "s"], registrar=True)
        if resp == "s":
            print("  → Pulado.")
            continue
        decisao_humana = "incluir" if resp == "y" else "excluir"
        decisoes_humanas[idx] = decisao_humana
        concordou = "✓ Concordância" if decisao_humana == decisao_llm else "✗ Discordância"
        print(f"  → Sua decisão: {decisao_humana.upper()} | "
              f"LLM: {decisao_llm.upper()} | {concordou}")

    lista_humano = [decisoes_humanas[i] for i in indices_amostra if i in decisoes_humanas]
    lista_llm    = [decisoes_llm[i]     for i in indices_amostra if i in decisoes_humanas]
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
    Revisão manual para n_revisores revisores independentes.
    Retorna (lista_decisoes_obs, kappas_obs_llm, kappas_inter_obs, kappa_consenso).
    """
    lista_decisoes_obs = []
    kappas_obs_llm     = []

    for rev_num in range(1, n_revisores + 1):
        if n_revisores > 1:
            subsecao(f"Revisão manual — Revisor {rev_num}/{n_revisores}")
            print(wrap(f"Revisor {rev_num}: avalie de forma independente, "
                       "sem consultar os outros revisores."))
        else:
            subsecao("Revisão manual")
        decisoes, kappa = revisao_manual_interativa(
            registros, indices_amostra, decisoes_llm, modo
        )
        lista_decisoes_obs.append(decisoes)
        kappas_obs_llm.append(kappa)

    # Kappas inter-observadores
    kappas_inter_obs = {}
    if n_revisores > 1:
        for (i, dec_i), (j, dec_j) in combinations(enumerate(lista_decisoes_obs), 2):
            indices_comuns = set(dec_i.keys()) & set(dec_j.keys())
            if indices_comuns:
                la = [dec_i[k] for k in sorted(indices_comuns)]
                lb = [dec_j[k] for k in sorted(indices_comuns)]
                kappas_inter_obs[(i + 1, j + 1)] = calcular_kappa(la, lb)

    # Kappa de consenso (maioria dos revisores) vs LLM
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
    subsecao("Resultado da revisão manual — resumo de kappas")
    for i, k in enumerate(kappas_obs_llm, 1):
        log(f"  Revisor {i} vs LLM: {k:.4f} ({interpretar_kappa(k)})")
    if n_revisores > 1:
        log("  --- Kappa inter-observadores ---")
        for (i, j), k in kappas_inter_obs.items():
            log(f"  Revisor {i} vs Revisor {j}: {k:.4f} ({interpretar_kappa(k)})")
        log(f"  Threshold de referência: {THRESHOLD_KAPPA} "
            f"(Landis & Koch, 1977 — 'substancial')")


# ============================================================
# CALIBRAÇÃO DO PROMPT
# ============================================================

def calibrar_prompt(prompt_atual, criterios_inclusao, criterios_exclusao,
                    modo, discordancias_resumo, versao_atual):
    subsecao("Calibração do prompt")
    print(wrap("Casos de discordância entre revisores e LLM:"))
    print()
    for i, caso in enumerate(discordancias_resumo[:5], 1):
        print(f"  [{i}] {str(caso['titulo'])[:70]}")
        print(f"       Humano: {caso['humano']} | LLM: {caso['llm']}")
        print()
    editar = perguntar("Deseja editar os critérios antes de rodar mais rodadas?",
                       opcoes=["s", "n"])
    partes     = versao_atual.split(".")
    nova_versao = f"{partes[0]}.{int(partes[-1]) + 1}"

    if editar == "n":
        novo_prompt = construir_prompt_sistema(
            criterios_inclusao, criterios_exclusao, modo, nova_versao)
        return novo_prompt, criterios_inclusao, criterios_exclusao, nova_versao

    print()
    print("  Critérios de inclusão atuais:")
    print(wrap(criterios_inclusao, indent=4))
    editar_inc = perguntar("Editar critérios de INCLUSÃO?", opcoes=["s", "n"])
    if editar_inc == "s":
        criterios_inclusao = perguntar_multilinhas("Digite os novos critérios de INCLUSÃO:")

    print()
    print("  Critérios de exclusão atuais:")
    print(wrap(criterios_exclusao, indent=4))
    editar_exc = perguntar("Editar critérios de EXCLUSÃO?", opcoes=["s", "n"])
    if editar_exc == "s":
        criterios_exclusao = perguntar_multilinhas("Digite os novos critérios de EXCLUSÃO:")

    novo_prompt = construir_prompt_sistema(
        criterios_inclusao, criterios_exclusao, modo, nova_versao)
    log(f"Prompt calibrado. Nova versão: {nova_versao}")
    log(f"Hash do novo prompt: {hashlib.sha256(novo_prompt.encode()).hexdigest()[:12]}")
    return novo_prompt, criterios_inclusao, criterios_exclusao, nova_versao


# ============================================================
# GERAÇÃO DO FLUXOGRAMA PPT
# ============================================================

def gerar_ppt_fluxograma(resumo, pasta_saida):
    """
    Gera um arquivo PowerPoint com fluxograma de processo do protocolo
    executado. Salvo em pasta_saida como fluxograma_triagem_<modo>_<ts>.pptx.

    resumo — dict com metadados da execução (construído em main())
    pasta_saida — Path ou str com a pasta de destino
    """
    if not PPT_DISPONIVEL:
        log("⚠ python-pptx não instalado. PPT não gerado.")
        log("  Para instalar: pip install python-pptx")
        return None

    from pptx.oxml.ns import qn

    # ── Cores ──────────────────────────────────────────────────
    AZUL_LLM   = RGBColor(0x2E, 0x75, 0xB6)
    VERDE_OK   = RGBColor(0x38, 0x86, 0x38)
    LARANJA    = RGBColor(0xC5, 0x5A, 0x11)
    ROXO_REV   = RGBColor(0x70, 0x30, 0xA0)
    AMARELO_D  = RGBColor(0xFF, 0xC0, 0x00)
    CINZA      = RGBColor(0xA0, 0xA0, 0xA0)
    BRANCO     = RGBColor(0xFF, 0xFF, 0xFF)
    PRETO      = RGBColor(0x00, 0x00, 0x00)
    CINZA_BORD = RGBColor(0x40, 0x40, 0x40)

    # ── Helpers ─────────────────────────────────────────────────
    def _add_box(slide, linhas_texto, x, y, w, h, cor_fundo,
                 cor_texto=None, diamond=False, bold_first=True):
        if cor_texto is None:
            cor_texto = BRANCO if cor_fundo != AMARELO_D else PRETO
        shape_type = 4 if diamond else 5   # 4=diamond, 5=rounded_rect
        shp = slide.shapes.add_shape(
            shape_type, Inches(x), Inches(y), Inches(w), Inches(h)
        )
        shp.fill.solid()
        shp.fill.fore_color.rgb = cor_fundo
        shp.line.color.rgb = CINZA_BORD
        shp.line.width = Pt(0.75)

        tf = shp.text_frame
        tf.word_wrap = True
        # vertical centering via XML
        try:
            from pptx.enum.text import MSO_ANCHOR
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        except Exception:
            pass

        for idx_l, linha_txt in enumerate(linhas_texto):
            p = tf.paragraphs[0] if idx_l == 0 else tf.add_paragraph()
            p.text = linha_txt
            p.alignment = PP_ALIGN.CENTER
            p.font.size   = Pt(9)
            p.font.color.rgb = cor_texto
            if idx_l == 0 and bold_first:
                p.font.bold = True
        return shp

    def _add_line(slide, x1, y1, x2, y2, cor=None, largura_pt=1.5):
        if cor is None:
            cor = CINZA_BORD
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR_TYPE.STRAIGHT,
            Inches(x1), Inches(y1), Inches(x2), Inches(y2)
        )
        conn.line.width = Pt(largura_pt)
        conn.line.color.rgb = cor
        # Adiciona seta na ponta final via XML
        try:
            ln = conn.line._ln
            tail = ln.find(qn("a:tailEnd"))
            if tail is None:
                from lxml import etree
                tail = etree.SubElement(ln, qn("a:tailEnd"))
            tail.set("type", "none")
            head = ln.find(qn("a:headEnd"))
            if head is None:
                from lxml import etree
                head = etree.SubElement(ln, qn("a:headEnd"))
            head.set("type", "arrow")
            head.set("w", "med")
            head.set("len", "med")
        except Exception:
            pass
        return conn

    def _add_label(slide, texto, x, y, w=0.7, h=0.25, cor=PRETO):
        txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf  = txb.text_frame
        p   = tf.paragraphs[0]
        p.text = texto
        p.font.size  = Pt(8)
        p.font.color.rgb = cor
        p.font.italic = True
        p.alignment  = PP_ALIGN.CENTER
        return txb

    def kf(val):
        """Formata valor de kappa para exibição."""
        if val is None:
            return "N/A"
        try:
            v = float(val)
            return f"{v:.3f}" if v == v else "N/A"
        except Exception:
            return "N/A"

    # ── Dados do resumo ─────────────────────────────────────────
    modo         = resumo.get("modo", "?")
    n_reg        = resumo.get("n_registros", "?")
    n_rod        = resumo.get("n_rodadas_inicial", "?")
    k_inter      = resumo.get("kappa_inter_rodadas", None)
    thresh       = resumo.get("threshold_maioria", 0.5)
    n_inc0       = resumo.get("n_inc_inicial", "?")
    n_exc0       = resumo.get("n_exc_inicial", "?")
    n_rev0       = resumo.get("n_rev_inicial", "?")
    n_revs       = resumo.get("n_revisores", 1)
    k_h          = resumo.get("kappa_consenso", None)
    calibrou     = resumo.get("calibrou", False)
    versao_calib = resumo.get("versao_calib", "1.1")
    n_rod_c      = resumo.get("n_rodadas_calib", N_RODADAS_CALIBRACAO)
    k_h2         = resumo.get("kappa_pos_calib", None)
    n_inc_f      = resumo.get("n_inc_final", n_inc0)
    n_exc_f      = resumo.get("n_exc_final", n_exc0)
    n_rev_f      = resumo.get("n_rev_final", n_rev0)
    data_exec    = resumo.get("data", datetime.now().strftime("%Y-%m-%d %H:%M"))

    # ── Criar apresentação ─────────────────────────────────────
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(7.5)
    layout_branco = prs.slide_layouts[6]  # blank

    # ─── SLIDE 1: Capa ─────────────────────────────────────────
    s1 = prs.slides.add_slide(layout_branco)
    # Fundo
    bg = s1.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0xF2, 0xF2, 0xF2)
    bg.line.fill.background()

    def _add_title_text(slide, texto, x, y, w, h, size, bold=False, cor=PRETO):
        txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf  = txb.text_frame
        tf.word_wrap = True
        p   = tf.paragraphs[0]
        p.text = texto
        p.font.size  = Pt(size)
        p.font.bold  = bold
        p.font.color.rgb = cor
        p.alignment  = PP_ALIGN.CENTER
        return txb

    _add_title_text(s1,
        "FLUXOGRAMA DE TRIAGEM ASSISTIDA POR IA",
        0.5, 1.5, 9, 1.0, 22, bold=True, cor=AZUL_LLM)
    _add_title_text(s1,
        f"Protocolo executado em {data_exec}",
        0.5, 2.6, 9, 0.5, 13, cor=RGBColor(0x40, 0x40, 0x40))
    _add_title_text(s1,
        f"Modelo: {MODELO_LLM}  |  Modo: {modo}  |  "
        f"Threshold maioria: {thresh*100:.0f}%  |  "
        f"Revisores: {n_revs}",
        0.5, 3.2, 9, 0.5, 11, cor=RGBColor(0x40, 0x40, 0x40))
    _add_title_text(s1,
        "Screening Tool v4 — Luz Pereira, FMVZ-USP",
        0.5, 6.5, 9, 0.5, 10, cor=CINZA)

    # ─── SLIDE 2: Fluxograma ────────────────────────────────────
    s2 = prs.slides.add_slide(layout_branco)

    # Posições — coluna central e coluna de calibração
    # Coluna central: x_ini=3.3, w=3.4 → centro x=5.0
    Xi, Xw = 3.3, 3.4
    Xc     = Xi + Xw / 2        # 5.0

    # Coluna de calibração (direita): x_ini=7.4, w=2.3
    Ri, Rw = 7.4, 2.3
    Rc     = Ri + Rw / 2        # 8.55

    # Alturas e posições y dos boxes centrais
    B1 = (Xi, 0.18, Xw, 0.55)  # Registros carregados
    B2 = (Xi, 0.90, Xw, 1.00)  # Triagem LLM
    B3 = (Xi, 2.08, Xw, 0.62)  # Resultado LLM v1.0
    B4 = (Xi, 2.88, Xw, 0.75)  # Revisão manual
    BD = (Xi, 3.82, Xw, 0.68)  # Diamond: Aceitar?
    BF = (Xi, 6.40, Xw, 0.82)  # Resultado final

    # Calibração
    BC = (Ri, 3.82, Rw, 0.68)  # Calibração
    BR = (Ri, 4.72, Rw, 0.62)  # Mais rodadas
    BV = (Ri, 5.52, Rw, 0.75)  # 2ª revisão

    def bot(b): return (b[0]+b[2]/2, b[1]+b[3])  # centro do fundo
    def top(b): return (b[0]+b[2]/2, b[1])        # centro do topo
    def mid_r(b): return (b[0]+b[2], b[1]+b[3]/2) # meio da borda direita
    def mid_l(b): return (b[0],      b[1]+b[3]/2)  # meio da borda esquerda

    # ─ Desenha boxes ─────────────────────────────────
    _add_box(s2,
        [f"Registros carregados", f"N = {n_reg}"],
        *B1, AZUL_LLM)

    _add_box(s2,
        [f"Triagem LLM — modo: {modo}",
         f"{n_rod} rodadas independentes",
         f"κ inter-rodadas = {kf(k_inter)}",
         f"Threshold: {thresh*100:.0f}% das rodadas"],
        *B2, AZUL_LLM)

    _add_box(s2,
        [f"Resultado LLM (v1.0)",
         f"Incluir: {n_inc0}  |  Excluir: {n_exc0}  |  Revisar: {n_rev0}"],
        *B3, AZUL_LLM)

    _add_box(s2,
        [f"Revisão manual — {n_revs} revisor(es)",
         f"10% amostra estratificada",
         f"κ humano-LLM = {kf(k_h)}"],
        *B4, ROXO_REV)

    _add_box(s2,
        ["Aceitar resultado?"],
        *BD, AMARELO_D, diamond=True)

    cor_final = VERDE_OK if not calibrou else (VERDE_OK if k_h2 else CINZA)
    _add_box(s2,
        ["Resultado final",
         f"Incluir: {n_inc_f}  |  Excluir: {n_exc_f}  |  Revisar: {n_rev_f}"],
        *BF, cor_final)

    # ─ Calibração (sempre desenhada; cinza se não executada) ───
    cor_c = LARANJA if calibrou else CINZA
    _add_box(s2,
        [f"Calibração do prompt",
         f"Versão {versao_calib}"],
        *BC, cor_c)
    _add_box(s2,
        [f"Triagem LLM — {n_rod_c} rodadas extras",
         f"(combinadas com v1.0)"],
        *BR, cor_c)
    _add_box(s2,
        [f"2ª Revisão manual",
         f"κ pós-calibração = {kf(k_h2)}"],
        *BV, cor_c)

    # ─ Conectores coluna central ────────────────────
    _add_line(s2, *bot(B1), *top(B2))
    _add_line(s2, *bot(B2), *top(B3))
    _add_line(s2, *bot(B3), *top(B4))
    _add_line(s2, *bot(B4), *top(BD))

    # Diamond → Final (Sim, para baixo)
    cor_sim = VERDE_OK if not calibrou else CINZA
    _add_line(s2, Xc, BD[1]+BD[3], Xc, BF[1], cor=cor_sim, largura_pt=2.0)
    _add_label(s2, "✓ Sim", Xc - 0.35, BD[1]+BD[3]+0.02)

    # Diamond → Calibração (Não, para a direita)
    cor_nao = LARANJA if calibrou else CINZA
    _add_line(s2, BD[0]+BD[2], BD[1]+BD[3]/2,
              Ri, BC[1]+BC[3]/2, cor=cor_nao, largura_pt=2.0)
    _add_label(s2, "✗ Não", BD[0]+BD[2]+0.05, BD[1]+BD[3]/2-0.15)

    # Coluna calibração
    _add_line(s2, *bot(BC), *top(BR), cor=cor_c)
    _add_line(s2, *bot(BR), *top(BV), cor=cor_c)

    # 2ª revisão → Resultado final (diagonal)
    _add_line(s2, Rc, BV[1]+BV[3], Xc, BF[1], cor=cor_c)

    # ─ Nota de rodapé no slide 2 ─────────────────────
    _add_label(s2,
        f"Gerado por Screening Tool v4  |  {data_exec}  |  "
        f"Modelo: {MODELO_LLM}",
        0.2, 7.25, 9.6, 0.2, cor=CINZA)

    # ─ Salvar ─────────────────────────────────────────
    ts_str    = datetime.now().strftime("%Y%m%d_%H%M%S")
    nome_ppt  = f"fluxograma_triagem_{modo}_{ts_str}.pptx"
    caminho_ppt = str(Path(pasta_saida) / nome_ppt)
    prs.save(caminho_ppt)
    log(f"PPT gerado: {caminho_ppt}")
    return caminho_ppt


# ============================================================
# GRAVAÇÃO DOS RESULTADOS
# ============================================================

def gravar_resultado_planilha(caminho_entrada, df_resultado, aba,
                               caminho_saida=None):
    """
    Salva df_resultado (que já contém todas as colunas de resultado e _freq).
    Se caminho_saida não fornecido, cria arquivo com sufixo '_resultado'.
    """
    if caminho_saida is None:
        p = Path(caminho_entrada)
        caminho_saida = str(p.parent / f"{p.stem}_resultado{p.suffix}")
    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
        df_resultado.to_excel(writer, sheet_name=aba, index=False)
    log(f"Resultado gravado em: {caminho_saida}")
    colunas_novas = [c for c in df_resultado.columns
                     if c.startswith("LLM_")]
    log(f"Colunas de resultado: {', '.join(colunas_novas)}")
    return caminho_saida

def gravar_log_metadados(prompt_sistema, versao_prompt, modo,
                          n_rodadas, stats, kappas_obs_llm,
                          kappas_inter_obs, kappa_consenso,
                          threshold_kappa, passou_threshold,
                          registros, indices_amostra,
                          lista_decisoes_obs, decisoes_llm,
                          kappas_rodadas_llm=None,
                          n_revisores=1, threshold_maioria=0.5):
    arquivo = LOG_ARQUIVO

    subsecao("Metadados metodológicos (para seção Methods)")
    log(f"Modelo LLM: {MODELO_LLM}")
    log(f"Temperatura: {TEMPERATURA}")
    log(f"Modo de triagem: {modo}")
    log(f"Versão do prompt: {versao_prompt}")
    log(f"Hash do prompt: {hashlib.sha256(prompt_sistema.encode()).hexdigest()[:16]}")
    log(f"Número de rodadas LLM: {n_rodadas}")
    log(f"Threshold de maioria: {threshold_maioria*100:.0f}%")
    log(f"Número de revisores humanos: {n_revisores}")
    log(f"Kappa médio entre rodadas LLM: {stats['kappa_medio']:.4f}")
    log(f"Threshold de kappa (referência): {threshold_kappa}")
    log(f"Resultado aceito: {'SIM' if passou_threshold else 'NÃO'}")
    log(f"Proporção de validação humana: {PROPORCAO_VALIDACAO*100:.0f}%")
    log(f"Semente aleatória: {SEMENTE_ALEATORIA}")

    with open(arquivo, "a", encoding="utf-8") as f:
        f.write("\n[KAPPAS_INTER_RODADAS_LLM]\n")
        for par, k in stats["kappas"].items():
            f.write(f"  {par}: {k:.4f}\n")
        f.write(f"  Kappa médio: {stats['kappa_medio']:.4f}\n")

        f.write("\n[KAPPAS_HUMANO_LLM]\n")
        for i, k in enumerate(kappas_obs_llm, 1):
            f.write(f"  Revisor {i} vs LLM: {k:.4f} ({interpretar_kappa(k)})\n")
        if n_revisores > 1:
            f.write(f"  Kappa consenso vs LLM: {kappa_consenso:.4f} "
                    f"({interpretar_kappa(kappa_consenso)})\n")

        if n_revisores > 1:
            f.write("\n[KAPPAS_INTER_REVISORES]\n")
            for (i, j), k in kappas_inter_obs.items():
                f.write(f"  Revisor {i} vs Revisor {j}: {k:.4f} "
                        f"({interpretar_kappa(k)})\n")

        for rev_num, dec_obs in enumerate(lista_decisoes_obs, 1):
            lista_h = [dec_obs[i] for i in indices_amostra if i in dec_obs]
            lista_l = [decisoes_llm[i] for i in indices_amostra if i in dec_obs]
            if lista_h:
                mc   = calcular_matriz_confusao(lista_h, lista_l)
                prec = mc["TP"] / max(1, mc["TP"] + mc["FP"])
                rec  = mc["TP"] / max(1, mc["TP"] + mc["FN"])
                f1   = 2 * prec * rec / max(1e-9, prec + rec)
                f.write(f"\n[MATRIZ_CONFUSAO] Revisor {rev_num} vs LLM\n")
                f.write(f"             LLM=incluir  LLM=excluir\n")
                f.write(f"  H=incluir  TP={mc['TP']:6d}     FP={mc['FP']:6d}\n")
                f.write(f"  H=excluir  FN={mc['FN']:6d}     TN={mc['TN']:6d}\n")
                f.write(f"  Precisão: {prec:.3f} | Recall: {rec:.3f} | F1: {f1:.3f}\n")

        f.write("\n[RAW_DECISOES_CSV]\n")
        writer_buf = io.StringIO()
        cabecalho  = (["idx", "pmid", "titulo", "decisao_llm"] +
                      [f"revisor_{i+1}" for i in range(n_revisores)])
        cw = csv.writer(writer_buf, quoting=csv.QUOTE_MINIMAL)
        cw.writerow(cabecalho)
        for idx in sorted(indices_amostra):
            pmid   = registros[idx].get("pmid", "")   if idx < len(registros) else ""
            titulo = registros[idx].get("titulo", "")  if idx < len(registros) else ""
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
    # LOG DESDE O INÍCIO
    ts_inicio = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_ARQUIVO, "a", encoding="utf-8") as f:
        f.write(f"\n{'='*72}\n")
        f.write(f"NOVA SESSÃO INICIADA: {ts_inicio}\n")
        f.write(f"Versão: LLM_Assist_V_4\n")
        f.write(f"{'='*72}\n")

    titulo_secao("SCREENING TOOL v4 — TRIAGEM ITERATIVA ASSISTIDA POR IA")
    print(wrap("Triagem de literatura para scoping reviews com calibração "
               "iterativa humano-IA."))
    print(wrap(f"Log sendo gravado em: {LOG_ARQUIVO}"))

    # ── API ─────────────────────────────────────────────────────
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        print(wrap("ERRO: ANTHROPIC_API_KEY não encontrada."))
        print(wrap("Configure com: export ANTHROPIC_API_KEY='sua-chave'"))
        sys.exit(1)
    cliente = Anthropic(api_key=api_key)
    log("Cliente Anthropic inicializado.")

    # ── Variáveis de estado ─────────────────────────────────────
    modo = fonte_abstract = df = aba = caminho = None
    col_titulo = col_abstract = pasta_pdf = col_pmid = None
    criterios_inclusao = criterios_exclusao = None
    threshold_maioria = THRESHOLD_MAIORIA

    # ── LOOP DE CONFIGURAÇÃO ────────────────────────────────────
    reiniciar = True
    while reiniciar:
        reiniciar = False

        # ── 1. Modo de triagem ──────────────────────────────────
        subsecao("1. Modo de triagem")
        print()
        print("  [t] Título   — usa apenas o título de cada artigo")
        print("  [a] Abstract — usa título + abstract")
        print("  [p] PDF      — usa título + texto completo de PDFs")
        print()
        modo_opcao = perguntar("Modo de triagem", opcoes=["t", "a", "p"])
        modo_map   = {"t": "titulo", "a": "abstract", "p": "pdf"}
        modo       = modo_map[modo_opcao]
        n_rodadas  = N_RODADAS_TITULO if modo == "titulo" else N_RODADAS_ABSTRACT
        log(f"Modo: {modo} | Rodadas iniciais: {n_rodadas}")

        # ── 1b. Threshold de maioria ────────────────────────────
        subsecao("1b. Threshold de decisão por maioria")
        threshold_maioria = pedir_threshold()
        log(f"Threshold de maioria: {threshold_maioria*100:.0f}%")

        # ── 2. Fonte do abstract (se modo=abstract) ─────────────
        fonte_abstract = "coluna"
        if modo == "abstract":
            print()
            print("  Fonte do abstract:")
            print("    [c] Coluna da planilha")
            print(f"    [p] Pasta de PDFs (primeiros {ABSTRACT_PDF_MAX_CHARS} chars)")
            resp_fonte = perguntar_com_voltar("Fonte do abstract", opcoes=["c", "p"])
            if resp_fonte == "v":
                reiniciar = True
                continue
            fonte_abstract = "coluna" if resp_fonte == "c" else "pdf"
            log(f"Fonte do abstract: {fonte_abstract}")

        # ── 3. Verificar pypdf ─────────────────────────────────
        precisa_pdf = (modo == "pdf") or (modo == "abstract" and fonte_abstract == "pdf")
        if precisa_pdf and not PDF_DISPONIVEL:
            print(wrap("ERRO: pypdf não instalado. Execute: pip install pypdf"))
            sys.exit(1)

        # ── 4. Carregar dados ───────────────────────────────────
        subsecao("2. Carregamento dos dados")
        pasta_pdf = None

        if precisa_pdf:
            while True:
                resp_pasta = perguntar_com_voltar("Caminho da pasta com os PDFs")
                if resp_pasta == "v":
                    reiniciar = True
                    break
                if Path(resp_pasta).is_dir():
                    pasta_pdf = resp_pasta
                    log(f"Pasta de PDFs: {pasta_pdf}")
                    print(wrap("✓ Pasta encontrada."))
                    break
                print(wrap(f"  Pasta não encontrada: {resp_pasta}"))
            if reiniciar:
                continue

        df = aba = caminho = None
        if modo == "titulo" or (modo == "abstract" and fonte_abstract == "coluna"):
            while True:
                resp_camp = perguntar_com_voltar("Caminho da planilha Excel")
                if resp_camp == "v":
                    reiniciar = True
                    break
                try:
                    df, aba = carregar_planilha(resp_camp)
                    caminho = resp_camp
                    log(f"Planilha: {caminho} | Aba: {aba} | {len(df)} registros")
                    print(wrap(f"✓ {len(df)} registros carregados da aba '{aba}'"))
                    break
                except FileNotFoundError as e:
                    print(wrap(f"  Erro: {e}"))
                except Exception as e:
                    print(wrap(f"  Erro ao ler planilha: {e}"))
            if reiniciar:
                continue
        else:
            resp_usa = perguntar(
                "Usar planilha para metadados adicionais (PMID, título)?",
                opcoes=["s", "n"]
            )
            if resp_usa == "s":
                while True:
                    resp_camp = perguntar_com_voltar("Caminho da planilha Excel")
                    if resp_camp == "v":
                        break
                    try:
                        df, aba = carregar_planilha(resp_camp)
                        caminho = resp_camp
                        log(f"Planilha: {caminho} | {len(df)} registros")
                        print(wrap(f"✓ {len(df)} registros carregados"))
                        break
                    except FileNotFoundError as e:
                        print(wrap(f"  Erro: {e}"))
                    except Exception as e:
                        print(wrap(f"  Erro ao ler planilha: {e}"))

        # ── 5. Selecionar colunas (se há planilha) ──────────────
        col_titulo = col_abstract = col_pmid = None
        if df is not None:
            col_pmid = next((c for c in df.columns if "pmid" in c.lower()), None)
            print(wrap("Selecione a coluna que contém os TÍTULOS:"))
            while True:
                col_titulo = selecionar_coluna(df, "Coluna de TÍTULO")
                if col_titulo is None:
                    reiniciar = True
                    break
                break
            if reiniciar:
                continue
            if modo == "abstract" and fonte_abstract == "coluna":
                print(wrap("Selecione a coluna que contém os ABSTRACTS:"))
                while True:
                    col_abstract = selecionar_coluna(df, "Coluna de ABSTRACT")
                    if col_abstract is None:
                        reiniciar = True
                        break
                    break
                if reiniciar:
                    continue

        # ── 6. Critérios de elegibilidade ───────────────────────
        subsecao("3. Critérios de elegibilidade")
        print(wrap("Você pode colar diretamente do seu protocolo de revisão."))
        criterios_inclusao = perguntar_multilinhas(
            "CRITÉRIOS DE INCLUSÃO (o que deve ser incluído?):")
        criterios_exclusao = perguntar_multilinhas(
            "CRITÉRIOS DE EXCLUSÃO (o que deve ser excluído?):")

        # ── 7. Confirmação ─────────────────────────────────────
        subsecao("4. Confirmação")
        print()
        print(f"  Modo             : {modo}")
        if modo == "abstract":
            print(f"  Fonte abstract   : {fonte_abstract}")
        if caminho:
            print(f"  Planilha         : {caminho}")
        if col_titulo:
            print(f"  Col. título      : {col_titulo}")
        if col_abstract:
            print(f"  Col. abstract    : {col_abstract}")
        if pasta_pdf:
            print(f"  Pasta PDFs       : {pasta_pdf}")
        if df is not None:
            print(f"  Registros        : {len(df)}")
        print(f"  Rodadas LLM      : {n_rodadas}")
        print(f"  Threshold maioria: {threshold_maioria*100:.0f}%")
        print(f"  Revisores        : {N_REVISORES}")
        print()
        print("  Critérios de inclusão (primeiras linhas):")
        for ln in criterios_inclusao.splitlines()[:3]:
            print(f"    {ln}")
        print("  Critérios de exclusão (primeiras linhas):")
        for ln in criterios_exclusao.splitlines()[:3]:
            print(f"    {ln}")
        print()
        confirmar = perguntar("Confirmar e iniciar?", opcoes=["s", "v"])
        if confirmar == "v":
            reiniciar = True
            continue

    # ── Preparar registros ──────────────────────────────────────
    log("Preparando registros para triagem...")
    if precisa_pdf:
        max_c = ABSTRACT_PDF_MAX_CHARS if (
            modo == "abstract" and fonte_abstract == "pdf") else 8000
        registros = construir_registros_de_pasta_pdf(
            pasta_pdf, df, col_titulo, col_pmid, max_chars=max_c)
    else:
        registros = []
        for idx, row in df.iterrows():
            titulo  = str(row.get(col_titulo, "")).strip()
            conteudo = ""
            if modo == "abstract":
                conteudo = str(row.get(col_abstract, "")).strip()
                if conteudo in ("", "nan", "NaN"):
                    conteudo = "(abstract não disponível)"
            pmid = str(row.get(col_pmid, idx)) if col_pmid else str(idx)
            registros.append({"titulo": titulo, "conteudo": conteudo, "pmid": pmid})
    log(f"Registros preparados: {len(registros)}")

    # ── Prompt inicial ─────────────────────────────────────────
    versao_atual = VERSAO_PROMPT
    prompt_atual = construir_prompt_sistema(
        criterios_inclusao, criterios_exclusao, modo, versao_atual)
    log(f"Hash do prompt inicial: {hashlib.sha256(prompt_atual.encode()).hexdigest()[:12]}")

    # ── DataFrame de resultado (construído progressivamente) ────
    df_resultado = df.copy() if df is not None else pd.DataFrame(
        [{"pmid": r["pmid"], "titulo": r["titulo"]} for r in registros]
    )

    # ── Resumo para PPT (preenchido ao longo da execução) ───────
    resumo_ppt = {
        "data":             ts_inicio,
        "modo":             modo,
        "n_registros":      len(registros),
        "threshold_maioria": threshold_maioria,
        "n_rodadas_inicial": n_rodadas,
        "n_revisores":      N_REVISORES,
        "calibrou":         False,
    }

    # ────────────────────────────────────────────────────────────
    # PASSO 5: Triagem LLM — rodada inicial
    # ────────────────────────────────────────────────────────────
    subsecao(f"5. Triagem LLM — {n_rodadas} rodadas (modo: {modo})")
    print(wrap(f"O LLM analisará {len(registros)} registros em {n_rodadas} "
               "rodadas independentes."))
    input("\n  Pressione ENTER para iniciar a triagem...")

    matriz_d, matriz_c, matriz_j = rodar_triagem_lote(
        cliente, prompt_atual, registros, n_rodadas, modo)

    stats = calcular_estatisticas_rodadas(matriz_d, n_rodadas, threshold_maioria)
    imprimir_estatisticas(stats, n_rodadas, threshold_maioria)
    decisoes_atuais = stats["decisoes_finais"]

    # Adiciona colunas v1.0 e v1.0_freq ao df_resultado
    nome_v = f"LLM_{modo}_v{versao_atual}"
    df_resultado = adicionar_colunas_resultado(df_resultado, stats, len(registros), nome_v)
    log(f"Colunas adicionadas ao resultado: {nome_v}, {nome_v}_freq")

    # Atualiza resumo PPT
    resumo_ppt.update({
        "kappa_inter_rodadas": stats["kappa_medio"],
        "n_inc_inicial": decisoes_atuais.count("incluir"),
        "n_exc_inicial": decisoes_atuais.count("excluir"),
        "n_rev_inicial": decisoes_atuais.count("revisar"),
    })

    # ────────────────────────────────────────────────────────────
    # PASSO 6: Revisão manual — Amostra 1
    # ────────────────────────────────────────────────────────────
    subsecao("6. Revisão manual — Amostra 1 (10%)")
    indices_amostra_1 = selecionar_amostra_estratificada(
        decisoes_atuais, PROPORCAO_VALIDACAO, SEMENTE_ALEATORIA)
    log(f"Amostra 1 selecionada: {len(indices_amostra_1)} artigos")

    lista_dec_1, kappas_llm_1, kappas_inter_1, kappa_consenso_1 = \
        revisao_multiplos_revisores(
            indices_amostra_1, registros, decisoes_atuais, modo, N_REVISORES)

    imprimir_resultados_revisores(kappas_llm_1, kappas_inter_1, N_REVISORES)
    kappa_display_1     = kappa_consenso_1 if N_REVISORES > 1 else kappas_llm_1[0]
    decisoes_humanas_1  = lista_dec_1[0]

    resumo_ppt["kappa_consenso"] = kappa_display_1

    # ────────────────────────────────────────────────────────────
    # PASSO 7: Usuário decide sobre calibração
    # ────────────────────────────────────────────────────────────
    subsecao("7. Avaliação do kappa e decisão de calibração")
    print()
    print(wrap(f"Kappa atual: {kappa_display_1:.4f} "
               f"({interpretar_kappa(kappa_display_1)})"))
    print(wrap(f"Threshold de referência: {THRESHOLD_KAPPA} "
               f"(Landis & Koch, 1977 — 'substancial')"))
    print()
    aceitar_1          = perguntar(
        "Aceitar este resultado e prosseguir sem calibração?", opcoes=["s", "n"])
    passou_threshold_1 = (aceitar_1 == "s")
    log(f"Kappa amostra 1: {kappa_display_1:.4f} | Aceito: {passou_threshold_1}")

    # Defaults para o caminho sem calibração
    kappa_final        = kappa_display_1
    kappas_llm_final   = kappas_llm_1
    kappas_inter_final = kappas_inter_1
    indices_amostra_final = indices_amostra_1
    lista_dec_final    = lista_dec_1
    rodadas_total      = n_rodadas
    passou_threshold_final = passou_threshold_1

    if not passou_threshold_1:
        # ── Calibração ───────────────────────────────────────────
        subsecao("8. Calibração do prompt")
        log(f"Usuário solicitou calibração. Kappa: {kappa_display_1:.4f}")
        resumo_ppt["calibrou"] = True

        discordancias = [
            {"titulo": registros[i]["titulo"],
             "humano": decisoes_humanas_1.get(i, "não revisado"),
             "llm":    decisoes_atuais[i]}
            for i in indices_amostra_1
            if i in decisoes_humanas_1 and decisoes_humanas_1[i] != decisoes_atuais[i]
        ]
        prompt_atual, criterios_inclusao, criterios_exclusao, versao_atual = \
            calibrar_prompt(prompt_atual, criterios_inclusao, criterios_exclusao,
                            modo, discordancias, versao_atual)

        resumo_ppt["versao_calib"] = versao_atual

        subsecao(f"9. Rodadas de calibração ({N_RODADAS_CALIBRACAO} rodadas)")
        input(f"\n  Pressione ENTER para rodar mais {N_RODADAS_CALIBRACAO} rodadas...")

        matriz_d2, _, _ = rodar_triagem_lote(
            cliente, prompt_atual, registros, N_RODADAS_CALIBRACAO, modo)

        n_total         = n_rodadas + N_RODADAS_CALIBRACAO
        matriz_combinada = [matriz_d[i] + matriz_d2[i] for i in range(len(registros))]
        stats_2          = calcular_estatisticas_rodadas(
            matriz_combinada, n_total, threshold_maioria)
        imprimir_estatisticas(stats_2, n_total, threshold_maioria)
        decisoes_atuais = stats_2["decisoes_finais"]
        rodadas_total   = n_total
        stats           = stats_2

        # Adiciona colunas v1.1 e v1.1_freq
        nome_v2 = f"LLM_{modo}_v{versao_atual}"
        df_resultado = adicionar_colunas_resultado(
            df_resultado, stats_2, len(registros), nome_v2)
        log(f"Colunas adicionadas: {nome_v2}, {nome_v2}_freq")
        resumo_ppt["n_rodadas_calib"] = N_RODADAS_CALIBRACAO

        # ── Amostra 2 ─────────────────────────────────────────
        subsecao("10. Revisão manual — Amostra 2 (10%, diferente da 1ª)")
        indices_amostra_2 = selecionar_amostra_estratificada(
            decisoes_atuais, PROPORCAO_VALIDACAO, SEMENTE_ALEATORIA + 1,
            excluir_indices=set(indices_amostra_1))
        log(f"Amostra 2 selecionada: {len(indices_amostra_2)} artigos")

        lista_dec_2, kappas_llm_2, kappas_inter_2, kappa_consenso_2 = \
            revisao_multiplos_revisores(
                indices_amostra_2, registros, decisoes_atuais, modo, N_REVISORES)
        imprimir_resultados_revisores(kappas_llm_2, kappas_inter_2, N_REVISORES)
        kappa_display_2 = kappa_consenso_2 if N_REVISORES > 1 else kappas_llm_2[0]

        log(f"Kappa amostra 1: {kappa_display_1:.4f} | "
            f"Kappa amostra 2: {kappa_display_2:.4f}")
        if kappa_display_2 > kappa_display_1:
            log(f"✓ Melhora de {kappa_display_2 - kappa_display_1:.4f} após calibração.")
        else:
            log("⚠ Kappa não melhorou após calibração.")

        resumo_ppt["kappa_pos_calib"] = kappa_display_2

        subsecao("11. Avaliação do kappa pós-calibração")
        print()
        print(wrap(f"Kappa pós-calibração: {kappa_display_2:.4f} "
                   f"({interpretar_kappa(kappa_display_2)})"))
        print(wrap(f"Kappa anterior: {kappa_display_1:.4f} | "
                   f"Threshold de referência: {THRESHOLD_KAPPA}"))
        print()
        aceitar_2 = perguntar("Aceitar resultado final e gravar?", opcoes=["s", "n"])
        passou_threshold_final = (aceitar_2 == "s")
        log(f"Resultado pós-calibração aceito: {passou_threshold_final}")

        if not passou_threshold_final:
            continuar = perguntar("Gravar resultado mesmo assim?", opcoes=["s", "n"])
            if continuar == "n":
                log("Usuário optou por não gravar. Encerrando.")
                sys.exit(0)
            passou_threshold_final = True

        kappa_final           = kappa_display_2
        kappas_llm_final      = kappas_llm_2
        kappas_inter_final    = kappas_inter_2
        indices_amostra_final = indices_amostra_2
        lista_dec_final       = lista_dec_2
    else:
        log(f"✓ Usuário aceitou kappa {kappa_display_1:.4f} sem calibração.")

    # Atualiza resumo PPT com resultados finais
    resumo_ppt.update({
        "n_inc_final": decisoes_atuais.count("incluir"),
        "n_exc_final": decisoes_atuais.count("excluir"),
        "n_rev_final": decisoes_atuais.count("revisar"),
    })

    # ────────────────────────────────────────────────────────────
    # PASSO 12: Gravar resultado
    # ────────────────────────────────────────────────────────────
    subsecao("12. Gravação dos resultados")

    # Define pasta de saída para PPT
    pasta_saida = str(Path(caminho).parent) if caminho else "."

    if caminho:
        caminho_saida_resp = perguntar_opcional(
            "Caminho do arquivo de saída Excel (ENTER para padrão)")
        caminho_saida = caminho_saida_resp if caminho_saida_resp else None
        arquivo_final = gravar_resultado_planilha(
            caminho, df_resultado, aba, caminho_saida)
    else:
        nome_csv = f"resultado_triagem_{modo}_{versao_atual}.csv"
        caminho_saida_resp = perguntar_opcional(
            f"Caminho do CSV de saída (ENTER para '{nome_csv}')")
        arquivo_final = caminho_saida_resp if caminho_saida_resp else nome_csv
        df_resultado.to_csv(arquivo_final, index=False, encoding="utf-8")
        log(f"Resultado gravado em: {arquivo_final}")

    # ────────────────────────────────────────────────────────────
    # PASSO 13: Log de metadados
    # ────────────────────────────────────────────────────────────
    gravar_log_metadados(
        prompt_atual, versao_atual, modo,
        rodadas_total, stats,
        kappas_obs_llm    = kappas_llm_final,
        kappas_inter_obs  = kappas_inter_final,
        kappa_consenso    = kappa_final,
        threshold_kappa   = THRESHOLD_KAPPA,
        passou_threshold  = passou_threshold_final,
        registros         = registros,
        indices_amostra   = indices_amostra_final,
        lista_decisoes_obs = lista_dec_final,
        decisoes_llm      = decisoes_atuais,
        kappas_rodadas_llm = stats["kappas"],
        n_revisores       = N_REVISORES,
        threshold_maioria = threshold_maioria,
    )

    # ────────────────────────────────────────────────────────────
    # PASSO 14: Gerar PPT
    # ────────────────────────────────────────────────────────────
    subsecao("13. Gerando fluxograma PPT")
    caminho_ppt = gerar_ppt_fluxograma(resumo_ppt, pasta_saida)

    # ────────────────────────────────────────────────────────────
    # RESUMO FINAL
    # ────────────────────────────────────────────────────────────
    titulo_secao("TRIAGEM CONCLUÍDA")
    n_inc = decisoes_atuais.count("incluir")
    n_exc = decisoes_atuais.count("excluir")
    n_rev = decisoes_atuais.count("revisar")
    print(wrap(f"Resultado: {n_inc} incluídos | {n_exc} excluídos | "
               f"{n_rev} para revisão"))
    print(wrap(f"Kappa humano-LLM final: {kappa_final:.4f} "
               f"({interpretar_kappa(kappa_final)})"))
    print(wrap(f"Planilha/CSV: {arquivo_final}"))
    if caminho_ppt:
        print(wrap(f"Fluxograma PPT: {caminho_ppt}"))
    print(wrap(f"Log completo: {LOG_ARQUIVO}"))
    print()
    print(wrap("Próximos passos:"))
    print(wrap("  → Revise os artigos marcados como 'revisar'"))
    print(wrap("  → Filtre pela coluna _freq para ver artigos com maior certeza"))
    print(wrap("  → Use o PPT e o log para redigir a seção Methods"))


# ============================================================
# PONTO DE ENTRADA
# ============================================================

if __name__ == "__main__":
    main()

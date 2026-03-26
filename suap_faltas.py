"""
=============================================================
  SUAP - Automação de Faltas
  Perfil: Coordenador / Pedagogo
  Regras de alerta:
    - 2 faltas SEGUIDAS, OU
    - 3 faltas nas últimas 4 aulas
  Saídas: relatório Excel + abertura de chamado no SUAP
=============================================================

INSTALAÇÃO (rode no terminal antes de executar):
  pip install selenium openpyxl webdriver-manager

CONFIGURAÇÃO:
  Edite as constantes abaixo (SUAP_URL, USUARIO, SENHA, etc.)
  antes de rodar o script.
"""

import time
import re
from datetime import datetime
from collections import defaultdict

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, TimeoutException
from webdriver_manager.chrome import ChromeDriverManager
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# =============================================================
#  CONFIGURAÇÕES — edite aqui
# =============================================================

SUAP_URL  = "https://suap.ifrn.edu.br"   # Troque pela URL do seu SUAP
USUARIO   = "2729795"                  # Seu login do SUAP
SENHA     = "34@r@uj0"                    # Sua senha do SUAP

# Período letivo a verificar (deixe vazio "" para usar o atual)
ANO_LETIVO    = "2026"   # ex: "2025"
PERIODO_LETIVO = "1"  # ex: "1" ou "2"

# Arquivo de saída
ARQUIVO_EXCEL = "relatorio_faltas.xlsx"

# Controle de execução
ABRIR_CHAMADOS = False   # False = apenas gera o relatório, sem abrir chamados
HEADLESS       = False  # True = roda sem abrir janela do navegador (não recomendado na primeira execução)

# =============================================================
#  REGRAS DE ALERTA
# =============================================================

def verificar_alerta(presencas: list[bool]) -> tuple[bool, str]:
    """
    Recebe uma lista de booleanos representando as últimas aulas
    (True = presente, False = faltou), da mais antiga para a mais recente.

    Retorna (True, motivo) se o aluno deve ser alertado.

    Regras:
      1. 2 faltas SEGUIDAS (nas últimas aulas)
      2. 3 ou mais faltas nas últimas 4 aulas
    """
    if not presencas:
        return False, ""

    # Regra 1 — 2 faltas seguidas (verifica as últimas ocorrências)
    seguidas = 0
    max_seguidas = 0
    for p in presencas:
        if not p:
            seguidas += 1
            max_seguidas = max(max_seguidas, seguidas)
        else:
            seguidas = 0

    if max_seguidas >= 2:
        return True, f"{max_seguidas} faltas consecutivas"

    # Regra 2 — 3+ faltas nas últimas 4 aulas
    ultimas4 = presencas[-4:]
    faltas4  = ultimas4.count(False)
    if faltas4 >= 3:
        return True, f"{faltas4} faltas nas últimas {len(ultimas4)} aulas"

    return False, ""

# =============================================================
#  HELPERS DE NAVEGAÇÃO
# =============================================================

def esperar(driver, by, seletor, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((by, seletor))
    )

def esperar_clicavel(driver, by, seletor, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((by, seletor))
    )

# =============================================================
#  LOGIN
# =============================================================

def fazer_login(driver):
    print("[→] Acessando o SUAP...")
    driver.get(f"{SUAP_URL}/accounts/login/")

    esperar(driver, By.ID, "id_username").send_keys(USUARIO)
    driver.find_element(By.ID, "id_password").send_keys(SENHA)
    driver.find_element(By.XPATH, "//input[@type='submit']").click()

    # Confirma login verificando elemento do dashboard
    try:
        esperar(driver, By.ID, "user-tools", timeout=10)
        print("[✓] Login realizado com sucesso.")
    except TimeoutException:
        raise RuntimeError("Falha no login. Verifique usuário e senha.")

# =============================================================
#  COLETAR DIÁRIOS DE CLASSE
# =============================================================

def coletar_diarios(driver) -> list[dict]:
    """
    Acessa a listagem de diários de classe do coordenador/pedagogo
    e retorna uma lista com {id, disciplina, turma, url}.
    """
    print("[→] Buscando diários de classe...")

    # URL da listagem de diários (perfil coordenação)
    params = ""
    if ANO_LETIVO:
        params += f"?ano_letivo={ANO_LETIVO}"
    if PERIODO_LETIVO:
        sep = "&" if params else "?"
        params += f"{sep}periodo_letivo={PERIODO_LETIVO}"

    driver.get(f"{SUAP_URL}/edu/meu_diario/{params}")
    time.sleep(2)

    diarios = []
    try:
        linhas = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
        for linha in linhas:
            colunas = linha.find_elements(By.TAG_NAME, "td")
            if not colunas:
                continue
            try:
                link = linha.find_element(By.CSS_SELECTOR, "a")
                href = link.get_attribute("href")
                texto = [c.text.strip() for c in colunas]
                diarios.append({
                    "url":        href,
                    "disciplina": texto[1] if len(texto) > 1 else "—",
                    "turma":      texto[2] if len(texto) > 2 else "—",
                })
            except NoSuchElementException:
                continue
    except Exception as e:
        print(f"[!] Erro ao listar diários: {e}")

    print(f"[✓] {len(diarios)} diários encontrados.")
    return diarios

# =============================================================
#  COLETAR FREQUÊNCIA DE UM DIÁRIO
# =============================================================

def coletar_frequencia(driver, diario: dict) -> list[dict]:
    """
    Acessa a página do diário e extrai a frequência de cada aluno.
    Retorna lista de {matricula, nome, presencas, total_faltas, alerta, motivo}.
    """
    driver.get(diario["url"])
    time.sleep(1.5)

    alunos = []

    # Tenta localizar a tabela de frequência
    try:
        tabela = driver.find_element(By.CSS_SELECTOR, "table.table-frequencia, #frequencia table, table")
    except NoSuchElementException:
        print(f"  [!] Tabela de frequência não encontrada em: {diario['url']}")
        return []

    cabecalho = tabela.find_elements(By.CSS_SELECTOR, "thead th")
    # Identifica colunas que representam aulas (geralmente datas ou números)
    indices_aulas = []
    for i, th in enumerate(cabecalho):
        txt = th.text.strip()
        if re.match(r"\d{2}/\d{2}", txt) or re.match(r"^\d+$", txt):
            indices_aulas.append(i)

    linhas = tabela.find_elements(By.CSS_SELECTOR, "tbody tr")
    for linha in linhas:
        cols = linha.find_elements(By.TAG_NAME, "td")
        if len(cols) < 3:
            continue

        nome      = cols[1].text.strip() if len(cols) > 1 else "—"
        matricula = cols[0].text.strip()

        # Lê presença/falta em cada aula identificada
        presencas = []
        for idx in indices_aulas:
            if idx < len(cols):
                celula = cols[idx].text.strip().upper()
                # P / presente = True; F / falta = False
                if celula in ("P", "1", "✓"):
                    presencas.append(True)
                elif celula in ("F", "0", "✗", "-"):
                    presencas.append(False)
                # Células vazias (aula não registrada) são ignoradas

        total_faltas = presencas.count(False)
        alerta, motivo = verificar_alerta(presencas)

        alunos.append({
            "matricula":    matricula,
            "nome":         nome,
            "disciplina":   diario["disciplina"],
            "turma":        diario["turma"],
            "total_faltas": total_faltas,
            "total_aulas":  len(presencas),
            "presencas":    presencas,
            "alerta":       alerta,
            "motivo":       motivo,
            "url_diario":   diario["url"],
        })

    return alunos

# =============================================================
#  ABRIR CHAMADO NO SUAP
# =============================================================

def abrir_chamado(driver, aluno: dict):
    """
    Abre um chamado de acompanhamento pedagógico no SUAP para o aluno.
    Ajuste o caminho de menu / endpoint conforme a configuração do seu SUAP.
    """
    print(f"  [→] Abrindo chamado para {aluno['nome']} ({aluno['matricula']})...")

    try:
        # Navega para a tela de novo chamado (ajuste a URL se necessário)
        driver.get(f"{SUAP_URL}/centralservicos/ticket/add/")
        time.sleep(1)

        # Preenche assunto
        assunto = (
            f"Acompanhamento de Faltas — {aluno['nome']} "
            f"| {aluno['disciplina']} ({aluno['turma']})"
        )
        campo_assunto = esperar(driver, By.ID, "id_assunto", timeout=8)
        campo_assunto.clear()
        campo_assunto.send_keys(assunto)

        # Preenche descrição
        descricao = (
            f"Aluno(a): {aluno['nome']}\n"
            f"Matrícula: {aluno['matricula']}\n"
            f"Disciplina: {aluno['disciplina']} — Turma: {aluno['turma']}\n"
            f"Total de faltas: {aluno['total_faltas']} / {aluno['total_aulas']} aulas\n"
            f"Motivo do alerta: {aluno['motivo']}\n\n"
            f"Este chamado foi gerado automaticamente pelo script de monitoramento de frequência.\n"
            f"Acesse o diário em: {aluno['url_diario']}"
        )
        campo_desc = driver.find_element(By.ID, "id_descricao")
        campo_desc.clear()
        campo_desc.send_keys(descricao)

        # Submete o formulário
        driver.find_element(By.CSS_SELECTOR, "input[type='submit'], button[type='submit']").click()
        time.sleep(1)
        print(f"  [✓] Chamado aberto.")

    except Exception as e:
        print(f"  [!] Não foi possível abrir o chamado: {e}")
        print(f"      Verifique o caminho do formulário de chamados no SUAP.")

# =============================================================
#  GERAR RELATÓRIO EXCEL
# =============================================================

def gerar_excel(registros_alerta: list[dict], todos_registros: list[dict]):
    wb = openpyxl.Workbook()

    # ---- Estilos ----
    header_font  = Font(bold=True, color="FFFFFF", size=11)
    alerta_fill  = PatternFill("solid", fgColor="FF4444")
    header_fill  = PatternFill("solid", fgColor="1F4E79")
    alt_fill     = PatternFill("solid", fgColor="D6E4F0")
    center       = Alignment(horizontal="center", vertical="center")
    thin         = Side(style="thin", color="CCCCCC")
    borda        = Border(left=thin, right=thin, top=thin, bottom=thin)

    def estilizar_cabecalho(ws, colunas):
        ws.append(colunas)
        for cell in ws[1]:
            cell.font      = header_font
            cell.fill      = header_fill
            cell.alignment = center
            cell.border    = borda

    # ---- Aba 1: Alertas ----
    ws1 = wb.active
    ws1.title = "⚠ Alertas"
    cols1 = ["Matrícula", "Nome", "Disciplina", "Turma",
             "Total Faltas", "Total Aulas", "% Faltas", "Motivo do Alerta"]
    estilizar_cabecalho(ws1, cols1)

    for i, r in enumerate(registros_alerta, start=2):
        pct = round(r["total_faltas"] / r["total_aulas"] * 100, 1) if r["total_aulas"] else 0
        ws1.append([
            r["matricula"], r["nome"], r["disciplina"], r["turma"],
            r["total_faltas"], r["total_aulas"], f"{pct}%", r["motivo"]
        ])
        fill = alerta_fill if i % 2 == 0 else PatternFill("solid", fgColor="FFB3B3")
        for cell in ws1[i]:
            cell.fill      = fill
            cell.alignment = center
            cell.border    = borda

    ws1.column_dimensions["B"].width = 35
    ws1.column_dimensions["C"].width = 40
    for col in ["A","D","E","F","G","H"]:
        ws1.column_dimensions[col].width = 18

    # ---- Aba 2: Todos os alunos ----
    ws2 = wb.create_sheet("Todos os Alunos")
    cols2 = ["Matrícula", "Nome", "Disciplina", "Turma",
             "Total Faltas", "Total Aulas", "% Faltas", "Situação"]
    estilizar_cabecalho(ws2, cols2)

    for i, r in enumerate(todos_registros, start=2):
        pct = round(r["total_faltas"] / r["total_aulas"] * 100, 1) if r["total_aulas"] else 0
        situacao = "⚠ ALERTA" if r["alerta"] else "OK"
        ws2.append([
            r["matricula"], r["nome"], r["disciplina"], r["turma"],
            r["total_faltas"], r["total_aulas"], f"{pct}%", situacao
        ])
        row_fill = alerta_fill if r["alerta"] else (alt_fill if i % 2 == 0 else PatternFill())
        for cell in ws2[i]:
            cell.fill      = row_fill
            cell.alignment = center
            cell.border    = borda

    ws2.column_dimensions["B"].width = 35
    ws2.column_dimensions["C"].width = 40
    for col in ["A","D","E","F","G","H"]:
        ws2.column_dimensions[col].width = 18

    # ---- Aba 3: Resumo ----
    ws3 = wb.create_sheet("Resumo")
    ws3.append(["Gerado em", datetime.now().strftime("%d/%m/%Y %H:%M")])
    ws3.append(["Total de alunos verificados", len(todos_registros)])
    ws3.append(["Alunos em alerta", len(registros_alerta)])
    ws3.append(["Chamados abertos", len(registros_alerta) if ABRIR_CHAMADOS else 0])

    wb.save(ARQUIVO_EXCEL)
    print(f"[✓] Relatório salvo em: {ARQUIVO_EXCEL}")

# =============================================================
#  MAIN
# =============================================================

def main():
    print("=" * 55)
    print("  SUAP — Automação de Monitoramento de Faltas")
    print("=" * 55)

    # Configura o Chrome
    opcoes = webdriver.ChromeOptions()
    if HEADLESS:
        opcoes.add_argument("--headless=new")
    opcoes.add_argument("--no-sandbox")
    opcoes.add_argument("--disable-dev-shm-usage")
    opcoes.add_argument("--window-size=1366,768")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=opcoes,
    )

    todos_registros   = []
    registros_alerta  = []

    try:
        fazer_login(driver)

        diarios = coletar_diarios(driver)
        if not diarios:
            print("[!] Nenhum diário encontrado. Encerrando.")
            return

        for idx, diario in enumerate(diarios, 1):
            print(f"\n[{idx}/{len(diarios)}] Disciplina: {diario['disciplina']} | Turma: {diario['turma']}")
            alunos = coletar_frequencia(driver, diario)

            for aluno in alunos:
                todos_registros.append(aluno)
                if aluno["alerta"]:
                    registros_alerta.append(aluno)
                    print(f"  ⚠  {aluno['nome']} — {aluno['motivo']}")

                    if ABRIR_CHAMADOS:
                        abrir_chamado(driver, aluno)

        print(f"\n{'='*55}")
        print(f"  Total verificado : {len(todos_registros)} alunos")
        print(f"  Em alerta        : {len(registros_alerta)} alunos")
        print(f"{'='*55}")

        gerar_excel(registros_alerta, todos_registros)

    finally:
        driver.quit()

if __name__ == "__main__":
    main()

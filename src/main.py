import argparse
import re
import sys
import pdfplumber

from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ============================================================
# CONFIGURAÇÃO
# ============================================================

NOME_ABA = "Faltas"

CELULA_INICIAL = "A1"

CARGA_HORARIA_PADRAO = 8


PADRAO_ARQUIVO = re.compile(
    r"^FALTAS\s+\d+\s+(\d{4})\.pdf$",
    re.IGNORECASE
)


PADRAO_CODIGO_VERBA = re.compile(
    r"Lançamento::\s*(\d+)\s*-\s*(.+)",
    re.IGNORECASE
)


PADRAO_LINHA_619 = re.compile(
    r"^"
    r"(?P<mes_folha>\d{2}-\d{2})\s+"
    r"(?P<codigo>\d+)\s+"
    r"(?P<funcionario>.+?)\s+"
    r"(?P<admissao>\d{2}/\d{2}/\d{4})\s+"
    r"(?:(?P<base>[\d.,]+)\s+)?"
    r"(?P<quantidade>[\d.,]+)\s+"
    r"(?P<valor>[\d.,]+)"
    r"$"
)


PADRAO_LINHA_682 = re.compile(
    r"^"
    r"(?P<mes_folha>\d{2}-\d{2})\s+"
    r"(?P<codigo>\d{6})\s+"
    r"(?P<funcionario>.+?)\s+"
    r"(?P<admissao>\d{2}/\d{2}/\d{4})\s+"
    r"(?:(?P<base>[\d.,]+)\s+)?"
    r"(?P<quantidade>[\d.,]+)\s+"
    r"(?P<valor>[\d.,]+)"
    r"$"
)


NOMES_MESES = {
    1: "jan",
    2: "fev",
    3: "mar",
    4: "abr",
    5: "mai",
    6: "jun",
    7: "jul",
    8: "ago",
    9: "set",
    10: "out",
    11: "nov",
    12: "dez",
}


# ============================================================
# UTILITÁRIOS
# ============================================================

def normalizar_numero(valor):
    """
    Converte número brasileiro para float.

    1.234,56 -> 1234.56
    146,60   -> 146.60
    """

    valor = valor.strip()

    valor = valor.replace(".", "")
    valor = valor.replace(",", ".")

    try:
        return float(valor)

    except ValueError:
        return None


def extrair_ano_do_arquivo(caminho):

    match = PADRAO_ARQUIVO.match(caminho.name)

    if not match:
        return None

    return int(match.group(1))


def converter_mes(mes_folha, ano_relatorio):
    """
    Para a verba 00619:

    01-11 -> dezembro do ano anterior
    02-11 -> janeiro do ano
    03-11 -> fevereiro
    04-11 -> março
    ...
    12-11 -> novembro
    """

    mes_folha = int(mes_folha)

    if mes_folha == 1:
        return 12, ano_relatorio - 1

    return mes_folha - 1, ano_relatorio


# ============================================================
# PDF
# ============================================================

def extrair_texto_pdf(caminho):

    textos = []

    with pdfplumber.open(caminho) as pdf:

        print(
            f"  Páginas: {len(pdf.pages)}"
        )

        for numero, pagina in enumerate(
            pdf.pages,
            start=1
        ):

            texto = pagina.extract_text()

            if texto:

                textos.append(texto)

                print(
                    f"  Página {numero}: "
                    f"{len(texto)} caracteres"
                )

    return "\n".join(textos)


# ============================================================
# VERBA
# ============================================================

def identificar_verba(texto):

    for linha in texto.splitlines():

        linha = linha.strip()

        match = PADRAO_CODIGO_VERBA.search(linha)

        if match:

            codigo = match.group(1).strip()
            descricao = match.group(2).strip()

            return codigo, descricao

    return None, None


# ============================================================
# PARSER 00619
# ============================================================

def extrair_horas_619(texto, ano_relatorio):

    resultados = []

    for linha in texto.splitlines():

        linha = linha.strip()

        if not linha:
            continue

        match = PADRAO_LINHA_619.match(linha)

        if not match:
            continue

        mes_folha = match.group(
            "mes_folha"
        )

        funcionario = match.group(
            "funcionario"
        ).strip()

        quantidade_texto = match.group(
            "quantidade"
        )

        quantidade = normalizar_numero(
            quantidade_texto
        )

        if quantidade is None:
            continue

        mes, ano = converter_mes(
            mes_folha[:2],
            ano_relatorio
        )

        resultados.append({
            "matricula": match.group("codigo").strip(),
            "funcionario": funcionario,
            "ano": ano,
            "mes": mes,
            "horas": quantidade,
            "mes_folha": mes_folha,
        })

    return resultados


# ============================================================
# PARSER 00682
# ============================================================

def extrair_dias_682(texto, ano_relatorio):

    resultados = []

    for linha in texto.splitlines():

        linha = linha.strip()

        if not linha:
            continue

        match = PADRAO_LINHA_682.match(linha)

        if not match:
            continue

        funcionario = match.group(
            "funcionario"
        ).strip()

        mes_folha = match.group(
            "mes_folha"
        )

        # Converter mês e ano da folha para mês e ano de referência
        mes, ano = converter_mes(
            mes_folha[:2],
            ano_relatorio
        )

        quantidade = normalizar_numero(
            match.group("quantidade")
        )

        valor = normalizar_numero(
            match.group("valor")
        )

        resultados.append({
            "matricula": match.group("codigo").strip(),
            "funcionario": funcionario,
            "ano": ano,
            "mes": mes,
            "quantidade": quantidade,
            "valor": valor,
            "mes_folha": mes_folha,
        })

    return resultados


# ============================================================
# PROCESSAR PDF
# ============================================================

def processar_pdf(caminho, dados_horas, dados_dias):

    print()
    print("=" * 80)
    print(
        f"ARQUIVO: {caminho.name}"
    )
    print("=" * 80)

    ano_relatorio = extrair_ano_do_arquivo(
        caminho
    )

    if ano_relatorio is None:

        print(
            "[IGNORADO] Nome fora do padrão: "
            f"{caminho.name}"
        )

        return

    print(
        f"Ano do relatório: {ano_relatorio}"
    )

    print()
    print("Extraindo texto...")

    try:

        texto = extrair_texto_pdf(caminho)

    except Exception as erro:

        print(
            f"[ERRO] Falha ao ler PDF: {erro}"
        )

        return

    if not texto.strip():

        print(
            "[ERRO] Nenhum texto encontrado."
        )

        return

    codigo_verba, descricao = identificar_verba(
        texto
    )

    print(
        f"Verba: "
        f"{codigo_verba or 'não identificada'}"
    )

    print(
        f"Descrição: "
        f"{descricao or 'não identificada'}"
    )

    # --------------------------------------------------------
    # 00619 - HORAS / FALTAS
    # --------------------------------------------------------

    if codigo_verba == "00619":

        resultados = extrair_horas_619(
            texto,
            ano_relatorio
        )

        print(
            "Lançamentos de horas encontrados: "
            f"{len(resultados)}"
        )

        for item in resultados:

            print(
                f"  {item['funcionario']} | "
                f"{item['mes']:02d}/{item['ano']} | "
                f"{item['horas']:.2f} horas | "
                f"{item['mes_folha']}"
            )

            funcionario = item["funcionario"]
            matricula = item["matricula"]
            chave = (matricula, funcionario)
            ano = item["ano"]
            mes = item["mes"]
            horas = item["horas"]

            if chave not in dados_horas:

                dados_horas[chave] = {}

            if ano not in dados_horas[chave]:

                dados_horas[
                    chave
                ][ano] = {}

            if mes not in dados_horas[
                chave
            ][ano]:

                dados_horas[
                    chave
                ][ano][mes] = 0

            dados_horas[
                chave
            ][ano][mes] += horas

    # --------------------------------------------------------
    # 00682 - DIAS / FALTAS
    # --------------------------------------------------------

    elif codigo_verba == "00682":
        dados = extrair_dias_682(texto, ano_relatorio)

        print(
            f"  Registros encontrados: {len(dados)}"
        )

        for registro in dados:
            
            funcionario = registro["funcionario"]
            matricula = registro["matricula"]
            chave = (matricula, funcionario)

            ano = registro["ano"]
            mes = registro["mes"]

            quantidade = registro["quantidade"]

            if quantidade is None:
                continue

            if chave not in dados_dias:
                dados_dias[chave] = {}

            if ano not in dados_dias[chave]:
                dados_dias[chave][ano] = {}

            if mes not in dados_dias[chave][ano]:
                dados_dias[chave][ano][mes] = 0

            dados_dias[chave][ano][mes] += quantidade

    print("  Dias armazenados:")

    for (matricula, funcionario), anos in dados_dias.items():
        for ano, meses in anos.items():
            for mes, quantidade in meses.items():
                print(
                    f"    {matricula} | {funcionario} | "
                    f"{ano} | "
                    f"{NOMES_MESES.get(mes, mes)} | "
                    f"{quantidade}"
                )
    else:

        print(
            "[AVISO] Verba desconhecida. "
            "Nenhum lançamento feito."
        )


# ============================================================
# EXCEL
# ============================================================

def criar_excel(dados_horas, dados_dias, caminho_saida):

    wb = Workbook()
    ws = wb.active
    # Recalcula fórmulas ao abrir para refletir alterações nas cargas individuais.
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    ws.title = NOME_ABA
    # ========================================================
    # CORES
    # ========================================================

    COR_PRINCIPAL = "1F4E78"       # Azul escuro
    COR_SECUNDARIA = "5B9BD5"     # Azul médio
    COR_MESES = "D9EAF7"           # Azul claro
    COR_ANO = "5B9BD5"
    COR_FUNDO = "F7F9FC"           # Fundo muito claro
    COR_FUNDO_PADRAO = "F2F2F2"
    COR_BORDA = "D9E1F2"
    COR_TEXTO = "1F2937"
    COR_BRANCO = "FFFFFF"

    # ========================================================
    # PREENCHIMENTOS
    # ========================================================

    preenchimento_principal = PatternFill(
        fill_type="solid",
        fgColor=COR_PRINCIPAL
    )

    preenchimento_secundario = PatternFill(
        fill_type="solid",
        fgColor=COR_SECUNDARIA
    )

    preenchimento_meses = PatternFill(
        fill_type="solid",
        fgColor=COR_MESES
    )

    preenchimento_fundo = PatternFill(
        fill_type="solid",
        fgColor=COR_FUNDO
    )

    preenchimento_padrao = PatternFill(
        fill_type="solid",
        fgColor=COR_FUNDO_PADRAO
    )

    # ========================================================
    # FONTES
    # ========================================================

    fonte_titulo = Font(
        color=COR_BRANCO,
        bold=True,
        size=11
    )

    fonte_mes = Font(
        color=COR_PRINCIPAL,
        bold=True,
        size=10
    )

    fonte_ano = Font(
        color=COR_BRANCO,
        bold=True,
        size=10
    )

    fonte_funcionario = Font(
        color=COR_BRANCO,
        bold=True,
        size=11
    )

    fonte_normal = Font(
        color=COR_TEXTO,
        size=10
    )

    fonte_carga = Font(
        color=COR_PRINCIPAL,
        bold=True,
        size=10
    )

    # ========================================================
    # ALINHAMENTOS
    # ========================================================

    alinhamento_centro = Alignment(
        horizontal="center",
        vertical="center"
    )

    alinhamento_esquerda = Alignment(
        horizontal="left",
        vertical="center"
    )

    alinhamento_direita = Alignment(
        horizontal="right",
        vertical="center"
    )

    # ========================================================
    # BORDAS
    # ========================================================

    borda_fina = Border(
        left=Side(style="thin", color=COR_BORDA),
        right=Side(style="thin", color=COR_BORDA),
        top=Side(style="thin", color=COR_BORDA),
        bottom=Side(style="thin", color=COR_BORDA)
    )

    # ========================================================
    # CONFIGURAÇÃO DAS TABELAS
    # ========================================================

    COLUNA_INICIAL_BRUTA = 1       # A
    COLUNA_INICIAL_CALCULADA = 17  # Q

    # ========================================================
    # LARGURA DAS COLUNAS
    # ========================================================

    # Tabela 1

    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 10

    # Meses A:O
    for coluna in range(4, 16):

        letra = ws.cell(
            row=1,
            column=coluna
        ).column_letter

        ws.column_dimensions[letra].width = 6

    # Espaço entre tabelas
    ws.column_dimensions["P"].width = 3

    # Meses Q:AB
    for coluna in range(18, 30):

        letra = ws.cell(
            row=1,
            column=coluna
        ).column_letter

        ws.column_dimensions[letra].width = 6

    # ========================================================
    # POSIÇÃO INICIAL
    # ========================================================

    # Carga horária padrão compartilhada por todas as tabelas.
    ws["B1"] = "Carga horaria padrao"
    ws["C1"] = CARGA_HORARIA_PADRAO
    for celula in (ws["B1"], ws["C1"]):
        celula.fill = preenchimento_principal
        celula.font = fonte_titulo
        celula.alignment = alinhamento_centro
        celula.border = borda_fina

    linha = 3

    # ========================================================
    # TODOS OS FUNCIONÁRIOS
    # ========================================================

    # Uma tabela por matrícula, com os dados consolidados de todos os nomes.
    funcionarios_por_matricula = {}
    for origem in (dados_horas, dados_dias):
        for (matricula, funcionario), anos_funcionario in origem.items():
            grupo = funcionarios_por_matricula.setdefault(
                matricula, {"nomes": set(), "horas": {}, "dias": {}}
            )
            grupo["nomes"].add(funcionario)
            destino = grupo["horas"] if origem is dados_horas else grupo["dias"]
            for ano, meses in anos_funcionario.items():
                destino.setdefault(ano, {})
                for mes, valor in meses.items():
                    destino[ano][mes] = destino[ano].get(mes, 0) + valor

    funcionarios = sorted(funcionarios_por_matricula)
    linhas_tabelas_faltas = []

    # ========================================================
    # FUNCIONÁRIOS
    # ========================================================

    for chave_funcionario in funcionarios:

        matricula = chave_funcionario
        grupo = funcionarios_por_matricula[matricula]
        nomes_funcionario = sorted(grupo["nomes"])
        funcionario = nomes_funcionario[0] if nomes_funcionario else ""
        dados_funcionario = grupo["horas"]
        dados_dias_funcionario = grupo["dias"]

        anos = sorted(
            set(dados_funcionario.keys()) |
            set(dados_dias_funcionario.keys()),
            reverse=True
        )

        # Matrícula e cabeçalho ficam na primeira linha; o nome fica logo abaixo.
        linha_matricula = linha
        celula_matricula = ws.cell(
            row=linha,
            column=COLUNA_INICIAL_BRUTA,
            value=str(matricula)
        )
        celula_matricula.fill = preenchimento_principal
        celula_matricula.font = fonte_funcionario
        celula_matricula.alignment = alinhamento_esquerda
        celula_matricula.border = borda_fina

        celulas_funcionario = []
        for indice_nome, nome in enumerate(nomes_funcionario, start=1):
            celula_funcionario = ws.cell(
                row=linha + indice_nome,
                column=COLUNA_INICIAL_BRUTA,
                value=nome
            )
            celula_funcionario.fill = preenchimento_principal
            celula_funcionario.font = fonte_funcionario
            celula_funcionario.alignment = alinhamento_esquerda
            celula_funcionario.border = borda_fina
            celulas_funcionario.append(celula_funcionario)
        ws.row_dimensions[linha].height = 20
        for indice_nome in range(1, len(nomes_funcionario) + 1):
            ws.row_dimensions[linha + indice_nome].height = 20
        # ====================================================
        # TABELA 1 - HORAS BRUTAS
        # ====================================================

        coluna_inicial = COLUNA_INICIAL_BRUTA

        linha_cabecalho_bruto = linha

        # ----------------------------------------------------
        # FUNCIONÁRIO
        # ----------------------------------------------------

        celula = ws.cell(row=linha, column=coluna_inicial)
        celula.fill = preenchimento_principal
        celula.font = fonte_funcionario
        celula.alignment = alinhamento_esquerda
        celula.border = borda_fina

        # ----------------------------------------------------
        # CARGA HORÁRIA
        # ----------------------------------------------------

        celula = ws.cell(
            row=linha,
            column=coluna_inicial + 1,
            value="Carga horária"
        )

        celula.fill = preenchimento_principal
        celula.font = fonte_titulo
        celula.alignment = alinhamento_centro
        celula.border = borda_fina

        # ----------------------------------------------------
        # VALOR DA CARGA
        # ----------------------------------------------------

        celula = ws.cell(
            row=linha,
            column=coluna_inicial + 2,
            value="=$C$1"
        )

        celula.fill = preenchimento_principal
        celula.font = fonte_funcionario
        celula.alignment = alinhamento_centro
        celula.border = borda_fina

        # Altura do cabeçalho
        ws.row_dimensions[linha].height = 20

        # ----------------------------------------------------
        # MESES
        # ----------------------------------------------------

        for mes in range(1, 13):

            coluna = (
                coluna_inicial
                + 3
                + (mes - 1)
            )

            celula = ws.cell(
                row=linha,
                column=coluna,
                value=NOMES_MESES[mes]
            )

            celula.fill = preenchimento_meses
            celula.font = fonte_mes
            celula.alignment = alinhamento_centro
            celula.border = borda_fina

        # ----------------------------------------------------
        # PRÓXIMA LINHA
        # ----------------------------------------------------

        # O nome e o primeiro ano ficam juntos na linha seguinte ao cabeçalho.
        linha += 1

        linha_inicial_bruta = linha

        # ====================================================
        # ANOS + HORAS
        # ====================================================

        for ano in anos:

            # ------------------------------------------------
            # ANO
            # ------------------------------------------------

            celula_ano = ws.cell(
                row=linha,
                column=coluna_inicial + 2,
                value=ano
            )

            celula_ano.fill = preenchimento_secundario
            celula_ano.font = fonte_ano
            celula_ano.alignment = alinhamento_centro
            celula_ano.border = borda_fina

            # ------------------------------------------------
            # CARGA / FUNCIONÁRIO
            # ------------------------------------------------

            for coluna in range(
                coluna_inicial,
                coluna_inicial + 2
            ):

                celula = ws.cell(
                    row=linha,
                    column=coluna
                )

                celula.fill = preenchimento_fundo
                celula.border = borda_fina

            # ------------------------------------------------
            # MESES
            # ------------------------------------------------

            for mes in range(1, 13):

                horas = (
                    dados_funcionario
                    .get(ano, {})
                    .get(mes)
                )

                coluna = (
                    coluna_inicial
                    + 3
                    + (mes - 1)
                )

                celula = ws.cell(
                    row=linha,
                    column=coluna,
                    value=horas
                )

                celula.alignment = alinhamento_centro
                celula.border = borda_fina
                celula.font = fonte_normal

                if horas is not None:

                    celula.number_format = "0.00"

            ws.row_dimensions[linha].height = 20

            linha += 1

        # O nome ocupa a primeira linha dos anos e precisa manter o fundo da matrícula.
        for celula_funcionario in celulas_funcionario:
            celula_funcionario.fill = preenchimento_principal

        # ====================================================
        # TABELA 2 - HORAS / CARGA HORÁRIA
        # ====================================================

        coluna_inicial = COLUNA_INICIAL_CALCULADA

        # ----------------------------------------------------
        # TÍTULO DA TABELA CALCULADA
        # ----------------------------------------------------

        celula = ws.cell(
            row=linha_matricula,
            column=coluna_inicial,
            value="Resultado"
        )

        celula.fill = preenchimento_principal
        celula.font = fonte_titulo
        celula.alignment = alinhamento_centro
        celula.border = borda_fina

        # ----------------------------------------------------
        # CÉLULA S
        # ----------------------------------------------------

        celula = ws.cell(
            row=linha_matricula,
            column=coluna_inicial + 2,
            value="Ano"
        )

        celula.fill = preenchimento_principal
        celula.font = fonte_titulo
        celula.alignment = alinhamento_centro
        celula.border = borda_fina

        # ----------------------------------------------------
        # MESES
        # ----------------------------------------------------

        for mes in range(1, 13):

            coluna = (
                coluna_inicial
                + 1
                + (mes - 1)
            )

            celula = ws.cell(
                row=linha_matricula,
                column=coluna,
                value=NOMES_MESES[mes]
            )

            celula.fill = preenchimento_meses
            celula.font = fonte_mes
            celula.alignment = alinhamento_centro
            celula.border = borda_fina

        # ====================================================
        # ANOS CALCULADOS
        # ====================================================

        linha_calculada = linha_inicial_bruta

        for indice, ano in enumerate(anos):

            # ------------------------------------------------
            # ANO
            # ------------------------------------------------

            celula_ano = ws.cell(
                row=linha_calculada,
                column=coluna_inicial,
                value=ano
            )

            celula_ano.fill = preenchimento_secundario
            celula_ano.font = fonte_ano
            celula_ano.alignment = alinhamento_centro
            celula_ano.border = borda_fina

            # ------------------------------------------------
            # LINHA CORRESPONDENTE
            # ------------------------------------------------

            linha_bruta = (
                linha_inicial_bruta
                + indice
            )

            # ------------------------------------------------
            # MESES
            # ------------------------------------------------

            for mes in range(1, 13):

                coluna_calculada = (
                    coluna_inicial
                    + 1
                    + (mes - 1)
                )

                coluna_bruta = (
                    COLUNA_INICIAL_BRUTA
                    + 3
                    + (mes - 1)
                )

                # ------------------------------------------------
                # LETRA DA COLUNA BRUTA
                # ------------------------------------------------

                coluna_bruta_letra = ws.cell(
                    row=1,
                    column=coluna_bruta
                ).column_letter

                # ------------------------------------------------
                # LETRA DA CARGA HORÁRIA
                # ------------------------------------------------

                # ------------------------------------------------
                # DIAS 00682
                # ------------------------------------------------

                dias = (
                    dados_dias_funcionario
                    .get(ano, {})
                    .get(mes, 0)
                )

                # ------------------------------------------------
                # CÉLULA DAS HORAS
                # ------------------------------------------------

                horas_brutas = (
                    f"{coluna_bruta_letra}"
                    f"{linha_bruta}"
                )

                referencia_carga_horaria = f"$C${linha_matricula}"

                # ------------------------------------------------
                # FÓRMULA
                # ------------------------------------------------

                if dias:

                    formula = (
                        f'=IF({horas_brutas}="",'
                        f'{dias},'
                        f'TRUNC({horas_brutas}/{referencia_carga_horaria})'
                        f'+{dias})'
                    )

                else:

                    formula = (
                        f'=IF({horas_brutas}="",'
                        f'"",'
                        f'TRUNC({horas_brutas}/{referencia_carga_horaria})'
                        f')'
                    )

                # ------------------------------------------------
                # CÉLULA CALCULADA
                # ------------------------------------------------

                celula = ws.cell(
                    row=linha_calculada,
                    column=coluna_calculada,
                    value=formula
                )

                celula.alignment = alinhamento_centro
                celula.border = borda_fina
                celula.font = fonte_normal
                celula.number_format = "0"

            ws.row_dimensions[linha_calculada].height = 20

            linha_calculada += 1

        # Reserve espaço para todos os nomes, mesmo se houver mais nomes que anos.
        linha = max(linha, linha_matricula + len(nomes_funcionario) + 1)

        # Guarda as áreas das tabelas para que o cinza de fundo não seja
        # aplicado às células vazias que fazem parte delas.
        linhas_tabelas_faltas.append((linha_matricula, linha - 1))

        # ====================================================
        # SEPARAÇÃO ENTRE FUNCIONÁRIOS
        # ====================================================

        linha += 1

    # ========================================================
    # SALVAR
    # ========================================================

    # Aplica o cinza ao espaço fora das tabelas e das células informativas.
    # As células da tabela são identificadas pelas bordas; as que têm dados
    # preservam seus preenchimentos definidos acima.
    for linha_celulas in ws.iter_rows(
        min_row=1,
        max_row=250,
        min_col=1,
        max_col=33
    ):
        for celula in linha_celulas:
            tem_borda = any(
                getattr(celula.border, lado).style is not None
                for lado in ("left", "right", "top", "bottom")
            )
            esta_em_tabela = (
                1 <= celula.column <= 15 or 17 <= celula.column <= 29
            ) and any(
                linha_inicio <= celula.row <= linha_fim
                for linha_inicio, linha_fim in linhas_tabelas_faltas
            )
            if celula.value is None and not tem_borda and not esta_em_tabela:
                celula.fill = preenchimento_padrao

    try:

        wb.save(caminho_saida)

    except Exception as erro:

        print(
            f"[ERRO] Não foi possível salvar "
            f"o Excel: {erro}"
        )

        return False

    return True


# ============================================================
# MAIN
# ============================================================

def main():

    parser = argparse.ArgumentParser(
        description="Processa PDFs de faltas e gera uma planilha Excel."
    )
    parser.add_argument(
        "folder",
        help="Pasta que contém os arquivos PDF.",
    )
    parser.add_argument(
        "--pasta",
        dest="pasta_saida",
        help="Pasta onde o Excel será salvo. Por padrão, usa a pasta dos PDFs.",
    )
    argumentos = parser.parse_args()

    pasta = Path(argumentos.folder)

    if not pasta.exists():

        print(
            f"Pasta não encontrada: {pasta}"
        )

        sys.exit(1)

    if not pasta.is_dir():

        print(
            f"O caminho não é uma pasta: {pasta}"
        )

        sys.exit(1)

    arquivos_pdf = sorted(
        pasta.glob("*.pdf")
    )

    if not arquivos_pdf:

        print(
            "Nenhum PDF encontrado."
        )

        sys.exit(0)

    print()
    print("=" * 80)
    print("PROCESSAMENTO DE FALTAS")
    print("=" * 80)

    print(
        f"Pasta: {pasta}"
    )

    print(
        f"PDFs encontrados: "
        f"{len(arquivos_pdf)}"
    )

    dados_horas = {}
    dados_dias = {}

    for caminho_pdf in arquivos_pdf:
        processar_pdf(
            caminho_pdf,
            dados_horas,
            dados_dias
        )

    # ========================================================
    # RESUMO
    # ========================================================

    print()
    print("=" * 80)
    print("RESUMO DAS HORAS")
    print("=" * 80)

    total = 0

    for chave_funcionario in sorted(dados_horas):

        matricula, funcionario = chave_funcionario

        print()
        print(
            f"FUNCIONÁRIO: {funcionario}"
        )

        for ano in sorted(
            dados_horas[chave_funcionario],
            reverse=True
        ):

            for mes in sorted(
                dados_horas[chave_funcionario][ano]
            ):

                horas = dados_horas[chave_funcionario][ano][mes]

                print(
                    f"  {matricula} | {mes:02d}/{ano}: "
                    f"{horas:.2f} horas"
                )

                total += 1

    print()
    print(
        f"Total de lançamentos de horas: "
        f"{total}"
    )

    # ========================================================
    # EXCEL
    # ========================================================

    if dados_horas or dados_dias:

        pasta_saida = Path(argumentos.pasta_saida) if argumentos.pasta_saida else pasta
        pasta_saida.mkdir(parents=True, exist_ok=True)
        caminho_saida = pasta_saida / "Faltas.xlsx"

        sucesso = criar_excel(
            dados_horas,
            dados_dias,
            caminho_saida
        )

        if sucesso:

            print()
            print("=" * 80)
            print(
                f"Excel criado: "
                f"{caminho_saida}"
            )
            print("=" * 80)

    else:
        print()
        print(
            "Nenhum lançamento de HORAS ou DIAS encontrado."
        )


if __name__ == "__main__":
    main()

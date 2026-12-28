import os
import re
import shutil
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pdfplumber
from openpyxl import load_workbook

# Versão do programa: atualize a cada nova entrega do executável
VERSAO = "2.0.3"


def limpar_nome_arquivo(nome: str) -> str:
    """
    Remove caracteres inválidos para nome de arquivo no Windows/Linux.
    """
    # Remove caracteres proibidos em nomes de arquivo
    nome = re.sub(r'[\\/*?:"<>|]', "", nome)

    # Substitui múltiplos espaços por um único espaço e remove espaços nas pontas
    nome = re.sub(r"\s+", " ", nome).strip()
    return nome


def normalizar_documento(valor: str) -> str:
    """
    Remove qualquer caractere não numérico de CPF/CNPJ.
    """
    # Se o valor for None, retorna string vazia
    if valor is None:
        return ""

    # Mantém apenas dígitos
    return re.sub(r"\D", "", str(valor))


def formatar_documento(documento: str) -> str:
    """
    Formata o documento:
    - CPF: 000.000.000-00
    - CNPJ: mantém como veio, se já estiver formatado
    - CNPJ com 14 dígitos sem máscara: 00.000.000.0000.00
      (seguindo o padrão que aparece nos arquivos)
    """
    # Remove tudo que não for número
    doc = normalizar_documento(documento)

    # Se tiver 11 dígitos, assume CPF
    if len(doc) == 11:
        return f"{doc[0:3]}.{doc[3:6]}.{doc[6:9]}-{doc[9:11]}"

    # Se tiver 14 dígitos, assume CNPJ no formato adotado pelo projeto
    if len(doc) == 14:
        return f"{doc[0:2]}.{doc[2:5]}.{doc[5:8]}.{doc[8:12]}.{doc[12:14]}"

    # Se não bater com CPF/CNPJ esperados, devolve como veio
    return documento.strip()


def carregar_uens_do_excel(caminho_excel: str) -> dict:
    """
    Lê a planilha e cria um mapa:
    CPF/CNPJ -> UEN

    Estrutura esperada:
    Coluna A = CPF/CNPJ
    Coluna C = UEN
    """
    # Carrega a planilha Excel usando os valores calculados das células
    wb = load_workbook(caminho_excel, data_only=True)
    ws = wb.active

    # Dicionário final: documento normalizado -> UEN
    mapa_uens = {}

    # Começa da linha 2, presumindo cabeçalho na linha 1
    for row in range(2, ws.max_row + 1):
        documento = ws.cell(row=row, column=1).value
        uen = ws.cell(row=row, column=3).value

        # Só adiciona se houver documento e UEN preenchidos
        if documento and uen is not None:
            doc_normalizado = normalizar_documento(documento)
            mapa_uens[doc_normalizado] = str(uen).strip()

    return mapa_uens


def extrair_texto_pdf(pdf_path: str) -> str:
    """
    Extrai todo o texto do PDF.
    """
    texto_completo = []

    try:
        # Abre o PDF e percorre página por página
        with pdfplumber.open(pdf_path) as pdf:
            for pagina in pdf.pages:
                texto = pagina.extract_text()

                # Só adiciona se a página tiver texto extraído
                if texto:
                    texto_completo.append(texto)
    except Exception as e:
        # Relança erro com mensagem mais amigável
        raise RuntimeError(f"Erro ao abrir o PDF: {e}")

    # Junta o texto de todas as páginas
    texto = "\n".join(texto_completo)

    # Normaliza quebras de linha
    texto = texto.replace("\r", "\n")
    texto = re.sub(r"\n+", "\n", texto)
    return texto


def extrair_do_nome_arquivo(nome_arquivo: str):
    """
    Extrai documento e nome a partir do nome do arquivo.

    Exemplos aceitos:
    - 006.369.721-19 - MARIA ISABEL.pdf
    - 10.787.957.0001.83 IEG LTDA.pdf
    - 11.158.756.0001.80 CRIMET ... EIRELI - ME.pdf
    """
    # Remove caminho e extensão, ficando apenas com o nome base
    nome_base = os.path.splitext(os.path.basename(nome_arquivo))[0].strip()

    # Lista de padrões aceitos para identificar documento e nome
    padroes = [
        # CPF no começo com separador " - "
        r"^(\d{3}\.\d{3}\.\d{3}-\d{2})\s*-\s*(.+)$",

        # CNPJ no padrão do projeto: 10.787.957.0001.83 NOME
        r"^(\d{2}\.\d{3}\.\d{3}\.\d{4}\.\d{2})\s+(.+)$",

        # CNPJ no formato mais comum: 10.787.957/0001-83 NOME
        r"^(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})\s+(.+)$",
    ]

    # Testa cada padrão até encontrar correspondência
    for padrao in padroes:
        match = re.match(padrao, nome_base, re.IGNORECASE)
        if match:
            documento = match.group(1).strip()
            nome = match.group(2).strip()

            # Normaliza espaços no nome
            nome = re.sub(r"\s+", " ", nome)
            return documento, nome

    # Se nada for encontrado, retorna vazio
    return None, None


def extrair_documento_e_nome_do_texto(texto: str):
    """
    Tenta extrair CPF/CNPJ e Nome/Razão Social do conteúdo do PDF.
    """
    # Separa o texto em linhas não vazias
    linhas = [linha.strip() for linha in texto.split("\n") if linha.strip()]

    # 1) Tentativa por regex em bloco
    # Procura padrões mais estruturados no texto inteiro
    padroes_bloco = [
        r"CPF\s+Nome Completo\s*\n\s*"
        r"(\d{3}\.\d{3}\.\d{3}-\d{2})\s+"
        r"([A-ZÁÀÂÃÉÈÊÍÌÎÓÒÔÕÚÙÛÇa-záàâãéèêíìîóòôõúùûç0-9 ,.&'()/\-]+)",

        r"CNPJ\s+(?:Raz[aã]o Social|Nome Empresarial)\s*\n\s*"
        r"(\d{2}\.\d{3}\.\d{3}(?:[./]\d{4}[.-]\d{2}|\.\d{4}\.\d{2}))\s+"
        r"([A-ZÁÀÂÃÉÈÊÍÌÎÓÒÔÕÚÙÛÇa-záàâãéèêíìîóòôõúùûç0-9 ,.&'()/\-]+)",

        r"(CPF|CNPJ)\s+(?:Nome Completo|Raz[aã]o Social|Nome Empresarial)\s*\n\s*"
        r"(\d{3}\.\d{3}\.\d{3}-\d{2}|\d{2}\.\d{3}\.\d{3}(?:[./]\d{4}[.-]\d{2}|\.\d{4}\.\d{2}))\s+"
        r"([A-ZÁÀÂÃÉÈÊÍÌÎÓÒÔÕÚÙÛÇa-záàâãéèêíìîóòôõúùûç0-9 ,.&'()/\-]+)",
    ]

    for padrao in padroes_bloco:
        match = re.search(padrao, texto, re.IGNORECASE)
        if match:
            # Alguns padrões capturam 2 grupos, outros 3
            if len(match.groups()) == 2:
                documento = match.group(1).strip()
                nome = match.group(2).strip()
            else:
                documento = match.group(2).strip()
                nome = match.group(3).strip()

            # Corta o nome caso comece a "invadir" outros campos do PDF
            nome = re.split(
                r"\n|Natureza do Rendimento|3\. Rendimentos|Rendimentos Tribut[aá]veis|Fonte Pagadora|Benefici[aá]rio",
                nome,
                maxsplit=1,
                flags=re.IGNORECASE
            )[0].strip()

            # Normaliza espaços
            nome = re.sub(r"\s+", " ", nome)
            return documento, nome

    # 2) Tentativa linha a linha
    for i, linha in enumerate(linhas):
        linha_upper = linha.upper()

        # Caso Pessoa Física
        if "CPF" in linha_upper and "NOME COMPLETO" in linha_upper:
            # Procura nas próximas linhas o padrão: CPF + nome
            for j in range(i + 1, min(i + 4, len(linhas))):
                match = re.search(
                    r"(\d{3}\.\d{3}\.\d{3}-\d{2})\s+(.+)",
                    linhas[j],
                    re.IGNORECASE
                )
                if match:
                    documento = match.group(1).strip()
                    nome = match.group(2).strip()

                    # Remove conteúdo adicional após o nome
                    nome = re.split(
                        r"Natureza do Rendimento|3\. Rendimentos|Rendimentos Tribut[aá]veis|Fonte Pagadora|Benefici[aá]rio",
                        nome,
                        maxsplit=1,
                        flags=re.IGNORECASE
                    )[0].strip()

                    nome = re.sub(r"\s+", " ", nome)
                    return documento, nome

        # Caso Pessoa Jurídica
        if "CNPJ" in linha_upper and ("RAZ" in linha_upper or "EMPRESARIAL" in linha_upper):
            # Procura nas próximas linhas o padrão: CNPJ + razão social
            for j in range(i + 1, min(i + 4, len(linhas))):
                match = re.search(
                    r"(\d{2}\.\d{3}\.\d{3}(?:[./]\d{4}[.-]\d{2}|\.\d{4}\.\d{2}))\s+(.+)",
                    linhas[j],
                    re.IGNORECASE
                )
                if match:
                    documento = match.group(1).strip()
                    nome = match.group(2).strip()

                    # Remove conteúdo adicional após o nome
                    nome = re.split(
                        r"Natureza do Rendimento|3\. Rendimentos|Rendimentos Tribut[aá]veis|Fonte Pagadora|Benefici[aá]rio",
                        nome,
                        maxsplit=1,
                        flags=re.IGNORECASE
                    )[0].strip()

                    nome = re.sub(r"\s+", " ", nome)
                    return documento, nome

    # 3) Busca genérica em qualquer linha com documento + nome
    for linha in linhas:
        # Tenta achar CPF seguido de nome
        match_cpf = re.search(r"(\d{3}\.\d{3}\.\d{3}-\d{2})\s+(.+)", linha)
        if match_cpf:
            documento = match_cpf.group(1).strip()
            nome = match_cpf.group(2).strip()

            # Só aceita nomes com tamanho mínimo
            if len(nome) >= 3:
                return documento, re.sub(r"\s+", " ", nome)

        # Tenta achar CNPJ seguido de nome
        match_cnpj = re.search(
            r"(\d{2}\.\d{3}\.\d{3}(?:[./]\d{4}[.-]\d{2}|\.\d{4}\.\d{2}))\s+(.+)",
            linha
        )
        if match_cnpj:
            documento = match_cnpj.group(1).strip()
            nome = match_cnpj.group(2).strip()

            # Só aceita nomes com tamanho mínimo
            if len(nome) >= 3:
                return documento, re.sub(r"\s+", " ", nome)

    # Nada encontrado
    return None, None


def extrair_documento_e_nome(pdf_path: str):
    """
    Estratégia final:
    1. Tenta extrair do conteúdo do PDF
    2. Se falhar, tenta extrair do nome do arquivo
    """
    # Primeiro extrai o texto do PDF
    texto = extrair_texto_pdf(pdf_path)

    # Tenta identificar documento e nome pelo conteúdo
    documento, nome = extrair_documento_e_nome_do_texto(texto)
    if documento and nome:
        return formatar_documento(documento), nome

    # Se falhar, tenta usar o nome do arquivo
    documento, nome = extrair_do_nome_arquivo(pdf_path)
    if documento and nome:
        return formatar_documento(documento), nome

    return None, None


def montar_nome_arquivo(documento: str, nome: str, uen: str = "") -> str:
    """
    Monta o nome final do arquivo.
    """
    # Se houver UEN, inclui no final do nome
    if uen:
        nome_final = f"{documento} - {nome} - {uen}.pdf"
    else:
        nome_final = f"{documento} - {nome}.pdf"

    # Garante que o nome final seja válido para o sistema operacional
    return limpar_nome_arquivo(nome_final)


# ---------------------------------------------------------------------------
# Holerites de 13º salário
#
# O PDF baixado do sistema traz os contracheques de todos os colaboradores de
# uma regional, dois por página (metade de cima e metade de baixo). Cada
# contracheque vira um PDF próprio chamado:
#   Holerite [parcela] parcela 13º.[CPF]([ANO]-[MÊS]).PDF
# O contracheque não traz CPF, então ele vem de uma planilha Matrícula -> CPF.
# A parcela é escolhida na tela por quem opera a ferramenta: o mês do PDF não
# é conferido (o sistema de folha pode usar 11, 12, 13...). Do MÊS/ANO do
# contracheque só se aproveita o ano.
# ---------------------------------------------------------------------------

# Mês usado no nome do arquivo, conforme a parcela escolhida (pedido do usuário).
MES_NO_NOME_POR_PARCELA = {1: 11, 2: 12}
PASTA_SEM_CPF = "SEM_CPF"


def _importar_pymupdf():
    """
    Importa o PyMuPDF só quando o modo 13º é usado, para o modo antigo
    continuar funcionando mesmo sem essa dependência instalada.
    """
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            raise RuntimeError(
                "O modo 13º precisa da biblioteca PyMuPDF. "
                "Instale com: pip install pymupdf"
            )
    return pymupdf


def normalizar_matricula(valor) -> str:
    """
    Deixa a matrícula só com dígitos e sem zeros à esquerda,
    para '029405', 29405 e 29405.0 virarem a mesma chave.
    """
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return normalizar_documento(valor).lstrip("0")


def normalizar_cpf(valor) -> str:
    """
    Deixa o CPF só com dígitos. Se a planilha guardou o CPF como número,
    os zeros à esquerda se perdem; aqui eles são repostos.
    """
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    cpf = normalizar_documento(valor)
    if 0 < len(cpf) < 11:
        cpf = cpf.zfill(11)
    return cpf


def carregar_cpfs_por_matricula(caminho_excel: str) -> dict:
    """
    Lê a planilha e cria um mapa: matrícula -> CPF (só dígitos).

    As colunas são achadas pelo cabeçalho da linha 1: a que contém
    'MATR', 'CADASTRO' ou 'CHAPA' é a matrícula, a que contém 'CPF' é o CPF.
    Sem cabeçalho reconhecível, usa Coluna A = Matrícula e Coluna B = CPF.
    """
    wb = load_workbook(caminho_excel, data_only=True, read_only=True)
    ws = wb.active
    linhas = ws.iter_rows(values_only=True)

    cabecalho = next(linhas, None) or ()
    col_matricula, col_cpf = None, None
    for idx, titulo in enumerate(cabecalho):
        titulo = str(titulo or "").upper()
        if col_matricula is None and any(t in titulo for t in ("MATR", "CADASTRO", "CHAPA")):
            col_matricula = idx
        elif col_cpf is None and "CPF" in titulo:
            col_cpf = idx

    if col_matricula is None or col_cpf is None:
        col_matricula, col_cpf = 0, 1
        # Sem cabeçalho reconhecível, a linha 1 pode já ser um dado
        linhas_dados = [cabecalho, *linhas]
    else:
        linhas_dados = linhas

    mapa = {}
    for linha in linhas_dados:
        if not linha or len(linha) <= max(col_matricula, col_cpf):
            continue
        matricula = normalizar_matricula(linha[col_matricula])
        cpf = normalizar_cpf(linha[col_cpf])
        if matricula and len(cpf) == 11:
            mapa[matricula] = cpf

    wb.close()
    return mapa


def _ler_mes_ano(pagina, regiao):
    """
    Lê o MÊS/ANO do cabeçalho do contracheque (ex.: '11' + '/2026').
    O rótulo 'MÊS/ANO' fica embaralhado com o valor no texto corrido,
    então só os trechos em fonte maior, no canto direito do cabeçalho, contam.
    """
    cabecalho = (regiao.x0 + regiao.width * 0.6, regiao.y0, regiao.x1, regiao.y0 + 35)
    trechos = []
    for bloco in pagina.get_text("dict", clip=cabecalho)["blocks"]:
        for linha in bloco.get("lines", []):
            for span in linha["spans"]:
                if span["size"] >= 7 and span["text"].strip():
                    trechos.append((span["bbox"][0], span["text"].strip()))
    texto = "".join(t for _, t in sorted(trechos))
    match = re.search(r"(\d{1,2})/(\d{4})", texto)
    if not match:
        return None, None
    return int(match.group(1)), int(match.group(2))


def _ler_cadastro_e_nome(pagina, regiao):
    """
    Lê a linha logo abaixo de 'CADASTRO NOME':
    '29405 ADEMIR DE FREITAS 01/11/2023 LEITURISTA ...'
    """
    palavras = pagina.get_text("words", clip=regiao)
    rotulo = next((p for p in palavras if p[4].upper() == "CADASTRO"), None)
    if rotulo is None:
        return None, None

    # A linha de valores é a primeira linha de palavras abaixo do rótulo
    abaixo = [p for p in palavras if p[1] > rotulo[1] + 1]
    if not abaixo:
        return None, None
    topo_valores = min(p[1] for p in abaixo)
    valores = [p for p in abaixo if abs(p[1] - topo_valores) < 2]
    linha = " ".join(p[4] for p in sorted(valores, key=lambda p: p[0]))

    match = re.match(r"\s*(\d+)\s+(.+?)\s+\d{2}/\d{2}/\d{4}", linha)
    if not match:
        return None, None
    return match.group(1), re.sub(r"\s+", " ", match.group(2)).strip()


def localizar_holerites_13(doc):
    """
    Percorre o PDF e devolve um item por contracheque, com página,
    região na página, matrícula, nome, mês e ano.
    Cada contracheque começa no título 'Demonstrativo de Pagamento'.
    """
    pymupdf = _importar_pymupdf()
    holerites = []

    for numero_pagina, pagina in enumerate(doc):
        area = pagina.rect
        titulos = sorted(
            pagina.search_for("Demonstrativo de Pagamento"),
            key=lambda r: r.y0,
        )
        inicios = [max(area.y0, t.y0 - 10) for t in titulos]

        for i, inicio in enumerate(inicios):
            if i + 1 < len(inicios):
                fim = inicios[i + 1]
            else:
                # Último da página: ocupa no máximo meia página, para não
                # levar junto a metade vazia da última folha
                fim = min(area.y1, inicio + area.height / 2)

            regiao = pymupdf.Rect(area.x0, inicio, area.x1, fim)
            matricula, nome = _ler_cadastro_e_nome(pagina, regiao)
            mes, ano = _ler_mes_ano(pagina, regiao)
            holerites.append({
                "pagina": numero_pagina,
                "regiao": regiao,
                "matricula": matricula,
                "nome": nome,
                "mes": mes,
                "ano": ano,
            })

    return holerites


def salvar_holerite_recortado(doc, holerite: dict, caminho_saida: str):
    """
    Grava um contracheque sozinho num PDF novo.

    O conteúdo fora da região (o contracheque do outro colaborador) é
    apagado de fato, não só escondido, para que ninguém consiga copiar
    ou extrair dados de outra pessoa. Depois a página é recortada.
    """
    pymupdf = _importar_pymupdf()
    regiao = holerite["regiao"]

    novo = pymupdf.open()
    try:
        novo.insert_pdf(doc, from_page=holerite["pagina"], to_page=holerite["pagina"])
        pagina = novo[0]
        area = pagina.rect

        for faixa in (
            pymupdf.Rect(area.x0, area.y0, area.x1, regiao.y0),
            pymupdf.Rect(area.x0, regiao.y1, area.x1, area.y1),
        ):
            if faixa.height > 0:
                pagina.add_redact_annot(faixa)

        opcoes = {"images": pymupdf.PDF_REDACT_IMAGE_REMOVE}
        if hasattr(pymupdf, "PDF_REDACT_LINE_ART_REMOVE_IF_COVERED"):
            opcoes["graphics"] = pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED
        pagina.apply_redactions(**opcoes)

        pagina.set_cropbox(regiao)
        novo.save(caminho_saida, garbage=4, deflate=True, clean=True)
    finally:
        novo.close()


def montar_nome_holerite_13(parcela: int, cpf: str, ano: int) -> str:
    """
    Holerite 1 parcela 13º.12345678900(2026-11).PDF
    Holerite 2 parcela 13º.12345678900(2026-12).PDF

    O mês do nome vem da parcela escolhida (MES_NO_NOME_POR_PARCELA), não do PDF.
    """
    return f"Holerite {parcela} parcela 13º.{cpf}({ano}-{MES_NO_NOME_POR_PARCELA[parcela]:02d}).PDF"


def caminho_sem_sobrescrever(caminho: str) -> str:
    """
    Se o arquivo já existe, acrescenta ' (1)', ' (2)'... antes da extensão.
    """
    base, ext = os.path.splitext(caminho)
    contador = 1
    while os.path.exists(caminho):
        caminho = f"{base} ({contador}){ext}"
        contador += 1
    return caminho


class AppRenomeadorPDF:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Renomeador de PDFs por Documento e Nome - v{VERSAO}")
        self.root.geometry("780x760")
        self.root.minsize(720, 680)

        # Variáveis ligadas aos campos da interface
        self.input_folder = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.excel_file = tk.StringVar()
        self.prefixo = tk.StringVar(value="")
        # "renomear" = fluxo original; "13" = separar holerites de 13º
        self.modo = tk.StringVar(value="renomear")
        # Parcela do 13º (1 ou 2), escolhida por quem opera a ferramenta
        self.parcela = tk.IntVar(value=1)

        self.criar_interface()
        self.atualizar_modo()

    def criar_interface(self):
        # Barra de status no rodapé (criada antes do frame principal para
        # continuar visível mesmo com a janela pequena)
        barra_status = ttk.Frame(self.root, relief="sunken", padding=(10, 2))
        barra_status.pack(side="bottom", fill="x")
        ttk.Label(barra_status, text=f"Versão {VERSAO}").pack(side="right")

        # Frame principal
        frame = ttk.Frame(self.root, padding=15)
        frame.pack(fill="both", expand=True)

        # Título principal
        titulo = ttk.Label(
            frame,
            text="Renomear PDFs com CPF/CNPJ e Nome",
            font=("Segoe UI", 14, "bold")
        )
        titulo.pack(anchor="w", pady=(0, 10))

        # Escolha do tipo de processamento
        modo_frame = ttk.LabelFrame(frame, text="Tipo de processamento", padding=10)
        modo_frame.pack(fill="x", pady=(0, 10))

        ttk.Radiobutton(
            modo_frame,
            text="Renomear PDFs (CPF/CNPJ - Nome)",
            variable=self.modo,
            value="renomear",
            command=self.atualizar_modo,
        ).pack(side="left", padx=(0, 20))
        ttk.Radiobutton(
            modo_frame,
            text="Separar holerites de 13º salário",
            variable=self.modo,
            value="13",
            command=self.atualizar_modo,
        ).pack(side="left")

        # Texto explicativo (muda conforme o tipo escolhido)
        self.subtitulo = ttk.Label(frame, wraplength=730, justify="left")
        self.subtitulo.pack(anchor="w", pady=(0, 15))

        # Campo da pasta de origem
        origem_frame = ttk.LabelFrame(frame, text="Pasta de origem", padding=10)
        origem_frame.pack(fill="x", pady=5)

        ttk.Entry(origem_frame, textvariable=self.input_folder).pack(
            side="left", fill="x", expand=True, padx=(0, 10)
        )
        ttk.Button(origem_frame, text="Selecionar", command=self.selecionar_origem).pack(side="left")

        # Campo da pasta de destino
        destino_frame = ttk.LabelFrame(frame, text="Pasta de destino", padding=10)
        destino_frame.pack(fill="x", pady=5)

        ttk.Entry(destino_frame, textvariable=self.output_folder).pack(
            side="left", fill="x", expand=True, padx=(0, 10)
        )
        ttk.Button(destino_frame, text="Selecionar", command=self.selecionar_destino).pack(side="left")

        # Campo do Excel (UEN no modo original, Matrícula -> CPF no modo 13º)
        self.excel_frame = ttk.LabelFrame(frame, padding=10)
        self.excel_frame.pack(fill="x", pady=5)

        ttk.Entry(self.excel_frame, textvariable=self.excel_file).pack(
            side="left", fill="x", expand=True, padx=(0, 10)
        )
        ttk.Button(self.excel_frame, text="Selecionar", command=self.selecionar_xlsx).pack(side="left")

        # Opções: prefixo (só no modo original) e parcela (só no modo 13º)
        prefixo_frame = ttk.LabelFrame(frame, text="Opções", padding=10)
        prefixo_frame.pack(fill="x", pady=5)

        ttk.Label(prefixo_frame, text="Prefixo opcional no nome do arquivo:").pack(side="left", padx=(0, 10))
        self.prefixo_entry = ttk.Entry(prefixo_frame, textvariable=self.prefixo, width=30)
        self.prefixo_entry.pack(side="left")

        self.parcela_radios = [
            ttk.Radiobutton(prefixo_frame, text="2ª", variable=self.parcela, value=2),
            ttk.Radiobutton(prefixo_frame, text="1ª", variable=self.parcela, value=1),
        ]
        for radio in self.parcela_radios:
            radio.pack(side="right", padx=(10, 0))
        self.parcela_label = ttk.Label(prefixo_frame, text="Parcela do 13º:")
        self.parcela_label.pack(side="right")

        # Botões de ação
        botoes = ttk.Frame(frame)
        botoes.pack(fill="x", pady=15)

        self.btn_processar = ttk.Button(
            botoes,
            text="Processar PDFs",
            command=self.iniciar_processamento
        )
        self.btn_processar.pack(side="left")

        ttk.Button(
            botoes,
            text="Limpar log",
            command=self.limpar_log
        ).pack(side="left", padx=10)

        # Barra de progresso
        self.progress = ttk.Progressbar(frame, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 10))

        # Área de log
        log_frame = ttk.LabelFrame(frame, text="Log de processamento", padding=10)
        log_frame.pack(fill="both", expand=True)

        # Altura pequena de propósito: o log cresce com a janela (expand=True)
        # e não é espremido quando falta espaço
        self.log_text = tk.Text(log_frame, height=6, wrap="word")
        self.log_text.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scrollbar.set)

    def atualizar_modo(self):
        # Ajusta textos e campos conforme o tipo de processamento escolhido
        if self.modo.get() == "13":
            self.subtitulo.config(text=(
                "Selecione a pasta com os PDFs de 13º baixados do sistema (um por regional) "
                "e a pasta de destino. Cada contracheque vira um PDF próprio, só com os dados "
                "daquele colaborador, chamado 'Holerite N parcela 13º.CPF(ANO-MÊS).PDF'. "
                "Escolha a parcela em Opções; no nome do arquivo o mês é 11 na 1ª parcela "
                "e 12 na 2ª. "
                "O CPF é buscado pela matrícula (CADASTRO) na planilha, que é obrigatória."
            ))
            self.excel_frame.config(
                text="Planilha Matrícula → CPF (obrigatória; colunas MATRÍCULA e CPF, ou A e B)"
            )
            self.prefixo_entry.config(state="disabled")
            estado_parcela = "normal"
        else:
            self.subtitulo.config(text=(
                "Selecione a pasta de origem e a pasta de destino. "
                "O sistema tenta extrair CPF/CNPJ e Nome/Razão Social do PDF. "
                "Se não conseguir, tenta usar o próprio nome do arquivo. "
                "A UEN será buscada no Excel, se informado."
            ))
            self.excel_frame.config(text="Arquivo Excel (opcional para UEN)")
            self.prefixo_entry.config(state="normal")
            estado_parcela = "disabled"

        self.parcela_label.config(state=estado_parcela)
        for radio in self.parcela_radios:
            radio.config(state=estado_parcela)

    def selecionar_origem(self):
        # Abre seletor de diretório para pasta de origem
        pasta = filedialog.askdirectory(title="Selecione a pasta com os PDFs")
        if pasta:
            self.input_folder.set(pasta)

    def selecionar_destino(self):
        # Abre seletor de diretório para pasta de destino
        pasta = filedialog.askdirectory(title="Selecione a pasta de destino")
        if pasta:
            self.output_folder.set(pasta)

    def selecionar_xlsx(self):
        # Abre seletor de arquivo Excel
        arquivo = filedialog.askopenfilename(
            title="Selecione o arquivo Excel",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if arquivo:
            self.excel_file.set(arquivo)

    def log(self, mensagem: str):
        # Escreve uma mensagem no log da interface
        self.log_text.insert("end", mensagem + "\n")
        self.log_text.see("end")
        self.root.update_idletasks()

    def limpar_log(self):
        # Limpa toda a área de log
        self.log_text.delete("1.0", "end")

    def iniciar_processamento(self):
        # Obtém os valores preenchidos na interface
        origem = self.input_folder.get().strip()
        destino = self.output_folder.get().strip()
        caminho_excel = self.excel_file.get().strip()

        # Validações básicas
        if not origem:
            messagebox.showwarning("Atenção", "Selecione a pasta de origem.")
            return

        if not destino:
            messagebox.showwarning("Atenção", "Selecione a pasta de destino.")
            return

        if not os.path.isdir(origem):
            messagebox.showerror("Erro", "A pasta de origem é inválida.")
            return

        if not os.path.isdir(destino):
            messagebox.showerror("Erro", "A pasta de destino é inválida.")
            return

        modo_13 = self.modo.get() == "13"

        if modo_13 and not caminho_excel:
            messagebox.showwarning(
                "Atenção",
                "Selecione a planilha Matrícula → CPF. "
                "O contracheque de 13º não traz o CPF."
            )
            return

        if caminho_excel and not os.path.isfile(caminho_excel):
            messagebox.showerror("Erro", "O arquivo Excel informado é inválido.")
            return

        # Desabilita botão para evitar múltiplos processamentos simultâneos
        self.btn_processar.config(state="disabled")
        self.progress["value"] = 0
        self.limpar_log()

        # Executa o processamento em uma thread separada para não travar a interface
        alvo = self.processar_holerites_13 if modo_13 else self.processar_pdfs
        thread = threading.Thread(target=alvo, daemon=True)
        thread.start()

    def processar_pdfs(self):
        # Lê os parâmetros atuais da interface
        origem = self.input_folder.get().strip()
        destino = self.output_folder.get().strip()
        prefixo = self.prefixo.get().strip()
        caminho_excel = self.excel_file.get().strip()

        # Carrega o mapa de UENs, se houver Excel informado
        mapa_uens = {}
        if caminho_excel:
            try:
                mapa_uens = carregar_uens_do_excel(caminho_excel)
                self.log(f"[INFO] Excel carregado com {len(mapa_uens)} documento(s).")
            except Exception as e:
                self.log(f"[ERRO] Falha ao carregar Excel: {e}")
                self.btn_processar.config(state="normal")
                return

        # Lista apenas arquivos PDF da pasta de origem
        arquivos_pdf = [f for f in os.listdir(origem) if f.lower().endswith(".pdf")]

        if not arquivos_pdf:
            self.log("Nenhum PDF encontrado na pasta de origem.")
            self.btn_processar.config(state="normal")
            return

        total = len(arquivos_pdf)
        self.progress["maximum"] = total

        processados = 0
        erros = 0

        # Processa cada PDF individualmente
        for i, arquivo in enumerate(arquivos_pdf, start=1):
            caminho_pdf = os.path.join(origem, arquivo)

            try:
                # Extrai documento e nome do PDF ou do nome do arquivo
                documento, nome = extrair_documento_e_nome(caminho_pdf)

                if not documento or not nome:
                    self.log(f"[ERRO] Não foi possível extrair CPF/CNPJ e Nome: {arquivo}")
                    erros += 1
                    self.progress["value"] = i
                    continue

                # Normaliza o documento para consultar no Excel
                doc_normalizado = normalizar_documento(documento)
                uen = mapa_uens.get(doc_normalizado, "")

                # Loga o resultado da busca de UEN, se Excel foi informado
                if caminho_excel:
                    if uen:
                        self.log(f"[INFO] UEN encontrada para {documento}: {uen}")
                    else:
                        self.log(f"[INFO] Nenhuma UEN encontrada para {documento}")

                # Monta o novo nome do arquivo
                novo_nome = montar_nome_arquivo(documento, nome, uen)

                # Adiciona prefixo, se configurado
                if prefixo:
                    novo_nome = limpar_nome_arquivo(f"{prefixo} {novo_nome}")

                destino_final = os.path.join(destino, novo_nome)

                # Evita sobrescrever arquivos existentes
                contador = 1
                base_nome, ext = os.path.splitext(destino_final)
                while os.path.exists(destino_final):
                    destino_final = f"{base_nome} ({contador}){ext}"
                    contador += 1

                # Copia o arquivo renomeado para a pasta de destino
                shutil.copy2(caminho_pdf, destino_final)
                self.log(f"[OK] {arquivo}  ->  {os.path.basename(destino_final)}")
                processados += 1

            except Exception as e:
                # Captura erros inesperados por arquivo
                self.log(f"[ERRO] {arquivo}: {e}")
                erros += 1

            # Atualiza barra de progresso
            self.progress["value"] = i

        # Reabilita o botão ao final do processamento
        self.btn_processar.config(state="normal")

        # Mostra resumo final
        messagebox.showinfo(
            "Concluído",
            f"Processamento finalizado.\n\n"
            f"Sucesso: {processados}\n"
            f"Erros: {erros}\n"
            f"Total: {total}"
        )


    def processar_holerites_13(self):
        # Lê os parâmetros atuais da interface
        origem = self.input_folder.get().strip()
        destino = self.output_folder.get().strip()
        caminho_excel = self.excel_file.get().strip()
        parcela = self.parcela.get()

        documentos = []
        try:
            pymupdf = _importar_pymupdf()

            # Planilha Matrícula -> CPF
            try:
                mapa_cpfs = carregar_cpfs_por_matricula(caminho_excel)
            except Exception as e:
                self.log(f"[ERRO] Falha ao carregar a planilha: {e}")
                return
            if not mapa_cpfs:
                self.log(
                    "[ERRO] Nenhuma matrícula com CPF válido na planilha. "
                    "Confira se há as colunas MATRÍCULA e CPF (ou A = Matrícula, B = CPF)."
                )
                return
            self.log(f"[INFO] Planilha carregada com {len(mapa_cpfs)} matrícula(s).")
            self.log(f"[INFO] Parcela escolhida: {parcela}ª parcela do 13º.")

            arquivos_pdf = sorted(f for f in os.listdir(origem) if f.lower().endswith(".pdf"))
            if not arquivos_pdf:
                self.log("Nenhum PDF encontrado na pasta de origem.")
                return

            # 1ª passada: localiza todos os contracheques, para a barra de progresso
            for arquivo in arquivos_pdf:
                try:
                    doc = pymupdf.open(os.path.join(origem, arquivo))
                    holerites = localizar_holerites_13(doc)
                except Exception as e:
                    self.log(f"[ERRO] {arquivo}: não foi possível ler o PDF: {e}")
                    continue
                documentos.append((arquivo, doc, holerites))
                # Mostra o MÊS/ANO do PDF só como informação para quem opera
                meses = sorted({
                    f"{h['mes']:02d}/{h['ano']}" for h in holerites if h["mes"] is not None
                })
                info_mes = f" (MÊS/ANO no PDF: {', '.join(meses)})" if meses else ""
                self.log(f"[INFO] {arquivo}: {len(holerites)} contracheque(s) encontrado(s){info_mes}.")

            total = sum(len(h) for _, _, h in documentos)
            if total == 0:
                self.log("[ERRO] Nenhum contracheque encontrado nos PDFs.")
                return
            self.progress["maximum"] = total

            gerados = 0
            sem_cpf = 0
            erros = 0
            feitos = 0

            # 2ª passada: grava um PDF por contracheque
            for arquivo, doc, holerites in documentos:
                for holerite in holerites:
                    feitos += 1
                    pagina = holerite["pagina"] + 1
                    matricula = holerite["matricula"]
                    nome = holerite["nome"]
                    ano = holerite["ano"]
                    origem_log = f"{arquivo} pág. {pagina}"

                    try:
                        if not matricula:
                            self.log(f"[ERRO] {origem_log}: não foi possível ler a matrícula (CADASTRO).")
                            erros += 1
                            continue

                        # O ano vai no nome do arquivo; o mês do PDF não é conferido
                        if ano is None:
                            self.log(
                                f"[ERRO] {origem_log} ({matricula} {nome}): "
                                f"não foi possível ler o ano (campo MÊS/ANO)."
                            )
                            erros += 1
                            continue

                        cpf = mapa_cpfs.get(normalizar_matricula(matricula))

                        if cpf:
                            nome_saida = montar_nome_holerite_13(parcela, cpf, ano)
                            pasta_saida = destino
                        else:
                            # Sem CPF: salva à parte para não perder o contracheque
                            pasta_saida = os.path.join(destino, PASTA_SEM_CPF)
                            os.makedirs(pasta_saida, exist_ok=True)
                            nome_saida = limpar_nome_arquivo(
                                f"{matricula} - {nome} - {parcela} parcela 13º "
                                f"({ano}-{MES_NO_NOME_POR_PARCELA[parcela]:02d}).PDF"
                            )

                        caminho_previsto = os.path.join(pasta_saida, nome_saida)
                        caminho_final = caminho_sem_sobrescrever(caminho_previsto)
                        if caminho_final != caminho_previsto:
                            self.log(
                                f"[AVISO] {nome_saida} já existe; salvo como "
                                f"{os.path.basename(caminho_final)}. Confira se a matrícula "
                                f"{matricula} aparece duas vezes ou se a pasta já tinha arquivos."
                            )

                        salvar_holerite_recortado(doc, holerite, caminho_final)

                        if cpf:
                            self.log(f"[OK] {matricula} {nome}  ->  {os.path.basename(caminho_final)}")
                            gerados += 1
                        else:
                            self.log(
                                f"[SEM CPF] {matricula} {nome}: matrícula não está na planilha. "
                                f"Salvo em {PASTA_SEM_CPF}\\{os.path.basename(caminho_final)}"
                            )
                            sem_cpf += 1

                    except Exception as e:
                        self.log(f"[ERRO] {origem_log} ({matricula} {nome}): {e}")
                        erros += 1
                    finally:
                        self.progress["value"] = feitos

            messagebox.showinfo(
                "Concluído",
                f"Processamento finalizado.\n\n"
                f"Holerites gerados: {gerados}\n"
                f"Sem CPF na planilha (pasta {PASTA_SEM_CPF}): {sem_cpf}\n"
                f"Erros: {erros}\n"
                f"Total de contracheques: {total}"
            )

        except Exception as e:
            self.log(f"[ERRO] {e}")
        finally:
            for _, doc, _ in documentos:
                doc.close()
            self.btn_processar.config(state="normal")


if __name__ == "__main__":
    # Cria a janela principal e inicia a aplicação
    root = tk.Tk()
    app = AppRenomeadorPDF(root)
    root.mainloop()
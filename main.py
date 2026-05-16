"""
SALVE ABNT - formatador leve de documentos .docx pelo terminal.

Importante:
As regras ABNT podem variar conforme a instituicao, curso, orientador ou edital.
Este sistema aplica uma base configuravel de formatacao, mas nao promete 100%
de formatacao automatica para todos os trabalhos academicos.
"""

import json
import os
import shutil
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


BASE_DIR = Path(__file__).resolve().parent
ENTRADA_DIR = BASE_DIR / "entrada"
SAIDA_DIR = BASE_DIR / "saida"
BACKUP_DIR = BASE_DIR / "backup"
CONFIG_PATH = BASE_DIR / "config.json"

DEFAULT_CONFIG = {
    "fonte": "Times New Roman",
    "fonte_tamanho_corpo": 12,
    "fonte_tamanho_especial": 10,
    "pagina_inicial_numeracao_visivel": 2,
    "alinhamento_titulos": "esquerda",
    "aplicar_citacoes_longas_automaticamente": True,
    "marcador_citacao": "[CITACAO]",
    "saida_sufixo": "_ABNT",
}

TITLE_STYLE_HINTS = (
    "title",
    "titulo",
    "titulo",
    "heading",
    "cabecalho",
    "cabecalho",
)

ACCENT_TRANSLATION = str.maketrans(
    {
        "\u00e1": "a",
        "\u00e0": "a",
        "\u00e2": "a",
        "\u00e3": "a",
        "\u00e9": "e",
        "\u00ea": "e",
        "\u00ed": "i",
        "\u00f3": "o",
        "\u00f4": "o",
        "\u00f5": "o",
        "\u00fa": "u",
        "\u00fc": "u",
        "\u00e7": "c",
        "\u00c1": "A",
        "\u00c0": "A",
        "\u00c2": "A",
        "\u00c3": "A",
        "\u00c9": "E",
        "\u00ca": "E",
        "\u00cd": "I",
        "\u00d3": "O",
        "\u00d4": "O",
        "\u00d5": "O",
        "\u00da": "U",
        "\u00dc": "U",
        "\u00c7": "C",
    }
)


def criar_pastas():
    """Cria as pastas padrao do projeto."""
    for folder in (ENTRADA_DIR, SAIDA_DIR, BACKUP_DIR):
        folder.mkdir(parents=True, exist_ok=True)


def carregar_configuracao():
    """Carrega o config.json e completa chaves ausentes com valores padrao."""
    if not CONFIG_PATH.exists():
        salvar_configuracao(DEFAULT_CONFIG)
        return DEFAULT_CONFIG.copy()

    try:
        with CONFIG_PATH.open("r", encoding="utf-8") as file:
            config = json.load(file)
    except (json.JSONDecodeError, OSError) as error:
        print(f"Erro ao ler config.json: {error}")
        print("Usando configuracao padrao nesta execucao.")
        return DEFAULT_CONFIG.copy()

    config_atualizada = DEFAULT_CONFIG.copy()
    config_atualizada.update(config)
    return config_atualizada


def salvar_configuracao(config):
    """Salva configuracoes no arquivo config.json."""
    with CONFIG_PATH.open("w", encoding="utf-8") as file:
        json.dump(config, file, ensure_ascii=False, indent=4)


def texto_sem_acentos(texto):
    """Normaliza texto para comparacoes simples de estilos."""
    return str(texto).translate(ACCENT_TRANSLATION)


def listar_arquivos_docx():
    """Lista arquivos .docx disponiveis na pasta entrada."""
    criar_pastas()
    return sorted(
        arquivo
        for arquivo in ENTRADA_DIR.glob("*.docx")
        if not arquivo.name.startswith("~$")
    )


def escolher_arquivo():
    """Mostra arquivos da pasta entrada e retorna o arquivo escolhido."""
    arquivos = listar_arquivos_docx()

    if not arquivos:
        print("\nA pasta entrada esta vazia.")
        print(f"Coloque um arquivo .docx em: {ENTRADA_DIR}")
        return None

    print("\nArquivos encontrados na pasta entrada:")
    for indice, arquivo in enumerate(arquivos, start=1):
        print(f"{indice}. {arquivo.name}")

    escolha = input("\nDigite o numero do arquivo: ").strip()
    if not escolha.isdigit():
        print("Opcao invalida.")
        return None

    indice = int(escolha)
    if indice < 1 or indice > len(arquivos):
        print("Arquivo nao encontrado na lista.")
        return None

    return arquivos[indice - 1]


def fazer_backup(caminho_arquivo):
    """Cria copia do arquivo original na pasta backup."""
    if not caminho_arquivo.exists():
        raise FileNotFoundError("Arquivo original nao encontrado.")

    criar_pastas()
    destino = BACKUP_DIR / f"{caminho_arquivo.stem}_backup{caminho_arquivo.suffix}"
    contador = 1
    while destino.exists():
        destino = BACKUP_DIR / (
            f"{caminho_arquivo.stem}_backup_{contador}{caminho_arquivo.suffix}"
        )
        contador += 1

    shutil.copy2(caminho_arquivo, destino)
    return destino


def aplicar_margens(documento):
    """Aplica margens base ABNT em todas as secoes."""
    for section in documento.sections:
        section.top_margin = Cm(3)
        section.left_margin = Cm(3)
        section.bottom_margin = Cm(2)
        section.right_margin = Cm(2)


def configurar_estilos_base(documento, config):
    """Ajusta estilos comuns para reduzir diferencas entre documentos."""
    fonte = config["fonte"]
    corpo = Pt(config["fonte_tamanho_corpo"])
    especial = Pt(config["fonte_tamanho_especial"])

    for nome_estilo in ("Normal", "Body Text", "Corpo de Texto"):
        estilo = obter_estilo(documento, nome_estilo)
        if estilo is not None:
            estilo.font.name = fonte
            estilo.font.size = corpo
            estilo.paragraph_format.line_spacing = 1.5
            estilo.paragraph_format.first_line_indent = Cm(1.25)
            estilo.paragraph_format.space_before = Pt(0)
            estilo.paragraph_format.space_after = Pt(0)

    for nome_estilo in (
        "Caption",
        "Legenda",
        "Footnote Text",
        "Texto de nota de rodape",
        "Texto de nota de rodap\u00e9",
    ):
        estilo = obter_estilo(documento, nome_estilo)
        if estilo is not None:
            estilo.font.name = fonte
            estilo.font.size = especial
            estilo.paragraph_format.line_spacing = 1.0


def obter_estilo(documento, nome_estilo):
    """Retorna um estilo pelo nome, se existir."""
    try:
        return documento.styles[nome_estilo]
    except KeyError:
        return None


def aplicar_fonte_no_paragrafo(paragrafo, nome_fonte, tamanho):
    """Aplica fonte e tamanho nos runs de um paragrafo sem alterar o texto."""
    for run in paragrafo.runs:
        run.font.name = nome_fonte
        run.font.size = Pt(tamanho)
        run._element.rPr.rFonts.set(qn("w:eastAsia"), nome_fonte)


def normalizar_alinhamento_titulo(config):
    """Converte configuracao textual em constante de alinhamento."""
    alinhamento = str(config.get("alinhamento_titulos", "esquerda")).lower().strip()
    if alinhamento in ("centro", "centralizado", "center", "centralizada"):
        return WD_ALIGN_PARAGRAPH.CENTER
    return WD_ALIGN_PARAGRAPH.LEFT


def paragrafo_parece_titulo(paragrafo):
    """Identifica titulo por estilo ou por texto em maiusculo/negrito."""
    texto = paragrafo.text.strip()
    if not texto:
        return False

    nome_estilo = ""
    if paragrafo.style is not None:
        nome_estilo = texto_sem_acentos(paragrafo.style.name or "").lower()

    if any(indicio in nome_estilo for indicio in TITLE_STYLE_HINTS):
        return True

    letras = [char for char in texto if char.isalpha()]
    texto_em_maiusculo = bool(letras) and texto.upper() == texto
    tamanho_compativel = len(texto) <= 120
    tem_ponto_final = texto.endswith(".")
    runs_com_texto = [run for run in paragrafo.runs if run.text.strip()]
    esta_negrito = bool(runs_com_texto) and all(run.bold for run in runs_com_texto)

    return texto_em_maiusculo and tamanho_compativel and (esta_negrito or not tem_ponto_final)


def formatar_titulo(paragrafo, config):
    """Aplica formatacao basica para titulos detectados."""
    paragrafo.alignment = normalizar_alinhamento_titulo(config)
    paragrafo.paragraph_format.first_line_indent = Cm(0)
    paragrafo.paragraph_format.left_indent = Cm(0)
    paragrafo.paragraph_format.space_before = Pt(12)
    paragrafo.paragraph_format.space_after = Pt(6)
    paragrafo.paragraph_format.line_spacing = 1.5

    aplicar_fonte_no_paragrafo(
        paragrafo,
        config["fonte"],
        config["fonte_tamanho_corpo"],
    )
    for run in paragrafo.runs:
        run.bold = True


def paragrafo_parece_citacao_longa(paragrafo, config):
    """Detecta citacao longa por marcador ou heuristica simples."""
    texto = paragrafo.text.strip()
    if not texto:
        return False

    marcador = str(config.get("marcador_citacao", "[CITACAO]"))
    if marcador and texto.startswith(marcador):
        return True

    if not config.get("aplicar_citacoes_longas_automaticamente", True):
        return False

    palavras = texto.split()
    caracteres = len(texto)
    estilo_nome = (
        texto_sem_acentos(paragrafo.style.name or "").lower()
        if paragrafo.style
        else ""
    )
    ja_recuado = (
        paragrafo.paragraph_format.left_indent is not None
        and paragrafo.paragraph_format.left_indent >= Cm(3)
    )

    if "quote" in estilo_nome or "citacao" in estilo_nome:
        return True

    return caracteres >= 450 or len(palavras) >= 70 or ja_recuado


def formatar_citacao(paragrafo, config):
    """Aplica formatacao base para citacoes longas."""
    paragrafo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragrafo.paragraph_format.left_indent = Cm(4)
    paragrafo.paragraph_format.first_line_indent = Cm(0)
    paragrafo.paragraph_format.space_before = Pt(0)
    paragrafo.paragraph_format.space_after = Pt(0)
    paragrafo.paragraph_format.line_spacing = 1.0

    aplicar_fonte_no_paragrafo(
        paragrafo,
        config["fonte"],
        config["fonte_tamanho_especial"],
    )


def formatar_paragrafo_corpo(paragrafo, config):
    """Aplica formatacao base do corpo do texto."""
    paragrafo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragrafo.paragraph_format.first_line_indent = Cm(1.25)
    paragrafo.paragraph_format.left_indent = Cm(0)
    paragrafo.paragraph_format.right_indent = Cm(0)
    paragrafo.paragraph_format.space_before = Pt(0)
    paragrafo.paragraph_format.space_after = Pt(0)
    paragrafo.paragraph_format.line_spacing = 1.5

    aplicar_fonte_no_paragrafo(
        paragrafo,
        config["fonte"],
        config["fonte_tamanho_corpo"],
    )


def formatar_paragrafos(documento, config):
    """Percorre paragrafos e aplica corpo, titulos ou citacoes."""
    for paragrafo in documento.paragraphs:
        if not paragrafo.text.strip():
            continue

        if paragrafo_parece_titulo(paragrafo):
            formatar_titulo(paragrafo, config)
        elif paragrafo_parece_citacao_longa(paragrafo, config):
            formatar_citacao(paragrafo, config)
        else:
            formatar_paragrafo_corpo(paragrafo, config)


def formatar_tabelas(documento, config):
    """Aplica fonte base ao texto dentro de tabelas."""
    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    aplicar_fonte_no_paragrafo(
                        paragrafo,
                        config["fonte"],
                        config["fonte_tamanho_corpo"],
                    )
                    paragrafo.paragraph_format.space_before = Pt(0)
                    paragrafo.paragraph_format.space_after = Pt(0)


def configurar_run(run, config):
    """Aplica fonte de numeracao em runs criados no cabecalho."""
    run.font.name = config["fonte"]
    run.font.size = Pt(config["fonte_tamanho_corpo"])
    run._element.get_or_add_rPr()
    run._element.rPr.get_or_add_rFonts().set(qn("w:eastAsia"), config["fonte"])


def adicionar_instrucao_campo(paragrafo, texto, config):
    """Adiciona uma parte de instrucao de campo do Word."""
    run = paragrafo.add_run()
    configurar_run(run, config)
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = texto
    run._r.append(instr_text)


def adicionar_marcador_campo(paragrafo, tipo, config):
    """Adiciona begin, separate ou end de campo do Word."""
    run = paragrafo.add_run()
    configurar_run(run, config)
    fld_char = OxmlElement("w:fldChar")
    fld_char.set(qn("w:fldCharType"), tipo)
    if tipo == "begin":
        fld_char.set(qn("w:dirty"), "true")
    run._r.append(fld_char)


def adicionar_resultado_campo(paragrafo, texto, config):
    """Adiciona texto placeholder para o campo do Word."""
    run = paragrafo.add_run(texto)
    configurar_run(run, config)


def adicionar_campo_page(paragrafo, config):
    """Adiciona campo PAGE simples."""
    adicionar_marcador_campo(paragrafo, "begin", config)
    adicionar_instrucao_campo(paragrafo, " PAGE \\* ARABIC ", config)
    adicionar_marcador_campo(paragrafo, "separate", config)
    adicionar_resultado_campo(paragrafo, "1", config)
    adicionar_marcador_campo(paragrafo, "end", config)


def adicionar_campo_page_condicional(paragrafo, config, pagina_visivel):
    """Adiciona IF PAGE >= N para exibir numero so a partir da pagina configurada."""
    adicionar_marcador_campo(paragrafo, "begin", config)
    adicionar_instrucao_campo(paragrafo, " IF ", config)
    adicionar_campo_page(paragrafo, config)
    adicionar_instrucao_campo(paragrafo, f' >= {pagina_visivel} "', config)
    adicionar_campo_page(paragrafo, config)
    adicionar_instrucao_campo(paragrafo, '" "" ', config)
    adicionar_marcador_campo(paragrafo, "separate", config)
    adicionar_resultado_campo(paragrafo, "", config)
    adicionar_marcador_campo(paragrafo, "end", config)


def obter_paragrafo_para_numeracao(header):
    """Reaproveita paragrafo vazio do cabecalho ou cria um novo."""
    for paragrafo in header.paragraphs:
        if not paragrafo.text.strip() and not paragrafo.runs:
            return paragrafo
    return header.add_paragraph()


def adicionar_numero_no_cabecalho(section, config, pagina_visivel):
    """Insere numero no canto superior direito do cabecalho."""
    paragrafo = obter_paragrafo_para_numeracao(section.header)
    paragrafo.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragrafo.paragraph_format.space_before = Pt(0)
    paragrafo.paragraph_format.space_after = Pt(0)

    if pagina_visivel <= 1:
        adicionar_campo_page(paragrafo, config)
    else:
        adicionar_campo_page_condicional(paragrafo, config, pagina_visivel)


def configurar_inicio_contagem(section, pagina_inicial=1):
    """Define em qual numero a contagem de paginas deve comecar."""
    pg_num_type = section._sectPr.find(qn("w:pgNumType"))
    if pg_num_type is None:
        pg_num_type = OxmlElement("w:pgNumType")
        section._sectPr.append(pg_num_type)
    pg_num_type.set(qn("w:start"), str(pagina_inicial))


def permitir_atualizacao_campos(documento):
    """Pede ao Word para atualizar campos dinamicos ao abrir o documento."""
    settings = documento.settings._element
    update_fields = settings.find(qn("w:updateFields"))
    if update_fields is None:
        update_fields = OxmlElement("w:updateFields")
        settings.append(update_fields)
    update_fields.set(qn("w:val"), "true")


def inserir_numeracao(documento, config):
    """
    Insere numeracao no canto superior direito.

    O Word conta desde o inicio do documento. A pagina inicial visivel e feita
    com campo condicional, entao documentos complexos podem exigir revisao.
    """
    pagina_visivel = int(config.get("pagina_inicial_numeracao_visivel", 2))
    pagina_visivel = max(1, pagina_visivel)

    permitir_atualizacao_campos(documento)
    configurar_inicio_contagem(documento.sections[0], pagina_inicial=1)

    for indice, section in enumerate(documento.sections):
        if indice > 0 and section.header.is_linked_to_previous:
            continue
        adicionar_numero_no_cabecalho(section, config, pagina_visivel)


def nome_saida(caminho_entrada, config):
    """Gera caminho unico para o arquivo final."""
    sufixo = str(config.get("saida_sufixo", "_ABNT"))
    candidato = SAIDA_DIR / f"{caminho_entrada.stem}{sufixo}{caminho_entrada.suffix}"

    contador = 1
    while candidato.exists():
        candidato = SAIDA_DIR / (
            f"{caminho_entrada.stem}{sufixo}_{contador}{caminho_entrada.suffix}"
        )
        contador += 1

    return candidato


def salvar_arquivo_final(documento, caminho_saida):
    """Salva documento final com tratamento para arquivo aberto no Word."""
    try:
        documento.save(caminho_saida)
    except PermissionError as error:
        raise PermissionError(
            "Nao foi possivel salvar. Feche o arquivo no Word e tente novamente."
        ) from error
    except OSError as error:
        raise OSError(f"Erro ao salvar arquivo final: {error}") from error


def aplicar_abnt(caminho_entrada, config):
    """Fluxo principal de formatacao do documento."""
    if caminho_entrada is None:
        return None

    if not caminho_entrada.exists():
        raise FileNotFoundError("Arquivo nao encontrado.")

    if caminho_entrada.suffix.lower() != ".docx":
        raise ValueError("Arquivo invalido. Use um arquivo .docx.")

    backup = fazer_backup(caminho_entrada)

    try:
        documento = Document(caminho_entrada)
    except Exception as error:
        raise ValueError(
            "Arquivo invalido ou corrompido. Verifique se e um .docx valido."
        ) from error

    aplicar_margens(documento)
    configurar_estilos_base(documento, config)
    formatar_paragrafos(documento, config)
    formatar_tabelas(documento, config)
    inserir_numeracao(documento, config)

    saida = nome_saida(caminho_entrada, config)
    salvar_arquivo_final(documento, saida)

    return backup, saida


def mostrar_configuracoes(config):
    """Imprime configuracoes atuais."""
    print("\nConfiguracoes atuais:")
    for chave, valor in config.items():
        print(f"- {chave}: {valor}")


def ler_booleano(valor_atual):
    """Le opcao sim/nao mantendo valor atual quando vazio."""
    resposta = input(f"Aplicar automaticamente? (s/n) [{valor_atual}]: ").strip().lower()
    if not resposta:
        return valor_atual
    return resposta in ("s", "sim", "y", "yes")


def editar_configuracoes_basicas(config):
    """Permite editar configuracoes basicas pelo terminal."""
    print("\nEditar configuracoes basicas")
    print("Pressione Enter para manter o valor atual.")

    fonte = input(f"Fonte (Times New Roman/Arial) [{config['fonte']}]: ").strip()
    if fonte:
        if fonte.lower() in ("times new roman", "arial"):
            config["fonte"] = fonte
        else:
            print("Fonte nao reconhecida. Mantendo valor atual.")

    tamanho = input(
        f"Tamanho da fonte do corpo [{config['fonte_tamanho_corpo']}]: "
    ).strip()
    if tamanho:
        try:
            config["fonte_tamanho_corpo"] = int(tamanho)
        except ValueError:
            print("Tamanho invalido. Mantendo valor atual.")

    pagina = input(
        "Pagina inicial da numeracao visivel "
        f"[{config['pagina_inicial_numeracao_visivel']}]: "
    ).strip()
    if pagina:
        try:
            config["pagina_inicial_numeracao_visivel"] = max(1, int(pagina))
        except ValueError:
            print("Pagina invalida. Mantendo valor atual.")

    alinhamento = input(
        "Alinhamento dos titulos (esquerda/centralizado) "
        f"[{config['alinhamento_titulos']}]: "
    ).strip().lower()
    if alinhamento:
        if alinhamento in ("esquerda", "centralizado", "centro"):
            config["alinhamento_titulos"] = alinhamento
        else:
            print("Alinhamento invalido. Mantendo valor atual.")

    config["aplicar_citacoes_longas_automaticamente"] = ler_booleano(
        config["aplicar_citacoes_longas_automaticamente"]
    )

    try:
        salvar_configuracao(config)
        print("Configuracoes salvas.")
    except OSError as error:
        print(f"Erro ao salvar configuracoes: {error}")


def mostrar_menu():
    """Mostra menu principal."""
    print("\n=== SALVE ABNT ===")
    print("1. Escolher arquivo da pasta entrada")
    print("2. Aplicar ABNT")
    print("3. Ver configuracoes")
    print("4. Editar configuracoes basicas")
    print("5. Sair")


def main():
    """Executa menu do sistema no CMD/terminal."""
    if os.name == "nt":
        os.system("title SALVE ABNT")

    criar_pastas()
    config = carregar_configuracao()
    arquivo_selecionado = None

    while True:
        mostrar_menu()
        if arquivo_selecionado:
            print(f"Arquivo selecionado: {arquivo_selecionado.name}")

        opcao = input("Escolha uma opcao: ").strip()

        if opcao == "1":
            arquivo_selecionado = escolher_arquivo()
        elif opcao == "2":
            if arquivo_selecionado is None:
                arquivo_selecionado = escolher_arquivo()
            if arquivo_selecionado is None:
                continue

            try:
                resultado = aplicar_abnt(arquivo_selecionado, config)
                if resultado is None:
                    continue
                backup, saida = resultado
                print("\nFormatacao concluida.")
                print(f"Backup criado em: {backup}")
                print(f"Arquivo formatado em: {saida}")
            except FileNotFoundError as error:
                print(f"Erro: {error}")
                arquivo_selecionado = None
            except PermissionError as error:
                print(f"Erro: {error}")
            except ValueError as error:
                print(f"Erro: {error}")
            except Exception as error:
                print(f"Erro inesperado: {error}")
        elif opcao == "3":
            mostrar_configuracoes(config)
        elif opcao == "4":
            editar_configuracoes_basicas(config)
            config = carregar_configuracao()
        elif opcao == "5":
            print("Saindo.")
            break
        else:
            print("Opcao invalida.")


if __name__ == "__main__":
    main()

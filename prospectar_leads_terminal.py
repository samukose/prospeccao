
import random # para pausar aleatoriamente entre as ações do navegador
import re # para limpar telefones e extrair números do texto
import time 
import unicodedata # para gerar nomes de arquivo sem acentos
from datetime import datetime 
from pathlib import Path 
from urllib.parse import quote, urlparse 

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill # para formatar a planilha
from openpyxl.utils import get_column_letter 
from playwright.sync_api import Error as ErroPlaywright 
from playwright.sync_api import sync_playwright 


EXECUTAR_INVISIVEL = False  # False = você vê o navegador 
PASTA_PROJETO = Path(__file__).resolve().parent 

# "Sites" que são só rede social ou link de contato: a empresa continua sem site próprio.
DOMINIOS_SEM_SITE_PROPRIO = (
    "instagram.com", "facebook.com", "fb.com", "wa.me", "whatsapp.com",
    "linktr.ee", "tiktok.com", "youtube.com", "ifood.com.br",
)

COLUNAS = [
    "status_site", "nome", "categoria", "nota", "avaliacoes", "telefone",
    "link_whatsapp", "endereco", "website", "observacao", "link_maps",
]

# Seletores do Google Maps. O Google muda o HTML de tempos em tempos:
# se algum campo começar a vir vazio, é aqui que se ajusta.
SELETOR_LISTA = 'div[role="feed"]'
SELETOR_ITEM = 'div[role="feed"] a[href*="/maps/place/"]'
SELETOR_NOME = "h1.DUwDvf"
SELETOR_CATEGORIA = 'button[jsaction*="category"]'
SELETOR_BLOCO_NOTA = "div.F7nice"
SELETOR_ENDERECO = 'button[data-item-id="address"]'
SELETOR_TELEFONE = 'button[data-item-id^="phone:tel:"]'
SELETOR_WEBSITE = 'a[data-item-id="authority"]'



def pausar(minimo=1.5, maximo=3.5):
    time.sleep(random.uniform(minimo, maximo))


def limpar_telefone(telefone_bruto):
   
    digitos = re.sub(r"\D", "", telefone_bruto or "")
    if digitos.startswith("55") and len(digitos) in (12, 13):
        digitos = digitos[2:]
    if digitos.startswith("0") and not digitos.startswith(("0800", "0300")):
        digitos = digitos[1:]
    return digitos


def gerar_link_whatsapp(telefone):
    
    if len(telefone) == 11 and telefone[2] == "9":
        return f"https://wa.me/55{telefone}"
    return ""


def classificar_site(website):
    """Devolve (status_site, observacao)."""
    if not website:
        return "SEM SITE", ""
    endereco_web = website if "//" in website else f"//{website}"
    dominio = (urlparse(endereco_web).hostname or "").lower()
    for rede in DOMINIOS_SEM_SITE_PROPRIO:
        if dominio == rede or dominio.endswith("." + rede):
            return "SEM SITE", f"Só usa {rede}"
    return "COM SITE", ""


def identificar_local(link):
    """Extrai o código único do local que aparece no link do Maps."""
    encontrado = re.search(r"!1s(0x[0-9a-f]+:0x[0-9a-f]+)", link)
    return encontrado.group(1) if encontrado else ""


def ler_atributo(pagina, seletor, atributo):
    """Lê um atributo sem travar o script se o elemento não existir."""
    try:
        elemento = pagina.locator(seletor).first
        if elemento.count() == 0:
            return ""
        return (elemento.get_attribute(atributo, timeout=2000) or "").strip()
    except ErroPlaywright:
        return ""


def ler_texto(pagina, seletor):
    """Lê o texto de um elemento sem travar o script se ele não existir."""
    try:
        elemento = pagina.locator(seletor).first
        if elemento.count() == 0:
            return ""
        return elemento.inner_text(timeout=2000).strip()
    except ErroPlaywright:
        return ""


def interpretar_nota(texto_bloco):
    nota = None
    quantidade = 0
    achou_nota = re.search(r"\b([0-5][,.]\d)\b", texto_bloco)
    if achou_nota:
        nota = float(achou_nota.group(1).replace(",", "."))
    achou_quantidade = re.search(r"\(\s*([\d.\s]+)\s*\)", texto_bloco) or re.search(
        r"([\d.]+)\s*(?:avalia|coment)", texto_bloco
    )
    if achou_quantidade:
        quantidade = int(re.sub(r"\D", "", achou_quantidade.group(1)) or 0)
    return nota, quantidade



def perguntar_parametros():
    print("\n=== PROSPECÇÃO B2B - GOOGLE MAPS ===\n")
    termo_busca = ""
    while not termo_busca:
        termo_busca = input("Nicho/termo de busca (ex: pet shop): ").strip()
    cidade = ""
    while not cidade:
        cidade = input("Cidade ou bairro (ex: Suzano SP): ").strip()
    while True:
        resposta = input("Máximo de resultados para analisar [30]: ").strip() or "30"
        if resposta.isdigit() and int(resposta) > 0:
            return termo_busca, cidade, int(resposta)
        print("Digite um número inteiro maior que zero.")


def tratar_bloqueios(pagina):
    if "consent.google" in pagina.url:
        try:
            pagina.get_by_role("button", name=re.compile("Rejeitar tudo|Reject all")).first.click()
            pagina.wait_for_load_state("domcontentloaded")
        except ErroPlaywright:
            input("Responda o aviso de cookies no navegador e aperte ENTER aqui...")
    if "/sorry/" in pagina.url:
        input("O Google pediu verificação. Resolva no navegador e aperte ENTER aqui...")


def carregar_lista(pagina, limite):
    lista = pagina.locator(SELETOR_LISTA)
    quantidade_anterior = 0
    tentativas_sem_novidade = 0

    while True:
        quantidade = pagina.locator(SELETOR_ITEM).count()
        print(f"  Carregando lista... {min(quantidade, limite)}/{limite}")
        if quantidade >= limite:
            break
        if pagina.get_by_text("Você chegou ao final da lista").count():
            print("  Fim da lista do Google Maps.")
            break
        tentativas_sem_novidade = tentativas_sem_novidade + 1 if quantidade == quantidade_anterior else 0
        if tentativas_sem_novidade >= 5:
            print("  A lista parou de carregar.")
            break
        quantidade_anterior = quantidade
        lista.evaluate("elemento => elemento.scrollTo(0, elemento.scrollHeight)")
        pausar()

    lista_links = []
    for item in pagina.locator(SELETOR_ITEM).all()[:limite]:
        try:
            lista_links.append((item.get_attribute("aria-label") or "", item.get_attribute("href")))
        except ErroPlaywright:
            continue
    return lista_links


def pesquisar_empresas(pagina, termo_busca, cidade, limite):
    consulta = quote(f"{termo_busca} em {cidade}")
    pagina.goto(f"https://www.google.com/maps/search/{consulta}?hl=pt-BR",
                wait_until="domcontentloaded")
    pausar()
    tratar_bloqueios(pagina)

    try:
        pagina.wait_for_selector(f"{SELETOR_LISTA}, {SELETOR_NOME}", timeout=30000)
    except ErroPlaywright:
        return []

    if pagina.locator(SELETOR_LISTA).count() == 0:
        return [(ler_texto(pagina, SELETOR_NOME), pagina.url)]
    return carregar_lista(pagina, limite)


def abrir_estabelecimento(pagina, nome_lista, link, nome_anterior):

    codigo = identificar_local(link)
    if codigo and nome_lista and nome_lista != nome_anterior:
        try:
            pagina.locator(f'a[href="{link}"]').first.click(timeout=5000)
            pagina.wait_for_url(lambda url: codigo in url, timeout=8000)
            pagina.wait_for_function(
                """([seletor, nome]) => [...document.querySelectorAll(seletor)]
                       .some(titulo => titulo.innerText.trim() === nome)""",
                arg=[SELETOR_NOME, nome_lista.strip()],
                timeout=8000,
            )
            return
        except ErroPlaywright:
            pass
    pagina.goto(link, wait_until="domcontentloaded")
    tratar_bloqueios(pagina)
    pagina.wait_for_selector(SELETOR_NOME, timeout=20000)


def extrair_dados_local(pagina, nome_lista, link):
    """Lê os dados do painel de detalhes aberto."""
    nome = ler_texto(pagina, SELETOR_NOME) or nome_lista
    nota, quantidade = interpretar_nota(ler_texto(pagina, SELETOR_BLOCO_NOTA))

    endereco = ler_atributo(pagina, SELETOR_ENDERECO, "aria-label")
    endereco = re.sub(r"^(Endereço|Address):\s*", "", endereco)

    telefone = limpar_telefone(
        ler_atributo(pagina, SELETOR_TELEFONE, "data-item-id").replace("phone:tel:", "")
    )
    website = ler_atributo(pagina, SELETOR_WEBSITE, "href")
    status_site, observacao = classificar_site(website)

    return {
        "status_site": status_site,
        "nome": nome,
        "categoria": ler_texto(pagina, SELETOR_CATEGORIA),
        "nota": nota,
        "avaliacoes": quantidade,
        "telefone": telefone,
        "link_whatsapp": gerar_link_whatsapp(telefone),
        "endereco": endereco,
        "website": website,
        "observacao": observacao,
        "link_maps": link,
    }



def ordenar_leads(lista_empresas):
    """SEM SITE primeiro; dentro de cada grupo, mais avaliações primeiro."""
    tabela = pd.DataFrame(lista_empresas, columns=COLUNAS)
    tabela["_ordem"] = (tabela["status_site"] != "SEM SITE").astype(int)
    tabela = tabela.sort_values(["_ordem", "avaliacoes"], ascending=[True, False])
    tabela = tabela.drop(columns="_ordem").reset_index(drop=True)
    for coluna in ("nome", "categoria", "endereco"):
        tabela[coluna] = tabela[coluna].map(
            lambda valor: f"'{valor}" if str(valor).startswith(("=", "+", "-", "@")) else valor
        )
    return tabela


def formatar_aba(aba):
    larguras = [13, 40, 24, 7, 12, 15, 32, 55, 38, 22, 50]
    for indice, largura in enumerate(larguras, start=1):
        aba.column_dimensions[get_column_letter(indice)].width = largura

    for celula in aba[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor="1F4E78")
        celula.alignment = Alignment(horizontal="center")

    destaque = PatternFill("solid", fgColor="FFF2CC")
    for linha in aba.iter_rows(min_row=2):
        for celula in linha:
            if linha[0].value == "SEM SITE":
                celula.fill = destaque
            if isinstance(celula.value, str) and celula.value.startswith("http"):
                celula.hyperlink = celula.value
                celula.font = Font(color="0563C1", underline="single")

    aba.freeze_panes = "C2"
    aba.auto_filter.ref = aba.dimensions


def gerar_nome_arquivo(termo_busca, cidade):
    texto = unicodedata.normalize("NFKD", f"{termo_busca} {cidade}")
    texto = texto.encode("ascii", "ignore").decode().lower()
    texto = re.sub(r"[^a-z0-9]+", "_", texto).strip("_")
    return f"leads_{texto}_{datetime.now():%Y%m%d_%H%M}"


def salvar_planilha(lista_empresas, termo_busca, cidade):
    tabela = ordenar_leads(lista_empresas)
    base = PASTA_PROJETO / gerar_nome_arquivo(termo_busca, cidade)
    caminho_csv = base.with_suffix(".csv")
    caminho_xlsx = base.with_suffix(".xlsx")

    tabela.to_csv(caminho_csv, sep=";", index=False, encoding="utf-8-sig", decimal=",")

    with pd.ExcelWriter(caminho_xlsx, engine="openpyxl") as escritor:
        abas = {
            "Todos": tabela,
            "SEM SITE": tabela[tabela["status_site"] == "SEM SITE"],
        }
        for nome_aba, dados in abas.items():
            dados.to_excel(escritor, sheet_name=nome_aba, index=False)
            formatar_aba(escritor.sheets[nome_aba])

    total_sem_site = int((tabela["status_site"] == "SEM SITE").sum())
    print(f"\n{len(tabela)} empresas salvas, {total_sem_site} SEM SITE.")
    print(f"CSV:  {caminho_csv}")
    print(f"XLSX: {caminho_xlsx}")



def principal():
    termo_busca, cidade, limite = perguntar_parametros()
    lista_empresas = []

    try:
        with sync_playwright() as playwright:
            navegador = playwright.chromium.launch(headless=EXECUTAR_INVISIVEL)
            contexto = navegador.new_context(locale="pt-BR", viewport={"width": 1366, "height": 850})
            pagina = contexto.new_page()

            print("\nPesquisando no Google Maps...")
            lista_links = pesquisar_empresas(pagina, termo_busca, cidade, limite)
            total = len(lista_links)
            if total == 0:
                print("Nenhum resultado encontrado.")

            nome_anterior = ""
            for posicao, (nome_lista, link) in enumerate(lista_links, start=1):
                try:
                    abrir_estabelecimento(pagina, nome_lista, link, nome_anterior)
                    pausar()
                    empresa = extrair_dados_local(pagina, nome_lista, link)
                    lista_empresas.append(empresa)
                    alerta = "!" if empresa["status_site"] == "SEM SITE" else ""
                    print(f"[{posicao}/{total}] Analisando: {empresa['nome']} -> "
                          f"{empresa['status_site']}{alerta}")
                except Exception as erro:  # um local com problema não derruba a busca
                    print(f"[{posicao}/{total}] ERRO em {nome_lista}: {str(erro).splitlines()[0]}")
                nome_anterior = nome_lista

            navegador.close()
    except KeyboardInterrupt:
        print("\nInterrompido por você. Salvando o que já foi coletado...")
    except ErroPlaywright as erro:
        print(f"\nErro no navegador: {str(erro).splitlines()[0]}")
    finally:
        if lista_empresas:
            salvar_planilha(lista_empresas, termo_busca, cidade)


if __name__ == "__main__":
    principal()

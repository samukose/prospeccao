

import asyncio
import html
import io
import random # para pausar aleatoriamente entre as ações do navegador
import re # para limpar telefones e extrair números do texto
import sys
import time 
import unicodedata # para gerar nomes de arquivo sem acentos
from datetime import datetime 
from urllib.parse import quote, urlparse 

import pandas as pd
import streamlit as st
from PIL import Image
from openpyxl.styles import Alignment, Font, PatternFill # para formatar a planilha
from openpyxl.utils import get_column_letter 
from playwright.sync_api import Error as ErroPlaywright 
from playwright.sync_api import sync_playwright 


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



def tratar_bloqueios(pagina, avisar):
    """Recusa cookies e, se houver CAPTCHA, espera você resolver no navegador."""
    if "consent.google" in pagina.url:
        try:
            pagina.get_by_role("button", name=re.compile("Rejeitar tudo|Reject all")).first.click()
            pagina.wait_for_load_state("domcontentloaded")
        except ErroPlaywright:
            pass  # cai na espera manual abaixo

    def bloqueado(url):
        return "consent.google" in url or "/sorry/" in url

    if bloqueado(pagina.url):
        if "Headless" in pagina.evaluate("navigator.userAgent"):
            raise RuntimeError("O Google pediu verificação. Marque 'Mostrar o navegador' e tente de novo.")
        avisar("O Google pediu verificação. Resolva na janela do navegador (até 5 minutos).")
        pagina.wait_for_url(lambda url: not bloqueado(url), timeout=300000)


def carregar_lista(pagina, limite, avisar):
    lista = pagina.locator(SELETOR_LISTA)
    quantidade_anterior = 0
    tentativas_sem_novidade = 0

    while True:
        quantidade = pagina.locator(SELETOR_ITEM).count()
        avisar(f"Carregando lista... {min(quantidade, limite)}/{limite}")
        if quantidade >= limite:
            break
        if pagina.get_by_text("Você chegou ao final da lista").count():
            avisar("Fim da lista do Google Maps.")
            break
        tentativas_sem_novidade = tentativas_sem_novidade + 1 if quantidade == quantidade_anterior else 0
        if tentativas_sem_novidade >= 5:
            avisar("A lista parou de carregar.")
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


def pesquisar_empresas(pagina, termo_busca, cidade, limite, avisar):
    consulta = quote(f"{termo_busca} em {cidade}")
    pagina.goto(f"https://www.google.com/maps/search/{consulta}?hl=pt-BR",
                wait_until="domcontentloaded")
    pausar()
    tratar_bloqueios(pagina, avisar)

    try:
        pagina.wait_for_selector(f"{SELETOR_LISTA}, {SELETOR_NOME}", timeout=30000)
    except ErroPlaywright:
        return []

    if pagina.locator(SELETOR_LISTA).count() == 0:
        return [(ler_texto(pagina, SELETOR_NOME), pagina.url)]
    return carregar_lista(pagina, limite, avisar)


def abrir_estabelecimento(pagina, nome_lista, link, nome_anterior, avisar):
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
    tratar_bloqueios(pagina, avisar)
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


def gerar_csv(tabela):
    """CSV para o Excel brasileiro, em memória."""
    return tabela.to_csv(sep=";", index=False, decimal=",").encode("utf-8-sig")


def gerar_xlsx(tabela):
    """Planilha formatada, em memória."""
    memoria = io.BytesIO()
    with pd.ExcelWriter(memoria, engine="openpyxl") as escritor:
        abas = {
            "Todos": tabela,
            "SEM SITE": tabela[tabela["status_site"] == "SEM SITE"],
        }
        for nome_aba, dados in abas.items():
            dados.to_excel(escritor, sheet_name=nome_aba, index=False)
            formatar_aba(escritor.sheets[nome_aba])
    return memoria.getvalue()


ESTILO = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500&display=swap');

:root {
    --fundo: #09090B; --painel: #18181B; --borda: #27272A;
    --texto: #F4F4F5; --apagado: #A1A1AA;
}
html, body, .stApp, button, input, label, p, h1 { font-family: 'Inter', sans-serif; }

[data-testid="stAppDeployButton"], [data-testid="stMainMenu"], [data-testid="stDecoration"],
[data-testid="stStatusWidget"], [data-testid="stSkillsNudge"], footer { display: none !important; }
[data-testid="stHeader"] { background: transparent; }

[data-testid="stMainBlockContainer"] { padding: 2rem 2.5rem 3rem; max-width: 1360px; }
[data-testid="stSidebar"] { border-right: 1px solid var(--borda); }

.cabecalho { border-bottom: 1px solid var(--borda); padding-bottom: 1rem; margin-bottom: .5rem; }
.cabecalho h1 { font-size: 1.125rem; font-weight: 600; letter-spacing: -.01em; margin: 0; padding: 0; }
.cabecalho p { color: var(--apagado); font-size: .8125rem; margin: .25rem 0 0; }

[data-testid="stForm"] { border: 0; padding: 0; }
[data-testid="stWidgetLabel"] p { color: var(--apagado); font-size: .8125rem; font-weight: 500; }
[data-testid="stSliderThumbValue"], [data-testid="stSliderTickBar"] {
    font-family: 'JetBrains Mono', monospace; color: var(--texto);
}

.stButton button, .stDownloadButton button, .stFormSubmitButton button {
    border-radius: 6px; border: 1px solid var(--borda); background: transparent;
    color: var(--texto); box-shadow: none; min-height: 2.125rem;
}
.stButton button:hover, .stDownloadButton button:hover {
    border-color: #52525B; background: var(--painel); color: var(--texto);
}
.stFormSubmitButton button { width: 100%; background: var(--texto); border-color: var(--texto); color: var(--fundo); }
.stFormSubmitButton button:hover { background: #D4D4D8; border-color: #D4D4D8; color: var(--fundo); }
button:focus-visible { outline: 2px solid var(--apagado) !important; outline-offset: 2px; }

[data-testid="stMetric"] { border: 1px solid var(--borda); border-radius: 6px; padding: .75rem 1rem; }
[data-testid="stMetricLabel"] p { color: var(--apagado); font-size: .75rem; }
[data-testid="stMetricValue"], [data-testid="stMetricValue"] * {
    font-family: 'JetBrains Mono', monospace; font-size: 1.375rem; font-weight: 500; line-height: 1.4;
}

[data-testid="stProgress"] p { font-family: 'JetBrains Mono', monospace; font-size: .75rem; color: var(--apagado); }

.aviso { border: 1px solid var(--borda); border-radius: 6px; padding: .625rem .875rem;
         color: var(--apagado); font-size: .8125rem; white-space: pre-line; margin-bottom: .5rem; }
.aviso.atencao { color: var(--texto); border-left: 2px solid #B7955B; }
</style>
"""


def mostrar_aviso(area, texto, atencao=False):
    """Linha de status discreta, no lugar das caixas coloridas do Streamlit."""
    classe = "aviso atencao" if atencao else "aviso"
    area.markdown(f'<div class="{classe}">{html.escape(texto)}</div>', unsafe_allow_html=True)


def prospectar(termo_busca, cidade, limite, mostrar_navegador, lista_empresas):
    """Executa a coleta, atualizando a barra de progresso. Preenche lista_empresas."""
    barra = st.progress(0.0)
    situacao = st.empty()
    def avisar(texto):
        mostrar_aviso(situacao, texto)

    # Clicar recarrega a tela: a coleta para e o que já foi coletado aparece
    botao_parar = st.empty()
    botao_parar.button("Parar e ver o que já foi coletado")

    # O Playwright abre um subprocesso, o que no Windows exige o loop Proactor
    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    avisar("Abrindo o navegador...")
    with sync_playwright() as playwright:
        navegador = playwright.chromium.launch(headless=not mostrar_navegador)
        contexto = navegador.new_context(locale="pt-BR", viewport={"width": 1366, "height": 850})
        pagina = contexto.new_page()

        avisar("Pesquisando no Google Maps...")
        lista_links = pesquisar_empresas(pagina, termo_busca, cidade, limite, avisar)
        total = len(lista_links)
        falhas = []

        nome_anterior = ""
        for posicao, (nome_lista, link) in enumerate(lista_links, start=1):
            avisar(f"Analisando {posicao} de {total}: {nome_lista}")
            try:
                abrir_estabelecimento(pagina, nome_lista, link, nome_anterior, avisar)
                pausar()
                empresa = extrair_dados_local(pagina, nome_lista, link)
                lista_empresas.append(empresa)
                avisar(f"{empresa['nome']}: {empresa['status_site'].lower()}")
            except Exception as erro:  # um local com problema não derruba a busca
                falhas.append(f"{nome_lista}: {str(erro).splitlines()[0]}")
            barra.progress(posicao / total, text=f"{posicao} de {total}")
            nome_anterior = nome_lista

        navegador.close()

    botao_parar.empty()
    barra.empty()
    if total == 0:
        mostrar_aviso(situacao, "Nenhum resultado. Tente outro termo ou uma região maior.", atencao=True)
    else:
        avisar(f"Busca concluída. {len(lista_empresas)} de {total} empresas analisadas.")
    if falhas:
        mostrar_aviso(st, "Não foi possível analisar:\n" + "\n".join(falhas), atencao=True)


def exibir_resultados(lista_empresas, nome_arquivo):
    """Métricas, barra de ações e tabela de leads."""
    tabela = ordenar_leads(lista_empresas)
    sem_site = tabela[tabela["status_site"] == "SEM SITE"]

    coluna_total, coluna_sem_site, coluna_whatsapp, _ = st.columns([1, 1, 1, 2])
    coluna_total.metric("Empresas analisadas", len(tabela))
    coluna_sem_site.metric("Sem site", len(sem_site))
    coluna_whatsapp.metric("Sem site com celular", int((sem_site["link_whatsapp"] != "").sum()))

    filtro, _, botao_csv, botao_xlsx = st.columns([3, 3, 1, 1], vertical_alignment="center")
    somente_sem_site = filtro.toggle("Apenas sem site")
    botao_csv.download_button("Exportar .csv", gerar_csv(tabela),
                              file_name=f"{nome_arquivo}.csv", mime="text/csv",
                              on_click="ignore", width="stretch",
                              help="Exporta todos os leads")
    botao_xlsx.download_button(
        "Exportar .xlsx", gerar_xlsx(tabela), file_name=f"{nome_arquivo}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        on_click="ignore", width="stretch", help="Exporta todos os leads")

    visao = (sem_site if somente_sem_site else tabela).copy()
    for coluna in ("link_whatsapp", "website", "link_maps"):
        visao[coluna] = visao[coluna].replace("", None)
    visao["status_site"] = visao["status_site"].map({"SEM SITE": "Sem site", "COM SITE": "Com site"})

    # Só a etiqueta "Sem site" leva cor
    estilizada = visao.style.map(
        lambda valor: ("color: #7DB39D; background-color: #13201B"
                       if valor == "Sem site" else "color: #A1A1AA"),
        subset=["status_site"],
    ).format({"nota": "{:.1f}"}, na_rep="—")

    st.dataframe(
        estilizada,
        hide_index=True,
        placeholder="—",
        row_height=40,
        height="content" if len(visao) <= 14 else 600,
        column_order=["nome", "status_site", "link_whatsapp", "telefone", "nota", "avaliacoes",
                      "categoria", "endereco", "website", "observacao", "link_maps"],
        column_config={
            "nome": st.column_config.TextColumn("Empresa", width="medium", pinned=True),
            "status_site": st.column_config.TextColumn("Status", width="small"),
            "link_whatsapp": st.column_config.LinkColumn("WhatsApp", display_text="Abrir conversa", width=130),
            "telefone": "Telefone",
            "nota": st.column_config.NumberColumn("Nota", width="small"),
            "avaliacoes": st.column_config.NumberColumn("Avaliações", width="small"),
            "categoria": "Categoria",
            "endereco": "Endereço",
            "website": st.column_config.LinkColumn("Website"),
            "observacao": "Observação",
            "link_maps": st.column_config.LinkColumn("Maps", display_text="Ver no Maps"),
        },
    )


def principal():
    icone = Image.new("RGB", (64, 64), "#F4F4F5")  # favicon neutro
    st.set_page_config(page_title="Prospecção Local", page_icon=icone, layout="wide")
    st.markdown(ESTILO, unsafe_allow_html=True)
    st.markdown('<div class="cabecalho"><h1>Prospecção Local</h1>'
                '<p>Empresas do Google Maps por nicho e cidade, com as que não têm site primeiro.</p></div>',
                unsafe_allow_html=True)

    with st.sidebar.form("busca"):
        termo_busca = st.text_input("Nicho ou termo de busca", placeholder="pet shop").strip()
        cidade = st.text_input("Cidade ou bairro", placeholder="Suzano SP").strip()
        limite = st.slider("Máximo de resultados", 1, 120, 30)
        mostrar_navegador = st.checkbox("Mostrar o navegador", value=True,
                                        help="Desmarcado, a busca roda invisível.")
        iniciar = st.form_submit_button("Iniciar prospecção", type="primary")

    if iniciar:
        if not termo_busca or not cidade:
            mostrar_aviso(st.sidebar, "Preencha o nicho e a cidade.", atencao=True)
        else:
            # A lista fica na sessão desde o início: uma busca interrompida não se perde
            st.session_state.lista_empresas = []
            st.session_state.nome_arquivo = gerar_nome_arquivo(termo_busca, cidade)
            try:
                prospectar(termo_busca, cidade, limite, mostrar_navegador,
                           st.session_state.lista_empresas)
            except Exception as erro:
                mostrar_aviso(st, f"A busca parou: {str(erro).splitlines()[0] if str(erro) else repr(erro)}",
                              atencao=True)

    if st.session_state.get("lista_empresas"):
        exibir_resultados(st.session_state.lista_empresas, st.session_state.nome_arquivo)
    elif not iniciar:
        mostrar_aviso(st, "Nenhuma busca nesta sessão. Defina o nicho e a cidade na barra lateral.")


if __name__ == "__main__":
    principal()

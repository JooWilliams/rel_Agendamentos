from playwright.sync_api import sync_playwright, Playwright
import time, os, re
import pandas as pd

# ---------- CONFIGURAÇÃO ----------
DESKTOP = os.path.join(os.path.expanduser(r"caminho onde está a planilha"))
#nome da planilha
POSSIBLE_FILES = ["Terapeutas_ativos.xlsx", "Terapeutas_ativos.xls", "Terapeutas_ativos.csv"]

DATA_INICIO = "2025-09-15"
DATA_FIM = "2025-09-20"

USER_EMAIL = "seu_email_aqui"
USER_PASSWORD = "sua_senha_aqui"

SELECT_TIPO_VALUE = "2"
# -----------------------------------

def find_therapists_file():
    for fname in POSSIBLE_FILES:
        fpath = os.path.join(DESKTOP, fname)
        if os.path.exists(fpath):
            return fpath
    raise FileNotFoundError("Não encontrei 'Terapeutas ativos' na sua Área de Trabalho.")

def read_therapists(file_path):
    ext = os.path.splitext(file_path)[1].lower()
    if ext in [".xlsx", ".xls"]:
        df = pd.read_excel(file_path, sheet_name=0, engine="openpyxl" if ext == ".xlsx" else None)
    else:
        df = pd.read_csv(file_path)
    names = df.iloc[:, 0].dropna().astype(str).str.strip().tolist()
    return [n for n in names if n]

def safe_filename(s):
    return re.sub(r'[\\/*?:"<>|]', "", s).strip()

def try_save_pdf_from_response(page_or_context, out_path, timeout=8000):
    """
    Tenta capturar uma response PDF que tenha content-type application/pdf.
    page_or_context pode ser uma Page (usa page.wait_for_response) ou Context (usa wait_for_response no page default).
    Retorna True se salvou.
    """
    try:
        # se for Page
        if hasattr(page_or_context, "wait_for_response"):
            resp = page_or_context.wait_for_response(
                lambda r: 'content-type' in r.headers and 'application/pdf' in r.headers.get('content-type', '').lower(),
                timeout=timeout
            )
            if resp and resp.ok:
                with open(out_path, "wb") as f:
                    f.write(resp.body())
                return True
    except Exception:
        return False
    return False

def close_all_extra_pages(context, main_page):
    """Fecha todas as pages do context exceto main_page."""
    for p in list(context.pages):
        if p != main_page:
            try:
                p.close()
            except:
                pass

def run(playwright: Playwright):
    file_path = find_therapists_file()
    therapists = read_therapists(file_path)
    if not therapists:
        print("Planilha vazia (primeira coluna).")
        return

    out_dir = os.path.join(DESKTOP, f"Atendimentos_{DATA_INICIO}_{DATA_FIM}")
    os.makedirs(out_dir, exist_ok=True)
    print("Salvar PDFs em:", out_dir)

    browser = playwright.chromium.launch(headless=False)
    context = browser.new_context(accept_downloads=True)
    page = context.new_page()

    # ---------- LOGIN ----------
    page.goto("caminho do login")
    page.get_by_role("textbox", name="E-mail").fill(USER_EMAIL)
    page.get_by_role("textbox", name="Senha").fill(USER_PASSWORD)
    page.get_by_role("button", name="Entrar").click()
    try:
        page.get_by_role("button", name="Acessar").click(timeout=4000)
    except:
        pass
    time.sleep(2)

    # fecha quaisquer modais
    for sel in ["#modalGuiasProximoVencimento", "#modalAniversario"]:
        try:
            page.locator(sel).get_by_role("button", name="Fechar").click(timeout=2000)
        except:
            pass

    # Vai para relatório e preenche datas/tipo
    page.goto("caminho do agendamento")
    time.sleep(1)
    page.get_by_role("textbox", name="Data Inicio").fill(DATA_INICIO)
    page.get_by_role("textbox", name="Data Fim").fill(DATA_FIM)
    page.locator("#select-tipo").select_option(SELECT_TIPO_VALUE)
    time.sleep(0.5)

    # Certificar-se de não haver janelas extras antes de começar
    close_all_extra_pages(context, page)
    time.sleep(0.3)

    for idx, therapist in enumerate(therapists, start=1):
        print(f"[{idx}/{len(therapists)}] {therapist}")
        try:
            # garantir foco na aba principal
            page.bring_to_front()
            time.sleep(0.2)

            #  Seleciona o profissional
            page.locator("#select2-select-profissional-container").click()
            time.sleep(0.2)

            # tenta preencher o campo de busca do select2
            filled = False
            try:
                # seletor comum do select2
                sb = page.wait_for_selector("input.select2-search__field", timeout=2000)
                sb.fill(therapist)
                time.sleep(0.3)
                try:
                    page.get_by_role("option", name=therapist).click(timeout=3000)
                    filled = True
                except Exception:
                    # fallback: Enter para selecionar o primeiro resultado
                    sb.press("Enter")
                    filled = True
            except Exception:
                # fallback via role=searchbox
                try:
                    page.get_by_role("searchbox").fill(therapist)
                    time.sleep(0.3)
                    try:
                        page.get_by_role("option", name=therapist).click(timeout=3000)
                        filled = True
                    except:
                        page.keyboard.press("Enter")
                        filled = True
                except Exception as e:
                    print("Falha ao preencher select2:", e)

            if not filled:
                print(f" Não consegui selecionar '{therapist}', pulando.")
                continue

            time.sleep(0.6)

            # nome do arquivo de saída
            base_name = safe_filename(therapist)
            out_path = os.path.join(out_dir, f"{base_name} - Atendimentos_{DATA_INICIO}_{DATA_FIM}.pdf")

            #  CLIQUE IMPRIMIR e tratar única popup
            # Antes de clicar, garantir que não existam popups residuais (fecha tudo)
            close_all_extra_pages(context, page)
            time.sleep(0.2)

            new_page = None
            try:
                # espera exatamente 1 nova page resultante do clique
                with context.expect_page(timeout=10000) as new_page_info:
                    page.get_by_role("button", name="Imprimir").click()
                new_page = new_page_info.value  # essa é a nova aba/janela
            except TimeoutError:
                # nada abriu — pode ser que o servidor responda com application/pdf direto
                # tentando capturar a response na página principal
                saved = try_save_pdf_from_response(page, out_path, timeout=8000)
                if saved:
                    print(" -> PDF salvo (via response na página principal).")
                else:
                    print(" ⚠️ Nenhuma popup abriu e não localizei response PDF.")
                # segue para próximo terapeuta
                time.sleep(0.6)
                continue

            # Se chegou aqui, new_page contém a aba de preview — salva e fecha
            pdf_saved = False
            try:
                # aguarda carregamento
                try:
                    new_page.wait_for_load_state("networkidle", timeout=8000)
                except:
                    pass

                # tentativa direta (page.pdf)
                try:
                    new_page.pdf(path=out_path, format="A4", timeout=20000)
                    pdf_saved = True
                    print(" -> PDF salvo (via page.pdf()) em:", out_path)
                except Exception as e_pdf:
                    # fallback: tentar resposta com content-type application/pdf na nova página
                    try:
                        resp = new_page.wait_for_response(
                            lambda r: 'content-type' in r.headers and 'application/pdf' in r.headers.get('content-type', '').lower(),
                            timeout=5000
                        )
                        if resp and resp.ok:
                            with open(out_path, "wb") as f:
                                f.write(resp.body())
                            pdf_saved = True
                            print(" -> PDF salvo (via response da popup) em:", out_path)
                    except Exception:
                        # último fallback: tentar baixar pela URL da popup via context.request
                        try:
                            popup_url = new_page.url
                            if popup_url and not popup_url.startswith("about:"):
                                resp2 = context.request.get(popup_url, timeout=15000)
                                if resp2.ok and 'application/pdf' in resp2.headers.get('content-type', ''):
                                    with open(out_path, "wb") as f:
                                        f.write(resp2.body())
                                    pdf_saved = True
                                    print(" -> PDF salvo (via request.get da popup) em:", out_path)
                        except Exception as e_req:
                            print("Fallbacks de salvar PDF falharam:", e_req)

            finally:
                # Fecha a popup (que foi aberta)
                try:
                    new_page.close()
                except:
                    pass

                # Segurança: fecha quaisquer abas extras que restaram
                close_all_extra_pages(context, page)
                time.sleep(0.2)

            # Traz a aba principal de volta ao foco
            try:
                page.bring_to_front()
            except:
                pass

            if not pdf_saved:
                print(f" ⚠️ Não consegui salvar PDF para {therapist}.")
            else:
                print(" OK.")

            time.sleep(0.8)

        except Exception as e:
            print("Erro durante processamento:", e)
            # força fechamento de extras e segue
            close_all_extra_pages(context, page)
            continue

    # fim do loop
    context.close()
    browser.close()
    print("Processo finalizado.")

if __name__ == "__main__":
    try:
        fp = find_therapists_file()
        print("Usando arquivo:", fp)
    except FileNotFoundError as e:
        print(e)
        raise

    with sync_playwright() as pw:
        run(pw)

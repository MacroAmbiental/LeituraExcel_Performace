
import os
import sys
import stat
import uuid
import time
import logging
from datetime import datetime, timedelta

# ================= LOGGING =================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

# ================= PERFORMANCE =================

# Ajustes centrais para reduzir o custo do Excel COM/xlwings.
# Se alguma conexao depender estritamente do resultado da anterior, altere
# REFRESH_CONEXOES_EM_LOTE para False.
EXCEL_VISIVEL = False
ATUALIZAR_LINKS_AO_ABRIR = False
REFRESH_CONEXOES_EM_LOTE = True
TIMEOUT_QUERIES = 30
INTERVALO_POLLING_QUERIES = 0.3
TIMEOUT_CALCULOS = 90
MARGEM_APOS_CALCULO = 1
PAUSA_ENTRE_CONEXOES = 1

# ================= UTILS =================

def is_windows():
    return os.name == "nt"


def aplicar_flag_excel(objeto, nome, valor):
    """Aplica uma flag do Excel sem interromper o fluxo se ela nao existir."""
    try:
        setattr(objeto, nome, valor)
        return True
    except Exception:
        return False


def aplicar_flags_performance_excel(app, calculo_manual=False):
    """Reduz trabalho visual e dialogs do Excel durante automacao COM."""
    aplicar_flag_excel(app, "display_alerts", False)
    aplicar_flag_excel(app, "screen_updating", False)

    try:
        api = app.api
    except Exception:
        api = None

    if api is not None:
        for nome, valor in (
            ("DisplayAlerts", False),
            ("DisplayStatusBar", False),
            ("AskToUpdateLinks", False),
            ("EnableAnimations", False),
            ("EnableEvents", False),
        ):
            aplicar_flag_excel(api, nome, valor)

    if calculo_manual:
        aplicar_flag_excel(app, "calculation", "manual")


def escolher_pasta():
    """Abre diálogo gráfico; se falhar, pede via input()."""
    caminho = None
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.update()
        caminho = filedialog.askdirectory(title="Selecione a pasta com os arquivos Excel")
        root.destroy()
    except Exception:
        pass

    if not caminho:
        caminho = input("Digite o caminho da pasta: ").strip()

    if not caminho or not os.path.isdir(caminho):
        logging.error("Caminho inválido.")
        sys.exit(1)

    return caminho


# ================= LIMPEZA =================

def apagar_arquivos_ocultos(pasta):
    """Remove temporários (~$) e, no Windows, arquivos com atributo oculto."""
    removidos = 0
    for nome in os.listdir(pasta):
        caminho = os.path.join(pasta, nome)
        try:
            if nome.startswith("~$") and os.path.isfile(caminho):
                os.remove(caminho)
                removidos += 1
                logging.info(f"Temp/lock removido: {nome}")
                continue

            if is_windows():
                attrs = os.stat(caminho).st_file_attributes
                if attrs & stat.FILE_ATTRIBUTE_HIDDEN and os.path.isfile(caminho):
                    os.remove(caminho)
                    removidos += 1
                    logging.info(f"Oculto removido: {nome}")

        except Exception as e:
            logging.warning(f"Erro ao remover '{nome}': {e}")

    logging.info(f"Ocultos/temporários removidos: {removidos}")


# ================= CONVERSÃO =================

def converter_para_xlsm(pasta):
    """
    Converte .xls/.xlsx para .xlsm via Excel (conversão real de formato).
    Usa uma única instância do Excel para todos os arquivos.
    """
    arquivos = [
        f for f in os.listdir(pasta)
        if f.lower().endswith((".xls", ".xlsx")) and not f.startswith("~$")
    ]

    if not arquivos:
        logging.info("Nenhum .xls/.xlsx para converter.")
        return

    import xlwings as xw
    app = xw.App(visible=False)
    aplicar_flags_performance_excel(app)
    convertidos = 0

    try:
        for f in arquivos:
            caminho = os.path.join(pasta, f)
            novo_caminho = os.path.splitext(caminho)[0] + ".xlsm"

            try:
                wb = app.books.open(
                    caminho,
                    update_links=False,
                    ignore_read_only_recommended=True
                )
                # 51 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
                wb.api.SaveAs(novo_caminho, FileFormat=51)
                wb.close()
                os.remove(caminho)
                convertidos += 1
                logging.info(f"Convertido: {f} → {os.path.basename(novo_caminho)}")
            except Exception as e:
                logging.error(f"Erro ao converter '{f}': {e}")
    finally:
        try:
            app.quit()
        except Exception:
            pass

    logging.info(f"Total convertidos: {convertidos}")


# ================= LISTAR =================

def listar_xlsm(pasta):
    """Retorna lista ordenada de .xlsm visíveis na pasta."""
    arquivos = [
        f for f in os.listdir(pasta)
        if f.lower().endswith(".xlsm")
        and not f.startswith("~$")
        and os.path.isfile(os.path.join(pasta, f))
    ]
    arquivos.sort()
    return arquivos


# ================= RENOMEAR =================

def renomear_para_datas(pasta, arquivos, data_inicial):
    """
    Renomeia todos os .xlsm para datas sequenciais a partir de data_inicial.

    Estratégia em 2 passos para evitar colisões:
      1) Renomeia tudo para nomes temporários únicos (uuid)
      2) Aplica os nomes finais na ordem correta

    Se um nome final já existir, cria backup (.bak) antes de sobrescrever.
    """
    if not arquivos:
        logging.warning("Nenhum arquivo para renomear.")
        return []

    novos_nomes = [
        (data_inicial + timedelta(days=i)).strftime("%d-%m-%Y") + ".xlsm"
        for i in range(len(arquivos))
    ]

    # Passo 1: nomes temporários
    temp_list = []
    for f in arquivos:
        old_path = os.path.join(pasta, f)
        tmp_name = f"__tmp_{uuid.uuid4().hex}.xlsm"
        tmp_path = os.path.join(pasta, tmp_name)
        try:
            os.rename(old_path, tmp_path)
            temp_list.append((tmp_path, f))
        except Exception as e:
            logging.error(f"Falha no passo temporário '{f}': {e}")
            raise RuntimeError(f"Renomeio abortado em '{f}'") from e

    # Passo 2: nomes finais
    finais = []
    for (tmp_path, nome_original), novo_nome in zip(temp_list, novos_nomes):
        final_path = os.path.join(pasta, novo_nome)

        if os.path.exists(final_path):
            bak_path = final_path + ".bak"
            try:
                os.rename(final_path, bak_path)
                logging.warning(f"Backup criado: {os.path.basename(bak_path)}")
            except Exception as e:
                logging.error(f"Não foi possível fazer backup de '{novo_nome}': {e}")
                raise

        try:
            os.rename(tmp_path, final_path)
            finais.append(novo_nome)
            logging.info(f"Renomeado: {nome_original} → {novo_nome}")
        except Exception as e:
            logging.error(f"Falha ao aplicar nome final '{novo_nome}': {e}")
            raise

    logging.info(f"Renomeados: {len(finais)} arquivo(s).")
    return finais


# ================= EXCEL =================

def aguardar_calculos_excel(app, timeout=TIMEOUT_CALCULOS, margem=MARGEM_APOS_CALCULO):
    """
    Aguarda o Excel terminar os cálculos de fórmulas (CalculationState == 1).
    Apos confirmar que terminou, aguarda uma pequena margem de seguranca.
    """
    logging.info("Aguardando cálculos do Excel…")
    start = time.time()
    proximo_log = 5
    while time.time() - start < timeout:
        try:
            state = app.api.CalculationState
            if state == 1:  # xlDone
                logging.info("Cálculos de fórmulas finalizados.")
                if margem > 0:
                    time.sleep(margem)
                return True
            elapsed = int(time.time() - start)
            if elapsed >= proximo_log:
                logging.info(f"Calculando… ({elapsed}s)")
                proximo_log += 5
            time.sleep(1)
        except Exception as e:
            logging.warning(f"Erro ao verificar CalculationState: {e}")
            time.sleep(1)

    logging.warning("Timeout de cálculos atingido — continuando mesmo assim.")
    return False


def conexao_esta_atualizando(conexao):
    """Verifica Refreshing em conexoes OLEDB/ODBC quando disponivel."""
    for tipo in ("OLEDBConnection", "ODBCConnection"):
        try:
            if getattr(conexao, tipo).Refreshing:
                return True
        except Exception:
            pass
    return False


def aguardar_queries_background(
    wb,
    timeout=TIMEOUT_QUERIES,
    intervalo=INTERVALO_POLLING_QUERIES
):
    """
    Aguarda que todas as QueryTables e ListObjects do workbook
    terminem de processar em background.

    Verifica conexoes OLEDB/ODBC, QueryTables e ListObjects que podem
    continuar em background mesmo apos o Refresh() retornar.
    """
    logging.info("Aguardando finalização de queries em background…")
    start = time.time()
    proximo_log = 10

    while time.time() - start < timeout:
        ainda_processando = False
        try:
            try:
                conexoes = wb.api.Connections
                for i in range(1, conexoes.Count + 1):
                    if conexao_esta_atualizando(conexoes.Item(i)):
                        ainda_processando = True
                        break
            except Exception:
                pass

            if ainda_processando:
                elapsed = int(time.time() - start)
                if elapsed >= proximo_log:
                    logging.info(f"Ainda processando queries… ({elapsed}s)")
                    proximo_log += 10
                time.sleep(intervalo)
                continue

            for sheet in wb.sheets:
                # Verifica QueryTables diretas na planilha
                try:
                    qt_count = sheet.api.QueryTables.Count
                    for i in range(1, qt_count + 1):
                        qt = sheet.api.QueryTables.Item(i)
                        if qt.Refreshing:
                            ainda_processando = True
                            break
                except Exception:
                    pass

                if ainda_processando:
                    break

                # Verifica ListObjects (tabelas formatadas com Power Query)
                try:
                    lo_count = sheet.api.ListObjects.Count
                    for i in range(1, lo_count + 1):
                        lo = sheet.api.ListObjects.Item(i)
                        try:
                            if lo.QueryTable.Refreshing:
                                ainda_processando = True
                                break
                        except Exception:
                            pass
                except Exception:
                    pass

                if ainda_processando:
                    break

        except Exception as e:
            logging.warning(f"Erro ao verificar queries em background: {e}")
            break

        if not ainda_processando:
            logging.info("Todas as queries finalizadas.")
            return True

        elapsed = int(time.time() - start)
        if elapsed >= proximo_log:
            logging.info(f"Ainda processando queries… ({elapsed}s)")
            proximo_log += 10
        time.sleep(intervalo)

    logging.warning("Timeout de queries atingido — continuando mesmo assim.")
    return False


def definir_background_query_false(conexao):
    """
    Tenta definir BackgroundQuery = False na conexão.
    Tenta OLEDBConnection primeiro, depois ODBCConnection.
    Silencia erros — nem toda conexão expõe essa propriedade via COM.
    """
    tentativas = ["OLEDBConnection", "ODBCConnection"]
    for tipo in tentativas:
        try:
            getattr(conexao, tipo).BackgroundQuery = False
            return True
        except Exception:
            pass
    return False


def localizar_conexoes(conexoes, conexoes_desejadas):
    """Retorna as conexoes desejadas na ordem configurada."""
    total_disponivel = conexoes.Count
    mapa = {}

    for i in range(1, total_disponivel + 1):
        nome = conexoes.Item(i).Name
        mapa[nome.upper()] = (nome, i)

    logging.info(f"Conexões disponíveis no workbook: {list(mapa.keys())}")

    localizadas = []
    for ordem, procurado in enumerate(conexoes_desejadas, 1):
        chave = procurado.upper()
        item = mapa.get(chave)

        if item is None:
            item = next(
                ((nome_real, idx) for nome_upper, (nome_real, idx) in mapa.items()
                 if chave in nome_upper),
                None
            )

        if item is None:
            logging.warning(f"[{ordem}/{len(conexoes_desejadas)}] Conexão '{procurado}' não encontrada. Pulando.")
            continue

        nome_real, idx = item
        localizadas.append((ordem, procurado, nome_real, idx))

    return localizadas


def atualizar_conexoes_especificas(wb, app):
    """
    Atualiza apenas as conexões desejadas.

    Por padrao, dispara todas as conexoes encontradas e aguarda uma vez no fim.
    Isso evita a espera serial de cada Refresh(). Se houver dependencia forte
    entre as queries, altere REFRESH_CONEXOES_EM_LOTE para False.

    Ordem desejada:
      1) DATA
      2) CONTROLE DE PONTO
      3) CONTROLE DE EQUIPAMENTOS LOCADOS
      4) BANHEIROS QUIMICOS
    """
    conexoes_desejadas = [
        "DATA",
        "CONTROLE DE PONTO",
        "CONTROLE DE EQUIPAMENTOS LOCADOS",
        "BANHEIROS QUIMICOS",
    ]

    try:
        conexoes = wb.api.Connections
        conexoes_alvo = localizar_conexoes(conexoes, conexoes_desejadas)

        if not conexoes_alvo:
            logging.warning("Nenhuma conexão desejada foi encontrada.")
            return

        try:
            app.api.EnableEvents = True
        except Exception:
            pass

        if REFRESH_CONEXOES_EM_LOTE:
            logging.info(f"Atualizando {len(conexoes_alvo)} conexão(ões) em lote.")
            for ordem, procurado, nome_real, idx in conexoes_alvo:
                logging.info(f"[{ordem}/{len(conexoes_desejadas)}] Disparando Refresh(): '{nome_real}'")
                try:
                    conexoes.Item(idx).Refresh()
                except Exception as e:
                    logging.warning(f"  Erro ao chamar Refresh() em '{procurado}': {e}")

            aguardar_queries_background(wb)
            logging.info("Refresh em lote concluído.")
        else:
            logging.info(f"Atualizando {len(conexoes_alvo)} conexão(ões) em modo sequencial.")
            for posicao, (ordem, procurado, nome_real, idx) in enumerate(conexoes_alvo, 1):
                logging.info(f"[{ordem}/{len(conexoes_desejadas)}] Atualizando: '{nome_real}'")
                conn = conexoes.Item(idx)

                foi_sincrono = definir_background_query_false(conn)
                if foi_sincrono:
                    logging.info(f"  BackgroundQuery definido como False para '{nome_real}'")
                else:
                    logging.warning(f"  Não foi possível definir BackgroundQuery para '{nome_real}' — refresh pode ser assíncrono")

                try:
                    conn.Refresh()
                    logging.info(f"  Refresh() disparado para '{procurado}'.")
                except Exception as e:
                    logging.warning(f"  Erro ao chamar Refresh() em '{procurado}': {e}")

                aguardar_queries_background(wb)
                logging.info(f"  Conexão '{procurado}' concluída.")

                if posicao < len(conexoes_alvo) and PAUSA_ENTRE_CONEXOES > 0:
                    logging.info(f"  Aguardando {PAUSA_ENTRE_CONEXOES}s antes da próxima conexão…")
                    time.sleep(PAUSA_ENTRE_CONEXOES)

        try:
            app.api.EnableEvents = False
        except Exception:
            pass

    except Exception as e:
        logging.warning(f"Erro ao acessar conexões do workbook: {e}")


def processar_excel(pasta):
    """
    Abre cada .xlsm, insere a data em A2 (aba 'CUSTOS E FATURAMENTO'),
    atualiza as conexões configuradas, aguarda cálculos e salva.
    """
    import xlwings as xw

    arquivos = listar_xlsm(pasta)

    try:
        arquivos.sort(key=lambda x: datetime.strptime(x.replace(".xlsm", ""), "%d-%m-%Y"))
    except Exception:
        arquivos.sort()

    if not arquivos:
        logging.warning("Nenhum .xlsm para processar.")
        return

    app = None
    try:
        logging.info("Iniciando Excel…")
        app = xw.App(visible=EXCEL_VISIVEL)
        app.display_alerts = False

        # Flags de performance — eventos serão reativados durante cada refresh
        aplicar_flags_performance_excel(app, calculo_manual=True)

        for idx, nome in enumerate(arquivos, 1):
            logging.info(f"--- [{idx}/{len(arquivos)}] Processando: {nome} ---")
            caminho = os.path.join(pasta, nome)

            try:
                data_obj = datetime.strptime(nome.replace(".xlsm", ""), "%d-%m-%Y").date()
            except ValueError:
                logging.warning(f"Nome '{nome}' não segue DD-MM-YYYY — pulando.")
                continue

            wb = None
            try:
                wb = app.books.open(
                    caminho,
                    update_links=ATUALIZAR_LINKS_AO_ABRIR,
                    ignore_read_only_recommended=True
                )

                nomes_abas = [s.name for s in wb.sheets]
                if "CUSTOS E FATURAMENTO" not in nomes_abas:
                    logging.error(f"Aba 'CUSTOS E FATURAMENTO' não encontrada em '{nome}' — pulando.")
                    wb.close()
                    continue

                # Inserir data
                aba = wb.sheets["CUSTOS E FATURAMENTO"]
                logging.info(f"Inserindo data {data_obj.strftime('%d/%m/%Y')} em A2…")
                aba.range("A2").value = data_obj
                aba.range("A2").number_format = "dd/mm/yyyy"

                # Atualizar conexões configuradas
                atualizar_conexoes_especificas(wb, app)

                # Recalcular apenas o workbook atual antes de salvar.
                logging.info("Recalculando workbook…")
                try:
                    wb.api.Calculate()
                except Exception as e:
                    logging.warning(f"Erro ao recalcular workbook: {e}")

                # Aguardar fórmulas
                aguardar_calculos_excel(app)

                wb.save()
                wb.close()
                logging.info(f"'{nome}' salvo e fechado com sucesso.")

            except Exception as e:
                logging.error(f"Erro ao processar '{nome}': {e}")
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass

    finally:
        if app is not None:
            aplicar_flag_excel(app, "screen_updating", True)
            aplicar_flag_excel(app, "calculation", "automatic")
            aplicar_flag_excel(app, "display_alerts", True)
            try:
                api = app.api
            except Exception:
                api = None
            if api is not None:
                for nome, valor in (
                    ("EnableEvents", True),
                    ("DisplayAlerts", True),
                    ("DisplayStatusBar", True),
                    ("EnableAnimations", True),
                ):
                    aplicar_flag_excel(api, nome, valor)
            try:
                app.quit()
                logging.info("Excel encerrado.")
            except Exception:
                pass


# ================= MAIN =================

def main():
    logging.info("=== Início do processo ===")

    pasta = escolher_pasta()
    logging.info(f"Pasta selecionada: {pasta}")

    # 1) Limpar ocultos/temporários
    logging.info("[1/5] Removendo arquivos ocultos e temporários…")
    apagar_arquivos_ocultos(pasta)

    # 2) Converter .xls/.xlsx → .xlsm
    logging.info("[2/5] Convertendo extensões para .xlsm…")
    converter_para_xlsm(pasta)

    # 3) Listar .xlsm
    logging.info("[3/5] Coletando arquivos .xlsm…")
    arquivos = listar_xlsm(pasta)
    logging.info(f"Encontrados: {len(arquivos)} arquivo(s).")

    if not arquivos:
        logging.error("Nenhum arquivo .xlsm encontrado. Encerrando.")
        return

    # 4) Data inicial e renomeio
    while True:
        data_txt = input("Digite a data inicial (DD-MM-AAAA), ex.: 01-06-2025: ").strip()
        try:
            data_inicial = datetime.strptime(data_txt, "%d-%m-%Y")
            break
        except ValueError:
            print("Formato inválido. Tente novamente (DD-MM-AAAA).")

    logging.info("[4/5] Renomeando arquivos para datas sequenciais…")
    try:
        finais = renomear_para_datas(pasta, arquivos, data_inicial)
    except RuntimeError as e:
        logging.error(f"Renomeio falhou: {e}. Encerrando para evitar inconsistências.")
        return

    if not finais:
        logging.error("Nenhum arquivo renomeado. Encerrando.")
        return

    # 5) Processar no Excel
    logging.info("[5/5] Atualizando planilhas no Excel…")
    processar_excel(pasta)

    logging.info("=== Processo finalizado com sucesso! ===")


if __name__ == "__main__":
    if not is_windows():
        logging.warning("Este script foi desenvolvido para Windows (Excel COM + atributos ocultos).")
    main()

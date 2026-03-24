# ╔══════════════════════════════════════════════════════════════╗
# ║  SAP RECON AUTOMATION  v3.1  —  Siemens Healthineers UI      ║
# ║  Lógica v3.0 intacta · UI redesenhada (Clean White + Petrol) ║
# ╚══════════════════════════════════════════════════════════════╝
#
# BIBLIOTECAS NECESSÁRIAS:
#   pip install pywin32 openpyxl

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import json
import os
import threading
import datetime
import time
import traceback
import shutil

# ──────────────────────────────────────────────────────────────
# VERIFICAÇÃO DE DEPENDÊNCIAS
# ──────────────────────────────────────────────────────────────
ERRO_WIN32    = None
ERRO_OPENPYXL = None

try:
    import win32com.client
    import pywintypes
except ImportError:
    ERRO_WIN32 = (
        "A biblioteca 'pywin32' não está instalada.\n\n"
        "SOLUÇÃO: No terminal, execute:\n"
        "pip install pywin32"
    )

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    ERRO_OPENPYXL = (
        "A biblioteca 'openpyxl' não está instalada.\n\n"
        "SOLUÇÃO: No terminal, execute:\n"
        "pip install openpyxl"
    )

# ──────────────────────────────────────────────────────────────
# CONFIGURAÇÕES PADRÃO
# ──────────────────────────────────────────────────────────────
PASTA_PROGRAMA = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_CONFIG = os.path.join(PASTA_PROGRAMA, "configuracoes.json")

MESES = [
    "Janeiro", "Fevereiro", "Março", "Abril",
    "Maio", "Junho", "Julho", "Agosto",
    "Setembro", "Outubro", "Novembro", "Dezembro"
]

CONFIG_PADRAO = {
    "arquivo_excel":    "",
    "pasta_temporaria": "C:\\CTEMP",
    "usuario_variante": "CZX4794",
    "variantes": [
        {
            "nome_variante": "/RECON_BR_1",
            "descricao":     "BALANCETE 0L USD",
            "aba_excel":     "f.01_USD",
            "arquivo_temp":  "RECON_BR_1_USD.xlsx"
        },
        {
            "nome_variante": "/RECON_BR_2",
            "descricao":     "BALANCETE 0L BRL",
            "aba_excel":     "f.01_BRL",
            "arquivo_temp":  "RECON_BR_2_BRL.xlsx"
        },
        {
            "nome_variante": "/RECON_BR_3",
            "descricao":     "BALANCETE ZS BRL",
            "aba_excel":     "f.01_ZS_BRL",
            "arquivo_temp":  "RECON_BR_3_ZS.xlsx"
        }
    ]
}


def carregar_config():
    if os.path.exists(ARQUIVO_CONFIG):
        try:
            with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return json.loads(json.dumps(CONFIG_PADRAO))


def salvar_config(cfg):
    with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=4, ensure_ascii=False)


# ══════════════════════════════════════════════════════════════
# MÓDULO SAP — lógica v3.0 intacta
# ══════════════════════════════════════════════════════════════
class AutomacaoSAP:

    _EXTS_BUSCA = (".xlsx", ".xls", ".xlsm", ".csv", ".txt")

    def __init__(self, cfg, log):
        self.cfg    = cfg
        self.log    = log
        self.sessao = None

    def conectar(self):
        if ERRO_WIN32:
            raise RuntimeError(ERRO_WIN32)
        self.log("🔌 Conectando ao SAP GUI...")
        try:
            sap_gui     = win32com.client.GetObject("SAPGUI")
            engine      = sap_gui.GetScriptingEngine
            conexao     = engine.Children(0)
            self.sessao = conexao.Children(0)
            self.log("✅ Conectado ao SAP com sucesso!")
        except Exception as e:
            raise RuntimeError(
                f"Não foi possível conectar ao SAP.\n\n"
                f"VERIFIQUE:\n"
                f"• O SAP está aberto e você está logado?\n"
                f"• Scripting habilitado? (Alt+F12 → Options → Scripting → Enable scripting)\n\n"
                f"Erro: {e}"
            )

    def rodar_variante(self, variante, mes, ano, pasta_temp):
        s = self.sessao

        self.log(f"   📂 Abrindo F.01...")
        try:
            s.StartTransaction("F.01")
            self._wait(2)
        except Exception as e:
            raise RuntimeError(f"Erro ao abrir F.01: {e}")

        self.log(f"   📋 Carregando variante: {variante['nome_variante']}")
        self._carregar_variante(s, variante["nome_variante"])
        self._wait(2)

        self.log(f"   📅 Período: {str(mes).zfill(2)}/{ano}")
        self._atualizar_periodo(s, mes, ano)
        self._wait(1)

        self.log(f"   ▶️  Executando relatório...")
        s.findById("wnd[0]").sendVKey(8)
        self._wait(8)

        self.log(f"   🔍 Lendo dados do ALV Grid (método direto)...")
        dados = self._ler_alv_grid(s.findById("wnd[0]"))

        if dados:
            self.log(f"   ✅ {len(dados)} linhas lidas diretamente do SAP")
            return dados

        self.log(f"   ⚠️  Leitura direta falhou. Tentando exportação para arquivo...")
        os.makedirs(pasta_temp, exist_ok=True)
        arquivo = os.path.join(pasta_temp, variante["arquivo_temp"])
        if os.path.exists(arquivo):
            os.remove(arquivo)

        ts_antes = time.time()
        self._exportar(s, pasta_temp, variante["arquivo_temp"])

        arquivo_real = self._aguardar_arquivo(arquivo, timeout=60, ts_antes=ts_antes)
        if arquivo_real and os.path.exists(arquivo_real):
            self.log(f"   ✅ Arquivo gerado: {os.path.basename(arquivo_real)}")
            dados = self._ler_xlsx_openpyxl(arquivo_real)
            try:
                os.remove(arquivo_real)
            except Exception:
                pass
            if dados:
                self.log(f"   ✅ {len(dados)} linhas lidas do arquivo temporário")
                return dados

        self.log(f"   ❌ Não foi possível obter dados para esta variante.")
        return []

    def _ler_alv_grid(self, wnd):
        grid = self._buscar_shell_gridview(wnd)
        if grid is None:
            return None
        try:
            row_count = grid.RowCount
            if row_count == 0:
                self.log("   ⚠️  Grid encontrado mas sem linhas.")
                return None
            col_names = self._get_col_names(grid)
            if not col_names:
                self.log("   ⚠️  Não foi possível determinar colunas do grid.")
                return None
            self.log(f"   📊 Grid: {row_count} linhas | Colunas: {col_names}")
            dados = []
            for row in range(row_count):
                linha = []
                for col in col_names:
                    try:
                        val = grid.GetCellValue(row, col)
                    except Exception:
                        val = ""
                    linha.append(val)
                if any(str(v).strip() for v in linha):
                    dados.append(linha)
            return dados if dados else None
        except Exception as e:
            self.log(f"   ⚠️  Erro na leitura ALV: {e}")
            return None

    def _buscar_shell_gridview(self, node, depth=0):
        if depth > 10:
            return None
        try:
            for i in range(node.Children.Count):
                c = node.Children.Item(i)
                tipo = getattr(c, "Type", "")
                if tipo == "GuiShell":
                    try:
                        rc = c.RowCount
                        if rc >= 0:
                            return c
                    except Exception:
                        pass
                result = self._buscar_shell_gridview(c, depth + 1)
                if result:
                    return result
        except Exception:
            pass
        return None

    def _get_col_names(self, grid):
        try:
            cols = list(grid.ColumnOrder)
            if cols:
                return cols
        except Exception:
            pass
        candidatos = [
            "SAKNR", "KONTO", "HKONT",
            "BETRW", "WRBTW", "DMBTR", "WRBTR",
            "WAERS", "PSWSL",
            "TXT50", "GLTXT", "KTEXT", "SGTXT",
        ]
        cols_validas = []
        for col in candidatos:
            try:
                grid.GetCellValue(0, col)
                cols_validas.append(col)
            except Exception:
                pass
        if cols_validas:
            return cols_validas
        cols_gen = []
        for i in range(20):
            col_id = f"COL{i}"
            try:
                grid.GetCellValue(0, col_id)
                cols_gen.append(col_id)
            except Exception:
                pass
        return cols_gen if cols_gen else []

    def _exportar(self, s, pasta, nome_arquivo):
        pasta_abs   = os.path.abspath(pasta)
        caminho_alv = os.path.join(pasta_abs, nome_arquivo)
        sem_ext     = os.path.splitext(nome_arquivo)[0]

        menus = [
            "wnd[0]/mbar/menu[0]/menu[3]/menu[1]",
            "wnd[0]/mbar/menu[0]/menu[1]/menu[2]",
            "wnd[0]/mbar/menu[0]/menu[1]/menu[1]",
            "wnd[0]/mbar/menu[0]/menu[2]/menu[1]",
            "wnd[0]/mbar/menu[0]/menu[1]/menu[3]",
        ]
        abriu = False
        for menu_id in menus:
            try:
                s.findById(menu_id).select()
                self._wait(2)
                s.findById("wnd[1]")
                self.log(f"   📤 Menu exportação: {menu_id}")
                abriu = True
                break
            except Exception:
                continue

        if not abriu:
            for btn in ["wnd[0]/tbar[1]/btn[45]", "wnd[0]/tbar[1]/btn[46]"]:
                try:
                    s.findById(btn).press()
                    self._wait(2)
                    s.findById("wnd[1]")
                    abriu = True
                    break
                except Exception:
                    continue

        if not abriu:
            self.log("   ❌ Não conseguiu abrir o diálogo de exportação.")
            return

        alv_prefixo   = "SAPLSALV_GUI_CUL_EXPORT_AS"
        dialogo_alv   = False
        campo_alv_obj = None

        campos = self._get_all_text_fields(s, "wnd[1]")
        for cid, obj in campos:
            if alv_prefixo in cid and "FILE_NAME" in cid:
                dialogo_alv   = True
                campo_alv_obj = obj
                self.log(f"   🔎 ALV Grid Export: {cid}")
                break

        if not dialogo_alv:
            self.log("   🔎 Classic List Export")

        if dialogo_alv:
            os.makedirs(pasta_abs, exist_ok=True)
            for val in [caminho_alv, sem_ext]:
                try:
                    campo_alv_obj.text = val
                    self.log(f"   📁 FILE_NAME: {val}")
                    break
                except Exception:
                    pass
            alv_sub = f"wnd[1]/usr/ssubSUB_CONFIGURATION:{alv_prefixo}:0512"
            for combo_id in [f"{alv_sub}/cmbGS_EXPORT-FORMAT",
                             f"{alv_sub}/cmbGS_EXPORT-TYPE"]:
                for fmt in ["XLSX", "XLS"]:
                    try:
                        s.findById(combo_id).key = fmt
                        self.log(f"   📋 Formato {fmt} selecionado")
                        break
                    except Exception:
                        continue
            for btn_id in ["wnd[1]/tbar[0]/btn[11]", "wnd[1]/tbar[0]/btn[0]"]:
                try:
                    s.findById(btn_id).press()
                    self._wait(1.5)
                    self.log(f"   🖱️  {btn_id} pressionado")
                    break
                except Exception:
                    pass
            for btn in ["wnd[2]/tbar[0]/btn[0]", "wnd[1]/tbar[0]/btn[0]"]:
                try:
                    s.findById(btn).press()
                    self._wait(0.8)
                except Exception:
                    pass
        else:
            for radio in [
                "wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150/radSPOPLI-SELFLAG[1,0]",
                "wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150/radSPOPLI-SELFLAG[4,0]",
            ]:
                try:
                    s.findById(radio).select()
                    break
                except Exception:
                    pass
            try:
                s.findById("wnd[1]/tbar[0]/btn[0]").press()
                self._wait(1.5)
            except Exception:
                pass
            for fld, val in [("wnd[1]/usr/ctxtDY_PATH",     pasta_abs + "\\"),
                              ("wnd[1]/usr/ctxtDY_FILENAME", nome_arquivo)]:
                try:
                    s.findById(fld).text = val
                except Exception:
                    pass
            for btn in ["wnd[1]/tbar[0]/btn[11]", "wnd[1]/tbar[0]/btn[0]"]:
                try:
                    s.findById(btn).press()
                    self._wait(1)
                    break
                except Exception:
                    pass
            for btn in ["wnd[2]/tbar[0]/btn[0]", "wnd[1]/tbar[0]/btn[0]"]:
                try:
                    s.findById(btn).press()
                    self._wait(0.8)
                except Exception:
                    pass

    def _aguardar_arquivo(self, caminho_esperado, timeout=60, ts_antes=None):
        pasta_ctemp = os.path.dirname(caminho_esperado)
        nome_alvo   = os.path.basename(caminho_esperado)
        pastas = [pasta_ctemp]
        up = os.environ.get("USERPROFILE", "")
        if up:
            for sub in ["Downloads", "Documents", "Desktop",
                        os.path.join("OneDrive - Siemens Healthineers", "Downloads"),
                        os.path.join("OneDrive - Siemens Healthineers", "Documents")]:
                p = os.path.join(up, sub)
                if os.path.isdir(p):
                    pastas.append(p)
        ts_antes = ts_antes or (time.time() - 5)
        inicio   = time.time()
        while time.time() - inicio < timeout:
            for pasta in pastas:
                try:
                    for f in os.listdir(pasta):
                        if f.startswith("~$"):
                            continue
                        if not any(f.lower().endswith(e) for e in self._EXTS_BUSCA):
                            continue
                        fp = os.path.join(pasta, f)
                        try:
                            if os.path.getmtime(fp) < ts_antes - 2:
                                continue
                            if os.path.getsize(fp) == 0:
                                continue
                        except Exception:
                            continue
                        if os.path.normcase(fp) == os.path.normcase(caminho_esperado):
                            return caminho_esperado
                        self.log(f"   📁 Arquivo encontrado: {pasta}\\{f} → movendo")
                        try:
                            if os.path.exists(caminho_esperado):
                                os.remove(caminho_esperado)
                            shutil.move(fp, caminho_esperado)
                            return caminho_esperado
                        except Exception as e:
                            self.log(f"   ⚠️  Não moveu ({e}), usando original")
                            return fp
                except Exception:
                    pass
            time.sleep(2)
        return None

    def _ler_xlsx_openpyxl(self, caminho):
        if ERRO_OPENPYXL:
            return []
        try:
            wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
            ws = wb.active
            dados = []
            for row in ws.iter_rows(values_only=True):
                if any(v is not None and str(v).strip() for v in row):
                    dados.append(list(row[:4]))
            wb.close()
            return dados
        except Exception as e:
            self.log(f"   ⚠️  Erro ao ler xlsx com openpyxl: {e}")
            return []

    def _get_all_text_fields(self, s, wnd_id):
        campos = []
        def walk(node):
            try:
                for i in range(node.Children.Count):
                    c = node.Children.Item(i)
                    if getattr(c, "Type", "") in ("GuiTextField", "GuiCTextField"):
                        campos.append((getattr(c, "Id", ""), c))
                    walk(c)
            except Exception:
                pass
        try:
            walk(s.findById(wnd_id))
        except Exception:
            pass
        return campos

    def _carregar_variante(self, s, nome):
        usuario = self.cfg.get("usuario_variante", "CZX4794")
        for extra in ["wnd[2]", "wnd[1]"]:
            try:
                s.findById(extra).sendVKey(12)
                self._wait(0.5)
            except Exception:
                break
        metodos = [
            ("VKey 17 (Shift+F5)", lambda: s.findById("wnd[0]").sendVKey(17)),
            ("VKey 5  (F5)",       lambda: s.findById("wnd[0]").sendVKey(5)),
            ("VKey 67",            lambda: s.findById("wnd[0]").sendVKey(67)),
            ("menu[1]/menu[0]",    lambda: s.findById("wnd[0]/mbar/menu[1]/menu[0]").select()),
            ("menu[2]/menu[0]",    lambda: s.findById("wnd[0]/mbar/menu[2]/menu[0]").select()),
        ]
        dialogo_aberto = False
        for desc, acao in metodos:
            try:
                acao()
                self._wait(2)
                s.findById("wnd[1]")
                self.log(f"   ✅ Diálogo aberto via: {desc}")
                dialogo_aberto = True
                break
            except Exception:
                continue
        if not dialogo_aberto:
            raise RuntimeError("Não conseguiu abrir o diálogo Find Variant.")
        self._wait(0.5)
        try:
            s.findById("wnd[1]/usr/txtV-LOW").text = ""
            self.log(f"   🧹 Variant limpo")
        except Exception:
            pass
        try:
            s.findById("wnd[1]/usr/txtENAME-LOW").text = usuario
            self.log(f"   👤 Created By = {usuario}")
        except Exception as e:
            self.log(f"   ⚠️  Created By: {e}")
        for btn in ["wnd[1]/tbar[0]/btn[8]", "wnd[1]/tbar[0]/btn[0]"]:
            try:
                s.findById(btn).press()
                break
            except Exception:
                continue
        self._wait(3)
        selecionou = False

        def achar_grid(node):
            try:
                for i in range(node.Children.Count):
                    c    = node.Children.Item(i)
                    ctyp = getattr(c, "Type", "")
                    if ctyp == "GuiShell":
                        return getattr(c, "Id", ""), c
                    r = achar_grid(c)
                    if r:
                        return r
            except Exception:
                pass
            return None

        resultado_grid = None
        try:
            resultado_grid = achar_grid(s.findById("wnd[1]"))
        except Exception:
            pass
        if resultado_grid:
            grid_id, grid = resultado_grid
            self.log(f"   📋 Grade encontrada: {grid_id}")
            try:
                total = grid.RowCount
                self.log(f"   🔍 {total} variante(s). Buscando '{nome}'...")
                linha_encontrada = -1
                for linha in range(total):
                    for col in ["VARIANT", "TEXT"]:
                        try:
                            val = grid.GetCellValue(linha, col)
                            if nome.upper() in str(val).upper():
                                linha_encontrada = linha
                                self.log(f"   ✅ Variante '{val}' encontrada na linha {linha}")
                                break
                        except Exception:
                            continue
                    if linha_encontrada >= 0:
                        break
                if linha_encontrada >= 0:
                    grid.selectedRows = str(linha_encontrada)
                    grid.setCurrentCell(linha_encontrada, "VARIANT")
                    self._wait(0.3)
                    s.findById("wnd[1]").sendVKey(2)
                    self.log(f"   ✅ Variante selecionada!")
                    selecionou = True
                else:
                    self.log(f"   ⚠️  '{nome}' não encontrada.")
            except Exception as e:
                self.log(f"   ⚠️  Erro na grade: {e}")
        if not selecionou:
            try:
                s.findById("wnd[1]").sendVKey(2)
            except Exception:
                pass
        self._wait(2)

    def _atualizar_periodo(self, s, mes, ano):
        for campo, valor in [
            ("wnd[0]/usr/txtGD-GJAHR",    str(ano)),
            ("wnd[0]/usr/txtGD-PERDB",    "1"),
            ("wnd[0]/usr/txtGD-PERDE",    str(mes).zfill(2)),
            ("wnd[0]/usr/txtGD-VERGJAHR", str(ano - 1)),
        ]:
            try:
                s.findById(campo).text = valor
            except Exception:
                pass

    @staticmethod
    def _wait(s):
        time.sleep(s)


# ══════════════════════════════════════════════════════════════
# MÓDULO EXCEL — lógica v3.0 intacta
# ══════════════════════════════════════════════════════════════
class GerenciadorExcel:

    _COR_TEAL_HEX   = "009999"   # Siemens Petrol no Excel
    _COR_BRANCO_HEX = "FFFFFF"

    def __init__(self, cfg, log):
        self.cfg = cfg
        self.log = log

    def importar_tudo(self, resultados, mes, ano):
        if ERRO_OPENPYXL:
            raise RuntimeError(ERRO_OPENPYXL)
        excel_path = self.cfg.get("arquivo_excel", "")
        if not excel_path:
            raise FileNotFoundError(
                "Arquivo Excel não configurado!\n\n"
                "Vá em ⚙ Configurações e selecione o arquivo Reconciliations."
            )
        if not os.path.exists(excel_path):
            raise FileNotFoundError(
                f"Arquivo não encontrado:\n{excel_path}\n\n"
                "Vá em ⚙ Configurações e corrija o caminho."
            )
        self.log(f"📊 Carregando: {os.path.basename(excel_path)}")
        extensao = os.path.splitext(excel_path)[1].lower()
        try:
            if extensao == ".xlsm":
                wb = openpyxl.load_workbook(excel_path, keep_vba=True)
            else:
                wb = openpyxl.load_workbook(excel_path)
        except Exception as e:
            raise RuntimeError(
                f"Não foi possível abrir o arquivo Excel:\n{excel_path}\n\n"
                f"SOLUÇÃO:\n"
                f"• Se o arquivo está aberto no Excel, FECHE antes de salvar\n\n"
                f"Erro técnico: {e}"
            )
        algum_gravado = False
        for variante, dados in resultados:
            aba = variante["aba_excel"]
            self.log(f"\n   ── {variante['nome_variante']} → aba '{aba}' ──")
            if not dados:
                self.log(f"   ⚠️  Sem dados para esta variante. Pulando.")
                continue
            if aba in wb.sheetnames:
                ws = wb[aba]
                ws.delete_rows(1, ws.max_row + 1)
                self.log(f"   🧹 Aba '{aba}' limpa")
            else:
                ws = wb.create_sheet(title=aba)
                self.log(f"   ℹ️  Aba '{aba}' criada")
            cabecalho = (
                f"Período: {str(mes).zfill(2)}/{ano}  |  "
                f"{variante['descricao']}  |  "
                f"Variante: {variante['nome_variante']}  |  "
                f"Atualizado: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}"
            )
            ws.cell(row=1, column=1, value=cabecalho)
            n_colunas  = max(max(len(row) for row in dados), 4) if dados else 4
            ultima_col = get_column_letter(n_colunas)
            ws.merge_cells(f"A1:{ultima_col}1")
            cel_hdr = ws["A1"]
            cel_hdr.font      = Font(bold=True, color=self._COR_BRANCO_HEX, size=10)
            cel_hdr.fill      = PatternFill("solid", fgColor=self._COR_TEAL_HEX)
            cel_hdr.alignment = Alignment(horizontal="left", vertical="center")
            for i, linha in enumerate(dados, start=2):
                for j, valor in enumerate(linha, start=1):
                    ws.cell(row=i, column=j, value=valor)
            for col_idx in range(1, n_colunas + 1):
                col_letter = get_column_letter(col_idx)
                max_len = 10
                for row_idx in range(1, len(dados) + 2):
                    c = ws.cell(row=row_idx, column=col_idx)
                    if c.value:
                        max_len = max(max_len, len(str(c.value)))
                ws.column_dimensions[col_letter].width = min(max_len + 2, 60)
            self.log(f"   ✅ {len(dados):,} linhas gravadas na aba '{aba}'")
            algum_gravado = True

        if not algum_gravado:
            self.log("⚠️  Nenhum dado foi gravado. Verifique os logs acima.")
            return

        self.log(f"\n💾 Salvando: {os.path.basename(excel_path)}...")
        for tentativa in range(10):
            try:
                wb.save(excel_path)
                self.log(f"✅ Arquivo salvo com sucesso!")
                break
            except PermissionError:
                if tentativa < 9:
                    self.log(f"   🔒 Arquivo em uso, aguardando 5s... ({tentativa+1}/10)")
                    time.sleep(5)
                else:
                    raise RuntimeError(
                        f"Não foi possível salvar:\n{excel_path}\n\n"
                        "FECHE o arquivo no Excel e tente novamente."
                    )
            except Exception as e:
                raise RuntimeError(f"Erro ao salvar: {e}")
        try:
            os.startfile(excel_path)
            self.log(f"📂 Arquivo aberto no Excel!")
        except Exception as e:
            self.log(f"   ⚠️  Não abriu automaticamente: {e}")


# ══════════════════════════════════════════════════════════════
#  DESIGN TOKENS  —  Siemens Healthineers Corporate UI v3.1
#  Variante A: Clean White + estrutura Petrol + acento Orange
# ══════════════════════════════════════════════════════════════
# Paleta principal
T_PETROL        = "#009999"   # Siemens Petrol — cor estrutural (header, tabs ativas)
T_PETROL_DARK   = "#02787D"   # Accessible Petrol — hover, focus outline
T_ORANGE        = "#EC6602"   # Healthy Orange — CTA, item ativo
T_ORANGE_DARK   = "#CF4B00"   # Accessible Orange — hover do CTA

# Neutros
T_WHITE         = "#FFFFFF"
T_BG            = "#F2F2F2"   # fundo da janela (cinza muito claro)
T_SURFACE       = "#FFFFFF"   # superfície dos cards
T_BORDER        = "#EDEDED"   # bordas suaves
T_TEXT_MAIN     = "#1A1A1A"   # texto principal
T_TEXT_SEC      = "#666666"   # texto secundário
T_TEXT_MUTED    = "#999999"   # rótulos, subtexto
T_INPUT_BG      = "#F2F2F2"   # fundo dos campos de entrada

# Log console (mantém legibilidade monoespaçada)
T_LOG_BG        = "#F8F9FA"   # fundo claro para o log
T_LOG_FG        = "#1A1A1A"   # texto escuro no log
T_LOG_SUCCESS   = "#02787D"   # mensagens de sucesso
T_LOG_ERROR     = "#CF4B00"   # mensagens de erro

# Tipografia — Bree SH com fallbacks seguros
FONT_BRAND   = ("Bree SH", "Bree", "Segoe UI", "Arial", "sans-serif")
FONT_UI      = ("Segoe UI", "Arial", "sans-serif")
FONT_MONO    = ("Consolas", "Courier New", "monospace")


# ══════════════════════════════════════════════════════════════
# JANELA DE CONFIGURAÇÕES — redesenhada (lógica intacta)
# ══════════════════════════════════════════════════════════════
class JanelaConfiguracoes(tk.Toplevel):

    def __init__(self, pai, cfg):
        super().__init__(pai)
        self.pai = pai
        self.cfg = cfg
        self.title("Configurações — SAP Recon Automation")
        self.geometry("660x580")
        self.configure(bg=T_WHITE)
        self.resizable(False, False)
        self.grab_set()
        self._apply_ttk_styles()
        self._build()

    def _apply_ttk_styles(self):
        """
        Aplica estilos ttk corporativos para esta janela.
        Notebook e tabs seguem paleta Petrol/Orange.
        """
        s = ttk.Style(self)
        s.theme_use("clam")

        # Notebook container
        s.configure("Corp.TNotebook",
                     background=T_WHITE,
                     borderwidth=0,
                     tabmargins=[0, 0, 0, 0])

        # Tabs inativas
        s.configure("Corp.TNotebook.Tab",
                     background=T_BG,
                     foreground=T_TEXT_SEC,
                     padding=[18, 8],
                     font=(FONT_UI[0], 9),
                     borderwidth=0)

        # Tab ativa → fundo Petrol, texto branco
        s.map("Corp.TNotebook.Tab",
              background=[("selected", T_PETROL), ("active", T_BORDER)],
              foreground=[("selected", T_WHITE),  ("active", T_PETROL_DARK)])

        # Combobox e Spinbox compartilham estilo
        for widget in ("Corp.TCombobox", "Corp.TSpinbox"):
            s.configure(widget,
                         fieldbackground=T_INPUT_BG,
                         background=T_INPUT_BG,
                         foreground=T_TEXT_MAIN,
                         selectbackground=T_PETROL,
                         selectforeground=T_WHITE,
                         bordercolor=T_BORDER,
                         relief="flat")

    def _build(self):
        # ── Header corporativo ───────────────────────────────────
        # Barra Petrol topo + nome da seção em branco
        hdr = tk.Frame(self, bg=T_PETROL, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        # Logo textual Siemens Healthineers (substitua por image se disponível)
        tk.Label(hdr, text="Siemens Healthineers",
                 bg=T_PETROL, fg=T_WHITE,
                 font=(FONT_BRAND[0], 9)).pack(side="left", padx=20, pady=(10, 0))
        tk.Label(hdr, text="Configurações",
                 bg=T_PETROL, fg=T_WHITE,
                 font=(FONT_UI[0], 14, "bold")).pack(side="left", padx=(4, 0), pady=(10, 0))

        # Linha laranja de 3px abaixo do header (acento Orange)
        tk.Frame(self, bg=T_ORANGE, height=3).pack(fill="x")

        # ── Notebook com abas corporativas ───────────────────────
        nb = ttk.Notebook(self, style="Corp.TNotebook")
        nb.pack(fill="both", expand=True, padx=20, pady=16)

        t1 = tk.Frame(nb, bg=T_WHITE); nb.add(t1, text="  Arquivos  ")
        t2 = tk.Frame(nb, bg=T_WHITE); nb.add(t2, text="  SAP  ")
        t3 = tk.Frame(nb, bg=T_WHITE); nb.add(t3, text="  Variantes  ")

        self._tab_arquivos(t1)
        self._tab_sap(t2)
        self._tab_variantes(t3)

        # ── Divisor + rodapé ─────────────────────────────────────
        tk.Frame(self, bg=T_BORDER, height=1).pack(fill="x", padx=0)
        foot = tk.Frame(self, bg=T_WHITE)
        foot.pack(fill="x", padx=20, pady=12)

        # Botão Cancelar (neutro)
        btn_cancel = tk.Button(
            foot, text="Cancelar",
            bg=T_WHITE, fg=T_TEXT_SEC,
            font=(FONT_UI[0], 10), relief="flat",
            cursor="hand2", padx=16, pady=8,
            bd=1, highlightbackground=T_BORDER,
            command=self.destroy
        )
        btn_cancel.pack(side="right", padx=(8, 0))
        btn_cancel.bind("<Enter>", lambda e: btn_cancel.config(bg=T_BG))
        btn_cancel.bind("<Leave>", lambda e: btn_cancel.config(bg=T_WHITE))

        # Botão Salvar (CTA Orange)
        btn_save = tk.Button(
            foot, text="  Salvar  ",
            bg=T_ORANGE, fg=T_WHITE,
            font=(FONT_UI[0], 11, "bold"), relief="flat",
            cursor="hand2", padx=20, pady=9,
            command=self._salvar
        )
        btn_save.pack(side="right")
        btn_save.bind("<Enter>", lambda e: btn_save.config(bg=T_ORANGE_DARK))
        btn_save.bind("<Leave>", lambda e: btn_save.config(bg=T_ORANGE))

    # ── Helpers visuais internos ──────────────────────────────────

    @staticmethod
    def _sec(pai, txt):
        """Título de seção: texto Petrol com linha separadora."""
        tk.Frame(pai, bg=T_BORDER, height=1).pack(fill="x", padx=16, pady=(18, 0))
        tk.Label(pai, text=txt,
                 bg=T_WHITE, fg=T_PETROL,
                 font=(FONT_UI[0], 10, "bold")).pack(anchor="w", padx=16, pady=(6, 2))

    @staticmethod
    def _browse(pai, var, tipo, tipos=None):
        """Campo de seleção de arquivo/pasta com botão '...'."""
        row = tk.Frame(pai, bg=T_WHITE, highlightbackground=T_BORDER,
                       highlightthickness=1)
        row.pack(fill="x", padx=16, pady=(2, 0))

        ent = tk.Entry(row, textvariable=var,
                       bg=T_INPUT_BG, fg=T_TEXT_MAIN,
                       font=(FONT_MONO[0], 9), relief="flat",
                       insertbackground=T_PETROL, bd=0)
        ent.pack(side="left", fill="x", expand=True, ipady=7, padx=(8, 0))

        def pick():
            p = filedialog.askdirectory(title="Pasta") if tipo == "pasta" else \
                filedialog.askopenfilename(title="Arquivo",
                                           filetypes=tipos or [("Todos", "*.*")])
            if p:
                var.set(p)

        btn = tk.Button(row, text=" ··· ",
                        bg=T_BG, fg=T_TEXT_SEC,
                        font=(FONT_UI[0], 10), relief="flat",
                        cursor="hand2", padx=10, pady=4,
                        command=pick)
        btn.pack(side="right", padx=4, pady=4)
        btn.bind("<Enter>", lambda e: btn.config(bg=T_BORDER, fg=T_PETROL))
        btn.bind("<Leave>", lambda e: btn.config(bg=T_BG, fg=T_TEXT_SEC))

    # ── Conteúdo das abas (lógica intacta) ───────────────────────

    def _tab_arquivos(self, t):
        self._sec(t, "Arquivo Reconciliations.xlsm")
        tk.Label(t,
                 text="Arquivo Excel compartilhado onde os dados serão gravados:",
                 bg=T_WHITE, fg=T_TEXT_SEC,
                 font=(FONT_UI[0], 9)).pack(anchor="w", padx=16, pady=(2, 4))
        self.v_excel = tk.StringVar(value=self.cfg.get("arquivo_excel", ""))
        self._browse(t, self.v_excel, "arquivo",
                     [("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")])

        self._sec(t, "Pasta Temporária (fallback)")
        tk.Label(t,
                 text="Usada apenas se a leitura direta SAP falhar  (padrão: C:\\CTEMP):",
                 bg=T_WHITE, fg=T_TEXT_SEC,
                 font=(FONT_UI[0], 9)).pack(anchor="w", padx=16, pady=(2, 4))
        self.v_temp = tk.StringVar(value=self.cfg.get("pasta_temporaria", "C:\\CTEMP"))
        self._browse(t, self.v_temp, "pasta")

        # Info badge — v3.0
        badge = tk.Frame(t, bg="#E8F5F5")   # tint muito leve de Petrol
        badge.pack(fill="x", padx=16, pady=(16, 4))
        tk.Label(badge,
                 text="  ✦  v3.0: dados lidos diretamente do SAP, sem exportar arquivo.",
                 bg="#E8F5F5", fg=T_PETROL_DARK,
                 font=(FONT_UI[0], 9), pady=6).pack(anchor="w", padx=8)

    def _tab_sap(self, t):
        self._sec(t, "Usuário dono das variantes")
        tk.Label(t, text="Usuário SAP que criou as variantes /RECON_BR_*:",
                 bg=T_WHITE, fg=T_TEXT_SEC,
                 font=(FONT_UI[0], 9)).pack(anchor="w", padx=16, pady=(2, 4))

        self.v_user = tk.StringVar(value=self.cfg.get("usuario_variante", "CZX4794"))

        ent_frame = tk.Frame(t, bg=T_WHITE, highlightbackground=T_BORDER,
                             highlightthickness=1)
        ent_frame.pack(anchor="w", padx=16)
        tk.Entry(ent_frame, textvariable=self.v_user,
                 bg=T_INPUT_BG, fg=T_TEXT_MAIN,
                 font=(FONT_MONO[0], 12), relief="flat",
                 insertbackground=T_PETROL, width=22, bd=0
                 ).pack(ipady=8, padx=8)

        tk.Frame(t, bg=T_WHITE, height=12).pack()

        # Aviso de configuração SAP (fundo âmbar suave)
        aviso_frame = tk.Frame(t, bg="#FFF8EC")
        aviso_frame.pack(fill="x", padx=16)
        tk.Label(aviso_frame,
                 text=(
                     "⚠  Para funcionar, o Scripting do SAP deve estar habilitado:\n\n"
                     "1. No SAP pressione  Alt + F12\n"
                     "2. Clique em Options...\n"
                     "3. Accessibility & Scripting → Scripting\n"
                     "4. Marque:  ✅  Enable scripting\n"
                     "5. Desmarque as opções de 'Notify'\n"
                     "6. Clique OK e reinicie o SAP"
                 ),
                 bg="#FFF8EC", fg="#7A4000",
                 font=(FONT_UI[0], 9),
                 justify="left", padx=14, pady=10).pack(anchor="w")

    def _tab_variantes(self, t):
        tk.Label(t,
                 text="Nomes exatos das variantes SAP e abas correspondentes no Excel:",
                 bg=T_WHITE, fg=T_TEXT_SEC,
                 font=(FONT_UI[0], 9)).pack(anchor="w", padx=16, pady=(14, 6))

        # Cabeçalho das colunas
        hdr = tk.Frame(t, bg=T_BG)
        hdr.pack(fill="x", padx=16, pady=(0, 4))
        for txt, w in [("Variante SAP", 20), ("Aba Excel", 16), ("Arquivo Temp", 26)]:
            tk.Label(hdr, text=txt,
                     bg=T_BG, fg=T_PETROL,
                     font=(FONT_UI[0], 8, "bold"),
                     width=w, anchor="w",
                     padx=6, pady=4).pack(side="left")

        self.entradas = []
        # Cores de destaque para cada variante (mantidas para distinguir)
        cor_tags = [T_PETROL, T_ORANGE, T_TEXT_MUTED]
        for i, v in enumerate(self.cfg["variantes"]):
            row = tk.Frame(t, bg=T_WHITE,
                           highlightbackground=T_BORDER,
                           highlightthickness=1)
            row.pack(fill="x", padx=16, pady=3)

            ents = []
            for val, w in [(v["nome_variante"], 20),
                           (v["aba_excel"], 16),
                           (v["arquivo_temp"], 26)]:
                e = tk.Entry(row,
                             bg=T_INPUT_BG, fg=cor_tags[i],
                             font=(FONT_MONO[0], 9), relief="flat",
                             width=w, insertbackground=T_PETROL, bd=0)
                e.insert(0, val)
                e.pack(side="left", padx=(6, 2), ipady=7)
                ents.append(e)

            tk.Label(row, text=v["descricao"],
                     bg=T_WHITE, fg=T_TEXT_MUTED,
                     font=(FONT_UI[0], 8)).pack(side="left", padx=8)
            self.entradas.append(ents)

    # ── Salvar (lógica intacta) ────────────────────────────────────
    def _salvar(self):
        self.cfg["arquivo_excel"]    = self.v_excel.get().strip()
        self.cfg["pasta_temporaria"] = self.v_temp.get().strip()
        self.cfg["usuario_variante"] = self.v_user.get().strip()
        for i, ents in enumerate(self.entradas):
            self.cfg["variantes"][i]["nome_variante"] = ents[0].get().strip()
            self.cfg["variantes"][i]["aba_excel"]      = ents[1].get().strip()
            self.cfg["variantes"][i]["arquivo_temp"]   = ents[2].get().strip()
        salvar_config(self.cfg)
        self.pai.log("⚙  Configurações salvas!")
        messagebox.showinfo("Salvo", "Configurações salvas com sucesso!")
        self.destroy()


# ══════════════════════════════════════════════════════════════
# JANELA PRINCIPAL — redesenhada (lógica intacta)
# ══════════════════════════════════════════════════════════════
class App(tk.Tk):
    """
    UI redesenhada seguindo a identidade visual Siemens Healthineers.
    Toda a lógica SAP + Excel da v3.0 permanece inalterada.

    Design: Variante A — Clean White + estrutura Petrol + acento Orange
    """

    def __init__(self):
        super().__init__()
        self.cfg = carregar_config()
        self.title("SAP Recon Automation · Siemens Healthineers")
        self.geometry("760x690")
        self.resizable(False, False)
        self.configure(bg=T_BG)   # fundo cinza muito claro
        self._apply_global_ttk()
        self._build()
        self._status_inicial()

    # ── Estilos ttk globais ───────────────────────────────────────
    def _apply_global_ttk(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("C.TCombobox",
                     fieldbackground=T_INPUT_BG,
                     background=T_INPUT_BG,
                     foreground=T_TEXT_MAIN,
                     selectbackground=T_PETROL,
                     selectforeground=T_WHITE,
                     bordercolor=T_BORDER,
                     relief="flat")
        s.configure("C.TSpinbox",
                     fieldbackground=T_INPUT_BG,
                     background=T_INPUT_BG,
                     foreground=T_TEXT_MAIN,
                     selectbackground=T_PETROL,
                     selectforeground=T_WHITE,
                     bordercolor=T_BORDER,
                     relief="flat")

    # ── Layout principal ──────────────────────────────────────────
    def _build(self):

        # ── 1. HEADER corporativo ────────────────────────────────
        # Barra Petrol com brand text e subtítulo
        hdr = tk.Frame(self, bg=T_PETROL, height=68)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        # Lado esquerdo: nome do produto
        left = tk.Frame(hdr, bg=T_PETROL)
        left.pack(side="left", padx=24, pady=0, fill="y")

        tk.Label(left, text="SAP Recon Automation",
                 bg=T_PETROL, fg=T_WHITE,
                 font=(FONT_BRAND[0], 16, "bold")).pack(anchor="sw", pady=(14, 0))
        tk.Label(left, text="Finance Reconciliation · Brazil",
                 bg=T_PETROL, fg="#B2DEDE",
                 font=(FONT_UI[0], 9)).pack(anchor="nw")

        # Lado direito: logotipo textual da empresa
        right = tk.Frame(hdr, bg=T_PETROL)
        right.pack(side="right", padx=24, fill="y")

        # Bloco de logo: "Siemens" pequeno + "Healthineers" em destaque
        logo_frame = tk.Frame(right, bg=T_PETROL)
        logo_frame.pack(anchor="e", pady=14)
        tk.Label(logo_frame, text="Siemens",
                 bg=T_PETROL, fg="#B2DEDE",
                 font=(FONT_BRAND[0], 8)).pack(anchor="e")
        tk.Label(logo_frame, text="Healthineers",
                 bg=T_PETROL, fg=T_WHITE,
                 font=(FONT_BRAND[0], 13, "bold")).pack(anchor="e")

        # Linha de acento Orange (3px) logo abaixo do header
        tk.Frame(self, bg=T_ORANGE, height=3).pack(fill="x")

        # ── 2. CARD: Período ─────────────────────────────────────
        c1 = self._card(mt=16)

        self._card_title(c1, "Selecione o Período")

        row_periodo = tk.Frame(c1, bg=T_SURFACE)
        row_periodo.pack(anchor="w", padx=20, pady=(4, 18))

        tk.Label(row_periodo, text="Mês:",
                 bg=T_SURFACE, fg=T_TEXT_MAIN,
                 font=(FONT_UI[0], 11)).pack(side="left")

        now = datetime.datetime.now()
        self.v_mes = tk.StringVar(value=MESES[now.month - 1])
        self.v_ano = tk.StringVar(value=str(now.year))

        ttk.Combobox(row_periodo, textvariable=self.v_mes,
                     values=MESES, width=14, state="readonly",
                     style="C.TCombobox").pack(side="left", padx=(8, 28))

        tk.Label(row_periodo, text="Ano:",
                 bg=T_SURFACE, fg=T_TEXT_MAIN,
                 font=(FONT_UI[0], 11)).pack(side="left")

        ttk.Spinbox(row_periodo, textvariable=self.v_ano,
                    from_=2020, to=2035, width=8,
                    style="C.TSpinbox").pack(side="left", padx=(8, 0))

        # ── 3. CARD: Variantes ────────────────────────────────────
        c2 = self._card(mt=10)
        self._card_title(c2, "O que será processado")

        # Cores de tag para cada variante (Petrol, Orange, muted)
        tag_cores = [T_PETROL, T_ORANGE, T_TEXT_MUTED]

        for i, v in enumerate(self.cfg["variantes"]):
            item = tk.Frame(c2, bg=T_SURFACE)
            item.pack(fill="x", padx=12, pady=3)

            # Indicador colorido lateral (3px)
            tk.Frame(item, bg=tag_cores[i], width=3).pack(side="left", fill="y")

            inner = tk.Frame(item, bg=T_SURFACE)
            inner.pack(side="left", fill="x", expand=True, padx=12, pady=8)

            tk.Label(inner, text=v["nome_variante"],
                     bg=T_SURFACE, fg=tag_cores[i],
                     font=(FONT_MONO[0], 10, "bold")).pack(side="left")
            tk.Label(inner, text=f"  {v['descricao']}",
                     bg=T_SURFACE, fg=T_TEXT_MAIN,
                     font=(FONT_UI[0], 10)).pack(side="left")
            tk.Label(inner, text=f"aba: {v['aba_excel']}",
                     bg=T_SURFACE, fg=T_TEXT_MUTED,
                     font=(FONT_UI[0], 9)).pack(side="right", padx=4)

        # Divisor sutil dentro do card
        tk.Frame(c2, bg=T_BORDER, height=1).pack(fill="x", padx=16, pady=(6, 0))

        # Badge informativo v3.0
        badge = tk.Frame(c2, bg=T_SURFACE)
        badge.pack(fill="x", padx=16, pady=(6, 14))
        tk.Label(badge,
                 text="✦  v3.0 · leitura direta do SAP · openpyxl · sem conflito de arquivo",
                 bg=T_SURFACE, fg=T_PETROL,
                 font=(FONT_UI[0], 8)).pack(side="left")

        # ── 4. BARRA DE AÇÕES ─────────────────────────────────────
        actions = tk.Frame(self, bg=T_BG)
        actions.pack(fill="x", padx=20, pady=14)

        # Botão principal CTA (Orange)
        self.btn = tk.Button(
            actions,
            text="  ▶   Executar Automação  ",
            bg=T_ORANGE, fg=T_WHITE,
            font=(FONT_UI[0], 13, "bold"),
            relief="flat", cursor="hand2",
            padx=20, pady=12,
            command=self._iniciar
        )
        self.btn.pack(side="left")
        self.btn.bind("<Enter>", lambda e: self.btn.config(bg=T_ORANGE_DARK))
        self.btn.bind("<Leave>", lambda e: self.btn.config(bg=T_ORANGE))

        # Botão secundário: Configurações
        btn_cfg = tk.Button(
            actions,
            text="  ⚙  Configurações  ",
            bg=T_WHITE, fg=T_TEXT_MAIN,
            font=(FONT_UI[0], 10),
            relief="flat", cursor="hand2",
            padx=14, pady=8, bd=1,
            highlightbackground=T_BORDER,
            command=self._config
        )
        btn_cfg.pack(side="left", padx=10)
        btn_cfg.bind("<Enter>", lambda e: btn_cfg.config(bg=T_BG, fg=T_PETROL))
        btn_cfg.bind("<Leave>", lambda e: btn_cfg.config(bg=T_WHITE, fg=T_TEXT_MAIN))

        # Botão terciário: Limpar log (alinhado à direita)
        btn_clear = tk.Button(
            actions,
            text="Limpar log",
            bg=T_BG, fg=T_TEXT_MUTED,
            font=(FONT_UI[0], 9),
            relief="flat", cursor="hand2",
            padx=10, pady=6,
            command=lambda: self.log_box.delete("1.0", "end")
        )
        btn_clear.pack(side="right")
        btn_clear.bind("<Enter>", lambda e: btn_clear.config(fg=T_TEXT_SEC))
        btn_clear.bind("<Leave>", lambda e: btn_clear.config(fg=T_TEXT_MUTED))

        # ── 5. PAINEL DE LOG ──────────────────────────────────────
        log_header = tk.Frame(self, bg=T_BG)
        log_header.pack(fill="x", padx=20)
        tk.Label(log_header, text="Log de Execução",
                 bg=T_BG, fg=T_TEXT_MUTED,
                 font=(FONT_UI[0], 8, "bold")).pack(side="left")

        # Container do log com borda sutil
        log_container = tk.Frame(self,
                                  bg=T_WHITE,
                                  highlightbackground=T_BORDER,
                                  highlightthickness=1)
        log_container.pack(fill="both", expand=True, padx=20, pady=(4, 0))

        self.log_box = scrolledtext.ScrolledText(
            log_container,
            bg=T_LOG_BG, fg=T_LOG_FG,
            font=(FONT_MONO[0], 9),
            relief="flat", bd=0,
            padx=14, pady=10,
            height=11,
            wrap="word"
        )
        self.log_box.pack(fill="both", expand=True)

        # ── 6. BARRA DE STATUS ───────────────────────────────────
        self.v_status = tk.StringVar(value="Pronto.")
        status_bar = tk.Frame(self, bg=T_BORDER, height=1)
        status_bar.pack(fill="x")
        tk.Label(self, textvariable=self.v_status,
                 bg=T_WHITE, fg=T_TEXT_MUTED,
                 font=(FONT_UI[0], 8),
                 anchor="w", padx=14, pady=4
                 ).pack(fill="x")

    # ── Helpers visuais ───────────────────────────────────────────

    def _card(self, mt=0):
        """Cria um card branco com sombra suave via borda."""
        outer = tk.Frame(self, bg=T_BG)
        outer.pack(fill="x", padx=20, pady=(mt, 0))
        inner = tk.Frame(outer, bg=T_SURFACE,
                         highlightbackground=T_BORDER,
                         highlightthickness=1)
        inner.pack(fill="x")
        return inner

    @staticmethod
    def _card_title(card, txt):
        """Título interno de card em Petrol, com linha separadora abaixo."""
        tk.Label(card, text=txt,
                 bg=T_SURFACE, fg=T_PETROL,
                 font=(FONT_UI[0], 10, "bold"),
                 padx=20, pady=10).pack(anchor="w")
        tk.Frame(card, bg=T_BORDER, height=1).pack(fill="x", padx=0)

    # ── Lógica (intacta da v3.0) ──────────────────────────────────

    def _status_inicial(self):
        if ERRO_WIN32:
            self.log("❌  pywin32 não instalado  →  pip install pywin32")
        if ERRO_OPENPYXL:
            self.log("❌  openpyxl não instalado  →  pip install openpyxl")
        if not self.cfg.get("arquivo_excel"):
            self.log("⚠  Excel não configurado  →  clique em Configurações")
        else:
            self.log(f"✅  Excel: {os.path.basename(self.cfg['arquivo_excel'])}")
        if not ERRO_WIN32 and not ERRO_OPENPYXL:
            self.log("✅  Bibliotecas OK")
        self.log("\n▶  Selecione o mês/ano e clique Executar Automação")
        self.log("✦  v3.0: leitura direta do SAP · sem exportar arquivo · sem conflito Excel")

    def log(self, msg):
        h = datetime.datetime.now().strftime("%H:%M:%S")
        self.log_box.insert("end", f"[{h}]  {msg}\n")
        self.log_box.see("end")
        self.update_idletasks()

    def _iniciar(self):
        self.btn.config(state="disabled", bg=T_TEXT_MUTED,
                        text="  ⏳  Processando...  ")
        self.v_status.set("Executando automação...")
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self):
        mes = MESES.index(self.v_mes.get()) + 1
        ano = int(self.v_ano.get())
        try:
            self.log("\n" + "─" * 50)
            self.log(f"▶  INICIANDO  —  {MESES[mes-1].upper()} / {ano}")
            self.log("─" * 50 + "\n")

            sap = AutomacaoSAP(self.cfg, self.log)
            sap.conectar()

            resultados = []
            for i, v in enumerate(self.cfg["variantes"], 1):
                self.log(f"── [{i}/3]  {v['descricao']} ──")
                dados = sap.rodar_variante(v, mes, ano, self.cfg["pasta_temporaria"])
                resultados.append((v, dados))
                self.log("")

            self.log("─" * 50)
            excel = GerenciadorExcel(self.cfg, self.log)
            excel.importar_tudo(resultados, mes, ano)

            self.log("\n" + "─" * 50)
            self.log(f"✅  CONCLUÍDO  —  {MESES[mes-1]} / {ano}")
            self.log("─" * 50)
            self.v_status.set(f"✅  Concluído  —  {MESES[mes-1]} / {ano}")

            messagebox.showinfo(
                "Concluído",
                f"Dados atualizados com sucesso!\n\n"
                f"Período:  {MESES[mes-1]} / {ano}\n"
                f"Arquivo:  {os.path.basename(self.cfg.get('arquivo_excel', ''))}\n\n"
                f"Abas atualizadas:\n"
                f"  • f.01_USD\n  • f.01_BRL\n  • f.01_ZS_BRL"
            )

        except Exception as e:
            self.log(f"\n❌  ERRO:  {e}")
            self.log(traceback.format_exc())
            self.v_status.set("❌  Erro — veja o log")
            messagebox.showerror("Erro", f"{e}\n\nVeja o log para detalhes.")

        finally:
            self.btn.config(state="normal", bg=T_ORANGE,
                            text="  ▶   Executar Automação  ")

    def _config(self):
        JanelaConfiguracoes(self, self.cfg)


# ══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    App().mainloop()
    
import os
from flask import Flask, render_template, request, jsonify, Response, redirect, url_for, flash
import pandas as pd
import gspread
from datetime import datetime, timedelta
import uuid
import time
import unicodedata






_CACHE_BAIXAS_DIA = {}
_TTL_CACHE_BAIXAS = 25  # segundos


def _parse_qtd(valor):
    if valor is None or valor == "":
        return 0.0
    s = str(valor).strip().replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _ler_aba_movimentacao_cache(data_mov):
    agora = time.time()
    entrada = _CACHE_BAIXAS_DIA.get(data_mov)
    if entrada and (agora - entrada["ts"]) < _TTL_CACHE_BAIXAS:
        return entrada["linhas"]

    gc = conectar_google_sheets()
    if not gc:
        return None

    planilha = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
    try:
        aba = planilha.worksheet(data_mov)
    except Exception:
        _CACHE_BAIXAS_DIA[data_mov] = {"ts": agora, "linhas": []}
        return []

    linhas = aba.get_all_values()
    _CACHE_BAIXAS_DIA[data_mov] = {"ts": agora, "linhas": linhas}
    return linhas





NOME_ABA_USUARIOS = 'usuario'
app = Flask(__name__)

NOME_PLANILHA_PRODUTOS = 'produtos_oficiais'
NOME_PLANILHA_MOVIMENTACAO = 'MOVIMENTACAO_NOMUS'
NOME_PLANILHA_ETIQUETA_PROPRIA = 'etiqueta'
NOME_PLANILHA_ACESSORIOS = 'acessorios_movimentacao'
NOME_PLANILHA_RECEBIMENTO = 'recebimento_mercadoria'

produtos_cache = []
codigos_validos_set = set()

_GC_CACHE = {"client": None, "ts": 0.0}
_TTL_GC_CACHE = 900  # 15 min
_PLANILHA_CACHE = {}
_TTL_PLANILHA_CACHE = 300  # 5 min



NOME_ABA_MOVIMENTACAO = 'movimentacao'

CABECALHO_MOV = [
    "ID", "Data", "Código", "Quantidade", "Tipo",
    "Status", "Inventario Feito", "IVE", "Saldo ERP"
]

_CACHE_MOV_ABA = {"linhas": None, "ts": 0.0}
_TTL_CACHE_MOV_ABA = 25  # segundos


def invalidar_cache_movimentacoes():
    _CACHE_MOV_ABA["linhas"] = None
    _CACHE_MOV_ABA["ts"] = 0.0
    if isinstance(_CACHE_BAIXAS_DIA, dict):
        _CACHE_BAIXAS_DIA.clear()


def obter_aba_movimentacoes(spreadsheet, criar=True):
    try:
        aba = _executar_sheets_com_retry(
            lambda: spreadsheet.worksheet(NOME_ABA_MOVIMENTACAO),
            tentativas=2,
        )
    except gspread.exceptions.WorksheetNotFound:
        if not criar:
            return None
        aba = _executar_sheets_com_retry(
            lambda: spreadsheet.add_worksheet(
                title=NOME_ABA_MOVIMENTACAO,
                rows="5000",
                cols=str(len(CABECALHO_MOV)),
            ),
            tentativas=2,
        )
        _executar_sheets_com_retry(
            lambda: aba.append_row(CABECALHO_MOV, value_input_option="USER_ENTERED"),
            tentativas=2,
        )
        return aba

    linhas = _executar_sheets_com_retry(lambda: aba.get_all_values(), tentativas=2)
    if not linhas and criar:
        _executar_sheets_com_retry(
            lambda: aba.append_row(CABECALHO_MOV, value_input_option="USER_ENTERED"),
            tentativas=2,
        )
    return aba


def ler_movimentacoes_com_cache(spreadsheet, forcar=False):
    agora = time.time()
    if (
        not forcar
        and _CACHE_MOV_ABA["linhas"] is not None
        and (agora - _CACHE_MOV_ABA["ts"]) < _TTL_CACHE_MOV_ABA
    ):
        return _CACHE_MOV_ABA["linhas"]

    aba = obter_aba_movimentacoes(spreadsheet, criar=False)
    if not aba:
        _CACHE_MOV_ABA["linhas"] = []
        _CACHE_MOV_ABA["ts"] = agora
        return []

    linhas = _executar_sheets_com_retry(lambda: aba.get_all_values(), tentativas=2)
    _CACHE_MOV_ABA["linhas"] = linhas or []
    _CACHE_MOV_ABA["ts"] = agora
    return _CACHE_MOV_ABA["linhas"]


def salvar_lote_movimentacoes(spreadsheet, linhas_prontas, atualizacoes=None):
    atualizacoes = atualizacoes or []
    linhas_prontas = linhas_prontas or []

    aba = obter_aba_movimentacoes(spreadsheet, criar=True)
    if atualizacoes:
        _executar_sheets_com_retry(
            lambda: aba.batch_update(atualizacoes, value_input_option="USER_ENTERED"),
            tentativas=3,
        )
    if linhas_prontas:
        _executar_sheets_com_retry(
            lambda: aba.append_rows(linhas_prontas, value_input_option="USER_ENTERED"),
            tentativas=3,
        )
    invalidar_cache_movimentacoes()
    return aba


def _normalizar_data_iso(valor):
    s = str(valor or "").strip().split(" ")[0].split("T")[0]
    try:
        return datetime.strptime(s, "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        return ""


def consultar_movimentacoes_por_periodo(spreadsheet, data_inicio_str, data_fim_str, forcar=False):
    dt_ini = datetime.strptime(str(data_inicio_str).strip(), "%Y-%m-%d")
    dt_fim = datetime.strptime(str(data_fim_str).strip(), "%Y-%m-%d")

    linhas = ler_movimentacoes_com_cache(spreadsheet, forcar=forcar)
    if not linhas or len(linhas) < 2:
        return [], []

    cab = [_norm_col(c) for c in linhas[0]]
    idx_data = cab.index("DATA") if "DATA" in cab else 1

    resultados = []
    for idx in range(1, len(linhas)):
        row = linhas[idx]
        if not any(row):
            continue
        row_ext = row + [""] * (max(len(CABECALHO_MOV), len(cab)) - len(row))
        data_iso = _normalizar_data_iso(row_ext[idx_data])
        if not data_iso:
            continue
        dt_row = datetime.strptime(data_iso, "%Y-%m-%d")
        if dt_ini <= dt_row <= dt_fim:
            resultados.append((idx + 1, data_iso, row_ext))

    return cab, resultados



def conectar_google_sheets():
    agora = time.time()
    if _GC_CACHE["client"] is not None and (agora - _GC_CACHE["ts"]) < _TTL_GC_CACHE:
        return _GC_CACHE["client"]
    try:
        gc = gspread.service_account(filename='credenciais.json')
        _GC_CACHE["client"] = gc
        _GC_CACHE["ts"] = agora
        return gc
    except Exception as e:
        print(f"[ERRO] Falha ao autenticar com o Google Sheets: {e}")
        return None


def abrir_planilha_cache(nome_planilha, gc=None):
    agora = time.time()
    entrada = _PLANILHA_CACHE.get(nome_planilha)
    if entrada and (agora - entrada["ts"]) < _TTL_PLANILHA_CACHE:
        return entrada["planilha"]

    cliente = gc or conectar_google_sheets()
    if not cliente:
        return None

    planilha = _executar_sheets_com_retry(lambda: cliente.open(nome_planilha), tentativas=2)
    _PLANILHA_CACHE[nome_planilha] = {"planilha": planilha, "ts": agora}
    return planilha

def carregar_base_produtos():
    global produtos_cache, codigos_validos_set
    try:
        gc = conectar_google_sheets()
        if not gc:
            return
        
        planilha = abrir_planilha_cache(NOME_PLANILHA_PRODUTOS)
        sheet = planilha.sheet1
        dados = sheet.get_all_records()
        df = pd.DataFrame(dados)
        
        produtos_cache = []
        codigos_validos_set = set()
        for _, row in df.iterrows():
            codigo = str(row.get('CODIGO', '')).strip()
            descricao = str(row.get('DESCRICAO', '')).strip()
            if codigo and codigo != 'nan':
                produtos_cache.append({'codigo': codigo, 'descricao': descricao})
                codigos_validos_set.add(codigo)
                
        print(f"[INFO] {len(produtos_cache)} produtos carregados com sucesso!")
    except Exception as e:
        print(f"[ERRO] Falha ao carregar produtos: {e}")

carregar_base_produtos()

@app.route('/')
def index():
    return render_template('index.html')

@app.route("/buscar_produtos")
def buscar_produtos():
    termo = (request.args.get("termo") or "").strip().lower()
    if not produtos_cache:
        try:
            carregar_base_produtos()
        except Exception:
            app.logger.exception("Falha ao recarregar base de produtos")
            return jsonify({"erro": "falha_base_produtos", "itens": []}), 500

    if not termo:
        return jsonify(produtos_cache[:30])

    resultados = [
        p for p in produtos_cache
        if termo in str(p.get("codigo", "")).lower()
        or termo in str(p.get("descricao", "")).lower()
    ]
    return jsonify(resultados[:30])


@app.route('/salvar_lote', methods=['POST'])
def salvar_lote():
    dados = request.get_json(silent=True) or {}
    data_lote = str(dados.get('data') or '').strip()
    itens = dados.get('itens', [])

    if not data_lote or not isinstance(itens, list) or not itens:
        return jsonify({'sucesso': False, 'mensagem': 'Data ou itens não informados!'})

    try:
        codigos_validos_upper = {str(c).strip().upper() for c in codigos_validos_set}
        for item in itens:
            cod_item = str(item.get('CODIGO', '')).strip().upper()
            if cod_item not in codigos_validos_upper:
                return jsonify({
                    'sucesso': False,
                    'mensagem': f'Bloqueado! O código "{cod_item}" não existe na lista oficial.'
                })

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'})

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)

        import uuid
        sheet_mov = obter_aba_movimentacoes(planilha_mov, criar=True)
        linhas_atuais = ler_movimentacoes_com_cache(planilha_mov, forcar=True)

        cab = [_norm_col(c) for c in linhas_atuais[0]] if linhas_atuais else []
        idx_data = cab.index('DATA') if 'DATA' in cab else 1
        idx_cod = cab.index('CÓDIGO') if 'CÓDIGO' in cab else (cab.index('CODIGO') if 'CODIGO' in cab else 2)
        idx_qtd = cab.index('QUANTIDADE') if 'QUANTIDADE' in cab else 3
        idx_tipo = cab.index('TIPO') if 'TIPO' in cab else 4
        col_qtd_1based = idx_qtd + 1

        # Mapeia existentes apenas da MESMA data: (data_lote, codigo, tipo_lower)
        existentes = {}
        for i, row in enumerate(linhas_atuais[1:], start=2):
            if not any(row):
                continue
            dt_ex = _normalizar_data_iso(row[idx_data]) if len(row) > idx_data else ''
            cod_ex = str(row[idx_cod]).strip().upper() if len(row) > idx_cod else ''
            tipo_ex = str(row[idx_tipo]).strip().lower() if len(row) > idx_tipo else ''
            if dt_ex == data_lote and cod_ex:
                existentes[(dt_ex, cod_ex, tipo_ex)] = {
                    'linha': i,
                    'coluna_qtd': col_qtd_1based,
                    'qtd_linha': _parse_qtd(row[idx_qtd] if len(row) > idx_qtd else 0),
                }

        ultima_linha_ocupada = len(linhas_atuais) if linhas_atuais else 1
        if ultima_linha_ocupada < 1:
            ultima_linha_ocupada = 1
        proxima_linha = ultima_linha_ocupada + 1

        atualizacoes = []
        linhas_para_adicionar = []
        somados = 0
        novos = 0

        for item in itens:
            codigo = str(item.get('CODIGO', '')).strip().upper()
            quantidade = _parse_qtd(item.get('QUANTIDADE', 1))
            tipo = str(item.get('TIPO', 'Baixa Diaria')).strip() or 'Baixa Diaria'
            modo = str(item.get('MODO_DUPLICIDADE', '')).strip().lower()

            chave = (data_lote, codigo, tipo.lower())
            achado = existentes.get(chave)

            if achado and modo != 'nova':
                total = round(achado['qtd_linha'] + quantidade, 4)
                achado['qtd_linha'] = total
                valor_sheet = int(total) if float(total).is_integer() else total

                if achado.get('linha') is not None:
                    atualizacoes.append({
                        'range': gspread.utils.rowcol_to_a1(achado['linha'], achado['coluna_qtd']),
                        'values': [[valor_sheet]]
                    })
                else:
                    # Soma dentro do próprio lote em uma linha ainda não gravada
                    for linha_pend in linhas_para_adicionar:
                        if (
                            linha_pend[1] == data_lote
                            and linha_pend[2] == codigo
                            and str(linha_pend[4]).strip().lower() == tipo.lower()
                        ):
                            linha_pend[3] = valor_sheet
                            break
                somados += 1
                continue

            status = 'Não'
            inventario_feito = 'Não'
            ive_val = 'Não'
            saldo_erp = ''
            row_id = str(uuid.uuid4())[:8]

            valor_qtd = int(quantidade) if float(quantidade).is_integer() else quantidade
            linhas_para_adicionar.append([
                row_id, data_lote, codigo, valor_qtd, tipo,
                status, inventario_feito, ive_val, saldo_erp
            ])
            novos += 1

            existentes[chave] = {
                'linha': None,
                'coluna_qtd': col_qtd_1based,
                'qtd_linha': float(quantidade)
            }
            proxima_linha += 1

        salvar_lote_movimentacoes(
            planilha_mov,
            linhas_para_adicionar,
            atualizacoes=atualizacoes,
        )

        return jsonify({
            'sucesso': True,
            'somados': somados,
            'novos': novos,
            'mensagem': (
                f'Sucesso! {novos} novo(s) e {somados} somado(s) '
                f'na aba {NOME_ABA_MOVIMENTACAO} em MOVIMENTACAO_NOMUS.'
            )
        })

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao processar: {str(e)}'})


@app.route('/atualizar_status_lote_por_id', methods=['POST'])
def atualizar_status_lote_por_id():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        if not dados:
            return jsonify({'sucesso': False, 'mensagem': 'Dados inválidos enviados.'}), 400

        data_consulta = str(dados.get('data', '')).strip()
        ids_selecionados = [str(i).strip() for i in dados.get('ids', []) if str(i).strip()]
        novo_status = str(dados.get('status', 'Não')).strip()

        if not ids_selecionados:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum item selecionado.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        aba = obter_aba_movimentacoes(planilha, criar=False)
        if not aba:
            return jsonify({'sucesso': False, 'mensagem': f'Aba "{NOME_ABA_MOVIMENTACAO}" não encontrada.'}), 400

        linhas_planilha = _executar_sheets_com_retry(lambda: aba.get_all_values(), tentativas=2)
        if not linhas_planilha or len(linhas_planilha) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'A planilha está vazia.'}), 400

        cabecalhos = [_norm_col(c) for c in linhas_planilha[0]]

        if "ID" not in cabecalhos or "STATUS" not in cabecalhos:
            return jsonify({'sucesso': False, 'mensagem': 'Colunas ID ou STATUS não encontradas na planilha.'}), 400

        col_id_idx = cabecalhos.index("ID") + 1
        col_status_idx = cabecalhos.index("STATUS") + 1
        col_data_idx = cabecalhos.index("DATA") + 1 if "DATA" in cabecalhos else None

        data_alvo_iso = _normalizar_data_iso(data_consulta) if data_consulta else ""
        ids_set = set(ids_selecionados)

        cell_updates = []
        contador = 0

        for idx_l in range(1, len(linhas_planilha)):
            linha = linhas_planilha[idx_l]
            if not any(linha):
                continue

            id_celula = str(linha[col_id_idx - 1]).strip() if len(linha) >= col_id_idx else ""
            if id_celula not in ids_set:
                continue

            if col_data_idx is not None and data_alvo_iso:
                data_celula_iso = _normalizar_data_iso(linha[col_data_idx - 1]) if len(linha) >= col_data_idx else ""
                if data_celula_iso and data_celula_iso != data_alvo_iso:
                    continue

            cell_address = gspread.utils.rowcol_to_a1(idx_l + 1, col_status_idx)
            cell_updates.append({
                'range': cell_address,
                'values': [[novo_status]]
            })
            contador += 1

        if cell_updates:
            _executar_sheets_com_retry(
                lambda: aba.batch_update(cell_updates, value_input_option='USER_ENTERED'),
                tentativas=3,
            )
            invalidar_cache_movimentacoes()

        return jsonify({'sucesso': True, 'mensagem': f'Status atualizado com sucesso em {contador} item(ns)!'})

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro interno no servidor: {str(e)}'}), 500




@app.route('/consultar_movimentacao', methods=['GET'])
def consultar_movimentacao():
    inicio_str = request.args.get('inicio')
    fim_str = request.args.get('fim')

    if not inicio_str or not fim_str:
        return jsonify({'sucesso': False, 'mensagem': 'Data de início e fim são obrigatórias.'}), 400

    try:
        datetime.strptime(inicio_str.strip(), '%Y-%m-%d')
        datetime.strptime(fim_str.strip(), '%Y-%m-%d')

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        cabecalhos, resultados = consultar_movimentacoes_por_periodo(
            planilha_mov,
            inicio_str.strip(),
            fim_str.strip(),
        )

        lista_itens = []
        for linha_num, data_iso, row in resultados:
            row_id = ''
            if "ID" in cabecalhos and len(row) > cabecalhos.index("ID"):
                row_id = str(row[cabecalhos.index("ID")]).strip()
            if not row_id:
                row_id = f"{data_iso}_{linha_num - 1}"

            codigo_val = ''
            for h in ["CÓDIGO", "CODIGO"]:
                if h in cabecalhos and len(row) > cabecalhos.index(h):
                    codigo_val = str(row[cabecalhos.index(h)]).strip()
                    break
            if not codigo_val and len(row) > 2:
                codigo_val = str(row[2]).strip()

            qtd_val = 1
            for h in ["QUANTIDADE"]:
                if h in cabecalhos and len(row) > cabecalhos.index(h):
                    try:
                        qtd_val = int(float(str(row[cabecalhos.index(h)]).replace(',', '.')))
                    except Exception:
                        qtd_val = 1
                    break

            tipo_val = 'Baixa Diaria'
            for h in ["TIPO"]:
                if h in cabecalhos and len(row) > cabecalhos.index(h):
                    tipo_val = str(row[cabecalhos.index(h)]).strip()
                    break
            if not tipo_val and len(row) > 4:
                tipo_val = str(row[4]).strip()

            status_val = ''
            for h in ["STATUS"]:
                if h in cabecalhos and len(row) > cabecalhos.index(h):
                    status_val = str(row[cabecalhos.index(h)]).strip()
                    break

            lista_itens.append({
                "ID": row_id,
                "Data": data_iso,
                "Código": codigo_val,
                "Quantidade": qtd_val,
                "Tipo": tipo_val,
                "Status": status_val,
                "Aba": NOME_ABA_MOVIMENTACAO,
                "Linha": linha_num,
            })

        return jsonify({'sucesso': True, 'itens': lista_itens})

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500




@app.route('/excluir_movimentacao', methods=['POST'])
def excluir_movimentacao():
    dados = request.get_json(force=True, silent=True) or {}
    data_mov = str(dados.get('data') or '').strip()
    row_id = str(dados.get('id', '')).strip()

    if not data_mov or not row_id:
        return jsonify({'sucesso': False, 'mensagem': 'Data ou ID não informados!'})

    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'})

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        sheet_mov = obter_aba_movimentacoes(planilha_mov, criar=False)
        if not sheet_mov:
            return jsonify({'sucesso': False, 'mensagem': f'Aba "{NOME_ABA_MOVIMENTACAO}" não encontrada.'})

        linhas = sheet_mov.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Aba vazia.'})

        cabecalhos = [str(c).strip().upper() for c in linhas[0]]

        if "ID" not in cabecalhos:
            return jsonify({'sucesso': False, 'mensagem': 'Coluna ID não encontrada na planilha.'})

        col_id_idx = cabecalhos.index("ID") + 1
        col_data_idx = cabecalhos.index("DATA") + 1 if "DATA" in cabecalhos else None

        linha_encontrada = -1
        for idx in range(1, len(linhas)):
            row = linhas[idx]
            val_id = str(row[col_id_idx - 1]).strip() if len(row) >= col_id_idx else ""
            if val_id != row_id:
                continue

            if col_data_idx is not None:
                val_data = _normalizar_data_iso(row[col_data_idx - 1]) if len(row) >= col_data_idx else ""
                if val_data and val_data != _normalizar_data_iso(data_mov):
                    continue

            linha_encontrada = idx + 1
            break

        if linha_encontrada != -1:
            _executar_sheets_com_retry(
                lambda: sheet_mov.delete_rows(linha_encontrada),
                tentativas=3,
            )
            invalidar_cache_movimentacoes()
            return jsonify({'sucesso': True, 'mensagem': 'Item excluído com sucesso da planilha!'})
        else:
            return jsonify({'sucesso': False, 'mensagem': 'Item não encontrado pelo ID na planilha.'})

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao excluir: {str(e)}'})


@app.route('/editar_movimentacao', methods=['POST'])
def editar_movimentacao():
    dados = request.get_json(force=True, silent=True) or {}
    data_mov = str(dados.get('data') or '').strip()
    row_id = str(dados.get('id', '')).strip()
    nova_quantidade = dados.get('quantidade')

    if not data_mov or not row_id or nova_quantidade is None:
        return jsonify({'sucesso': False, 'mensagem': 'Dados incompletos!'})

    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'})

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        sheet_mov = obter_aba_movimentacoes(planilha_mov, criar=False)
        if not sheet_mov:
            return jsonify({'sucesso': False, 'mensagem': f'Aba "{NOME_ABA_MOVIMENTACAO}" não encontrada.'})

        linhas = sheet_mov.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Aba vazia.'})

        cabecalhos = [str(c).strip().upper() for c in linhas[0]]

        if "ID" not in cabecalhos or "QUANTIDADE" not in cabecalhos:
            return jsonify({'sucesso': False, 'mensagem': 'Colunas ID ou QUANTIDADE não encontradas.'})

        col_id_idx = cabecalhos.index("ID") + 1
        col_qtd_idx = cabecalhos.index("QUANTIDADE") + 1
        col_data_idx = cabecalhos.index("DATA") + 1 if "DATA" in cabecalhos else None

        linha_encontrada = -1
        for idx in range(1, len(linhas)):
            row = linhas[idx]
            val_id = str(row[col_id_idx - 1]).strip() if len(row) >= col_id_idx else ""
            if val_id != row_id:
                continue

            if col_data_idx is not None:
                val_data = _normalizar_data_iso(row[col_data_idx - 1]) if len(row) >= col_data_idx else ""
                if val_data and val_data != _normalizar_data_iso(data_mov):
                    continue

            linha_encontrada = idx + 1
            break

        if linha_encontrada != -1:
            qtd_tratada = _parse_qtd(nova_quantidade)
            valor_sheet = int(qtd_tratada) if float(qtd_tratada).is_integer() else qtd_tratada
            _executar_sheets_com_retry(
                lambda: sheet_mov.update_cell(linha_encontrada, col_qtd_idx, valor_sheet),
                tentativas=3,
            )
            invalidar_cache_movimentacoes()
            return jsonify({'sucesso': True, 'mensagem': 'Quantidade atualizada com sucesso!'})
        else:
            return jsonify({'sucesso': False, 'mensagem': 'Item não encontrado pelo ID na planilha.'})

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao editar: {str(e)}'})




# --- ROTAS PARA A ABA DE INVENTÁRIO ---

@app.route('/consultar_inventario_periodo', methods=['GET'])
def consultar_inventario_periodo():
    inicio_str = request.args.get('inicio')
    fim_str = request.args.get('fim')
    
    if not inicio_str or not fim_str:
        return jsonify({'sucesso': False, 'mensagem': 'Datas de início e fim são obrigatórias.'}), 400
    
    try:
        data_inicio = datetime.strptime(inicio_str, '%Y-%m-%d')
        data_fim = datetime.strptime(fim_str, '%Y-%m-%d')
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'})

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        todos_itens = []
        todas_abas = planilha_mov.worksheets()
        
        for aba in todas_abas:
            nome_aba = aba.title.strip()
            try:
                data_aba = datetime.strptime(nome_aba, '%Y-%m-%d')
                
                if data_inicio <= data_aba <= data_fim:
                    linhas = aba.get_all_values()
                    if not linhas or len(linhas) < 2:
                        continue
                    
                    cabecalhos = [str(c).strip().upper() for c in linhas[0]]
                    
                    for index in range(1, len(linhas)):
                        row = linhas[index]
                        if not any(row):
                            continue
                        
                        linha_planilha = index + 1
                        
                        # Tipo
                        tipo_val = 'Baixa Diaria'
                        if "TIPO" in cabecalhos and len(row) > cabecalhos.index("TIPO"):
                            tipo_val = row[cabecalhos.index("TIPO")].strip()
                        elif len(row) > 4:
                            tipo_val = row[4].strip()

                        # REGRA 1: Não permite que "Aproveitamento de Sucata" apareça no inventário
                        if tipo_val.upper() == 'APROVEITAMENTO DE SUCATA':
                            continue

                        # ID
                        row_id = ''
                        if "ID" in cabecalhos and len(row) > cabecalhos.index("ID"):
                            row_id = row[cabecalhos.index("ID")].strip()
                        if not row_id:
                            row_id = f"{nome_aba}_l{linha_planilha}"

                        # Código
                        codigo_val = ''
                        if "CÓDIGO" in cabecalhos and len(row) > cabecalhos.index("CÓDIGO"):
                            codigo_val = row[cabecalhos.index("CÓDIGO")].strip()
                        elif "CODIGO" in cabecalhos and len(row) > cabecalhos.index("CODIGO"):
                            codigo_val = row[cabecalhos.index("CODIGO")].strip()
                        elif len(row) > 2:
                            codigo_val = row[2].strip()

                        # Quantidade
                        qtd_val = 1
                        if "QUANTIDADE" in cabecalhos and len(row) > cabecalhos.index("QUANTIDADE"):
                            qtd_val = row[cabecalhos.index("QUANTIDADE")].strip()
                        elif len(row) > 3:
                            qtd_val = row[3].strip()

                        # Status
                        status_val = 'Não'
                        if "STATUS" in cabecalhos and len(row) > cabecalhos.index("STATUS"):
                            status_val = row[cabecalhos.index("STATUS")].strip() or 'Não'
                        elif len(row) > 5:
                            status_val = row[5].strip() or 'Não'
                        
                        # Inventário Feito (REGRA 2: se estiver vazio, padrão é 'Não')
                        inv_val = ''
                        for h_nome in ['INVENTARIO FEITO', 'INVENTARIO']:
                            if h_nome in cabecalhos and len(row) > cabecalhos.index(h_nome):
                                inv_val = row[cabecalhos.index(h_nome)].strip()
                                break
                        if not inv_val and len(row) > 6:
                            inv_val = row[6].strip()
                        if not inv_val:
                            inv_val = 'Não'

                        # IVE (REGRA 2: se estiver vazio, padrão é 'Não')
                        ive_val = ''
                        if "IVE" in cabecalhos and len(row) > cabecalhos.index("IVE"):
                            ive_val = row[cabecalhos.index("IVE")].strip()
                        if not ive_val:
                            ive_val = 'Não'

                        # Status ERP
                        erp_val = ''
                        if "STATUS_ERP" in cabecalhos and len(row) > cabecalhos.index("STATUS_ERP"):
                            erp_val = row[cabecalhos.index("STATUS_ERP")].strip()

                        # Saldo ERP (Coluna I / Coluna 9)
                        saldo_erp_val = ''
                        if len(row) >= 9:
                            saldo_erp_val = str(row[8]).strip()

                        item_formatado = {
                            "ID": row_id,
                            "Linha": linha_planilha,
                            "Aba": nome_aba,
                            "Data": nome_aba,
                            "Codigo": codigo_val,
                            "Quantidade": qtd_val,
                            "Tipo": tipo_val,
                            "Status": status_val,
                            "InventarioFeito": inv_val,
                            "IVE": ive_val,
                            "Status_ERP": erp_val,
                            "Saldo_ERP": saldo_erp_val
                        }
                        todos_itens.append(item_formatado)
            except ValueError:
                continue
            except Exception:
                pass
                
        return jsonify({'sucesso': True, 'itens': todos_itens})
    
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500








@app.route('/atualizar_inventario', methods=['POST'])
def atualizar_inventario():
    dados = request.get_json(force=True, silent=True) or {}
    
    aba = dados.get('aba')
    linha = dados.get('linha')
    novo_status = dados.get('inventarioFeito') or dados.get('status')
    
    if not aba or linha is None or not novo_status:
        return jsonify({'sucesso': False, 'mensagem': 'Dados incompletos.'}), 400
        
    try:
        linha_int = int(linha)

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        sheet_mov = planilha_mov.worksheet(aba)
        
        cabecalho = [str(col).upper().strip() for col in sheet_mov.row_values(1)]
        coluna_idx = None
        
        # Procura exclusivamente pelo cabeçalho de Inventario Feito
        for idx, col in enumerate(cabecalho):
            if col in ['INVENTARIO FEITO', 'INVENTÁRIO FEITO']:
                coluna_idx = idx + 1
                break
                
        # Se não existir, fixa obrigatoriamente na Coluna G (índice 7)
        if not coluna_idx:
            coluna_idx = 7
            while sheet_mov.col_count < coluna_idx:
                sheet_mov.add_cols(1)
            sheet_mov.update_cell(1, coluna_idx, 'Inventario Feito')
            
        sheet_mov.update_cell(linha_int, coluna_idx, str(novo_status))
        
        return jsonify({'sucesso': True, 'mensagem': 'Inventário atualizado com sucesso na planilha!'})
        
    except Exception as e:
        print(f"Erro ao atualizar inventário na planilha: {str(e)}")
        return jsonify({'sucesso': False, 'mensagem': f"Erro interno: {str(e)}"}), 500


@app.route('/exportar_excel_inventario', methods=['GET'])
def exportar_excel_inventario():
    inicio_str = request.args.get('inicio')
    fim_str = request.args.get('fim')
    filtro_classificacao = request.args.get('classificacao', 'TODOS')
    filtro_status = request.args.get('status', 'TODOS')

    if not inicio_str or not fim_str:
        return "Datas não informadas.", 400

    try:
        data_inicio = datetime.strptime(inicio_str, '%Y-%m-%d')
        data_fim = datetime.strptime(fim_str, '%Y-%m-%d')

        gc = conectar_google_sheets()
        if not gc:
            return "Erro de conexão com o Google Sheets.", 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        
        delta = timedelta(days=1)
        datas_para_consultar = []
        atual = data_inicio
        while atual <= data_fim:
            datas_para_consultar.append(atual.strftime('%Y-%m-%d'))
            atual += delta

        import csv
        from io import StringIO
        from flask import Response

        output = StringIO()
        writer = csv.writer(output, delimiter=';')
        
        # Cabeçalho do CSV
        writer.writerow(['Data', 'Código', 'Quantidade', 'Tipo', 'Classificação', 'Inventário Feito'])

        for data_aba in datas_para_consultar:
            try:
                sheet_mov = planilha_mov.worksheet(data_aba)
                linhas = sheet_mov.get_all_values()
                if not linhas or len(linhas) < 2:
                    continue
                
                cabecalhos = [str(c).strip().upper() for c in linhas[0]]
                
                for idx in range(1, len(linhas)):
                    row = linhas[idx]
                    if not any(row):
                        continue
                    
                    codigo_val = ''
                    if "CÓDIGO" in cabecalhos and len(row) > cabecalhos.index("CÓDIGO"):
                        codigo_val = row[cabecalhos.index("CÓDIGO")]
                    elif "CODIGO" in cabecalhos and len(row) > cabecalhos.index("CODIGO"):
                        codigo_val = row[cabecalhos.index("CODIGO")]
                    elif len(row) > 2:
                        codigo_val = row[2]

                    qtd_val = "1"
                    if "QUANTIDADE" in cabecalhos and len(row) > cabecalhos.index("QUANTIDADE"):
                        qtd_val = row[cabecalhos.index("QUANTIDADE")]
                    elif len(row) > 3:
                        qtd_val = row[3]

                    tipo_val = ''
                    if "TIPO" in cabecalhos and len(row) > cabecalhos.index("TIPO"):
                        tipo_val = row[cabecalhos.index("TIPO")]
                    elif len(row) > 4:
                        tipo_val = row[4]

                    # Procura o status de inventário feito na linha
                    inv_val = 'Não'
                    for h_nome in ['INVENTARIO FEITO', 'INVENTARIO']:
                        if h_nome in cabecalhos and len(row) > cabecalhos.index(h_nome):
                            inv_val = row[cabecalhos.index(h_nome)] or 'Não'
                            break
                    if inv_val == 'Não' and len(row) > 6:
                        inv_val = row[6] or 'Não'

                    # Aplica a mesma regra de negócio da tela do inventário:
                    tipo_lower = str(tipo_val).strip().lower()
                    is_sucata = 'sucata' in tipo_lower or 'aproveitamento' in tipo_lower
                    is_ajuste_entrada = 'ajuste entrada' in tipo_lower
                    is_outros = 'corte' in tipo_lower or 'perfil' in tipo_lower or 'outros' in tipo_lower or 'baixa' in tipo_lower

                    # Se não for sucata, ajuste de entrada nem outros válidos, ignora
                    if not is_sucata and not is_ajuste_entrada and not is_outros:
                        continue
                    
                    # Sucata exige status de ERP 'sim', mas Ajuste Entrada entra livremente
                    status_erp = 'não'
                    for h_nome in ['STATUS']:
                        if h_nome in cabecalhos and len(row) > cabecalhos.index(h_nome):
                            status_erp = str(row[cabecalhos.index(h_nome)]).strip().lower()
                            break

                    if is_sucata and status_erp != 'sim':
                        continue

                    # Define a classificação: Sucata e Ajuste Entrada são Entrada; os demais são Baixa
                    classificacao_item = 'Entrada' if (is_sucata or is_ajuste_entrada) else 'Baixa'

                    # Aplica os filtros escolhidos pelo utilizador nos selects da tela
                    if filtro_classificacao != 'TODOS' and classificacao_item.upper() != filtro_classificacao.upper():
                        continue
                        
                    if filtro_status != 'TODOS' and str(inv_val).strip().capitalize() != str(filtro_status).strip().capitalize():
                        continue
                        
                    writer.writerow([data_aba, codigo_val, qtd_val, tipo_val, classificacao_item, inv_val])
            except Exception:
                continue

        output.seek(0)
        
        return Response(
            output.getvalue(),
            mimetype="text/csv",
            headers={"Content-Disposition": f"attachment;filename=inventario_{inicio_str}_a_{fim_str}.csv"}
        )

    except Exception as e:
        return f"Erro ao exportar Excel: {str(e)}", 500





# ==========================================
# MÓDULO DE CRIAÇÃO DE ORDENS
# ==========================================
PLANILHA_CRIAR_ORDENS = "DADOS-CRIAR-ORDENS"

@app.route('/buscar_dados_ordens', methods=['GET'])
def buscar_dados_ordens():
    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
        
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        # Abre especificamente a aba "dados" conforme solicitado
        try:
            aba = planilha.worksheet("dados")
        except:
            aba = planilha.sheet1 # Fallback caso a aba se chame de outra forma por defeito
            
        registos = aba.get_all_records()
        return jsonify({'sucesso': True, 'itens': registos})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500

@app.route('/salvar_ordem_producao', methods=['POST'])
def salvar_ordem_producao():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        data_hoje = dados.get('data')
        itens_ordem = dados.get('itens', [])
        
        if not data_hoje or not itens_ordem:
            return jsonify({'sucesso': False, 'mensagem': 'Dados incompletos para salvar a ordem.'}), 400
            
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        
        import uuid
        try:
            aba_dia = planilha.worksheet(data_hoje)
        except:
            aba_dia = planilha.add_worksheet(title=data_hoje, rows="1000", cols="5")
            # Adicionamos "ID" na primeira coluna da ordem
            aba_dia.append_row(["ID", "Data", "Código Principal", "Quantidade Ordem", "Status"])
            
        ordens_unicas = {}
        for item in itens_ordem:
            cod_prin = item.get('CodigoPrincipal', '')
            qtd_ord = item.get('QuantidadeOrdem', 0)
            if cod_prin:
                ordens_unicas[cod_prin] = qtd_ord

        for cod_prin, qtd_ord in ordens_unicas.items():
            row_id = str(uuid.uuid4())[:8] # ID único para a ordem
            aba_dia.append_row([
                row_id,
                data_hoje,
                cod_prin,
                qtd_ord,
                "Não"
            ])
            
        return jsonify({'sucesso': True, 'mensagem': f'Ordem de produção registada com sucesso na aba {data_hoje}!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500



# ==========================================
# NOVAS ROTAS PARA O MÓDULO "ORDENS CRIADAS"
# ==========================================

# ==========================================
# NOVAS ROTAS PARA O MÓDULO "ORDENS CRIADAS"
# ==========================================

@app.route('/listar_ordens_criadas', methods=['GET'])
def listar_ordens_criadas():
    inicio_str = request.args.get('inicio')
    fim_str = request.args.get('fim')
    
    if not inicio_str or not fim_str:
        return jsonify({'sucesso': False, 'mensagem': 'Data de início e fim são obrigatórias.'}), 400
    
    try:
        data_inicio = datetime.strptime(inicio_str.strip(), '%Y-%m-%d')
        data_fim = datetime.strptime(fim_str.strip(), '%Y-%m-%d')
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_ordens = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        todas_abas = planilha_ordens.worksheets()
        lista_ordens = []

        for aba in todas_abas:
            nome_aba_original = aba.title.strip()
            if nome_aba_original.upper() == "LIXEIRA":
                continue
                
            aba_data_str = nome_aba_original.split(' ')[0]
            if 'T' in aba_data_str:
                aba_data_str = aba_data_str.split('T')[0]

            try:
                data_aba = datetime.strptime(aba_data_str, '%Y-%m-%d')
                if data_inicio <= data_aba <= data_fim:
                    linhas = aba.get_all_values()
                    if not linhas or len(linhas) < 2:
                        continue
                    
                    cabecalhos = [str(c).strip().upper() for c in linhas[0]]
                    
                    for index in range(1, len(linhas)):
                        row = linhas[index]
                        if not any(row):
                            continue
                        
                        # Lê diretamente o ID único da coluna ID gerada na planilha
                        row_id = ''
                        if "ID" in cabecalhos and len(row) > cabecalhos.index("ID"):
                            row_id = str(row[cabecalhos.index("ID")]).strip()
                        
                        # Fallback de segurança caso a linha antiga não tenha ID
                        if not row_id:
                            row_id = f"{nome_aba_original}|{index + 1}"

                        codigo_principal = ''
                        for h in ["CÓDIGO PRINCIPAL", "CODIGO PRINCIPAL", "CÓDIGO", "CODIGO"]:
                            if h in cabecalhos and len(row) > cabecalhos.index(h):
                                codigo_principal = str(row[cabecalhos.index(h)]).strip()
                                break

                        qtd_ordem = 1
                        for h in ["QUANTIDADE ORDEM", "QUANTIDADE"]:
                            if h in cabecalhos and len(row) > cabecalhos.index(h):
                                try:
                                    qtd_ordem = int(float(str(row[cabecalhos.index(h)]).replace(',', '.')))
                                except:
                                    qtd_ordem = 1
                                break

                        feito_val = False
                        for h in ["FEITO", "STATUS"]:
                            if h in cabecalhos and len(row) > cabecalhos.index(h):
                                val = str(row[cabecalhos.index(h)]).strip()
                                if val.lower() in ['sim', 'true', '1', 'feito']:
                                    feito_val = True
                                break

                        lista_ordens.append({
                            "id": row_id,
                            "data": aba_data_str,
                            "codigoPrincipal": codigo_principal,
                            "quantidadeOrdem": qtd_ordem,
                            "feito": feito_val
                        })
            except ValueError:
                continue

        return jsonify({'sucesso': True, 'ordens': lista_ordens})
    
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500





# 1. Rota unitária (caso queira manter)
@app.route('/alternar_status_ordem', methods=['POST'])
def alternar_status_ordem():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_ordem = str(dados.get('id', '')).strip()
        feito_val = dados.get('feito', False)
        
        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        
        for aba in planilha.worksheets():
            if aba.title.upper() in ["LIXEIRA", "DADOS"]:
                continue
            linhas = aba.get_all_values()
            if not linhas or len(linhas) < 2:
                continue
            cabecalhos = [str(c).strip().upper() for c in linhas[0]]
            if "ID" not in cabecalhos:
                continue
            
            col_id_idx = cabecalhos.index("ID") + 1
            for idx, row in enumerate(linhas[1:], start=2):
                val_id = str(row[col_id_idx - 1]).strip() if len(row) >= col_id_idx else ""
                if val_id == id_ordem:
                    if "STATUS" not in cabecalhos and "FEITO" not in cabecalhos:
                        col_status_idx = len(cabecalhos) + 1
                        aba.update_cell(1, col_status_idx, "Status")
                    else:
                        col_status_idx = cabecalhos.index("STATUS") + 1 if "STATUS" in cabecalhos else cabecalhos.index("FEITO") + 1
                    
                    aba.update_cell(idx, col_status_idx, "Sim" if feito_val else "Não")
                    return jsonify({'sucesso': True, 'mensagem': 'Status atualizado com sucesso!'})
                    
        return jsonify({'sucesso': False, 'mensagem': 'ID da ordem não encontrado na planilha.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500


# 2. Rota em lote (essencial para alterar vários itens de uma só vez sem estourar a API)
@app.route('/atualizar_status_lote_ordens_por_id', methods=['POST'])
def atualizar_status_lote_ordens_por_id():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        if not dados:
            return jsonify({'sucesso': False, 'mensagem': 'Dados inválidos.'}), 400
            
        data_consulta = str(dados.get('data', '')).strip()
        ids_selecionados = [str(i).strip() for i in dados.get('ids', [])]
        novo_status = str(dados.get('status', 'Não')).strip()
        
        if not data_consulta or not ids_selecionados:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum item selecionado.'}), 400
            
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        
        try:
            aba = planilha.worksheet(data_consulta)
        except Exception:
            return jsonify({'sucesso': False, 'mensagem': f'Aba da data {data_consulta} não encontrada.'}), 400
            
        linhas_planilha = aba.get_all_values()
        if not linhas_planilha or len(linhas_planilha) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'A planilha está vazia.'}), 400
            
        cabecalhos = [str(c).strip().upper() for c in linhas_planilha[0]]
        
        if "ID" not in cabecalhos:
            return jsonify({'sucesso': False, 'mensagem': 'Coluna ID não encontrada na planilha.'}), 400
            
        col_status_idx = None
        for h in ["STATUS", "FEITO"]:
            if h in cabecalhos:
                col_status_idx = cabecalhos.index(h) + 1
                break
        if not col_status_idx:
            col_status_idx = len(cabecalhos) + 1
            aba.update_cell(1, col_status_idx, "Status")
            
        col_id_idx = cabecalhos.index("ID") + 1
        cell_updates = []
        
        for idx_l, linha in enumerate(linhas_planilha[1:], start=2):
            id_celula = str(linha[col_id_idx - 1]).strip() if len(linha) >= col_id_idx else ""
            if id_celula in ids_selecionados:
                cell_address = gspread.utils.rowcol_to_a1(idx_l, col_status_idx)
                cell_updates.append({
                    'range': cell_address,
                    'values': [[novo_status]]
                })
                
        if cell_updates:
            aba.batch_update(cell_updates)
                
        return jsonify({'sucesso': True, 'mensagem': 'Status atualizado em lote com sucesso!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500






@app.route('/excluir_ordem_criada', methods=['POST'])
def excluir_ordem_criada():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_ordem = dados.get('id', '') # Formato recebido: "YYYY-MM-DD|linha"
        
        if '|' not in id_ordem:
            return jsonify({'sucesso': False, 'mensagem': 'ID de ordem inválido.'}), 400
            
        nome_aba, linha_str = id_ordem.split('|')
        linha_alvo = int(linha_str)
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        aba = planilha.worksheet(nome_aba)
        
        # Como agora listamos linha a linha, removemos especificamente a linha exata apontada pelo ID
        linhas = aba.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Aba vazia.'})
            
        if linha_alvo <= len(linhas):
            # Deleta a linha exata correspondente na planilha
            aba.delete_rows(linha_alvo)
            return jsonify({'sucesso': True, 'mensagem': 'Ordem excluída com sucesso!'})
        else:
            return jsonify({'sucesso': False, 'mensagem': 'Linha não encontrada na aba.'}), 404
            
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500


@app.route('/exportar_excel_ordens', methods=['GET'])
def exportar_excel_ordens():
    try:
        data_filtro = request.args.get('data', '').strip()
        status_filtro = request.args.get('status', 'todos').strip().lower()
        
        gc = conectar_google_sheets()
        if not gc:
            return "Erro de conexão com o Google Sheets", 500
            
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        todas_abas = planilha.worksheets()
        
        dados_excel = []
        
        for aba in todas_abas:
            nome_aba = aba.title.strip()
            if data_filtro and nome_aba != data_filtro:
                continue
            try:
                datetime.strptime(nome_aba, '%Y-%m-%d')
            except ValueError:
                continue
                
            registos = aba.get_all_records()
            for r in registos:
                codigo_principal = str(r.get('CodigoPrincipal') or r.get('Código Principal') or '').strip()
                quantidade_ordem = r.get('QuantidadeOrdem') or r.get('Quantidade Ordem') or 0
                status_feito = str(r.get('Status') or r.get('Feito') or '').strip().lower() in ['true', 'sim', '1', 'yes', 'feito']
                
                if not codigo_principal:
                    continue
                
                # Aplica o filtro de status antes de adicionar ao Excel
                if status_filtro == 'pendentes' and status_feito:
                    continue
                if status_filtro == 'feitos' and not status_feito:
                    continue
                
                dados_excel.append({
                    "Data": nome_aba,
                    "Código Principal": codigo_principal,
                    "Quantidade Ordem": quantidade_ordem,
                    "Status": "Feito" if status_feito else "Pendente"
                })
                
        if not dados_excel:
            return "Nenhuma ordem encontrada com os filtros selecionados para exportar.", 404
            
        df = pd.DataFrame(dados_excel)
        csv_data = df.to_csv(index=False, sep=';', encoding='utf-8-sig')
        
        nome_arquivo = f"ordens_{data_filtro}_{status_filtro}.csv" if data_filtro else f"ordens_criadas_{status_filtro}.csv"
        return Response(
            csv_data,
            mimetype="text/csv",
            headers={"Content-disposition": f"attachment; filename={nome_arquivo}"}
        )
    except Exception as e:
        return f"Erro ao exportar: {str(e)}", 500


# ==========================================
# MÓDULO DE PERDAS (ABA kg-m)
# ==========================================
# ==========================================
# MÓDULO DE PERDAS (ABA kg-m)
# ==========================================
NOME_PLANILHA_PERDAS = 'Perdas'
NOME_ABA_PESO_M2 = 'PESO METRO QUADRADO'

def _obter_ou_criar_aba_peso_m2(planilha_perdas):
    try:
        aba = planilha_perdas.worksheet(NOME_ABA_PESO_M2)
    except gspread.exceptions.WorksheetNotFound:
        aba = planilha_perdas.add_worksheet(title=NOME_ABA_PESO_M2, rows="100", cols="2")
        aba.append_row(["CODIGO", "KG/METRO"])
        return aba

    linhas = aba.get_all_values()
    if not linhas:
        aba.append_row(["CODIGO", "KG/METRO"])
    return aba

@app.route('/consultar_peso_metro_vidro', methods=['GET'])
def consultar_peso_metro_vidro():
    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha = abrir_planilha_cache(NOME_PLANILHA_PERDAS)
        aba = _obter_ou_criar_aba_peso_m2(planilha)
        linhas = aba.get_all_values()

        pesos = {}
        for row in linhas[1:]:
            if not any(row):
                continue
            cod = str(row[0]).strip().upper() if len(row) >= 1 else ""
            raw_val = str(row[1]).strip().replace(',', '.') if len(row) >= 2 else ""
            if cod and raw_val:
                try:
                    pesos[cod] = float(raw_val)
                except ValueError:
                    pass

        return jsonify({'sucesso': True, 'pesos': pesos})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao carregar peso/m²: {str(e)}'}), 500

@app.route('/salvar_peso_metro_vidro', methods=['POST'])
def salvar_peso_metro_vidro():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        pesos_recebidos = dados.get('pesos', {})

        if not pesos_recebidos or not isinstance(pesos_recebidos, dict):
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum peso informado.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha = abrir_planilha_cache(NOME_PLANILHA_PERDAS)
        aba = _obter_ou_criar_aba_peso_m2(planilha)
        linhas = aba.get_all_values()

        mapa_linhas = {}
        for idx, row in enumerate(linhas[1:], start=2):
            cod = str(row[0]).strip().upper() if len(row) >= 1 else ""
            if cod:
                mapa_linhas[cod] = idx

        updates_lote = []
        novas_linhas = []

        for cod_raw, val_raw in pesos_recebidos.items():
            cod = str(cod_raw).strip().upper()
            if not cod:
                continue
            texto_val = str(val_raw).strip().replace(',', '.')
            if not texto_val:
                continue
            try:
                val_float = float(texto_val)
                if val_float <= 0:
                    return jsonify({'sucesso': False, 'mensagem': f'O peso/m² de {cod} deve ser maior que zero.'}), 400
            except ValueError:
                return jsonify({'sucesso': False, 'mensagem': f'Valor inválido para {cod}.'}), 400

            if cod in mapa_linhas:
                linha_idx = mapa_linhas[cod]
                updates_lote.append({
                    'range': f'B{linha_idx}',
                    'values': [[val_float]]
                })
            else:
                novas_linhas.append([cod, val_float])

        if updates_lote:
            aba.batch_update(updates_lote, value_input_option='USER_ENTERED')
        if novas_linhas:
            aba.append_rows(novas_linhas, value_input_option='USER_ENTERED')

        return jsonify({'sucesso': True, 'mensagem': 'Pesos por m² salvos com sucesso na aba PESO METRO QUADRADO!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao salvar peso/m²: {str(e)}'}), 500

@app.route('/salvar_lote_perdas', methods=['POST'])
def salvar_lote_perdas():
    dados = request.get_json(force=True, silent=True) or {}
    data_lancamento = dados.get('data')
    itens = dados.get('itens', [])

    if not data_lancamento or not itens:
        return jsonify({'sucesso': False, 'mensagem': 'Data ou itens de perda não informados!'}), 400

    try:
        datetime.strptime(data_lancamento, '%Y-%m-%d')
        nome_aba_total = 'perdas_total'

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_perdas = abrir_planilha_cache(NOME_PLANILHA_PERDAS)

        try:
            sheet_total = planilha_perdas.worksheet(nome_aba_total)
        except gspread.exceptions.WorksheetNotFound:
            sheet_total = planilha_perdas.add_worksheet(title=nome_aba_total, rows="2000", cols="7")
            sheet_total.append_row(["ID", "Data", "Tipo de Perda", "Quantidade", "Perfil", "Usuário/Registro", "Qtd_Sistema"])

        linhas_para_adicionar = []
        for item in itens:
            tipo_perda = item.get('tipo', '')
            try:
                val_float = float(str(item.get('quantidade', 0)).replace(',', '.').strip())
            except (ValueError, TypeError):
                val_float = 0.0

            row_id = str(uuid.uuid4())[:8]
            quantidade_protegida = f"'{val_float:.3f}".replace('.', ',')
            perfil = item.get('perfil', 'Não')

            linhas_para_adicionar.append([row_id, data_lancamento, tipo_perda, val_float, perfil, 'Sistema', quantidade_protegida])

        sheet_total.append_rows(linhas_para_adicionar, value_input_option='RAW')
        return jsonify({'sucesso': True, 'mensagem': f'Perdas guardadas com sucesso na aba {nome_aba_total}!'})

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao salvar perdas: {str(e)}'}), 500


@app.route('/consultar_perdas', methods=['GET'])
def consultar_perdas():
    data_inicio = request.args.get('inicio', '').strip()
    data_fim = request.args.get('fim', '').strip()
    tipo_filtro = request.args.get('tipo', '').strip()
    perfil_filtro = request.args.get('perfil', '').strip()

    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_perdas = abrir_planilha_cache(NOME_PLANILHA_PERDAS)
        try:
            aba = planilha_perdas.worksheet('perdas_total')
        except gspread.exceptions.WorksheetNotFound:
            return jsonify({'sucesso': True, 'itens': [], 'totais': {}})

        todos_registos = []
        registos = aba.get_all_records()
        for r in registos:
            d = str(r.get('Data') or r.get('DATA') or '')
            t = str(r.get('Tipo de Perda') or r.get('TIPO DE PERDA') or '')

            raw_qtd = r.get('Qtd_Sistema') or r.get('QTD_SISTEMA') or r.get('Quantidade') or r.get('QUANTIDADE') or 0
            try:
                qtd_limpa = str(raw_qtd).replace("'", "").replace(',', '.').strip()
                q = float(qtd_limpa)
            except ValueError:
                q = 0.0

            p = str(r.get('Perfil') or r.get('PERFIL') or 'Não')

            if data_inicio and d < data_inicio:
                continue
            if data_fim and d > data_fim:
                continue
            if tipo_filtro and t.lower() != tipo_filtro.lower():
                continue
            if perfil_filtro and p.lower() != perfil_filtro.lower():
                continue

            todos_registos.append({
                "ID": str(r.get('ID') or r.get('id') or '').strip(),
                "Data": d,
                "Tipo": t,
                "Quantidade": q,
                "Perfil": p
            })

        totais_por_tipo = {}
        for item in todos_registos:
            tp = item["Tipo"]
            qt = item["Quantidade"]
            totais_por_tipo[tp] = totais_por_tipo.get(tp, 0.0) + qt

        totais_formatados = {k: round(v, 3) for k, v in totais_por_tipo.items()}

        return jsonify({
            'sucesso': True,
            'itens': todos_registos,
            'totais': totais_formatados
        })

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao consultar perdas: {str(e)}'}), 500


@app.route('/excluir_perda', methods=['POST'])
def excluir_perda():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_item = str(dados.get('id', '')).strip()

        if not id_item:
            return jsonify({'sucesso': False, 'mensagem': 'ID não fornecido.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha = abrir_planilha_cache(NOME_PLANILHA_PERDAS)
        try:
            aba = planilha.worksheet('perdas_total')
        except gspread.exceptions.WorksheetNotFound:
            return jsonify({'sucesso': False, 'mensagem': 'Aba perdas_total não encontrada.'}), 404

        linhas = aba.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Registo não encontrado pelo ID.'}), 404

        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        if "ID" not in cabecalhos:
            return jsonify({'sucesso': False, 'mensagem': 'Coluna ID não encontrada.'}), 400

        col_id_idx = cabecalhos.index("ID") + 1
        for idx in range(2, len(linhas) + 1):
            row = linhas[idx - 1]
            val_id = str(row[col_id_idx - 1]).strip() if len(row) >= col_id_idx else ""
            if val_id == id_item:
                aba.delete_rows(idx)
                return jsonify({'sucesso': True, 'mensagem': 'Registo excluído com sucesso!'})

        return jsonify({'sucesso': False, 'mensagem': 'Registo não encontrado pelo ID.'}), 404

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500





import random

# ==========================================
# MÓDULO DE OUTRAS PERDAS
# ==========================================
NOME_PLANILHA_OUTRAS_PERDAS = 'Outras Perdas'
NOME_ABA_OUTRAS_PERDAS = 'Todas_Perdas'

TIPOS_OUTRAS_PERDAS = [
    'Folha de Madeira',
    'Produto Acabado',
    'Temperado',
    'Tinta',
    'Embalagem',
    'Outros',
]

_CACHE_OUTRAS_PERDAS = {'timestamp': 0.0, 'linhas': None}
_TTL_OUTRAS_PERDAS = 90  # segundos em cache de leitura

_ABA_OUTRAS_PERDAS_CACHE = {'worksheet': None, 'ts': 0.0}
_TTL_ABA_OUTRAS_PERDAS = 600  # 10 min para evitar abrir_planilha_cache() repetido


def _executar_sheets_com_retry(func, tentativas=4):
    for i in range(tentativas):
        try:
            return func()
        except gspread.exceptions.APIError as e:
            if '429' in str(e) and i < tentativas - 1:
                time.sleep((2 ** i) + random.uniform(0.3, 0.9))
                continue
            raise


def _executar_sheets_seguro(func, tentativas=2, fallback=None):
    try:
        return _executar_sheets_com_retry(func, tentativas=tentativas), None
    except gspread.exceptions.APIError as e:
        if '429' in str(e):
            return fallback, 'Limite de requisições do Google Sheets atingido (429).'
        return fallback, str(e)
    except Exception as e:
        return fallback, str(e)





def _normalizar_tipo_outra_perda(tipo_raw):
    texto = ' '.join(str(tipo_raw or '').strip().lower().split())
    if texto in ('folha', 'madeira', 'folha madeira', 'folha de madeira'):
        return 'Folha de Madeira'
    mapa = {t.lower(): t for t in TIPOS_OUTRAS_PERDAS}
    if texto in mapa:
        return mapa[texto]
    if texto:
        return ' '.join(p.capitalize() for p in texto.split(' '))
    return 'Outros'


def _obter_aba_outras_perdas(criar_se_nao_existir=True):
    agora = time.time()
    if (
        _ABA_OUTRAS_PERDAS_CACHE['worksheet'] is not None
        and (agora - _ABA_OUTRAS_PERDAS_CACHE['ts']) < _TTL_ABA_OUTRAS_PERDAS
    ):
        return _ABA_OUTRAS_PERDAS_CACHE['worksheet'], None

    gc = conectar_google_sheets()
    if not gc:
        return None, 'Erro de conexão com o Google Sheets.'

    try:
        planilha = _executar_sheets_com_retry(lambda: abrir_planilha_cache(NOME_PLANILHA_OUTRAS_PERDAS))
        try:
            aba = _executar_sheets_com_retry(lambda: planilha.worksheet(NOME_ABA_OUTRAS_PERDAS))
        except gspread.exceptions.WorksheetNotFound:
            if not criar_se_nao_existir:
                return None, f'Aba {NOME_ABA_OUTRAS_PERDAS} não encontrada.'
            aba = _executar_sheets_com_retry(
                lambda: planilha.add_worksheet(title=NOME_ABA_OUTRAS_PERDAS, rows='2000', cols='7')
            )
            _executar_sheets_com_retry(
                lambda: aba.append_row([
                    'ID', 'Data', 'Tipo de Perda', 'Quantidade',
                    'Status', 'Usuário/Registro', 'Qtd_Sistema'
                ])
            )
    except gspread.exceptions.APIError as e:
        if '429' in str(e) and _ABA_OUTRAS_PERDAS_CACHE['worksheet'] is not None:
            return _ABA_OUTRAS_PERDAS_CACHE['worksheet'], None
        raise

    _ABA_OUTRAS_PERDAS_CACHE['worksheet'] = aba
    _ABA_OUTRAS_PERDAS_CACHE['ts'] = agora
    return aba, None


def _ler_outras_perdas_cache(forcar_atualizacao=False):
    agora = time.time()
    if (
        not forcar_atualizacao
        and _CACHE_OUTRAS_PERDAS['linhas'] is not None
        and (agora - _CACHE_OUTRAS_PERDAS['timestamp']) < _TTL_OUTRAS_PERDAS
    ):
        return _CACHE_OUTRAS_PERDAS['linhas'], None

    aba, erro = _obter_aba_outras_perdas(criar_se_nao_existir=False)
    if erro:
        if 'não encontrada' in erro.lower():
            return [], None
        if _CACHE_OUTRAS_PERDAS['linhas'] is not None:
            return _CACHE_OUTRAS_PERDAS['linhas'], None
        return None, erro

    try:
        linhas = _executar_sheets_com_retry(lambda: aba.get_all_values(), tentativas=2)
    except gspread.exceptions.APIError as e:
        if '429' in str(e):
            if _CACHE_OUTRAS_PERDAS['linhas'] is not None:
                return _CACHE_OUTRAS_PERDAS['linhas'], None
            return None, 'Limite de leitura do Google Sheets atingido (429). Aguarde ~1 min e tente novamente.'
        if _CACHE_OUTRAS_PERDAS['linhas'] is not None:
            return _CACHE_OUTRAS_PERDAS['linhas'], None
        return None, f'Erro na API do Google Sheets: {e}'

    _CACHE_OUTRAS_PERDAS['timestamp'] = agora
    _CACHE_OUTRAS_PERDAS['linhas'] = linhas
    return linhas, None


@app.route('/salvar_lote_outras_perdas', methods=['POST'])
def salvar_lote_outras_perdas():
    dados = request.get_json(force=True, silent=True) or {}
    data_lancamento = str(dados.get('data') or '').strip()
    itens = dados.get('itens') or []
    usuario_logado = str(dados.get('usuario') or 'Sistema').strip() or 'Sistema'

    if not data_lancamento or not itens:
        return jsonify({'sucesso': False, 'mensagem': 'Data ou itens não informados!'}), 400

    try:
        datetime.strptime(data_lancamento, '%Y-%m-%d')
        aba, erro = _obter_aba_outras_perdas(criar_se_nao_existir=True)
        if erro:
            return jsonify({'sucesso': False, 'mensagem': erro}), 500

        linhas_atuais = _executar_sheets_com_retry(lambda: aba.get_all_values())
        if not linhas_atuais:
            _executar_sheets_com_retry(lambda: aba.append_row([
                'ID', 'Data', 'Tipo de Perda', 'Quantidade',
                'Status', 'Usuário/Registro', 'Qtd_Sistema'
            ]))

        linhas_para_adicionar = []
        for item in itens:
            tipo_normalizado = _normalizar_tipo_outra_perda(item.get('tipo', 'Outros'))
            val_float = _parse_qtd(item.get('quantidade', 0))
            if val_float <= 0:
                continue

            row_id = str(uuid.uuid4())[:8]
            status_inicial = str(item.get('status') or 'Não').strip()
            if status_inicial.lower() in ('nao', 'n', 'false', '0'):
                status_inicial = 'Não'
            elif status_inicial.lower() in ('sim', 's', 'true', '1'):
                status_inicial = 'Sim'
            else:
                status_inicial = 'Não'

            qtd_sheet = int(val_float) if float(val_float).is_integer() else round(val_float, 3)
            qtd_sistema = f"'{val_float:.3f}".replace('.', ',')

            linhas_para_adicionar.append([
                row_id,
                data_lancamento,
                tipo_normalizado,
                qtd_sheet,
                status_inicial,
                usuario_logado,
                qtd_sistema,
            ])

        if not linhas_para_adicionar:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhuma quantidade válida para salvar.'}), 400

        _executar_sheets_com_retry(
            lambda: aba.append_rows(linhas_para_adicionar, value_input_option='USER_ENTERED')
        )
        _CACHE_OUTRAS_PERDAS['timestamp'] = 0.0
        _CACHE_OUTRAS_PERDAS['linhas'] = None

        return jsonify({
            'sucesso': True,
            'mensagem': f'{len(linhas_para_adicionar)} registro(s) salvo(s) em Outras Perdas ({NOME_ABA_OUTRAS_PERDAS})!'
        })
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao salvar outras perdas: {str(e)}'}), 500


@app.route('/consultar_outras_perdas', methods=['GET'])
def consultar_outras_perdas():
    data_inicio = request.args.get('inicio', '').strip()
    data_fim = request.args.get('fim', '').strip()
    tipo_raw = request.args.get('tipo', '').strip()
    tipo_filtro = _normalizar_tipo_outra_perda(tipo_raw) if tipo_raw else ''
    status_filtro = request.args.get('status', '').strip()
    forcar = request.args.get('refresh', '').strip() == '1'

    try:
        linhas, erro = _ler_outras_perdas_cache(forcar_atualizacao=forcar)
        if erro:
            return jsonify({'sucesso': False, 'mensagem': erro}), 500
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': True, 'itens': [], 'totais': {}})

        cab = [_norm_col(c) for c in linhas[0]]
        idx_id = cab.index('ID') if 'ID' in cab else 0
        idx_data = cab.index('DATA') if 'DATA' in cab else 1
        idx_tipo = next((i for i, c in enumerate(cab) if 'TIPO' in c), 2)
        idx_qtd = cab.index('QUANTIDADE') if 'QUANTIDADE' in cab else 3
        idx_status = cab.index('STATUS') if 'STATUS' in cab else 4
        idx_qtd_sis = cab.index('QTD_SISTEMA') if 'QTD_SISTEMA' in cab else 6

        itens = []
        for row in linhas[1:]:
            if not any(row):
                continue
            row_ext = row + [''] * (max(7, len(cab)) - len(row))

            d = str(row_ext[idx_data]).strip()
            t = _normalizar_tipo_outra_perda(row_ext[idx_tipo])
            raw_qtd = row_ext[idx_qtd_sis] or row_ext[idx_qtd]
            q = _parse_qtd(str(raw_qtd).replace("'", ''))
            st = str(row_ext[idx_status]).strip() or 'Não'
            if st.lower() == 'nao':
                st = 'Não'

            if data_inicio and d < data_inicio:
                continue
            if data_fim and d > data_fim:
                continue
            if tipo_filtro and t.lower() != tipo_filtro.lower():
                continue
            if status_filtro and st.lower() != status_filtro.lower():
                continue

            itens.append({
                'ID': str(row_ext[idx_id]).strip(),
                'Data': d,
                'Tipo': t,
                'Quantidade': q,
                'Status': st,
            })

        totais = {}
        for item in itens:
            totais[item['Tipo']] = round(totais.get(item['Tipo'], 0.0) + item['Quantidade'], 3)

        return jsonify({'sucesso': True, 'itens': itens, 'totais': totais})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao consultar outras perdas: {str(e)}'}), 500


@app.route('/atualizar_status_outras_perdas_lote', methods=['POST'])
def atualizar_status_outras_perdas_lote():
    dados = request.get_json(force=True, silent=True) or {}
    ids_selecionados = [str(i).strip() for i in (dados.get('ids') or []) if str(i).strip()]
    novo_status = str(dados.get('status') or '').strip()

    if novo_status.lower() in ('sim', 's', 'true', '1'):
        novo_status = 'Sim'
    elif novo_status.lower() in ('não', 'nao', 'n', 'false', '0'):
        novo_status = 'Não'
    else:
        return jsonify({'sucesso': False, 'mensagem': 'Status inválido. Use Sim ou Não.'}), 400

    if not ids_selecionados:
        return jsonify({'sucesso': False, 'mensagem': 'Nenhum item marcado.'}), 400

    try:
        aba, erro = _obter_aba_outras_perdas(criar_se_nao_existir=False)
        if erro:
            return jsonify({'sucesso': False, 'mensagem': erro}), 404

        linhas = _executar_sheets_com_retry(lambda: aba.get_all_values())
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Planilha vazia.'}), 404

        cab = [_norm_col(c) for c in linhas[0]]
        idx_id = cab.index('ID') if 'ID' in cab else 0
        idx_status = cab.index('STATUS') if 'STATUS' in cab else 4

        ids_set = set(ids_selecionados)
        atualizacoes = []
        contador = 0

        for idx_linha, row in enumerate(linhas[1:], start=2):
            row_id = str(row[idx_id]).strip() if len(row) > idx_id else ''
            if row_id in ids_set:
                col_a1 = gspread.utils.rowcol_to_a1(idx_linha, idx_status + 1)
                atualizacoes.append({'range': col_a1, 'values': [[novo_status]]})
                contador += 1

        if atualizacoes:
            _executar_sheets_com_retry(
                lambda: aba.batch_update(atualizacoes, value_input_option='USER_ENTERED')
            )

        _CACHE_OUTRAS_PERDAS['timestamp'] = 0.0
        _CACHE_OUTRAS_PERDAS['linhas'] = None

        return jsonify({
            'sucesso': True,
            'atualizados': contador,
            'mensagem': f'Status "{novo_status}" salvo em {contador} registro(s) em 1 lote!'
        })
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao atualizar status em lote: {str(e)}'}), 500


@app.route('/excluir_outra_perda', methods=['POST'])
def excluir_outra_perda():
    dados = request.get_json(force=True, silent=True) or {}
    id_item = str(dados.get('id') or '').strip()
    if not id_item:
        return jsonify({'sucesso': False, 'mensagem': 'ID não informado.'}), 400

    try:
        aba, erro = _obter_aba_outras_perdas(criar_se_nao_existir=False)
        if erro:
            return jsonify({'sucesso': False, 'mensagem': erro}), 404

        linhas = _executar_sheets_com_retry(lambda: aba.get_all_values())
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Registro não encontrado.'}), 404

        cab = [_norm_col(c) for c in linhas[0]]
        idx_id = cab.index('ID') if 'ID' in cab else 0

        for idx_linha, row in enumerate(linhas[1:], start=2):
            val_id = str(row[idx_id]).strip() if len(row) > idx_id else ''
            if val_id == id_item:
                _executar_sheets_com_retry(lambda: aba.delete_rows(idx_linha))
                _CACHE_OUTRAS_PERDAS['timestamp'] = 0.0
                _CACHE_OUTRAS_PERDAS['linhas'] = None
                return jsonify({'sucesso': True, 'mensagem': 'Registro excluído com sucesso!'})

        return jsonify({'sucesso': False, 'mensagem': 'Registro não encontrado.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao excluir: {str(e)}'}), 500








# ==========================================
# ROTAS DO SISTEMA DE LIXEIRA E ORDENS CRIADAS
# ==========================================

@app.route('/mover_para_lixeira', methods=['POST'])
def mover_para_lixeira():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_ordem = str(dados.get('id', '')).strip()
        
        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        
        for aba in planilha.worksheets():
            if aba.title.upper() in ["LIXEIRA", "DADOS"]:
                continue
            linhas = aba.get_all_values()
            if not linhas or len(linhas) < 2:
                continue
            cabecalhos = [str(c).strip().upper() for c in linhas[0]]
            if "ID" not in cabecalhos:
                continue
            
            col_id_idx = cabecalhos.index("ID") + 1
            for idx, row in enumerate(linhas[1:], start=2):
                val_id = str(row[col_id_idx - 1]).strip() if len(row) >= col_id_idx else ""
                if val_id == id_ordem:
                    dados_linha = row
                    try:
                        aba_lixeira = planilha.worksheet("LIXEIRA")
                    except:
                        aba_lixeira = planilha.add_worksheet(title="LIXEIRA", rows="1000", cols="5")
                        aba_lixeira.append_row(["ID", "Data", "Código Principal", "Quantidade Ordem", "Status"])
                        
                    aba_lixeira.append_row(dados_linha)
                    aba.delete_rows(idx)
                    return jsonify({'sucesso': True, 'mensagem': 'Ordem movida para a lixeira com sucesso!'})
                    
        return jsonify({'sucesso': False, 'mensagem': 'ID da ordem não encontrado para mover.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500






@app.route('/excluir_definitivo', methods=['POST'])
def excluir_definitivo():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_ordem = dados.get('id', '')
        _, linha_str = id_ordem.split('|')
        linha_alvo = int(linha_str)
        
        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        aba_lixeira = planilha.worksheet("LIXEIRA")
        
        aba_lixeira.delete_rows(linha_alvo)
        return jsonify({'sucesso': True, 'mensagem': 'Ordem excluída permanentemente da lixeira!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500



@app.route('/atualizar_status_lote_por_indice', methods=['POST'])
def atualizar_status_lote_por_indice():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        if not dados:
            return jsonify({'sucesso': False, 'mensagem': 'Dados inválidos enviados.'}), 400
            
        data_consulta = str(dados.get('data', '')).strip()
        itens_selecionados = dados.get('itens', [])
        novo_status = str(dados.get('status', 'Não')).strip()
        
        if not data_consulta or not itens_selecionados:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum item selecionado.'}), 400
            
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(PLANILHA_BAIXAS) if 'PLANILHA_BAIXAS' in globals() else abrir_planilha_cache("BAIXAS")
        
        try:
            aba = planilha.worksheet(data_consulta)
        except Exception:
            return jsonify({'sucesso': False, 'mensagem': f'Aba da data {data_consulta} não encontrada.'}), 400
            
        linhas_planilha = aba.get_all_values()
        if not linhas_planilha or len(linhas_planilha) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'A planilha está vazia.'}), 400
            
        cabecalhos = [str(c).strip().upper() for c in linhas_planilha[0]]
        
        col_status_idx = None
        for i, h in enumerate(cabecalhos):
            if "STATUS" in h:
                col_status_idx = i + 1
                break
        if not col_status_idx:
            col_status_idx = 7 
            
        contador = 0
        
        for idx_l, linha in enumerate(linhas_planilha):
            if idx_l == 0:
                continue
                
            codigo_celula = str(linha[2]).strip() if len(linha) > 2 else ""
            tipo_celula = str(linha[4]).strip() if len(linha) > 4 else ""
            
            for item in itens_selecionados:
                item_codigo = str(item.get('codigo', '')).strip()
                item_tipo = str(item.get('tipo', '')).strip()
                
                if codigo_celula == item_codigo and tipo_celula == item_tipo:
                    aba.update_cell(idx_l + 1, col_status_idx, novo_status)
                    contador += 1
                    break
                
        return jsonify({'sucesso': True, 'mensagem': f'Status atualizado com sucesso em {contador} item(ns)!'})
        
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro interno no servidor: {str(e)}'}), 500





@app.route('/validar_saldo_erp_inventario', methods=['POST'])
def validar_saldo_erp_inventario():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        txt_saldos = dados.get('texto_saldos', '')
        itens_visiveis = dados.get('itens', [])
        
        if not txt_saldos.strip():
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum saldo informado.'}), 400

        saldos_dict = {}
        for linha in txt_saldos.strip().split('\n'):
            partes = linha.strip().split()
            if len(partes) >= 2:
                codigo = partes[0].strip().upper()
                try:
                    # Trata o formato do ERP: remove ponto de milhar e converte vírgula decimal
                    val_str = partes[1].strip()
                    if '.' in val_str and ',' in val_str:
                        val_str = val_str.replace('.', '').replace(',', '.')
                    elif ',' in val_str:
                        val_str = val_str.replace(',', '.')
                    elif '.' in val_str:
                        # Se for no formato "8.000" (milhar sem decimal)
                        val_str = val_str.replace('.', '')
                    
                    qtd = float(val_str)
                    saldos_dict[codigo] = saldos_dict.get(codigo, 0.0) + qtd
                except ValueError:
                    continue

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        
        for item in itens_visiveis:
            aba = item.get('Aba')
            linha = int(item.get('Linha'))
            codigo_ordem = str(item.get('Codigo', '')).strip().upper()
            
            try:
                qtd_str = str(item.get('Quantidade', '1')).strip()
                limpa_qtd = ''.join(c for c in qtd_str if c.isdigit() or c in '.,')
                qtd_ordem = float(limpa_qtd.replace('.', '').replace(',', '.')) if limpa_qtd else 1.0
            except ValueError:
                qtd_ordem = 1.0

            if codigo_ordem in saldos_dict:
                saldo_erp = saldos_dict[codigo_ordem]
                # Soma o Saldo ERP com a Quantidade do item
                total_calculado = saldo_erp + qtd_ordem
                
                # Formata como inteiro limpo com ponto separador de milhar (ex: 10.752)
                val_int = int(round(total_calculado))
                val_formatado = f"{val_int:,}".replace(",", ".")

                if total_calculado >= 0:
                    status_erp_str = f"Suficiente ({val_formatado})"
                else:
                    status_erp_str = f"Insuficiente ({val_formatado})"
            else:
                status_erp_str = "Insuficiente (0)"

            item['Status_ERP'] = status_erp_str

            # Atualiza na planilha do Google Sheets a coluna Status_ERP
            try:
                sheet_mov_aba = planilha_mov.worksheet(aba)
                cabecalho = [col.upper().strip() for col in sheet_mov_aba.row_values(1)]
                col_erp_idx = None
                for idx, col in enumerate(cabecalho):
                    if col == 'STATUS_ERP':
                        col_erp_idx = idx + 1
                        break
                if not col_erp_idx:
                    col_erp_idx = len(cabecalho) + 1
                    if col_erp_idx > sheet_mov_aba.col_count:
                        sheet_mov_aba.add_cols(col_erp_idx - sheet_mov_aba.col_count)
                    sheet_mov_aba.update_cell(1, col_erp_idx, 'STATUS_ERP')
                sheet_mov_aba.update_cell(linha, col_erp_idx, status_erp_str)
            except Exception:
                pass

        return jsonify({'sucesso': True, 'itens': itens_visiveis, 'mensagem': 'Validação de Saldo ERP concluída!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500





# 1. Rota para alterar IVE de uma única linha (checkbox individual da tabela)
@app.route('/atualizar_ive', methods=['POST'])
def atualizar_ive():
    dados = request.get_json(force=True, silent=True) or {}
    aba = dados.get('aba')
    linha = dados.get('linha')
    ive_status = dados.get('ive_status') or dados.get('ive')
    
    if isinstance(ive_status, bool):
        ive_status = 'Sim' if ive_status else 'Não'

    if not aba or linha is None or not ive_status:
        return jsonify({'sucesso': False, 'mensagem': 'Dados incompletos.'}), 400

    try:
        linha_int = int(linha)
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        sheet_mov = planilha_mov.worksheet(aba)

        cabecalho = [str(col).upper().strip() for col in sheet_mov.row_values(1)]
        coluna_idx = None

        for idx, col in enumerate(cabecalho):
            if col == 'IVE':
                coluna_idx = idx + 1
                break

        # Se não existir, fixa obrigatoriamente na Coluna H (índice 8)
        if not coluna_idx:
            coluna_idx = 8
            while sheet_mov.col_count < coluna_idx:
                sheet_mov.add_cols(1)
            sheet_mov.update_cell(1, coluna_idx, 'IVE')

        sheet_mov.update_cell(linha_int, coluna_idx, str(ive_status))

        return jsonify({'sucesso': True, 'mensagem': 'IVE atualizado com sucesso!'})
    except Exception as e:
        print(f"Erro ao atualizar IVE: {str(e)}")
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500




# 2. Rota para alterar em massa (Inventário Feito ou IVE) sem estourar limite da API
@app.route('/atualizar_inventario_em_massa', methods=['POST'])
def atualizar_inventario_em_massa():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        itens = dados.get('itens', [])
        tipo_atualizacao = dados.get('tipo') # 'status' ou 'ive'

        if not itens:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum item selecionado.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        abas_cache = {}

        for item in itens:
            nome_aba = item.get('aba')
            linha = int(item.get('linha'))

            if nome_aba not in abas_cache:
                try:
                    abas_cache[nome_aba] = planilha_mov.worksheet(nome_aba)
                except:
                    continue

            sheet_aba = abas_cache[nome_aba]
            cabecalhos = [str(c).upper().strip() for c in sheet_aba.row_values(1)]

            if tipo_atualizacao == 'status':
                novo_valor = item.get('status')
                col_name_targets = ['INVENTARIO FEITO', 'INVENTARIO', 'INVENTÁRIO FEITO']
                fallback_col = 6
            else: # 'ive'
                novo_valor = item.get('ive_status') or item.get('ive')
                if isinstance(novo_valor, bool):
                    novo_valor = 'Sim' if novo_valor else 'Não'
                col_name_targets = ['IVE']
                fallback_col = 7

            col_idx = None
            for idx, col in enumerate(cabecalhos):
                if col in col_name_targets:
                    col_idx = idx + 1
                    break

            if not col_idx:
                col_idx = fallback_col
                if col_idx > sheet_aba.col_count:
                    sheet_aba.add_cols(1)
                sheet_aba.update_cell(1, col_idx, col_name_targets[0])

            sheet_aba.update_cell(linha, col_idx, str(novo_valor))

        return jsonify({'sucesso': True, 'mensagem': 'Atualização em massa concluída com sucesso!'})
    except Exception as e:
        print(f"Erro no processamento em massa: {str(e)}")
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500




@app.route('/validar_saldo_erp', methods=['POST'])
def validar_saldo_erp():
    txt_saldos = request.form.get('txt_saldos_erp', '')
    aba_origem = request.form.get('aba_origem', 'inventario')
    
    try:
        if txt_saldos.strip():
            saldos_dict = {}
            for linha in txt_saldos.strip().split('\n'):
                partes = linha.strip().split()
                if len(partes) >= 2:
                    codigo = partes[0].strip().upper()
                    try:
                        qtd = float(partes[1].replace(',', '.'))
                        saldos_dict[codigo] = saldos_dict.get(codigo, 0.0) + qtd
                    except ValueError:
                        continue

            gc = conectar_google_sheets()
            if gc:
                planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
                todas_abas = planilha_mov.worksheets()
                
                for aba in todas_abas:
                    # Verifica se a aba é uma data válida (ex: 2026-10-15)
                    try:
                        datetime.strptime(aba.title.strip(), '%Y-%m-%d')
                    except ValueError:
                        continue
                    
                    linhas = aba.get_all_values()
                    if not linhas or len(linhas) < 2:
                        continue
                        
                    cabecalhos = [str(c).strip().upper() for c in linhas[0]]
                    if "CÓDIGO" not in cabecalhos and "CODIGO" not in cabecalhos:
                        continue
                        
                    col_codigo_idx = cabecalhos.index("CÓDIGO") + 1 if "CÓDIGO" in cabecalhos else cabecalhos.index("CODIGO") + 1
                    col_qtd_idx = cabecalhos.index("QUANTIDADE") + 1 if "QUANTIDADE" in cabecalhos else 4
                    
                    # Identifica ou cria a coluna Status_ERP se não existir
                    if "STATUS_ERP" not in cabecalhos:
                        col_erp_idx = len(cabecalhos) + 1
                        if col_erp_idx > aba.col_count:
                            aba.add_cols(col_erp_idx - aba.col_count)
                        aba.update_cell(1, col_erp_idx, "Status_ERP")
                    else:
                        col_erp_idx = cabecalhos.index("STATUS_ERP") + 1
                        
                    cell_updates = []
                    for idx_l, linha_vals in enumerate(linhas[1:], start=2):
                        if not any(linha_vals):
                            continue
                        
                        # Proteção contra linhas curtas
                        if len(linha_vals) < (col_codigo_idx - 1) or len(linha_vals) < (col_qtd_idx - 1):
                            continue
                            
                        codigo_item = str(linha_vals[col_codigo_idx - 1]).strip().upper()
                        
                        try:
                            qtd_str = str(linha_vals[col_qtd_idx - 1]).strip()
                            limpa_qtd = ''.join(c for c in qtd_str if c.isdigit() or c in '.,')
                            qtd_ordem = float(limpa_qtd.replace(',', '.')) if limpa_qtd else 1.0
                        except ValueError:
                            qtd_ordem = 1.0
                            
                        if codigo_item in saldos_dict:
                            saldo_erp = saldos_dict[codigo_item]
                            status_str = f"Suficiente ({int(saldo_erp)})" if saldo_erp >= qtd_ordem else f"Insuficiente ({int(saldo_erp)})"
                        else:
                            status_str = "Insuficiente (0)"
                            
                        cell_updates.append({
                            'range': gspread.utils.rowcol_to_a1(idx_l, col_erp_idx),
                            'values': [[status_str]]
                        })
                        
                    if cell_updates:
                        aba.batch_update(cell_updates)
                        
        flash("Validação de Saldo do ERP concluída com sucesso!", "success")
    except Exception as e:
        print(f"Erro ao validar saldo ERP: {e}")
        flash(f"Erro ao processar validação ERP: {e}", "danger")
        
    return redirect(url_for('index'))



@app.route('/salvar_suficiente_erp', methods=['POST'])
def salvar_suficiente_erp():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        itens = dados.get('itens', [])
        
        if not itens:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum item enviado para salvar.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        abas_cache = {}

        for item in itens:
            nome_aba = item.get('aba')
            linha = int(item.get('linha'))
            valor_erp = item.get('valor') # Ex: "Suficiente (15)" ou o número do saldo

            if not nome_aba:
                continue

            if nome_aba not in abas_cache:
                try:
                    abas_cache[nome_aba] = planilha_mov.worksheet(nome_aba)
                except:
                    continue

            sheet_aba = abas_cache[nome_aba]
            cabecalhos = [str(c).upper().strip() for c in sheet_aba.row_values(1)]

            # Procura pela coluna de Saldo ERP pelo nome ou define fixamente na Coluna I (índice 9)
            coluna_idx = None
            for idx, col in enumerate(cabecalhos):
                if 'SALDO' in col or 'ERP' in col:
                    coluna_idx = idx + 1
                    break

            if not coluna_idx:
                coluna_idx = 9  # Coluna I para o Saldo ERP
                while sheet_aba.col_count < coluna_idx:
                    sheet_aba.add_cols(1)
                sheet_aba.update_cell(1, coluna_idx, 'Saldo ERP')

            # Atualiza apenas a célula correspondente ao saldo na linha da aba, preservando F e G intactas
            sheet_aba.update_cell(linha, coluna_idx, str(valor_erp))

        return jsonify({'sucesso': True, 'mensagem': 'Saldos do ERP gravados com sucesso!'})
        
    except Exception as e:
        print(f"Erro ao salvar saldo ERP: {str(e)}")
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500





@app.route('/exportar_excel_consultar_baixas', methods=['GET'])
def exportar_excel_consultar_baixas():
    data_consulta = request.args.get('data', '').strip()
    filtro_tipo = request.args.get('tipo', 'TODOS').strip().lower()
    filtro_status_erp = request.args.get('status_erp', 'TODOS').strip().lower()

    if not data_consulta:
        return "Data não informada.", 400

    try:
        gc = conectar_google_sheets()
        if not gc:
            return "Erro de conexão com o Google Sheets.", 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        
        try:
            sheet_mov = planilha_mov.worksheet(data_consulta)
        except gspread.exceptions.WorksheetNotFound:
            return f"Nenhuma baixa encontrada para o dia {data_consulta}.", 404

        linhas = sheet_mov.get_all_values()
        if not linhas or len(linhas) < 2:
            return "A planilha está vazia.", 404

        cabecalhos = [str(c).strip().upper() for c in linhas[0]]

        import csv
        from io import StringIO
        from flask import Response

        output = StringIO()
        writer = csv.writer(output, delimiter=';')
        
        # Cabeçalho do CSV correspondente à aba de Consulta
        writer.writerow(['Data', 'Código', 'Quantidade', 'Tipo', 'Status ERP', 'Status Baixa'])

        for idx in range(1, len(linhas)):
            row = linhas[idx]
            if not any(row):
                continue
            
            # Extração segura dos campos
            data_val = row[cabecalhos.index("DATA")] if "DATA" in cabecalhos and len(row) > cabecalhos.index("DATA") else data_consulta
            codigo_val = row[cabecalhos.index("CÓDIGO")] if "CÓDIGO" in cabecalhos and len(row) > cabecalhos.index("CÓDIGO") else (row[cabecalhos.index("CODIGO")] if "CODIGO" in cabecalhos and len(row) > cabecalhos.index("CODIGO") else "")
            qtd_val = row[cabecalhos.index("QUANTIDADE")] if "QUANTIDADE" in cabecalhos and len(row) > cabecalhos.index("QUANTIDADE") else "1"
            tipo_val = row[cabecalhos.index("TIPO")] if "TIPO" in cabecalhos and len(row) > cabecalhos.index("TIPO") else "Baixa Diaria"
            status_val = row[cabecalhos.index("STATUS")] if "STATUS" in cabecalhos and len(row) > cabecalhos.index("STATUS") else "Não"
            
            # Status ERP (se existir coluna)
            status_erp_val = "Não informado"
            if "STATUS_ERP" in cabecalhos and len(row) > cabecalhos.index("STATUS_ERP"):
                status_erp_val = row[cabecalhos.index("STATUS_ERP")] or "Não informado"

            # Aplicação dos filtros do utilizador
            if filtro_tipo != 'todos' and tipo_val.strip().lower() != filtro_tipo:
                continue

            if filtro_status_erp != 'todos':
                if filtro_status_erp == 'ok' and 'ok' not in status_erp_val.lower():
                    continue
                if filtro_status_erp == 'insuficiente' and 'insuficiente' not in status_erp_val.lower():
                    continue

            writer.writerow([data_val, codigo_val, qtd_val, tipo_val, status_erp_val, status_val])

        output.seek(0)
        
        return Response(
            output.getvalue(),
            mimetype="text/csv",
            headers={"Content-Disposition": f"attachment;filename=consultar_baixas_{data_consulta}.csv"}
        )

    except Exception as e:
        return f"Erro ao exportar Excel: {str(e)}", 500





@app.route('/consultar_baguetes_periodo', methods=['GET'])
def consultar_baguetes_periodo():
    inicio_str = request.args.get('inicio')
    fim_str = request.args.get('fim')
    
    if not inicio_str or not fim_str:
        return jsonify({'sucesso': False, 'mensagem': 'Datas de início e fim obrigatórias.'}), 400
    
    try:
        data_inicio = datetime.strptime(inicio_str.strip(), '%Y-%m-%d')
        data_fim = datetime.strptime(fim_str.strip(), '%Y-%m-%d')
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        lista_perdas = []
        lista_sucatas = []
        todas_abas = planilha_mov.worksheets()
        
        tipos_perdas_validos = ['baixa diaria', 'perfil maior', 'perfil menor', 'erro no corte', 'outros']

        prefixos_map = {
            "B219P-": "BJ03",
            "B219-": "BJ05",
            "B072-": "BJ06L",
            "B708-": "BJ06L",
            "B120-": "BJ06L",
            "B249-": "BB01B",
            "B248-": "BB01B",
            "B221-": "BJ05",
            "B013-": "BJ03"
        }

        for aba in todas_abas:
            nome_aba = aba.title.strip()
            
            if ' ' in nome_aba:
                nome_aba = nome_aba.split(' ')[0]
            if 'T' in nome_aba:
                nome_aba = nome_aba.split('T')[0]

            try:
                data_aba = datetime.strptime(nome_aba, '%Y-%m-%d')
                
                if data_inicio <= data_aba <= data_fim:
                    linhas = aba.get_all_values()
                    if not linhas or len(linhas) < 2:
                        continue
                    
                    cabecalhos = [str(c).strip().upper() for c in linhas[0]]
                    
                    for index in range(1, len(linhas)):
                        row = linhas[index]
                        if not any(row):
                            continue
                        
                        codigo_val = ''
                        for h in ["CÓDIGO", "CODIGO"]:
                            if h in cabecalhos and len(row) > cabecalhos.index(h):
                                codigo_val = str(row[cabecalhos.index(h)]).strip()
                                break
                        if not codigo_val and len(row) > 2:
                            codigo_val = str(row[2]).strip()

                        if not codigo_val.upper().startswith('B'):
                            continue

                        tipo_val = 'Baixa Diaria'
                        for h in ["TIPO"]:
                            if h in cabecalhos and len(row) > cabecalhos.index(h):
                                tipo_val = str(row[cabecalhos.index(h)]).strip()
                                break
                        if tipo_val == 'Baixa Diaria' and len(row) > 4:
                            tipo_val = str(row[4]).strip()

                        tipo_lower = tipo_val.lower()
                        
                        # AJUSTE AQUI: Incluído 'ajuste entrada' para somar junto com as sucatas/aproveitamentos
                        is_sucata = 'aproveitamento de sucata' in tipo_lower or 'aproveitamento' in tipo_lower or 'sucata' in tipo_lower or 'ajuste entrada' in tipo_lower
                        is_perda = any(p in tipo_lower for p in tipos_perdas_validos)

                        if not is_sucata and not is_perda:
                            continue

                        codigo_up = codigo_val.upper()
                        perfil_atribuido = None
                        for pref, prof in prefixos_map.items():
                            if codigo_up.startswith(pref):
                                perfil_atribuido = prof
                                break

                        if not perfil_atribuido:
                            continue

                        qtd_val = 1.0
                        for h in ["QUANTIDADE"]:
                            if h in cabecalhos and len(row) > cabecalhos.index(h):
                                try:
                                    qtd_val = float(str(row[cabecalhos.index(h)]).replace(',', '.'))
                                except:
                                    qtd_val = 1.0
                                break

                        medida_val = 0.0
                        if '-' in codigo_val:
                            partes = codigo_val.split('-')
                            parte_final = partes[-1].strip()
                            try:
                                medida_val = float(parte_final.replace(',', '.')) / 10.0
                            except:
                                medida_val = 0.0

                        item_dict = {
                            "data": nome_aba,
                            "codigo": codigo_val,
                            "quantidade": qtd_val,
                            "tipo": tipo_val,
                            "perfil": perfil_atribuido,
                            "medida": medida_val
                        }

                        if is_sucata:
                            lista_sucatas.append(item_dict)
                        else:
                            lista_perdas.append(item_dict)

            except ValueError:
                continue

        return jsonify({'sucesso': True, 'perdas': lista_perdas, 'sucatas': lista_sucatas})
    
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500






@app.route('/atualizar_status_lote', methods=['POST'])
def atualizar_status_lote():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        ids = dados.get('ids', [])
        feito_val = dados.get('feito', False)
        
        if not ids:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum ID fornecido.'}), 400
            
        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        
        ids_restantes = set(ids)
        
        for aba in planilha.worksheets():
            if not ids_restantes:
                break
            if aba.title.upper() in ["LIXEIRA", "DADOS"]:
                continue
                
            linhas = aba.get_all_values()
            if not linhas or len(linhas) < 2:
                continue
                
            cabecalhos = [str(c).strip().upper() for c in linhas[0]]
            if "ID" not in cabecalhos:
                continue
                
            col_id_idx = cabecalhos.index("ID") + 1
            col_status_idx = None
            for h in ["STATUS", "FEITO"]:
                if h in cabecalhos:
                    col_status_idx = cabecalhos.index(h) + 1
                    break
            if not col_status_idx:
                col_status_idx = len(cabecalhos) + 1
                aba.update_cell(1, col_status_idx, "Status")
                
            for idx, row in enumerate(linhas[1:], start=2):
                val_id = str(row[col_id_idx - 1]).strip() if len(row) >= col_id_idx else ""
                if val_id in ids_restantes:
                    aba.update_cell(idx, col_status_idx, "Sim" if feito_val else "Não")
                    ids_restantes.remove(val_id)
                    
        return jsonify({'sucesso': True, 'mensagem': 'Lote atualizado com sucesso!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500


@app.route('/listar_lixeira', methods=['GET'])
def listar_lixeira():
    try:
        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        try:
            aba_lixeira = planilha.worksheet("LIXEIRA")
        except:
            return jsonify({'sucesso': True, 'itens': []})
            
        linhas = aba_lixeira.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': True, 'itens': []})
            
        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        itens = []
        
        for idx, row in enumerate(linhas[1:], start=2):
            if not any(row):
                continue
            
            # Ajuste exato dos índices para corresponder à sua planilha:
            # Coluna A (0): ID
            # Coluna B (1): Data
            # Coluna C (2): Código Principal
            # Coluna D (3): Quantidade Ordem
            val_id = row[cabecalhos.index("ID")] if "ID" in cabecalhos and len(row) > cabecalhos.index("ID") else (row[0] if len(row) > 0 else str(idx))
            val_data = row[1] if len(row) > 1 else ""                  # Coluna B
            val_codigo = row[2] if len(row) > 2 else ""              # Coluna C
            val_qtd = row[3] if len(row) > 3 else ""                     # Coluna D

            itens.append({
                "linha": idx,
                "id": str(val_id).strip(),
                "data": val_data,
                "codigoPrincipal": val_codigo,
                "quantidadeOrdem": val_qtd
            })
            
        return jsonify({'sucesso': True, 'itens': itens})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500




@app.route('/remover_definitivo_lixeira', methods=['POST'])
def remover_definitivo_lixeira():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_item = str(dados.get('id', '')).strip()
        
        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)
        aba_lixeira = planilha.worksheet("LIXEIRA")
        
        linhas = aba_lixeira.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Lixeira vazia.'}), 404
            
        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        col_id_idx = cabecalhos.index("ID") if "ID" in cabecalhos else 0
        
        for idx, row in enumerate(linhas[1:], start=2):
            val_id = str(row[col_id_idx]).strip() if len(row) > col_id_idx else ""
            if val_id == id_item:
                aba_lixeira.delete_rows(idx)
                return jsonify({'sucesso': True, 'mensagem': 'Item excluído definitivamente!'})
                
        return jsonify({'sucesso': False, 'mensagem': 'Item não encontrado na lixeira.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500





@app.route('/consultar_etiquetas', methods=['GET'])
def consultar_etiquetas():
    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        # Abre o ficheiro próprio de etiquetas
        planilha = abrir_planilha_cache(NOME_PLANILHA_ETIQUETA_PROPRIA)
        try:
            sheet = planilha.worksheet('etiqueta')
        except:
            sheet = planilha.sheet1
            
        dados = sheet.get_all_records()
        
        itens = []
        for row in dados:
            id_val = str(row.get('ID') or row.get('id') or '')
            codigo = str(row.get('CODIGO') or row.get('Codigo') or '')
            descricao = str(row.get('DESCRICAO') or row.get('Descricao') or '')
            quantidade = row.get('QUANTIDADE') or row.get('Quantidade') or 1
            
            if codigo:
                itens.append({
                    'id': id_val,
                    'codigo': codigo,
                    'descricao': descricao,
                    'quantidade': quantidade
                })
        return jsonify({'sucesso': True, 'itens': itens})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)})

@app.route('/salvar_etiquetas', methods=['POST'])
def salvar_etiquetas():
    try:
        data = request.get_json(force=True, silent=True) or {}
        novos_itens = data.get('itens', [])
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(NOME_PLANILHA_ETIQUETA_PROPRIA)
        try:
            sheet = planilha.worksheet('etiqueta')
        except:
            sheet = planilha.sheet1
        
        linhas_para_adicionar = []
        for item in novos_itens:
            id_unico = str(uuid.uuid4())[:8]
            codigo = item.get('codigo')
            descricao = item.get('descricao')
            quantidade = item.get('quantidade')
            linhas_para_adicionar.append([id_unico, codigo, descricao, quantidade])
            
        if linhas_para_adicionar:
            sheet.append_rows(linhas_para_adicionar)
            
        return jsonify({'sucesso': True, 'mensagem': 'Etiquetas salvas com sucesso!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)})

@app.route('/excluir_etiqueta', methods=['POST'])
def excluir_etiqueta():
    try:
        data = request.get_json(force=True, silent=True) or {}
        id_alvo = str(data.get('id'))
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(NOME_PLANILHA_ETIQUETA_PROPRIA)
        try:
            sheet = planilha.worksheet('etiqueta')
        except:
            sheet = planilha.sheet1
            
        dados = sheet.get_all_records()
        
        linha_encontrada = None
        for idx, row in enumerate(dados):
            row_id = str(row.get('ID') or row.get('id') or '')
            if row_id == id_alvo:
                linha_encontrada = idx + 2
                break
                
        if linha_encontrada:
            sheet.delete_rows(linha_encontrada)
            return jsonify({'sucesso': True, 'mensagem': 'Etiqueta excluída com sucesso!'})
        else:
            return jsonify({'sucesso': False, 'mensagem': 'ID não encontrado na planilha.'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)})

@app.route('/limpar_etiquetas', methods=['POST'])
def limpar_etiquetas():
    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(NOME_PLANILHA_ETIQUETA_PROPRIA)
        try:
            sheet = planilha.worksheet('etiqueta')
        except:
            sheet = planilha.sheet1
            
        sheet.clear()
        sheet.append_row(['ID', 'CODIGO', 'DESCRICAO', 'QUANTIDADE'])
        return jsonify({'sucesso': True, 'mensagem': 'Todas as etiquetas foram limpas.'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)})





produtos_acessorios_cache = []
codigos_acessorios_validos_set = set()

def carregar_base_acessorios():
    global produtos_acessorios_cache, codigos_acessorios_validos_set
    try:
        gc = conectar_google_sheets()
        if not gc:
            return
        
        planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
        sheet = planilha.worksheet('PRODUTOS')
        dados = sheet.get_all_records()
        df = pd.DataFrame(dados)
        
        produtos_acessorios_cache = []
        codigos_acessorios_validos_set = set()
        for _, row in df.iterrows():
            # Procura pela coluna B ou com o nome 'CODIGO' / 'Código' / 'A'
            codigo = str(row.get('CODIGO') or row.get('Código') or row.get('Código Acessório') or list(row.values)[0] or '').strip()
            descricao = str(row.get('DESCRICAO') or row.get('Descrição') or '').strip()
            if codigo and codigo != 'nan':
                produtos_acessorios_cache.append({'codigo': codigo, 'descricao': descricao})
                codigos_acessorios_validos_set.add(codigo)
                
        print(f"[INFO] {len(produtos_acessorios_cache)} acessórios carregados com sucesso!")
    except Exception as e:
        print(f"[ERRO] Falha ao carregar acessórios: {e}")

# Chame a função no início junto com os outros carregamentos
carregar_base_acessorios()


@app.route('/buscar_produtos_acessorios', methods=['GET'])
def buscar_produtos_acessorios():
    termo = request.args.get('termo', '').lower().strip()
    if not termo:
        return jsonify([])
    
    resultados = []
    for p in produtos_acessorios_cache:
        if termo in p['codigo'].lower() or termo in p['descricao'].lower():
            resultados.append(p)
            if len(resultados) >= 15:
                break
    return jsonify(resultados)



def _converter_qtd_acessorio(valor):
    if isinstance(valor, (int, float)):
        return valor
    texto = str(valor or "").strip().replace(",", ".")
    try:
        num = float(texto)
        return int(num) if num.is_integer() else num
    except ValueError:
        return 0




NOME_ABA_ACESSORIOS = "movimentacao"
CABECALHO_ACESSORIOS = ["ID", "Data", "Código", "Quantidade", "Tipo", "Status", "Valor Unitário"]


def _obter_aba_acessorios(planilha):
    try:
        aba = planilha.worksheet(NOME_ABA_ACESSORIOS)
        aba_nova = False
    except Exception:
        aba = planilha.add_worksheet(title=NOME_ABA_ACESSORIOS, rows=2000, cols=len(CABECALHO_ACESSORIOS))
        aba_nova = True

    linhas = aba.get_all_values()
    if not linhas:
        aba.append_row(CABECALHO_ACESSORIOS, value_input_option="USER_ENTERED")
        aba_nova = True
    return aba, aba_nova


@app.route("/salvar_lote_acessorios", methods=["POST"])
def salvar_lote_acessorios():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        data_str = str(dados.get("data", "")).strip()
        itens = dados.get("itens") or []

        if not data_str or not itens:
            return jsonify({"sucesso": False, "mensagem": "Data ou itens não informados."}), 400

        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)

        aba_mov, aba_nova = _obter_aba_acessorios(planilha)

        tem_baixa_acessorios = any(
            str(item.get("TIPO", item.get("tipo", ""))).strip() == "Baixa Acessórios"
            for item in itens
        )
        mapa_valores = carregar_mapa_valores_acessorios(planilha) if tem_baixa_acessorios else {}

        # Mapeia linhas existentes da MESMA data por (DATA, CODIGO, TIPO) -> linha (1-based)
        existentes_map = {}
        if not aba_nova:
            linhas_atuais = aba_mov.get_all_values()
            if linhas_atuais and len(linhas_atuais) >= 2:
                cab = [str(c).strip().upper() for c in linhas_atuais[0]]
                idx_data = cab.index("DATA") if "DATA" in cab else 1
                idx_cod = cab.index("CÓDIGO") if "CÓDIGO" in cab else (cab.index("CODIGO") if "CODIGO" in cab else 2)
                idx_qtd = cab.index("QUANTIDADE") if "QUANTIDADE" in cab else 3
                idx_tipo = cab.index("TIPO") if "TIPO" in cab else 4
                idx_val = cab.index("VALOR UNITÁRIO") if "VALOR UNITÁRIO" in cab else 6

                for i, linha in enumerate(linhas_atuais[1:], start=2):
                    dt_ex = str(linha[idx_data]).strip() if len(linha) > idx_data else ""
                    cod_ex = str(linha[idx_cod]).strip().upper() if len(linha) > idx_cod else ""
                    tipo_ex = str(linha[idx_tipo]).strip() if len(linha) > idx_tipo else ""
                    if dt_ex == data_str and cod_ex:
                        existentes_map[(dt_ex, cod_ex, tipo_ex)] = {
                            "row": i,
                            "qtd": _converter_qtd_acessorio(linha[idx_qtd] if len(linha) > idx_qtd else 0),
                            "valor": str(linha[idx_val]).strip() if len(linha) > idx_val else "",
                            "col_qtd": idx_qtd + 1,
                            "col_val": idx_val + 1,
                        }

        codigos_sem_valor = []
        linhas_para_adicionar = []
        updates_celulas = []

        for item in itens:
            codigo = str(item.get("CODIGO", item.get("codigo", ""))).strip().upper()
            quantidade = _converter_qtd_acessorio(item.get("QUANTIDADE", item.get("quantidade", 0)))
            tipo = str(item.get("TIPO", item.get("tipo", ""))).strip()
            id_mov = str(item.get("ID") or item.get("id") or uuid.uuid4().hex[:8]).strip()
            status = str(item.get("STATUS", item.get("status", "Não"))).strip()

            if tipo == "Baixa Acessórios":
                if codigo in mapa_valores:
                    valor_unit = mapa_valores[codigo]
                else:
                    valor_unit = ""
                    if codigo and codigo not in codigos_sem_valor:
                        codigos_sem_valor.append(codigo)
            else:
                valor_unit = ""

            chave = (data_str, codigo, tipo)
            if chave in existentes_map:
                info = existentes_map[chave]
                nova_qtd = info["qtd"] + quantidade
                info["qtd"] = nova_qtd
                if info["row"] is not None:
                    updates_celulas.append({
                        "range": gspread.utils.rowcol_to_a1(info["row"], info["col_qtd"]),
                        "values": [[nova_qtd]],
                    })
                    if tipo == "Baixa Acessórios" and not info["valor"] and valor_unit:
                        info["valor"] = valor_unit
                        updates_celulas.append({
                            "range": gspread.utils.rowcol_to_a1(info["row"], info["col_val"]),
                            "values": [[valor_unit]],
                        })
                else:
                    # Item já entrou em linhas_para_adicionar neste mesmo lote: soma direto na linha pendente
                    for linha_pend in linhas_para_adicionar:
                        if linha_pend[1] == data_str and linha_pend[2] == codigo and linha_pend[4] == tipo:
                            linha_pend[3] = nova_qtd
                            if tipo == "Baixa Acessórios" and not linha_pend[6] and valor_unit:
                                linha_pend[6] = valor_unit
                            break
            else:
                linhas_para_adicionar.append([id_mov, data_str, codigo, quantidade, tipo, status, valor_unit])
                existentes_map[chave] = {
                    "row": None,
                    "qtd": quantidade,
                    "valor": valor_unit,
                    "col_qtd": 4,
                    "col_val": 7,
                }

        if updates_celulas:
            aba_mov.batch_update(updates_celulas, value_input_option="USER_ENTERED")

        if linhas_para_adicionar:
            aba_mov.append_rows(linhas_para_adicionar, value_input_option="USER_ENTERED")

        alerta_sem_valor = ""
        if codigos_sem_valor:
            alerta_sem_valor = (
                "O produto não tem valor cadastrado na aba Valor: "
                + ", ".join(codigos_sem_valor)
            )

        return jsonify({
            "sucesso": True,
            "mensagem": "Acessórios salvos e somados com sucesso!",
            "alerta_sem_valor": alerta_sem_valor
        })
    except Exception as e:
        return jsonify({"sucesso": False, "mensagem": str(e)}), 500



@app.route("/preencher_valores_anteriores_acessorios", methods=["POST"])
def preencher_valores_anteriores_acessorios():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        data_alvo = str(dados.get("data", "")).strip()

        if not data_alvo:
            return jsonify({"sucesso": False, "mensagem": "Selecione a data da aba."}), 400

        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache("acessorios_movimentacao")

        try:
            aba = planilha.worksheet(data_alvo)
        except Exception:
            return jsonify({"sucesso": False, "mensagem": f"A aba '{data_alvo}' não foi encontrada na planilha."}), 404

        mapa_valores = carregar_mapa_valores_acessorios(planilha)
        if not mapa_valores:
            return jsonify({"sucesso": False, "mensagem": "Nenhum valor cadastrado na aba Valor."}), 400

        linhas = aba.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({"sucesso": False, "mensagem": f"A aba '{data_alvo}' está vazia."}), 400

        updates_aba = []
        for idx, row in enumerate(linhas[1:], start=2):
            codigo = str(row[2]).strip().upper() if len(row) >= 3 else ""
            tipo = str(row[4]).strip() if len(row) >= 5 else ""

            if tipo == "Baixa Acessórios" and codigo in mapa_valores:
                updates_aba.append({
                    "range": f"G{idx}",
                    "values": [[mapa_valores[codigo]]]
                })

        if updates_aba:
            aba.batch_update(updates_aba, value_input_option="USER_ENTERED")
            return jsonify({
                "sucesso": True,
                "mensagem": f"Sucesso! {len(updates_aba)} item(ns) de 'Baixa Acessórios' atualizado(s) na aba {data_alvo}."
            })
        else:
            return jsonify({
                "sucesso": True,
                "mensagem": f"Nenhum item de 'Baixa Acessórios' com valor cadastrado foi encontrado na aba {data_alvo}."
            })

    except Exception as e:
        return jsonify({"sucesso": False, "mensagem": str(e)}), 500



@app.route('/consultar_acessorios', methods=['GET'])
def consultar_acessorios():
    inicio_str = request.args.get('inicio')
    fim_str = request.args.get('fim')
    
    if not inicio_str or not fim_str:
        return jsonify({'sucesso': False, 'mensagem': 'Datas obrigatórias.'}), 400
    
    try:
        data_inicio = datetime.strptime(inicio_str.strip(), '%Y-%m-%d')
        data_fim = datetime.strptime(fim_str.strip(), '%Y-%m-%d')
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão.'}), 500

        planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
        todas_abas = planilha.worksheets()
        lista_itens = []

        for aba in todas_abas:
            nome_aba = aba.title.strip()
            if nome_aba.upper() in ['PRODUTOS', 'MOVIMENTACAO', 'LIXEIRA']:
                continue
            
            aba_data_str = nome_aba.split(' ')[0]
            try:
                data_aba = datetime.strptime(aba_data_str, '%Y-%m-%d')
                if data_inicio <= data_aba <= data_fim:
                    linhas = aba.get_all_values()
                    if not linhas or len(linhas) < 2:
                        continue
                    
                    cabecalhos = [str(c).strip().upper() for c in linhas[0]]
                    for index in range(1, len(linhas)):
                        row = linhas[index]
                        if not any(row):
                            continue
                        
                        row_id = row[cabecalhos.index("ID")] if "ID" in cabecalhos and len(row) > cabecalhos.index("ID") else f"{aba_data_str}_{index}"
                        codigo_val = row[cabecalhos.index("CÓDIGO")] if "CÓDIGO" in cabecalhos and len(row) > cabecalhos.index("CÓDIGO") else (row[cabecalhos.index("CODIGO")] if "CODIGO" in cabecalhos else row[2])
                        qtd_val = int(float(str(row[cabecalhos.index("QUANTIDADE")]).replace(',', '.'))) if "QUANTIDADE" in cabecalhos else 1
                        tipo_val = row[cabecalhos.index("TIPO")] if "TIPO" in cabecalhos else "Baixa Acessórios"
                        status_val = row[cabecalhos.index("STATUS")] if "STATUS" in cabecalhos else "Não"

                        lista_itens.append({
                            "id": row_id,
                            "data": aba_data_str,
                            "codigo": codigo_val,
                            "quantidade": qtd_val,
                            "tipo": tipo_val,
                            "status": status_val,
                            "aba": nome_aba,
                            "linha": index + 1
                        })
            except ValueError:
                continue

        return jsonify({'sucesso': True, 'itens': lista_itens})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500

@app.route('/excluir_acessorio', methods=['POST'])
def excluir_acessorio():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        data_mov = dados.get('data')
        id_alvo = str(dados.get('id', '')).strip()

        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
        sheet = planilha.worksheet(data_mov)
        
        linhas = sheet.get_all_values()
        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        col_id_idx = cabecalhos.index("ID") + 1

        for idx, row in enumerate(linhas[1:], start=2):
            if str(row[col_id_idx - 1]).strip() == id_alvo:
                sheet.delete_rows(idx)
                return jsonify({'sucesso': True, 'mensagem': 'Excluído com sucesso!'})
                
        return jsonify({'sucesso': False, 'mensagem': 'Item não encontrado.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500



@app.route('/editar_acessorio', methods=['POST'])
def editar_acessorio():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        data_mov = dados.get('data')
        id_alvo = str(dados.get('id', '')).strip()
        nova_quantidade = dados.get('quantidade')

        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
        sheet = planilha.worksheet(data_mov)
        
        linhas = sheet.get_all_values()
        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        
        col_id_idx = cabecalhos.index("ID") + 1
        col_qtd_idx = cabecalhos.index("QUANTIDADE") + 1

        for idx, row in enumerate(linhas[1:], start=2):
            if str(row[col_id_idx - 1]).strip() == id_alvo:
                sheet.update_cell(idx, col_qtd_idx, nova_quantidade)
                return jsonify({'sucesso': True, 'mensagem': 'Quantidade atualizada com sucesso!'})
                
        return jsonify({'sucesso': False, 'mensagem': 'Item não encontrado.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500



# ==========================================
# MÓDULO DE RECEBIMENTO DE MERCADORIA
# ==========================================

produtos_recebimento_cache = []
codigos_recebimento_validos_set = set()

def carregar_base_recebimento():
    global produtos_recebimento_cache, codigos_recebimento_validos_set
    try:
        gc = conectar_google_sheets()
        if not gc:
            return
        
        planilha = abrir_planilha_cache(NOME_PLANILHA_RECEBIMENTO)
        try:
            sheet = planilha.worksheet('PRODUTOS')
        except:
            sheet = planilha.sheet1
            
        dados = sheet.get_all_records()
        df = pd.DataFrame(dados)
        
        produtos_recebimento_cache = []
        codigos_recebimento_validos_set = set()
        for _, row in df.iterrows():
            codigo = str(row.get('CODIGO') or row.get('Código') or list(row.values)[0] or '').strip()
            descricao = str(row.get('DESCRICAO') or row.get('Descrição') or '').strip()
            if codigo and codigo != 'nan':
                produtos_recebimento_cache.append({'codigo': codigo, 'descricao': descricao})
                codigos_recebimento_validos_set.add(codigo.upper())
                
        print(f"[INFO] {len(produtos_recebimento_cache)} produtos de recebimento carregados!")
    except Exception as e:
        print(f"[ERRO] Falha ao carregar base de recebimento: {e}")

carregar_base_recebimento()

@app.route('/buscar_produtos_recebimento', methods=['GET'])
def buscar_produtos_recebimento():
    termo = request.args.get('termo', '').lower().strip()
    if not termo:
        return jsonify([])
    
    resultados = []
    for p in produtos_recebimento_cache:
        if termo in p['codigo'].lower() or termo in p['descricao'].lower():
            resultados.append(p)
            if len(resultados) >= 15:
                break
    return jsonify(resultados)

@app.route('/salvar_recebimento', methods=['POST'])
def salvar_recebimento():
    dados = request.get_json(force=True, silent=True) or {}
    data_lote = dados.get('data')
    tipo_mov = dados.get('tipo_mov') # 'entrada_nomus' ou 'produtos_recebidos'
    codigo = str(dados.get('codigo', '')).strip().upper()
    try:
        quantidade = int(dados.get('quantidade', 1))
    except:
        quantidade = 1

    if not data_lote or not codigo:
        return jsonify({'sucesso': False, 'mensagem': 'Data ou código não informados!'})

    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'})

        planilha = abrir_planilha_cache(NOME_PLANILHA_RECEBIMENTO)
        
        try:
            sheet = planilha.worksheet(data_lote)
        except gspread.exceptions.WorksheetNotFound:
            sheet = planilha.add_worksheet(title=data_lote, rows="1000", cols="7")
            # Cabeçalho corrigido alinhado ao padrão correto do dia 30/10/2026
            sheet.append_row(["ID", "Data", "entrada nomus", "Recebidos", "qtd nomus", "qtd recebido", "total"])

        row_id = str(uuid.uuid4())[:8]
        
        # Mapeamento ajustado para gravar nas colunas exatas da planilha
        if tipo_mov == 'entrada_nomus':
            # Entrada no Estoque Nomus (Retira) -> Vai para 'entrada nomus' e 'qtd nomus'
            qtd_nomus = quantidade
            qtd_recebido = 0
            total = -quantidade
            linha_dados = [row_id, data_lote, codigo, "", qtd_nomus, qtd_recebido, total]
        else:
            # Produtos Recebidos e Conferidos (Entra) -> Vai para 'Recebidos' e 'qtd recebido'
            qtd_nomus = 0
            qtd_recebido = quantidade
            total = quantidade
            linha_dados = [row_id, data_lote, "", codigo, qtd_nomus, qtd_recebido, total]

        sheet.append_row(linha_dados)
        return jsonify({'sucesso': True, 'mensagem': 'Registo guardado com sucesso!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)})




@app.route('/consultar_recebimento', methods=['GET'])
def consultar_recebimento():
    try:
        inicio = request.args.get('inicio')
        fim = request.args.get('fim')
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(NOME_PLANILHA_RECEBIMENTO)
        
        # 1. Carrega todos os produtos oficiais da base
        produtos_base = {}
        try:
            sheet_prods = planilha.worksheet('PRODUTOS')
        except:
            try:
                sheet_prods = planilha.sheet1
            except:
                sheet_prods = None

        if sheet_prods:
            registos_prods = sheet_prods.get_all_records()
            for r in registos_prods:
                cod = str(r.get('CODIGO') or r.get('Código') or list(r.values)[0] or '').strip().upper()
                desc = str(r.get('DESCRICAO') or r.get('Descrição') or 'Produto / Opcional').strip()
                if cod and cod != 'NAN':
                    produtos_base[cod] = desc

        saldos_dict = {cod: 0.0 for cod in produtos_base.keys()}
        entradas_lista = []
        saidas_lista = []
        
        dt_inicio = datetime.strptime(inicio.strip(), '%Y-%m-%d') if inicio else None
        dt_fim = datetime.strptime(fim.strip(), '%Y-%m-%d') if fim else None

        todas_abas = planilha.worksheets()
        for aba in todas_abas:
            nome_aba = aba.title.strip()
            if nome_aba.upper() in ['PRODUTOS', 'SALDOS', 'LIXEIRA']:
                continue
                
            try:
                data_aba = datetime.strptime(nome_aba.split(' ')[0], '%Y-%m-%d')
            except ValueError:
                continue
                
            linhas = aba.get_all_values()
            if not linhas or len(linhas) < 2:
                continue
                
            cabecalhos = [str(c).strip().upper() for c in linhas[0]]
            idx_id = cabecalhos.index("ID") if "ID" in cabecalhos else 0
            idx_data = cabecalhos.index("DATA") if "DATA" in cabecalhos else 1
            idx_ent_nomus = cabecalhos.index("ENTRADA NOMUS") if "ENTRADA NOMUS" in cabecalhos else 2
            idx_sai_rec = cabecalhos.index("SAIDA RECEBIDO") if "SAIDA RECEBIDO" in cabecalhos else 3
            idx_qtd_ent = cabecalhos.index("QTD ENTRADA") if "QTD ENTRADA" in cabecalhos else 4
            idx_qtd_sai = cabecalhos.index("QTD SAIDA") if "QTD SAIDA" in cabecalhos else 5
            
            for row_idx, row in enumerate(linhas[1:], start=2):
                if not any(row):
                    continue
                    
                row_id = str(row[idx_id]).strip() if len(row) > idx_id else f"{nome_aba}_{row_idx}"
                data_item = str(row[idx_data]).strip() if len(row) > idx_data else nome_aba
                
                cod_entrada = str(row[idx_ent_nomus]).strip().upper() if len(row) > idx_ent_nomus else ""
                cod_saida = str(row[idx_sai_rec]).strip().upper() if len(row) > idx_sai_rec else ""
                
                try:
                    qtd_ent = float(str(row[idx_qtd_ent]).replace(',', '.')) if len(row) > idx_qtd_ent and row[idx_qtd_ent] != '' else 0.0
                except:
                    qtd_ent = 0.0
                    
                try:
                    qtd_sai = float(str(row[idx_qtd_sai]).replace(',', '.')) if len(row) > idx_qtd_sai and row[idx_qtd_sai] != '' else 0.0
                except:
                    qtd_sai = 0.0

                # Correção da visualização:
                # ENTRADAS (Produtos Recebidos / Coluna D) -> Vão para a tabela verde de Entradas
                if cod_saida and qtd_sai > 0:
                    if cod_saida not in saldos_dict:
                        saldos_dict[cod_saida] = 0.0
                        produtos_base[cod_saida] = 'Produto / Opcional'
                    saldos_dict[cod_saida] += qtd_sai
                    
                    if not dt_inicio or not dt_fim or (dt_inicio <= data_aba <= dt_fim):
                        entradas_lista.append({
                            'aba': nome_aba, 'id': row_id, 'data': data_item, 'codigo': cod_saida, 'quantidade': qtd_sai
                        })

                # SAÍDAS (Estoque Nomus / Coluna C) -> Vão para a tabela azul de Saídas
                if cod_entrada and qtd_ent > 0:
                    if cod_entrada not in saldos_dict:
                        saldos_dict[cod_entrada] = 0.0
                        produtos_base[cod_entrada] = 'Produto / Opcional'
                    saldos_dict[cod_entrada] -= qtd_ent
                    
                    if not dt_inicio or not dt_fim or (dt_inicio <= data_aba <= dt_fim):
                        saidas_lista.append({
                            'aba': nome_aba, 'id': row_id, 'data': data_item, 'codigo': cod_entrada, 'quantidade': qtd_ent
                        })

        lista_saldos = []
        for cod, desc in produtos_base.items():
            saldo_total = saldos_dict.get(cod, 0.0)
            lista_saldos.append({
                'codigo': cod,
                'descricao': desc,
                'saldo': saldo_total
            })

        return jsonify({
            'sucesso': True,
            'saldos': lista_saldos,
            'entradas': entradas_lista,
            'saidas': saidas_lista
        })
        
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500




@app.route('/excluir_recebimento', methods=['POST'])
def excluir_recebimento():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        aba = dados.get('aba')
        id_alvo = str(dados.get('id')).strip()
        
        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache(NOME_PLANILHA_RECEBIMENTO)
        sheet = planilha.worksheet(aba)
        
        linhas = sheet.get_all_values()
        for idx, row in enumerate(linhas[1:], start=2):
            if str(row[0]).strip() == id_alvo:
                sheet.delete_rows(idx)
                return jsonify({'sucesso': True, 'mensagem': 'Excluído com sucesso!'})
        return jsonify({'sucesso': False, 'mensagem': 'Item não encontrado.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)})

@app.route('/editar_recebimento', methods=['POST'])
def editar_recebimento():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        aba = dados.get('aba')
        id_alvo = str(dados.get('id')).strip()
        nova_qtd = float(str(dados.get('quantidade')).replace(',', '.'))
        
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(NOME_PLANILHA_RECEBIMENTO)
        sheet = planilha.worksheet(aba)
        
        linhas = sheet.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Aba vazia.'}), 404
            
        cabecalhos = [str(c).strip().lower() for c in linhas[0]]
        
        idx_id = cabecalhos.index("id") + 1 if "id" in cabecalhos else 1
        idx_qtd_nomus = cabecalhos.index("qtd nomus") + 1 if "qtd nomus" in cabecalhos else 5
        idx_qtd_recebido = cabecalhos.index("qtd recebido") + 1 if "qtd recebido" in cabecalhos else 6
        idx_total = cabecalhos.index("total") + 1 if "total" in cabecalhos else 7

        for idx, row in enumerate(linhas[1:], start=2):
            val_id = str(row[idx_id - 1]).strip() if len(row) >= idx_id else ""
            if val_id == id_alvo:
                val_recebido_atual = str(row[idx_qtd_recebido - 1]).strip() if len(row) >= idx_qtd_recebido else ""
                
                # Se a linha original pertencia aos "Recebidos", atualiza ela e zera a do Nomus. Caso contrário, faz o oposto.
                if val_recebido_atual != '' and float(val_recebido_atual.replace(',', '.') or 0) > 0:
                    sheet.update_cell(idx, idx_qtd_recebido, nova_qtd)
                    sheet.update_cell(idx, idx_qtd_nomus, 0)
                    sheet.update_cell(idx, idx_total, nova_qtd)
                else:
                    sheet.update_cell(idx, idx_qtd_nomus, nova_qtd)
                    sheet.update_cell(idx, idx_qtd_recebido, 0)
                    sheet.update_cell(idx, idx_total, -nova_qtd)
                    
                return jsonify({'sucesso': True, 'mensagem': 'Atualizado com sucesso!'})
                
        return jsonify({'sucesso': False, 'mensagem': 'Item não encontrado pelo ID.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500


@app.route('/atualizar_tipo_lote_por_id', methods=['POST'])
def atualizar_tipo_lote_por_id():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        if not dados:
            return jsonify({'sucesso': False, 'mensagem': 'Dados inválidos enviados.'}), 400

        data_consulta = str(dados.get('data', '')).strip()
        ids_selecionados = [str(i).strip() for i in dados.get('ids', []) if str(i).strip()]
        novo_tipo = str(dados.get('tipo', '')).strip()

        if not ids_selecionados or not novo_tipo:
            return jsonify({'sucesso': False, 'mensagem': 'Dados incompletos para a alteração.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        aba = obter_aba_movimentacoes(planilha, criar=False)
        if not aba:
            return jsonify({'sucesso': False, 'mensagem': f'Aba "{NOME_ABA_MOVIMENTACAO}" não encontrada.'}), 400

        linhas_planilha = _executar_sheets_com_retry(lambda: aba.get_all_values(), tentativas=2)
        if not linhas_planilha or len(linhas_planilha) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'A planilha está vazia.'}), 400

        cabecalhos = [_norm_col(c) for c in linhas_planilha[0]]

        if "ID" not in cabecalhos or "TIPO" not in cabecalhos:
            return jsonify({'sucesso': False, 'mensagem': 'Colunas ID ou TIPO não encontradas na planilha.'}), 400

        col_id_idx = cabecalhos.index("ID") + 1
        col_tipo_idx = cabecalhos.index("TIPO") + 1
        col_data_idx = cabecalhos.index("DATA") + 1 if "DATA" in cabecalhos else None

        data_alvo_iso = _normalizar_data_iso(data_consulta) if data_consulta else ""
        ids_set = set(ids_selecionados)

        cell_updates = []
        contador = 0

        for idx_l in range(1, len(linhas_planilha)):
            linha = linhas_planilha[idx_l]
            if not any(linha):
                continue

            id_celula = str(linha[col_id_idx - 1]).strip() if len(linha) >= col_id_idx else ""
            if id_celula not in ids_set:
                continue

            if col_data_idx is not None and data_alvo_iso:
                data_celula_iso = _normalizar_data_iso(linha[col_data_idx - 1]) if len(linha) >= col_data_idx else ""
                if data_celula_iso and data_celula_iso != data_alvo_iso:
                    continue

            cell_address = gspread.utils.rowcol_to_a1(idx_l + 1, col_tipo_idx)
            cell_updates.append({
                'range': cell_address,
                'values': [[novo_tipo]]
            })
            contador += 1

        if cell_updates:
            _executar_sheets_com_retry(
                lambda: aba.batch_update(cell_updates, value_input_option='USER_ENTERED'),
                tentativas=3,
            )
            invalidar_cache_movimentacoes()

        return jsonify({'sucesso': True, 'mensagem': f'Tipo atualizado com sucesso em {contador} item(ns)!'})

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro interno no servidor: {str(e)}'}), 500


@app.route('/atualizar_status_acessorios_lote', methods=['POST'])
def atualizar_status_acessorios_lote():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        if not dados:
            return jsonify({'sucesso': False, 'mensagem': 'Dados inválidos enviados.'}), 400

        data_consulta = str(dados.get('data', '')).strip()
        ids_selecionados = [str(i).strip() for i in dados.get('ids', []) if str(i).strip()]
        novo_status = str(dados.get('status', 'Não')).strip()

        if not ids_selecionados:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum item selecionado.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
        aba, aba_nova = _obter_aba_acessorios(planilha)
        if aba_nova:
            return jsonify({'sucesso': False, 'mensagem': 'A planilha está vazia.'}), 400

        linhas_planilha = _executar_sheets_com_retry(lambda: aba.get_all_values(), tentativas=2)
        if not linhas_planilha or len(linhas_planilha) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'A planilha está vazia.'}), 400

        cabecalhos = [_norm_col(c) for c in linhas_planilha[0]]

        if "ID" not in cabecalhos or "STATUS" not in cabecalhos:
            return jsonify({'sucesso': False, 'mensagem': 'Colunas ID ou STATUS não encontradas na planilha.'}), 400

        col_id_idx = cabecalhos.index("ID") + 1
        col_status_idx = cabecalhos.index("STATUS") + 1
        col_data_idx = cabecalhos.index("DATA") + 1 if "DATA" in cabecalhos else None

        data_alvo_iso = _normalizar_data_iso(data_consulta) if data_consulta else ""
        ids_set = set(ids_selecionados)

        cell_updates = []
        contador = 0

        for idx_l in range(1, len(linhas_planilha)):
            linha = linhas_planilha[idx_l]
            if not any(linha):
                continue

            id_celula = str(linha[col_id_idx - 1]).strip() if len(linha) >= col_id_idx else ""
            if id_celula not in ids_set:
                continue

            if col_data_idx is not None and data_alvo_iso:
                data_celula_iso = _normalizar_data_iso(linha[col_data_idx - 1]) if len(linha) >= col_data_idx else ""
                if data_celula_iso and data_celula_iso != data_alvo_iso:
                    continue

            cell_address = gspread.utils.rowcol_to_a1(idx_l + 1, col_status_idx)
            cell_updates.append({
                'range': cell_address,
                'values': [[novo_status]]
            })
            contador += 1

        if cell_updates:
            _executar_sheets_com_retry(
                lambda: aba.batch_update(cell_updates, value_input_option='USER_ENTERED'),
                tentativas=3,
            )

        return jsonify({'sucesso': True, 'mensagem': f'Status atualizado com sucesso em {contador} acessório(s)!'})

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro interno no servidor: {str(e)}'}), 500



@app.route('/salvar_saldo_acessorio_lote', methods=['POST'])
def salvar_saldo_acessorio_lote():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        if not dados or 'itens' not in dados:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum dado enviado.'}), 400
            
        itens_recebidos = dados.get('itens', [])
        if not itens_recebidos:
            return jsonify({'sucesso': False, 'mensagem': 'A lista de itens está vazia.'}), 400
            
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
        
        # Garante que a aba SALDO_ACESSORIOS existe
        try:
            aba_saldo = planilha.worksheet("SALDO_ACESSORIOS")
        except Exception:
            aba_saldo = planilha.add_worksheet(title="SALDO_ACESSORIOS", rows="2000", cols="5")
            aba_saldo.append_row(["CODIGO", "QUANTIDADE"])
            
        linhas = aba_saldo.get_all_values()
        cabecalhos = [str(c).strip().upper() for c in linhas[0]] if linhas else []
        
        if "CODIGO" not in cabecalhos or "QUANTIDADE" not in cabecalhos:
            aba_saldo.clear()
            aba_saldo.append_row(["CODIGO", "QUANTIDADE"])
            linhas = aba_saldo.get_all_values()
            cabecalhos = ["CODIGO", "QUANTIDADE"]
            
        col_cod_idx = cabecalhos.index("CODIGO") + 1
        col_qtd_idx = cabecalhos.index("QUANTIDADE") + 1
        
        # Mapeia os códigos existentes para atualizar de forma rápida
        mapa_indices = {}
        for idx, linha in enumerate(linhas):
            if idx == 0:
                continue
            cod_atual = str(linha[col_cod_idx - 1]).strip().upper() if len(linha) >= col_cod_idx else ""
            if cod_atual:
                mapa_indices[cod_atual] = idx + 1 # Linha na planilha (1-based)
                
        cell_updates = []
        novas_linhas = []
        
        for item in itens_recebidos:
            codigo = str(item.get('codigo', '')).strip().upper()
            quantidade = str(item.get('quantidade', '')).strip()
            
            if not codigo:
                continue
                
            if codigo in mapa_indices:
                # Atualiza a linha existente
                row_num = mapa_indices[codigo]
                cell_address = gspread.utils.rowcol_to_a1(row_num, col_qtd_idx)
                cell_updates.append({
                    'range': cell_address,
                    'values': [[quantidade]]
                })
            else:
                # Adiciona à lista de novos itens para inserir no final
                novas_linhas.append([codigo, quantidade])
                # Evita duplicados na mesma importação em lote
                mapa_indices[codigo] = True 

        # Executa a atualização em lote das células existentes (1 única requisição em batch)
        if cell_updates:
            aba_saldo.batch_update(cell_updates)
            
        # Adiciona novos itens de uma só vez (1 única requisição)
        if novas_linhas:
            aba_saldo.append_rows(novas_linhas)
            
        return jsonify({'sucesso': True, 'mensagem': f'Saldo de {len(itens_recebidos)} acessórios atualizado com sucesso em lote!'})
        
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro interno no servidor: {str(e)}'}), 500



@app.route('/consultar_saldo_acessorios', methods=['GET'])
def consultar_saldo_acessorios():
    try:
        codigo_filtro = request.args.get('codigo', '').strip().upper()
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        try:
            planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
            aba_saldo = planilha.worksheet("SALDO_ACESSORIOS")
        except Exception:
            return jsonify({'sucesso': True, 'saldos': {}})
            
        linhas = aba_saldo.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': True, 'saldos': {}})
            
        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        if "CODIGO" not in cabecalhos or "QUANTIDADE" not in cabecalhos:
            return jsonify({'sucesso': True, 'saldos': {}})
            
        col_cod_idx = cabecalhos.index("CODIGO") + 1
        col_qtd_idx = cabecalhos.index("QUANTIDADE") + 1
        
        saldos = {}
        for idx, linha in enumerate(linhas):
            if idx == 0:
                continue
            cod = str(linha[col_cod_idx - 1]).strip().upper() if len(linha) >= col_cod_idx else ""
            qtd = str(linha[col_qtd_idx - 1]).strip() if len(linha) >= col_qtd_idx else "0"
            if cod:
                saldos[cod] = qtd
                
        return jsonify({'sucesso': True, 'saldos': saldos})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500



@app.route('/verificar_acessorios_existentes', methods=['POST'])
def verificar_acessorios_existentes():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        data_mov = request.args.get('data') or dados.get('data')
        itens = dados.get('itens', [])
        
        if not data_mov or not itens:
            return jsonify({'sucesso': True, 'itensDuplicados': []})
            
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500
            
        try:
            planilha = abrir_planilha_cache(NOME_PLANILHA_ACESSORIOS)
            aba = planilha.worksheet(data_mov)
        except Exception:
            # Se a aba do dia ainda não existe, significa que não há duplicados
            return jsonify({'sucesso': True, 'itensDuplicados': []})
            
        linhas = aba.get_all_values()
        if not linhas or len(linhas) < 2:
            return jsonify({'sucesso': True, 'itensDuplicados': []})
            
        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        col_cod_idx = cabecalhos.index("CÓDIGO") + 1 if "CÓDIGO" in cabecalhos else (cabecalhos.index("CODIGO") + 1 if "CODIGO" in cabecalhos else 3)
        col_tipo_idx = cabecalhos.index("TIPO") + 1 if "TIPO" in cabecalhos else 5
        
        # Coleta todos os itens já existentes na planilha nesta data
        existentes = set()
        for idx, linha in enumerate(linhas):
            if idx == 0: continue
            cod = str(linha[col_cod_idx - 1]).strip().upper() if len(linha) >= col_cod_idx else ""
            tipo = str(linha[col_tipo_idx - 1]).strip() if len(linha) >= col_tipo_idx else ""
            if cod:
                existentes.add(f"{cod}_{tipo}")
                
        itens_duplicados = []
        for item in itens:
            codigo = str(item.get('CODIGO', item.get('codigo', ''))).strip().upper()
            tipo = str(item.get('TIPO', item.get('tipo', 'Baixa Acessórios'))).strip()
            chave = f"{codigo}_{tipo}"
            
            if chave in existentes:
                itens_duplicados.append(f"{codigo} ({tipo})")
                
        return jsonify({'sucesso': True, 'itensDuplicados': itens_duplicados})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500



@app.route('/editar_ordem_criada', methods=['POST'])
def editar_ordem_criada():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_ordem = str(dados.get('id', '')).strip()
        data_ordem = str(dados.get('data', '')).strip()
        nova_qtd = dados.get('quantidade')

        if not id_ordem or nova_qtd is None:
            return jsonify({'sucesso': False, 'mensagem': 'ID ou quantidade não informados.'}), 400

        try:
            nova_qtd_num = int(float(str(nova_qtd).replace(',', '.').strip()))
            if nova_qtd_num <= 0:
                return jsonify({'sucesso': False, 'mensagem': 'A quantidade deve ser maior que zero.'}), 400
        except (ValueError, TypeError):
            return jsonify({'sucesso': False, 'mensagem': 'Quantidade inválida.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha = abrir_planilha_cache(PLANILHA_CRIAR_ORDENS)

        abas_para_buscar = []
        if data_ordem:
            try:
                abas_para_buscar.append(planilha.worksheet(data_ordem))
            except Exception:
                pass

        if not abas_para_buscar:
            for aba in planilha.worksheets():
                if aba.title.upper() not in ["LIXEIRA", "DADOS"]:
                    abas_para_buscar.append(aba)

        for aba in abas_para_buscar:
            linhas = aba.get_all_values()
            if not linhas or len(linhas) < 2:
                continue

            cabecalhos = [str(c).strip().upper() for c in linhas[0]]
            if "ID" not in cabecalhos:
                continue

            col_id_idx = cabecalhos.index("ID") + 1
            col_qtd_idx = None
            for h in ["QUANTIDADE ORDEM", "QUANTIDADE"]:
                if h in cabecalhos:
                    col_qtd_idx = cabecalhos.index(h) + 1
                    break

            if not col_qtd_idx:
                return jsonify({'sucesso': False, 'mensagem': 'Coluna Quantidade Ordem não encontrada na aba.'}), 400

            for idx, row in enumerate(linhas[1:], start=2):
                val_id = str(row[col_id_idx - 1]).strip() if len(row) >= col_id_idx else ""
                if val_id == id_ordem:
                    aba.update_cell(idx, col_qtd_idx, nova_qtd_num)
                    return jsonify({'sucesso': True, 'mensagem': 'Quantidade da ordem atualizada na planilha!'})

        return jsonify({'sucesso': False, 'mensagem': 'Ordem não encontrada pelo ID na planilha.'}), 404

    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao editar ordem: {str(e)}'}), 500




_CACHE_VALOR_ACESSORIO = {"timestamp": 0.0, "mapa": {}}


def _parse_valor_unitario(valor):
    if valor is None:
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor).replace("R$", "").strip()
    if not texto:
        return None
    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
        texto = texto.replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return None


def carregar_mapa_valores_acessorios(planilha, ttl_segundos=60):
    agora = time.time()
    if _CACHE_VALOR_ACESSORIO["mapa"] and (agora - _CACHE_VALOR_ACESSORIO["timestamp"]) < ttl_segundos:
        return _CACHE_VALOR_ACESSORIO["mapa"]

    mapa = {}
    try:
        aba_valor = planilha.worksheet("Valor")
        linhas = aba_valor.get_all_values()
        for row in linhas[1:]:
            cod = str(row[0]).strip().upper() if len(row) >= 1 else ""
            if cod and len(row) >= 2:
                val_num = _parse_valor_unitario(row[1])
                if val_num is not None:
                    mapa[cod] = val_num
        _CACHE_VALOR_ACESSORIO["timestamp"] = agora
        _CACHE_VALOR_ACESSORIO["mapa"] = mapa
    except Exception:
        pass
    return mapa


@app.route("/salvar_valores_acessorios", methods=["POST"])
def salvar_valores_acessorios():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        itens = dados.get("itens") or []
        if not itens:
            return jsonify({"sucesso": False, "mensagem": "Nenhum item enviado."}), 400

        gc = conectar_google_sheets()
        planilha = abrir_planilha_cache("acessorios_movimentacao")

        try:
            aba_valor = planilha.worksheet("Valor")
        except Exception:
            aba_valor = planilha.add_worksheet(title="Valor", rows=200, cols=5)

        linhas = aba_valor.get_all_values()
        if not linhas:
            aba_valor.append_rows([["codigo", "valor unitario"]], value_input_option="USER_ENTERED")
            linhas = [["codigo", "valor unitario"]]

        mapa_linhas = {}
        for idx, row in enumerate(linhas[1:], start=2):
            cod = str(row[0]).strip().upper() if len(row) >= 1 else ""
            if cod:
                mapa_linhas[cod] = idx

        updates_lote = []
        novas_linhas = []
        codigos_vistos = set()

        for item in itens:
            cod = str(item.get("codigo", "")).strip().upper()
            val_num = _parse_valor_unitario(item.get("valor_unitario"))
            if not cod or val_num is None or cod in codigos_vistos:
                continue
            codigos_vistos.add(cod)

            if cod in mapa_linhas:
                linha_idx = mapa_linhas[cod]
                updates_lote.append({
                    "range": f"B{linha_idx}",
                    "values": [[val_num]]
                })
            else:
                novas_linhas.append([cod, val_num])

        if updates_lote:
            aba_valor.batch_update(updates_lote, value_input_option="USER_ENTERED")
        if novas_linhas:
            aba_valor.append_rows(novas_linhas, value_input_option="USER_ENTERED")

        if "_CACHE_VALOR_ACESSORIO" in globals():
            _CACHE_VALOR_ACESSORIO["timestamp"] = 0.0
            _CACHE_VALOR_ACESSORIO["mapa"] = {}

        return jsonify({
            "sucesso": True,
            "mensagem": f"Valores salvos na aba Valor! ({len(updates_lote)} atualizado(s), {len(novas_linhas)} novo(s))"
        })
    except Exception as e:
        return jsonify({"sucesso": False, "mensagem": str(e)}), 500



def buscar_valor_unitario_acessorio(planilha, codigo):
    cod_alvo = str(codigo or "").strip().upper()
    if not cod_alvo:
        return ""
    try:
        aba_valor = planilha.worksheet("Valor")
        linhas = aba_valor.get_all_values()
        for row in linhas[1:]:
            cod = str(row[0]).strip().upper() if len(row) >= 1 else ""
            if cod == cod_alvo and len(row) >= 2:
                val_num = _parse_valor_unitario(row[1])
                return val_num if val_num is not None else ""
    except Exception:
        pass
    return ""

_CACHE_USUARIOS = {"linhas": None, "ts": 0.0}
_TTL_CACHE_USUARIOS = 120  # 2 minutos


def _ler_usuarios_cache(planilha_mov):
    agora = time.time()
    if _CACHE_USUARIOS["linhas"] is not None and (agora - _CACHE_USUARIOS["ts"]) < _TTL_CACHE_USUARIOS:
        return _CACHE_USUARIOS["linhas"], None

    aba_user = _obter_ou_criar_aba_usuario(planilha_mov)
    linhas, erro = _executar_sheets_seguro(
        lambda: aba_user.get_all_values(),
        tentativas=2,
        fallback=None,
    )
    if erro or linhas is None:
        if _CACHE_USUARIOS["linhas"] is not None:
            return _CACHE_USUARIOS["linhas"], None
        return None, erro or "Limite temporário do Google Sheets (429)."

    _CACHE_USUARIOS["linhas"] = linhas
    _CACHE_USUARIOS["ts"] = agora
    return linhas, None




def _obter_ou_criar_aba_usuario(planilha_mov):
    try:
        aba_user = planilha_mov.worksheet(NOME_ABA_USUARIOS)
    except gspread.exceptions.WorksheetNotFound:
        aba_user = planilha_mov.add_worksheet(title=NOME_ABA_USUARIOS, rows="200", cols="4")
        aba_user.append_row(["ID", "USUARIO", "SENHA", "NOME"])
        # Usuário inicial padrão caso a aba esteja sendo criada agora
        aba_user.append_row([str(uuid.uuid4())[:8], "admin", "1234", "Administrador"])
        return aba_user

    linhas = aba_user.get_all_values()
    if not linhas:
        aba_user.append_row(["ID", "USUARIO", "SENHA", "NOME"])
    return aba_user


@app.route('/login_usuario', methods=['POST'])
def login_usuario():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        usuario_input = str(dados.get('usuario', '')).strip()
        senha_input = str(dados.get('senha', '')).strip()

        if not usuario_input or not senha_input:
            return jsonify({'sucesso': False, 'mensagem': 'Informe usuário e senha.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        linhas, erro = _ler_usuarios_cache(planilha_mov)
        if erro or not linhas:
            msg = 'Limite de leitura do Google Sheets atingido (429). Aguarde ~1 min e tente novamente.'
            if erro and '429' not in str(erro):
                msg = f'Erro ao realizar login: {erro}'
            return jsonify({'sucesso': False, 'mensagem': msg}), 429 if '429' in msg else 500

        if len(linhas) < 2:
            return jsonify({'sucesso': False, 'mensagem': 'Nenhum usuário cadastrado.'}), 401

        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        idx_user = cabecalhos.index("USUARIO") if "USUARIO" in cabecalhos else 1
        idx_senha = cabecalhos.index("SENHA") if "SENHA" in cabecalhos else 2
        idx_nome = cabecalhos.index("NOME") if "NOME" in cabecalhos else 3

        for row in linhas[1:]:
            if not any(row):
                continue
            u_val = str(row[idx_user]).strip() if len(row) > idx_user else ""
            s_val = str(row[idx_senha]).strip() if len(row) > idx_senha else ""
            n_val = str(row[idx_nome]).strip() if len(row) > idx_nome else u_val

            if u_val.lower() == usuario_input.lower() and s_val == senha_input:
                return jsonify({
                    'sucesso': True,
                    'usuario': u_val,
                    'nome': n_val or u_val,
                    'mensagem': 'Login realizado com sucesso!'
                })

        return jsonify({'sucesso': False, 'mensagem': 'Usuário ou senha inválidos.'}), 401
    except Exception as e:
        if '429' in str(e):
            return jsonify({
                'sucesso': False,
                'mensagem': 'Limite de leitura do Google Sheets atingido (429). Aguarde ~1 min e tente novamente.'
            }), 429
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao realizar login: {str(e)}'}), 500


@app.route('/listar_usuarios', methods=['GET'])
def listar_usuarios():
    try:
        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        aba_user = _obter_ou_criar_aba_usuario(planilha_mov)
        linhas = aba_user.get_all_values()

        if len(linhas) < 2:
            return jsonify({'sucesso': True, 'usuarios': []})

        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        idx_id = cabecalhos.index("ID") if "ID" in cabecalhos else 0
        idx_user = cabecalhos.index("USUARIO") if "USUARIO" in cabecalhos else 1
        idx_nome = cabecalhos.index("NOME") if "NOME" in cabecalhos else 3

        usuarios = []
        for idx, row in enumerate(linhas[1:], start=2):
            if not any(row):
                continue
            u_id = str(row[idx_id]).strip() if len(row) > idx_id else str(idx)
            u_login = str(row[idx_user]).strip() if len(row) > idx_user else ""
            u_nome = str(row[idx_nome]).strip() if len(row) > idx_nome else u_login
            if u_login:
                usuarios.append({
                    'id': u_id,
                    'usuario': u_login,
                    'nome': u_nome or u_login
                })

        return jsonify({'sucesso': True, 'usuarios': usuarios})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500


@app.route('/cadastrar_usuario', methods=['POST'])
def cadastrar_usuario():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        usuario_novo = str(dados.get('usuario', '')).strip()
        senha_nova = str(dados.get('senha', '')).strip()
        nome_novo = str(dados.get('nome', '')).strip() or usuario_novo

        if not usuario_novo or not senha_nova:
            return jsonify({'sucesso': False, 'mensagem': 'Preencha usuário e senha.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        aba_user = _obter_ou_criar_aba_usuario(planilha_mov)
        linhas = aba_user.get_all_values()

        cabecalhos = [str(c).strip().upper() for c in linhas[0]] if linhas else ["ID", "USUARIO", "SENHA", "NOME"]
        idx_user = cabecalhos.index("USUARIO") if "USUARIO" in cabecalhos else 1

        for row in linhas[1:]:
            u_existente = str(row[idx_user]).strip() if len(row) > idx_user else ""
            if u_existente.lower() == usuario_novo.lower():
                return jsonify({'sucesso': False, 'mensagem': f'O usuário "{usuario_novo}" já está cadastrado.'}), 400

        novo_id = str(uuid.uuid4())[:8]
        aba_user.append_row([novo_id, usuario_novo, senha_nova, nome_novo], value_input_option='RAW')
        _CACHE_USUARIOS["ts"] = 0.0
        _CACHE_USUARIOS["linhas"] = None

        return jsonify({'sucesso': True, 'mensagem': f'Usuário "{usuario_novo}" cadastrado na aba usuario!'})
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': f'Erro ao cadastrar usuário: {str(e)}'}), 500


@app.route('/excluir_usuario', methods=['POST'])
def excluir_usuario():
    try:
        dados = request.get_json(force=True, silent=True) or {}
        id_alvo = str(dados.get('id', '')).strip()
        if not id_alvo:
            return jsonify({'sucesso': False, 'mensagem': 'ID do usuário não informado.'}), 400

        gc = conectar_google_sheets()
        if not gc:
            return jsonify({'sucesso': False, 'mensagem': 'Erro de conexão com o Google Sheets.'}), 500

        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        aba_user = _obter_ou_criar_aba_usuario(planilha_mov)
        linhas = aba_user.get_all_values()

        if len(linhas) <= 2:
            return jsonify({'sucesso': False, 'mensagem': 'Não é possível excluir o último usuário do sistema.'}), 400

        cabecalhos = [str(c).strip().upper() for c in linhas[0]]
        idx_id = cabecalhos.index("ID") if "ID" in cabecalhos else 0

        for idx, row in enumerate(linhas[1:], start=2):
            u_id = str(row[idx_id]).strip() if len(row) > idx_id else ""
            if u_id == id_alvo:
                aba_user.delete_rows(idx)
                _CACHE_USUARIOS["ts"] = 0.0
                _CACHE_USUARIOS["linhas"] = None
                
                return jsonify({'sucesso': True, 'mensagem': 'Usuário excluído com sucesso!'})

        return jsonify({'sucesso': False, 'mensagem': 'Usuário não encontrado.'}), 404
    except Exception as e:
        return jsonify({'sucesso': False, 'mensagem': str(e)}), 500

@app.route("/verificar_baixa_existente", methods=["POST"])
def verificar_baixa_existente():
    data = request.get_json(silent=True) or {}
    data_mov = str(data.get("data") or "").strip()
    codigo = str(data.get("codigo") or "").strip().upper()
    tipo = str(data.get("tipo") or "").strip().lower()
    qtd_nova = _parse_qtd(data.get("quantidade") or 0)

    if not data_mov or not codigo or not tipo:
        return jsonify({
            "sucesso": True,
            "existe": False,
            "ocorrencias": 0,
            "saldo_planilha": 0,
            "saldo_final": qtd_nova
        })

    gc = conectar_google_sheets()
    if not gc:
        return jsonify({"sucesso": False, "mensagem": "Erro de conexão com o Google Sheets."}), 500

    try:
        planilha_mov = abrir_planilha_cache(NOME_PLANILHA_MOVIMENTACAO)
        sheet_mov = planilha_mov.worksheet(data_mov)
        linhas = sheet_mov.get_all_values()
    except gspread.exceptions.WorksheetNotFound:
        return jsonify({
            "sucesso": True,
            "existe": False,
            "ocorrencias": 0,
            "saldo_planilha": 0,
            "saldo_final": qtd_nova
        })
    except Exception as e:
        return jsonify({"sucesso": False, "mensagem": f"Erro ao consultar planilha: {e}"}), 500

    if not linhas or len(linhas) < 2:
        return jsonify({
            "sucesso": True,
            "existe": False,
            "ocorrencias": 0,
            "saldo_planilha": 0,
            "saldo_final": qtd_nova
        })

    cab = [_norm_col(c) for c in linhas[0]]
    i_cod = cab.index("CODIGO") if "CODIGO" in cab else 2
    i_qtd = cab.index("QUANTIDADE") if "QUANTIDADE" in cab else 3
    i_tipo = cab.index("TIPO") if "TIPO" in cab else 4

    ocorrencias = 0
    saldo_planilha = 0.0

    for row in linhas[1:]:
        if not any(row):
            continue
        row = row + [""] * (len(cab) - len(row))
        r_cod = str(row[i_cod]).strip().upper()
        r_tipo = str(row[i_tipo]).strip().lower()
        if r_cod == codigo and r_tipo == tipo:
            ocorrencias += 1
            saldo_planilha += _parse_qtd(row[i_qtd])

    saldo_planilha = round(saldo_planilha, 4)
    return jsonify({
        "sucesso": True,
        "existe": ocorrencias > 0,
        "ocorrencias": ocorrencias,
        "saldo_planilha": saldo_planilha,
        "saldo_final": round(saldo_planilha + qtd_nova, 4)
    })



def _norm_col(nome):
    s = unicodedata.normalize("NFKD", str(nome or ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.strip().upper()

def _linhas_existentes(linhas):
    """Mapeia (CÓDIGO, tipo) -> primeira linha da aba, quantidade somada e status."""
    achados = {}
    if not linhas:
        return achados
    cab = [_norm_col(c) for c in linhas[0]]
    i_cod = cab.index("CODIGO") if "CODIGO" in cab else 2
    i_qtd = cab.index("QUANTIDADE") if "QUANTIDADE" in cab else 3
    i_tipo = cab.index("TIPO") if "TIPO" in cab else 4
    i_status = cab.index("STATUS") if "STATUS" in cab else 5

    for num, row in enumerate(linhas[1:], start=2):
        row = row + [""] * (len(cab) - len(row))
        chave = (row[i_cod].strip().upper(), row[i_tipo].strip().lower())
        if not chave[0]:
            continue
        qtd_row = _parse_qtd(row[i_qtd])
        item = achados.setdefault(chave, {
            "linha": num,
            "coluna_qtd": i_qtd + 1,
            "qtd_linha": qtd_row,
            "total": 0.0,
            "ja_baixado": False
        })
        item["total"] += qtd_row
        if row[i_status].strip().lower() == "sim":
            item["ja_baixado"] = True
    return achados




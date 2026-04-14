import os
import re
import locale
import tempfile

import numpy as np
import pandas as pd
from datetime import datetime
from flask import Blueprint, render_template, request, session, redirect, url_for, jsonify, send_file, flash, current_app
from docx import Document
from num2words import num2words
from werkzeug.utils import secure_filename
from io import BytesIO
from pathlib import Path
from dateutil.relativedelta import relativedelta

from gps_inter_risk.config import Config
from gps_inter_risk.funcoes_auxiliares import (
    extrair_insurers_aviation, extrair_insurers_por_coberturas,
    data_atual_pt, substituir_placeholder, formatar_valor,
    localizar_tabela_premios, extrair_premios_por_coluna, str_para_float
)

bp = Blueprint('gerador_proposta', __name__)

CAMINHO_PASTA_MODELOS = Config.CAMINHO_PASTA_MODELOS
CAMINHO_PASTA_PEDIDO_DE_EMISSAO = Config.CAMINHO_PASTA_PEDIDO_DE_EMISSAO

# Modelos de Pedido de Emissão
MODELO_AVIATION_PATH = CAMINHO_PASTA_PEDIDO_DE_EMISSAO / "Aviation" / "Ordem Firme - Aeronáutico (Atualizado).docx"
FL_DIR = CAMINHO_PASTA_PEDIDO_DE_EMISSAO / "Financial Lines"
MODELO_FL_PATH_DO         = FL_DIR / "Pedido de Emissão - DO - Modelo.docx"
MODELO_FL_PATH_EO         = FL_DIR / "Pedido de Emissão - EO - Modelo.docx"
MODELO_FL_PATH_CYBER      = FL_DIR / "Pedido de Emissão - CYBER - Modelo.docx"
MODELO_FL_PATH_DO_CAMED   = FL_DIR / "Pedido de Emissão - DO - Modelo - CAMED.docx"
MODELO_FL_PATH_EO_CAMED   = FL_DIR / "Pedido de Emissão - EO - Modelo - CAMED.docx"
MODELO_FL_PATH_CYBER_CAMED = FL_DIR / "Pedido de Emissão - CYBER - Modelo - CAMED.docx"


@bp.route('/gerador_proposta', methods=['GET', 'POST'])
def gerador_proposta():
    error_msg = None

    if request.method == 'POST':
        categoria = request.form['categoria']
        session['categoria'] = categoria

        # Caso seja Aviation
        if categoria == 'aviation':
            arquivo_ref_proposta_aviation = request.files.get('arquivo_base_proposta_aviation')
            EXTENSOES_AUTORIZADAS = ('.docx', '.xls', '.xlsx')
            if not arquivo_ref_proposta_aviation or not arquivo_ref_proposta_aviation.filename.lower().endswith(EXTENSOES_AUTORIZADAS):
                error_msg = "Por favor envie um arquivo .docx, .xls ou .xlsx para Aviation."
            else:
                caminho = os.path.join(current_app.config['PASTA_DE_UPLOADS'], secure_filename(arquivo_ref_proposta_aviation.filename))
                arquivo_ref_proposta_aviation.save(caminho)
                session['arquivo_base'] = caminho
                session['utilizacao'] = request.form.get('utilizacao', '')
                session['num_limites'] = [1]
                session['limites']     = [1]

        # Caso seja Financial Lines
        elif categoria == 'financial':
            session['utilizacao']  = ''
            session['num_limites'] = int(request.form['num_limites'])
            session['limites']     = list(map(int, request.form['limites'].split(',')))
            session['defesa']      = request.form['defesa']

        elif categoria == 'ramos_elementares':
            pass  # campos do segurado/seguro coletados nas etapas 2 e 3

        if error_msg is None:
            session['corretora']       = int(request.form['corretora'])
            session['ramo']            = int(request.form['ramo'])
            session['num_seguradoras'] = int(request.form['num_seguradoras'])
            session['seguradoras']     = request.form['seguradoras'].split(',')
            session['moeda']           = request.form['moeda']

            if categoria == 'ramos_elementares':
                return redirect(url_for('gerador_proposta.info_segurado'))

            session['cliente']         = request.form['cliente']
            session['cnpj']            = request.form['cnpj']
            return redirect(url_for('gerador_proposta.formulario_completo'))

    return render_template('gerador_proposta.html')


# Etapa 2 (RE) — Informações do Segurado
@bp.route('/info_segurado', methods=['GET', 'POST'])
def info_segurado():
    if request.method == 'POST':
        session['cliente']                        = request.form['cliente']
        session['cnpj']                           = request.form['cnpj']
        session['endereco_sede']                  = request.form.get('endereco_sede', '')
        session['cossegurados']                   = request.form.get('cossegurados', '').replace('\r\n', '\n').strip()
        session['faturamento_bruto']              = request.form['faturamento_bruto']
        session['moeda_faturamento']              = request.form['moeda_faturamento']
        session['nome_representante_segurado']    = request.form['nome_representante_segurado']
        session['telefone_representante_segurado'] = request.form['telefone_representante_segurado']
        session['email_representante_segurado']   = request.form['email_representante_segurado']
        return redirect(url_for('gerador_proposta.info_seguro'))
    return render_template('gerador_proposta_info_segurado.html')


# Etapa 3 (RE) — Informações do Seguro
@bp.route('/info_seguro', methods=['GET', 'POST'])
def info_seguro():
    if request.method == 'POST':
        session['proposta_interface']  = request.form.get('proposta_interface', '')
        session['modalidade']          = request.form.get('modalidade', '')
        session['atividade_principal'] = request.form.get('atividade_principal', '')
        session['territorio']          = request.form.get('territorio', '')
        session['valor_risco']         = request.form.get('valor_risco', '')
        session['vigencia_12']         = bool(request.form.get('vigencia_12'))
        session['vigencia_18']         = bool(request.form.get('vigencia_18'))
        session['limites']             = [1]  # 1 linha de prêmio por seguradora

        # Parsear datas de vigência em componentes separados
        try:
            locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8')
        except locale.Error:
            locale.setlocale(locale.LC_ALL, '')

        ini = request.form.get('inicio_vigencia', '')
        fim = request.form.get('fim_vigencia', '')
        if ini:
            dt = datetime.strptime(ini, '%Y-%m-%d')
            session['dia_ini_vig'] = str(dt.day)
            session['mes_ini_vig'] = dt.strftime('%B')
            session['ano_ini_vig'] = str(dt.year)
        if fim:
            dt = datetime.strptime(fim, '%Y-%m-%d')
            session['dia_fim_vig'] = str(dt.day)
            session['mes_fim_vig'] = dt.strftime('%B')
            session['ano_fim_vig'] = str(dt.year)

        return redirect(url_for('gerador_proposta.formulario_completo'))
    return render_template('gerador_proposta_info_seguro.html')


# Página para coletar os prêmios líquidos
@bp.route('/formulario_completo', methods=['GET', 'POST'])
def formulario_completo():
    seguradoras = session.get('seguradoras') or []
    limites     = session.get('limites') or []

    categoria   = session.get('categoria')
    vigencia_12 = session.get('vigencia_12', False)
    vigencia_18 = session.get('vigencia_18', False)

    if request.method == 'POST':
        premios_liquidos = {}
        try:
            if categoria == 'ramos_elementares':
                # Parsear prêmios separados por vigência
                premios_liquidos_12 = {}
                premios_liquidos_18 = {}
                for idx, seguradora in enumerate(seguradoras):
                    seg_key = seguradora.strip()
                    if vigencia_12:
                        raw = request.form.get(f'premios_liquidos_12_{idx}_0', '')
                        valor = str_para_float(raw)
                        if valor == 0.0 and raw.strip():
                            raise ValueError('Campo vazio ou inválido')
                        premios_liquidos_12[seg_key] = [valor]
                    if vigencia_18:
                        raw = request.form.get(f'premios_liquidos_18_{idx}_0', '')
                        valor = str_para_float(raw)
                        if valor == 0.0 and raw.strip():
                            raise ValueError('Campo vazio ou inválido')
                        premios_liquidos_18[seg_key] = [valor]
                session['premios_liquidos_12'] = premios_liquidos_12
                session['premios_liquidos_18'] = premios_liquidos_18
                # Manter premios_liquidos genérico (usa 12 meses como padrão se existir)
                session['premios_liquidos'] = premios_liquidos_12 if vigencia_12 else premios_liquidos_18
            else:
                for idx, seguradora in enumerate(seguradoras):
                    valores = []
                    for jdx in range(len(limites)):
                        raw = request.form.get(f'premios_liquidos_{idx}_{jdx}', '')
                        valor = str_para_float(raw)
                        if valor == 0.0 and raw.strip():
                            raise ValueError('Campo vazio ou inválido')
                        valores.append(valor)
                    premios_liquidos[seguradora.strip()] = valores
                session['premios_liquidos'] = premios_liquidos

            session['limites'] = limites  # mantém normalizado
            return redirect(url_for('gerador_proposta.gerar_documento'))

        except Exception:
            error_msg = "Há valores inválidos. Use o formato 1.234,56."
            return render_template(
                'gerador_proposta_premio_liquido.html',
                seguradoras=seguradoras,
                limites=limites,
                categoria=categoria,
                vigencia_12=vigencia_12,
                vigencia_18=vigencia_18,
                error_msg=error_msg
            )

    # GET
    return render_template(
        'gerador_proposta_premio_liquido.html',
        seguradoras=seguradoras,
        limites=limites,
        categoria=categoria,
        vigencia_12=vigencia_12,
        vigencia_18=vigencia_18
    )


# Função para gerar o documento
def _carregar_dados_sessao():
    """Carrega todos os dados da session necessários para gerar o documento."""
    dados = {
        'categoria':          session.get('categoria'),
        'cliente':            session.get('cliente'),
        'cnpj':               session.get('cnpj', ''),
        'endereco':           '',
        'cossegurados':       '',
        'endereco_sede':      '',
        'moeda_faturamento':  '',
        'faturamento_bruto':  '',
        'nome_representante_segurado':     '',
        'telefone_representante_segurado': '',
        'email_representante_segurado':    '',
        'atividade_principal': '',
        'territorio':         '',
        'proposta_interface': '',
        'modalidade':         '',
        'valor_risco':        '',
        'dia_ini_vig': '', 'mes_ini_vig': '', 'ano_ini_vig': '',
        'dia_fim_vig': '', 'mes_fim_vig': '', 'ano_fim_vig': '',
        'prefixo': '', 'fabricante': '', 'modelo': '', 'ano_aeronave': '',
        'serie': '', 'peso': '', 'assentos': '',
        'valor_casco': '', 'valor_guerra': '', 'valor_civil': '', 'valor_avn52e': '',
        'ambito': '',
        'corretora_escolhida': session.get('corretora'),
        'ramo_escolhido':      session.get('ramo'),
        'seguradoras':         session.get('seguradoras'),
        'limites':             session.get('limites'),
        'parcelamento':        session.get('parcelamento'),
        'premios_liquidos':    session.get('premios_liquidos'),
        'utilizacao':          session.get('utilizacao', ''),
        'moeda':               session.get('moeda', 'BRL'),
        'defesa':              session.get('defesa') or '0',
    }

    cat = dados['categoria']
    if cat == 'ramos_elementares':
        dados.update({
            'endereco_sede':      session.get('endereco_sede', ''),
            'cossegurados':       session.get('cossegurados', ''),
            'moeda_faturamento':  session.get('moeda_faturamento', ''),
            'faturamento_bruto':  session.get('faturamento_bruto', ''),
            'nome_representante_segurado':     session.get('nome_representante_segurado'),
            'telefone_representante_segurado': session.get('telefone_representante_segurado'),
            'email_representante_segurado':    session.get('email_representante_segurado'),
            'atividade_principal': session.get('atividade_principal', ''),
            'territorio':          session.get('territorio', ''),
            'proposta_interface':  session.get('proposta_interface', ''),
            'modalidade':          session.get('modalidade', ''),
            'valor_risco':         session.get('valor_risco', ''),
            'dia_ini_vig': session.get('dia_ini_vig', ''),
            'mes_ini_vig': session.get('mes_ini_vig', ''),
            'ano_ini_vig': session.get('ano_ini_vig', ''),
            'dia_fim_vig': session.get('dia_fim_vig', ''),
            'mes_fim_vig': session.get('mes_fim_vig', ''),
            'ano_fim_vig': session.get('ano_fim_vig', ''),
            'premios_12': session.get('premios_liquidos_12', {}),
            'premios_18': session.get('premios_liquidos_18', {}),
        })

    return dados


def _extrair_dados_aviation(caminho_base):
    """Extrai dados de aeronave do arquivo base (Excel ou DOCX)."""
    ext = os.path.splitext(caminho_base)[1].lower()
    dados = {}

    if ext in ('.xls', '.xlsx'):
        abas = pd.read_excel(caminho_base, sheet_name=None, header=None, dtype=str)

        def extrair_abaixo(campo):
            for nome, df in abas.items():
                arr = df.values
                pos = np.argwhere(arr == campo)
                if pos.size:
                    row, col = pos[0]
                    val = arr[row + 1, col]
                    return '' if pd.isna(val) else str(val)
            return ''

        dados['cliente']      = extrair_abaixo('INSURED')
        dados['hull']         = extrair_abaixo('Hull Insured Value')
        dados['registration'] = extrair_abaixo('Registration')
        dados['manufacturer'] = extrair_abaixo('Manufacturer')
        dados['model']        = extrair_abaixo('Model')
        dados['year']         = extrair_abaixo('Year')
        dados['luc']          = extrair_abaixo('LUC Insured Value')
        dados['deductible']   = extrair_abaixo('DEDUCTIBLE')
        dados['cnpj']         = extrair_abaixo('CNPJ/CPF')
        dados['endereco']     = extrair_abaixo('HANGAR NAME')

    elif ext == '.docx':
        def extrair_valor_ao_lado(doc, chave, col_offset=1, processador=None):
            for table in doc.tables:
                for row in table.rows:
                    for idx, cell in enumerate(row.cells):
                        if chave in cell.text:
                            if idx + col_offset < len(row.cells):
                                valor = row.cells[idx + col_offset].text.strip()
                                return processador(valor) if processador else valor
            return ''

        def extrair_inteiro(texto):
            try:
                return int(re.sub(r'\D', '', texto))
            except (ValueError, TypeError):
                return 0

        doc_base = Document(caminho_base)
        dados['cliente']      = extrair_valor_ao_lado(doc_base, 'Razão Social')
        dados['cnpj']         = extrair_valor_ao_lado(doc_base, 'CNPJ | CPF')
        dados['endereco']     = extrair_valor_ao_lado(doc_base, 'Endereço Correspondência')
        dados['prefixo']      = extrair_valor_ao_lado(doc_base, 'Prefixo da Aeronave')
        dados['fabricante']   = extrair_valor_ao_lado(doc_base, 'Fabricante')
        dados['modelo']       = extrair_valor_ao_lado(doc_base, 'Modelo')
        dados['serie']        = extrair_valor_ao_lado(doc_base, 'Núm. Série')
        dados['ano_aeronave'] = extrair_valor_ao_lado(doc_base, 'Ano Fabricação')
        dados['peso']         = extrair_valor_ao_lado(doc_base, 'Peso Máximo Decolagem (kg)')
        dados['ambito']       = extrair_valor_ao_lado(doc_base, 'Perímetro de Cobertura')
        tripulantes           = extrair_valor_ao_lado(doc_base, 'Nº de Tripulantes', processador=extrair_inteiro)
        passageiros           = extrair_valor_ao_lado(doc_base, 'Nº Passageiros', processador=extrair_inteiro)
        dados['assentos']     = str(tripulantes + passageiros)
        dados['valor_casco']  = extrair_valor_ao_lado(doc_base, 'Garantia Casco', col_offset=2)
        dados['valor_guerra'] = extrair_valor_ao_lado(doc_base, 'Guerra, Sequestro e Confisco ao Casco', col_offset=2)
        dados['valor_civil']  = extrair_valor_ao_lado(doc_base, 'Resp. Civil a 2º Risco (L.U.C)', col_offset=2)
        dados['valor_avn52e'] = extrair_valor_ao_lado(doc_base, 'Guerra e Sequestro a L.U.C - AVN52E', col_offset=2)

    return dados


def _carregar_template(corretora_escolhida, ramo_escolhido):
    """Mapeia corretora+ramo para o template Word e retorna o Document, ou None."""
    modelos_por_corretora = {
        1: {  # INTER RISK
            1: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - D&O - MODELO 2024.2025.docx",
            2: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - E&O - MODELO 2024.2025.docx",
            3: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - CYBER - MODELO 2024.2025.docx",
            4: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - CASCO - MODELO 2024.2025.docx",
            5: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - BMC - CASCO - MODELO 2024.2025.docx",
            6: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - SDB - CASCO - MODELO 2024.2025.docx",
            7: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - RESSEGUROS - MODELO 2024.2025.docx",
            8: CAMINHO_PASTA_MODELOS / "INTER" / "INTER - RE - MODELO.docx",
        },
        2: {  # CAMED
            1: CAMINHO_PASTA_MODELOS / "CAMED" / "CAMED - D&O - MODELO 2024.2025.docx",
            2: CAMINHO_PASTA_MODELOS / "CAMED" / "CAMED - E&O - MODELO 2024.2025.docx",
            3: CAMINHO_PASTA_MODELOS / "CAMED" / "CAMED - CYBER - MODELO 2024.2025.docx",
            4: CAMINHO_PASTA_MODELOS / "CAMED" / "CAMED - CASCO - MODELO 2024.2025.docx",
            5: CAMINHO_PASTA_MODELOS / "CAMED" / "CAMED - BMC - CASCO - MODELO 2024.2025.docx",
            6: CAMINHO_PASTA_MODELOS / "CAMED" / "CAMED - SDB - CASCO - MODELO 2024.2025.docx",
            7: CAMINHO_PASTA_MODELOS / "CAMED" / "CAMED - RESSEGUROS - MODELO 2024.2025.docx",
        },
    }
    try:
        doc_path = modelos_por_corretora[corretora_escolhida][ramo_escolhido]
    except KeyError:
        return None
    return Document(doc_path)


def _calcular_premios(seguradoras, premios_liquidos, categoria, limites, valor_risco,
                      premios_12=None, premios_18=None):
    """Calcula IOF, prêmio total e taxa líquida por seguradora."""
    iof = {}
    premio_total = {}
    taxa_liquida = {}
    for seguradora in seguradoras:
        iof[seguradora] = []
        premio_total[seguradora] = []
        taxa_liquida[seguradora] = []
        for idx, premio in enumerate(premios_liquidos[seguradora.strip()]):
            valor_iof    = premio * 0.0738
            total_premio = premio + valor_iof
            taxa = 0
            if categoria == 'financial':
                taxa = premio / (limites[idx] * 1_000_000)
            elif categoria == 'ramos_elementares' and valor_risco:
                vr = str_para_float(valor_risco)
                taxa = premio / vr if vr else 0
            iof[seguradora].append(valor_iof)
            premio_total[seguradora].append(total_premio)
            if categoria in ('financial', 'ramos_elementares'):
                taxa_liquida[seguradora].append(taxa)

    resultado = {
        'iof': iof, 'premio_total': premio_total, 'taxa_liquida': taxa_liquida,
        'iof_12': {}, 'premio_total_12': {}, 'taxa_liquida_12': {},
        'iof_18': {}, 'premio_total_18': {}, 'taxa_liquida_18': {},
        'premios_12': premios_12 or {}, 'premios_18': premios_18 or {},
    }

    if categoria == 'ramos_elementares':
        vr = str_para_float(valor_risco)
        for seguradora in seguradoras:
            seg = seguradora.strip()
            for p_dict, suffix in [(premios_12 or {}, '12'), (premios_18 or {}, '18')]:
                if p_dict.get(seg):
                    p = p_dict[seg][0]
                    v_iof = p * 0.0738
                    resultado[f'iof_{suffix}'][seg]           = [v_iof]
                    resultado[f'premio_total_{suffix}'][seg]   = [p + v_iof]
                    resultado[f'taxa_liquida_{suffix}'][seg]   = [p / vr if vr else 0]

    return resultado


def _substituir_placeholders(texto, ctx):
    """Substitui todos os placeholders no texto usando o contexto fornecido."""
    ramo_escolhido    = ctx['ramo_escolhido']
    categoria         = ctx['categoria']
    moeda             = ctx['moeda']
    seguradoras       = ctx['seguradoras']
    limites           = ctx['limites']
    premios_liquidos  = ctx['premios_liquidos']
    defesa            = ctx['defesa']

    if ramo_escolhido == 8:
        texto = texto.replace("{Cliente}", ctx['cliente']).replace("{Cnpj}", ctx['cnpj'])
        texto = texto.replace("{endereço_sede}", ctx['endereco_sede'])
        texto = texto.replace("{mfba}", ctx['moeda_faturamento']).replace("{faturamento_bruto_anual}", ctx['faturamento_bruto'])
        texto = texto.replace("{nome_representante_segurado}", ctx['nome_representante_segurado']).replace("{telefone_representante_segurado}", ctx['telefone_representante_segurado'])
        texto = texto.replace("{email_representante_segurado}", ctx['email_representante_segurado'])
        texto = texto.replace("{atividade_principal}", ctx['atividade_principal'])
        texto = texto.replace("{proposta_interface}", ctx['proposta_interface'])
        texto = texto.replace("{cossegurados}", ctx['cossegurados'])
        texto = texto.replace("{territorio}", ctx['territorio'])
        texto = texto.replace("{modalidade}", ctx['modalidade'])
        texto = texto.replace("{ramo}", ctx['ramo_nome'])
        vr_formatado = formatar_valor(str_para_float(ctx['valor_risco']), moeda=moeda) if ctx['valor_risco'] else ''
        texto = texto.replace("{valor_risco}", vr_formatado)
        texto = texto.replace("{dia_ini_vig}", ctx['dia_ini_vig'])
        texto = texto.replace("{mes_ini_vig}", ctx['mes_ini_vig'])
        texto = texto.replace("{ano_ini_vig}", ctx['ano_ini_vig'])
        texto = texto.replace("{dia_fim_vig}", ctx['dia_fim_vig'])
        texto = texto.replace("{mes_fim_vig}", ctx['mes_fim_vig'])
        texto = texto.replace("{ano_fim_vig}", ctx['ano_fim_vig'])

    texto = texto.replace("{dia}", ctx['dia']).replace("{mês}", ctx['mes']).replace("{ano}", ctx['ano'])
    texto = texto.replace("{Cliente}", ctx['cliente']).replace("{Cnpj}", ctx['cnpj'])
    texto = texto.replace("{endereço}", ctx['endereco'])
    texto = texto.replace("{Seguradoras}", ctx['lista_seguradoras']).replace("{z}", ctx['parcelamento'])
    texto = texto.replace("{defesa}", defesa)
    texto = texto.replace("{indenizacao}", str(100 - int(defesa)))
    texto = texto.replace("{utilizacao}", ctx['utilizacao'])

    if ramo_escolhido in [4, 5, 6]:
        fmt = ctx['formatar_valor_local']
        valor_casco_fmt  = fmt(ctx['valor_casco'], moeda)
        valor_guerra_fmt = fmt(ctx['valor_guerra'], moeda)
        valor_civil_fmt  = fmt(ctx['valor_civil'], moeda)
        valor_avns2_fmt  = fmt(ctx['valor_avn52e'], moeda)
        texto = texto.replace("{Prefixo}", ctx['prefixo'])
        texto = texto.replace("{Fabricante}", ctx['fabricante'])
        texto = texto.replace("{Modelo}", ctx['modelo'])
        texto = texto.replace("{Ano_aeronave}", ctx['ano_aeronave'])
        texto = texto.replace("{Número_de_Série}", ctx['serie'])
        texto = texto.replace("{Peso_Máximo_de_Decolagem}", ctx['peso'])
        texto = texto.replace("{Assentos}", ctx['assentos'])
        try:
            texto = texto.replace("{Âmbito}", ctx['ambito'])
            texto = texto.replace("{valor_casco}", valor_casco_fmt)
            texto = texto.replace("{valor_guerra}", valor_guerra_fmt)
        except Exception as e:
            current_app.logger.error('Erro ao substituir valores Aviation: %s', e, exc_info=True)
        texto = texto.replace("{respon_civil}", valor_civil_fmt)
        texto = texto.replace("{avn52}", valor_avns2_fmt)
    elif ramo_escolhido == 7:
        fmt = ctx['formatar_valor_local']
        texto = texto.replace("{hull_fmt}", fmt(int(ctx['hull']), moeda))
        texto = texto.replace("{registration}", ctx['registration'])
        texto = texto.replace("{manufacturer}", ctx['manufacturer'])
        texto = texto.replace("{model}", ctx['model'])
        texto = texto.replace("{year}", ctx['year'])
        texto = texto.replace("{luc_fmt}", fmt(int(ctx['luc']), moeda))
        texto = texto.replace("{deductible_fmt}", fmt(int(ctx['deductible']), moeda))

    for i, seguradora in enumerate(seguradoras):
        texto = texto.replace(f"{{seg{i + 1}}}", seguradora.strip())
    for i, limite in enumerate(limites):
        texto = texto.replace(f"{{Limite_{i + 1}}}", str(limite))
        texto = texto.replace(f"{{Limite_{i + 1}_escrito}}", num2words(limite, lang='pt_BR'))

    if ramo_escolhido == 8:
        for duration, premios_d, iof_d, pt_d, tl_d in [
            ('12', ctx['premios_12'], ctx['iof_12'], ctx['premio_total_12'], ctx['taxa_liquida_12']),
            ('18', ctx['premios_18'], ctx['iof_18'], ctx['premio_total_18'], ctx['taxa_liquida_18']),
        ]:
            for idx_seg, seguradora in enumerate(seguradoras):
                seg = seguradora.strip()
                num = idx_seg + 1
                if seg in premios_d:
                    pl_val  = formatar_valor(premios_d[seg][0], moeda=moeda)
                    iof_val = formatar_valor(iof_d[seg][0], moeda=moeda)
                    pt_val  = formatar_valor(pt_d[seg][0], moeda=moeda)
                    tl_val  = f"{tl_d[seg][0] * 100:.5f}%".replace('.', ',')
                else:
                    pl_val = iof_val = pt_val = tl_val = ''
                texto = texto.replace(f"{{PLS{num}{duration}}}", pl_val)
                texto = texto.replace(f"{{TLS{num}{duration}}}", tl_val)
                texto = texto.replace(f"{{PTS{num}{duration}}}", pt_val)
                texto = texto.replace(f"{{IOFS{num}{duration}}}", iof_val)
                # --- Alteração Taxa Líquida (ATLS) ---
                if num == 1:
                    pass # Vigente, tem "-" fixo no Word
                else:
                    seg_vigente = seguradoras[0].strip()
                    tl_vigente = tl_d.get(seg_vigente, [0])[0] if tl_d.get(seg_vigente) else 0
                    diff = tl_d[seg][0] - tl_vigente
                    diff_pct = diff * 100
                    sinal = "+" if diff_pct >= 0 else ""
                    atls_val = f"{sinal}{diff_pct:.5f}%".replace('.', ',')
                    texto = texto.replace(f"{{ATLS{num}{duration}}}", atls_val)
            for num in range(len(seguradoras) + 1, 4):
                for pfx in ('PLS', 'TLS', 'PTS', 'IOFS', 'ATLS'):
                    texto = texto.replace(f"{{{pfx}{num}{duration}}}", '')
    else:
        iof          = ctx['iof']
        premio_total = ctx['premio_total']
        taxa_liquida = ctx['taxa_liquida']
        for idx_seg, seguradora in enumerate(seguradoras):
            for idx_limite, premio_liquido in enumerate(premios_liquidos[seguradora.strip()]):
                texto = texto.replace(f"{{PLO{idx_limite + 1}S{idx_seg + 1}}}",
                                      formatar_valor(premio_liquido, moeda=moeda))
                texto = texto.replace(f"{{IOFO{idx_limite + 1}S{idx_seg + 1}}}",
                                      formatar_valor(iof[seguradora][idx_limite], moeda=moeda))
                texto = texto.replace(f"{{PTO{idx_limite + 1}S{idx_seg + 1}}}",
                                      formatar_valor(premio_total[seguradora][idx_limite], moeda=moeda))
                if categoria == 'financial':
                    texto = texto.replace(f"{{TLO{idx_limite + 1}S{idx_seg + 1}}}",
                                          f"{taxa_liquida[seguradora][idx_limite] * 100:.2f}%")
    return texto


def _processar_documento(documento, ctx):
    """Aplica substituição de placeholders em todo o documento Word."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    def processar_paragrafo(para):
        texto_completo = ''.join([run.text for run in para.runs])
        novo_texto = _substituir_placeholders(texto_completo, ctx)
        if novo_texto != texto_completo:
            for run in para.runs:
                run.text = ""
            if '\n' in novo_texto:
                parts = novo_texto.split('\n')
                run_el = para.runs[0]
                run_el.text = parts[0]
                for part in parts[1:]:
                    br = OxmlElement('w:br')
                    run_el._element.append(br)
                    t = OxmlElement('w:t')
                    t.text = part
                    t.set(qn('xml:space'), 'preserve')
                    run_el._element.append(t)
            else:
                para.runs[0].text = novo_texto

    for para in documento.paragraphs:
        processar_paragrafo(para)
    for table in documento.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    processar_paragrafo(para)

    for shape in documento.element.body.xpath('.//w:drawing//wp:docPr/../..'):
        texts = shape.xpath('.//w:t')
        if texts:
            for text_element in texts:
                original_text = text_element.text
                novo_texto = _substituir_placeholders(original_text, ctx)
                if novo_texto != original_text:
                    text_element.text = novo_texto


def _gerar_resposta(documento, cliente, corretora_escolhida, ramo_nome):
    """Salva documento em memória e retorna como download."""
    corretora_nome = "INTER RISK" if corretora_escolhida == 1 else "CAMED"
    doc_filename = secure_filename(f"{cliente} - {corretora_nome} - {ramo_nome} - Proposta.docx")
    buffer = BytesIO()
    documento.save(buffer)
    buffer.seek(0)
    return send_file(
        buffer,
        as_attachment=True,
        download_name=doc_filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


RAMOS_NOMES = {
    1: "D&O", 2: "E&O", 3: "CYBER",
    4: "CASCO", 5: "CASCO - BMC", 6: "CASCO - SDB",
    7: "Resseguros", 8: "Riscos Patrimoniais",
}


@bp.route('/gerar_documento', methods=['GET'])
def gerar_documento():
    # 1. Carregar dados da session
    dados = _carregar_dados_sessao()
    categoria = dados['categoria']

    # 2. Aviation: extrair dados do arquivo base
    if categoria == 'aviation':
        caminho_base = session.get('arquivo_base')
        if not caminho_base:
            return jsonify({"status": "Erro", "mensagem": "Arquivo base não encontrado. Volte ao formulário e envie o arquivo."}), 400
        dados.update(_extrair_dados_aviation(caminho_base))

    # 3. Carregar template Word
    documento = _carregar_template(dados['corretora_escolhida'], dados['ramo_escolhido'])
    if documento is None:
        return jsonify({"status": "Erro", "mensagem": "Modelo de proposta não encontrado para essa corretora e ramo."})

    # 4. Converter valores numéricos aviation (str → float)
    if dados.get('valor_casco') and dados['valor_casco'] != '':
        for campo in ('valor_casco', 'valor_guerra', 'valor_civil', 'valor_avn52e'):
            dados[campo] = str_para_float(dados.get(campo, ''))

    # 5. Calcular prêmios, IOF e taxa líquida
    calc = _calcular_premios(
        dados['seguradoras'], dados['premios_liquidos'],
        categoria, dados['limites'], dados.get('valor_risco', ''),
        premios_12=dados.get('premios_12'), premios_18=dados.get('premios_18'),
    )
    dados.update(calc)

    # 6. Preparar contexto de formatação
    try:
        locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8')
    except locale.Error:
        locale.setlocale(locale.LC_ALL, '')

    data_atual = datetime.now()
    dados['dia']  = str(data_atual.day)
    dados['mes']  = data_atual.strftime("%B")
    dados['ano']  = str(data_atual.year)

    segs = dados['seguradoras']
    dados['lista_seguradoras'] = ', '.join(segs[:-1]) + ' e ' + segs[-1] if len(segs) > 1 else segs[0]
    dados['ramo_nome'] = RAMOS_NOMES.get(dados['ramo_escolhido'], "Proposta")

    def formatar_valor_local(valor, moeda='USD'):
        if moeda.upper() == 'BRL':
            try:
                locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8')
            except locale.Error:
                locale.setlocale(locale.LC_ALL, '')
            return locale.currency(valor, grouping=True)
        return f"${valor:,.2f}"

    dados['formatar_valor_local'] = formatar_valor_local

    # 7. Processar documento e retornar
    _processar_documento(documento, dados)
    return _gerar_resposta(documento, dados['cliente'], dados['corretora_escolhida'], dados['ramo_nome'])


# ===================== Fluxo Aviation =====================

def processar_aviation_upload(upload_path, filename):
    doc_proposta = Document(upload_path)
    insurers = extrair_insurers_aviation(doc_proposta)
    if not insurers:
        flash('Não foi possível encontrar seguradoras na proposta (Aviation). Verifique o arquivo enviado.', 'danger')
        return redirect(url_for('gerador_proposta.pedido_de_emissao'))
    return render_template('formulario_aviation_pedido_de_emissao.html', insurers=insurers, filename=filename)


def processar_aviation_geracao(upload_path, insurer, parcelamento, moeda, comissao):
    doc_proposta = Document(upload_path)

    cliente = cnpj = ambito = utilizacao = prefixo = fabricante = modelo = ano_aeronave = assentos = n_serie = peso = ca_cm = valor_casco = None

    for table in doc_proposta.tables:
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                text = cell.text.strip()
                if 'Tomador / Segurado:' in text and col_idx + 1 < len(row.cells):
                    lines = row.cells[col_idx+1].text.strip().splitlines()
                    if lines:
                        cliente = lines[0].strip()
                        if len(lines) > 1:
                            parts = lines[1].split(':', 1)
                            cnpj = parts[1].strip() if len(parts) > 1 else lines[1].strip()
                        if len(lines) > 2:
                            parts = lines[2].split(':', 1)
                            endereco = parts[1].strip() if len(parts) > 1 else lines[2].strip()
                if 'Âmbito de Cobertura' in text and ambito is None and col_idx + 1 < len(row.cells):
                    ambito = row.cells[col_idx+1].text.strip()
                if 'Utilização:' in text and utilizacao is None and col_idx + 1 < len(row.cells):
                    utilizacao = row.cells[col_idx+1].text.strip()
                if 'Prefixo' in text and prefixo is None and col_idx + 1 < len(row.cells):
                    prefixo = row.cells[col_idx+1].text.strip()
                if 'Fabricante' in text and fabricante is None and col_idx + 1 < len(row.cells):
                    fabricante = row.cells[col_idx+1].text.strip()
                if 'Modelo' in text and modelo is None and col_idx + 1 < len(row.cells):
                    modelo = row.cells[col_idx+1].text.strip()
                if 'Ano' in text and ano_aeronave is None and col_idx + 1 < len(row.cells):
                    ano_aeronave = row.cells[col_idx+1].text.strip()
                if 'Tripulantes + Passageiros' in text and assentos is None and col_idx + 1 < len(row.cells):
                    assentos = row.cells[col_idx+1].text.strip()
                if 'Número de Série' in text and n_serie is None and col_idx + 1 < len(row.cells):
                    n_serie = row.cells[col_idx+1].text.strip()
                if 'Peso Máximo de Decolagem' in text and peso is None and col_idx + 1 < len(row.cells):
                    peso = row.cells[col_idx+1].text.strip()
                if 'CA/CM' in text and ca_cm is None and col_idx + 1 < len(row.cells):
                    ca_cm = row.cells[col_idx+1].text.strip()
                if 'Casco' in text and valor_casco is None and col_idx + 1 < len(row.cells):
                    valor_casco = row.cells[col_idx+1].text.strip()
            if all([cliente, ambito, utilizacao, prefixo, fabricante, modelo, ano_aeronave, assentos, n_serie, peso, ca_cm, valor_casco]):
                break
        if all([cliente, ambito, utilizacao, prefixo, fabricante, modelo, ano_aeronave, assentos, n_serie, peso, ca_cm, valor_casco]):
            break

    valor_guerra = valor_civil = valor_avn52 = valor_salvamento = valor_medicas = valor_morais = None
    for table in doc_proposta.tables:
        header = [c.text.strip() for c in table.rows[0].cells] if table.rows else []
        if insurer in header:
            idx = header.index(insurer)
            for row_idx, row in enumerate(table.rows):
                if row.cells and idx < len(row.cells) and row.cells[idx].text.strip() == insurer:
                    if row_idx + 2 < len(table.rows):
                        valor_guerra = table.rows[row_idx+2].cells[idx].text.strip()
                    if row_idx + 3 < len(table.rows):
                        valor_civil = table.rows[row_idx+3].cells[idx].text.strip()
                    if row_idx + 4 < len(table.rows):
                        valor_avn52 = table.rows[row_idx+4].cells[idx].text.strip()
                    if row_idx + 5 < len(table.rows):
                        valor_salvamento = table.rows[row_idx+5].cells[idx].text.strip()
                    if row_idx + 6 < len(table.rows):
                        valor_medicas = table.rows[row_idx+6].cells[idx].text.strip()
                    if row_idx + 7 < len(table.rows):
                        valor_morais = table.rows[row_idx+7].cells[idx].text.strip()
                    break
            break

    premio_total = premio_liquido = premio_iof = None
    tbl_premios = localizar_tabela_premios(doc_proposta)
    if tbl_premios:
        premio_total, premio_liquido, premio_iof = extrair_premios_por_coluna(tbl_premios, insurer)

    if not premio_total:
        flash('Não foi possível localizar os prêmios para a seguradora selecionada.', 'danger')
        return redirect(url_for('gerador_proposta.pedido_de_emissao'))

    valor_parcela = str_para_float(premio_total) / max(1, int(parcelamento))

    if not all([cliente, valor_casco, valor_guerra]):
        flash('Não foi possível encontrar todos os dados necessários no documento (Aviation).', 'danger')
        return redirect(url_for('gerador_proposta.pedido_de_emissao'))

    doc_modelo = Document(MODELO_AVIATION_PATH)
    dia, mes, ano = data_atual_pt()

    substituir_placeholder(doc_modelo, '{Cliente}', cliente)
    substituir_placeholder(doc_modelo, '{Cnpj}', cnpj)
    substituir_placeholder(doc_modelo, '{Âmbito}', ambito)
    substituir_placeholder(doc_modelo, '{utilização}', utilizacao)
    substituir_placeholder(doc_modelo, '{Prefixo}', prefixo)
    substituir_placeholder(doc_modelo, '{Fabricante}', fabricante)
    substituir_placeholder(doc_modelo, '{Modelo}', modelo)
    substituir_placeholder(doc_modelo, '{Ano_aeronave}', ano_aeronave)
    substituir_placeholder(doc_modelo, '{Assentos}', assentos)
    substituir_placeholder(doc_modelo, '{Numero_de_Serie}', n_serie)
    substituir_placeholder(doc_modelo, '{Peso_Máximo_de_Decolagem}', peso)
    substituir_placeholder(doc_modelo, '{ca_cm}', ca_cm)
    substituir_placeholder(doc_modelo, '{valor_casco}', valor_casco)
    substituir_placeholder(doc_modelo, '{valor_guerra}', valor_guerra)
    substituir_placeholder(doc_modelo, '{valor_civil}', valor_civil)
    substituir_placeholder(doc_modelo, '{valor_avn52}', valor_avn52)
    substituir_placeholder(doc_modelo, '{valor_salvamento}', valor_salvamento)
    substituir_placeholder(doc_modelo, '{valor_medicas}', valor_medicas)
    substituir_placeholder(doc_modelo, '{valor_morais}', valor_morais)
    substituir_placeholder(doc_modelo, '{premio_total}', premio_total)
    substituir_placeholder(doc_modelo, '{premio_liquido}', premio_liquido)
    substituir_placeholder(doc_modelo, '{premio_iof}', premio_iof)
    substituir_placeholder(doc_modelo, '{seguradora}', insurer)
    substituir_placeholder(doc_modelo, '{parcelamento}', str(parcelamento))
    substituir_placeholder(doc_modelo, '{valor_parcela}', formatar_valor(valor_parcela, moeda))
    substituir_placeholder(doc_modelo, '{endereço}', endereco)
    substituir_placeholder(doc_modelo, '{comissao}', comissao)
    substituir_placeholder(doc_modelo, '{dia}', dia)
    substituir_placeholder(doc_modelo, '{mês}', mes)
    substituir_placeholder(doc_modelo, '{ano}', ano)

    nome_saida  = f"Pedido_Aviation_{(cliente or 'Cliente').replace(' ', '_')}.docx"
    output_path = os.path.join(current_app.config['PASTA_DE_UPLOADS'], secure_filename(nome_saida))
    doc_modelo.save(output_path)

    return send_file(
        output_path,
        as_attachment=True,
        download_name=os.path.basename(output_path),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


# ===================== Fluxo Financial Lines =====================

def formatar_para_milhoes(valor):
    return valor * 1000000


def processar_fl_upload(upload_path, filename):
    doc_proposta = Document(upload_path)
    insurers = extrair_insurers_por_coberturas(doc_proposta)
    if not insurers:
        flash('Não foi possível encontrar seguradoras na proposta (Financial Lines). Verifique o arquivo enviado.', 'danger')
        return redirect(url_for('gerador_proposta.pedido_de_emissao'))
    return render_template("formulario_financial_lines_pedido_de_emissao.html", insurers=insurers, filename=filename)


def processar_fl_geracao(upload_path, insurer, parcelamento, moeda, comissao, limite, opcao, premio_liquido):
    doc_proposta = Document(upload_path)

    cliente = cnpj = None

    for table in doc_proposta.tables:
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                text = cell.text.strip()
                if 'Tomador:' in text and col_idx + 1 < len(row.cells):
                    lines = row.cells[col_idx + 1].text.strip().splitlines()
                    if lines:
                        cliente = lines[0].strip()
                        if len(lines) > 1:
                            parts = lines[1].split(':', 1)
                            cnpj = parts[1].strip() if len(parts) > 1 else lines[1].strip()

    insurer_upper = insurer.upper()

    coberturas_coletadas = []
    valores_coletados    = []

    for table in doc_proposta.tables:
        encontrou_cabecalho = False
        base_col = None
        insurer_col = None
        start_row = None

        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                if cell.text.strip() == "COBERTURAS":
                    encontrou_cabecalho = True
                    base_col = col_idx
                    start_row = row_idx + 1

                    for j, hdr_cell in enumerate(row.cells):
                        if j == base_col:
                            continue
                        hdr_txt = hdr_cell.text.upper().replace('(ATUAL)', '').strip()
                        if insurer_upper in hdr_txt:
                            insurer_col = j
                            break

                    if insurer_col is None and base_col + 1 < len(row.cells):
                        insurer_col = base_col + 1
                    break
            if encontrou_cabecalho:
                break

        if encontrou_cabecalho and start_row is not None and insurer_col is not None:
            for r in range(start_row, len(table.rows)):
                linha = table.rows[r].cells

                nome = ''
                if base_col < len(linha):
                    nome_lines = linha[base_col].text.strip().splitlines()
                    nome = nome_lines[0].strip() if nome_lines and nome_lines[0].strip() else ''

                valor = ''
                if insurer_col < len(linha):
                    val_lines = linha[insurer_col].text.strip().splitlines()
                    valor = val_lines[0].strip() if val_lines and val_lines[0].strip() else ''

                if nome or valor:
                    coberturas_coletadas.append(nome)
                    valores_coletados.append(valor)

    exclusoes_coletadas = []
    valores_exclusoes   = []

    for table in doc_proposta.tables:
        encontrou_cabecalho = False
        base_col = None
        insurer_col = None
        start_row = None

        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                if cell.text.strip() == "EXCLUSÕES":
                    encontrou_cabecalho = True
                    base_col = col_idx
                    start_row = row_idx + 1

                    for j, hdr_cell in enumerate(row.cells):
                        if j == base_col:
                            continue
                        hdr_txt = hdr_cell.text.upper().replace('(ATUAL)', '').strip()
                        if insurer_upper in hdr_txt:
                            insurer_col = j
                            break

                    if insurer_col is None and base_col + 1 < len(row.cells):
                        insurer_col = base_col + 1
                    break
            if encontrou_cabecalho:
                break

        if encontrou_cabecalho and start_row is not None and insurer_col is not None:
            for r in range(start_row, len(table.rows)):
                linha = table.rows[r].cells

                nome = ''
                if base_col < len(linha):
                    nome_lines = linha[base_col].text.strip().splitlines()
                    nome = nome_lines[0].strip() if nome_lines and nome_lines[0].strip() else ''

                valor = ''
                if insurer_col < len(linha):
                    val_lines = linha[insurer_col].text.strip().splitlines()
                    valor = val_lines[0].strip() if val_lines and val_lines[0].strip() else ''

                if nome or valor:
                    exclusoes_coletadas.append(nome)
                    valores_exclusoes.append(valor)

    insurer_upper    = insurer.upper()
    prazo_suplementar = ""

    for table in doc_proposta.tables:
        encontrou_cabecalho = False
        seguradora_col  = None
        suplementar_col = None
        start_row       = None

        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                if cell.text.strip() == "Prazo Suplementar":
                    encontrou_cabecalho = True
                    suplementar_col = col_idx
                    start_row = row_idx + 1

                    for j, hdr_cell in enumerate(row.cells):
                        if "Seguradora" in hdr_cell.text:
                            seguradora_col = j
                            break
                    break
            if encontrou_cabecalho:
                break

        if encontrou_cabecalho and seguradora_col is not None and suplementar_col is not None:
            for r in range(start_row, len(table.rows)):
                linha = table.rows[r].cells
                if seguradora_col < len(linha):
                    seg_txt = linha[seguradora_col].text.upper().strip()
                    if insurer_upper in seg_txt:
                        if suplementar_col < len(linha):
                            prazo_suplementar = linha[suplementar_col].text.strip()
                        break

    session['corretora'] = request.form.get('corretora')
    modelo    = (request.form.get('celula') or '').strip().lower()
    corretora = (session.get('corretora') or '').strip().upper()

    doc_modelo = None

    if corretora == "INTER RISK":
        if modelo == "do":
            doc_modelo = Document(MODELO_FL_PATH_DO)
        elif modelo == "eo":
            doc_modelo = Document(MODELO_FL_PATH_EO)
        elif modelo == "cyber":
            doc_modelo = Document(MODELO_FL_PATH_CYBER)
        else:
            raise ValueError(f"Modelo FL inválido para INTER RISK: {modelo!r}")

    elif corretora == "CAMED":
        if modelo == "do":
            doc_modelo = Document(MODELO_FL_PATH_DO_CAMED)
        elif modelo == "eo":
            doc_modelo = Document(MODELO_FL_PATH_EO_CAMED)
        elif modelo == "cyber":
            doc_modelo = Document(MODELO_FL_PATH_CYBER_CAMED)
        else:
            raise ValueError(f"Modelo FL inválido para CAMED: {modelo!r}")

    else:
        raise ValueError(f"Corretora inválida na sessão: {corretora!r}")

    dia, mes, ano = data_atual_pt()

    substituir_placeholder(doc_modelo, '{Cliente}', cliente or '')
    substituir_placeholder(doc_modelo, '{Cnpj}', cnpj or '')
    substituir_placeholder(doc_modelo, '{seguradora}', insurer)
    substituir_placeholder(doc_modelo, '{parcelas}', str(parcelamento))
    substituir_placeholder(doc_modelo, '{comissao}', comissao)
    limite = formatar_para_milhoes(int(limite))
    limite = formatar_valor(limite, moeda)
    substituir_placeholder(doc_modelo, '{limite}', limite)
    substituir_placeholder(doc_modelo, '{opcao}', opcao)
    premio_liquido = float(premio_liquido)
    valor_iof      = premio_liquido * 0.0738
    premio_total   = premio_liquido + valor_iof
    substituir_placeholder(doc_modelo, '{liquido}', formatar_valor(premio_liquido, moeda))
    substituir_placeholder(doc_modelo, '{iof}', formatar_valor(valor_iof, moeda))
    substituir_placeholder(doc_modelo, '{total}', formatar_valor(premio_total, moeda))

    for i, (nome, valor) in enumerate(zip(coberturas_coletadas, valores_coletados), start=1):
        substituir_placeholder(doc_modelo, f'{{cobertura_{i}}}', nome)
        substituir_placeholder(doc_modelo, f'{{cobertura_valor_{i}}}', valor)

    for i, (nome, valor) in enumerate(zip(exclusoes_coletadas, valores_exclusoes), start=1):
        substituir_placeholder(doc_modelo, f'{{exclusoes_{i}}}', nome)
        substituir_placeholder(doc_modelo, f'{{exclusoes_valor_{i}}}', valor)

    substituir_placeholder(doc_modelo, "{suplementar}", prazo_suplementar)
    substituir_placeholder(doc_modelo, '{dia}', dia)
    substituir_placeholder(doc_modelo, '{mês}', mes)
    substituir_placeholder(doc_modelo, '{ano}', ano)

    nome_saida  = f"Pedido_FL_{(cliente or 'Cliente').replace(' ', '_')}.docx"
    output_path = os.path.join(current_app.config['PASTA_DE_UPLOADS'], secure_filename(nome_saida))
    doc_modelo.save(output_path)

    return send_file(
        output_path,
        as_attachment=True,
        download_name=os.path.basename(output_path),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


@bp.route('/pedido_de_emissao', methods=['GET', 'POST'])
def pedido_de_emissao():
    if request.method == 'GET':
        return render_template('enviando_proposta_pedido_de_emissao.html')

    # Etapa 1: upload
    if 'insurer' not in request.form:
        ramo          = request.form.get('ramo')
        proposta_file = request.files.get('proposta_file')

        if not ramo:
            return render_template('enviando_proposta_pedido_de_emissao.html' + '<p style="color:red">Selecione o ramo.</p>')

        if not proposta_file or not proposta_file.filename.lower().endswith('.docx'):
            return render_template('enviando_proposta_pedido_de_emissao.html' + '<p style="color:red">Arquivo inválido. Envie um .docx.</p>')

        os.makedirs(current_app.config['PASTA_DE_UPLOADS'], exist_ok=True)
        filename    = secure_filename(proposta_file.filename)
        upload_path = os.path.join(current_app.config['PASTA_DE_UPLOADS'], filename)
        proposta_file.save(upload_path)

        if ramo == 'aviation':
            return processar_aviation_upload(upload_path, filename)
        elif ramo == 'financial_lines':
            return processar_fl_upload(upload_path, filename)
        else:
            return "<p>Ramo inválido.</p>"

    # Etapa 2: seleção -> geração
    filename       = request.form.get('filename')
    insurer        = request.form.get('insurer')
    parcelamento   = request.form.get('parcelamento')
    moeda          = request.form.get('moeda')
    ramo           = request.form.get('ramo')
    comissao       = request.form.get('comissao')
    limite         = request.form.get('limite')
    opcao          = request.form.get('opcao')
    premio_liquido = str_para_float(request.form.get('premio_liquido', ''))

    upload_path = os.path.join(current_app.config['PASTA_DE_UPLOADS'], filename)

    if ramo == 'aviation':
        return processar_aviation_geracao(upload_path, insurer, parcelamento, moeda, comissao)
    elif ramo == 'financial_lines':
        return processar_fl_geracao(upload_path, insurer, parcelamento, moeda, comissao, limite, opcao, premio_liquido)
    else:
        flash('Ramo inválido selecionado.', 'danger')
        return redirect(url_for('gerador_proposta.pedido_de_emissao'))

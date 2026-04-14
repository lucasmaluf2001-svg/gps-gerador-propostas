from docx import Document
from pathlib import Path
import os, re, locale
from datetime import datetime


# ===================== Utilitários =====================
def str_para_float(valor_str: str) -> float:
    if not valor_str:
        return 0.0
    s = re.sub(r'[^\d,\.]', '', valor_str or '')
    s = s.replace('.', '')  # remove separador de milhar
    s = s.replace(',', '.') # vírgula -> ponto
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0

def formatar_valor(valor: float, moeda: str = 'USD') -> str:
    if moeda.upper() == 'BRL':
        try:
            locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8')
        except locale.Error:
            locale.setlocale(locale.LC_ALL, '')
        return locale.currency(valor, grouping=True)
    else:
        return f"${valor:,.2f}"

def substituir_placeholder(document: Document, placeholder: str, valor: str | None):
    if not valor:
        return
    def processa(container):
        for p in container.paragraphs:
            full = ''.join(r.text for r in p.runs)
            if placeholder in full:
                new = full.replace(placeholder, valor)
                for i in range(len(p.runs)-1, -1, -1):
                    p.runs[i].text = ''
                if p.runs:
                    p.runs[0].text = new
                else:
                    p.add_run(new)
        for tbl in container.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    processa(cell)
    processa(document)
    # substituição direta em nós de texto (casos fragmentados)
    for t in document._element.xpath('//*[local-name()="t"]'):
        if t.text and placeholder in t.text:
            t.text = t.text.replace(placeholder, valor)

def data_atual_pt():
    try:
        locale.setlocale(locale.LC_TIME, 'pt_BR.UTF-8')
    except locale.Error:
        locale.setlocale(locale.LC_TIME, '')
    now = datetime.now()
    return str(now.day), now.strftime("%B"), str(now.year)

# ===================== Outlook E-mail =====================

def obter_outlook():
    """Conecta ao Outlook via COM com fallback."""
    import win32com.client as win32
    try:
        return win32.gencache.EnsureDispatch("Outlook.Application")
    except Exception:
        return win32.DispatchEx("Outlook.Application")


def criar_email_outlook(destinatarios, assunto, corpo_html, cc='', anexos=None):
    """Cria e exibe um e-mail no Outlook preservando a assinatura do usuário.

    Args:
        destinatarios: lista de e-mails ou string separada por ";"
        assunto: string do subject
        corpo_html: corpo HTML do e-mail
        cc: string de CC (separada por ";") ou lista
        anexos: lista de caminhos de arquivo para anexar
    Returns:
        None. O e-mail é exibido (Display) no Outlook.
    Raises:
        Exception se o Outlook não estiver disponível.
    """
    outlook = obter_outlook()
    mail = outlook.CreateItem(0)
    mail.BodyFormat = 2
    _ = mail.GetInspector  # força carregamento da assinatura

    if isinstance(destinatarios, list):
        mail.To = "; ".join(destinatarios)
    else:
        mail.To = destinatarios

    if cc:
        if isinstance(cc, list):
            mail.CC = "; ".join(cc)
        else:
            mail.CC = cc

    mail.Subject = assunto
    mail.HTMLBody = (corpo_html or "") + (mail.HTMLBody or "")

    for caminho in (anexos or []):
        caminho_str = str(Path(caminho).resolve())
        if os.path.isfile(caminho_str):
            mail.Attachments.Add(caminho_str)

    mail.Display()


# ===================== Extrações comuns =====================

def extrair_insurers_aviation(doc: Document):
    """Procura a tabela de 'Coberturas' e usa o cabeçalho como lista de seguradoras."""
    insurers = []
    for table in doc.tables:
        for row in table.rows:
            texts = [cell.text.strip() for cell in row.cells]
            if any('Coberturas' in t for t in texts):
                headers = [c.text.strip() for c in table.rows[0].cells]
                insurers = [h for h in headers if h and 'Coberturas' not in h]
                break
        if insurers:
            break
    return insurers

def extrair_insurers_por_coberturas(doc: Document) -> list[str]:
    """
    Encontra a primeira tabela cujo cabeçalho (primeira linha) tem uma célula
    contendo 'COBERTURAS' (case-insensitive) e retorna os demais cabeçalhos
    como lista de seguradoras (texto original da célula).
    """
    for table in doc.tables:
        if not table.rows:
            continue
        header_cells = table.rows[0].cells
        header_texts = [c.text.strip() for c in header_cells]
        header_upper = [t.upper() for t in header_texts]

        # há alguma célula no cabeçalho com 'COBERTURA(S)'
        if any('COBERTURA' in t for t in header_upper):
            insurers = []
            for txt in header_texts:
                # ignora a(s) célula(s) com 'COBERTURAS' e vazias
                if not txt or re.search(r'cobertura', txt, flags=re.IGNORECASE):
                    continue
                insurers.append(txt.strip())
            # remove duplicatas preservando a ordem
            seen = set()
            insurers = [x for x in insurers if not (x in seen or seen.add(x))]
            if insurers:
                return insurers
    return []

def extrair_premios_por_coluna(tbl, insurer):
    """Dado uma tabela de Prêmios e a coluna da seguradora, retorna total/líquido/iof."""
    premio_total = premio_liquido = premio_iof = None
    headers = [c.text.strip() for c in tbl.rows[0].cells]
    if insurer in headers:
        col_index = headers.index(insurer)
        for row in tbl.rows:
            cells = [c.text.strip() for c in row.cells]
            if not cells:
                continue
            label = cells[0]
            if label == 'Prêmio Total' and col_index < len(row.cells):
                premio_total = row.cells[col_index].text.strip()
            elif label in ('Líquido','Prêmio Líquido') and col_index < len(row.cells):
                premio_liquido = row.cells[col_index].text.strip()
            elif 'IOF' in label and col_index < len(row.cells):
                premio_iof = row.cells[col_index].text.strip()
            if premio_total is not None and premio_liquido is not None and premio_iof is not None:
                break
    return premio_total, premio_liquido, premio_iof

def localizar_tabela_premios(doc: Document):
    for tbl in doc.tables:
        headers = [c.text.strip() for c in tbl.rows[0].cells] if tbl.rows else []
        if 'Prêmios' in headers or any(h.lower() == 'prêmios' for h in headers):
            return tbl
    return None


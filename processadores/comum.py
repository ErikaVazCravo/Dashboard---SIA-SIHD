"""Leitura de caminhos SIGTAP e relatórios recebidos em memória."""
from io import StringIO
from pathlib import Path
from decimal import Decimal
import re


def ler_texto(fonte):
    if isinstance(fonte, str):
        dados = Path(fonte).read_bytes()
    elif isinstance(fonte, Path):
        dados = fonte.read_bytes()
    elif isinstance(fonte, bytes):
        dados = fonte
    else:
        dados = fonte.getvalue()
    if isinstance(dados, str):
        return dados
    for encoding in ('utf-8-sig', 'cp1252', 'latin-1'):
        try:
            return dados.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ValueError('Não foi possível ler o texto do arquivo.')


def abrir_texto(fonte):
    return StringIO(ler_texto(fonte))


def numero_sia(valor):
    """Limpa controles só no campo já recortado, mantendo o layout fixo."""
    if valor is None:
        return Decimal('0')
    texto = re.sub(r'[\x00-\x20\x7f\xa0]', '', str(valor))
    if not texto:
        return Decimal('0')
    if not re.fullmatch(r'[+-]?(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?', texto):
        raise ValueError(f'Campo numérico SIA inválido: {valor!r}. Confira o relatório; o valor não foi convertido em zero.')
    return Decimal(texto.replace('.', '').replace(',', '.'))


def quantidade_sia(valor):
    numero = numero_sia(valor)
    if numero != numero.to_integral_value():
        raise ValueError(f'Quantidade SIA não inteira: {valor!r}. Confira o relatório.')
    return int(numero)


def valor_sia(valor):
    return round(float(numero_sia(valor)), 2)

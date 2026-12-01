from io import BytesIO
from pathlib import Path
from uuid import uuid4
import builtins
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest
from processamento import processar, compactar, validar_competencia, validar_sigtap, internacoes, excel, texto_pdf
import pandas as pd


def largura(campos, tamanho=110):
    linha = list(' ' * tamanho)
    for inicio, texto in campos.items():
        linha[inicio:inicio + len(texto)] = texto
    return ''.join(linha)


def pdf(texto):
    """PDF textual mínimo em memória; dispensa bibliotecas de criação de PDF."""
    instrucoes = ['BT /F1 9 Tf 30 800 Td 12 TL']
    for linha in texto.splitlines():
        linha = linha.replace('\\', '\\\\').replace('(', '\\(').replace(')', '\\)')
        instrucoes.append(f'({linha}) Tj T*')
    conteudo = ('\n'.join(instrucoes) + '\nET').encode('cp1252')
    objetos = [b'<< /Type /Catalog /Pages 2 0 R >>',
        b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 900 850] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',
        b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
        f'<< /Length {len(conteudo)} >>\nstream\n'.encode() + conteudo + b'\nendstream']
    dados = b'%PDF-1.4\n'
    offsets = [0]
    for i, obj in enumerate(objetos, 1):
        offsets.append(len(dados))
        dados += f'{i} 0 obj\n'.encode() + obj + b'\nendobj\n'
    inicio = len(dados)
    dados += b'xref\n0 6\n0000000000 65535 f \n'
    dados += b''.join(f'{offset:010} 00000 n \n'.encode() for offset in offsets[1:])
    dados += f'trailer << /Size 6 /Root 1 0 R >>\nstartxref\n{inicio}\n%%EOF'.encode()
    return dados


def dados_teste(pasta):
    principal, secundario = '0901010010', '0301010010'
    linhas = []
    for codigo, nome, valor in [(principal, 'OCI TESTE', '000000010000'), (secundario, 'CONSULTA TESTE', '000000002000')]:
        linhas.append(largura({0: codigo, 10: nome, 294: valor, 330: '202609'}, 336))
    (pasta / 'tb_procedimento.txt').write_text('\n'.join(linhas), encoding='latin-1')
    (pasta / 'rl_procedimento_compativel.txt').write_text(principal+'06'+secundario+'06'+'1'+'0001'+'202609', encoding='latin-1')
    unidade = 'Unidade 2082527 SANTA CASA'
    sint_q = unidade + '\n' + largura({0: 'TOTAL DA UNIDADE', 75: '3', 88: '2'})
    sint_v = unidade + '\n' + largura({0: 'TOTAL DA UNIDADE', 75: '300,00', 88: '200,00'})
    anal_q = unidade + '\n' + largura({0: '202609', 7: principal, 39: '3', 51: '2'})
    anal_v = unidade + '\n' + largura({0: '202609', 7: principal, 39: '300,00', 54: '200,00'})
    apac = '\n'.join(['Estab.Exec. : 2082527 - SANTA CASA', 'APAC: 352667960493-2',
        'Processamento:09/2026', 'Producao:09/2026',
        'SQ PROC. CBO Qt.Prz. Equipe Cnes Terc. Vl.Prz. Qt.Apvd Vl.Apvd SITUACAO',
        largura({1:'01', 4:principal, 26:'1', 56:'100,00', 66:'1', 73:'100,00'}, 103),
        largura({1:'02', 4:secundario, 26:'1', 44:'2082527', 56:'20,00', 66:'1', 73:'20,00'}, 103), ' ' * 30])
    resumo = '\n'.join(['RESUMO DOS VALORES APROVADOS POR CNES', 'Competência: 09/2026',
        '2082527 - SANTA CASA 3 2 0,00',
        'Valor sem complemento 100,00 0,00 0,00 0,00 100,00',
        'Complemento federal 0,00 0,00 0,00 0,00 0,00',
        'Complemento local 0,00 0,00 0,00 0,00 0,00',
        'Total 80,00 20,00 100,00', 'Total do Gestor', '3 2 0,00 80,00 20,00 100,00'])
    def procedencia(qtd, valor):
        return pdf('\n'.join(['DEMONSTRATIVO DE PROCEDÊNCIA', 'Competência: 09/2026',
            'CNES 2082527', 'MUN. ORIGEM', f'350320 ARARAQUARA Cirúrgico {qtd} {valor} {valor}', 'Total do CNES']))
    analitico = '\n'.join(['DEMONSTRATIVO DE PROCEDÊNCIA ANALÍTICO', 'Competência: 09/2026',
        f'350320 ARARAQUARA / SP 3526500000001 {secundario} - CONSULTA TESTE MÉDIA FAEC 2082527 - SANTA CASA 20,00',
        'QTD TOTAL DE AIH 1', 'TOTAL DO MUNICIPIO DE ORIGEM 20,00',
        'TOTAL DO MUNICIPIO EXECUTANTE 1 20,00 0,00 0,00 0,00 20,00'])
    return dict(rsproced=sint_v.encode(), rsprocqt=sint_q.encode(), raproced=anal_v.encode(),
        raprocqt=anal_q.encode(), r0570=apac.encode(), resumo_sihd=pdf(resumo),
        sem_filtro=procedencia(6, '600,00'), eletivo=procedencia(2, '200,00'),
        urgencia=procedencia(3, '300,00'), pmae=pdf(analitico))


class ProcessamentoTest(unittest.TestCase):
    def setUp(self):
        self.pasta = Path(__file__).resolve().parent / ('fixture_' + uuid4().hex)
        self.pasta.mkdir()
        def limpar_fixture():
            for arquivo in self.pasta.iterdir():
                arquivo.unlink()
            self.pasta.rmdir()
        self.addCleanup(limpar_fixture)
        self.arquivos = dados_teste(self.pasta)

    def test_pipeline_sem_gravar_arquivos(self):
        antes = {p.name: p.read_bytes() for p in self.pasta.iterdir()}
        abrir = builtins.open
        def somente_leitura(arquivo, mode='r', *args, **kwargs):
            if any(c in mode for c in 'wax+'):
                raise AssertionError(f'Tentativa de escrita em disco: {arquivo}')
            return abrir(arquivo, mode, *args, **kwargs)
        with patch('builtins.open', side_effect=somente_leitura), patch('io.open', side_effect=somente_leitura):
            saidas, _ = processar(str(self.pasta), '09/2026', self.arquivos)
        self.assertEqual(len(saidas), 8)
        self.assertEqual(antes, {p.name: p.read_bytes() for p in self.pasta.iterdir()})
        for nome, dados in saidas.items():
            wb = load_workbook(BytesIO(dados))
            self.assertGreater(wb.active.max_row, 1, nome)
        self.assertEqual(set(saidas), {'SIA_Comparativo_Prestadores.xlsx', 'SIA_Procedimentos.xlsx',
            'SIA_OCIs.xlsx', 'OCI_Procedimentos_e_Valores.xlsx', 'SIA_OCIs - Terceiros.xlsx',
            'SIHD_Comparativo_Prestadores.xlsx', 'SIHD_Internacoes.xlsx', 'SIHD_PMAE.xlsx'})
        oci = load_workbook(BytesIO(saidas['SIA_OCIs - Terceiros.xlsx']))
        self.assertEqual(oci.sheetnames, ['DADOS_OCI', 'Vl_SIGTAP', 'Vl_APAC_SIGTAP', 'Total_Terceiros'])
        intern = load_workbook(BytesIO(saidas['SIHD_Internacoes.xlsx']))
        linhas = list(intern['Total Municipios'].values)
        cabecalho = linhas[0]
        outros = next(l for l in linhas[1:] if l[cabecalho.index('Tipo de Atendimento')] == 'Outros Tipos')
        self.assertEqual(outros[cabecalho.index('Qtde. de AIHs')], 1)
        self.assertEqual(outros[cabecalho.index('Valor')], 100)
        aih = load_workbook(BytesIO(saidas['SIHD_PMAE.xlsx']))
        self.assertEqual(aih['AIHs']['I2'].value, '0301010010')
        self.assertEqual(aih['AIHs']['J2'].value, 'CONSULTA TESTE')
        with ZipFile(BytesIO(compactar(saidas))) as zipfile:
            self.assertEqual(set(zipfile.namelist()), set(saidas))

    def test_competencia_incorreta(self):
        with self.assertRaisesRegex(ValueError, 'competência'):
            processar(str(self.pasta), '08/2026', self.arquivos)

    def test_sigtap_upload_processa_tudo_sem_acesso_ao_disco(self):
        sigtap = {nome: (self.pasta / nome).read_bytes() for nome in
            ('tb_procedimento.txt', 'rl_procedimento_compativel.txt')}
        with (patch('builtins.open', side_effect=AssertionError('Acesso ao disco')),
              patch('io.open', side_effect=AssertionError('Acesso ao disco'))):
            saidas, _ = processar(sigtap, '09/2026', self.arquivos)
        self.assertEqual(len(saidas), 8)
        ws = load_workbook(BytesIO(saidas['SIA_OCIs.xlsx'])).active
        self.assertEqual(ws['H2'].value, 'OCI TESTE')

    def test_sigtap_upload_incompleto(self):
        with self.assertRaisesRegex(ValueError, 'rl_procedimento_compativel.txt'):
            validar_sigtap({'tb_procedimento.txt': b'teste'}, '09/2026')

    def test_pmae_nome_completo_da_sigtap(self):
        nome_completo = 'CONSULTA ESPECIALIZADA COM DESCRICAO COMPLETA QUE NAO CABE NA COLUNA DO PDF ORIGINAL E DEVE SER PRESERVADA INTEGRALMENTE'
        tabela = self.pasta / 'tb_procedimento.txt'
        linhas = tabela.read_text(encoding='latin-1').splitlines()
        linhas[1] = linhas[1][:10] + nome_completo.ljust(250) + linhas[1][260:]
        tabela.write_text('\n'.join(linhas), encoding='latin-1')
        saidas, _ = processar(str(self.pasta), '09/2026', self.arquivos)
        ws = load_workbook(BytesIO(saidas['SIHD_PMAE.xlsx']))['AIHs']
        self.assertEqual(ws['J2'].value, nome_completo)
        self.assertEqual(ws['I2'].value, '0301010010')
        self.assertEqual(ws['H2'].value, '3526500000001')
        self.assertEqual(ws['K2'].value, 20)
        self.assertTrue(ws['J2'].alignment.wrap_text)

    def test_pmae_codigo_ausente_na_sigtap(self):
        texto = texto_pdf(self.arquivos['pmae']).replace('0301010010', '0399999999')
        self.arquivos['pmae'] = pdf(texto)
        with self.assertRaisesRegex(ValueError, 'SIHD_PMAE.*0399999999'):
            processar(str(self.pasta), '09/2026', self.arquivos)

    def analitico_misto(self, total='60,00'):
        # Apenas a AIH com quinto dígito 5 deve exigir descrição na SIGTAP.
        return pdf('\n'.join(['DEMONSTRATIVO DE PROCEDÊNCIA ANALÍTICO', 'Competência: 09/2026',
            '350320 ARARAQUARA / SP 3526100000001 0399999999 - OUTRO MEDIA MAC 2082527 - SANTA CASA 10,00',
            '350320 ARARAQUARA / SP 3526500000001 0301010010 - CONSULTA ABREVIADA MEDIA FAEC 2082527 - SANTA CASA 20,00',
            '350320 ARARAQUARA / SP 3526600000001 0399999999 - OUTRO MEDIA FAEC 2082527 - SANTA CASA 30,00',
            'QTD TOTAL DE AIH 3', f'TOTAL DO MUNICIPIO DE ORIGEM {total}',
            f'TOTAL DO MUNICIPIO EXECUTANTE 3 10,00 50,00 0,00 0,00 {total}']))

    def test_pmae_seleciona_quinto_digito_apos_conferir_geral(self):
        self.arquivos['pmae'] = self.analitico_misto()
        saidas, avisos = processar(str(self.pasta), '09/2026', self.arquivos)
        ws = load_workbook(BytesIO(saidas['SIHD_PMAE.xlsx']))['AIHs']
        self.assertEqual(ws.max_row, 2)
        self.assertEqual(ws['H2'].value, '3526500000001')
        self.assertEqual(ws['J2'].value, 'CONSULTA TESTE')
        self.assertEqual(ws['K2'].value, 20)
        self.assertTrue(any('1 de 3 AIHs' in aviso for aviso in avisos))

    def test_pmae_confere_totais_das_aihs_excluidas(self):
        self.arquivos['pmae'] = self.analitico_misto(total='20,00')
        with self.assertRaisesRegex(ValueError, 'subtotal'):
            processar(str(self.pasta), '09/2026', self.arquivos)

    def test_pmae_sem_quinto_digito_5_gera_cabecalhos(self):
        self.arquivos['pmae'] = pdf(texto_pdf(self.arquivos['pmae']).replace('3526500000001', '3526100000001'))
        saidas, avisos = processar(str(self.pasta), '09/2026', self.arquivos)
        ws = load_workbook(BytesIO(saidas['SIHD_PMAE.xlsx']))['AIHs']
        self.assertEqual(ws.max_row, 1)
        self.assertEqual(ws['H1'].value, 'AIH')
        self.assertTrue(any('nenhuma AIH' in aviso for aviso in avisos))

    def test_sigtap_upload_competencias_diferentes(self):
        sigtap = {nome: (self.pasta / nome).read_bytes() for nome in
            ('tb_procedimento.txt', 'rl_procedimento_compativel.txt')}
        sigtap['rl_procedimento_compativel.txt'] = sigtap['rl_procedimento_compativel.txt'].replace(b'202609', b'202608')
        with self.assertRaisesRegex(ValueError, 'competência de rl_procedimento_compativel'):
            validar_sigtap(sigtap, '09/2026')

    def test_pasta_inexistente_orienta_upload(self):
        with self.assertRaisesRegex(ValueError, 'Enviar arquivos'):
            validar_sigtap(str(self.pasta / 'nao_existe'), '09/2026')

    def test_diferenca_negativa(self):
        self.arquivos['sem_filtro'] = self.arquivos['eletivo']
        with self.assertRaisesRegex(ValueError, 'excede'):
            internacoes(self.arquivos, '09/2026')

    def test_faltante(self):
        self.arquivos.pop('r0570')
        with self.assertRaisesRegex(ValueError, 'R0570'):
            processar(str(self.pasta), '09/2026', self.arquivos)

    def test_producao_sia_anterior_ao_processamento(self):
        for key in ('raproced', 'raprocqt'):
            self.arquivos[key] = self.arquivos[key].replace(b'202609', b'202608')
        saidas, _ = processar(str(self.pasta), '09/2026', self.arquivos)
        ws = load_workbook(BytesIO(saidas['SIA_Procedimentos.xlsx'])).active
        self.assertEqual(ws['A2'].value, '09/2026')
        self.assertEqual(ws['D2'].value, '08/2026')

    def test_texto_excel_permanece_texto(self):
        ws = load_workbook(BytesIO(excel({'Teste': pd.DataFrame({'Nome': ['=1+1'], 'CNES': ['0012345']})}))).active
        self.assertEqual(ws['A2'].data_type, 's')
        self.assertEqual(ws['B2'].value, '0012345')

    def test_relatorio_sia_nao_reconhecido(self):
        self.arquivos['rsproced'] = b'arquivo incorreto'
        with self.assertRaisesRegex(ValueError, 'layout'):
            processar(str(self.pasta), '09/2026', self.arquivos)

    def test_formato_competencia(self):
        for comp in ['13/2026', '9/2026', '', '202609']:
            with self.assertRaises(ValueError):
                validar_competencia(comp)

    def test_interface(self):
        app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run()
        self.assertFalse(app.exception)
        self.assertEqual(len(app.get('file_uploader')), 13)
        self.assertTrue(app.button[1].disabled)
        app.session_state['resultados'] = {'exemplo.xlsx': b'teste'}
        app.button[0].click().run()
        self.assertFalse(app.exception)
        with self.assertRaises(KeyError):
            app.session_state['resultados']

    def test_interface_pasta_local_e_upload(self):
        app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run()
        self.assertEqual(app.radio[0].value, 'Enviar arquivos')
        app.radio[0].set_value('Pasta local').run()
        self.assertFalse(app.exception)
        self.assertEqual(len(app.get('file_uploader')), 11)
        self.assertEqual(len(app.text_input), 2)
        app.session_state['resultados'] = {'teste.xlsx': b'teste'}
        app.radio[0].set_value('Enviar arquivos').run()
        self.assertFalse(app.exception)
        self.assertEqual(len(app.get('file_uploader')), 13)
        self.assertEqual(len(app.text_input), 1)
        with self.assertRaises(KeyError):
            app.session_state['resultados']


if __name__ == '__main__':
    unittest.main()

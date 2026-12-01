from io import BytesIO
import unittest
from openpyxl import load_workbook
from processadores import resumo_sia, gr
from processamento import juntar, CHAVES, excel


class NumerosSiaTest(unittest.TestCase):
    def test_dc2_no_total_cer_e_excel(self):
        # Recortes e posições do caso real: aprovado termina com DC2 (0x12).
        unidade = 'Unidade 9074368 CENTRO ESPECIALIZADO EM REABILITACA\n'
        qtd = (unidade + 'TOTAL DA UNIDADE'.ljust(75) + '542'.rjust(9) + '537'.rjust(11) + '\x12\n').encode()
        vlr = (unidade + 'TOTAL DA UNIDADE'.ljust(75) + '1.108,83'.rjust(12) + ' ' + '1.105,15'.rjust(13) + '\x12\n').encode()
        df_qtd = resumo_sia.processar_rsp_sintetico(qtd, 'quantidade', {}, '10/2026')
        df_vlr = resumo_sia.processar_rsp_sintetico(vlr, 'valor', {}, '10/2026')
        df = juntar(df_qtd, df_vlr, CHAVES)
        self.assertEqual(df.iloc[0]['Qtd. Apres.'], 542)
        self.assertEqual(df.iloc[0]['Qtd. Aprov.'], 537)
        self.assertEqual(df.iloc[0]['Vlr. Apres.'], 1108.83)
        self.assertEqual(df.iloc[0]['Vlr. Aprov.'], 1105.15)
        ws = load_workbook(BytesIO(excel({'Sheet1': df}))).active
        self.assertEqual(ws['G2'].value, 537)
        self.assertEqual(ws['D2'].value, '9074368')

    def test_controles_nos_campos_numericos(self):
        for parser in (resumo_sia.parse_quantidade, gr.parse_int_from_field):
            self.assertEqual(parser(' 537\x12'), 537)
            self.assertEqual(parser('\x0f1.234\x12'), 1234)
            self.assertEqual(parser('0\x12'), 0)
        for parser in (resumo_sia.parse_valor, gr.parse_float_from_field):
            self.assertEqual(parser('1.105,15\x12'), 1105.15)

    def test_nao_oculta_numero_invalido_com_zero(self):
        for parser in (resumo_sia.parse_quantidade, gr.parse_int_from_field,
                       resumo_sia.parse_valor, gr.parse_float_from_field):
            with self.subTest(parser=parser), self.assertRaisesRegex(ValueError, 'não foi convertido em zero'):
                parser('537ABC')
        with self.assertRaisesRegex(ValueError, 'não inteira'):
            resumo_sia.parse_quantidade('1,5')

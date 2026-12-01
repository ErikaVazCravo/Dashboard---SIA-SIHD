"""Aplicação SIA + SIHD para uso local ou online, sem persistência de dados."""
import streamlit as st
from processamento import RELATORIOS, processar, compactar

st.set_page_config(page_title='Dashboard • SIA + SIHD', page_icon='📊', layout='wide')
st.title('Dashboard · SIA + SIHD')
st.caption('Processamento em memória, sem salvar entradas ou resultados no disco. Faça o download antes de limpar a sessão.')


def trocar_automacao():
    # Campos de upload são descartados quando deixam de aparecer; os resultados
    # também precisam ser invalidados para não reaparecer com entradas vazias.
    for chave in ('resultados', 'avisos', 'zip', 'faa_resultado', 'faa_resumo'):
        st.session_state.pop(chave, None)


opcao = st.sidebar.radio('Automação', ['SIA + SIHD', 'UPAs · FAA'], on_change=trocar_automacao)
if opcao == 'UPAs · FAA':
    from interface_faa import mostrar_faa
    mostrar_faa()
    st.stop()
st.write('Envie os relatórios da competência para gerar todas as planilhas das automações.')


def invalidar():
    st.session_state.pop('resultados', None)
    st.session_state.pop('avisos', None)
    st.session_state.pop('zip', None)


def trocar_fonte_sigtap():
    invalidar()
    # O Streamlit descarta os uploads ocultos ao trocar de modo. Limpa também
    # as chaves para não reaproveitar a fonte anterior em um processamento.
    for chave in list(st.session_state):
        if chave.startswith(('entrada_sigtap_', 'entrada_pasta_')):
            del st.session_state[chave]


def limpar():
    invalidar()
    st.session_state['geracao'] = st.session_state.get('geracao', 0) + 1
    for chave in list(st.session_state):
        if chave.startswith('entrada_'):
            del st.session_state[chave]


st.button('Limpar arquivos e resultados da sessão', on_click=limpar)
geracao = st.session_state.get('geracao', 0)
st.subheader('Competência e SIGTAP')
comp = st.text_input('Competência / processamento (MM/AAAA)', placeholder='09/2026',
                       key=f'entrada_comp_{geracao}', on_change=invalidar)
modo_sigtap = st.radio('Como fornecer a SIGTAP?', ['Enviar arquivos', 'Pasta local'],
    horizontal=True, key=f'entrada_modo_sigtap_{geracao}', on_change=trocar_fonte_sigtap)
if modo_sigtap == 'Enviar arquivos':
    st.caption('Abra a pasta SIGTAP descompactada no seu computador e envie os dois arquivos abaixo, da mesma competência. Não é necessário informar o caminho da pasta.')
    col_tb, col_rl = st.columns(2)
    tb = col_tb.file_uploader('SIGTAP — tb_procedimento.txt', type=['txt'],
        key=f'entrada_sigtap_tb_{geracao}', on_change=invalidar)
    rl = col_rl.file_uploader('SIGTAP — rl_procedimento_compativel.txt', type=['txt'],
        key=f'entrada_sigtap_rl_{geracao}', on_change=invalidar)
    sigtap_pronta = tb is not None and rl is not None
    fonte_sigtap = {'tb_procedimento.txt': tb.getvalue() if tb else b'',
                    'rl_procedimento_compativel.txt': rl.getvalue() if rl else b''}
else:
    st.info('Use esta opção somente se a aplicação estiver executando no seu computador. Um site hospedado não consegue acessar pastas C:\\ do seu computador.')
    fonte_sigtap = st.text_input('Localização da pasta SIGTAP descompactada',
        placeholder=r'C:\Tabelas\SIGTAP\202609', key=f'entrada_pasta_{geracao}', on_change=invalidar)
    sigtap_pronta = bool(fonte_sigtap.strip())

arquivos = {}
col_sia, col_sihd = st.columns(2, gap='large')
for coluna, titulo, chaves in [
    (col_sia, 'Relatórios SIA', list(RELATORIOS)[:5]),
    (col_sihd, 'Relatórios SIHD', list(RELATORIOS)[5:]),
]:
    with coluna:
        st.subheader(titulo)
        st.caption('Arquivos de texto originais, inclusive extensões mensais (.JAN, .FEV etc.).' if titulo.endswith('SIA') else 'PDFs textuais, contendo todos os estabelecimentos, com os filtros indicados.')
        for chave in chaves:
            arquivos[chave] = st.file_uploader(RELATORIOS[chave],
                type=None if chave in list(RELATORIOS)[:5] else ['pdf'],
                accept_multiple_files=False, key=f'entrada_{chave}_{geracao}', on_change=invalidar)
            if chave == 'pmae':
                st.caption('Envie o demonstrativo analítico geral, sem filtros e com todos os estabelecimentos. '
                           'Para o SIHD_PMAE, o aplicativo seleciona somente as AIHs cujo quinto dígito, contado da esquerda, é 5.')

with st.expander('Nomes de estabelecimentos — opcional'):
    st.write('Se você utiliza Nomes_estabelecimentos.txt, envie aqui para manter a padronização dos nomes. Sem esse arquivo, serão usados os nomes dos relatórios e das automações SIHD.')
    nomes = st.file_uploader('Nomes_estabelecimentos.txt', type=['txt'],
                             key=f'entrada_nomes_{geracao}', on_change=invalidar)

pronto = bool(comp.strip() and sigtap_pronta and all(arquivos.values()))
if not pronto:
    st.info('Preencha a competência, forneça os dois arquivos SIGTAP e envie os dez relatórios para gerar todos os arquivos.')
if st.button('Processar e gerar todos os arquivos', type='primary', disabled=not pronto):
    invalidar()
    with st.status('Processando relatórios…', expanded=True) as status:
        try:
            saidas, avisos = processar(fonte_sigtap, comp, {k: v.getvalue() for k, v in arquivos.items()},
                                      nomes.getvalue() if nomes else None, progresso=st.write)
            st.session_state['resultados'] = saidas
            st.session_state['avisos'] = avisos
            st.session_state['zip'] = compactar(saidas)
        except Exception as erro:
            status.update(label='O processamento não foi concluído', state='error')
            st.error(str(erro))
        else:
            status.update(label=f'{len(saidas)} arquivos gerados', state='complete', expanded=False)

if 'resultados' in st.session_state:
    st.subheader('Arquivos para download')
    st.success('Processamento concluído. Baixe o ZIP completo ou as planilhas individualmente.')
    for aviso in st.session_state.get('avisos', []):
        st.info(aviso)
    st.download_button('Baixar todos os arquivos (.zip)', data=st.session_state['zip'],
        file_name=f'Dashboard_SIA_SIHD_{comp.replace("/", "-")}.zip', mime='application/zip', on_click='ignore', type='primary')
    for nome, dados in st.session_state['resultados'].items():
        st.download_button(nome, data=dados, file_name=nome,
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', on_click='ignore')

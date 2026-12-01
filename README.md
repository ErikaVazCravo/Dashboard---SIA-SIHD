# Dashboard SIA + SIHD

Aplicação Streamlit para uso local ou online que reúne as sete automações existentes. Os scripts originais foram preservados; as funções migradas estão em `processadores/` e o encadeamento está em `processamento.py`.

A opção **UPAs · FAA**, no menu lateral, reúne também a automação `Contagem Procedimentos UPAs FAA.py`. Ela pode ser utilizada sozinha, sem SIGTAP e sem os relatórios SIA/SIHD, inclusive quando o aplicativo está hospedado no Streamlit.

## Iniciar

Na primeira utilização, abra um terminal nesta pasta e execute:

```powershell
python -m pip install -r requirements.txt
```

Depois, dê dois cliques em **Iniciar Dashboard.bat**, ou execute:

```powershell
python -m streamlit run app.py
```

O aplicativo abre no navegador em `http://localhost:8501`. Mantenha o terminal aberto durante o uso.

## Usar

1. Informe a competência/processamento no formato MM/AAAA.
2. Em **Enviar arquivos**, selecione `tb_procedimento.txt` e `rl_procedimento_compativel.txt` dentro da pasta SIGTAP descompactada da competência. Os arquivos são lidos em memória. Para execução local, também é possível selecionar **Pasta local** e informar o caminho da pasta que contém diretamente esses dois arquivos. Um site hospedado não tem acesso a caminhos `C:\...` do computador do usuário.
3. Envie um arquivo em cada um dos cinco campos SIA e dos cinco campos SIHD, conforme os rótulos e filtros. Os relatórios SIA devem ser os textos originais de largura fixa, incluindo extensões mensais; os SIHD devem ser PDFs com texto selecionável e todos os estabelecimentos.
4. Opcionalmente, envie `Nomes_estabelecimentos.txt`, com CNES de sete dígitos seguido do nome em cada linha. Sem ele, os nomes vêm dos relatórios e dos cadastros SIHD das automações.
5. Clique em **Processar e gerar todos os arquivos** e baixe o ZIP ou as planilhas individuais.
6. Clique em **Limpar arquivos e resultados da sessão** ao terminar.

O nome dos arquivos enviados não precisa conter os códigos dos relatórios: cada campo determina sua finalidade. PDFs digitalizados precisam ser convertidos para texto antes do envio. A aplicação não aplica filtros a um relatório enviado no campo errado: exporte os filtros indicados no SIHD.

## Resultados

### Contagem FAA das UPAs

Selecione **UPAs · FAA**, informe a competência e envie os XLSX originais nos campos de UPA Central (2064731), UPA Vila Xavier (4047184) e UPA Selmi Dei (9099581). É possível processar apenas uma UPA ou várias, com um ou mais arquivos por campo. A competência informada é aplicada aos arquivos; confira seus períodos e evite relatórios com dados sobrepostos. Arquivos idênticos repetidos são rejeitados.

É utilizada a primeira aba de cada XLSX, com busca de cabeçalho nas primeiras 20 linhas. São necessárias as colunas `Unidade Prestadora`, `Especialidade` e `Quantidade`. As quantidades devem ser inteiras e não negativas. A UPA é definida pelo campo de upload; se o conteúdo identificar outra UPA cadastrada, o processamento é interrompido para conferência.

O download **FAA_UPAs-RESULTADO.xlsx** contém as abas **ESPECIALIDADES_PADRONIZADAS** e **ORIGINAL**, com os mesmos CNES, nomes e regras de agrupamento de especialidades do script original. O botão **Limpar arquivos e resultados FAA** limpa somente essa opção. A alteração de entradas invalida o resultado anterior para evitar downloads desatualizados.

Baixe os resultados antes de trocar de automação no menu: os uploads e resultados da opção anterior são descartados.

### SIA e SIHD

| Arquivo | Conteúdo |
| --- | --- |
| `SIA_Comparativo_Prestadores.xlsx` | Quantidades e valores por prestador |
| `SIA_Procedimentos.xlsx` | Quantidades e valores por procedimento |
| `SIA_OCIs.xlsx` | Procedimentos do grupo 09 e descrição SIGTAP |
| `OCI_Procedimentos_e_Valores.xlsx` | Base OCI e compatibilidades da tabela SIGTAP |
| `SIA_OCIs - Terceiros.xlsx` | DADOS_OCI, Vl_SIGTAP, Vl_APAC_SIGTAP, Total_Terceiros |
| `SIHD_Comparativo_Prestadores.xlsx` | Aba SIHD_Prestadores |
| `SIHD_Internacoes.xlsx` | Total Municipios e Total Prestador; Outros = Sem filtro − Eletivo − Urgência |
| `SIHD_PMAE.xlsx` | Aba AIHs selecionadas do demonstrativo analítico geral pelo quinto dígito igual a 5, com descrição completa do procedimento obtida na SIGTAP pelo código |

Para `SIHD_PMAE.xlsx`, envie o **Demonstrativo de Procedência Analítico geral, sem filtros**, contendo todos os estabelecimentos. Primeiro são extraídos e conferidos os registros e subtotais do relatório completo. Em seguida, são selecionadas apenas as AIHs cujo **quinto dígito, contado da esquerda para a direita, é 5**, conforme a regra operacional solicitada. Não é aplicado um filtro adicional de financiamento ou procedimento. A interface informa as quantidades lida e selecionada. Se nenhuma AIH atender à regra, a planilha é gerada com os cabeçalhos e um aviso.

Na coluna `Procedimento`, é utilizado o nome de `tb_procedimento.txt` da competência, substituindo a descrição abreviada no PDF. Se algum código selecionado não existir na tabela ou não possuir descrição, o processamento informa os códigos para conferência e não disponibiliza um resultado incompleto. Códigos, AIHs e valores dos registros selecionados são preservados. A soma do resultado selecionado pode diferir do total geral do PDF; a conferência com o total geral é feita antes da seleção.

## Dados e validação

Na leitura numérica dos relatórios SIA, caracteres de controle de impressão (como DC2, `0x12`) são removidos somente depois do recorte dos campos, preservando as posições fixas das colunas. Valores numéricos não reconhecidos interrompem o processamento em vez de serem convertidos silenciosamente em zero.

Entradas, planilhas e ZIP são mantidos somente em memória da sessão, sem banco de dados, cache de dados, arquivos temporários ou gravação de resultados na pasta SIGTAP. O download salva no destino escolhido pelo navegador. A leitura da SIGTAP é somente leitura. A aplicação fica acessível apenas no computador local por padrão; estatísticas de uso do Streamlit estão desativadas. O botão de limpeza remove as referências da sessão e troca os campos de upload; isso não promete apagamento físico imediato de RAM pelo sistema operacional.

Os nomes dos arquivos seguem a tabela de resultados acima; as abas e as colunas das automações são preservadas. As regras de extração e cálculo das automações foram reaproveitadas, com encadeamento em memória e verificações de competência, identificação dos relatórios e diferenças negativas nas internações. O resumo hospitalar e o demonstrativo analítico mantêm as conferências de subtotais dos scripts originais. Os relatórios SIA e a procedência sintética ainda dependem dos layouts fixos das automações; mudança de layout exige revisão e conferência com os relatórios originais. A formatação dos resumos foi padronizada; a produção OCI mantém os destaques da automação.

Uma competência pode incluir produção SIA de meses anteriores: os analíticos mantêm a competência de produção de cada linha e recebem a competência informada na coluna Processamento. Não é exigida igualdade entre competência de produção e processamento.

Os testes automatizados usam dados sintéticos e verificam o encadeamento, cálculos, arquivos Excel e ausência de gravação de dados durante o processamento. A extração do demonstrativo analítico também foi conferida com um relatório real de 08/2026: 126 AIHs, total de R$ 827.508,73, com subtotais consistentes e sem AIHs duplicadas. A validação de uma competência completa, incluindo SIA e SIGTAP, ainda depende dos respectivos arquivos. Os relatórios reais e cadastros locais não são incluídos no repositório.

```powershell
python -m unittest discover -s tests -v
```

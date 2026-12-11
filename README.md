# Sistema FSC

Automação do Resumo Anual FSC (trilha KE): extração do SAP (SAP GUI Scripting), banco SQLite com os dados
do fechamento e relatório HTML do Resumo.

## Como fica o fluxo

Todo mês: `Abrir Sistema.bat` → tela **Fechamento do mês** → **Atualizar mês**. Esse botão faz os passos 1 e 3
abaixo de uma vez e mostra, por unidade, o que já chegou (MB51, ZPP12 inicial/final, ZS69, BI, Total Waste).
O export do BI é solto na própria tela e o Total Waste é digitado nela. O Resumo sai em HTML e em Excel e,
se houver pasta em `publicar_em` (quadro "Publicar no SharePoint"), os dois são copiados para a biblioteca do
SharePoint sincronizada no PC. O HTML é uma foto do banco no momento da geração; não lê o SQLite ao vivo.

1. **Robô** (`sistema_fsc/extrair_sap.py`, pela tela do `Abrir Sistema.bat`) extrai MB51, ZPP12 e ZS69 para
   `C:\FSC\extracoes\KE`.
2. **Export do BI** (QRYFATUR_CARTPED_40, manual) vai para `C:\FSC\entrada`.
3. **Fechamento** (`sistema_fsc/fechamento.py`, ou `Gerar Resumo HTML.bat`) importa tudo para `C:\FSC\fsc.db`
   (com o SHA-256 de cada arquivo), calcula e gera `C:\FSC\relatorios\Resumo FSC KE <ano>.html` com as abas
   **Movs por unidade**, **Resumo**, **Consolidação MP**, **Conferências** e **Arquivos**.

## Pastas

| Caminho | O que é |
|---|---|
| `sistema_fsc/fsc/` | núcleo novo: `parametros.py`, `banco.py` (SQLite), `importar.py`, `calculo.py`, `relatorio_html.py` |
| `sistema_fsc/fechamento.py` | fechamento: `mes` (= botão Atualizar mês), `tudo`, `importar`, `relatorio` |
| `sistema_fsc/fsc/relatorio_xlsx.py` | o mesmo Resumo em Excel (abre no navegador pelo SharePoint) |
| `sistema_fsc/fsc/situacao.py` | o que já chegou no mês, por unidade, e gravação do Total Waste |
| `sistema_fsc/parametros/` | regras em CSV: TMvs, unidades, máquinas/Tipo Cert, grupos da ZS69, Total Waste |
| `sistema_fsc/extrair_sap.py` | robô do SAP (para sozinho se a sessão cair, com print da tela do erro) |
| `sistema_fsc/gerar_movs.py`, `gerar_resumo.py`, `gerar_relatorio.py` | fluxo anterior por planilhas (continua funcionando) |
| `ferramentas/contar_tmvs.py` | contagem das TMvs que aparecem nas MB51 |
| `docs/fase0/` | homologação das TMvs |
| `tests/` | testes (`python -m pytest`), inclusive robô com SAP simulado e fechamento ponta a ponta |

Instruções de uso: `sistema_fsc/LEIA-ME.txt`.

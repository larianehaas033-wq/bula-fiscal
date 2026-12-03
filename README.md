# Bula Fiscal (HGL)

Programa local que lê a pasta de uma farmácia (XML de NFC-e/NF-e, planilhas DF-e da SEFAZ e SPED Fiscal) e gera a
Bula Fiscal: o gabarito tributário de cada produto vendido (NCM, ICMS/CSOSN, PIS/Cofins com natureza da receita,
cClassTrib de IBS/CBS), as correções com base legal, o NCM da farmácia x NCM do fornecedor, o histórico por mês e,
no Lucro Presumido e Real, o arquivo de importação de produtos para o Domínio Escrita Fiscal.

| Arquivo | Para que serve |
|---|---|
| `versao.json` | Versão mais recente, notas e assinatura (SHA-256) do pacote. O programa consulta ao abrir. |
| `atualizacoes/sistema-X.Y.Z.zip` | Pacote baixado pela atualização automática. |
| `codigo/` | Código-fonte: `backend/` (Python/FastAPI e motor), `frontend/` (interface), `build/` (montagem Windows e publicação). |

Nenhum dado de farmácia fica neste repositório: os arquivos ficam na pasta das farmácias no computador
(`C:\BULA FISCAL-ARQUIVOS`) e o histórico em `%LOCALAPPDATA%\BulaFiscal`.

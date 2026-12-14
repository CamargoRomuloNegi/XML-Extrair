# Extrator de itens de NF-e (modelo 55) a partir de .zip

App Streamlit (`app.py`) + módulo de extração (`extrator_nfe.py`, também usável por linha de comando).

## Objetivo
Ler arquivos `.zip` contendo XMLs de NF-e modelo 55 e gerar uma planilha com **uma linha por item** da nota.

## Campos extraídos

| Grupo | Coluna | Tag XML |
|---|---|---|
| Nota | data_emissao | `ide/dhEmi` (ou `dEmi` em layouts antigos) |
| Emitente | emit_nome, emit_cnpj, emit_ie, emit_uf | `emit/xNome`, `CNPJ` (ou `CPF`), `IE`, `enderEmit/UF` |
| Destinatário | dest_nome, dest_cnpj_cpf, dest_ie, dest_uf | `dest/xNome`, `CNPJ`/`CPF`/`idEstrangeiro`, `IE`, `enderDest/UF` |
| Produto | cod_produto | `det/prod/cProd` |
| | descricao_produto | `det/prod/xProd` |
| | cfop | `det/prod/CFOP` |
| | ncm | `det/prod/NCM` |
| | cest | `det/prod/CEST` (vazio se não informado) |
| | quantidade | `det/prod/qCom` |
| | valor_total_item | `det/prod/vProd` |

Colunas de rastreio adicionais: `arquivo_zip`, `arquivo_xml`, `chave_acesso`, `numero_nf`, `item`.

## Regras
- Só processa XML com `ide/mod = 55`; eventos, inutilizações e outros modelos são ignorados.
- Aceita `nfeProc` (com protocolo) e `NFe` pura; independe do namespace.
- Lê ZIPs dentro de ZIPs e varre pastas recursivamente.
- XML ou ZIP corrompido gera aviso no stderr e não interrompe o processamento.
- Cada ZIP é processado de forma independente: um arquivo com erro gera aviso na tela e não interrompe os demais.
- Quantidade = `qCom` e valor = `vProd` (valor bruto do item, sem frete, desconto, seguro ou outras despesas).

## Uso no Streamlit
```bash
pip install -r requirements.txt
streamlit run app.py
```
1. Envie um ou vários `.zip` (arrastar e soltar).
2. Marque ou desmarque a remoção de duplicidades (chave de acesso + item).
3. Clique em **Extrair dados**: o app mostra totais (NF-e, itens, valor, duplicados removidos) e a tabela completa.
4. Clique em **Baixar Excel (.xlsx)**: cabeçalho congelado, filtros, códigos (CNPJ, IE, NCM, CFOP, CEST, produto) como texto para manter zeros à esquerda, e quantidade e valor como números.

Para publicar (Streamlit Community Cloud ou servidor próprio), basta ter `app.py`, `extrator_nfe.py` e `requirements.txt` na mesma pasta.

## Uso por linha de comando (opcional)
```bash
python extrator_nfe.py ./pasta_com_zips -o resultado --formato ambos
```

## Pontos de atenção
- **Duplicidade:** o mesmo XML presente em mais de um ZIP gera linhas duplicadas; use `chave_acesso` + `item` para deduplicar.
- **Notas canceladas:** o XML da nota não indica cancelamento (isso vem em XML de evento separado). Se precisar excluí-las, é preciso cruzar com os eventos 110111.
- **qCom vs qTrib:** se a unidade tributável diferir da comercial, `qTrib` pode ser mais adequada. É um ajuste de uma linha.

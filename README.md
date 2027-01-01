# mdb-extrator

**Extrai o conteúdo de bancos Access (`.mdb` / `.accdb`) para CSV sem ter o Microsoft Access instalado.**

![PowerShell](https://img.shields.io/badge/PowerShell-5.1-5391FE?logo=powershell&logoColor=white)
![Windows](https://img.shields.io/badge/Windows-10%2F11-0078D6?logo=windows&logoColor=white)
![Licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-yellow)

## O problema

Alguém te manda uma pasta de `.mdb` antigos (por e-mail, Teams, SharePoint) e você não tem o Access.
Duas pegadinhas aparecem:

1. **Mark of the Web.** O Windows marca arquivos baixados da internet (`Zone.Identifier`, `ZoneId=3`)
   e o Jet/ACE se recusa a abrir esses bancos ou abre com erro genérico.
2. **Falta de driver.** O *Access Database Engine* (ACE) normalmente não está instalado, e instalar
   exige admin e às vezes conflita com o Office de 32/64 bits.

## A solução

O Windows **já traz** o provider **Jet 4.0** (`msjet40.dll`), só que em 32 bits. O script:

1. se relança sozinho no **PowerShell 32-bit** para ter acesso ao Jet 4.0;
2. **remove o Mark of the Web** dos arquivos (desligável com `-SemDesbloqueio`);
3. identifica o formato **pelo cabeçalho** do arquivo (Jet 3 / Jet 4 / ACE), sem confiar na extensão;
4. detecta bancos **protegidos por senha** e os lista à parte (não tenta quebrar nada);
5. exporta cada tabela de usuário para **CSV UTF-8** (delimitador `;`, abre direto no Excel pt-BR);
6. gera um **`_INVENTARIO.csv`** (um por arquivo: formato, status, provider usado) e um
   **`_TABELAS.csv`** (uma linha por tabela: linhas, colunas, nomes das colunas);
7. opcionalmente consolida tudo numa **planilha única** (`-Xlsx`, uma aba por tabela).

Os bancos são sempre abertos em **modo somente leitura** — os originais não são alterados.
Se houver ACE instalado, ele é usado como alternativa (e é obrigatório para `.accdb`).

## Uso

```powershell
# extrai todos os .mdb/.accdb da pasta do script para .\_extraido
.\Extrair-MDB.ps1

# pasta de origem e destino explícitas, consolidando em um .xlsx
.\Extrair-MDB.ps1 -Pasta "D:\bases" -Saida "D:\saida" -Xlsx
```

| Parâmetro | Padrão | O que faz |
|---|---|---|
| `-Pasta` | pasta do script | Onde estão os arquivos `.mdb`/`.accdb` |
| `-Saida` | `<Pasta>\_extraido` | Destino dos CSVs e do inventário |
| `-Xlsx` | desligado | Consolida tudo numa planilha (exige Excel) |
| `-SemDesbloqueio` | desligado | Não remove o Mark of the Web |

Saída típica:

```
=========================== RESUMO ===========================
OK: 12   com senha: 1   falha: 0
Inventario : D:\saida\_INVENTARIO.csv
Tabelas    : D:\saida\_TABELAS.csv
CSVs       : D:\saida
```

## Requisitos

- Windows 10/11 com PowerShell 5.1 (o de fábrica).
- Nada mais para `.mdb`. Para `.accdb`, o Access Database Engine (ACE).
- Excel instalado apenas se usar `-Xlsx`.

## Licença

MIT — veja [LICENSE](LICENSE).

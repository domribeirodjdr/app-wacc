# APP_WACC: Calculadora WACC

Versão web do Excel `D:\OneDrive\12 - EXCEL\Wacc - Versão partilhada.xlsm` (o original não foi alterado).

Calcula o **Ke (CAPM)** e o **WACC**, com análise de sensibilidade, usando:

| Dado | Fonte | Como é atualizado |
|---|---|---|
| Rf: OT Portugal 10 anos (média de N meses) | Banco de Portugal, BPstat, série 12099464 | **Em direto** no browser, sempre que a página abre. Se falhar, usa o `dados.json` |
| Rf de outros países da área do euro (Espanha, Alemanha, …) | BCE, ECB Data Portal, série `IRS.M.<país>.L.L40.CI.0000.EUR.N.Z` (taxa de juro de longo prazo, 10 anos) | **Em direto** no browser quando se escolhe o país. Se falhar, usa o `dados.json` |
| ERP por país (21 países da área do euro, várias versões) | Damodaran, `ctryprem*.xlsx` | `dados.json`, atualizado todas as semanas pelo GitHub Actions |
| βu por setor (Europa Ocidental) | Damodaran, `betaEurope.xls` | `dados.json`, atualizado todas as semanas pelo GitHub Actions |

Os ficheiros do Damodaran não podem ser lidos diretamente pelo browser (o site não permite CORS), por isso
um script Python descarrega-os e grava o resultado em `dados.json`.

## Ficheiros

```
index.html                         app (HTML + JS, sem dependências externas)
dados.json                         dados gerados pelo script
scripts/atualizar_dados.py         descarrega BPstat + BCE + Damodaran e gera dados.json
requirements.txt                   xlrd, openpyxl
.github/workflows/atualizar-dados.yml   corre o script todas as segundas-feiras e grava o dados.json
```

## Publicar no GitHub Pages (utilizador `domribeirodjdr`)

1. Em https://github.com/new, cria um repositório **público** chamado `app-wacc` (sem README).
2. Envia os ficheiros desta pasta (incluindo a pasta escondida `.github`):
   - com git: ver os comandos abaixo; ou
   - pela página: "uploading an existing file". Atenção: o upload pelo browser **não envia a pasta `.github`**,
     por isso o workflow terá de ser criado à mão em *Actions → New workflow → set up a workflow yourself*, colando o conteúdo de `atualizar-dados.yml`.
3. Em *Settings → Pages*: Source = **Deploy from a branch**, Branch = **main** / **(root)** → Save.
4. Em *Settings → Actions → General → Workflow permissions*: escolher **Read and write permissions** → Save.
5. Após 1–2 minutos, a app fica em **https://domribeirodjdr.github.io/app-wacc/**

Comandos git (a partir desta pasta):

```powershell
git init -b main
git add .
git commit -m "App WACC"
git remote add origin https://github.com/domribeirodjdr/app-wacc.git
git push -u origin main
```

## Atualizar os dados à mão

```powershell
python scripts\atualizar_dados.py
```

No GitHub: separador *Actions → Atualizar dados → Run workflow*.

## Testar localmente

O `index.html` precisa de ser servido por HTTP (aberto com duplo clique não lê o `dados.json`):

```powershell
python -m http.server 8000
```

e abrir http://localhost:8000

## Diferenças em relação ao Excel

- Nomes dos setores com tradução fixa (o Excel usava a função `TRANSLATE`).
- As versões do ERP são descobertas automaticamente no site do Damodaran (o Excel tinha uma lista fixa de nomes até 2028).
- A média das OT pode usar até 120 meses (o Excel limitava a 12) e os prémios aceitam qualquer valor.
- Matriz de sensibilidade Ke × Kd e link partilhável com os valores preenchidos.

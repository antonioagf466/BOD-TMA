# 🚌 Consolidador BOD-TMA — Harmonização de Planilhas de Transporte

> Pipeline em Python que lê, valida, padroniza e consolida centenas de planilhas
> **BOD-TMA** (Boletim de Operação de Dados do Transporte Metropolitano) enviadas
> por diferentes empresas, cada uma com seu próprio layout, em um **único dataset
> no schema de 30 colunas do SIA/AGERGS**.

> [!IMPORTANT]
> **Todos os dados utilizados neste projeto são públicos, e seu uso neste portfólio foi autorizado pela AGERGS.**
> Nenhuma informação sigilosa ou pessoal é exibida.

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-xlsx-1D6F42)
![xlrd](https://img.shields.io/badge/xlrd-2.0.1-orange)
![Status](https://img.shields.io/badge/status-em%20uso-success)

---

## 📌 Sumário

- [Contexto e problema](#-contexto-e-problema)
- [Solução](#-solução)
- [Arquitetura da pipeline](#-arquitetura-da-pipeline)
- [Desafios reais e como foram resolvidos](#-desafios-reais-e-como-foram-resolvidos)
- [Decisões técnicas](#-decisões-técnicas)
- [Schema de saída](#-schema-de-saída)
- [Como executar](#-como-executar)
- [Estrutura de pastas](#-estrutura-de-pastas)
- [Melhorias futuras](#-melhorias-futuras)
- [Aprendizados](#-aprendizados)
- [Autor](#-autor)

---

## 🎯 Contexto e problema

Na **AGERGS** (Agência Estadual de Regulação dos Serviços Públicos Delegados do RS), as empresas de transporte
enviam mensalmente seus dados operacionais (viagens, passageiros, receitas, frota etc.) em planilhas
chamadas **BOD-TMA**.

Na teoria, todas seguem o mesmo modelo. Na prática:

- 📄 Algumas são `.xls` antigos (BIFF), outras `.xlsx`, e **algumas são `.xlsx` com extensão `.XLS`**;
- ↔️ Algumas começam na coluna **A**, outras têm **colunas vazias à esquerda**;
- ❓ Algumas deixam campos de identificação **em branco** (ex.: Código Empresa);
- 🔤 Textos chegam com **encoding corrompido** (ex.: `Serviτo` em vez de `Serviço`);
- 🧩 Algumas empresas enviam **formatos completamente diferentes**, que não mapeiam para o schema.

Consolidar isso manualmente, arquivo por arquivo e ano por ano, era inviável e muito sujeito a erro.

---

## 💡 Solução

Um script Python que:

1. **Varre** uma pasta (recursivamente) em busca de `.xls`/`.xlsx`;
2. **Identifica o formato real** de cada arquivo pelo conteúdo (*magic bytes*), e não pela extensão;
3. **Detecta onde o dado realmente começa** em cada linha (offset de colunas);
4. **Transforma e padroniza** cada registro para o schema alvo de 30 colunas;
5. **Faz a triagem** de cada arquivo: `processados`, `com_erros` ou `revisao_manual`;
6. **Grava um log de auditoria** (`.csv`) com arquivo, linha e motivo de cada problema;
7. **Gera o consolidado em `.xlsx`**, dividindo em partes automaticamente se ultrapassar o limite de linhas.

---

## 🧱 Arquitetura da pipeline

```mermaid
flowchart TD
    A[📁 Pasta de entrada<br/>.xls / .xlsx] --> B{Magic bytes}
    B -- "PK\x03\x04 (OOXML)" --> C[openpyxl]
    B -- "D0 CF 11 E0 (OLE2/BIFF)" --> D[xlrd]
    B -- desconhecido --> X[❌ com_erros]

    C --> E[Leitura linha a linha<br/>generator]
    D --> E

    E --> F{Assinatura de formato<br/>incompatível?}
    F -- sim --> M[📝 revisao_manual]
    F -- não --> G[Detecção de offset<br/>Ano + Mês + texto de identificação]

    G --> H[Transformação<br/>tipos, encoding, números BR]
    H --> I{Arquivo teve erro?}
    I -- não --> J[✅ Escritor consolidado<br/>quebra automática em partes]
    I -- sim --> X

    J --> K[💾 Salva consolidado_AAAAMMDD_HHMMSS.xlsx]
    X --> L[🧾 Log _log_erros_AAAAMMDD_HHMMSS.csv]
    M --> L
    K --> N[📦 Só então move os arquivos de origem]
    L --> N
```

---

## 🧗 Desafios reais e como foram resolvidos

Cada regra do código nasceu de um arquivo real que quebrava o processo:

| # | Problema encontrado | Sintoma | Solução |
|---|---|---|---|
| 1 | Arquivo `.XLS` que na verdade era um `.xlsx` | `xlrd` falhava ao abrir | Leitura por **magic bytes**: o conteúdo decide a biblioteca, não a extensão |
| 2 | Planilha com a **coluna A vazia** | Todos os campos deslocados uma coluna | **Detecção de offset** (0 a 3 colunas) para cada linha |
| 3 | Empresa que deixava o **Código Empresa em branco** | Linhas válidas eram ignoradas | Âncora da linha passou a ser **Ano válido + Mês válido + texto de identificação**, sem exigir o código |
| 4 | Empresa com **formato totalmente diferente** (tabela de horários por dia/semana) | Não mapeia para o schema | **Assinaturas de texto** detectam o formato e enviam para `revisao_manual`, já que esse caso é tratado manualmente por outro setor |
| 5 | **Encoding corrompido** (cp1252 lido como cp437) | `Serviτo`, `Lotaτπo` | Correção automática **apenas** quando há caracteres típicos de corrupção, para não estragar acentos corretos |
| 6 | Risco de **perda de dados** se o script falhasse no meio | Arquivos movidos sem estar no consolidado | Arquivos de origem só são movidos **depois** que o consolidado e o log foram salvos |
| 7 | Execuções sucessivas **sobrescreviam** resultados | Perda de histórico | Consolidado e log com **carimbo de data/hora** no nome |

---

## 🔧 Decisões técnicas

- **Streaming com generators (`yield`)**: as linhas são processadas uma a uma, sem carregar a planilha inteira em estruturas intermediárias.
- **`openpyxl` em modo `read_only` / `write_only`**: menor uso de memória tanto na leitura quanto na escrita.
- **Quebra automática da saída**: a classe `EscritorConsolidado` abre um novo arquivo (`_parte01`, `_parte02`…) ao atingir o limite de linhas do Excel.
- **Política de auditoria "tudo ou nada"**: se um arquivo tiver qualquer erro, **nenhuma** linha dele entra no consolidado. Ele vai para `com_erros` com o motivo registrado no log. Isso evita dados parciais silenciosos.
- **Números no padrão brasileiro**: decimais com vírgula e inteiros sem `.0`.
- **Movimentação segura**: se já existir um arquivo com o mesmo nome no destino, um sufixo (`_1`, `_2`…) é adicionado.
- **Configuração fora do código**: caminhos ficam em um arquivo `.env` (não versionado), lido com `python-dotenv`.

---

## 📋 Schema de saída

O consolidado segue o schema de **30 colunas** do SIA:

<details>
<summary><b>Ver todas as colunas</b></summary>

| Grupo | Colunas |
|---|---|
| **Identificação** | Ano, Mês, Nome Empresa SIA, Código Empresa, Número Linha, Ramal, Nome Linha, Serviço, Sentido |
| **Extensão e tarifa** | Extensão Classe A, Extensão Classe B, Tarifa Máxima Comum, Tarifa Máxima Escolar, Lotação Média |
| **Extensão percorrida** | Simples, Expressa, Deslocamento |
| **Viagens realizadas** | Simples, Expressas, Deslocamentos |
| **Passageiros transportados** | Comum, Escolar, Escolar Passe Livre, Isentos, Integração Rodoviária, Integração Ferroviária |
| **Receita auferida** | Comum, Escolar, Escolar Passe Livre |
| **Operação** | Frota Operante |

</details>

---

## 🚀 Como executar

### 1. Pré-requisitos

- Python 3.10+

### 2. Instalação

```bash
git clone https://github.com/<seu-usuario>/<nome-do-repo>.git
cd <nome-do-repo>
pip install -r requirements.txt
```

`requirements.txt`:

```text
openpyxl
xlrd==2.0.1
python-dotenv
```

> `xlrd` fica fixado na versão **2.0.1**, que lê apenas `.xls` antigos (BIFF). Os `.xlsx` ficam a cargo do `openpyxl`.

### 3. Configuração (`.env`)

Os caminhos **não ficam no código**: são lidos de um arquivo `.env`, que é ignorado pelo Git.

```bash
cp .env.example .env      # no Windows: copy .env.example .env
```

Edite o `.env`:

```text
PASTA_ENTRADA='dados/entrada'
ARQUIVO_SAIDA='dados/saida/consolidado.xlsx'
BUSCA_RECURSIVA=true
```

| Variável | Obrigatória | Descrição |
|---|---|---|
| `PASTA_ENTRADA` | ✅ | Pasta com as planilhas BOD-TMA |
| `ARQUIVO_SAIDA` | ✅ | Nome base do consolidado (data/hora é adicionada) |
| `BUSCA_RECURSIVA` | ❌ (padrão `true`) | Busca também em subpastas |

> 💡 No Windows, use **aspas simples** nos caminhos (ou `/` no lugar de `\`).

### 4. Execução

```bash
python consolidador_bod.py
```

Exemplo de saída no terminal:

```text
Encontrados N arquivos para processar.

  [50/N] ok=.. erro=.. manual=.. | .... linhas | 1 parte(s)
  ...
============================================================
CONCLUIDO.
  Arquivos OK     : .. -> dados/entrada/processados
  Arquivos ERRO   : .. -> dados/entrada/com_erros
  Revisao manual  : .. -> dados/entrada/revisao_manual
  Linhas gravadas : ....
  Arquivo(s) saida (1):
    - dados/saida/consolidado_AAAAMMDD_HHMMSS.xlsx
  Log             : dados/entrada/_log_erros_AAAAMMDD_HHMMSS.csv
```

---

## 📁 Estrutura de pastas

**Repositório:**

```text
.
├── consolidador_bod.py
├── requirements.txt
├── .env.example        # modelo de configuração (versionado)
├── .env                # sua configuração local (NÃO versionado)
├── .gitignore
└── README.md
```

**Dados antes da execução:**

```text
dados/
└── entrada/
    ├── empresaA-BOD-TMA-201701.xlsx
    ├── empresaB-BOD-TMA-201701.XLS
    └── ...
```

**Dados depois da execução:**

```text
dados/
├── entrada/
│   ├── processados/        ✅ arquivos 100% consolidados
│   ├── com_erros/          ❌ arquivos com falha (ver log)
│   ├── revisao_manual/     📝 formatos incompatíveis conhecidos
│   └── _log_erros_AAAAMMDD_HHMMSS.csv
└── saida/
    └── consolidado_AAAAMMDD_HHMMSS.xlsx
```

**Formato do log de auditoria:**

| arquivo | linha | motivo |
|---|---|---|
| `empresaX-BOD-TMA-201703.xlsx` | | formato incompatível → revisao_manual |
| `empresaY-BOD-TMA-201705.xls` | 42 | ValueError(...) |

---

## 🔭 Melhorias futuras

- [ ] Transformar a política "aproveitar linhas válidas de arquivos com erro" em uma opção de configuração
- [ ] Ampliar a correção de encoding para **letras maiúsculas** corrompidas (ex.: `RODOVI┴RIA`)
- [ ] Testes automatizados com `pytest` para `detecta_offset`, `para_numero_br` e `corrige_encoding`
- [ ] Exportar também em **Parquet/CSV** e carregar direto em banco de dados

---

## 🧠 Aprendizados

- **Não confiar em metadados**: a extensão do arquivo mentia, e o conteúdo (magic bytes) foi a fonte da verdade.
- **Regras de validação nascem dos dados reais**: cada heurística foi criada a partir de um caso concreto que falhou.
- **Separar "erro" de "fora do escopo"**: um formato incompatível conhecido não é um bug, é um caso de negócio com outro dono.
- **Auditabilidade importa**: pastas de triagem e um log por execução tornam o processo rastreável para quem vem depois.
- **Segurança da operação**: nunca mover ou apagar a origem antes de garantir que o resultado foi salvo.

---

## 👤 Autor

**Antonio Augusto Geraldes Filho**
Estudante de Análise e Desenvolvimento de Sistemas (Senac-RS) · Estagiário de Dados/TI na AGERGS

[![LinkedIn](https://img.shields.io/badge/LinkedIn-0A66C2?logo=linkedin&logoColor=white)](https://www.linkedin.com/in/antonio-augusto-geraldes-filho-b59bb234b/)
[![GitHub](https://img.shields.io/badge/GitHub-181717?logo=github&logoColor=white)](https://github.com/antonioagf466)

---

> **Todos os dados utilizados neste projeto são públicos, e seu uso neste portfólio foi autorizado pela AGERGS.**

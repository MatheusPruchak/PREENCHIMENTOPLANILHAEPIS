# Automação de Preenchimento de Planilha de EPIs

Automação desenvolvida em PowerShell para extrair informações de fichas de EPI em PDF e preencher automaticamente uma planilha Excel de controle de entrega de equipamentos de proteção individual.

O sistema utiliza o `pdftotext.exe` para converter os documentos PDF em texto, identifica os dados cadastrais dos funcionários e os EPIs entregues, interpreta quantidades, tamanhos e Certificados de Aprovação (C.A.) e registra as informações na planilha.

## Funcionalidades

- Leitura automática de múltiplos arquivos PDF.
- Extração de texto utilizando Poppler (`pdftotext.exe`).
- Identificação de matrícula, nome, CPF, cargo e data de admissão.
- Identificação do centro de custo e estabelecimento.
- Identificação automática dos EPIs por descrição.
- Extração de quantidade, tamanho e C.A.
- Tratamento especial para leitura do SPUP Preto.
- Normalização de textos, incluindo acentos e espaços.
- Localização automática das colunas pelos cabeçalhos da planilha.
- Preenchimento de tamanhos e quantidades conforme as regras de cada EPI.
- Inclusão do C.A. como comentário nas células correspondentes.
- Preenchimento automático de uma linha por funcionário.
- Geração de uma nova planilha Excel com os dados processados.
- Exibição de informações, resultados e erros no terminal.
- Liberação dos objetos COM utilizados pelo Excel ao finalizar.

## Tecnologias utilizadas

- **PowerShell:** automação e processamento dos dados.
- **Poppler / pdftotext:** extração de texto dos PDFs.
- **Microsoft Excel:** armazenamento e preenchimento das informações.
- **Excel COM Automation:** interação programática com planilhas.
- **Regex:** identificação de informações por padrões de texto.
- **System.IO:** gerenciamento de arquivos e diretórios.

## Estrutura do projeto

```text
AUTOMACAO_PLANILHA_EPIS/
│
├── preencher_planilha_epis.ps1
├── pdftotext.exe
├── ENVIO DE EPIS.xlsx
│
├── fichas/
│   ├── FUNCIONARIO_01.pdf
│   ├── FUNCIONARIO_02.pdf
│   └── FUNCIONARIO_03.pdf
│
└── README.md
```

Os caminhos dos arquivos são definidos diretamente na seção de configuração do script.

## Dados extraídos dos PDFs

O programa identifica as seguintes informações:

| Campo | Descrição |
|---|---|
| Matrícula | Identificação do funcionário |
| Nome | Nome completo |
| CPF | Cadastro de pessoa física |
| Cargo | Cargo do funcionário |
| Data de admissão | Data de entrada |
| Local | Código do centro de custo |
| Estabelecimento | Unidade ou local de trabalho |

Quando o campo LOCAL apresenta o formato `código - descrição`, o programa separa as duas informações.

## EPIs identificados

O código possui regras de identificação para os seguintes equipamentos:

| EPI | Identificação |
|---|---|
| Avental PVC | AVENTAL |
| Touca | TOUCA |
| Luva de látex amarela | LUVA AMARELA |
| Luva de látex azul | LUVA AZUL |
| Jaleco azul | JALECO |
| Bata | BATA |
| Camiseta branca | CAMISETA BRANCA |
| Camiseta azul | CAMISETA AZUL |
| Calça | CALCA |
| SPUP preto | SPUP PRETO |
| SPUP branco | SPUP BRANCA |
| Camisa social | CAMISA SOCIAL |
| Sapato social | SAPATO SOCIAL |

Equipamentos não reconhecidos são identificados como `NAO IDENTIFICADO`.

## Identificação de tamanhos e C.A.

O sistema reconhece tamanhos de vestuário:

```text
PP, P, M, G, GG, XG, XGG, EXG
```

Também reconhece numerações de calçados e equipamentos entre 33 e 45, conforme a regra genérica do código.

O SPUP Preto possui uma regra especial de leitura por posição dos campos:

```text
Spup Preto 36 42888
```

Nesse exemplo:

- Descrição: SPUP Preto
- Tamanho: 36
- C.A.: 42888

O C.A. é registrado como comentário na célula correspondente da planilha.

## Regras de preenchimento da planilha

O sistema utiliza diferentes regras conforme o tipo de EPI.

### Avental e touca

São preenchidos com `X` nas colunas correspondentes, respeitando a quantidade identificada.

### Calça e camisetas

Possuem dois quadrinhos de preenchimento:

- Quantidade 1: primeiro quadrinho.
- Quantidade 2: primeiro e segundo quadrinhos.

Os tamanhos são registrados nas respectivas células.

### Demais EPIs

Os tamanhos são preenchidos nas colunas identificadas pelo cabeçalho do equipamento, respeitando a quantidade informada.

## Localização das colunas

O programa procura os cabeçalhos da planilha utilizando comparação normalizada de textos.

Isso permite localizar colunas mesmo quando existem diferenças de acentuação ou letras maiúsculas e minúsculas.

Quando não encontra determinados cabeçalhos, algumas configurações utilizam posições fixas de coluna como alternativa.

## Processo de execução

### 1. Configuração

O script define:

- Pasta de trabalho.
- Planilha Excel de entrada.
- Executável `pdftotext.exe`.
- Caminho da planilha de saída.

### 2. Validação dos arquivos

Antes de iniciar, verifica a existência da pasta, da planilha e do executável necessário.

### 3. Leitura dos PDFs

Todos os PDFs encontrados diretamente na pasta configurada são processados em ordem alfabética.

O conteúdo é convertido para TXT temporário, lido e removido ao final do processamento.

### 4. Identificação do funcionário

O sistema extrai os dados cadastrais e apresenta as informações identificadas no terminal.

### 5. Identificação dos EPIs

A tabela de equipamentos é analisada para localizar descrição, quantidade, tamanho e C.A.

### 6. Preenchimento do Excel

O Excel é aberto em segundo plano e os dados são inseridos na primeira planilha do arquivo.

A primeira ficha processada começa na linha 3, e cada PDF recebe uma nova linha sequencial.

### 7. Salvamento

O resultado é salvo em um novo arquivo Excel, mantendo o arquivo original separado.

## Instalação e requisitos

- Windows.
- PowerShell.
- Microsoft Excel instalado.
- Executável `pdftotext.exe`.
- PDFs com conteúdo textual extraível.

Não são necessárias bibliotecas externas de PowerShell para as operações utilizadas pelo script.

## Como executar

1. Coloque a planilha Excel na pasta configurada.
2. Coloque os PDFs dos funcionários na mesma pasta indicada no código.
3. Disponibilize o `pdftotext.exe` no caminho configurado.
4. Abra o PowerShell.
5. Execute:

```powershell
.\preencher_planilha_epis.ps1
```

Ao final, o programa apresenta a quantidade de funcionários processados, o arquivo gerado e as mensagens de execução.

## Arquivo gerado

O nome de saída configurado atualmente é:

```text
ENVIO DE EPIS - TESTE PREENCHIDO V19.xlsx
```

O arquivo é salvo no diretório principal configurado pelo script.

## Tratamento de erros

O sistema realiza verificações para:

- Pasta de trabalho inexistente.
- Planilha de entrada não encontrada.
- Executável `pdftotext.exe` ausente.
- Falha na conversão de PDF para TXT.
- Informações não identificadas.
- Cabeçalhos não encontrados na planilha.
- EPIs sem correspondência.
- Falhas durante a manipulação do Excel.

Ao finalizar, o script fecha o Excel e libera os objetos COM utilizados.

## Observações importantes

- O código utiliza a primeira planilha do arquivo Excel.
- O preenchimento começa na linha 3.
- Os PDFs são processados diretamente na pasta configurada, sem percorrer subpastas.
- A identificação dos dados depende da estrutura textual das fichas.
- PDFs digitalizados como imagem podem exigir OCR.
- A estrutura dos cabeçalhos e dos quadrinhos da planilha deve corresponder às regras implementadas.
- O arquivo de saída existente é removido antes do novo salvamento. Portanto, não utilize um caminho de saída que contenha um arquivo que precise ser preservado.
- O código possui uma posição fixa de coluna como alternativa para o SPUP Preto.

## Segurança e privacidade

As fichas de EPI podem conter informações pessoais, como CPF, matrícula e dados funcionais.

- Não publique fichas reais de funcionários.
- Não disponibilize planilhas internas no GitHub público.
- Utilize documentos fictícios para testes.
- Mantenha os arquivos corporativos em diretórios protegidos.

---

**Projeto:** Automação de Preenchimento de Planilha de EPIs

**Linguagem:** PowerShell

**Ferramentas:** Poppler e Microsoft Excel

**Objetivo:** Automatizar a extração de dados das fichas PDF e o preenchimento da planilha de controle de EPIs.

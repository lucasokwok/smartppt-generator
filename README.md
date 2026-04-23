# SmartPPT Generator

Aplicação desktop em Python para gerar apresentações PowerPoint repetitivas a partir de um template `.pptx` e uma planilha `.xlsx`.

## O que o projeto faz

- Mantém o slide 0 do template como capa fixa
- Usa o slide 1 como slide modelo/repetível
- Cria um novo slide para cada linha da planilha
- Substitui placeholders de texto no formato `{nome_coluna}`
- Insere imagens por linha usando marcadores técnicos no template
- Salva um novo arquivo `.pptx` final

## Estrutura do projeto

```text
SmartPPT Generator/
├─ app.py
├─ requirements.txt
├─ README.md
├─ config/
│  └─ settings.json
├─ examples/
│  ├─ template_exemplo.pptx
│  ├─ dados_exemplo.xlsx
│  └─ images/
│     └─ cidade_exemplo.png
├─ scripts/
│  └─ create_sample_assets.py
└─ src/
   └─ smartppt_generator/
      ├─ __init__.py
      ├─ bootstrap.py
      ├─ config.py
      ├─ excel_reader.py
      ├─ gui.py
      ├─ main.py
      ├─ models.py
      └─ pptx_generator.py
```

## Requisitos

- Python 3.11+ recomendado
- Windows, Linux ou macOS

## Instalação

```bash
python -m venv .venv
```

### Windows

```bash
.venv\Scripts\activate
pip install -r requirements.txt
```

### Linux/macOS

```bash
source .venv/bin/activate
pip install -r requirements.txt
```

## Como executar

```bash
python app.py
```

## Como usar a interface

1. Escolha o template PowerPoint
2. Escolha a planilha Excel
3. Opcionalmente escolha o arquivo final de saída
4. Clique em `Gerar PowerPoint`

Se o campo de template estiver vazio, confira o arquivo `config/settings.json`. Ele define o template padrão carregado automaticamente na abertura da aplicação.

## Como montar o template PowerPoint

O template precisa ter pelo menos 2 slides:

1. `Slide 0`: capa fixa
2. `Slide 1`: slide modelo que será repetido

Tudo o que estiver no slide modelo será copiado para cada linha do Excel, preservando o máximo possível de:

- layout
- textos
- imagens já existentes
- posição
- tamanho
- formas

### Placeholders de texto

Use placeholders no formato:

```text
{nome}
{cidade}
{produto}
```

Exemplo no slide modelo:

```text
Nome: {nome}
Cidade: {cidade}
```

Se a planilha tiver as colunas `nome` e `cidade`, cada slide gerado receberá os valores da linha correspondente.

Observação importante:

- Os nomes das colunas são tratados sem diferença entre maiúsculas e minúsculas
- Valores vazios viram string vazia
- Se uma coluna exigida pelo template não existir, o programa mostra erro claro e interrompe a geração

## Como configurar imagens por linha

A estratégia implementada usa o nome técnico da shape no PowerPoint, que é a abordagem mais confiável dentro das limitações reais do `python-pptx`.

### Regra

Crie uma shape reservada para imagem no slide modelo e renomeie essa shape no Painel de Seleção do PowerPoint com o padrão:

```text
IMAGE_nome_da_coluna
```

Exemplo:

```text
IMAGE_fotocidade
```

Se o Excel tiver a coluna `fotocidade`, o programa:

1. Localiza a shape chamada `IMAGE_fotocidade`
2. Usa sua posição e tamanho como moldura
3. Remove a shape placeholder
4. Insere a imagem da linha exatamente naquela área

### Regra da coluna Excel para imagem

A célula deve conter o caminho da imagem, por exemplo:

```text
C:\imagens\sao_paulo.png
```

Também pode usar caminho relativo ao projeto, por exemplo:

```text
examples/images/cidade_exemplo.png
```

### Comportamento visual da imagem

As imagens são ajustadas com recorte central para preencher a área reservada sem deformar o conteúdo original. Isso é mais robusto do que esticar a imagem livremente.

### Quando a imagem não existir

O comportamento atual é configurado em `config/settings.json`:

```json
{
  "image_missing_behavior": "error"
}
```

Opções:

- `error`: interrompe e mostra erro claro
- `skip`: remove o placeholder e segue sem imagem

## Como montar a planilha Excel

A primeira linha deve conter os nomes das colunas.

Exemplo:

| nome | cidade | fotocidade |
|------|--------|------------|
| João | São Paulo | examples/images/cidade_exemplo.png |
| Maria | Campinas | examples/images/cidade_exemplo.png |

## Exemplo prático do fluxo

Template:

- Slide 1: capa
- Slide 2: `Nome: {nome}` e `Cidade: {cidade}`

Planilha:

- `nome`, `cidade`
- João, São Paulo
- Maria, Campinas

Resultado:

- Slide 1: capa original
- Slide 2: João / São Paulo
- Slide 3: Maria / Campinas

## Configuração

Arquivo: `config/settings.json`

Exemplo:

```json
{
  "default_template": "examples/template_exemplo.pptx",
  "default_output_dir": "output",
  "image_placeholder_prefix": "IMAGE_",
  "image_missing_behavior": "error"
}
```

## Tratamento de erros já implementado

- template não encontrado
- planilha não encontrada
- planilha vazia
- colunas sem nome
- colunas duplicadas
- template com menos de 2 slides
- placeholders sem coluna correspondente
- imagem ausente
- falha ao abrir ou salvar o `.pptx`

## Observações técnicas

- O `python-pptx` não oferece uma duplicação simples e confiável de slides prontos
- Por isso, o projeto usa uma estratégia própria para duplicar o slide modelo e copiar seus relacionamentos internos
- Isso permite preservar melhor imagens, layout e elementos do slide repetível
- O slide modelo original é removido do resultado final para evitar duplicação indevida

## Evolução futura sugerida

- suportar múltiplos slides-modelo
- permitir seleção da aba da planilha
- adicionar logs em arquivo
- criar empacotamento em `.exe` com PyInstaller
- adicionar regras por placeholder
- suportar mais estratégias de ajuste de imagem

## Arquivos de exemplo

O projeto acompanha exemplos prontos:

- `examples/template_exemplo.pptx`
- `examples/dados_exemplo.xlsx`
- `examples/images/cidade_exemplo.png`

Se precisar recriá-los:

```bash
python scripts/create_sample_assets.py
```

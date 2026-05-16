# SALVE ABNT

Sistema leve em Python para aplicar uma base de formatacao ABNT em arquivos `.docx` usando apenas o CMD/terminal.

> Importante: as regras ABNT podem variar conforme instituicao, curso, orientador e edital. Este projeto e configuravel e nao promete formatacao 100% automatica para todos os documentos.

## O que o sistema faz

- Le arquivos `.docx` da pasta `entrada`.
- Cria uma copia do arquivo original na pasta `backup`.
- Gera um novo `.docx` formatado na pasta `saida`.
- Aplica margens, fonte, espacamento, recuo, alinhamento justificado e numeracao.
- Tenta identificar titulos e citacoes longas por estilo, texto em maiusculo/negrito ou marcador `[CITACAO]`.
- Permite editar configuracoes basicas pelo menu do terminal.

## Estrutura de pastas

```text
PROJETO SALVE ABNT/
|-- main.py
|-- config.json
|-- requirements.txt
|-- README.md
|-- entrada/
|-- saida/
`-- backup/
```

## Como instalar Python

1. Acesse [python.org/downloads](https://www.python.org/downloads/).
2. Baixe a versao mais recente do Python para Windows.
3. Durante a instalacao, marque a opcao **Add Python to PATH**.
4. Abra o CMD e confirme a instalacao:

```cmd
python --version
```

Se o comando nao funcionar, feche e abra o CMD novamente. Em alguns computadores, pode ser necessario usar `py --version`.

## Como instalar as dependencias

No CMD, entre na pasta do projeto:

```cmd
cd "D:\MIQUE\PROJETOS\PROJETO SALVE ABNT"
```

Instale as dependencias:

```cmd
pip install -r requirements.txt
```

Se `pip` nao for reconhecido, tente:

```cmd
python -m pip install -r requirements.txt
```

## Como colocar arquivos para formatar

Coloque os documentos `.docx` dentro da pasta:

```text
entrada
```

Exemplo:

```text
entrada\meu_trabalho.docx
```

Evite deixar o arquivo aberto no Word enquanto o sistema estiver rodando.

## Como rodar pelo CMD

Na pasta do projeto, execute:

```cmd
python main.py
```

O menu exibira as opcoes:

```text
1. Escolher arquivo da pasta entrada
2. Aplicar ABNT
3. Ver configuracoes
4. Editar configuracoes basicas
5. Sair
```

Depois de aplicar a formatacao:

- O backup sera salvo em `backup`.
- O arquivo formatado sera salvo em `saida`.

## Configuracao

As principais opcoes ficam em `config.json`:

```json
{
    "fonte": "Times New Roman",
    "fonte_tamanho_corpo": 12,
    "fonte_tamanho_especial": 10,
    "pagina_inicial_numeracao_visivel": 2,
    "alinhamento_titulos": "esquerda",
    "aplicar_citacoes_longas_automaticamente": true,
    "marcador_citacao": "[CITACAO]",
    "saida_sufixo": "_ABNT"
}
```

Tambem e possivel alterar configuracoes basicas pela opcao 4 do menu.

## Citacoes longas

O sistema tenta detectar citacoes longas de duas formas:

- Paragrafos iniciados com `[CITACAO]`.
- Paragrafos longos, com muitos caracteres ou muitas palavras, quando a deteccao automatica estiver ativada.

Para maior controle, use o marcador:

```text
[CITACAO] Texto da citacao longa aqui...
```

Ao formatar, o marcador permanece no texto para respeitar a regra de nao alterar
conteudo textual. O paragrafo recebe:

- Fonte tamanho 10.
- Espacamento simples.
- Recuo esquerdo de 4 cm.
- Sem recuo de primeira linha.

## Limitacoes

- A ABNT pode variar por instituicao; revise o resultado final.
- A deteccao automatica de titulos e citacoes e heuristica, portanto pode errar em documentos muito diferentes.
- A numeracao de paginas em `.docx` depende de campos do Word; em documentos complexos pode exigir ajuste manual.
- O sistema nao altera conteudo textual. Marcadores como `[CITACAO]` continuam no documento.
- Imagens, sumarios automaticos, notas complexas, estilos personalizados e anexos podem precisar de revisao manual.
- Arquivos abertos no Word podem impedir o salvamento.

## Git

Para criar um repositorio local manualmente:

```cmd
git init
git add .
git commit -m "Cria formatador ABNT em Python"
```

Para enviar ao GitHub, crie um repositorio vazio no GitHub e depois rode:

```cmd
git remote add origin URL_DO_REPOSITORIO
git branch -M main
git push -u origin main
```

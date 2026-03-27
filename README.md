# Catia-GSD-for-Windows-11

Um script em Python que automatiza a criação de geometrias no **CATIA V5** (módulo Generative Shape Design - GSD) a partir de arquivos CSV ou TXT. O script lê coordenadas e palavras-chave para desenhar Pontos, Splines e Superfícies (Lofts) de forma rápida e automatizada, utilizando a API COM do Windows.

## 📋 Pré-requisitos

Para rodar este projeto, você precisará de:

* **Sistema Operacional:** Windows (testado no Windows 11).
* **Software:** CATIA V5 instalado na máquina.
* **Linguagem:** Python 3.x.
* **Bibliotecas Python:** `pywin32` (para comunicação com o CATIA via `win32com`).

Você pode instalar a dependência necessária executando:
```bash
pip install pywin32
```

## 🐍 Como instalar o Python (Windows)

Se você ainda não possui o Python instalado, siga os passos abaixo para preparar o seu ambiente:

1. Acesse o site oficial do Python: [python.org/downloads](https://www.python.org/downloads/).
2. Clique no botão amarelo para baixar a versão mais recente para Windows.
3. Abra o arquivo executável (`.exe`) que foi baixado.
4. **Passo crucial:** Na primeira tela do instalador, certifique-se de **marcar a caixa de seleção "Add python.exe to PATH"** (Adicionar Python ao PATH). Isso é fundamental para que o script funcione pelo Prompt de Comando.
5. Clique em **"Install Now"** (Instalar Agora) e aguarde o fim do processo.
6. Para confirmar se a instalação foi um sucesso, abra o Prompt de Comando (CMD) ou PowerShell e digite:
   ```bash
   python --version
   ```
   *Se a versão do Python aparecer na tela, seu ambiente está pronto!*

## 🚀 Como usar

O script é executado via linha de comando (Prompt de Comando, PowerShell ou terminal da sua IDE). Ele exige dois argumentos: o caminho para o arquivo de dados e o modo de operação.

```bash
python triste_catia_gsd.py <caminho_do_arquivo.csv> <modo>
```

### Modos de Operação (`<modo>`)

O script possui 3 modos de execução, dependendo de qual nível de geometria você deseja gerar:

* `1` **(Apenas Pontos):** Lê as coordenadas e plota os pontos 3D no CATIA.
* `2` **(Pontos + Splines):** Plota os pontos e os conecta gerando curvas (*Splines*). Requer o uso das tags `StartCurve` e `EndCurve` no arquivo de entrada.
* `3` **(Pontos + Splines + Loft):** Gera pontos, cria as splines e aplica uma superfície (*Loft*) entre elas. Requer as tags `StartLoft`, `EndLoft`, além das tags de curva.

## 📄 Formato do Arquivo de Entrada

O arquivo de entrada deve ser um arquivo de texto simples (como `.csv` ou `.txt`). O delimitador das coordenadas pode ser ponto e vírgula (`;`) ou vírgula (`,`), e o script aceita separadores decimais em ambos os formatos.

O arquivo utiliza **palavras-chave** (tags) para orientar o script sobre o que deve ser desenhado.

### Palavras-chave suportadas:
* `StartCurve` / `EndCurve`: Delimita o início e o fim de um conjunto de coordenadas que formarão uma Spline.
* `StartLoft` / `EndLoft`: Delimita o início e o fim de um grupo de Splines que formarão uma superfície Loft.
* `StartCoord` / `EndCoord`: Delimita um bloco de coordenadas.
* `End`: Sinaliza o fim da leitura dos dados.

### Exemplo de Arquivo de Entrada (Modo 3 - Loft):

```text
StartLoft
StartCurve
x; y; z
0; 0; 0
10; 5; 0
20; 0; 0
EndCurve
StartCurve
0; 0; 10
10; 8; 10
20; 0; 10
EndCurve
EndLoft
End
```

## ⚙️ Como funciona o código

1.  **Conexão com o CATIA:** O script utiliza o `win32com.client.GetObject` ou `Dispatch` para localizar uma instância ativa do CATIA V5. Se não houver um documento aberto, ele criará automaticamente um novo `Part`.
2.  **Organização:** Todas as geometrias geradas são agrupadas de forma limpa dentro de um Geometrical Set (*Hybrid Body*) chamado `GeometryFromExcel`.
3.  **Processamento:** O loop de leitura ignora linhas vazias, trata eventuais erros de conversão e respeita limites de segurança (ex: máximo de 500 pontos por spline e 50 splines por loft) para não travar o software. Ao final da execução, o script realiza um `Update` automático na árvore do CATIA.

## ⚠️ Observações

* O Script só funcionará em planilhas do tipo .CSV por motivos de codificação de UTF-8.
* É altamente recomendável abrir o CATIA V5 **antes** de rodar o script para garantir que a conexão COM ocorra de forma fluida.
* Se for desenhar splines (modo 2 ou 3), certifique-se de que há pelo menos 2 pontos definidos entre `StartCurve` e `EndCurve`, caso contrário a curva será ignorada.

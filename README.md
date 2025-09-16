# Conversor e Mesclador de Apresentações PowerPoint para PDF

Este repositório contém um script em Python que automatiza duas tarefas
comuns ao trabalhar com apresentações do PowerPoint:

## Funcionalidades

-   **Conversão em lote para PDF** -- O script percorre um diretório e
    converte todos os arquivos com extensões `.ppt` ou `.pptx` para o
    formato PDF usando a interface de linha de comando do LibreOffice.\
    O LibreOffice permite realizar esta conversão sem abrir a interface
    gráfica por meio do comando:

    ``` bash
    soffice --headless --convert-to pdf --outdir <diretório>
    ```

-   **Mesclagem de PDFs** -- Após a conversão, todos os PDFs gerados são
    combinados em um único documento chamado `Todos.pdf` usando a
    biblioteca **PyPDF2**.\
    A API da biblioteca sugere instanciar um `PdfWriter`, chamar
    `append()` para cada PDF e por fim `write()` para gravar o arquivo
    de saída.

## Requisitos

-   Python 3\
-   LibreOffice instalado e acessível via linha de comando.
    -   Em sistemas **Linux**, o executável é geralmente `libreoffice`\
    -   Em **Windows**, costuma ser `soffice.exe`.\
        O script detecta automaticamente qual comando está disponível e
        usa o primeiro que encontrar.\
-   Biblioteca **PyPDF2** para mesclagem dos arquivos PDF. Caso não
    esteja instalada, o script tenta instalá-la automaticamente via
    `pip`.

## Como funciona

Ao executar o script (`python converter_arquivos.py`), o usuário informa
interativamente:

1.  O caminho do diretório onde estão os arquivos `.ppt` e `.pptx` a
    serem convertidos;\
2.  Um caminho de saída para salvar os PDFs e o arquivo final. Se nada
    for informado, os PDFs serão gravados em uma subpasta `pdfs` dentro
    do diretório de entrada.

### Passos internos

1.  Procura todos os arquivos de apresentação no diretório informado;\
2.  Para cada arquivo, invoca o LibreOffice em modo headless para
    converter para PDF.
    -   Parâmetros usados: `--headless` e `--convert-to pdf --outdir`\
3.  Após gerar todos os PDFs, utiliza `PdfWriter` do **PyPDF2** para
    adicionar cada PDF e gravar o resultado final em um arquivo
    denominado `Todos.pdf`.

## Uso rápido

``` bash
python converter_arquivos.py
```

### Exemplo de sessão interativa

``` text
Digite o caminho da pasta com os arquivos .ppt/.pptx: C:\Users\Usuario\Apresentacoes
Digite o caminho para salvar os PDFs (pressione Enter para usar uma subpasta 'pdfs'):
Convertendo arquivos PowerPoint de 'C:\Users\Usuario\Apresentacoes' para PDF...
Mesclando 3 arquivos PDF em 'C:\Users\Usuario\Apresentacoes\pdfs\Todos.pdf'...
Arquivo final 'C:\Users\Usuario\Apresentacoes\pdfs\Todos.pdf' criado com sucesso.
```

## Observações

-   Certifique-se de que nenhuma instância do LibreOffice esteja em
    execução antes de iniciar a conversão para evitar conflitos;\
-   A mesclagem dos PDFs é feita em ordem alfabética dos arquivos;\
-   O script assume que o usuário possui permissões de leitura e escrita
    nos diretórios informados;\
-   É possível personalizar o script para ler argumentos de linha de
    comando em vez de interagir via `input()`, caso deseje automatizar o
    processo em outras rotinas.

## Licença

Este projeto é disponibilizado sem licença explícita.\
Sinta-se à vontade para utilizá-lo e modificá-lo conforme necessário.

"""
converter_arquivos.py
=======================

Este script em Python automatiza a conversão de todos os arquivos de
apresentação PowerPoint (extensões ``.ppt`` e ``.pptx``) dentro de um
diretório para o formato PDF utilizando a interface de linha de comando
do LibreOffice e, em seguida, mescla todos os PDFs resultantes em um
único arquivo denominado ``Todos.pdf``.

O LibreOffice oferece uma opção de conversão de arquivos pela CLI. A
documentação indica que o comando básico para converter arquivos para
PDF é ``libreoffice --headless --convert‑to pdf --outdir <diretório> <arquivo>``:

* ``--headless`` executa o LibreOffice em modo sem interface gráfica,
  permitindo a sua utilização por scripts【834712893640997†L79-L95】.
* ``--convert‑to pdf`` define o formato de saída como PDF【834712893640997†L79-L95】.
* ``--outdir`` define o diretório de destino para o arquivo convertido【834712893640997†L79-L95】.

Em sistemas Windows o executável do LibreOffice se chama geralmente
``soffice.exe``. O script detecta automaticamente se ``libreoffice`` ou
``soffice`` estão disponíveis no ``PATH`` e utiliza o primeiro que encontrar.

Para mesclar múltiplos PDFs em um único documento, utilizamos a
biblioteca ``PyPDF2``. A documentação da biblioteca demonstra que
podemos criar uma instância de ``PdfWriter``, adicionar cada PDF
individual com o método ``append`` e gravar o resultado final usando
``write``【588057026874216†L74-L87】.

Requisitos
----------
1. **LibreOffice**: deve estar instalado no sistema e disponível na
   variável de ambiente PATH como ``libreoffice``. O LibreOffice é
   utilizado para converter os arquivos ``.ppt``/``.pptx`` para PDF.
2. **PyPDF2**: biblioteca Python para manipulação de PDFs. É instalada
   automaticamente pelo script caso não esteja disponível.

Uso
----
Ao executar o script diretamente via ``python converter_arquivos.py``
ele pedirá ao usuário, de forma interativa, o caminho do diretório onde
estão os arquivos PowerPoint a serem convertidos. Em seguida, o
usuário poderá informar um caminho para salvar os PDFs gerados e o
arquivo final; se nenhum caminho for informado, uma subpasta ``pdfs``
será criada dentro do diretório de entrada. O script então converterá
todas as apresentações para PDF e mesclará os PDFs em ``Todos.pdf``.

Exemplo de execução:

```
$ python converter_arquivos.py
Digite o caminho da pasta com os arquivos .ppt/.pptx: /home/usuario/presentacoes
Digite o caminho para salvar os PDFs (pressione Enter para usar uma subpasta 'pdfs'): 
```

Neste exemplo, os PDFs e o arquivo ``Todos.pdf`` serão criados em
``/home/usuario/presentacoes/pdfs``.
"""

import os
import subprocess
import sys
import shutil
from typing import List


def _descobrir_comando_libreoffice() -> str:
    """Descobre o nome do executável do LibreOffice disponível no sistema.

    No Linux geralmente o comando se chama ``libreoffice``; já no
    Windows ele costuma ser ``soffice``. Esta função procura por
    ambos no ``PATH`` do usuário usando ``shutil.which`` e retorna o
    primeiro encontrado. Caso nenhum executável seja encontrado,
    lança uma exceção.

    Returns:
        O nome do executável (``libreoffice`` ou ``soffice``).

    Raises:
        RuntimeError: se nenhum executável compatível for encontrado.
    """
    for cmd in ("libreoffice", "soffice"):
        if shutil.which(cmd):
            return cmd
    raise RuntimeError(
        "Executável do LibreOffice não encontrado no PATH. Instale o LibreOffice "
        "ou adicione 'libreoffice' ou 'soffice' às variáveis de ambiente."
    )


def converter_ppt_para_pdf(diretorio_entrada: str, diretorio_saida: str) -> List[str]:
    """Converte todos os arquivos PPT/PPTX de um diretório para PDF.

    Percorre ``diretorio_entrada`` em busca de arquivos com extensões
    ``.ppt`` ou ``.pptx`` (maiúsculas e minúsculas) e converte cada
    arquivo em um PDF usando o LibreOffice. Os PDFs resultantes são
    armazenados em ``diretorio_saida``. Retorna uma lista com os
    caminhos completos dos PDFs gerados.

    Args:
        diretorio_entrada: Diretório contendo os arquivos de apresentação.
        diretorio_saida: Diretório onde os PDFs serão salvos.

    Returns:
        Lista de caminhos dos PDFs convertidos.

    Raises:
        RuntimeError: Se a conversão de algum arquivo falhar.
    """
    # Garante que o diretório de saída exista
    os.makedirs(diretorio_saida, exist_ok=True)

    arquivos = os.listdir(diretorio_entrada)
    ppt_files = [f for f in arquivos if f.lower().endswith(('.ppt', '.pptx'))]
    pdf_paths: List[str] = []

    # Descobre o executável do LibreOffice (libreoffice ou soffice)
    libre_cmd = _descobrir_comando_libreoffice()

    for ppt in sorted(ppt_files):  # ordena para ter ordem alfabética
        caminho_ppt = os.path.join(diretorio_entrada, ppt)
        # Constrói o comando do LibreOffice
        comando = [
            libre_cmd,
            '--headless',
            '--convert-to', 'pdf',
            '--outdir', diretorio_saida,
            caminho_ppt
        ]
        # Executa o comando e verifica se houve erro
        try:
            subprocess.run(comando, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        except subprocess.CalledProcessError as exc:
            raise RuntimeError(f"Falha ao converter '{caminho_ppt}' para PDF: {exc.stderr.decode(errors='ignore')}")
        # Determina o nome do PDF gerado (mesmo nome base com extensão .pdf)
        nome_base = os.path.splitext(os.path.basename(ppt))[0]
        pdf_path = os.path.join(diretorio_saida, f"{nome_base}.pdf")
        # Verifica se o arquivo PDF foi criado
        if not os.path.exists(pdf_path):
            raise RuntimeError(f"O PDF esperado '{pdf_path}' não foi encontrado após a conversão de '{caminho_ppt}'.")
        pdf_paths.append(pdf_path)

    return pdf_paths


def mesclar_pdfs(lista_pdfs: List[str], pdf_final: str) -> None:
    """Mescla uma lista de PDFs em um único arquivo.

    Utiliza a biblioteca PyPDF2 para concatenar os PDFs fornecidos. Se
    ``PyPDF2`` não estiver instalado, o script tenta instalá-la
    automaticamente via pip.

    Args:
        lista_pdfs: Lista ordenada de caminhos para arquivos PDF a serem mesclados.
        pdf_final: Caminho do arquivo PDF final a ser criado.

    Raises:
        RuntimeError: Se a instalação da biblioteca ou a mesclagem falharem.
    """
    # Tenta importar PdfWriter. Se falhar, tenta instalar a biblioteca.
    try:
        from PyPDF2 import PdfWriter  # type: ignore
    except ImportError:
        # Faz instalação via pip
        print("PyPDF2 não encontrado. Instalando dependência via pip...", file=sys.stderr)
        try:
            subprocess.run([sys.executable, '-m', 'pip', 'install', 'PyPDF2'], check=True)
        except subprocess.CalledProcessError as exc:
            raise RuntimeError(f"Falha ao instalar PyPDF2: {exc}")
        # Tenta importar novamente
        try:
            from PyPDF2 import PdfWriter  # type: ignore
        except ImportError as exc:
            raise RuntimeError("Não foi possível importar PyPDF2 mesmo após instalação") from exc

    # Inicializa escritor de PDF
    pdf_writer = PdfWriter()

    for pdf_path in lista_pdfs:
        # Adiciona o PDF ao escritor
        try:
            pdf_writer.append(pdf_path)
        except Exception as exc:
            raise RuntimeError(f"Erro ao adicionar '{pdf_path}' ao PDF final: {exc}")

    # Grava o PDF final no disco
    try:
        with open(pdf_final, 'wb') as f_out:
            pdf_writer.write(f_out)
    except Exception as exc:
        raise RuntimeError(f"Falha ao escrever o arquivo PDF final '{pdf_final}': {exc}")


def main() -> None:
    """
    Ponto de entrada interativo.

    Ao executar o script diretamente, será solicitado ao usuário que
    informe o caminho da pasta contendo os arquivos PowerPoint e, em
    seguida, opcionalmente, o diretório onde os PDFs devem ser
    salvos. Caso o usuário não forneça o diretório de saída, o script
    criará uma subpasta ``pdfs`` dentro da pasta informada.
    """
    # Solicita ao usuário o diretório de entrada
    dir_entrada = input(
        "Digite o caminho da pasta com os arquivos .ppt/.pptx: "
    ).strip()
    if not dir_entrada:
        print("Nenhum diretório informado. Encerrando.")
        return
    dir_entrada = os.path.abspath(dir_entrada)

    # Pergunta onde salvar os PDFs e o arquivo final
    dir_saida_input = input(
        "Digite o caminho para salvar os PDFs (pressione Enter para usar uma subpasta 'pdfs'): "
    ).strip()
    dir_saida = os.path.abspath(dir_saida_input) if dir_saida_input else os.path.join(dir_entrada, 'pdfs')

    print(f"Convertendo arquivos PowerPoint de '{dir_entrada}' para PDF...")
    try:
        pdfs_criados = converter_ppt_para_pdf(dir_entrada, dir_saida)
    except RuntimeError as err:
        print(err)
        return

    if not pdfs_criados:
        print("Nenhum arquivo .ppt ou .pptx encontrado para conversão.")
        return

    # Ordena a lista de PDFs para manter a consistência de ordem
    pdfs_criados = sorted(pdfs_criados)
    pdf_final = os.path.join(dir_saida, 'Todos.pdf')
    print(f"Mesclando {len(pdfs_criados)} arquivos PDF em '{pdf_final}'...")
    try:
        mesclar_pdfs(pdfs_criados, pdf_final)
    except RuntimeError as err:
        print(err)
        return
    print(f"Arquivo final '{pdf_final}' criado com sucesso.")


if __name__ == '__main__':
    main()

# Organizador de Imagens e Vídeos

![Janela do programa](captura.png)

Programa para Windows que organiza fotografias, vídeos e ficheiros `.THM` de uma pasta por **ano** e **mês**, usando a data real em que foram capturados.

Funciona no Windows 10 e 11 com o Windows PowerShell 5.1, que já vem incluído. Não é preciso instalar nada.

## Funcionalidades

- Interface gráfica simples, aberta através de `organizar_fotos.bat`
- **Modo de simulação**: mostra o que seria feito sem alterar nada
- Lê a data de captura dos metadados com o [ExifTool](https://exiftool.org) (opcional) ou, em alternativa, a data válida existente no nome do ficheiro
- Nunca usa a data de modificação do ficheiro
- Cria pastas no formato `AAAA\MM - NomeDoMês` (por exemplo `2024\01 - Janeiro`)
- Renomeia os ficheiros para `AAAAMMDD.extensão`, com `(1)`, `(2)`... quando há repetições
- Move duplicados exatos (SHA-256) para a pasta `Duplicados_Exatos`, sem apagar nada
- Corrige nomes antigos de pastas de meses (`06`, `6`, `06 - junho`, `06_Junho`)
- Gera um relatório completo na pasta `Relatorios`

## Como utilizar

1. Descarrega os ficheiros deste repositório (**Code → Download ZIP**) e extrai **todo** o conteúdo para uma pasta, por exemplo `C:\Organizador`. Não executes o `.bat` de dentro do ZIP.
2. (Recomendado) Coloca o ExifTool junto ao programa. Ver a secção seguinte.
3. Faz duplo clique em `organizar_fotos.bat`.
4. Clica em **Escolher pasta...** e seleciona a pasta principal (por exemplo `D:\Imagens e Videos`). Não escolhas a raiz do disco.
5. Executa primeiro com o **Modo de simulação** ligado e lê o registo.
6. Quando estiver tudo certo, desliga a simulação e clica em **Iniciar organização**.

Se o Windows mostrar um aviso de segurança ao extrair o ZIP, clica com o botão direito no ZIP, escolhe **Propriedades** e depois **Desbloquear**, antes de extrair.

## ExifTool (opcional, recomendado)

1. Vai a <https://exiftool.org> e descarrega a versão **Windows Executable**.
2. Extrai o ZIP. Vais obter `exiftool(-k).exe` e a pasta `exiftool_files`.
3. Muda o nome de `exiftool(-k).exe` para `exiftool.exe`.
4. Coloca `exiftool.exe` **e** a pasta `exiftool_files` na mesma pasta do `organizar_fotos.ps1` (ou numa subpasta chamada `exiftool`).

Sem o ExifTool, o programa só usa as datas válidas que existam nos nomes dos ficheiros. Os restantes ficam onde estão.

## Como a data é decidida

1. Data de captura nos metadados
2. Data válida no nome do ficheiro (por exemplo `20241101`, `2024-11-01`, `01-11-2024`)
3. Sem data válida: o ficheiro fica onde está e não é renomeado, e aparece no relatório

## Segurança

- Só trabalha dentro da pasta escolhida e respetivas subpastas
- Nada é apagado nem substituído
- Erros num ficheiro são registados e o trabalho continua nos restantes
- Pode ser executado várias vezes sem criar pastas duplicadas

A documentação completa está em [`LEIA-ME.txt`](LEIA-ME.txt).

## Requisitos

- Windows 10 ou 11
- Windows PowerShell 5.1 (incluído no Windows)
- ExifTool (opcional)

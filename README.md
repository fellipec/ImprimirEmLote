IMPRIMIR DOCX E PDF - WINDOWS 11
================================

INSTALACAO / ATUALIZACAO
1. Extraia todos os arquivos desta pasta.
2. Execute Instalar.cmd. Ele instala/atualiza as duas opcoes na pasta
   "Enviar para" do seu usuario.
3. No Explorador, selecione um ou mais arquivos e use:
   Botao direito > Mostrar mais opcoes > Enviar para.

OPCOES
- Imprimir DOCX: usa o Microsoft Word desktop (automacao COM).
- Imprimir PDF: usa o SumatraPDF, mesmo que Edge ou Acrobat sejam os
  aplicativos padrao para PDF.

IMPRESSAO DE PDF
- Envia os arquivos para a impressora padrao do Windows.
- Usa os parametros de linha de comando do SumatraPDF: impressao silenciosa
  e encerramento do processo ao concluir o comando.
- O script procura o SumatraPDF no PATH, em pastas comuns e no Registro.
- Cada PDF e processado individualmente, em sequencia.

IMPORTANTE
- Requer Microsoft Word desktop para DOCX e SumatraPDF instalado para PDF.
- Teste primeiro com dois ou tres arquivos.
- Confira a impressora padrao e as preferencias de papel/frente e verso.
- O SumatraPDF pode retornar antes de a impressora fisica terminar de imprimir;
  a fila do Windows continua responsavel pelo trabalho.
- O script nao altera o aplicativo padrao para abrir PDFs.

DESINSTALACAO
Execute Desinstalar.cmd. Isso remove somente os quatro arquivos copiados para
a pasta "Enviar para" do seu usuario.

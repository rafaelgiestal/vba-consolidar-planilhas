# Consolidar Planilhas de uma Pasta (VBA)

Recebe todo mês uma planilha de cada loja, filial ou vendedor e perde tempo copiando e colando? Esta macro abre todos os arquivos de uma pasta e junta os dados numa aba só.

## O que faz

- Você escolhe a pasta e, se quiser, o nome da aba a ler em cada arquivo.
- Lê arquivos `.xlsx`, `.xlsm`, `.xls` e `.csv`.
- Copia o cabeçalho uma vez e os dados de todos os arquivos, um embaixo do outro.
- Cria uma coluna **Arquivo de origem** para você saber de onde veio cada linha.
- Pula arquivos vazios e arquivos temporários do Excel (`~$`).
- Não altera nenhum arquivo original: todos são abertos só para leitura.

## Como instalar a macro

1. Baixe o arquivo `.bas` deste repositório.
2. No Excel, aperte **Alt + F11** para abrir o editor do VBA.
3. Menu **Arquivo > Importar arquivo** e escolha o `.bas`.
4. Feche o editor, aperte **Alt + F8**, escolha a macro e clique em **Executar**.

Para usar sempre, salve a planilha como **Pasta de Trabalho Habilitada para Macro (.xlsm)** ou importe o módulo na sua *Pasta de Macros Pessoal*.

## Testando

A pasta `exemplo` tem três planilhas de vendas de lojas. Baixe a pasta, rode a macro e aponte para ela.

## Observação

Os arquivos precisam ter as colunas na mesma ordem. Se cada um vier de um jeito, primeiro padronize o modelo.

## Licença

MIT. Pode usar, copiar e adaptar à vontade, inclusive em trabalho comercial.

---

Feito por **Rafael Maciel**, analista de dados. Se isso te ajudou, deixa uma ⭐ no repositório. Precisa de uma versão sob medida? Me chama no [LinkedIn](https://www.linkedin.com/in/rafaelmaciel-dados/).

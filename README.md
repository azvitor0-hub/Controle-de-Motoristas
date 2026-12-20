# Controle de Motoristas

Suplemento experimental para Excel Web.

## Regra
Nas abas `Entrada NF` e `Saída NF`, monitora `H3:H1455`. Quando o status fica `Adentrou`, grava `X` na célula correspondente de `I3:I1455`, apenas se ela estiver vazia. O X permanece mesmo se o status mudar depois.

## Publicação no GitHub Pages
1. Extraia o ZIP.
2. Envie o conteúdo da pasta `Controle-de-Motoristas` para a raiz do repositório, substituindo os arquivos existentes e mantendo a pasta `assets`.
3. Em Settings > Pages, publique `main` e `/ (root)`.
4. Aguarde o GitHub Pages atualizar.
5. No Excel Web, carregue `manifest.xml` como suplemento.

## Observações
Este projeto é experimental. Teste primeiro em uma cópia da pasta de trabalho. O início automático e a execução com o painel oculto dependem do suporte do Excel Web e das políticas do Microsoft 365 da organização. O suplemento precisa estar instalado e habilitado no ambiente em que será usado.

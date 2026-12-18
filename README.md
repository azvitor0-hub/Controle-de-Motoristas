# Controle de Motoristas

Suplemento experimental para Excel Web.

## O que faz
- Monitora a planilha `Entrada NF`.
- Quando uma célula em `H3:H1455` passa a conter `Adentrou`, grava `X` na mesma linha de `I3:I1455`, desde que a célula I esteja vazia.
- Não apaga o X quando o status muda.
- Usa Shared Runtime para permitir ocultar o painel após ativação.

## Arquivos
- `manifest.xml`: manifesto do suplemento.
- `taskpane.html`, `taskpane.css`, `taskpane.js`: interface e lógica.
- `assets/`: ícones.

## Publicação
1. Envie todos os arquivos e a pasta `assets` para a raiz deste repositório GitHub.
2. Em Settings > Pages, publique a branch `main`, pasta `/ (root)`.
3. Aguarde o GitHub Pages publicar o site.
4. Confira se `https://azvitor0-hub.github.io/Controle-de-Motoristas/taskpane.html` abre.
5. No Excel Web, use Inserir > Suplementos > Mais suplementos > Carregar meu suplemento (se a organização permitir) e selecione `manifest.xml`.

## Primeira ativação
1. Abra o painel do suplemento.
2. Clique em "Ativar início automático e ocultar painel".
3. Salve a pasta de trabalho.
4. Feche e reabra o arquivo para testar o início automático.

## Observações importantes
- Projeto inicial de teste; valide em uma cópia da pasta de trabalho antes de usar em produção.
- O início automático e a execução com o painel oculto dependem do suporte do Excel Web e das políticas do Microsoft 365 da organização.
- A instalação do suplemento nos outros computadores/usuários não é automática só por publicar no GitHub Pages. Cada usuário precisa instalar ou o administrador precisa distribuir.
- O intervalo monitorado está fixado em H3:H1455 e I3:I1455.

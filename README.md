# Controle de Motoristas

Suplemento para Excel Web que monitora as abas `Entrada NF` e `Saída NF`.

## Regras de status
- Coluna I: Status.
- Quando I recebe `Entrou`, grava `X` permanentemente na coluna J.
- Quando I recebe `Finalizado`, grava `X` permanentemente na coluna K.

## Banco de motoristas
A aba `Banco de Motoristas` deve ter os cabeçalhos na linha 1:

`CNH | Motorista | Placa | Reboque | Empresa`

Nas abas `Entrada NF` e `Saída NF`, os dados do motorista ficam em L:P:

`CNH | Motorista | Placa | Reboque | Empresa`

Ao informar uma CNH já cadastrada, o suplemento preenche os dados correspondentes. Para uma CNH nova, o usuário preenche os campos manualmente; quando todos estiverem preenchidos, o cadastro é salvo automaticamente no banco. Alterações completas nos dados de um motorista existente atualizam o cadastro no banco.

## Limites e execução
- Linhas monitoradas nas abas operacionais: 3 a 1455.
- Linhas consultadas no banco: 2 a 5000.
- O monitoramento depende de o runtime do suplemento estar ativo no Excel.

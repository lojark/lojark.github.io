# Loja Br Serv PVE

Loja com catálogo, agendamento de entrega e pagamento Pix.

- `index.html`: a loja. No topo do script ficam a chave Pix, o WhatsApp, o endereço da agenda (Apps Script), os horários e os dias de atendimento.
- `img/`: fotos dos produtos.
- `agenda-apps-script.gs`: código da planilha Google que guarda pedidos e horários.
- `planilha/codigo-planilha.gs`: versão 3 do código da planilha (vai no lugar do arquivo "Novo script.gs"; o "Site ark.gs" continua).

Ao mudar preço, nome ou item na loja, mude também a aba "Preços" da planilha: o total cobrado é o dela. O pedido mínimo fica em `PEDIDO_MIN` (index.html) e `PEDIDO_MINIMO` (código da planilha).

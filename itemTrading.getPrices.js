/**

Busca os preços de todos os itens do War Era e os dispõe na planilha.
Esta função pode ser vinculada a um botão, aí tu cria um botão em desenhar -> tranferir script e coloca "atualizarPrecosItensWarEra"
*/
function atualizarPrecosItensWarEra() {
var url = 'https://api2.warera.io/trpc/itemTrading.getPrices';
//requisição
var options = {
'method': 'post',
'contentType': 'application/json',
'headers': {
 "X-API-Key":'sua key'
},
'muteHttpExceptions': true
};

try {
// Fazer a requisição à API
var response = UrlFetchApp.fetch(url, options);
var data = JSON.parse(response.getContentText());

// Acessar a planilha ativa
var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

// Limpar
sheet.getRange('A2:B100').clearContent();

// Escrever os cabeçalhos
sheet.getRange('A1').setValue('Item');
sheet.getRange('B1').setValue('Preço (GOLD)');

// Preparar a tabela com os preços
var linha = 2;
var quantidadeItens = 0;

// Mapeamento chave/valor
var nomesItens = {
  cookedFish: 'Peixe Cozido',
  heavyAmmo: 'Munição Pesada',
  steel: 'Aço',
  bread: 'Pão',
  grain: 'Grãos',
  limestone: 'Calcário',
  coca: 'Folha de Coca',
  concrete: 'Concreto',
  oil: 'Óleo',
  case1: 'Caixa 1',
  lightAmmo: 'Munição Leve',
  steak: 'Bife',
  livestock: 'Gado',
  cocain: 'Cocaína',
  lead: 'Chumbo',
  fish: 'Peixe',
  petroleum: 'Petróleo',
  ammo: 'Munição',
  iron: 'Ferro',
  scraps: 'Sucata',
  case2: 'Caixa 2'
};

let obj =  data.result.data
// Percorrer todos os itens retornados pela API
for (var itemCode in obj) {

    var nomeItem = nomesItens[itemCode] || itemCode;
    var preco = obj[itemCode];
    sheet.getRange(linha, 1).setValue(nomeItem);
    sheet.getRange(linha, 2).setValue(preco);
    
    // Formatar a célula do preço como BTC
    sheet.getRange(linha, 2).setNumberFormat('#,##0.00');
    
    linha++;
    quantidadeItens++;
  
}

// Adicionar um cabeçalho na planilha com a data da última atualização
sheet.getRange('D1').setValue('Última atualização:');
sheet.getRange('D2').setValue(new Date().toLocaleString());

// Mostrar uma mensagem de confirmação
SpreadsheetApp.getActiveSpreadsheet().toast(
  quantidadeItens + ' itens atualizados com sucesso!',
  'War Era API',
  5
);
} catch (error) {

Logger.log('Erro: ' + error.toString());
}
}

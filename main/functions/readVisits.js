import ExcelJS from 'exceljs';
// import AppError from '@shared/errors/AppError';

const workbook = new ExcelJS.Workbook();
const sheetName = 'Flowchart';

function getIntervaloUnidade(value) {
  switch (String(value).toLowerCase()) {
    case 'dias':
      return 1;
    case 'semanas':
      return 2;
    default:
      return null;
  }
}

function getIntervaloReferencia(value) {
  switch (String(value).toLowerCase()) {
    case 'inclusão':
      return 1;
    case 'randomização':
      return 2;
    case 'fim do tratamento':
      return 3;
    case 'visita':
      return 4;
    case 'por demanda':
      return 5;
    default:
      return null;
  }
}

function readValue(cellValue) {
  if (cellValue && typeof cellValue === 'object' && cellValue.richText) {
    const richTextValue = cellValue.richText.map(part => part.text).join('');
    return richTextValue;
  }
  return cellValue;
}

async function readVisits(file) {
  const rows = [];

  try {
    await workbook.xlsx.readFile(file);
    const worksheet = workbook.getWorksheet(sheetName);

    const nome_visita = worksheet.getRow(1).values;
    const intervalo = worksheet.getRow(3).values;
    const intervalo_unidade = worksheet.getRow(4).values;
    const intervalo_referencia = worksheet.getRow(5).values;
    const referencia_visita = worksheet.getRow(6).values;
    const janela_menos = worksheet.getRow(7).values;
    const janela_mais = worksheet.getRow(8).values;
    const valor = worksheet.getRow(9).values;

    for (let index = 8; index < nome_visita.length; index += 1) {
      rows.push({
        nome_visita: readValue(nome_visita[index]) || null,
        intervalo: intervalo[index] || null,
        intervalo_unidade: getIntervaloUnidade(intervalo_unidade[index]),
        intervalo_referencia: getIntervaloReferencia(
          intervalo_referencia[index],
        ),
        referencia_visita: referencia_visita[index] || null,
        janela_dias_menos: janela_menos[index] || null,
        janela_dias_mais: janela_mais[index] || null,
        valor: valor[index] || null,
      });
    }
  } catch (error) {
    // throw new AppError('Erro ao ler planilha', 403);
  }
  return rows;
}

export { readVisits };

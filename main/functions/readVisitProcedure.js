import ExcelJS from 'exceljs';
// import AppError from '@shared/errors/AppError';
import { readVisits } from './readVisits.js';

const workbook = new ExcelJS.Workbook();
const sheetName = 'Flowchart';

function getTipo(value) {
  if (typeof value === 'number' && value !== 0) return 1;

  switch (value) {
    case 'p':
    case 'P':
      return 1;
    case 'c':
    case 'C':
      return 2;
    case 0:
      return 0;
    default:
      return 0;
  }
}

function getValor(value) {
  if (typeof value === 'number' && value !== 0) return value;
  return null;
}

function readValue(cellValue) {
  if (cellValue && typeof cellValue === 'object' && cellValue.richText) {
    const richTextValue = cellValue.richText.map(part => part.text).join('');
    return richTextValue;
  }
  return cellValue;
}

function formatedRow(value) {
  const disp = getTipo(value);
  const val = getValor(readValue(value));

  return val !== null ? [disp, val] : disp;
}

async function readVisitProcedure(file, visitsLength, proceduresLength) {
  const rows = [];

  try {
    await workbook.xlsx.readFile(file);
    const worksheet = workbook.getWorksheet(sheetName);

    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber > 10 && rowNumber <= proceduresLength + 10) {
        const rowData = [];

        for (let colNumber = 7; colNumber < visitsLength + 7; colNumber += 1) {
          const cell = row.getCell(colNumber);
          const cellValue =
            cell.value === null || cell.value === undefined ? null : cell.value;
          rowData.push(formatedRow(cellValue));
        }

        if (rowData.length > 0) {
          rows.push(rowData);
        }
      }
    });
  } catch (error) {
    // throw new AppError('Erro ao ler planilha', 403);
  }
  // console.log(rows);
  return rows;
}

export { readVisitProcedure };

import ExcelJS from 'exceljs'
const workbook = new ExcelJS.Workbook()
// const sheetName = "Participantes"
const sheetName = 'Participantes'

function prepareData(value) {
  return { data_realizada: value }
}

async function readParticipantVisits(filePath) {
  let rows = []

  try {
    await workbook.xlsx.readFile(filePath)
    const worksheet = workbook.getWorksheet(sheetName)

    // worksheet.getCell('A1').value = new Date(2017, 2, 15);
    // const date = worksheet.getCell('A1').value
    // console.log(date)

    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber > 2) {
        let rowData = []
        row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
          if (colNumber > 15) {
            let data =
              cell.type === ExcelJS.ValueType.Formula ? cell.result : cell.value
            // console.log(data)
            rowData.push(prepareData(data))
          }
        })
        if (rowData.length > 0) {
          rows.push(rowData)
        }
      }
    })
  } catch (error) {
    console.log('erro ao ler planilha, ', error)
  }
  console.log(rows)
  return rows
}

export { readParticipantVisits }

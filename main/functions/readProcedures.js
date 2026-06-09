import ExcelJS from 'exceljs'
const workbook = new ExcelJS.Workbook()
const sheetName = "Flowchart"

async function readProcedures(filePath) {
  let rows = []
  try {
    await workbook.xlsx.readFile(filePath)
    const worksheet = workbook.getWorksheet(sheetName) 

    const proceduresColumn = worksheet.getColumn(2).values
    const valueColumn = worksheet.getColumn(3).values
    const expenseColumn = worksheet.getColumn(4).values

    for(let index=0; index<proceduresColumn.length; index++) {
      const nome_procedimento = proceduresColumn[index]
      const valor_flowchart = valueColumn[index]
      const custo = expenseColumn[index]
      
      if (nome_procedimento !== undefined && nome_procedimento !== 'Procedimentos') { 
        rows.push({
          "nome_procedimento": nome_procedimento,
          "valor_flowchart": valor_flowchart,
          "custo": custo
        })
      }
    }

  } catch (error) {
    console.log('erro ao ler planilha: ', error)
  }

  return rows
}

export { readProcedures }
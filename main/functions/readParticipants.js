import ExcelJS from 'exceljs'
const workbook = new ExcelJS.Workbook()
const sheetName = "Participantes"

function getSexo(value) {
  switch (value) {
    case 'Masculino':
      return 603
    case 'Feminino':
      return 604
    default:
      return null
  }
}

function getStatus(value) {
  switch (value.toLowerCase()) {
    case 'óbito':
      return 9057
    case 'ativo':
      return 11
    case 'falha de triagem':
      return 310
    case 'excluído':
      return 12
    case 'concluído':
      return 308
    case 'descontinuado':
      return 309
    case 'falha de seleção':
      return 310
    case 'triagem':
      return 540
    case 'falha pré-triagem':
      return 803
    case 'pré-triagem':
      return 823
    default:
      return null
  }
}


async function readParticipants(filePath) {
  let rows = []
  try {
    await workbook.xlsx.readFile(filePath)
    const worksheet = workbook.getWorksheet(sheetName)

    worksheet.eachRow((row, rowNumber) => {
      if(rowNumber > 2) {
        rows.push({
          "nome": row.values[1],
          "iniciais": row.values[2],
          "id_estudo": row.values[3],
          "id_instituicao": row.values[4] || null,
          "status": getStatus(row.values[5]),
          "data_inclusao": row.values[6],
          "nro_screening": row.values[7],
          "data_randomizacao": row.values[8],
          "nro_randomizacao": row.values[9],
          "data_descontinuacao": row.values[10],
          "observacoes": row.values[11],
          "data_nascimento": row.values[12],
          "contato": row.values[13],
          "sexo": getSexo(row.values[14]),
          "email": row.values[15],
        })
      }
    })

  } catch (error) {
    console.log('erro ao ler planilha: ', error)
  }

  return rows
}

export { readParticipants }
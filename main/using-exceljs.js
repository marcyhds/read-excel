import ExcelJS from 'exceljs'

import { readParticipants } from './functions/readParticipants'

const workbook = new ExcelJS.Workbook()

const filePath = './planilha-flowchart.xlsx'
const sheetName = 'Flowchart'

// async function readProceduresColumns(filePath, sheetName) {
//   let rows = []
//   try {
//     await workbook.xlsx.readFile(filePath)
//     const worksheet = workbook.getWorksheet(sheetName) 

//     worksheet.eachRow((row, rowNumber) => {
//       const nome_procedimento = row.getCell(2).value
//       const valor_flowchart = row.getCell(3).value

      // if (nome_procedimento !== null && nome_procedimento !== 'Procedimentos') { 
      //   rows.push({
      //     "nome_procedimento": nome_procedimento,
      //     "valor_flowchart": valor_flowchart
      //   })
      // }
//     })

//   } catch (error) {
//     console.log('erro ao ler planilha: ', error)
//   }

//   return rows
// }

async function readProcedures(filePath, sheetName) {
  let rows = []
  try {
    await workbook.xlsx.readFile(filePath)
    const worksheet = workbook.getWorksheet(sheetName) 

    const proceduresColumn = worksheet.getColumn(2).values
    const valueColumn = worksheet.getColumn(3).values

    for(let index=0; index<proceduresColumn.length; index++) {
      const nome_procedimento = proceduresColumn[index]
      const valor_flowchart = valueColumn[index]
      
      if (nome_procedimento !== undefined && nome_procedimento !== 'Procedimentos') { 
        rows.push({
          "nome_procedimento": nome_procedimento,
          "valor_flowchart": valor_flowchart
        })
      }
    }

  } catch (error) {
    console.log('erro ao ler planilha: ', error)
  }

  return rows
}

async function readVisits(filePath, sheetName) {
  let rows = []

  try {
    await workbook.xlsx.readFile(filePath)
    const worksheet = workbook.getWorksheet(sheetName)

    const nome_visita = worksheet.getRow(1).values
    const intervalo = worksheet.getRow(3).values
    const unidade = worksheet.getRow(4).values
    const apos = worksheet.getRow(5).values
    const referencia = worksheet.getRow(6).values
    const janelamais = worksheet.getRow(7).values
    const janelamenos = worksheet.getRow(8).values
    const valor = worksheet.getRow(9).values

    for(let index=8; index<nome_visita.length; index++) {
      rows.push({
        "nome_visita": nome_visita[index],
        "intervalo": intervalo[index],
        "unidade": unidade[index],
        "dias_apos": apos[index],
        "referencia": referencia[index],
        "janela_mais": janelamais[index],
        "janela_menos": janelamenos[index],
        "valor": valor[index]
      })
    }

  } catch (error) {
    console.log('erro ao ler planilha, ', error)
  }

  return rows
}

async function readParticipants(filePath, sheetName) {
  let rows =[]
  let participants = []
  try {
    await workbook.xlsx.readFile(filePath)
    const worksheet = workbook.getWorksheet(sheetName)

    worksheet.eachRow((row, rowNumber) => {
      if(rowNumber > 2) {
        participants.push({
          "nome": row.values[1]
        })
      }
      rows.push(row.values)
    })

  } catch (error) {
    console.log('erro ao ler planilha: ', error)
  }
  console.log(participants)
  return participants
}

async function readSheetRows(filePath, sheetName) {
  let rows = []
  try {
    await workbook.xlsx.readFile(filePath)
    const worksheet = workbook.getWorksheet(sheetName)

    worksheet.eachRow((row) => {
      rows.push(row.values)
    })

    // worksheet.eachRow((row, rowNumber) => {
    //   if(rowNumber > 1) {
    //     const rowData = {}
        // Object.keys(schema).forEach((key, colIndex) => {
        //   const value = row.getCell(colIndex+1).value   // valor da célula
        //   const prop = schema[key].prop                 // nome da propriedade
        //   const dataType = schema[key].data             // tipo de dado da propriedade

        //   rowData[prop] = dataType(value)               // converte valor para o tipo e armazena no objeto
        // })

    //     rows.push(rowData)
    //   }
    // })

  } catch (error) {
    console.log('erro ao ler planilha: ', error)
  }
  
  return rows
}

async function findWordInSheetRow(filePath, sheetName, word) {
  const rows = await readSheetRows(filePath, sheetName)

  let rowsFound = []

  for (const row of rows) {
    if (row.titulo.includes(word)) {
      rowsFound.push(row)
    }
  }

  return rowsFound
}





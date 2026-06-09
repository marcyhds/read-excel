import readXlsxFile from "read-excel-file/node"

const schema = {
  "id": {
    prop: "id",
    data: Number
  },
  "titulo": {
    prop: "titulo",
    data: String
  },
  "ano": {
    prop: "ano",
    data: String
  }
}

const filePath = './planilha-teste.xlsx'
const sheetName = 'Planilha1'

// readXlsxFile(filePath, {schema:schema, sheet:sheetName}).then(rows => {
//   console.log(rows)
// })

async function readSheet(filePath, sheetName) {
  try {
    const rows = await readXlsxFile(filePath, {schema:schema, sheet:sheetName})
    return rows.rows
  } catch (error) {
    console.log("erro ao ler planilha.", error)
  }
}

async function findWordInSheet(filePath, sheetName, word) {
  const rows = await readSheet(filePath, sheetName)

  let rowsFound = []

  for (const row of rows) {
    if (row.titulo.includes(word)) {
      rowsFound.push(row)
    }
  }

  return rowsFound
}

findWordInSheet(filePath, sheetName, 'Toy Story').then((rows) => {
  console.log(rows)
})

import { readProcedures } from './functions/readProcedures.js'
import { readVisits } from './functions/readVisits.js'
import { readParticipants } from './functions/readParticipants.js'
import { readVisitProcedure } from './functions/readVisitProcedure.js'
import { readParticipantVisits } from './functions/readParticipantVisits.js'

// const filePath = 'main/files/planilha-flowchart.xlsx'
// const filePath = 'main/files/CY 6033 - IMPORTAÇÃO.xlsx'
// const filePath = 'main/files/J3L-MC-EZEF -  Importação .xlsx'
// const filePath = 'main/files/ACT17453 IZALCO -  IMPORTAÇÃO - Braço 40.xlsx'
const filePath = 'main/files/19 - FENHANCE - DBT.xlsx'

// const visitas = await readVisits(filePath)
// const procedimentos = await readProcedures(filePath)
// const participantes = await readParticipants(filePath)
// const visita_procedimentos = await readVisitProcedure(
//   filePath,
//   visitas.length,
//   procedimentos.length
// )
const participante_visitas = await readParticipantVisits(filePath)

// console.log(visitas)
// console.log(procedimentos)
// console.log(participantes)
// console.log(visita_procedimentos)
// console.log(participante_visitas)

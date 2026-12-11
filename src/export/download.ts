import { saveAs } from 'file-saver'
import { runModel } from '../model/engine'
import type { Inputs } from '../model/types'
import { buildWorkbook } from './buildModel'

export async function downloadWorkbook(inputs: Inputs) {
  const model = runModel(inputs)
  const wb = await buildWorkbook(inputs, model)
  const buf = await wb.xlsx.writeBuffer()
  const slug = inputs.setup.company.replace(/[^A-Za-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'Company'
  saveAs(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${slug}_Sales_Commission_Model.xlsx`)
}

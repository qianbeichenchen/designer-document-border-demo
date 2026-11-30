const S = GC.Spread.Sheets
const D = S.Designer
const designer = new D.Designer(document.getElementById('designer'))
const spread = designer.getWorkbook()
window.designer = designer
window.spread = spread
DocumentBorders.install(designer)

const sheet = spread.getActiveSheet()
sheet.name('公文边框示例')
sheet.setRowCount(50)
sheet.setColumnCount(16)
sheet.defaults.rowHeight = 36
sheet.defaults.colWidth = 95
sheet.getRange(-1,-1,-1,-1).font('14px "Document Demo Sans SC"')
sheet.setColumnWidth(5,230)
sheet.options.gridline = { showHorizontalGridline: false, showVerticalGridline: false }
sheet.addSpan(1,1,1,8)
sheet.setValue(1,1,'公文边框示例')
sheet.getCell(1,1).font('bold 20px "Document Demo Sans SC"').hAlign(S.HorizontalAlign.center)
sheet.addSpan(3,1,3,2)
sheet.addSpan(3,4,3,2)
sheet.addSpan(3,7,3,2)
Object.keys(DocumentBorders.patterns).forEach((type,index) => {
  const col = 1+index*3
  sheet.setValue(3,col,DocumentBorders.patterns[type].label)
  sheet.getCell(3,col).hAlign(S.HorizontalAlign.center).vAlign(S.VerticalAlign.center).font('16px "Document Demo Sans SC"')
  const changes = DocumentBorders.collectChanges(sheet,[new S.Range(3,col,3,2)],{
    type, color: '#222222', sides: { top: true, bottom: true, left: true, right: true }
  })
  spread.commandManager().execute({ cmd: 'documentBorder', sheetName: sheet.name(), changes })
})
sheet.setArray(8,1,[['部门','经办人','数量','金额','备注'],['行政部','张三',12,3600,'可选择此区域设置外框'],['财务部','李四',8,2400,'普通单元格支持编辑与公式']])
sheet.getRange(8,1,1,5).backColor('#edf2f7').font('bold 14px "Document Demo Sans SC"')
sheet.getRange(8,1,3,5).setBorder(new S.LineBorder('#c8cdd3', S.LineStyle.thin), { all: true })
sheet.setValue(12,1,'合计')
sheet.setFormula(12,4,'SUM(E10:E11)')
sheet.setActiveCell(8,1)
sheet.setSelection(8,1,3,5)
spread.undoManager().clear()

function download(blob, name) {
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = name
  a.click()
  setTimeout(() => URL.revokeObjectURL(url),1000)
}

document.getElementById('border-dialog').onclick = () => D.getCommand(D.CommandNames.MoreBorder).execute(designer)
document.getElementById('save-json').onclick = () => download(new Blob([JSON.stringify(spread.toJSON())],{type:'application/json'}),'公文边框.json')
document.getElementById('load-json').onclick = () => document.getElementById('json-file').click()
document.getElementById('json-file').onchange = async event => {
  const file = event.target.files[0]
  if (!file) return
  try { spread.fromJSON(JSON.parse(await file.text())); console.log('工作簿及公文边框已还原') }
  catch (error) { console.error(error); D.showMessageBox('无法读取此工作簿 JSON。', '打开失败', D.MessageBoxIcon.warning) }
  event.target.value = ''
}

function setPrintArea() {
  const info = new S.Print.PrintInfo()
  info.rowStart(0).rowEnd(13).columnStart(0).columnEnd(9)
  info.showBorder(false).showGridLine(false).showRowHeader(S.Print.PrintVisibilityType.hide).showColumnHeader(S.Print.PrintVisibilityType.hide)
  info.fitPagesWide(1).fitPagesTall(1)
  spread.getActiveSheet().printInfo(info)
}
document.getElementById('print').onclick = () => { setPrintArea(); spread.print(spread.getActiveSheetIndex()) }

// 与页面使用同一套可嵌入字体，保证直接 PDF 中的中文可读。
let pdfFonts
async function loadPDFFonts() {
  if (!pdfFonts) pdfFonts = Promise.all(['Regular','Bold'].map(async weight => {
    const response = await fetch(`./fonts/DocumentDemoSansSC-${weight}.ttf`)
    if (!response.ok) throw new Error('无法加载 PDF 中文字体。')
    return response.arrayBuffer()
  })).then(([normal,bold]) => {
    S.PDF.PDFFontsManager.registerFont('Document Demo Sans SC',{normal,bold,italic:normal,boldItalic:bold})
    S.PDF.PDFFontsManager.fallbackFont = font => /bold|[6-9]00/.test(font) ? bold : normal
    return document.fonts.ready
  }).catch(error => { pdfFonts = null; throw error })
  return pdfFonts
}
document.getElementById('pdf').onclick = async event => {
  const button = event.currentTarget
  button.disabled = true
  try {
    await loadPDFFonts()
    setPrintArea()
    await new Promise((resolve,reject) => spread.savePDF(blob => { download(blob,'公文边框.pdf'); resolve() },reject,{title:'公文边框示例'},spread.getActiveSheetIndex()))
  } catch (error) {
    console.error(error)
    D.showMessageBox('PDF 导出失败，请确认字体文件可访问。', '导出失败', D.MessageBoxIcon.warning)
  } finally { button.disabled = false }
}
document.fonts.ready.then(() => spread.repaint())

let excelBook
document.getElementById('excel').onclick = async event => {
  const button = event.currentTarget
  button.disabled = true
  if (!excelBook) {
    const host = document.createElement('div')
    host.style.cssText = 'position:absolute;left:-10000px;width:600px;height:400px'
    document.body.appendChild(host)
    excelBook = new S.Workbook(host)
  }
  try {
    excelBook.fromJSON(DocumentBorders.toPlainJSON(spread))
    await new Promise((resolve,reject) => excelBook.export(blob => { download(blob,'普通格式.xlsx'); resolve() },reject,{fileType:S.FileType.excel}))
  } catch (error) {
    console.error(error)
    D.showMessageBox('Excel 导出失败。', '导出失败', D.MessageBoxIcon.warning)
  } finally { button.disabled=false }
}

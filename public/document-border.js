/* 公文边框是独立于原生 LineBorder 的单元格绘制层。 */
(() => {
  const S = GC.Spread.Sheets
  const D = S.Designer
  const patterns = {
    thickThin: { label: '粗细双线', widths: [3, 1], gap: 2 },
    thinThick: { label: '细粗双线', widths: [1, 3], gap: 2 },
    triple: { label: '三线', widths: [1, 2, 1], gap: 2 }
  }
  const sides = ['top', 'bottom', 'left', 'right']
  const opposite = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' }
  const nativeProperty = { top: 'borderTop', bottom: 'borderBottom', left: 'borderLeft', right: 'borderRight' }
  const copy = value => JSON.parse(JSON.stringify(value))

  // 接近公文外框的原生分隔线在内容侧收口，避免穿过双线/三线间隙。
  function paintInnerBorders(ctx,x,y,w,h,edges,borders,zoom) {
    const inset = side => edges[side] ? 10*zoom : 0
    const dash = {3:[4,2],4:[1,2],7:[1,2],8:[5,3],9:[5,2,1,2],10:[5,2,1,2],11:[5,2,1,2,1,2],12:[5,2,1,2,1,2],13:[5,2,1,2]}
    ctx.save()
    for (const side of sides) {
      const border=borders[side]
      if (!border?.style || edges[side]) continue
      const horizontal=side==='top'||side==='bottom'
      const from=horizontal ? x+inset('left') : y+inset('top')
      const to=horizontal ? x+w-inset('right') : y+h-inset('bottom')
      if (to<=from) continue
      const width=([2,8,10,12].includes(border.style)?2:border.style===5?3:1)*zoom
      ctx.strokeStyle=border.color||'#000000'
      ctx.lineWidth=width
      ctx.setLineDash((dash[border.style]||[]).map(n=>n*zoom))
      const base=side==='top'?y:side==='bottom'?y+h:side==='left'?x:x+w
      const sign=side==='bottom'||side==='right'?-1:1
      for (const offset of border.style===6?[0.5,2.5]:[width/(2*zoom)]) {
        const cross=base+sign*offset*zoom
        ctx.beginPath()
        if(horizontal){ctx.moveTo(from,cross);ctx.lineTo(to,cross)}
        else {ctx.moveTo(cross,from);ctx.lineTo(cross,to)}
        ctx.stroke()
      }
    }
    ctx.restore()
  }

  // 每一条线向单元格内部绘制；两边同时存在时用斜角相接，避免黑色方块。
  function paintBorders(ctx, x, y, w, h, edges, zoom = 1, axisSizes) {
    if (w <= 0 || h <= 0) return
    const scale = Math.max(0.01, Math.min(zoom, (w - 1) / 20, (h - 1) / 20))
    ctx.save()
    ctx.beginPath()
    ctx.rect(x, y, w, h)
    ctx.clip()
    for (const side of sides) {
      const edge = edges[side]
      const pattern = edge && patterns[edge.type]
      if (!pattern) continue
      const sizes = axisSizes?.[side === 'top' || side === 'bottom' ? 'columns' : 'rows'] || [1]
      const total = sizes.reduce((sum,size) => sum+size,0) || 1
      const position = index => sizes.slice(0,index).reduce((sum,size) => sum+size,0) / total
      const segments = edge.segments || [[0,sizes.length]]
      ctx.save()
      ctx.beginPath()
      for (const [start,end] of segments) {
        if (side === 'top' || side === 'bottom') ctx.rect(x+position(start)*w,y,(position(end)-position(start))*w,h)
        else ctx.rect(x,y+position(start)*h,w,(position(end)-position(start))*h)
      }
      ctx.clip()
      let offset = 1
      ctx.fillStyle = edge.color
      for (const width of pattern.widths) {
        const a = offset * scale
        const b = (offset + width) * scale
        const l1 = edges.left ? a : 0, l2 = edges.left ? b : 0
        const r1 = edges.right ? a : 0, r2 = edges.right ? b : 0
        const t1 = edges.top ? a : 0, t2 = edges.top ? b : 0
        const b1 = edges.bottom ? a : 0, b2 = edges.bottom ? b : 0
        let points
        if (side === 'top') points = [[x+l1,y+a],[x+w-r1,y+a],[x+w-r2,y+b],[x+l2,y+b]]
        if (side === 'bottom') points = [[x+l1,y+h-a],[x+w-r1,y+h-a],[x+w-r2,y+h-b],[x+l2,y+h-b]]
        if (side === 'left') points = [[x+a,y+t1],[x+a,y+h-b1],[x+b,y+h-b2],[x+b,y+t2]]
        if (side === 'right') points = [[x+w-a,y+t1],[x+w-a,y+h-b1],[x+w-b,y+h-b2],[x+w-b,y+t2]]
        ctx.beginPath()
        points.forEach(([px, py], index) => index ? ctx.lineTo(px, py) : ctx.moveTo(px, py))
        ctx.closePath()
        ctx.fill()
        offset += width + pattern.gap
      }
      ctx.restore()
    }
    ctx.restore()
  }

  class DocumentBorderCellType extends S.CellTypes.Text {
    constructor(edges = {}, originalText, originalPadding, innerBorders = {}) {
      super(originalText?.editorType)
      if (originalText) super.fromJSON(originalText)
      this.typeName = 'DocumentBorderCellType'
      this.edges = copy(edges)
      this.originalText = originalText
      this.originalPadding = originalPadding
      this.innerBorders = copy(innerBorders)
    }
    paint(ctx, value, x, y, w, h, style, context) {
      super.paint(ctx, value, x, y, w, h, style, context)
      const zoom = context?.isPrinting ? (context.printZoomFactor || 1) : (context?.sheet?.zoom() || 1)
      let axisSizes
      if (context?.sheet) {
        const sheet = context.sheet
        const span = sheet.getSpan(context.row,context.col)
        const row = span?.row ?? context.row, col = span?.col ?? context.col
        axisSizes = {
          rows: Array.from({length:span?.rowCount || 1},(_,i) => sheet.getRowHeight(row+i)),
          columns: Array.from({length:span?.colCount || 1},(_,i) => sheet.getColumnWidth(col+i))
        }
      }
      paintInnerBorders(ctx,x,y,w,h,this.edges,this.innerBorders,zoom)
      paintBorders(ctx, x, y, w, h, this.edges, zoom, axisSizes)
    }
    toTextJSON() {
      // Text.toJSON() 也会枚举自定义字段；只保留当前 Text 状态，避免递归嵌套边框配置。
      const { edges, originalText, originalPadding, innerBorders, ...text } = super.toJSON()
      text.typeName = new S.CellTypes.Text().toJSON().typeName
      return text
    }
    toJSON() { return { typeName: this.typeName, edges: copy(this.edges), originalText: this.toTextJSON(), originalPadding: this.originalPadding, innerBorders: copy(this.innerBorders) } }
    fromJSON(data) {
      if (data.originalText) super.fromJSON(data.originalText)
      this.typeName = 'DocumentBorderCellType'
      this.edges = copy(data.edges || {})
      this.originalText = data.originalText
      this.originalPadding = data.originalPadding
      this.innerBorders = copy(data.innerBorders || {})
    }
  }

  // 工作簿从 JSON 还原时，通过公开类型解析入口重新构造自定义单元格。
  const originalGetType = S.getTypeFromString
  S.getTypeFromString = function (name) {
    return name === 'DocumentBorderCellType' ? DocumentBorderCellType : originalGetType.apply(this, arguments)
  }

  class DocumentBorderEditor extends D.AtomicComponentBase {
    getTemplate() {
      return `<section class="document-border-editor">
        <h3>公文边框</h3>
        <div class="document-border-layout">
          <div class="document-border-controls">
            <label>线型 <select aria-label="公文边框线型" data-field="type">
              <option value="keep">不更改公文边框</option>
              ${Object.entries(patterns).map(([key, item]) => `<option value="${key}">${item.label}</option>`).join('')}
              <option value="none">清除所选边的公文边框</option>
            </select></label>
            <label>颜色 <input type="color" aria-label="公文边框颜色" data-field="color" value="#000000"></label>
            <div class="document-border-sides">${sides.map((side, i) => `<label><input type="checkbox" data-side="${side}" checked>${['上', '下', '左', '右'][i]}</label>`).join('')}</div>
          </div>
          <canvas width="440" height="176" aria-label="公文边框预览"></canvas>
        </div>
        <p>应用于选区外框；粗细顺序为由外到内。点击“确定”后生效。</p>
      </section>`
    }
    onMounted(host) {
      this.onChange = () => { this.refreshPreview(); this.raiseValueChanged() }
      host.addEventListener('change', this.onChange)
      // Designer 的 Enter 提交与按钮原生键盘 click 会重复关闭同一对话框。
      this.dialog = host.closest('[role="dialog"]')
      this.onDialogKey = event => {
        if (event.key !== 'Enter' || !event.target.closest('.gc-designer-dialog-button')) return
        event.preventDefault()
        event.stopImmediatePropagation()
        event.target.closest('.gc-designer-dialog-button').click()
      }
      this.dialog?.addEventListener('keydown',this.onDialogKey,true)
      this.refreshPreview()
    }
    onValueChanged(previous, next, host) {
      if (!host.querySelector('select')) return
      host.querySelector('select').value = next?.type || 'keep'
      host.querySelector('[data-field="color"]').value = next?.color || '#000000'
      host.querySelectorAll('[data-side]').forEach(input => { input.checked = next?.sides ? !!next.sides[input.dataset.side] : true })
      this.refreshPreview()
    }
    updateValue(host) {
      return {
        type: host.querySelector('select').value,
        color: host.querySelector('[data-field="color"]').value,
        sides: Object.fromEntries([...host.querySelectorAll('[data-side]')].map(input => [input.dataset.side, input.checked]))
      }
    }
    refreshPreview() {
      const value = this.updateValue(this.host)
      const canvas = this.host.querySelector('canvas')
      const ctx = canvas.getContext('2d')
      ctx.clearRect(0, 0, canvas.width, canvas.height)
      ctx.save()
      ctx.scale(2, 2)
      ctx.fillStyle = '#333'
      ctx.font = '14px Microsoft YaHei'
      ctx.textAlign = 'center'
      ctx.fillText(patterns[value.type]?.label || (value.type === 'none' ? '清除公文边框' : '选择公文线型'), 110, 49)
      const edges = Object.fromEntries(sides.filter(side => value.sides[side]).map(side => [side, { type: value.type, color: value.color }]))
      paintBorders(ctx, 10, 10, 200, 68, edges)
      ctx.restore()
    }
    onDestroy(host) {
      host.removeEventListener('change', this.onChange)
      this.dialog?.removeEventListener('keydown',this.onDialogKey,true)
    }
  }

  function collectChanges(sheet, ranges, option) {
    if (sheet.options.isProtected && !sheet.options.protectionOptions?.formatCells) {
      throw new Error('此工作表已保护，当前不允许设置单元格格式。')
    }
    const cells = new Map()
    const cellAt = (row, col) => {
      if (row < 0 || col < 0 || row >= sheet.getRowCount() || col >= sheet.getColumnCount()) return null
      const span = sheet.getSpan(row, col)
      const box = span || { row, col, rowCount: 1, colCount: 1 }
      const key = `${box.row}:${box.col}`
      if (!cells.has(key)) cells.set(key, { ...box, changes: {} })
      return cells.get(key)
    }
    let visited = 0
    for (const range of ranges) {
      let r0 = range.row < 0 ? 0 : range.row, c0 = range.col < 0 ? 0 : range.col
      let r1 = range.row < 0 ? sheet.getRowCount() : r0 + range.rowCount
      let c1 = range.col < 0 ? sheet.getColumnCount() : c0 + range.colCount
      // 与选区相交的合并单元格整体纳入外框，防止只给半个合并单元格画线。
      let expanded
      do {
        expanded = false
        for (const span of sheet.getSpans(new S.Range(r0, c0, r1-r0, c1-c0))) {
          const bounds = [Math.min(r0,span.row),Math.min(c0,span.col),Math.max(r1,span.row+span.rowCount),Math.max(c1,span.col+span.colCount)]
          if (bounds[0] !== r0 || bounds[1] !== c0 || bounds[2] !== r1 || bounds[3] !== c1) expanded = true
          ;[r0,c0,r1,c1] = bounds
        }
      } while (expanded)
      if ((r1-r0)*(c1-c0) + visited > 50000) throw new Error('本示例每次最多处理 50,000 个单元格，请缩小选区。')
      visited += (r1-r0)*(c1-c0)
      const seen = new Set()
      for (let row = r0; row < r1; row++) for (let col = c0; col < c1; col++) {
        const cell = cellAt(row, col)
        const key = `${cell.row}:${cell.col}`
        if (seen.has(key)) continue
        seen.add(key)
        const matches = { top: cell.row === r0, bottom: cell.row+cell.rowCount === r1, left: cell.col === c0, right: cell.col+cell.colCount === c1 }
        for (const side of sides) {
          if (!option.sides[side] || !matches[side]) continue
          const length = side === 'top' || side === 'bottom' ? cell.colCount : cell.rowCount
          cell.changes[side] = option.type === 'none' ? null : { type: option.type, color: option.color, segments: [[0,length]] }
          // 一条共享边只有一个绘制者；同步清理邻格反向的公文边框。
          for (let index = 0; index < (side === 'top' || side === 'bottom' ? cell.colCount : cell.rowCount); index++) {
            const nr = side === 'top' ? cell.row-1 : side === 'bottom' ? cell.row+cell.rowCount : cell.row+index
            const nc = side === 'left' ? cell.col-1 : side === 'right' ? cell.col+cell.colCount : cell.col+index
            const neighbor = cellAt(nr,nc)
            if (neighbor) {
              const otherSide = opposite[side]
              const existing = neighbor.changes[otherSide] === undefined
                ? sheet.getCellType(neighbor.row,neighbor.col)?.edges?.[otherSide]
                : neighbor.changes[otherSide]
              if (existing) {
                const horizontal = side === 'top' || side === 'bottom'
                const from = horizontal ? nc-neighbor.col : nr-neighbor.row
                const count = horizontal ? neighbor.colCount : neighbor.rowCount
                const segments = (existing.segments || [[0,count]]).flatMap(([a,b]) => {
                  if (from >= b || from+1 <= a) return [[a,b]]
                  return [...(a < from ? [[a,from]] : []),...(b > from+1 ? [[from+1,b]] : [])]
                })
                neighbor.changes[otherSide] = segments.length ? { ...existing, segments } : null
              }
            }
          }
        }
      }
    }
    const changes = [...cells.values()].filter(cell => Object.keys(cell.changes).length)
    for (const cell of changes) {
      const type = sheet.getCellType(cell.row,cell.col)
      const addsBorder = Object.values(cell.changes).some(Boolean)
      if (addsBorder && type && !(type instanceof DocumentBorderCellType) && type.constructor !== S.CellTypes.Text) {
        throw new Error('选区边缘包含按钮、复选框等特殊单元格，请改选普通文本单元格。')
      }
    }
    return changes
  }

  function applyChanges(sheet, changes) {
    for (const cell of changes) {
      const oldType = sheet.getCellType(cell.row,cell.col)
      const edges = oldType instanceof DocumentBorderCellType ? copy(oldType.edges) : {}
      const innerBorders = oldType instanceof DocumentBorderCellType ? copy(oldType.innerBorders) : {}
      const style = sheet.getActualStyle(cell.row,cell.col)
      for (const side of sides) {
        const border=style[nativeProperty[side]]
        if (border?.style) innerBorders[side]={color:border.color,style:border.style}
      }
      for (const [side, edge] of Object.entries(cell.changes)) {
        if (edge) edges[side] = edge
        else delete edges[side]
        // 新公文边框取代同一边的原生边框，清除操作不碰原生边框。
        if (edge) {
          delete innerBorders[side]
          sheet.getCell(cell.row,cell.col)[nativeProperty[side]](null)
          for (let index = 0; index < (side === 'top' || side === 'bottom' ? cell.colCount : cell.rowCount); index++) {
            const nr = side === 'top' ? cell.row-1 : side === 'bottom' ? cell.row+cell.rowCount : cell.row+index
            const nc = side === 'left' ? cell.col-1 : side === 'right' ? cell.col+cell.colCount : cell.col+index
            if (nr >= 0 && nc >= 0 && nr < sheet.getRowCount() && nc < sheet.getColumnCount()) sheet.getCell(nr,nc)[nativeProperty[opposite[side]]](null)
          }
        }
      }
      const isCustom = oldType instanceof DocumentBorderCellType
      const originalPadding = isCustom ? oldType.originalPadding : sheet.getCell(cell.row,cell.col).cellPadding()
      const originalText = isCustom ? oldType.toTextJSON() : oldType?.toJSON()
      if (Object.keys(edges).length) {
        sheet.setCellType(cell.row,cell.col,new DocumentBorderCellType(edges,originalText,originalPadding,innerBorders))
        for (const side of sides) sheet.getCell(cell.row,cell.col)[nativeProperty[side]](new S.LineBorder('#000000',S.LineStyle.empty))
        // 多重线位于单元格内部，为文字留出空间；清除后恢复原内边距。
        const parts = String(originalPadding || '0').split(/\s+/).map(value => parseFloat(value) || 0)
        const padding = [parts[0],parts[1]??parts[0],parts[2]??parts[0],parts[3]??parts[1]??parts[0]]
        sheet.getCell(cell.row,cell.col).cellPadding(['top','right','bottom','left'].map((side,index) => padding[index]+(edges[side] ? 10 : 0)).join(' '))
      } else if (isCustom) {
        const text = new S.CellTypes.Text(originalText?.editorType)
        if (originalText) text.fromJSON(originalText)
        sheet.setCellType(cell.row,cell.col,text)
        sheet.getCell(cell.row,cell.col).cellPadding(originalPadding)
        for (const [side,border] of Object.entries(innerBorders)) sheet.getCell(cell.row,cell.col)[nativeProperty[side]](new S.LineBorder(border.color,border.style))
      }
    }
  }

  const installedDesigners = new WeakSet()
  const installedWorkbooks = new WeakSet()
  let templateInstalled = false

  function registerCommand(spread) {
    if (installedWorkbooks.has(spread)) return
    spread.commandManager().register('documentBorder', {
      canUndo: true,
      execute(workbook, options, isUndo) {
        if (isUndo) { S.Commands.undoTransaction(workbook,options); return true }
        const sheet = workbook.getSheetFromName(options.sheetName)
        S.Commands.startTransaction(workbook,options)
        workbook.suspendPaint()
        try { applyChanges(sheet,options.changes) }
        finally { workbook.resumePaint(); S.Commands.endTransaction(workbook,options) }
        return true
      }
    })
    installedWorkbooks.add(spread)
  }

  function installTemplate() {
    if (templateInstalled) return
    D.Designer.RegisterComponent('DocumentBorderEditor', DocumentBorderEditor)
    const name = D.TemplateNames.FormatDialogTemplate
    const template = D.getTemplate(name)
    template.content[0].height = 560
    function addEditor(nodes) {
      for (const node of nodes || []) {
        if (node.type === 'BorderEditor') {
          const container = nodes
          container.push({ type: 'DocumentBorderEditor', bindingPath: 'documentBorderOption' })
          return true
        }
        if (addEditor(node.children) || addEditor(node.content)) return true
      }
      return false
    }
    if (!addEditor(template.content)) throw new Error('当前 Designer 模板未包含 BorderEditor。')
    template.buttons = template.buttons || [{ text: '确定', buttonType: 'Ok' }, { text: '取消', buttonType: 'Cancel' }]
    D.registerTemplate(name,template)
    templateInstalled = true
  }

  function install(designer) {
    if (installedDesigners.has(designer)) return
    // 19.2.3 的原生格式命令绕过公开 showDialog()，汇入此实例的内部入口。
    // 仅在此处适配；升级 Designer 时需重新验证，不能用全局“当前实例”推断来源。
    const core = designer._designerCore
    if (typeof core?._showDialog !== 'function') throw new Error('当前 Designer 版本不支持本示例的多实例弹窗适配。')
    registerCommand(designer.getWorkbook())
    installTemplate()
    const showDialog = core._showDialog
    core._showDialog = function (template, bindingData, ...args) {
      const name = D.TemplateNames.FormatDialogTemplate
      if (template !== name && template?.templateName !== name) return showDialog.call(this,template,bindingData,...args)
      // 每次打开都建立独立模板和回调，固定来源工作簿、工作表与选区。
      const dialogTemplate = typeof template === 'string' ? D.getTemplate(name) : { ...template, buttons: template.buttons.map(button => ({ ...button })) }
      const spread = designer.getWorkbook()
      registerCommand(spread)
      const sheet = spread.getActiveSheet()
      const ranges = sheet.getSelections().map(range => new S.Range(range.row,range.col,range.rowCount,range.colCount))
      const ok = dialogTemplate.buttons.find(button => button.buttonType === 'Ok')
      ok.click = (data, close) => {
        const option = data.documentBorderOption
        let changes
        if (option && option.type !== 'keep') {
          try { changes = collectChanges(sheet,ranges,option) }
          catch (error) { D.showMessageBox(error.message, '公文边框', D.MessageBoxIcon.warning); return }
        }
        close(true)
        // 原格式命令在对话框 Promise 完成后应用原生格式；下一任务再叠加公文边框。
        if (changes?.length) setTimeout(() => {
          spread.commandManager().execute({ cmd: 'documentBorder', sheetName: sheet.name(), changes })
          console.log('公文边框已应用', { type: option.type, cells: changes.length })
        },0)
      }
      return showDialog.call(this,dialogTemplate,bindingData,...args)
    }
    installedDesigners.add(designer)
  }

  function toPlainJSON(workbook) {
    const json = workbook.toJSON()
    function visit(value) {
      if (!value || typeof value !== 'object') return
      const type = value.cellType
      if (type?.typeName === 'DocumentBorderCellType') {
        value.cellType = type.originalText || { typeName: '1' }
        if (type.originalPadding == null) delete value.cellPadding
        else value.cellPadding = type.originalPadding
        for (const [side,border] of Object.entries(type.innerBorders || {})) value[nativeProperty[side]] = border
      }
      Object.values(value).forEach(visit)
    }
    visit(json)
    return json
  }

  window.DocumentBorders = { install, DocumentBorderCellType, paintBorders, collectChanges, patterns, toPlainJSON }
})()

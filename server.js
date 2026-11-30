const http = require('node:http')
const fs = require('node:fs')
const path = require('node:path')

const port = Number(process.env.PORT || 5186)
const publicRoot = path.join(__dirname, 'public')
const mime = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8' }

http.createServer((req, res) => {
  let file
  try {
    const pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname)
    const base = pathname.startsWith('/node_modules/') ? __dirname : publicRoot
    file = path.resolve(base, '.' + (pathname === '/' ? '/index.html' : pathname))
    if (!file.startsWith(base + path.sep)) throw new Error('Invalid path')
  } catch {
    res.writeHead(400).end('Bad request')
    return
  }
  fs.readFile(file, (error, content) => {
    if (error) { res.writeHead(404).end('Not found'); return }
    res.writeHead(200, { 'Content-Type': mime[path.extname(file)] || 'application/octet-stream' })
    res.end(content)
  })
}).listen(port, '127.0.0.1', () => console.log(`http://localhost:${port}`))

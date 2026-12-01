const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');

const publicRoot = path.join(__dirname, 'public');
const dependencyRoot = path.join(__dirname, 'node_modules');
const port = Number(process.env.PORT || 5186);
const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.png': 'image/png' };

http.createServer((req, res) => {
  let file;
  try {
    const pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname);
    const isDependency = pathname.startsWith('/node_modules/');
    const root = isDependency ? dependencyRoot : publicRoot;
    const relative = isDependency ? pathname.slice('/node_modules/'.length) : pathname.slice(1);
    file = path.resolve(root, relative || 'index.html');
    if (!file.startsWith(root + path.sep)) {
      res.writeHead(403).end();
      return;
    }
  } catch {
    res.writeHead(400).end();
    return;
  }
  fs.readFile(file, (error, content) => {
    if (error) {
      res.writeHead(404).end('Not found');
      return;
    }
    res.writeHead(200, { 'Content-Type': `${types[path.extname(file)] || 'application/octet-stream'}; charset=utf-8` });
    res.end(content);
  });
}).listen(port, '127.0.0.1', () => console.log(`http://localhost:${port}/`));

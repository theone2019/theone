// 尺寸标注快捷输入工具 — Node.js 后端
// 通过 PowerShell COM 将带前缀符号和上下标公差的尺寸写入 Excel。

const http = require("http");
const fs = require("fs");
const path = require("path");
const { exec } = require("child_process");

const PORT = 5800;
const PUBLIC_DIR = path.join(__dirname, "public");

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css",
  ".js": "application/javascript",
  ".json": "application/json",
  ".png": "image/png",
  ".svg": "image/svg+xml",
};

function serveStatic(req, res) {
  let filePath = path.join(PUBLIC_DIR, req.url === "/" ? "index.html" : req.url);
  const ext = path.extname(filePath).toLowerCase();
  if (!MIME[ext]) {
    res.writeHead(404);
    res.end("Not Found");
    return;
  }
  fs.readFile(filePath, (err, data) => {
    if (err) {
      res.writeHead(404);
      res.end("Not Found");
      return;
    }
    res.writeHead(200, { "Content-Type": MIME[ext] });
    res.end(data);
  });
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", (chunk) => (body += chunk));
    req.on("end", () => {
      try { resolve(JSON.parse(body)); }
      catch (e) { reject(e); }
    });
    req.on("error", reject);
  });
}

function buildPsScript(prefix, value, upperSign, upperVal, lowerSign, lowerVal) {
  const base = prefix + value;
  const isSymmetric =
    upperVal && lowerVal && upperSign === "+" && lowerSign === "-" &&
    upperVal.trim() === lowerVal.trim();

  if (isSymmetric) {
    const text = base + "\u00b1" + upperVal.trim();
    return {
      script: [
        '$excel = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")',
        '$cell = $excel.ActiveCell',
        'if ($cell -eq $null) { Write-Output "ERR:未选中任何单元格，请先在 Excel 中点选一个单元格。"; exit 1 }',
        "$cell.Value2 = '" + text + "'",
        "$cell.Characters().Font.Superscript = $false",
        "Write-Output 'OK:" + text + "'",
      ].join("\n"),
      text,
    };
  }

  const suffixParts = [];
  if (upperVal.trim()) suffixParts.push(upperSign + upperVal.trim());
  if (lowerVal.trim()) suffixParts.push(lowerSign + lowerVal.trim());
  const suffix = suffixParts.join("");
  const text = base + suffix;
  const supStart = base.length + 1;
  const supLen = suffix.length;

  const lines = [
    '$excel = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")',
    '$cell = $excel.ActiveCell',
    'if ($cell -eq $null) { Write-Output "ERR:未选中任何单元格，请先在 Excel 中点选一个单元格。"; exit 1 }',
    "$cell.Value2 = '" + text + "'",
  ];
  if (supLen > 0) {
    lines.push("$cell.Characters(" + supStart + ", " + supLen + ").Font.Superscript = $true");
  }
  lines.push("Write-Output 'OK:" + text + "'");

  return { script: lines.join("\n"), text };
}

function escapePs(s) {
  return s.replace(/'/g, "''");
}

async function handleWrite(req, res) {
  try {
    const data = await readBody(req);
    const prefix = data.prefix || "";
    const value = data.value || "";
    const upperSign = data.upper_sign || "+";
    const upperVal = data.upper_val || "";
    const lowerSign = data.lower_sign || "-";
    const lowerVal = data.lower_val || "";

    const { script, text } = buildPsScript(prefix, value, upperSign, upperVal, lowerSign, lowerVal);
    const escaped = script.replace(/"/g, '\\"');

    exec(
      'powershell -NoProfile -Command "' + escaped + '"',
      { timeout: 15000 },
      (err, stdout, stderr) => {
        if (err) {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ ok: false, error: stderr || err.message }));
          return;
        }
        const out = stdout.trim();
        if (out.startsWith("OK:")) {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ ok: true, text: out.slice(3) }));
        } else if (out.startsWith("ERR:")) {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ ok: false, error: out.slice(4) }));
        } else {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ ok: false, error: out || "执行失败，请确认 Excel 已打开。" }));
        }
      },
    );
  } catch (e) {
    res.writeHead(200, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ ok: false, error: e.message }));
  }
}

const server = http.createServer((req, res) => {
  if (req.method === "POST" && req.url === "/api/write") {
    return handleWrite(req, res);
  }
  return serveStatic(req, res);
});

server.listen(PORT, "127.0.0.1", () => {
  console.log("尺寸标注快捷输入工具已启动 -> http://127.0.0.1:" + PORT);
  console.log("请在 Excel 中打开工作表，选中单元格后操作。");
  console.log("按 Ctrl+C 停止服务。");
});

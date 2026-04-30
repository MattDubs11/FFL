const express = require('express');
const { exec } = require('child_process');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = 3000;

// homepage
app.get('/', (req, res) => {
  res.send(`
    <html>
      <head><title>MockStock</title></head>
      <body style="font-family: Arial; text-align:center; padding-top:50px;">
        <h1>MockStock Rulebook Generator</h1>
        <p>Click below to generate and download your file</p>
        <a href="/generate">
          <button style="padding:10px 20px; font-size:16px;">Generate & Download</button>
        </a>
      </body>
    </html>
  `);
});

// generate + download
app.get('/generate', (req, res) => {
  exec('node YOUR_ORIGINAL_FILENAME.js', (error) => {
    if (error) {
      res.send('Error generating file');
      return;
    }

    const filePath = path.join(__dirname, 'MockStock_Rules_and_Conventions.docx');

    if (!fs.existsSync(filePath)) {
      res.send('File not found. Check your script output path.');
      return;
    }

    res.download(filePath);
  });
});

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});

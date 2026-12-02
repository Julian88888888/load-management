const fs = require('fs');
const path = require('path');

const src = fs.readFileSync(path.join(__dirname, 'code.gs'), 'utf8');
const start = src.indexOf('var CARD_LABELS_');
const end = src.indexOf('function loadWorkers_');
eval(src.slice(start, end));

const cards = [
  { name: '1 Втулка', qty: '5', project: 'проект 1', date: '27.11.2026 08:00:00', steps: [
    { spec: 'Пило-відрізка', worker: 'Різальник' },
    { spec: 'Токарна', worker: 'Мороз' }
  ]},
  { name: '2 Шпонка', qty: '3', project: 'проект 2', date: '27.11.2026 08:00:00', steps: [
    { spec: 'Фрезерна', worker: 'Таня' }
  ]},
  { name: '3 Болт', qty: '8', project: 'проект 3', date: '27.11.2026 08:00:00', steps: [
    { spec: 'Токарно-револьверна', worker: 'Піскоструминник' }
  ]},
  { name: '4 Шестерня', qty: '2', project: 'проект 4', date: '27.11.2026 08:00:00', steps: [
    { spec: 'Шліфувальна', worker: 'Шліфувальник' },
    { spec: 'Слюсарна', worker: 'Слюсар' }
  ]}
];

const out = path.join(__dirname, '_preview_parts');
fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(path.join(out, '_rels'), { recursive: true });
fs.mkdirSync(path.join(out, 'word', '_rels'), { recursive: true });

const documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<w:body>' + docxPage_(cards, false, 1) + docxSectPr_() + '</w:body></w:document>';

fs.writeFileSync(path.join(out, '[Content_Types].xml'), docxContentTypes_(), 'utf8');
fs.writeFileSync(path.join(out, '_rels', '.rels'), docxRootRels_(), 'utf8');
fs.writeFileSync(path.join(out, 'word', 'document.xml'), documentXml, 'utf8');
fs.writeFileSync(path.join(out, 'word', '_rels', 'document.xml.rels'), docxDocumentRels_(), 'utf8');
fs.writeFileSync(path.join(out, 'word', 'styles.xml'), docxStyles_(), 'utf8');
console.log('ok', documentXml.length);

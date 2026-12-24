const express = require('express');
const multer = require('multer');
const JSZip = require('jszip');
const ExcelJS = require('exceljs');
const path = require('path');

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024 } });

app.use(express.json({ limit: '50mb' }));

// CORS for GitHub Pages calling a self-hosted Express backend
app.use((req, res, next) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET,POST,OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.sendStatus(204);
  next();
});

const staticDir = path.join(__dirname, 'docs');
app.use(express.static(staticDir));
app.use('/public', express.static(path.join(__dirname, 'public')));

// ---- vCard 解析与清洗 ----
function decodeQuotedPrintable(str, charset = 'utf-8') {
  const unfolded = str.replace(/=\r?\n/g, '');
  const bytes = [];
  for (let i = 0; i < unfolded.length; i++) {
    if (unfolded[i] === '=' && /^[0-9A-Fa-f]{2}$/.test(unfolded.slice(i + 1, i + 3))) {
      bytes.push(parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      bytes.push(unfolded.charCodeAt(i));
    }
  }
  try {
    return new TextDecoder(charset.toLowerCase()).decode(new Uint8Array(bytes));
  } catch {
    return new TextDecoder('utf-8', { fatal: false }).decode(new Uint8Array(bytes));
  }
}

function unfoldVCard(rawText) {
  return rawText.replace(/\r\n/g, '\n').replace(/\r/g, '\n').replace(/\n[ \t]/g, '');
}

function parseVCards(rawText, options = { stripPhoto: false, stripX: true }) {
  const unfolded = unfoldVCard(rawText);
  const blocks = unfolded.match(/BEGIN:VCARD[\s\S]*?END:VCARD/gi) || [];

  return blocks.map((block, index) => {
    const lines = block.split('\n').filter(Boolean);
    const contact = {
      id: index + 1,
      version: '3.0',
      fn: '',
      n: '',
      org: '',
      title: '',
      tels: [],
      emails: [],
      adr: '',
      bday: '',
      urls: [],
      note: '',
      photo: '',
      warnings: []
    };

    for (const line of lines) {
      const upper = line.toUpperCase();
      if (upper === 'BEGIN:VCARD' || upper === 'END:VCARD') continue;

      const colonIdx = line.indexOf(':');
      if (colonIdx === -1) continue;

      const propPart = line.slice(0, colonIdx);
      let valPart = line.slice(colonIdx + 1);
      const propName = propPart.split(';')[0].toUpperCase();
      const isQP = /ENCODING=QUOTED-PRINTABLE/i.test(propPart);
      const charsetMatch = propPart.match(/CHARSET=([^;]+)/i);

      if (isQP) {
        valPart = decodeQuotedPrintable(valPart, charsetMatch ? charsetMatch[1] : 'utf-8');
      }

      if (propName === 'PHOTO') {
        contact.photo = valPart.trim();
        if (options.stripPhoto) {
          contact.warnings.push('已剥离 PHOTO');
          contact.photo = '';
          continue;
        }
      }

      if (propName.startsWith('X-') && options.stripX) {
        contact.warnings.push(`已清理扩展字段 ${propName}`);
        continue;
      }

      if (propName === 'VERSION') contact.version = valPart.trim();
      else if (propName === 'FN') contact.fn = valPart.trim();
      else if (propName === 'N') contact.n = valPart.trim();
      else if (propName === 'ORG') contact.org = valPart.replace(/;/g, ' ').trim();
      else if (propName === 'TITLE') contact.title = valPart.trim();
      else if (propName === 'TEL') {
        const num = valPart.trim();
        if (num) contact.tels.push(num);
      } else if (propName === 'EMAIL') {
        const mail = valPart.trim();
        if (mail) contact.emails.push(mail);
      } else if (propName === 'ADR') contact.adr = valPart.replace(/;/g, ' ').trim();
      else if (propName === 'BDAY') contact.bday = valPart.trim();
      else if (propName === 'URL') contact.urls.push(valPart.trim());
      else if (propName === 'NOTE') contact.note = valPart.replace(/\\n/gi, ' ').trim();
    }

    if (!contact.fn) {
      contact.fn = contact.n.replace(/;/g, '').trim() || contact.tels[0] || contact.emails[0] || `未命名_${contact.id}`;
      contact.warnings.push('原缺少 FN，已自动补齐');
    }

    return contact;
  });
}

function normPhone(p) {
  return String(p || '').replace(/[^\d]/g, '').replace(/^86(?=\d{11}$)/, '');
}

function escapeVCard(v) {
  return String(v || '').replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/;/g, '\\;').replace(/,/g, '\\,');
}

function toVCardString(c, version = '3.0') {
  const lines = ['BEGIN:VCARD'];
  lines.push(`VERSION:${version}`);
  const nVal = c.n || `${c.fn};;;;`;
  lines.push(`N:${nVal}`);
  lines.push(`FN:${escapeVCard(c.fn)}`);
  if (c.org) lines.push(`ORG:${escapeVCard(c.org)}`);
  if (c.title) lines.push(`TITLE:${escapeVCard(c.title)}`);
  for (const t of (c.tels || [])) {
    if (String(t || '').trim()) lines.push(`TEL;TYPE=CELL:${String(t).trim()}`);
  }
  for (const e of (c.emails || [])) {
    if (String(e || '').trim()) lines.push(`EMAIL;TYPE=INTERNET:${String(e).trim()}`);
  }
  if (c.adr) lines.push(`ADR:;;${escapeVCard(c.adr)};;;;`);
  if (c.bday) lines.push(`BDAY:${String(c.bday).replace(/-/g, '')}`);
  for (const u of (c.urls || [])) {
    if (String(u || '').trim()) lines.push(`URL:${String(u).trim()}`);
  }
  if (c.note) lines.push(`NOTE:${escapeVCard(c.note)}`);
  if (c.photo && version !== '4.0') {
    const cleanB64 = String(c.photo).replace(/^data:image\/[a-zA-Z]+;base64,/i, '').replace(/\s+/g, '');
    if (cleanB64.length > 20) lines.push(`PHOTO;ENCODING=BASE64;JPEG:${cleanB64}`);
  }
  lines.push('END:VCARD');
  return lines.join('\r\n');
}

function csvEscape(v) {
  const s = String(v ?? '');
  return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

function safeName(name, fallback) {
  const s = String(name || fallback || 'contact').replace(/[\\/:*?"<>|]/g, '_').trim();
  return s || fallback || 'contact';
}

function sanitizeFilename(name, fallback) {
  const raw = String(name || '').trim();
  const base = raw.replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, '_');
  return base || fallback;
}

app.get('/api/health', (req, res) => {
  res.json({ ok: true, mode: 'backend' });
});

app.post('/api/parse', upload.single('vcf'), (req, res) => {
  try {
    const file = req.file;
    if (!file) return res.status(400).json({ error: '请先选择 .vcf 文件' });

    const stripPhoto = req.body.stripPhoto === 'true';
    const stripX = req.body.stripX !== 'false';
    const rawText = file.buffer.toString('utf8');
    const contacts = parseVCards(rawText, { stripPhoto, stripX });

    const phoneMap = new Map();
    contacts.forEach((c) => {
      c.tels.forEach((t) => {
        const k = normPhone(t);
        if (!k) return;
        phoneMap.set(k, (phoneMap.get(k) || 0) + 1);
      });
    });
    const duplicatePhones = [...phoneMap.entries()].filter(([, cnt]) => cnt > 1).length;
    const photoCount = contacts.filter((c) => !!c.photo).length;

    res.json({
      total: contacts.length,
      duplicatePhones,
      photoCount,
      contacts
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/export', async (req, res) => {
  try {
    const { format, contacts = [], chunkSize = 250, filename = '' } = req.body;
    if (!Array.isArray(contacts) || contacts.length === 0) {
      return res.status(400).json({ error: '没有可导出的联系人数据' });
    }

    if (format === 'vcf-4.0' || format === 'vcf-3.0' || format === 'vcf-2.1') {
      const ver = format === 'vcf-2.1' ? '2.1' : format === 'vcf-4.0' ? '4.0' : '3.0';
      const content = contacts.map((c) => toVCardString(c, ver)).join('\r\n') + '\r\n';
      const outName = sanitizeFilename(filename, `contacts_v${ver}`);
      res.setHeader('Content-Type', 'text/vcard; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.vcf"`);
      return res.send(content);
    }

    if (format === 'zip-chunks' || format === 'zip-individual') {
      const zip = new JSZip();
      if (format === 'zip-chunks') {
        const size = Math.max(50, Number(chunkSize) || 250);
        for (let i = 0; i < contacts.length; i += size) {
          const part = contacts.slice(i, i + size);
          const vcf = part.map((c) => toVCardString(c, '3.0')).join('\r\n') + '\r\n';
          zip.file(`part_${String(Math.floor(i / size) + 1).padStart(2, '0')}_${part.length}.vcf`, vcf);
        }
      } else {
        contacts.forEach((c, idx) => {
          zip.file(`${String(idx + 1).padStart(4, '0')}_${safeName(c.fn, `contact_${idx + 1}`)}.vcf`, toVCardString(c, '3.0') + '\r\n');
        });
      }
      const buf = await zip.generateAsync({ type: 'nodebuffer' });
      const outName = sanitizeFilename(filename, format === 'zip-chunks' ? 'contacts_chunks' : 'contacts_individual');
      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.zip"`);
      return res.send(buf);
    }

    if (format === 'zip-photos') {
      const zip = new JSZip();
      let count = 0;
      contacts.forEach((c, idx) => {
        if (!c.photo) return;
        const cleanB64 = String(c.photo).replace(/^data:image\/[a-zA-Z]+;base64,/i, '').replace(/\s+/g, '');
        if (cleanB64.length > 20) {
          zip.file(`${String(idx + 1).padStart(4, '0')}_${safeName(c.fn, 'photo')}.jpg`, Buffer.from(cleanB64, 'base64'));
          count++;
        }
      });
      if (count === 0) return res.status(400).json({ error: '当前联系人中没有可提取的头像（若勾选了“剥离头像”，请取消后重新解析）' });
      const buf = await zip.generateAsync({ type: 'nodebuffer' });
      const outName = sanitizeFilename(filename, 'contact_photos');
      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.zip"`);
      return res.send(buf);
    }

    if (format === 'xlsx') {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Contacts');
      ws.columns = [
        { header: 'Name', key: 'fn', width: 22 },
        { header: 'Organization', key: 'org', width: 24 },
        { header: 'Title', key: 'title', width: 18 },
        { header: 'Phone', key: 'phone', width: 24 },
        { header: 'Email', key: 'email', width: 26 },
        { header: 'Address', key: 'adr', width: 30 },
        { header: 'Birthday', key: 'bday', width: 14 },
        { header: 'URL', key: 'url', width: 26 },
        { header: 'Note', key: 'note', width: 34 }
      ];
      contacts.forEach((c) => {
        ws.addRow({
          fn: c.fn,
          org: c.org,
          title: c.title,
          phone: (c.tels || []).join(' / '),
          email: (c.emails || []).join(' / '),
          adr: c.adr,
          bday: c.bday,
          url: (c.urls || []).join(' / '),
          note: c.note
        });
      });
      const buf = await wb.xlsx.writeBuffer();
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.xlsx"`);
      return res.send(Buffer.from(buf));
    }

    if (format === 'csv-all' || format === 'csv-phones' || format === 'csv-emails' || format === 'tsv') {
      const sep = format === 'tsv' ? '\t' : ',';
      const ext = format === 'tsv' ? 'tsv' : 'csv';
      let lines = [];
      if (format === 'csv-phones') {
        lines = ['Name,Phone'];
        contacts.forEach((c) => (c.tels || []).forEach((t) => lines.push(`${csvEscape(c.fn)},${csvEscape(t)}`)));
      } else if (format === 'csv-emails') {
        lines = ['Name,Email'];
        contacts.forEach((c) => (c.emails || []).forEach((e) => lines.push(`${csvEscape(c.fn)},${csvEscape(e)}`)));
      } else {
        const headers = ['Name', 'Organization', 'Title', 'Phone', 'Email', 'Address', 'Birthday', 'URL', 'Note'];
        lines = [
          headers.join(sep),
          ...contacts.map((c) =>
            [c.fn, c.org, c.title, (c.tels || []).join(' / '), (c.emails || []).join(' / '), c.adr, c.bday, (c.urls || []).join(' / '), c.note]
              .map((v) => (sep === ',' ? csvEscape(v) : String(v || '').replace(/\t/g, ' ')))
              .join(sep)
          )
        ];
      }
      const outName = sanitizeFilename(filename, `contacts_${format}`);
      res.setHeader('Content-Type', `text/${ext}; charset=utf-8`);
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.${ext}"`);
      return res.send('\uFEFF' + lines.join('\r\n'));
    }

    if (format === 'json') {
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.json"`);
      return res.send(JSON.stringify(contacts, null, 2));
    }

    if (format === 'yaml') {
      const q = (s) => JSON.stringify(String(s || ''));
      const yaml = contacts
        .map(
          (c) =>
            `- name: ${q(c.fn)}\n  org: ${q(c.org)}\n  phones: [${(c.tels || []).map(q).join(', ')}]\n  emails: [${(c.emails || []).map(q).join(', ')}]\n  note: ${q(c.note)}`
        )
        .join('\n');
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.yaml"`);
      return res.send(yaml + '\n');
    }

    if (format === 'xml') {
      const esc = (s) => String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
      const xml = `<?xml version="1.0" encoding="UTF-8"?>\n<contacts>\n${contacts
        .map(
          (c) =>
            `  <contact><name>${esc(c.fn)}</name><org>${esc(c.org)}</org><phones>${esc(
              (c.tels || []).join(', ')
            )}</phones><emails>${esc((c.emails || []).join(', '))}</emails></contact>`
        )
        .join('\n')}\n</contacts>`;
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Type', 'application/xml; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.xml"`);
      return res.send(xml);
    }

    if (format === 'html') {
      const rows = contacts
        .map(
          (c) =>
            `<div style="border:1px solid #ddd;padding:10px;margin:6px;border-radius:4px"><b>${c.fn}</b><br/>电话：${(c.tels || []).join(', ')}<br/>邮箱：${(c.emails || []).join(', ')}<br/>单位：${c.org}</div>`
        )
        .join('');
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Type', 'text/html; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.html"`);
      return res.send(`<!doctype html><meta charset="utf-8"><title>Contacts</title>${rows}`);
    }

    if (format === 'md') {
      const rows = contacts
        .map((c) => `| ${c.fn} | ${(c.tels || []).join(', ')} | ${(c.emails || []).join(', ')} | ${c.org} |`)
        .join('\n');
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Type', 'text/markdown; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.md"`);
      return res.send(`# 通讯录 (${contacts.length})\n\n| 姓名 | 电话 | 邮箱 | 单位 |\n| --- | --- | --- | --- |\n${rows}\n`);
    }

    if (format === 'tex') {
      const esc = (s) => String(s || '').replace(/([%$#&_{}])/g, '\\$1');
      const rows = contacts.map((c) => `${esc(c.fn)} & ${esc((c.tels || []).join(', '))} & ${esc((c.emails || []).join(', '))} \\\\`).join('\n');
      const tex = `\begin{tabular}{lll}\n姓名 & 电话 & 邮箱 \\\\ \hline\n${rows}\n\end{tabular}\n`;
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.tex"`);
      return res.send(tex);
    }

    if (format === 'sql') {
      const q = (s) => `'${String(s || '').replace(/'/g, "''")}'`;
      const sql = [
        'CREATE TABLE IF NOT EXISTS contacts (id INTEGER PRIMARY KEY, name TEXT, org TEXT, phone TEXT, email TEXT);',
        ...contacts.map(
          (c, i) => `INSERT INTO contacts (id, name, org, phone, email) VALUES (${i + 1}, ${q(c.fn)}, ${q(c.org)}, ${q((c.tels || []).join(', '))}, ${q((c.emails || []).join(', '))});`
        )
      ].join('\n');
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.sql"`);
      return res.send(sql);
    }

    if (format === 'ics') {
      const events = contacts
        .filter((c) => c.bday)
        .map((c, i) => {
          const d = String(c.bday).replace(/\D/g, '').slice(-8);
          return `BEGIN:VEVENT\r\nUID:bday-${i}@vcfstudio\r\nDTSTART;VALUE=DATE:${d.length === 8 ? d : '2000' + d.slice(-4)}\r\nSUMMARY:${c.fn} 生日\r\nEND:VEVENT`;
        })
        .join('\r\n');
      const ics = `BEGIN:VCALENDAR\r\nVERSION:2.0\r\n${events}\r\nEND:VCALENDAR\r\n`;
      const outName = sanitizeFilename(filename, 'birthdays');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.ics"`);
      return res.send(ics);
    }

    if (format === 'ldif') {
      const content = contacts
        .map((c) => {
          const lines = [
            'objectclass: top',
            'objectclass: person',
            'objectclass: organizationalPerson',
            'objectclass: inetOrgPerson',
            `cn: ${c.fn}`,
            `displayName: ${c.fn}`
          ];
          if (c.emails?.[0]) lines.push(`mail: ${c.emails[0]}`);
          if (c.tels?.[0]) lines.push(`mobile: ${c.tels[0]}`);
          if (c.org) lines.push(`o: ${c.org}`);
          return lines.join('\n');
        })
        .join('\n\n') + '\n';
      const outName = sanitizeFilename(filename, 'contacts');
      res.setHeader('Content-Disposition', `attachment; filename="${outName}.ldif"`);
      return res.send(content);
    }

    let txt = '';
    if (format === 'txt-phones') txt = [...new Set(contacts.flatMap((c) => c.tels || []))].join('\n');
    else if (format === 'txt-emails') txt = [...new Set(contacts.flatMap((c) => c.emails || []))].join('\n');
    else if (format === 'txt-urls') txt = [...new Set(contacts.flatMap((c) => c.urls || []))].join('\n');
    else txt = contacts.map((c) => `${c.fn} | ${(c.tels || []).join(', ')} | ${(c.emails || []).join(', ')} | ${c.org}`).join('\n');
    const outName = sanitizeFilename(filename, `contacts_${format}`);
    res.setHeader('Content-Disposition', `attachment; filename="${outName}.txt"`);
    return res.send(txt);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`VCF Studio running at http://localhost:${PORT} (static: ${staticDir})`));

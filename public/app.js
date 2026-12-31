/* Spada Office — open-source office suite: doc Q&A, one-sentence PPT (real .pptx), conversion, templates */
(() => {
  'use strict';
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const uid = () => Math.random().toString(36).slice(2, 8);
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  function loadJSON(k, f) { try { return JSON.parse(localStorage.getItem(k)) ?? f; } catch { return f; } }
  function saveJSON(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* quota */ } }
  function toast(msg) {
    const el = $('#toast');
    el.textContent = msg; el.hidden = false;
    clearTimeout(toast._t);
    toast._t = setTimeout(() => { el.hidden = true; }, 2400);
  }

  /* ================= settings ================= */
  const LS = { settings: 'spada-office:settings' };
  const DEFAULT_CFG = { baseUrl: '', apiKey: '', apiStyle: 'openai', model: '', temperature: 0.4, maxTokens: 4096, topP: 1, system: '' };
  let cfg = { ...DEFAULT_CFG, ...loadJSON(LS.settings, {}) };
  let serverCfg = {};
  function isConfigured() { return Boolean(cfg.baseUrl && cfg.model) && location.protocol.startsWith('http'); }

  async function ask(messages, system, stream = false) {
    const res = await fetch('/api/chat', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ baseUrl: cfg.baseUrl, apiKey: cfg.apiKey, apiStyle: cfg.apiStyle, model: cfg.model, temperature: Number(cfg.temperature), maxTokens: Number(cfg.maxTokens), topP: Number(cfg.topP), system, messages, stream }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
    return data.content || '';
  }
  function tryJson(text, open = '{', close = '}') {
    const raw = String(text || '');
    const s = raw.indexOf(open); const e = raw.lastIndexOf(close);
    if (s < 0 || e <= s) return null;
    try { return JSON.parse(raw.slice(s, e + 1)); } catch { return null; }
  }

  /* ================= markdown → html ================= */
  function inlineMd(s) {
    return s
      .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
      .replace(/\*([^*\n]+)\*/g, '<em>$1</em>')
      .replace(/`([^`\n]+)`/g, '<code>$1</code>')
      .replace(/\[([^\]]+)\]\((https?:[^)\s]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>');
  }
  function mdToHtml(src) {
    const blocks = [];
    let t = String(src ?? '').replace(/```(\w+)?[ \t]*\n?([\s\S]*?)```/g, (m, lang, code) => {
      blocks.push(code.replace(/\n$/, ''));
      return `\n@@CODE${blocks.length - 1}@@\n`;
    });
    const lines = t.split('\n');
    const out = [];
    let listType = null;
    const close = () => { if (listType) { out.push(`</${listType}>`); listType = null; } };
    for (const raw of lines) {
      const line = raw.replace(/\s+$/, '');
      const cm = line.trim().match(/^@@CODE(\d+)@@$/);
      if (cm) { close(); out.push(`<pre>${esc(blocks[Number(cm[1])])}</pre>`); continue; }
      if (!line.trim()) { close(); continue; }
      let m;
      if ((m = line.match(/^###\s+(.*)/))) { close(); out.push(`<h3>${inlineMd(esc(m[1]))}</h3>`); continue; }
      if ((m = line.match(/^##\s+(.*)/))) { close(); out.push(`<h2>${inlineMd(esc(m[1]))}</h2>`); continue; }
      if ((m = line.match(/^#\s+(.*)/))) { close(); out.push(`<h1>${inlineMd(esc(m[1]))}</h1>`); continue; }
      if ((m = line.match(/^\s*[-*]\s+(.*)/))) {
        if (listType !== 'ul') { close(); out.push('<ul>'); listType = 'ul'; }
        out.push(`<li>${inlineMd(esc(m[1]))}</li>`); continue;
      }
      if ((m = line.match(/^\s*\d+[.)]\s+(.*)/))) {
        if (listType !== 'ol') { close(); out.push('<ol>'); listType = 'ol'; }
        out.push(`<li>${inlineMd(esc(m[1]))}</li>`); continue;
      }
      close();
      out.push(`<p>${inlineMd(esc(line))}</p>`);
    }
    close();
    return out.join('\n');
  }

  /* ================= ZIP writer (store, UTF-8) ================= */
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  function buildZip(files, mime = 'application/zip') {
    const enc = new TextEncoder();
    const parts = []; const central = [];
    let offset = 0;
    const now = new Date();
    const dosTime = ((now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1)) & 0xFFFF;
    const dosDate = (((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xFFFF;
    for (const f of files) {
      const name = enc.encode(f.name);
      const data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
      const crc = crc32(data);
      const lh = new Uint8Array(30 + name.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, 0x0800, true);
      lv.setUint16(8, 0, true); lv.setUint16(10, dosTime, true); lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true); lv.setUint32(18, data.length, true); lv.setUint32(22, data.length, true);
      lv.setUint16(26, name.length, true); lv.setUint16(28, 0, true);
      lh.set(name, 30);
      const ch = new Uint8Array(46 + name.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true); cv.setUint16(10, 0, true); cv.setUint16(12, dosTime, true); cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true); cv.setUint32(20, data.length, true); cv.setUint32(24, data.length, true);
      cv.setUint16(28, name.length, true); cv.setUint16(30, 0, true); cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true); cv.setUint16(36, 0, true); cv.setUint32(38, 0, true); cv.setUint32(42, offset, true);
      ch.set(name, 46);
      parts.push(lh, data); central.push(ch);
      offset += lh.length + data.length;
    }
    let cdSize = 0;
    for (const c of central) cdSize += c.length;
    const end = new Uint8Array(22);
    const ev = new DataView(end.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, files.length, true); ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true); ev.setUint32(16, offset, true);
    return new Blob([...parts, ...central, end], { type: mime });
  }

  /* ================= minimal PPTX generator ================= */
  const P_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const SLIDE_W = 12192000, SLIDE_H = 6858000;
  const EMU = (inches) => Math.round(inches * 914400);
  function xmlEsc(s) {
    return String(s ?? '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  const PPT_THEMES = {
    '商务简约': { primary: '2F5BFF', dark: '101E3C', bg: 'FFFFFF', title: '0F1C33', body: '334155', sub: 'C7D2FE' },
    '科技发布': { primary: '22D3EE', dark: '0B1220', bg: '0F172A', title: 'F1F5F9', body: 'CBD5E1', sub: 'A5F3FC' },
    '清新教学': { primary: '16A34A', dark: '14532D', bg: 'FFFFFF', title: '14351F', body: '334155', sub: 'DCFCE7' },
  };
  function rPr({ size = 2000, bold = false, color = '334155' }) {
    return `<a:rPr lang="zh-CN" sz="${size}"${bold ? ' b="1"' : ''} dirty="0"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr>`;
  }
  function aPara(text, props, opts = {}) {
    let pPr = '';
    if (opts.bullet) pPr = '<a:pPr marL="342900" indent="-285750"><a:spcBef><a:spcPts val="700"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>';
    else if (opts.align) pPr = `<a:pPr algn="${opts.align}"><a:spcBef><a:spcPts val="500"/></a:spcBef></a:pPr>`;
    return `<a:p>${pPr}<a:r>${props}<a:t>${xmlEsc(text)}</a:t></a:r></a:p>`;
  }
  function spText(id, name, x, y, w, h, paras, anchor = 't') {
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="45720" tIns="45720" rIns="45720" bIns="45720" anchor="${anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`;
  }
  function spRect(id, name, x, y, w, h, color) {
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`;
  }
  function slideXml(slide, idx, total, th) {
    const shapes = [];
    let id = 2;
    if (idx === 0) {
      shapes.push(spRect(id++, 'bg', 0, 0, SLIDE_W, SLIDE_H, th.dark));
      shapes.push(spRect(id++, 'accent', EMU(0.85), EMU(1.95), EMU(1.3), EMU(0.11), th.primary));
      shapes.push(spText(id++, 'title', EMU(0.85), EMU(2.25), EMU(11.3), EMU(1.7), aPara(slide.title, rPr({ size: 3800, bold: true, color: 'FFFFFF' }))));
      if (slide.bullets[0]) shapes.push(spText(id++, 'sub', EMU(0.85), EMU(4.2), EMU(11.2), EMU(1.0), aPara(slide.bullets[0], rPr({ size: 1800, color: th.sub }))));
      shapes.push(spText(id++, 'foot', EMU(0.85), EMU(6.6), EMU(11.4), EMU(0.4), aPara('Spada Office · 一键生成', rPr({ size: 1000, color: '94A3B8' }))));
    } else if (idx === total - 1) {
      shapes.push(spRect(id++, 'bg', 0, 0, SLIDE_W, SLIDE_H, th.dark));
      shapes.push(spRect(id++, 'accent', SLIDE_W / 2 - EMU(0.6), EMU(2.1), EMU(1.2), EMU(0.1), th.primary));
      shapes.push(spText(id++, 'title', EMU(0.85), EMU(2.5), EMU(11.6), EMU(1.5), aPara(slide.title, rPr({ size: 3600, bold: true, color: 'FFFFFF' }), { align: 'ctr' }), 'ctr'));
      if (slide.bullets[0]) shapes.push(spText(id++, 'sub', EMU(0.85), EMU(4.25), EMU(11.6), EMU(0.9), aPara(slide.bullets[0], rPr({ size: 1800, color: th.sub }), { align: 'ctr' })));
    } else {
      shapes.push(spRect(id++, 'bg', 0, 0, SLIDE_W, SLIDE_H, th.bg));
      shapes.push(spRect(id++, 'topbar', 0, 0, SLIDE_W, EMU(0.11), th.primary));
      shapes.push(spRect(id++, 'dot', EMU(0.78), EMU(0.66), EMU(0.16), EMU(0.16), th.primary));
      shapes.push(spText(id++, 'title', EMU(1.05), EMU(0.52), EMU(10.9), EMU(0.8), aPara(slide.title, rPr({ size: 2800, bold: true, color: th.title }))));
      shapes.push(spRect(id++, 'rule', EMU(0.8), EMU(1.38), EMU(1.35), EMU(0.045), th.primary));
      if (slide.bullets.length) {
        const paras = slide.bullets.slice(0, 7).map((b) => aPara(b, rPr({ size: 1700, color: th.body }), { bullet: true })).join('');
        shapes.push(spText(id++, 'body', EMU(0.85), EMU(1.7), EMU(11.7), EMU(4.45), paras));
      }
      shapes.push(spText(id++, 'page', EMU(11.25), EMU(6.72), EMU(1.0), EMU(0.35), aPara(`${idx + 1} / ${total}`, rPr({ size: 1000, color: '94A3B8' }))));
    }
    const spTree = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.join('')}`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld ${P_NS}><p:cSld><p:spTree>${spTree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  }

  function buildPptx(slides, styleName) {
    const th = PPT_THEMES[styleName] || PPT_THEMES['商务简约'];
    const n = slides.length;
    const files = [];
    const overrides = slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('');
    files.push({ name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${overrides}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>` });
    files.push({ name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>` });
    files.push({ name: 'docProps/core.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xmlEsc(slides[0]?.title || '演示文稿')}</dc:title><dc:creator>Spada Office</dc:creator><cp:lastModifiedBy>Spada Office</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-12-31T00:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-12-31T00:00:00Z</dcterms:modified></cp:coreProperties>` });
    files.push({ name: 'docProps/app.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Spada Office</Application><Slides>${n}</Slides><PresentationFormat>Widescreen</PresentationFormat></Properties>` });
    const sldIds = slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('');
    files.push({ name: 'ppt/presentation.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation ${P_NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${sldIds}</p:sldIdLst><p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>` });
    const presRels = slides.map((_, i) => `<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join('');
    files.push({ name: 'ppt/_rels/presentation.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>${presRels}</Relationships>` });
    const emptyTree = '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>';
    files.push({ name: 'ppt/slideMasters/slideMaster1.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster ${P_NS}><p:cSld>${emptyTree}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>` });
    files.push({ name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>` });
    files.push({ name: 'ppt/slideLayouts/slideLayout1.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout ${P_NS} type="blank" preserve="1"><p:cSld name="Blank">${emptyTree}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>` });
    files.push({ name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>` });
    files.push({ name: 'ppt/theme/theme1.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Spada"><a:themeElements><a:clrScheme name="Spada"><a:dk1><a:srgbClr val="1F2430"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="${th.dark}"/></a:dk2><a:lt2><a:srgbClr val="F4F7FC"/></a:lt2><a:accent1><a:srgbClr val="${th.primary}"/></a:accent1><a:accent2><a:srgbClr val="0EA5A5"/></a:accent2><a:accent3><a:srgbClr val="F59E0B"/></a:accent3><a:accent4><a:srgbClr val="8B5CF6"/></a:accent4><a:accent5><a:srgbClr val="E8436B"/></a:accent5><a:accent6><a:srgbClr val="64748B"/></a:accent6><a:hlink><a:srgbClr val="${th.primary}"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink></a:clrScheme><a:fontScheme name="Spada"><a:majorFont><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Spada"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>` });
    slides.forEach((s, i) => {
      files.push({ name: `ppt/slides/slide${i + 1}.xml`, data: slideXml(s, i, n, th) });
      files.push({ name: `ppt/slides/_rels/slide${i + 1}.xml.rels`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>` });
    });
    return buildZip(files, 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
  }

  /* ================= minimal DOCX generator ================= */
  function buildDocx(mdText, title = '文档') {
    const body = [];
    const addP = (text, style) => {
      const pPr = style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : '';
      body.push(`<w:p>${pPr}<w:r><w:t xml:space="preserve">${xmlEsc(text)}</w:t></w:r></w:p>`);
    };
    let inCode = false;
    for (const line of String(mdText).replace(/\r\n/g, '\n').split('\n')) {
      if (/^```/.test(line.trim())) { inCode = !inCode; continue; }
      if (inCode) { addP(line || ' ', 'CodeBlock'); continue; }
      if (/^###\s+/.test(line)) addP(line.replace(/^###\s+/, ''), 'Heading3');
      else if (/^##\s+/.test(line)) addP(line.replace(/^##\s+/, ''), 'Heading2');
      else if (/^#\s+/.test(line)) addP(line.replace(/^#\s+/, ''), 'Heading1');
      else if (/^\s*[-*]\s+/.test(line)) addP('• ' + line.replace(/^\s*[-*]\s+/, ''), 'ListLine');
      else if (/^\s*\d+[.)]\s+/.test(line)) addP(line.trim(), 'ListLine');
      else if (!line.trim()) continue;
      else addP(line.replace(/\*\*([^*]+)\*\*/g, '$1').replace(/`([^`]+)`/g, '$1'), 'Normal');
    }
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr></w:body></w:document>`;
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:color w:val="0F1C33"/><w:sz w:val="38"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:color w:val="2F5BFF"/><w:sz w:val="30"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:color w:val="0F1C33"/><w:sz w:val="26"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListLine"><w:name w:val="List Line"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="CodeBlock"><w:name w:val="Code Block"/><w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="20"/><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/></w:rPr></w:style></w:styles>`;
    const files = [
      { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>` },
      { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>` },
      { name: 'docProps/core.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xmlEsc(title)}</dc:title><dc:creator>Spada Office</dc:creator></cp:coreProperties>` },
      { name: 'word/document.xml', data: docXml },
      { name: 'word/styles.xml', data: stylesXml },
      { name: 'word/_rels/document.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    ];
    return buildZip(files, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  }

  function buildHtmlDoc(mdText, title = '文档') {
    return `<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8"><title>${esc(title)}</title><style>body{font-family:-apple-system,"Microsoft YaHei",sans-serif;max-width:820px;margin:48px auto;padding:0 24px;line-height:1.8;color:#1f2a3a}h1{font-size:28px}h2{font-size:21px;color:#2f5bff;margin-top:28px}code{background:#eef3ff;padding:2px 6px;border-radius:4px;font-size:0.92em}pre{background:#0f1c33;color:#dbe7ff;padding:14px 16px;border-radius:10px;overflow:auto}table{border-collapse:collapse}td,th{border:1px solid #dbe3ef;padding:6px 10px}</style></head><body>${mdToHtml(mdText)}</body></html>`;
  }

  /* ================= state ================= */
  const PAGES = {
    docqa: ['文档问答', '上传资料，基于原文回答问题并标注来源。'],
    ppt: ['一句话 PPT', '输入一句主题，自动生成大纲与可编辑的 .pptx 文件。'],
    convert: ['文档转换', 'Markdown / 纯文本 与 HTML、DOCX 之间互转。'],
    templates: ['办公模板', '8 类高频办公文档，一键载入后可直接转换下载。'],
  };
  let view = 'docqa';

  const SEED_DOCS = [
    { id: uid(), name: '2026 年度产品规划（节选）', chunks: [
      '2026 年产品线的核心目标是完成 AI 办公套件从 0 到 1：上半年发布文档问答与一句话 PPT 两个工具，下半年补齐文档转换与模板中心，全年累计 5 万注册用户、1 万周活。',
      '预算方面，研发投入 420 万元，市场投放 180 万元，服务器与模型调用成本 100 万元，合计 700 万元。',
      '关键里程碑：3 月完成 MVP 内测，6 月正式发布 1.0，9 月上线团队协作空间，12 月完成企业版与私有化部署验证。',
      '团队配置：产品 3 人、设计 2 人、前端 5 人、后端 4 人、测试 2 人、运营 2 人，共 18 人。核心指标按季度复盘，北极星指标为周活跃团队数。',
    ] },
    { id: uid(), name: '新员工入职手册', chunks: [
      '入职第一天需在前台领取工牌与电脑，完成账号开通后加入部门群，并在 17:00 前完成信息安全与合规培训。',
      '试用期为 3 个月，转正需要完成至少一个完整项目交付，并由直属上级与部门负责人共同评估。',
      '年假按入职年限计算：满 1 年 5 天，满 3 年 10 天，满 5 年 15 天；请假需提前 3 个工作日在系统提交申请。',
    ] },
  ];
  let docs = loadJSON('spada-office:docs', null) || SEED_DOCS;
  let activeDocId = docs[0]?.id || null;

  let qaMessages = [
    { role: 'user', content: '2026 年的核心目标和关键里程碑是什么？' },
    { role: 'ai', content: '2026 年产品线的核心目标是完成 **AI 办公套件从 0 到 1**：\n- 上半年发布文档问答与一句话 PPT 两个工具\n- 下半年补齐文档转换与模板中心\n- 全年累计 **5 万注册用户、1 万周活**\n\n关键里程碑：3 月完成 MVP 内测，6 月正式发布 1.0，9 月上线团队协作空间，12 月完成企业版与私有化部署验证。', cites: ['2026 年度产品规划（节选） · 第 1 段', '2026 年度产品规划（节选） · 第 3 段'] },
  ];

  const SEED_SLIDES = () => ([
    { title: '2026 年度产品规划', bullets: ['AI 办公套件从 0 到 1 · 产品规划汇报', '汇报人：产品部 · 2026-12'] },
    { title: '目录', bullets: ['市场背景与机会', '产品策略与定位', '年度路线图', '关键指标与预算', '组织与行动计划'] },
    { title: '市场背景：办公 AI 进入普及期', bullets: ['目标用户：中小企业与个人知识工作者，规模超 4 亿', '高频刚需场景集中在文档问答、PPT 制作与格式转换', '现有工具普遍存在模型绑定、导出受限、协作缺失等问题', '未来 12 个月是建立品牌认知的关键窗口期'] },
    { title: '产品策略：一个入口，四个高频工具', bullets: ['文档问答：上传即问，回答标注来源', '一句话 PPT：大纲直出可编辑 .pptx', '文档转换：Markdown / DOCX / HTML 互转', '模板中心：沉淀高频办公模板，提升留存'] },
    { title: '年度路线图', bullets: ['Q1：MVP 内测，跑通文档问答与 PPT 导出', 'Q2：正式发布 1.0，开放文档转换', 'Q3：上线团队协作空间与模板中心', 'Q4：企业版与私有化部署验证'] },
    { title: '关键指标与预算', bullets: ['全年注册用户 5 万，周活 1 万，付费转化率 4%', '研发 420 万，市场 180 万，算力 100 万，合计 700 万', '单位获客成本目标 ≤ 30 元，次月留存 ≥ 35%'] },
    { title: '行动计划', bullets: ['1 月：完成需求冻结与原型评审', '3 月：MVP 内测并收集 200 份反馈', '6 月：1.0 发布，联动渠道做首发', '9 月：协作空间灰度发布'] },
    { title: '谢谢聆听', bullets: ['Q&A · 欢迎提出建议'] },
  ]);
  let slides = SEED_SLIDES();
  let pptStyle = '商务简约';
  let pptTopic = '2026 年度产品规划：AI 办公套件从 0 到 1';

  const TEMPLATES = [
    { id: 'weekly', ico: '🗓️', name: '周报', tag: '汇报', desc: '本周完成 / 下周计划 / 风险与需要支持', md: '# 工作周报（2026-12-28 ~ 2027-01-03）\n\n## 本周完成\n- 完成文档问答模块联调并上线灰度\n- 修复导出 .pptx 的 3 个兼容性问题\n- 输出 12 月运营数据复盘\n\n## 下周计划\n- 上线模板中心首版\n- 推进企业版权限方案评审\n\n## 风险与需要支持\n- 服务器配额紧张，需协调扩容\n- 设计资源排期冲突，预计延后 2 天' },
    { id: 'meeting', ico: '📝', name: '会议纪要', tag: '协作', desc: '议题 / 结论 / 待办与负责人 / 截止时间', md: '# 项目周例会纪要\n\n- 时间：2026-12-31 10:00-11:00\n- 参会人：产品、研发、设计、运营\n\n## 议题一：1.0 发布范围\n结论：文档问答、一句话 PPT、文档转换进入 1.0；模板中心顺延到 1.1。\n\n## 议题二：上线时间\n结论：1 月 15 日冻结需求，2 月 10 日灰度，2 月 28 日正式发布。\n\n## 待办事项\n- [ ] 输出发布检查清单 —— 负责人：产品 —— 截止 1 月 10 日\n- [ ] 完成压测报告 —— 负责人：后端 —— 截止 1 月 20 日' },
    { id: 'proposal', ico: '📋', name: '项目立项书', tag: '立项', desc: '背景 / 目标 / 范围 / 预算 / 里程碑 / 风险', md: '# 项目立项书：AI 办公套件 1.0\n\n## 项目背景\n办公场景中文档处理与 PPT 制作耗时占比高，现有工具模型绑定、导出受限。\n\n## 项目目标\n- 上线 3 个高频工具，首月获取 5000 名注册用户\n- 核心流程完成率 ≥ 80%\n\n## 项目范围\n包含文档问答、一句话 PPT、文档转换；不包含团队协作与移动端。\n\n## 预算与里程碑\n- 预算：120 万元\n- 里程碑：1 月需求冻结，2 月灰度，3 月正式发布\n\n## 风险\n- 模型接口稳定性风险：增加重试与降级提示\n- 排期风险：砍掉低优先级需求，保证核心链路' },
    { id: 'report', ico: '📈', name: '述职报告', tag: '个人', desc: '业绩回顾 / 关键项目 / 不足与改进 / 下阶段规划', md: '# 2026 年度述职报告\n\n## 一、年度业绩回顾\n- 负责两条产品线，全年交付 6 个版本\n- 核心功能使用率提升 42%\n\n## 二、关键项目\n- 文档问答：从 0 到 1 上线，周活突破 8000\n- 一句话 PPT：导出成功率提升至 98%\n\n## 三、不足与改进\n- 需求评审周期偏长，下阶段引入异步评审\n- 数据看板缺失，补充关键指标周报\n\n## 四、下阶段规划\n- 聚焦企业版与私有化部署\n- 建立用户反馈闭环，双周迭代' },
    { id: 'contract', ico: '⚖️', name: '服务合同（简化版）', tag: '法务', desc: '服务内容 / 费用支付 / 双方义务 / 违约 / 争议解决', md: '# 技术服务合同（简化模板）\n\n甲方：____________\n乙方：____________\n\n## 第一条 服务内容\n乙方为甲方提供软件部署、配置与培训服务，具体范围见附件一。\n\n## 第二条 合同金额与支付\n合同总金额为人民币 ______ 元；签订后 5 个工作日内支付 50%，验收后支付剩余 50%。\n\n## 第三条 双方义务\n甲方按期提供必要资料与测试环境；乙方按约定进度交付并保证质量。\n\n## 第四条 违约责任\n逾期交付每日按合同总额的 0.5% 支付违约金，累计不超过 10%。\n\n## 第五条 争议解决\n双方协商解决，协商不成提交合同签订地有管辖权的人民法院。\n\n> 注：本模板仅供参考，正式签署前请由法务审核。' },
    { id: 'okr', ico: '🎯', name: 'OKR 设定', tag: '目标', desc: '目标 O + 可衡量关键结果 KR', md: '# 2027 Q1 OKR\n\n## O1：把核心体验做到行业第一梯队\n- KR1：文档问答首答准确率 ≥ 90%\n- KR2：一句话 PPT 导出成功率 ≥ 99%\n- KR3：核心流程平均耗时下降 30%\n\n## O2：建立可持续的增长通道\n- KR1：季度新增注册用户 3 万\n- KR2：次月留存 ≥ 35%\n- KR3：付费转化率 ≥ 4%\n\n## O3：团队能力升级\n- KR1：核心模块测试覆盖率 ≥ 70%\n- KR2：关键岗位补齐 3 人' },
    { id: 'retro', ico: '🔁', name: '项目复盘', tag: '复盘', desc: '目标回顾 / 结果对比 / 做对了什么 / 待改进 / 行动项', md: '# 项目复盘：1.0 正式发布\n\n## 一、目标回顾\n原定 2 月 28 日发布 1.0，覆盖 3 个核心工具。\n\n## 二、结果对比\n- 按期发布，首周注册 6200 人，超出目标 24%\n- 文档转换入口使用率低于预期（11%）\n\n## 三、做对了什么\n- 提前冻结需求，避免范围蔓延\n- 灰度期间每日复盘，问题当天闭环\n\n## 四、待改进\n- 上线前宣传节奏偏晚，导致首发声量不足\n- 文档转换的入口位置过深\n\n## 五、行动项\n- [ ] 首页增加转换快捷入口 —— 2 周内\n- [ ] 建立发布前 7 天预热清单 —— 下个版本执行' },
    { id: 'prd', ico: '🧩', name: '产品需求文档', tag: '产品', desc: '背景 / 用户与场景 / 功能需求 / 验收标准 / 指标', md: '# 产品需求文档：模板中心\n\n## 一、背景\n用户从空白开始写周报、会议纪要的成本高，模板可显著提升首次体验。\n\n## 二、目标用户与场景\n- 职场新人：需要结构化模板快速上手\n- 团队负责人：需要统一的汇报格式\n\n## 三、功能需求\n- 模板列表：按标签筛选，展示名称、描述与预览\n- 一键使用：载入编辑器后可编辑并导出 DOCX / HTML\n- 模板内容：首版提供 8 类高频办公模板\n\n## 四、验收标准\n- 8 个模板全部可载入并导出 DOCX\n- 导出文件可被 Word / WPS 正常打开\n- 首屏加载 ≤ 1 秒\n\n## 五、成功指标\n- 模板使用率 ≥ 25%\n- 使用模板用户的次日留存提升 8 个百分点' },
  ];

  const DEFAULT_CONVERT = TEMPLATES[1].md;
  let cvTarget = 'html';

  /* ================= rendering: header ================= */
  function renderHeader() {
    const live = isConfigured();
    const dot = $('#statusDot');
    dot.style.background = live ? 'var(--teal)' : 'var(--amber)';
    $('#statusText').textContent = live ? `已连接 · ${cfg.model}` : (location.protocol.startsWith('http') ? '演示模式 · 未配置模型' : '演示模式');
    $('#modelPill').textContent = `model: ${cfg.model || '—'}`;
  }
  function switchView(next) {
    view = next;
    $$('.nav-item').forEach((b) => b.classList.toggle('active', b.dataset.view === view));
    $$('.view').forEach((v) => v.classList.toggle('active', v.id === `view-${view}`));
    $('#pageTitle').textContent = PAGES[view][0];
    $('#pageSub').textContent = PAGES[view][1];
    if (view === 'convert') updateConvertPreview();
  }

  /* ================= doc Q&A ================= */
  function tokenize(text) {
    const s = String(text || '').toLowerCase();
    const set = new Set();
    for (const w of s.match(/[a-z0-9]{2,}/g) || []) set.add(w);
    const han = s.replace(/[^\u4e00-\u9fa5]/g, '');
    for (let i = 0; i < han.length - 1; i++) set.add(han.slice(i, i + 2));
    return set;
  }
  function retrieve(query, topK = 3) {
    const q = tokenize(query);
    const scored = [];
    for (const d of docs) d.chunks.forEach((c, idx) => {
      const ct = tokenize(c);
      let hit = 0;
      for (const t of q) if (ct.has(t)) hit++;
      if (hit) scored.push({ doc: d.name, idx, text: c, score: hit / Math.sqrt(ct.size + 2) });
    });
    scored.sort((a, b) => b.score - a.score);
    return scored.slice(0, topK);
  }
  function persistDocs() { saveJSON('spada-office:docs', docs); }
  function renderDocs() {
    const total = docs.reduce((n, d) => n + d.chunks.length, 0);
    $('#docStats').textContent = `${docs.length} 篇 · ${total} 段`;
    $('#libDocs').innerHTML = docs.map((d) => `
      <div class="lib-doc ${d.id === activeDocId ? 'active' : ''}" data-doc="${d.id}">
        <button class="del" data-del-doc="${d.id}">删除</button>
        <b>${esc(d.name)}</b>
        <div class="meta"><span>${d.chunks.length} 个片段</span><span>${d.chunks.reduce((n, c) => n + c.length, 0)} 字</span></div>
        <div class="snippet">${esc(d.chunks[0] || '')}</div>
      </div>`).join('') || '<div class="hint" style="padding:14px 4px">文档库为空，点击上方「添加文档」。</div>';
  }
  function renderQa() {
    const box = $('#qaBody');
    if (!qaMessages.length) {
      box.innerHTML = '<div class="hint" style="padding:20px 4px">针对左侧文档提问，例如「2026 年的核心目标是什么？」</div>';
      return;
    }
    box.innerHTML = qaMessages.map((m) => {
      if (m.role === 'user') return `<div class="qa-msg user"><div class="ava">你</div><div class="bubble">${esc(m.content)}</div></div>`;
      return `<div class="qa-msg ai"><div class="ava">AI</div><div><div class="bubble">${mdToHtml(m.content)}${m.cites?.length ? `<div class="cite-row">${m.cites.map((c, i) => `<span class="cite"><i>[${i + 1}]</i>${esc(c)}</span>`).join('')}</div>` : ''}</div></div></div>`;
    }).join('');
    box.scrollTop = box.scrollHeight;
  }
  function addDoc(name, text) {
    const clean = String(text).replace(/\r\n/g, '\n').trim();
    if (!clean) { toast('文档内容为空'); return; }
    const chunks = [];
    for (let i = 0; i < clean.length; i += 420) chunks.push(clean.slice(i, i + 420));
    docs.unshift({ id: uid(), name: name || '未命名文档', chunks });
    activeDocId = docs[0].id;
    persistDocs();
    renderDocs();
    toast(`已索引《${name || '未命名文档'}》${chunks.length} 个片段`);
  }
  function demoAnswer(question) {
    const hits = retrieve(question, 2);
    if (!hits.length) {
      return { content: '文档库中没有找到与该问题直接相关的内容。可以换一种问法，或先在左侧添加更多资料。', cites: [] };
    }
    const lines = hits.map((h, i) => `- **${h.doc}**：${h.text.replace(/^(.{0,90}).*$/, (m, a) => (h.text.length > 90 ? a + '…' : h.text))}`).join('\n');
    return {
      content: `根据文档库中的资料：\n\n${lines}\n\n以上内容摘自 ${hits.length} 个最相关片段，完整上下文可在左侧文档库中查看。`,
      cites: hits.map((h) => `${h.doc} · 第 ${h.idx + 1} 段`),
    };
  }
  async function askDoc() {
    const input = $('#qaInput');
    const q = input.value.trim();
    if (!q) return;
    if (!docs.length) { toast('请先添加至少一篇文档'); return; }
    qaMessages.push({ role: 'user', content: q });
    input.value = '';
    renderQa();
    const hits = retrieve(q, 3);
    const thinking = { role: 'ai', content: '正在检索文档…', cites: [] };
    qaMessages.push(thinking);
    renderQa();
    try {
      if (isConfigured()) {
        const ctx = hits.map((h, i) => `[${i + 1}]（${h.doc} 第 ${h.idx + 1} 段）${h.text}`).join('\n');
        const system = `你是文档问答助手。只依据提供的资料回答，无法从资料中得出的内容要明确说明。回答使用 Markdown，引用时用 [1][2] 标注来源。${cfg.system ? '\n' + cfg.system : ''}`;
        const out = await ask([{ role: 'user', content: `资料：\n${ctx}\n\n问题：${q}` }], system);
        thinking.content = out.trim() || '（模型未返回内容）';
        thinking.cites = hits.map((h) => `${h.doc} · 第 ${h.idx + 1} 段`);
      } else {
        await sleep(420);
        const demo = demoAnswer(q);
        thinking.content = demo.content;
        thinking.cites = demo.cites;
      }
    } catch (err) {
      thinking.content = `**请求失败**：${err.message}\n\n请检查「接口与模型」设置后重试。`;
    }
    renderQa();
  }

  /* ================= one-sentence PPT ================= */
  function renderOutline() {
    $('#outlineList').innerHTML = slides.map((s, i) => `
      <div class="ol-item">
        <span class="ol-num">${String(i + 1).padStart(2, '0')}</span>
        <div class="ol-fields">
          <input type="text" data-slide-title="${i}" value="${esc(s.title)}" placeholder="页面标题" />
          <textarea data-slide-bullets="${i}" rows="2" placeholder="每行一个要点">${esc(s.bullets.join('\n'))}</textarea>
        </div>
      </div>`).join('');
  }
  function renderThumbs() {
    const styleClass = pptStyle === '科技发布' ? 'theme-tech' : pptStyle === '清新教学' ? 'theme-fresh' : '';
    const box = $('#thumbs');
    box.innerHTML = slides.map((s, i) => {
      const isCover = i === 0; const isEnd = i === slides.length - 1;
      const cls = ['thumb', (isCover || isEnd) ? 'cover' : '', (isCover || isEnd) ? styleClass : ''].join(' ');
      const tag = isCover ? (pptStyle === '科技发布' ? 'PRODUCT LAUNCH' : 'SPADA OFFICE') : isEnd ? 'THANK YOU' : `PART ${String(i).padStart(2, '0')}`;
      if (isCover || isEnd) {
        return `<div class="${cls}"><span class="t-tag">${tag}</span><h4>${esc(s.title)}</h4>${s.bullets[0] ? `<ul><li>${esc(s.bullets[0])}</li></ul>` : ''}<span class="t-idx">${String(i + 1).padStart(2, '0')}</span></div>`;
      }
      return `<div class="${cls}"><span class="bar"></span><span class="t-tag">${tag}</span><h4>${esc(s.title)}</h4><ul>${s.bullets.slice(0, 4).map((b) => `<li>${esc(b)}</li>`).join('')}</ul><span class="t-idx">${String(i + 1).padStart(2, '0')}</span></div>`;
    }).join('');
  }
  function renderPpt() { renderOutline(); renderThumbs(); }

  function demoDeck(topic, count) {
    const t = topic || '年度工作规划';
    const all = [
      { title: t, bullets: ['汇报材料 · 由 Spada Office 生成', '一句话主题：' + t] },
      { title: '目录', bullets: ['背景与目标', '核心策略', '执行路径', '资源与预算', '风险与应对'] },
      { title: '背景与目标', bullets: [`现状：${t}面临效率与成本的双重压力`, '目标：用 3 个月完成核心能力建设', '衡量标准：效率提升 30%，关键流程线上化率 ≥ 80%'] },
      { title: '核心策略', bullets: ['聚焦最高频场景，先跑通闭环再扩展', '统一数据口径，减少重复录入', '用模板与自动化降低使用门槛'] },
      { title: '执行路径', bullets: ['阶段一：需求梳理与方案评审', '阶段二：核心功能开发与内测', '阶段三：灰度上线与数据复盘', '阶段四：全面推广与迭代'] },
      { title: '资源与预算', bullets: ['人力：产品 1 人、研发 3 人、运营 1 人', '预算：分阶段投入，优先保障核心链路', '外部资源：按需引入设计与测试支持'] },
      { title: '风险与应对', bullets: ['排期风险：砍掉低优先级需求，保核心节点', '质量风险：上线前完成回归清单与压测', '推广风险：准备培训材料与答疑群'] },
      { title: '谢谢聆听', bullets: ['Q&A · 欢迎提出建议'] },
    ];
    return all.slice(0, Math.max(4, Math.min(count, all.length)));
  }

  async function genPpt() {
    const topic = $('#pptTopic').value.trim();
    if (!topic) { toast('请先输入主题'); return; }
    const count = Number($('#pptCount').value) || 8;
    const audience = $('#pptAudience').value;
    pptStyle = $('#pptStyle').value;
    const btn = $('#btnGenPpt');
    btn.disabled = true; btn.textContent = '生成中…';
    try {
      if (isConfigured()) {
        const system = `你是资深咨询顾问，擅长做结构化汇报 PPT。只输出 JSON 数组，每项格式：{"title":"页标题","bullets":["要点1","要点2","要点3"]}。共 ${count} 页，第 1 页为封面（title 为主题，bullets 第一条为副标题），最后一页为结束页。受众：${audience}，风格：${pptStyle}。每页要点 3-5 条，每条不超过 26 字。${cfg.system ? '\n' + cfg.system : ''}`;
        const out = await ask([{ role: 'user', content: `主题：${topic}` }], system);
        const arr = tryJson(out, '[', ']');
        if (Array.isArray(arr) && arr.length) {
          slides = arr.slice(0, 12).map((x) => ({
            title: String(x.title || '未命名页').slice(0, 40),
            bullets: (Array.isArray(x.bullets) ? x.bullets : []).map((b) => String(b)).slice(0, 6),
          }));
          toast('大纲已生成');
        } else {
          slides = demoDeck(topic, count);
          toast('模型返回格式异常，已使用内置大纲');
        }
      } else {
        await sleep(420);
        slides = demoDeck(topic, count);
        toast('演示模式：已生成大纲');
      }
      pptTopic = topic;
      renderPpt();
    } catch (err) {
      toast(`生成失败：${err.message}`);
    } finally {
      btn.disabled = false; btn.textContent = '生成大纲';
    }
  }

  function downloadBlob(blob, filename) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1800);
  }

  function pptMarkdown() {
    return slides.map((s, i) => `## ${i + 1}. ${s.title}\n\n${s.bullets.map((b) => `- ${b}`).join('\n')}`).join('\n\n');
  }

  /* ================= convert ================= */
  function updateConvertPreview() {
    const src = $('#cvSource').value;
    $('#cvPreview').innerHTML = mdToHtml(src);
    $('#cvMeta').textContent = `${src.length} 字 · ${src.split('\n').length} 行`;
  }
  function doConvert() {
    const src = $('#cvSource').value;
    const firstLine = (src.split('\n').find((l) => l.trim()) || '文档').replace(/^#+\s*/, '').trim().slice(0, 30);
    if (cvTarget === 'html') {
      downloadBlob(new Blob([buildHtmlDoc(src, firstLine)], { type: 'text/html;charset=utf-8' }), `${firstLine || 'document'}.html`);
    } else if (cvTarget === 'docx') {
      downloadBlob(buildDocx(src, firstLine), `${firstLine || 'document'}.docx`);
    } else {
      const plain = src
        .replace(/```[\s\S]*?```/g, (m) => m.replace(/```\w*/g, ''))
        .replace(/^#{1,6}\s+/gm, '')
        .replace(/\*\*([^*]+)\*\*/g, '$1')
        .replace(/`([^`]+)`/g, '$1')
        .replace(/^\s*[-*]\s+/gm, '• ');
      downloadBlob(new Blob([plain], { type: 'text/plain;charset=utf-8' }), `${firstLine || 'document'}.txt`);
    }
    toast('已导出文件');
  }

  /* ================= templates ================= */
  function renderTemplates() {
    $('#tplGrid').innerHTML = TEMPLATES.map((t) => `
      <div class="tpl-card">
        <div class="tpl-ico">${t.ico}</div>
        <span class="tpl-tag">${esc(t.tag)}</span>
        <h4>${esc(t.name)}</h4>
        <p>${esc(t.desc)}</p>
        <button class="btn ghost sm" data-tpl="${t.id}">载入并编辑</button>
      </div>`).join('');
  }

  /* ================= settings ================= */
  function openSettings() {
    $('#cfgBaseUrl').value = cfg.baseUrl || '';
    $('#cfgApiStyle').value = cfg.apiStyle;
    $('#cfgApiKey').value = cfg.apiKey || '';
    $('#cfgModel').value = cfg.model || '';
    $('#cfgTemperature').value = cfg.temperature;
    $('#cfgTopP').value = cfg.topP;
    $('#cfgMaxTokens').value = cfg.maxTokens;
    $('#cfgSystem').value = cfg.system || '';
    $('#lblTemp').textContent = Number(cfg.temperature).toFixed(1);
    $('#lblTopP').textContent = Number(cfg.topP).toFixed(2).replace(/0$/, '');
    $('#settingsMsg').textContent = ''; $('#settingsMsg').className = 'modal-msg';
    $('#settingsModal').hidden = false;
  }
  function readForm() {
    return {
      baseUrl: $('#cfgBaseUrl').value.trim(), apiStyle: $('#cfgApiStyle').value, apiKey: $('#cfgApiKey').value.trim(),
      model: $('#cfgModel').value.trim(), temperature: Number($('#cfgTemperature').value), topP: Number($('#cfgTopP').value),
      maxTokens: Number($('#cfgMaxTokens').value) || 4096, system: $('#cfgSystem').value.trim(),
    };
  }
  async function fetchModels() {
    const f = readForm();
    const msg = $('#settingsMsg');
    msg.textContent = '正在拉取模型列表…'; msg.className = 'modal-msg';
    try {
      const res = await fetch('/api/models', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ baseUrl: f.baseUrl, apiKey: f.apiKey, apiStyle: f.apiStyle }) });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      $('#modelList').innerHTML = (data.models || []).map((m) => `<option value="${esc(m)}"></option>`).join('');
      if (data.models?.length && !$('#cfgModel').value) $('#cfgModel').value = data.models[0];
      msg.textContent = `已获取 ${data.models.length} 个模型`; msg.className = 'modal-msg ok';
    } catch (err) { msg.textContent = `拉取失败：${err.message}`; msg.className = 'modal-msg err'; }
  }
  async function testConn() {
    const f = readForm();
    const msg = $('#settingsMsg');
    msg.textContent = '正在测试连接…'; msg.className = 'modal-msg';
    try {
      const res = await fetch('/api/chat', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ...f, messages: [{ role: 'user', content: 'ping' }], maxTokens: 16, temperature: 0, stream: false }) });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      msg.textContent = `连接成功：${String(data.content || '').slice(0, 36) || 'OK'}`; msg.className = 'modal-msg ok';
    } catch (err) { msg.textContent = `连接失败：${err.message}`; msg.className = 'modal-msg err'; }
  }
  function saveCfg() {
    cfg = { ...cfg, ...readForm() };
    saveJSON(LS.settings, cfg);
    $('#settingsModal').hidden = true;
    renderHeader();
    toast('设置已保存');
  }

  /* ================= events ================= */
  function bind() {
    $('#nav').addEventListener('click', (e) => {
      const b = e.target.closest('.nav-item');
      if (b) switchView(b.dataset.view);
    });

    // doc QA
    $('#btnAddDoc').addEventListener('click', () => { $('#libForm').hidden = false; $('#docName').focus(); });
    $('#btnDocCancel').addEventListener('click', () => { $('#libForm').hidden = true; });
    $('#btnDocSave').addEventListener('click', () => {
      addDoc($('#docName').value.trim(), $('#docText').value);
      $('#docName').value = ''; $('#docText').value = ''; $('#libForm').hidden = true;
    });
    $('#libFile').addEventListener('change', (e) => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        addDoc(file.name.replace(/\.[^.]+$/, ''), String(reader.result || ''));
      };
      reader.readAsText(file);
      e.target.value = '';
    });
    $('#libDocs').addEventListener('click', (e) => {
      const del = e.target.closest('[data-del-doc]');
      if (del) {
        e.stopPropagation();
        docs = docs.filter((d) => d.id !== del.dataset.delDoc);
        if (activeDocId === del.dataset.delDoc) activeDocId = docs[0]?.id || null;
        persistDocs(); renderDocs();
        return;
      }
      const item = e.target.closest('[data-doc]');
      if (item) { activeDocId = item.dataset.doc; renderDocs(); }
    });
    $('#btnAsk').addEventListener('click', askDoc);
    $('#qaInput').addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.isComposing) askDoc(); });

    // PPT
    $('#btnGenPpt').addEventListener('click', genPpt);
    $('#outlineList').addEventListener('input', (e) => {
      const t = e.target;
      if (t.dataset.slideTitle !== undefined) {
        slides[Number(t.dataset.slideTitle)].title = t.value;
      } else if (t.dataset.slideBullets !== undefined) {
        slides[Number(t.dataset.slideBullets)].bullets = t.value.split('\n').map((x) => x.trim()).filter(Boolean);
      }
      renderThumbs();
    });
    $('#pptStyle').addEventListener('change', (e) => { pptStyle = e.target.value; renderThumbs(); });
    $('#btnPptDownload').addEventListener('click', () => {
      if (!slides.length) { toast('请先生成大纲'); return; }
      try {
        const blob = buildPptx(slides, pptStyle);
        downloadBlob(blob, `${(slides[0]?.title || 'spada-ppt').replace(/[\\/:*?"<>|]/g, '').slice(0, 30)}.pptx`);
        toast('已导出 .pptx');
      } catch (err) { toast('导出失败：' + err.message); }
    });
    $('#btnPptMd').addEventListener('click', () => {
      downloadBlob(new Blob([`# ${slides[0]?.title || '演示文稿'}\n\n${pptMarkdown()}\n`], { type: 'text/markdown;charset=utf-8' }), 'outline.md');
      toast('已导出 Markdown 大纲');
    });

    // convert
    $('#cvSource').addEventListener('input', updateConvertPreview);
    $('#cvTarget').addEventListener('click', (e) => {
      const b = e.target.closest('button[data-f]');
      if (!b) return;
      $$('#cvTarget button').forEach((x) => x.classList.toggle('on', x === b));
      cvTarget = b.dataset.f;
    });
    $('#btnConvert').addEventListener('click', doConvert);
    $('#cvFile').addEventListener('change', (e) => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => { $('#cvSource').value = String(reader.result || ''); updateConvertPreview(); };
      reader.readAsText(file);
      e.target.value = '';
    });

    // templates
    $('#tplGrid').addEventListener('click', (e) => {
      const b = e.target.closest('[data-tpl]');
      if (!b) return;
      const tpl = TEMPLATES.find((t) => t.id === b.dataset.tpl);
      if (!tpl) return;
      $('#cvSource').value = tpl.md;
      updateConvertPreview();
      switchView('convert');
      toast(`已载入模板：${tpl.name}`);
    });

    // settings
    $('#btnSideSettings').addEventListener('click', openSettings);
    $('#btnTopSettings').addEventListener('click', openSettings);
    $('#btnCloseSettings').addEventListener('click', () => { $('#settingsModal').hidden = true; });
    $('#settingsModal').addEventListener('click', (e) => { if (e.target.id === 'settingsModal') $('#settingsModal').hidden = true; });
    $('#btnFetchModels').addEventListener('click', fetchModels);
    $('#btnTestConn').addEventListener('click', testConn);
    $('#btnSaveCfg').addEventListener('click', saveCfg);
    $('#btnResetCfg').addEventListener('click', () => {
      cfg = { ...DEFAULT_CFG, ...(serverCfg.defaultBaseUrl ? { baseUrl: serverCfg.defaultBaseUrl } : {}), ...(serverCfg.defaultModel ? { model: serverCfg.defaultModel } : {}) };
      localStorage.removeItem(LS.settings);
      openSettings(); renderHeader(); toast('已恢复默认');
    });
    $('#cfgTemperature').addEventListener('input', (e) => { $('#lblTemp').textContent = Number(e.target.value).toFixed(1); });
    $('#cfgTopP').addEventListener('input', (e) => { $('#lblTopP').textContent = Number(e.target.value).toFixed(2).replace(/0$/, ''); });
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape') $('#settingsModal').hidden = true; });
  }

  async function boot() {
    bind();
    renderHeader();
    renderDocs();
    renderQa();
    $('#cvSource').value = DEFAULT_CONVERT;
    updateConvertPreview();
    renderPpt();
    renderTemplates();
    switchView('docqa');
    const qv = new URLSearchParams(location.search).get('view');
    if (qv && PAGES[qv]) switchView(qv);
    if (location.protocol.startsWith('http')) {
      try {
        const res = await fetch('/api/config');
        if (res.ok) {
          serverCfg = await res.json();
          if (!localStorage.getItem(LS.settings) && (serverCfg.defaultBaseUrl || serverCfg.defaultModel)) {
            cfg = { ...cfg, baseUrl: serverCfg.defaultBaseUrl || '', model: serverCfg.defaultModel || '', apiStyle: serverCfg.defaultApiStyle || 'openai' };
            renderHeader();
          }
        }
      } catch { /* ignore */ }
    }
  }
  boot();
})();

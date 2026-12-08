/** Import a Google Doc (with comments) as a new tab in THIS doc. 

Set up (once per doc)
1. In the destination doc, click Extensions → Apps Script.
2. Replace everything in Code.gs with the script, then save.
3. Next to Services, click + and add Google Docs API. Click + again and add Drive API (v3). Keep their names as Docs and Drive.
4. Refresh the doc. An Import menu appears.
Import
5. Click Import → Import a doc as a new tab…
6. First time only: click Continue, choose your account, then Advanced → Go to project (unsafe) → Allow. Then run the import again.
7. Paste the source doc's link and click OK.
8. Choose whether to bring resolved comments.
9.Wait for the summary. The new tab appears in the sidebar.

Notes
1. Comments post under your name, labeled with the original author and date.
2. Only the source doc's first tab is imported.
3. Importing the same doc again makes a new tab, such as "Chapter 3 (2)".
4. File → Make a copy also copies the script, so you can keep a set-up doc as a template.

Troubleshooting
1. No Import menu: refresh the doc and check that the script is saved.
2. "Docs/Drive is not defined": add the missing service again (step 3).
3. "Exceeded maximum execution time": split the source doc into two and import each one.
*/

const MAX_COMMENT = 2000;
const BATCH = 50;

function onOpen() {
  DocumentApp.getUi().createMenu('Import')
    .addItem('Import a doc as a new tab…', 'importDocAsTab').addToUi();
}

function importDocAsTab() {
  const ui = DocumentApp.getUi();
  const srcId = askForDocId(ui, 'Import a doc as a new tab');
  if (!srcId) return;
  const withResolved = ui.alert('Resolved comments',
    'Bring resolved comments too? (They’ll be marked resolved again.)',
    ui.ButtonSet.YES_NO) === ui.Button.YES;

  // Release the copy of this doc the menu already holds open: it would not
  // see the tab we're about to add through the Docs API.
  const active = DocumentApp.getActiveDocument(), destId = active.getId();
  active.saveAndClose();
  const src = DocumentApp.openById(srcId);
  const {tabId, title} = createTab(destId, src.getName());
  let skipped, s;
  try {
    skipped = copyBody(src.getTabs()[0].asDocumentTab().getBody(), destId, tabId);
    s = copyComments(srcId, destId, tabId, withResolved);
  } catch (e) {
    // Don't leave a half-built tab behind if the copy itself failed.
    if (!s) try { Docs.Documents.batchUpdate({requests: [{deleteTab: {tabId}}]}, destId); } catch (_) {}
    ui.alert('Import failed', e.message, ui.ButtonSet.OK);
    return;
  }

  ui.alert('Done',
    `New tab: “${title}”\n\n` +
    `Placed on original text: ${s.exact}\n` +
    `Placed on the first 60 characters only (text was edited, worth a check): ${s.partial}\n` +
    `Placed, but the text appears more than once (worth a check): ${s.ambiguous}\n` +
    `Text not found, moved to top of tab with ⚠: ${s.parked}\n` +
    (s.failed ? `Failed to save: ${s.failed}\n` : '') +
    (s.unlinked ? `Placed, but replies/resolved state not restored: ${s.unlinked}\n` : '') +
    (s.firstError ? `\nFirst error: ${s.firstError}\n` : '') +
    (skipped.length ? `\nSkipped elements: ${skipped.join(', ')}` : ''),
    ui.ButtonSet.OK);
}

function askForDocId(ui, title) {
  const ask = ui.prompt(title,
    'Paste the link to the source Google Doc:', ui.ButtonSet.OK_CANCEL);
  if (ask.getSelectedButton() !== ui.Button.OK) return null;
  const t = ask.getResponseText().trim();
  const m = t.match(/\/d\/([-\w]{25,})/) || t.match(/^([-\w]{25,})$/);
  if (!m) { ui.alert('That doesn’t look like a Google Docs link.'); return null; }
  return m[1];
}

function createTab(docId, title) {
  // Tab titles must be unique: re-importing "Chapter 3" makes "Chapter 3 (2)".
  const taken = new Set(allTabs(Docs.Documents.get(docId, {includeTabsContent: true}).tabs)
    .map(t => t.tabProperties.title));
  for (let n = 2, base = title; taken.has(title); n++) title = `${base} (${n})`;
  const res = Docs.Documents.batchUpdate(
    {requests: [{addDocumentTab: {tabProperties: {title}}}]}, docId);
  const id = res.replies?.[0]?.addDocumentTab?.tabProperties?.tabId ||
    allTabs(Docs.Documents.get(docId, {includeTabsContent: true}).tabs)
      .filter(t => t.tabProperties.title === title).pop().tabProperties.tabId;
  return {tabId: id, title};
}

function allTabs(tabs, out = []) {
  (tabs || []).forEach(t => { out.push(t); allTabs(t.childTabs, out); });
  return out;
}

function copyBody(srcBody, destId, tabId) {
  let dest = DocumentApp.openById(destId), tab = dest.getTab(tabId);
  for (let tries = 0; !tab && tries < 5; tries++) {   // new tab not visible yet
    Utilities.sleep(1000);
    dest.saveAndClose();
    dest = DocumentApp.openById(destId);
    tab = dest.getTab(tabId);
  }
  if (!tab) throw new Error('The new tab was created but could not be opened. Please try again.');
  const body = tab.asDocumentTab().getBody();
  const T = DocumentApp.ElementType, skipped = [], notes = [];
  let afterTable = false;
  const lists = {};  // source list ID -> first item of that list in this tab
  for (let i = 0; i < srcBody.getNumChildren(); i++) {
    const orig = srcBody.getChild(i), el = orig.copy(), type = el.getType();
    // A copied footnote makes the whole save fail, so swap each one for a
    // placeholder now and rebuild it with the Docs API after saving.
    swapFootnotes(el, orig, notes);
    if (type === T.PARAGRAPH) body.appendParagraph(el);
    else if (type === T.LIST_ITEM) {
      // The copy points at the source doc's list, which doesn't exist here, so
      // the bullets/numbers vanish. Rejoin items to one list per source list.
      const li = body.appendListItem(el), key = orig.getListId();
      if (lists[key]) li.setListId(lists[key]); else lists[key] = li;
      li.setNestingLevel(orig.getNestingLevel());
      li.setGlyphType(orig.getGlyphType());
    }
    else if (type === T.TABLE) body.appendTable(el);
    else { skipped.push(String(type)); continue; }
    // appendTable adds its own empty line after the table, so the source's
    // line after it would show up twice. Drop the extra one, once per table.
    if (afterTable && type !== T.TABLE) {
      const gap = body.getChild(body.getNumChildren() - 2);
      if (gap.getType() === T.PARAGRAPH && isEmptyLine(gap.asParagraph())) gap.removeFromParent();
    }
    afterTable = type === T.TABLE;
  }
  // drop the blank line every new tab starts with
  if (body.getNumChildren() > 1 && body.getChild(1).getType() !== T.TABLE)
    body.getChild(0).removeFromParent();
  dest.saveAndClose();
  if (notes.length) restoreFootnotes(destId, tabId, notes);
  return skipped;
}

function isEmptyLine(p) {
  if (p.getText() !== '') return false;
  for (let k = 0; k < p.getNumChildren(); k++)
    if (p.getChild(k).getType() !== DocumentApp.ElementType.TEXT) return false;  // e.g. an image
  return true;
}

// `orig` is the source element: a copied footnote has lost its text.
function swapFootnotes(el, orig, notes) {
  if (!el.getNumChildren) return;
  for (let i = el.getNumChildren() - 1; i >= 0; i--) {
    const ch = el.getChild(i);
    if (ch.getType() === DocumentApp.ElementType.FOOTNOTE) {
      const fc = orig.getChild(i).getFootnoteContents();
      notes.push(fc ? fc.getText().trim() : '');
      el.removeChild(ch);
      el.insertText(i, `⟦fn${notes.length - 1}⟧`);
    } else swapFootnotes(ch, orig.getChild(i), notes);
  }
}

function restoreFootnotes(docId, tabId, notes) {
  const doc = Docs.Documents.get(docId, {includeTabsContent: true});
  const tab = allTabs(doc.tabs).find(t => t.tabProperties.tabId === tabId);
  const {text, idx} = flatten(tab.documentTab.body.content);
  const spots = [];
  notes.forEach((n, k) => {
    const mark = `⟦fn${k}⟧`, p = text.indexOf(mark);
    if (p >= 0) spots.push({k, start: idx[p], end: idx[p + mark.length - 1] + 1});
  });
  // last to first, so earlier positions don't shift
  spots.sort((a, b) => b.start - a.start).forEach(s => {
    const r = Docs.Documents.batchUpdate({requests: [
      {deleteContentRange: {range: {tabId, startIndex: s.start, endIndex: s.end}}},
      {createFootnote: {location: {tabId, index: s.start}}}]}, docId);
    const footnoteId = r.replies[1].createFootnote.footnoteId;
    if (notes[s.k]) Docs.Documents.batchUpdate({requests: [{insertText: {text: notes[s.k],
      location: {tabId, segmentId: footnoteId, index: 1}}}]}, docId);
  });
}

function copyComments(srcId, destId, tabId, withResolved) {
  const stats = {exact: 0, partial: 0, ambiguous: 0, parked: 0,
                 failed: 0, unlinked: 0, firstError: ''};
  const comments = listComments(srcId)
    .filter(c => !c.deleted && (withResolved || !c.resolved));
  if (!comments.length) return stats;

  const doc = Docs.Documents.get(destId, {includeTabsContent: true});
  const tab = allTabs(doc.tabs).find(t => t.tabProperties.tabId === tabId);
  const {text, idx} = flatten(tab.documentTab.body.content);
  if (!text.trim()) return stats;
  const park = parkRange(text, idx, tabId);
  const used = new Set();
  // Comments already in this doc (all tabs, earlier imports) must not be
  // mistaken for the ones we're about to add.
  const before = new Set(listComments(destId).map(d => d.id));

  const jobs = comments.map(c => {
    const quote = decode(c.quotedFileContent?.value);
    const hit = locate(text, quote, used);
    let body = `[${c.author.displayName} · ${fmt(c.createdTime)}] ${c.content}`;
    let range, anchor;
    if (hit) {
      stats[hit.kind]++;
      range = {tabId, startIndex: idx[hit.start],
               endIndex: idx[hit.start + hit.len - 1] + 1};
      anchor = text.substr(hit.start, hit.len);
    } else {
      stats.parked++;
      body = `⚠ Original text not found${quote ? `: “${quote.slice(0, 120)}”` : ''}\n` + body;
      range = park.range;
      anchor = park.text;
    }
    body = body.slice(0, MAX_COMMENT);
    return {c, body, key: norm(body), anchor: norm(anchor), range};
  });

  for (let i = 0; i < jobs.length; i += BATCH) {
    const batch = jobs.slice(i, i + BATCH);
    try {
      sendComments(destId, batch, stats);
    } catch (e) {
      // A batch is all-or-nothing: one bad range sinks the other 49.
      // Retry one at a time so only the bad one is lost.
      if (/Unknown name|Cannot find field/i.test(e.message)) throw e;  // API not available
      batch.forEach(j => {
        try { sendComments(destId, [j], stats); }
        catch (e2) {
          j.failed = true; stats.failed++;
          stats.firstError = stats.firstError || e2.message;
          console.log('insertComment failed', JSON.stringify(j.range), j.body, e2.message);
        }
      });
    }
  }

  // Rebuild reply threads + resolved state.
  // Match each new comment by its text; when several share the same text
  // (e.g. two "Delete." comments on the same day), use the anchored text to tell them apart.
  const pool = {};
  listComments(destId).filter(d => !before.has(d.id)).forEach(d => {
    (pool[norm(d.content)] = pool[norm(d.content)] || []).push(
      {id: d.id, quote: norm(decode(d.quotedFileContent?.value))});
  });
  jobs.forEach(j => {
    if (j.failed) return;
    const list = pool[j.key] || [];
    const k = list.findIndex(x => x.quote && x.quote === j.anchor);
    const match = list.splice(k < 0 ? 0 : k, 1)[0];
    if (!match) { stats.unlinked++; return; }
    (j.c.replies || []).filter(r => !r.deleted && r.content).forEach(r =>
      Drive.Replies.create({content:
        `[${r.author.displayName} · ${fmt(r.createdTime)}] ${r.content}`.slice(0, MAX_COMMENT)},
        destId, match.id, {fields: 'id'}));
    if (j.c.resolved) Drive.Replies.create(
      {content: '(Resolved in original doc)', action: 'resolve'}, destId, match.id, {fields: 'id'});
  });
  return stats;
}

function sendComments(destId, batch, stats) {
  const res = Docs.Documents.batchUpdate({requests: batch.map(j =>
    ({insertComment: {content: j.body, range: j.range}}))}, destId);
  if (res.commentUpdateState === 'ALL_FAILED_UNKNOWN_REASON') {
    batch.forEach(j => { j.failed = true; });
    stats.failed += batch.length;
    stats.firstError = stats.firstError || 'commentUpdateState: ALL_FAILED_UNKNOWN_REASON';
  }
}

function listComments(fileId) {
  const out = []; let pageToken;
  do {
    const r = Drive.Comments.list(fileId, {pageSize: 100, pageToken,
      fields: 'nextPageToken,comments(id,content,resolved,deleted,createdTime,' +
        'author/displayName,quotedFileContent/value,' +
        'replies(content,deleted,createdTime,author/displayName))'});
    out.push(...(r.comments || []));
    pageToken = r.nextPageToken;
  } while (pageToken);
  return out;
}

// Map the tab's text to Docs API indexes (handles tables, images)
function flatten(content) {
  const chars = [], idx = [];
  (function walk(items) {
    (items || []).forEach(se => {
      if (se.paragraph) se.paragraph.elements.forEach(pe => {
        const s = pe.startIndex || 0;
        const t = pe.textRun ? pe.textRun.content : '￼'.repeat(pe.endIndex - s);
        for (let k = 0; k < t.length; k++) { chars.push(t[k]); idx.push(s + k); }
      });
      else if (se.table) se.table.tableRows.forEach(r =>
        r.tableCells.forEach(c => walk(c.content)));
    });
  })(content);
  return {text: chars.join(''), idx};
}

function locate(text, quote, used) {
  if (!quote) return null;
  // Never anchor on a paragraph break: a range that ends on the tab's
  // final newline is rejected, and that rejection would sink the batch.
  const full = quote.replace(/\n+$/, '');
  const tries = [[full, 'exact'], [full.trim(), 'exact'],
                 [full.trim().slice(0, 60), 'partial']];
  for (const [q, kind] of tries) {
    if (!q) continue;
    const hits = [];
    for (let p = text.indexOf(q); p !== -1; p = text.indexOf(q, p + 1)) hits.push(p);
    if (hits.length) {
      const start = hits.find(h => !used.has(h)) ?? hits[0];
      used.add(start);
      return {start, len: q.length, kind: hits.length > 1 ? 'ambiguous' : kind};
    }
  }
  return null;
}

// Anchor for "not found" comments: the first line that has visible text
// (not an empty line or an image on its own).
function parkRange(text, idx, tabId) {
  const m = /[^\s￼]/.exec(text);
  const start = m ? m.index : 0;
  let end = text.indexOf('\n', start);
  if (end < 0) end = text.length;
  if (end <= start) end = start + 1;
  return {range: {tabId, startIndex: idx[start], endIndex: idx[end - 1] + 1},
          text: text.slice(start, end)};
}

function norm(s) { return (s || '').replace(/\s+/g, ' ').trim(); }

function decode(s) {
  return (s || '').replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n))
    .replace(/&quot;/g, '"').replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>').replace(/&amp;/g, '&');
}

function fmt(iso) {
  return Utilities.formatDate(new Date(iso), Session.getScriptTimeZone(), 'd MMM yyyy');
}

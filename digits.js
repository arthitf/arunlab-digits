/* Arunlab แปลงเลข — แปลงเลขไทย/อารบิกใน Word
 * จัดทำโดย อาทิตย์ ฟิเชอร์ (Arthit Fischer)
 * ทำงานในเครื่องผู้ใช้ทั้งหมด ไม่ส่งเนื้อหาเอกสารออกไปที่ใด */
var Digits = (function () {
  'use strict';
  var BATCH = 200;                          // จำนวนตัวเลขต่อการส่งคำสั่งให้ Word 1 ครั้ง
  var WEB_LINK = /^(https?|ftp|mailto|tel):/i;

  function toThai(s) {
    return s.replace(/[0-9]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) + 3616); });
  }
  function toArabic(s) {
    return s.replace(/[\u0E50-\u0E59]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 3616); });
  }

  // แปลงทีละตัวเลข เพื่อไม่ให้รูปแบบอักษรข้างเคียง (ตัวยก ตัวหนา สี) ปนกัน
  async function convertIn(context, target, thai, skipLinks, tally) {
    var found = target.search(thai ? '[0-9]' : '[\u0E50-\u0E59]', { matchWildcards: true });
    found.load(skipLinks ? 'items/text,items/hyperlink' : 'items/text');
    await context.sync();
    var pending = 0;
    for (var i = 0; i < found.items.length; i++) {
      var r = found.items[i];
      var next = thai ? toThai(r.text) : toArabic(r.text);
      if (next === r.text) continue;
      if (skipLinks && WEB_LINK.test(r.hyperlink || '')) { tally.skipped++; continue; }
      r.insertText(next, 'Replace');
      tally.changed++;
      if (++pending === BATCH) { await context.sync(); pending = 0; }
    }
    if (pending) await context.sync();
  }

  async function convertDocument(context, thai, skipLinks, tally) {
    var doc = context.document;
    await convertIn(context, doc.body, thai, skipLinks, tally);

    var sections = doc.sections;
    sections.load('items');
    await context.sync();
    var kinds = ['Primary', 'FirstPage', 'EvenPages'];
    for (var i = 0; i < sections.items.length; i++) {
      for (var k = 0; k < kinds.length; k++) {
        await convertIn(context, sections.items[i].getHeader(/** @type {any} */ (kinds[k])), thai, skipLinks, tally);
        await convertIn(context, sections.items[i].getFooter(/** @type {any} */ (kinds[k])), thai, skipLinks, tally);
      }
    }

    if (Office.context.requirements.isSetSupported('WordApi', '1.5')) {
      var lists = [doc.body.footnotes, doc.body.endnotes];
      lists.forEach(function (n) { n.load('items'); });
      await context.sync();
      for (var a = 0; a < lists.length; a++) {
        for (var b = 0; b < lists[a].items.length; b++) {
          await convertIn(context, lists[a].items[b].body, thai, skipLinks, tally);
        }
      }
    } else {
      tally.notesUnsupported = true;
    }
  }

  async function convertSelection(context, thai, skipLinks, tally) {
    var sel = context.document.getSelection();
    sel.load('isEmpty');
    await context.sync();
    if (sel.isEmpty) { tally.noSelection = true; return; }
    await convertIn(context, sel, thai, skipLinks, tally);
  }

  /** scope: 'document' | 'selection' */
  async function run(scope, thai, skipLinks) {
    var tally = { changed: 0, skipped: 0, noSelection: false, notesUnsupported: false };
    await Word.run(async function (context) {
      await (scope === 'selection' ? convertSelection : convertDocument)(context, thai, skipLinks, tally);
    });
    return tally;
  }

  function describe(t) {
    if (t.noSelection) return 'กรุณาเลือกข้อความก่อน';
    var s = t.changed ? 'แปลงแล้ว ' + t.changed.toLocaleString('en-US') + ' ตัว' : 'ไม่พบตัวเลขที่ต้องแปลง';
    if (t.skipped) s += ' ข้ามตัวเลขในลิงก์ ' + t.skipped.toLocaleString('en-US') + ' ตัว';
    if (t.notesUnsupported) s += ' Word รุ่นนี้ไม่รองรับการแปลงเชิงอรรถ';
    return s;
  }

  function explain(e) {
    var code = (e && e.code) || '';
    if (code === 'AccessDenied' || code === 'NotAllowed') return 'เอกสารนี้แก้ไขไม่ได้ ให้คลิกเปิดใช้งานการแก้ไข หรือยกเลิกการป้องกันก่อน';
    return 'แปลงไม่สำเร็จ ตัวเลขบางส่วนอาจเปลี่ยนไปแล้ว ให้กด Ctrl + Z เพื่อย้อนกลับ (' + (code || (e && e.message) || 'ไม่ทราบสาเหตุ') + ')';
  }

  return { run: run, describe: describe, explain: explain, toThai: toThai, toArabic: toArabic };
})();

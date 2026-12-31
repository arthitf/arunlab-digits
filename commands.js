/* ปุ่มบน Ribbon: สำเร็จแล้วเงียบ แจ้งเฉพาะเมื่อไม่ได้แปลงหรือเกิดปัญหา */
var busy = false;

function tell(message) {
  var url = location.href.replace(/commands\.html.*$/, 'message.html') + '#' + encodeURIComponent(message);
  Office.context.ui.displayDialogAsync(url, { height: 25, width: 30, displayInIframe: true }, function () {});
}

function command(scope, thai) {
  return async function (event) {
    if (busy) { event.completed(); return; }
    busy = true;
    try {
      var t = await Digits.run(scope, thai, true);
      if (t.noSelection || !t.changed) tell(Digits.describe(t));
    } catch (e) {
      tell(Digits.explain(e));
    } finally {
      busy = false;
      event.completed();
    }
  };
}

Office.onReady(function () {
  Office.actions.associate('docToThai', command('document', true));
  Office.actions.associate('docToArabic', command('document', false));
  Office.actions.associate('selToThai', command('selection', true));
  Office.actions.associate('selToArabic', command('selection', false));
});

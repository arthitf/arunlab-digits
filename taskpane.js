Office.onReady(function (info) {
  var status = document.getElementById('status');
  var buttons = Array.prototype.slice.call(document.querySelectorAll('button[data-scope]'));
  var skip = /** @type {HTMLInputElement} */ (document.getElementById('skipLinks'));

  if (info.host !== Office.HostType.Word || !Office.context.requirements.isSetSupported('WordApi', '1.3')) {
    status.textContent = 'ใช้ได้กับ Word 2021 ขึ้นไป, Microsoft 365 และ Word บนเว็บ';
    status.className = 'bad';
    return;
  }

  function enable(on) { buttons.forEach(function (b) { b.disabled = !on; }); }

  buttons.forEach(function (b) {
    b.addEventListener('click', async function () {
      enable(false);
      status.className = '';
      status.textContent = 'กำลังแปลง…';
      try {
        var t = await Digits.run(b.dataset.scope, b.dataset.to === 'thai', skip.checked);
        status.className = t.changed ? 'ok' : '';
        status.textContent = Digits.describe(t);
      } catch (e) {
        status.className = 'bad';
        status.textContent = Digits.explain(e);
      }
      enable(true);
    });
  });
  status.textContent = 'พร้อมใช้งาน สำเนาเอกสารไว้ก่อนแปลงทุกครั้ง';
  enable(true);
});

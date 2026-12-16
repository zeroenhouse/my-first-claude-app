// クリック数の記録。リンク先はASPが発行したURLのまま（リダイレクトしない）で、記録は遷移を妨げずに別送する
document.addEventListener("click", function (e) {
  var a = e.target.closest("a[data-click]");
  if (a && navigator.sendBeacon) navigator.sendBeacon("/click/" + a.dataset.click);

  var c = e.target.closest("[data-copy]");
  if (c && navigator.clipboard) {
    navigator.clipboard.writeText(c.dataset.copy).then(function () {
      var t = c.textContent; c.textContent = "コピーしました";
      setTimeout(function () { c.textContent = t; }, 1500);
    });
  }
});

// 削除・返金など取り消せない操作の確認
document.addEventListener("submit", function (e) {
  var f = e.target.closest("form[data-confirm]");
  if (f && !window.confirm(f.dataset.confirm)) e.preventDefault();
});

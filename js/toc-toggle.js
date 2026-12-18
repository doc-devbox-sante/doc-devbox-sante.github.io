// Sommaire de droite ("Sur cette page") masqué par défaut, dépliable via le bouton.
(function () {
  var btn = document.getElementById('td-toc-toggle');
  if (!btn) return;
  var hasToc = document.querySelector('#td-toc-panel .td-toc nav');
  if (!hasToc) { btn.remove(); return; }
  function apply(open) {
    document.body.classList.toggle('toc-open', open);
    btn.setAttribute('aria-expanded', open ? 'true' : 'false');
  }
  var open = false;
  try { open = localStorage.getItem('dbx-toc-open') === '1'; } catch (e) {}
  apply(open);
  btn.addEventListener('click', function () {
    open = !document.body.classList.contains('toc-open');
    apply(open);
    try { localStorage.setItem('dbx-toc-open', open ? '1' : '0'); } catch (e) {}
  });
})();

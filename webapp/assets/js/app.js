/* ERS Cierre Fiscal AI - Frontend JS */

document.addEventListener('DOMContentLoaded', function () {

  // Auto-ocultar alertas de exito despues de 5s
  document.querySelectorAll('.alert-success').forEach(function (el) {
    setTimeout(function () {
      el.style.transition = 'opacity .4s';
      el.style.opacity = '0';
      setTimeout(function () { el.remove(); }, 400);
    }, 5000);
  });

  // Confirmar acciones destructivas
  document.querySelectorAll('[data-confirmar]').forEach(function (el) {
    el.addEventListener('click', function (e) {
      if (!confirm(el.dataset.confirmar)) e.preventDefault();
    });
  });

  // Marcar fila activa en tabla al hacer click
  document.querySelectorAll('.tabla tbody tr').forEach(function (tr) {
    tr.style.cursor = 'pointer';
    tr.addEventListener('click', function (e) {
      if (e.target.tagName === 'A' || e.target.tagName === 'BUTTON') return;
      const link = tr.querySelector('a[href^="/cliente"]') || tr.querySelector('a[href^="/reporte"]');
      if (link) window.location = link.href;
    });
  });

});

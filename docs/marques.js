// marques.js - El filtre de requeriments del Pas 3 (favorits / normals / no
// habituals) i el de text. Les marques es posen al PC. app.js munta l'arbre i
// deixa a cada bloc (_marques) l'element, si penja d'un favorit i els seus fills.
(function () {
  "use strict";
  function $(id) { return document.getElementById(id); }
  function mostrar(el, si) { el.classList.toggle("ocult", !si); }

  // El filtre per marques (favorits / normals / no habituals): les MATEIXES
  // regles que el PC (CatalegFavorits.ps1, _PassaFiltreMarques). Es recorda en
  // aquest mobil, a part del del PC. El que està marcat es veu sempre, i cap
  // casella marcada és com totes.
  var CLAU_MARQUES = "informes-filtre-requeriments";
  var MARQUES = ["Favorit", "Normal", "NoUsat"];
  function llegirMarques() {
    var o = null;
    try { o = JSON.parse(localStorage.getItem(CLAU_MARQUES) || "null"); } catch (e) {}
    var f = {};
    MARQUES.forEach(function (k) { f[k] = !(o && o[k] === false); });
    return f;
  }
  function marquesActiu(f) {
    var n = MARQUES.filter(function (k) { return f[k]; }).length;
    return n > 0 && n < MARQUES.length;
  }
  // favPare: penja d'una secció, subsecció o punt favorit.
  function passaMarca(el, favPare, f) {
    if (!marquesActiu(f)) return true;
    if (el.Favorit) return f.Favorit;
    if (el.NoUsat) return f.NoUsat;
    return f.Normal || (favPare && f.Favorit);
  }
  function favDins(el, favPare) { return el.Favorit ? true : el.NoUsat ? false : favPare; }

  function muntarFiltreMarques() {
    var f = llegirMarques();
    var caselles = $("filtre-marques").querySelectorAll("input");
    [].forEach.call(caselles, function (cb) {
      cb.checked = f[cb.value];
      cb.onchange = function () {
        var o = {};
        [].forEach.call(caselles, function (c) { o[c.value] = c.checked; });
        try { localStorage.setItem(CLAU_MARQUES, JSON.stringify(o)); } catch (e) {}
        filtrarArbre();
      };
    });
  }

  function filtrarArbre() {
    var needle = ($("filtre-def").value || "").toLowerCase();
    var f = {};
    [].forEach.call($("filtre-marques").querySelectorAll("input"), function (cb) { f[cb.value] = cb.checked; });
    var actiu = marquesActiu(f);
    var hSec = null, hSub = null;
    [].forEach.call($("arbre-def").children, function (w) {
      // Un títol sense res a sota no surt (mentre hi hagi algun filtre).
      if (w.classList.contains("seccio")) { hSec = w; hSub = null; mostrar(w, !needle && !actiu); return; }
      if (w.classList.contains("subseccio")) { hSub = w; mostrar(w, !needle && !actiu); return; }
      var d = w._marques;
      var passa = d.cb.checked || passaMarca(d.el, d.fav, f);
      var algunFill = false;
      d.fills.forEach(function (x) {
        var si = x.cb.checked || passaMarca(x.el, favDins(d.el, d.fav), f) || (passa && !x.el.NoUsat);
        mostrar(x.wrap, si);
        if (si) algunFill = true;
      });
      var match = (!needle || (w.dataset.text || "").indexOf(needle) >= 0) && (passa || algunFill);
      mostrar(w, match);
      if (match) { if (hSec) mostrar(hSec, true); if (hSub) mostrar(hSub, true); }
    });
  }

  window.Marques = {
    muntar: function () { muntarFiltreMarques(); filtrarArbre(); },
    filtrar: filtrarArbre,
    favDins: favDins
  };
})();

// Formulari del mòbil per preparar informes Cornellà.
// -----------------------------------------------------------------------------
// Llegeix les plantilles (dades/*.json servides per GitHub Pages), guia l'usuari
// pels passos, i al final: (a) ofereix enviar els requeriments per correu, i
// (b) prepara un "paquet" JSON que el PC convertirà en el .docx complet.
//
// La lògica de camps/claus/selecció replica EXACTAMENT la del PC
// (GenerarInforme.ps1) perquè el paquet sigui interpretable sense sorpreses.

(function () {
  "use strict";

  // ------- Utilitats que repliquen el PC -------------------------------------

  // PowerShell ConvertTo-Json (5.1) pot convertir un array d'1 element en
  // escalar. Normalitzem sempre a array.
  function asArray(x) {
    if (x === null || x === undefined) return [];
    return Array.isArray(x) ? x : [x];
  }

  // _ItemKey: "Secció::Item[::Fill]"
  function itemKey(sec, item, child) {
    return child ? (sec + "::" + item + "::" + child) : (sec + "::" + item);
  }

  var RE_CAMP = /\[CAMP:\s*([^\]]+?)\s*\]/g;
  var RE_OPCIO = /\[OPCIO:\s*([^\]]+?)\s*\]/g;

  // El que es VEU al desplegable quan una opcio es BUIDA. Una fila en blanc no
  // es distingeix d'un desplegable trencat; el que es DESA segueix sent "".
  // Mateix contracte que el PC ($Script:OpcioEtiquetaBuida, Camps.ps1:30-37):
  // les opcions es llegeixen pel VALOR, no per l'etiqueta, i els salts de linia
  // nomes es col-lapsen per pintar-les.
  var OPCIO_ETIQUETA_BUIDA = "(res)";
  function opcioEtiqueta(valor) {
    var s = String(valor === null || valor === undefined ? "" : valor);
    if (!s.trim()) return OPCIO_ETIQUETA_BUIDA;
    return s.replace(/\s+/g, " ").trim();
  }

  // _ParseOpcio: "nom | A | B" -> {name, options:[A,B]}
  //
  // UNA OPCIO BUIDA ES UNA OPCIO: "Afegito? | | text" vol dir "res o aquest
  // text". Filtrar-la treia la manera de dir que no i el text sortia SEMPRE, o
  // sigui que el correu del mobil i l'informe del PC deien coses diferents per
  // al mateix requeriment. El PC ho va corregir a Camps.ps1:45-53; aixo n'es el
  // port. Com que l'opcio buida sol anar primera, tambe passa a ser el defecte.
  function parseOpcio(raw) {
    var segs = raw.split("|");
    var name = segs[0].trim();
    var opts = [];
    for (var i = 1; i < segs.length; i++) {
      opts.push(segs[i].trim());
    }
    return { name: name, options: opts };
  }

  // (El detector de camps del PC, _AddFieldsFromText, no te copia aqui: la
  // pantalla els treu de segmentRichText. La prova creuada de
  // 08-correu-format.ps1 comprova que tots dos en troben els mateixos.)

  // Apply-Fields: substitueix [OPCIO:] i [CAMP:] pels valors.
  function applyFields(text, values) {
    if (!text) return "";
    var out = text.replace(RE_OPCIO, function (_, g) {
      var name = parseOpcio(g).name;
      return (values && values[name] !== undefined) ? String(values[name]) : "";
    });
    out = out.replace(RE_CAMP, function (_, g) {
      var raw = g.trim(), name = raw;
      var p = raw.indexOf("(");
      if (p >= 0) name = raw.substring(0, p).trim();
      return (values && values[name] !== undefined) ? String(values[name]) : "";
    });
    return out;
  }

  // ELS CAMPS ES RESOLEN PER BLOC, NO LINIA A LINIA (Apply-FieldsToLines,
  // Camps.ps1:132-149). Cada paragraf del cataleg es una BodyLine. Si algu prem
  // Enter DINS d'un [OPCIO: ...] -cosa que l'editor permet-, el marcador queda
  // partit en dues linies i cap de les dues en te un de sencer: resolent linia
  // a linia no s'hi troba res i el marcador surt TAL QUAL al correu del titular.
  // Ajuntar, resoldre i tornar a partir arregla les dues cares del problema: el
  // marcador partit es resol, i el salt de linia que hi hagi DINS del valor
  // triat torna a sortir com a linia propia.
  function applyFieldsToLines(lines, values) {
    return applyFields(asArray(lines).join("\n"), values).split("\n");
  }

  // _SplitTextAndUrls: separa el text dels enllaços d'una línia. Viu a
  // correu.js: el correu i la resta de l'app l'han de partir igual.
  function splitTextAndUrls(line) { return Correu.splitTextAndUrls(line); }

  // Build-SelectionFromKeys: reconstrueix la selecció (seccions amb items).
  function reconstructSelection(catalog, keysSet) {
    var result = [];
    asArray(catalog.Sections).forEach(function (sec) {
      var chosen = [];
      asArray(sec.Items).forEach(function (el) {
        if (el.Kind === "subsection" || el.Kind === "intro") {
          chosen.push({ Kind: el.Kind, Short: el.Short, BodyLines: asArray(el.BodyLines), Children: [], Selected: false });
          return;
        }
        var isSel = keysSet.has(itemKey(sec.Title, el.Short));
        var chosenChildren = [];
        asArray(el.Children).forEach(function (ch) {
          if (keysSet.has(itemKey(sec.Title, el.Short, ch.Short))) {
            chosenChildren.push({ Kind: ch.Kind, Short: ch.Short, BodyLines: asArray(ch.BodyLines) });
          }
        });
        if (isSel || chosenChildren.length > 0) {
          chosen.push({ Kind: "item", Short: el.Short, BodyLines: asArray(el.BodyLines), Children: chosenChildren, Selected: isSel });
        }
      });
      if (chosen.some(function (x) { return x.Kind === "item"; })) {
        result.push({ Title: sec.Title, Items: chosen });
      }
    });
    return result;
  }

  // Treu els marcadors de negreta/cursiva (en text pla del correu no es poden
  // representar, així que es mostren sense els símbols **...** i //...//).
  function stripMarkers(t) {
    if (!t) return "";
    return String(t).replace(/\*\*(.+?)\*\*/g, "$1").replace(/\/\/(.+?)\/\//g, "$1").replace(/!!(.+?)!!/g, "$1");
  }

  // ------- Camps inline (opcions/text dins del propi text) --------------------
  // Treu TOTS els marcadors ** i // (encara que un parell quedi partit per un
  // [OPCIO:]/[CAMP:]); només per a la previsualització en pantalla.
  function stripMarkersLoose(t) {
    if (!t) return "";
    return String(t).replace(/\*\*/g, "").replace(/\/\//g, "");
  }

  // Segmenta un text amb [OPCIO:]/[CAMP:] en trossos ordenats per renderitzar-lo
  // amb controls inline. Equival a _SegmentRichText del PC.
  function segmentRichText(text) {
    var segs = [];
    if (!text) return segs;
    var rx = /\[OPCIO:\s*([^\]]+?)\s*\]|\[CAMP:\s*([^\]]+?)\s*\]/g;
    var pos = 0, m;
    while ((m = rx.exec(text)) !== null) {
      if (m.index > pos) {
        var plain = stripMarkersLoose(text.substring(pos, m.index));
        if (plain) segs.push({ kind: "text", text: plain });
      }
      if (m[1] !== undefined) {
        var p = parseOpcio(m[1]);
        segs.push({ kind: "opcio", name: p.name, options: p.options });
      } else {
        var raw = m[2].trim(), name = raw, hint = "";
        var pi = raw.indexOf("(");
        if (pi >= 0) { name = raw.substring(0, pi).trim(); hint = raw.substring(pi).trim().replace(/^\(/, "").replace(/\)$/, ""); }
        segs.push({ kind: "camp", name: name, hint: hint });
      }
      pos = m.index + m[0].length;
    }
    if (pos < text.length) {
      var plain2 = stripMarkersLoose(text.substring(pos));
      if (plain2) segs.push({ kind: "text", text: plain2 });
    }
    return segs;
  }

  // Assegura que un camp tingui un valor per defecte a estat.fieldValues.
  function ensureFieldValue(name, type, options) {
    if (estat.fieldValues[name] === undefined) {
      estat.fieldValues[name] = (type === "choice" && options.length) ? options[0] : "";
    }
  }

  // Desa un valor de camp i sincronitza tots els controls amb el mateix nom
  // (un mateix camp pot sortir a diversos llocs alhora).
  function setFieldValue(name, value) {
    estat.fieldValues[name] = value;
    [].forEach.call(document.querySelectorAll("[data-fieldname]"), function (el) {
      if (el.dataset.fieldname === name && el.value !== value) el.value = value;
    });
  }

  // Text "ric" d'un element (item/fill): només la part de TEXT de cada BodyLine
  // (els URLs no s'editen aquí).
  //
  // Amb SALT DE LINIA, no amb espai (_RichTextOfBodyLines, Camps.ps1:327-337):
  // la pantalla i el document han de veure EXACTAMENT el mateix text. Unint amb
  // espai, un marcador partit per un Enter SI que es detectava aqui -el
  // desplegable sortia i tot semblava correcte- pero despres no es resolia, i
  // el valor triat no coincidia amb el que s'escrivia.
  function richTextOf(el) {
    var parts = [];
    asArray(el.BodyLines).forEach(function (ln) {
      var s = splitTextAndUrls(ln);
      if (s.text) parts.push(s.text);
    });
    return parts.join("\n");
  }

  // Renderitza un text dins d'un contenidor barrejant text i controls inline
  // per als [OPCIO:]/[CAMP:]. Equival a _RenderRichInto del PC.
  function renderRich(container, text) {
    segmentRichText(text).forEach(function (seg) {
      if (seg.kind === "text") {
        container.appendChild(document.createTextNode(seg.text + " "));
        return;
      }
      if (!seg.name) return;
      if (seg.kind === "opcio") {
        ensureFieldValue(seg.name, "choice", seg.options);
        var sel = document.createElement("select");
        sel.className = "inline-camp";
        sel.dataset.fieldname = seg.name;
        seg.options.forEach(function (o) {
          var op = document.createElement("option");
          op.value = o; op.textContent = opcioEtiqueta(o);
          sel.appendChild(op);
        });
        sel.value = (estat.fieldValues[seg.name] !== undefined) ? estat.fieldValues[seg.name] : (seg.options[0] || "");
        estat.fieldValues[seg.name] = sel.value;
        sel.addEventListener("change", function () { setFieldValue(seg.name, sel.value); });
        container.appendChild(sel);
      } else {
        ensureFieldValue(seg.name, "text", []);
        var inp = document.createElement("input");
        inp.type = "text";
        inp.className = "inline-camp";
        inp.dataset.fieldname = seg.name;
        if (seg.hint) inp.placeholder = seg.hint;
        inp.value = estat.fieldValues[seg.name] || "";
        inp.addEventListener("input", function () { setFieldValue(seg.name, inp.value); });
        container.appendChild(inp);
      }
    });
  }

  // Llista de requeriments numerada, PORTADA FIDELMENT de _WriteCatalegBody del
  // PC (mateixa numeració global, subseccions emeses només quan les segueix un
  // ítem real, fills sagnats sense numerar, separació text/URL). Així el correu
  // coincideix amb l'informe generat.
  function buildRequirementsList(selSections, values) {
    var lines = [];
    var n = 0;
    var lastSection = null;
    // Emissio d'un node 'intro' (text fix): mateixa forma per al de la seccio i
    // per al de la subseccio.
    function emetIntro(node) {
      applyFieldsToLines(node.BodyLines, values).forEach(function (l) {
        var s = splitTextAndUrls(l);
        if (s.text) lines.push(stripMarkers(s.text));
        s.urls.forEach(function (u) { lines.push("   " + u); });
      });
    }
    selSections.forEach(function (sec) {
      // Secció / subsecció derivada del títol amb " - " (com fa el PC).
      var idx = sec.Title.indexOf(" - ");
      var secName, subFromTitle = null;
      if (idx >= 0) { secName = sec.Title.substring(0, idx).trim(); subFromTitle = sec.Title.substring(idx + 3).trim(); }
      else secName = sec.Title.trim();
      if (secName !== lastSection) {
        lines.push("");
        lines.push(secName.toUpperCase());
        lastSection = secName;
      }
      if (subFromTitle) lines.push(subFromTitle);

      // UN TEXT FIX ES DE LA SECCIO O DE LA SUBSECCIO, SEGONS ON ESTIGUI
      // (Build-CatalegBlocs, MotorInforme.ps1:373-412). Abans, QUALSEVOL
      // subseccio invalidava l'intro pendent, i per tant un text posat a la
      // SECCIO -abans de la primera subseccio- no sortia MAI: els seus items
      // pengen de les subseccions, i el primer marcador de subseccio ja se
      // l'havia endut.
      //   - intro d'ABANS de la primera subseccio -> es de la SECCIO: sobreviu
      //     als canvis de subseccio i surt amb el PRIMER item que s'emeti.
      //   - intro de DINS d'una subseccio -> es d'aquella subseccio i mor amb ella.
      var pendingSub = null, pendingIntro = null, introSeccio = null, dinsSub = false;
      sec.Items.forEach(function (el) {
        if (el.Kind === "subsection") { pendingSub = el; dinsSub = true; pendingIntro = null; return; }
        if (el.Kind === "intro") { if (dinsSub) { pendingIntro = el; } else { introSeccio = el; } return; }

        var hasChildren = !!(el.Children && el.Children.length > 0);
        if (!(el.Selected || hasChildren)) return;   // res a emetre per a aquest ítem
        var itemLines = applyFieldsToLines(el.BodyLines, values);

        // Subsecció/intro pendents: només quan ve un ítem real. L'intro de la
        // SECCIÓ va ABANS del títol de la subsecció: introdueix tot el que ve
        // després, no només el primer grup.
        if (introSeccio) { emetIntro(introSeccio); introSeccio = null; }
        if (pendingSub) { lines.push("· " + stripMarkers(pendingSub.Short)); pendingSub = null; }
        if (pendingIntro) { emetIntro(pendingIntro); pendingIntro = null; }

        var itemWritten = false;
        if (itemLines.length > 0) {
          n++;
          var p0 = splitTextAndUrls(itemLines[0]);
          lines.push(n + ". " + stripMarkers(p0.text));
          p0.urls.forEach(function (u) { lines.push("   " + u); });
          for (var i = 1; i < itemLines.length; i++) {
            var s = splitTextAndUrls(itemLines[i]);
            if (s.text) lines.push("   " + stripMarkers(s.text));
            s.urls.forEach(function (u) { lines.push("   " + u); });
          }
          itemWritten = true;
        }
        if (hasChildren) {
          el.Children.forEach(function (ch) {
            var childLines = applyFieldsToLines(ch.BodyLines, values);
            if (!childLines.length) return;
            if (!itemWritten) { n++; itemWritten = true; }
            for (var j = 0; j < childLines.length; j++) {
              var s = splitTextAndUrls(childLines[j]);
              if (s.text) lines.push("   - " + stripMarkers(s.text));
              s.urls.forEach(function (u) { lines.push("     " + u); });
            }
          });
        }
      });
    });
    return lines.join("\n").trim();
  }

  function avuiDDMMYYYY() {
    var d = new Date();
    function p(x) { return (x < 10 ? "0" : "") + x; }
    return p(d.getDate()) + "/" + p(d.getMonth() + 1) + "/" + d.getFullYear();
  }

  // Textos EDITABLES del correu (des de dades/email-textos.json; l'app del PC els
  // pot modificar). NOMES hi ha ASSUMPTE i COS: al cos hi surt TOT, i els
  // requeriments seleccionats s'insereixen alla on posis la variable
  // {REQUERIMENTS}. Variables: {REQUERIMENTS} {ID_GIA} {ADRECA} {ACTIVITAT}
  // {TITULAR} {DATA}. El cos accepta **negreta** i els enllacos http(s) es
  // tornen clicables sols.
  //
  // EL JSON ES L'UNIC ORIGEN. Aqui hi havia una copia sencera dels textos com a
  // fallback, i una tercera al PC (EmailTextos.ps1). El que les mantenia
  // sincronitzades era un comentari, i van DIVERGIR: el JSON va guanyar
  // l'enllac castella de la seu i les copies es van quedar enrere, o sigui que
  // quan el fetch fallava s'enviava al titular una versio VELLA del correu
  // sense adonar-se'n ningu. Ara, si no es poden llegir, no s'envia cap correu
  // (vegeu emailTextosError) i la resta del formulari segueix funcionant: el
  // paquet per al PC no els necessita.
  var emailTextos = null;
  var emailTextosError = "";

  // Aplica el fitxer carregat. Sense fitxer o sense les claus obligatories, deixa
  // emailTextos a null i apunta el motiu.
  function aplicarEmailTextos(obj) {
    if (!obj) {
      emailTextosError = "no s'han pogut carregar els textos del correu (dades/email-textos.json).";
      return;
    }
    if (obj.assumpte == null || String(obj.assumpte) === "" ||
        obj.cos == null || String(obj.cos) === "") {
      emailTextosError = "els textos del correu no tenen assumpte o cos.";
      return;
    }
    // dest: a qui va per defecte (Configuracio -> Correu del mobil, al PC).
    // Sense la clau, el titular, que es el que s'ha fet sempre.
    emailTextos = { assumpte: String(obj.assumpte), cos: String(obj.cos), bcc: asArray(obj.bcc),
                    dest: obj.dest == null ? ["titular"] : asArray(obj.dest),
                    introDoc: String(obj.introDoc || ""), introDocSenseAnotacio: String(obj.introDocSenseAnotacio || ""),
                    introInsp: String(obj.introInsp || "") };
    emailTextosError = "";
  }

  // Substitueix els placeholders {ID_GIA}, {ADRECA}, {ACTIVITAT}, {TITULAR}, {DATA}.
  function fillPh(s, h) {
    h = h || {};
    return String(s == null ? "" : s)
      .replace(/\{ID_GIA\}/g, h.ID_GIA || "")
      .replace(/\{EXP_NUM\}/g, h.EXP_NUM || "")
      .replace(/\{ADRECA\}/g, h.ADRECA || "")
      .replace(/\{ACTIVITAT\}/g, h.ACTIVITAT || "")
      .replace(/\{TITULAR\}/g, h.TITULAR || "")
      .replace(/\{DATA\}/g, avuiDDMMYYYY());
  }

  // LES DADES DEL CORREU que comparteixen la versio HTML i la de text pla: les
  // linies de la capcalera ('0 CAPCALERA': ID GIA ... Objecte) i la frase que
  // introdueix els requeriments segons l'origen. Al mobil l'origen per defecte
  // es la visita; sense data d'inspeccio, la d'avui (tambe a l'Objecte).
  function dadesCorreu() {
    var h = estat.header || {}, avui = avuiDDMMYYYY();
    var o = {
      ORIGEN_TIPUS: h.ORIGEN_TIPUS || "insp",
      NUM_ANOTACIO: h.NUM_ANOTACIO || "", DATA_ANOTACIO: h.DATA_ANOTACIO || "",
      DATA_INSPECCIO: h.DATA_INSPECCIO || avui, MOTIU_VISITA: h.MOTIU_VISITA || ""
    };
    var valors = {};
    Object.keys(h).forEach(function (k) { valors[k] = h[k]; });
    valors.ORIGEN = Correu.origenText(capcalera.Origen || {}, o);
    var linies = asArray(capcalera.Correu).map(function (l) {
      return { Etiqueta: l.Etiqueta, Valor: Correu.omplePlantilla(l.Plantilla, valors) };
    });
    return { linies: linies, intro: Correu.intro(emailTextos, o, avui) };
  }

  // Cos del correu en TEXT pla (fallback mailto): el mateix cos, amb la
  // capcalera com a linies "Etiqueta Valor" i **marques** tretes.
  function buildEmailBody(selSections, values) {
    var h = estat.header || {}, d = dadesCorreu();
    var cap = d.linies.filter(function (l) { return String(l.Valor || "").trim() !== ""; })
      .map(function (l) { return l.Etiqueta + " " + l.Valor; }).join("\n") + (capcalera.Titol ? "\n\n" + capcalera.Titol : "");
    var req = buildRequirementsList(selSections, values);
    return stripMarkers(fillPh(emailTextos.cos, h).replace(/\{INTRO\}/g, d.intro))
      .replace("{CAPCALERA}", cap).replace("{REQUERIMENTS}", req);
  }

  // ------- Versió HTML del correu (el que envia el PC amb EmailJS i la previsualització) --------
  // EL FORMAT ES EL DE L'INFORME DE REQ1, I EL MATEIX QUE EL CORREU DEL PC.
  // Abans aqui hi havia un pintor propi (seccions en negreta, subseccions
  // subratllades, enllacos sagnats, cap linia en blanc entre punts) que no
  // s'assemblava ni a l'informe ni al correu del PC. Ara els
  // blocs i l'HTML els fa correu.js, que es la copia de CorreuFormat.ps1 (hi ha
  // prova que dona el mateix HTML), amb les mides de dades/correu-format.json.
  function esc(s) { return Correu.esc(s); }

  function buildEmailHTML(selSections, values) {
    var h = estat.header || {}, d = dadesCorreu();
    // Les conclusions NO van al correu (tampoc al del PC): nomes a l'informe.
    var blocs = Correu.blocsDeSeleccio(selSections, function (node) { return applyFieldsToLines(node.BodyLines, values); });
    return Correu.cosAHtml(emailTextos.cos,
      function (l) { return fillPh(l, h).replace(/\{INTRO\}/g, d.intro); },
      Correu.capcaleraHtml(d.linies, correuFormat, capcalera.Titol), Correu.blocsAHtml(blocs, correuFormat), correuFormat);
  }

  // ------- Estat de l'aplicació ----------------------------------------------

  var manifest = null, conclusions = null, capcalera = null, correuFormat = null;
  var catalegCache = {};       // baseName -> JSON del catàleg
  var estat = {
    cataleg: null,             // baseName
    header: {},                // ID_GIA, EXP_NUM, ...
    keys: new Set(),           // claus de deficiències seleccionades
    conclTitles: new Set(),    // títols de conclusions seleccionades
    fieldValues: {}            // name -> valor
  };

  // Els camps (opcions/text lliure) ja no tenen un pas propi: s'omplen inline
  // dins del text, al pas de deficiències i al de conclusions.
  var PASSOS = ["cataleg", "capcalera", "deficiencies", "conclusions", "final"];
  var passActual = 0;

  var HEADER_KEYS = ["ID_GIA", "EXP_NUM", "TITULAR", "ADRECA", "ACTIVITAT", "CLASSIFICACIO", "ORIGEN_TIPUS", "NUM_ANOTACIO", "DATA_ANOTACIO", "DATA_INSPECCIO", "MOTIU_VISITA"];

  // Claus de capcalera que NO es mostren al bloc generic "opcional".
  //
  // Els camps del bloc generic surten de capcalera.Placeholders, que son els
  // <<...>> del 0 CAPCALERA.docx. Tres d'aquells NO els omple l'usuari:
  //   ORIGEN        el munta el bloc "Origen de l'informe" (_BuildOrigenText).
  //   DATES         nomes es d'actes extraordinaries, que el mobil no fa.
  //   CLASSIFICACIO surt sola de la base (activitats.json) en cercar l'ID, i
  //                 va al paquet; el PC la completa de l'Excel si hi falta.
  // Sense aixo el mobil pintava tres quadres de text que no anaven enlloc: el
  // que s'hi escrivia el trepitjava el PC en generar, o no s'usava mai.
  var HEADER_SKIP_GENERIC = {
    ID_GIA: 1, ORIGEN_TIPUS: 1, NUM_ANOTACIO: 1, DATA_ANOTACIO: 1, DATA_INSPECCIO: 1, MOTIU_VISITA: 1,
    ORIGEN: 1, DATES: 1, CLASSIFICACIO: 1
  };

  // ------- DOM ----------------------------------------------------------------
  function $(id) { return document.getElementById(id); }
  function mostrar(el, si) { el.classList.toggle("ocult", !si); }

  // ------- Càrrega de dades ---------------------------------------------------
  function carregarJson(ruta) {
    return fetch(ruta, { cache: "no-cache" }).then(function (r) {
      if (!r.ok) throw new Error("No s'ha pogut carregar " + ruta + " (" + r.status + ")");
      return r.json();
    });
  }

  // LA PANTALLA D'INICI (octubre 2026): 1 Consultar planol (planol.html) o 2
  // Generar informe. Amb ?gia=X (el "Fer informe" del planol) es va directe al
  // Pas 2 amb l'ID cercat: l'usuari ho revisa i prem Seguent.
  var dadesLlestes = false, modeGenerar = false;
  var giaInicial = (function () {
    try { return (new URLSearchParams(window.location.search).get("gia") || "").trim(); } catch (e) { return ""; }
  })();

  function generar() {
    modeGenerar = true;
    mostrar($("inici"), false);
    mostrar($("btn-tornar-inici"), true);
    // El "enrere" del telefon (gest o boto) tambe torna a l'inici, no surt de
    // la web: una entrada d'historial per a l'informe.
    try { window.history.pushState({ informe: true }, ""); } catch (e) { }
    if (dadesLlestes) { comencar(); } else { mostrar($("carregant"), true); }
  }

  function comencar() {
    mostrar($("carregant"), false);
    mostrar($("navegacio"), true);
    if (giaInicial) {
      anarA(PASSOS.indexOf("capcalera"));
      $("in-gia").value = giaInicial;
      estat.header.ID_GIA = giaInicial;
      cercarActivitat();
      giaInicial = "";
      // Que tornar a carregar la pagina no torni a cercar el mateix ID.
      try { window.history.replaceState(window.history.state, "", window.location.pathname); } catch (e) { }
    } else {
      anarA(passosAbastables()[0]);
    }
  }

  // TORNAR A L'INICI deixant l'informe (octubre 2026, l'usuari: "a Generar
  // informe no hi ha la fletxa d'anar enrere [...] anar enrere cancel·lant el
  // proces que s'estigui fent d'informe"). Si ja s'hi ha posat alguna cosa, es
  // pregunta: el que hi ha no es pot recuperar.
  function hiHaFeina() {
    return !!(($("in-gia").value || "").trim() || estat.keys.size || estat.conclTitles.size ||
              Object.keys(estat.fieldValues || {}).length);
  }
  function tornarInici(ev) {
    if (ev && ev.preventDefault) { ev.preventDefault(); }
    if (!modeGenerar) { return true; }
    if (hiHaFeina() && !window.confirm("Vols deixar aquest informe? Es perdrà el que hi has posat.")) { return false; }
    reinici();
    modeGenerar = false;
    PASSOS.forEach(function (p) { mostrar($("pas-" + p), false); });
    mostrar($("navegacio"), false);
    mostrar($("carregant"), false);
    mostrar($("btn-tornar-inici"), false);
    mostrar($("inici"), true);
    window.scrollTo(0, 0);
    return true;
  }

  function inici() {
    $("btn-generar").addEventListener("click", generar);
    $("btn-tornar-inici").addEventListener("click", function (ev) {
      // Amb l'entrada d'historial de generar(), la fletxa fa el mateix que
      // l'enrere del telefon: un sol cami (popstate).
      ev.preventDefault();
      if (window.history.state && window.history.state.informe) { window.history.back(); } else { tornarInici(); }
    });
    window.addEventListener("popstate", function () {
      if (!modeGenerar) { return; }
      // Si es cancel·la la pregunta, l'informe continua: es torna a posar
      // l'entrada que l'enrere acaba de treure.
      if (!tornarInici()) { try { window.history.pushState({ informe: true }, ""); } catch (e) { } }
    });
    if (giaInicial) { generar(); }
    Promise.all([
      carregarJson("dades/manifest.json"),
      carregarJson("dades/conclusions.json").catch(function () { return { HeaderText: "", Selectable: [], Always: [] }; }),
      carregarJson("dades/capcalera.json").catch(function () { return { Placeholders: HEADER_KEYS }; }),
      carregarJson("dades/email-textos.json").catch(function () { return null; }),
      carregarJson("dades/correu-format.json").catch(function () { return null; })
    ]).then(function (res) {
      manifest = res[0];
      conclusions = res[1];
      capcalera = res[2];
      aplicarEmailTextos(res[3]);
      correuFormat = res[4];
      // SENSE EL FORMAT O LA CAPCALERA NO HI HA CORREU, com sense els textos:
      // un correu amb un format inventat aqui seria una segona copia.
      if (emailTextos && (!correuFormat || !asArray(capcalera.Correu).length)) {
        emailTextos = null;
        emailTextosError = "no s'ha pogut carregar el format del correu (dades/correu-format.json o dades/capcalera.json).";
      }
      muntarCataleg();
      muntarCapcalera();
      muntarDrive();
      // Reconnexió silenciosa amb Drive si ja s'havia autoritzat abans (sense
      // tornar a mostrar la finestra de permisos).
      if (window.Drive && Drive.reconnectarSilenci) {
        Drive.reconnectarSilenci().then(function (ok) { if (ok) estatDrive(true); });
      }
      dadesLlestes = true;
      if (modeGenerar) { comencar(); }
    }).catch(function (e) {
      mostrar($("carregant"), true);
      $("carregant").innerHTML = '<span class="error">Error carregant les dades: ' + esc(e.message) +
        "<br>Comprova que el PC hagi pujat les dades (Actualitzar.bat) i que GitHub Pages estigui actiu.</span>";
    });
  }

  // ------- Pas 1: catàleg -----------------------------------------------------
  function muntarCataleg() {
    var sel = $("sel-cataleg");
    sel.innerHTML = "";
    asArray(manifest.Catalegs).forEach(function (b) {
      var o = document.createElement("option");
      o.value = b; o.textContent = b;
      sel.appendChild(o);
    });
    estat.cataleg = asArray(manifest.Catalegs)[0] || null;
    sel.value = estat.cataleg;
    sel.addEventListener("change", function () { estat.cataleg = sel.value; });
  }

  // ------- Pas 2: capçalera ---------------------------------------------------
  function muntarCapcalera() {
    var cont = $("camps-capcalera");
    cont.innerHTML = "";
    var placeholders = asArray(capcalera.Placeholders).length ? asArray(capcalera.Placeholders) : HEADER_KEYS;
    placeholders.forEach(function (k) {
      if (HEADER_SKIP_GENERIC[k]) return; // ID_GIA té camp propi; l'anotació/inspecció van al bloc Origen
      var lbl = document.createElement("label");
      lbl.textContent = k;
      var inp = document.createElement("input");
      inp.type = "text";
      inp.id = "hdr-" + k;
      inp.addEventListener("input", function () { estat.header[k] = inp.value; });
      cont.appendChild(lbl);
      cont.appendChild(inp);
    });

    $("in-gia").addEventListener("input", function () {
      estat.header.ID_GIA = $("in-gia").value.trim();
      // Les dades de la cerca son d'UN ID GIA: si es canvia, no s'hi poden
      // quedar (sortia un informe amb el GIA nou i el titular de l'anterior).
      if (dadesDe && estat.header.ID_GIA !== dadesDe) {
        buidarDadesCerca(true);
        $("msg-cerca").textContent = "Has canviat l'ID GIA: prem Cercar.";
      }
    });
    $("btn-cercar").addEventListener("click", cercarActivitat);
    muntarOrigen();
  }

  // Bloc "Origen de l'informe": documentació aportada (Núm./Data d'anotació) o
  // visita d'inspecció (Data d'inspecció). Al mòbil, per defecte INSPECCIÓ.
  // Es lliga UN sol cop (a muntarCapcalera); l'estat es reinicia a reinici().
  function muntarOrigen() {
    if (!estat.header.ORIGEN_TIPUS) estat.header.ORIGEN_TIPUS = "insp";
    [].forEach.call(document.getElementsByName("origen"), function (r) {
      r.checked = (r.value === estat.header.ORIGEN_TIPUS);
      r.addEventListener("change", function () {
        if (r.checked) { estat.header.ORIGEN_TIPUS = r.value; renderCampsOrigen(); }
      });
    });
    renderCampsOrigen();
  }

  // Mostra els camps que corresponen a l'origen triat (prefills des de l'estat).
  function renderCampsOrigen() {
    var cont = $("camps-origen");
    cont.innerHTML = "";
    var camps = (estat.header.ORIGEN_TIPUS === "doc")
      ? [["NUM_ANOTACIO", "Núm. d'anotació"], ["DATA_ANOTACIO", "Data d'anotació (dd/mm/aaaa)"]]
      : [["DATA_INSPECCIO", "Data d'inspecció (dd/mm/aaaa)"]];
    camps.forEach(function (c) {
      var k = c[0];
      var lbl = document.createElement("label");
      lbl.textContent = c[1];
      var inp = document.createElement("input");
      inp.type = "text";
      inp.id = "hdr-" + k;
      inp.value = estat.header[k] || "";
      inp.addEventListener("input", function () { estat.header[k] = inp.value; });
      cont.appendChild(lbl);
      cont.appendChild(inp);
    });
    // EL MOTIU DE LA VISITA (Queixa, Pla de verificació o totes dues): va a
    // l'Objecte i Excel Comprovar el mira (_MotiuVisitaText, MotorInforme.ps1).
    if (estat.header.ORIGEN_TIPUS !== "doc") {
      var m = String(estat.header.MOTIU_VISITA || "");
      cont.appendChild(Object.assign(document.createElement("label"), { textContent: "Motiu de la visita" }));
      [["queixa", "Queixa"], ["pla", "Pla de verificació (l'any de la visita)"]].forEach(function (o) {
        var lab = document.createElement("label"), cb = document.createElement("input");
        lab.className = "confirm"; cb.type = "checkbox"; cb.id = "motiu-" + o[0]; cb.checked = m.indexOf(o[0]) >= 0;
        cb.addEventListener("change", function () {
          var q = $("motiu-queixa").checked, p = $("motiu-pla").checked;
          estat.header.MOTIU_VISITA = q && p ? "queixa+pla" : (q ? "queixa" : (p ? "pla" : ""));
          if (q || p) avisNav("");
        });
        lab.appendChild(cb); lab.appendChild(document.createTextNode(" " + o[1])); cont.appendChild(lab);
      });
    }
  }

  // De quin ID GIA son les dades carregades ("" = cap cerca, o escrites a ma).
  var dadesDe = "";
  // Treu tot el que ve de la base d'activitats (omplirCapcalera), el destinatari
  // del correu inclos: nomes s'omplia si era buit i el segon informe seguit
  // s'enviava al titular del primer (auditoria, desembre 2026).
  // tot: tambe l'anotacio, que s'escriu a ma (en canviar d'activitat; no en cercar).
  function buidarDadesCerca(tot) {
    dadesDe = "";
    HEADER_KEYS.forEach(function (k) {
      if (k === "ID_GIA" || k === "ORIGEN_TIPUS" || k === "DATA_INSPECCIO" || k === "MOTIU_VISITA") return;
      if (!tot && (k === "NUM_ANOTACIO" || k === "DATA_ANOTACIO")) return;
      estat.header[k] = "";
      if ($("hdr-" + k)) $("hdr-" + k).value = "";
    });
    ["MOBIL", "EMAIL", "EMAIL_REP"].forEach(function (k) { estat.header[k] = ""; });
    ["tit-rao", "tit-mobil", "tit-email"].forEach(function (id) { $(id).textContent = "—"; });
    $("chk-titular").checked = false;
    $("in-destinatari").value = "";
  }

  function omplirCapcalera(act) {
    buidarDadesCerca();
    dadesDe = $("in-gia").value.trim();
    estat.header.ID_GIA = dadesDe;
    HEADER_KEYS.forEach(function (k) {
      if (k === "ID_GIA") return;
      if (act[k] !== undefined) {
        estat.header[k] = act[k];
        var inp = $("hdr-" + k);
        if (inp) inp.value = act[k];
      }
    });
    // Dades del titular (només a l'app, per confirmar-les). La casella s'ha de
    // tornar a marcar amb cada cerca nova (buidarDadesCerca).
    $("tit-rao").textContent = act.TITULAR || "—";
    $("tit-mobil").textContent = act.MOBIL || "—";
    $("tit-email").textContent = act.EMAIL || "—";
    estat.header.MOBIL = act.MOBIL || "";
    estat.header.EMAIL = act.EMAIL || "";
    estat.header.EMAIL_REP = act.EMAIL_REP || "";
    $("det-capcalera").open = true;
  }

  function cercarActivitat() {
    var gia = $("in-gia").value.trim();
    var msg = $("msg-cerca");
    if (!gia) { msg.textContent = "Escriu un ID GIA."; return; }
    // Una resposta que arriba quan l'ID ja s'ha canviat no es fa servir.
    var canviat = function () { return $("in-gia").value.trim() !== gia; };

    if (!window.Drive || !Drive.disponible()) {
      // Sense Drive: provem el fitxer local de DEMO (activitats falses).
      carregarJson("dades/activitats.json").then(function (data) {
        if (canviat()) return;
        var act = ((data && data.ById) || {})[gia];
        if (!act) { msg.textContent = "(Demo) Prova amb 1001, 1002 o 1003 — o omple les dades a mà."; return; }
        omplirCapcalera(act);
        msg.textContent = "(Demo) Dades de prova carregades.";
      }).catch(function () {
        msg.textContent = "Drive no configurat: omple les dades a mà (o el PC les omplirà en generar).";
      });
      return;
    }

    msg.textContent = "Connectant amb Drive…";
    var pas = Drive.connectat() ? Promise.resolve() : Drive.connectar();
    pas.then(function () {
      estatDrive(true);
      msg.textContent = "Cercant…";
      return Drive.llegirActivitats();
    }).then(function (data) {
      if (canviat()) { msg.textContent = "Has canviat l'ID GIA: prem Cercar."; return; }
      var act = ((data && data.ById) || {})[gia];
      if (!act) { msg.textContent = "L'ID GIA " + gia + " no s'ha trobat a la base de dades."; return; }
      omplirCapcalera(act);
      msg.textContent = "Dades trobades (" + (data.Source || "") + ").";
    }).catch(function (e) {
      msg.innerHTML = '<span class="error">' + esc(e.message) + "</span>";
    });
  }

  // ------- Pas 3: deficiències ------------------------------------------------
  function carregarCataleg() {
    if (catalegCache[estat.cataleg]) return Promise.resolve(catalegCache[estat.cataleg]);
    return carregarJson("dades/cataleg-" + estat.cataleg + ".json").then(function (c) {
      catalegCache[estat.cataleg] = c;
      return c;
    });
  }

  // Les marques del PC: favorit (vermell) i no usat mai (gris).
  function classeMarca(el) { return !el ? "" : el.Favorit ? " favorit" : el.NoUsat ? " nousat" : ""; }

  function muntarDeficiencies(catalog) {
    var cont = $("arbre-def");
    cont.innerHTML = "";
    asArray(catalog.Sections).forEach(function (sec) {
      var hSec = document.createElement("div");
      hSec.className = "seccio" + classeMarca(sec);
      hSec.textContent = sec.Title;
      cont.appendChild(hSec);
      var favSec = Marques.favDins(sec, false), favAra = favSec;

      asArray(sec.Items).forEach(function (el) {
        if (el.Kind === "intro") return;
        if (el.Kind === "subsection") {
          var sub = document.createElement("div");
          sub.className = "subseccio" + classeMarca(el);
          sub.textContent = el.Short;
          cont.appendChild(sub);
          favAra = Marques.favDins(el, favSec);
          return;
        }
        // item: bloc amb la casella + el text (i camps inline) que apareix en
        // marcar-la.
        var block = document.createElement("div");
        block.className = "item-block";
        block.dataset.text = (el.Short || "").toLowerCase();

        var key = itemKey(sec.Title, el.Short);
        var fila = filaCheckbox(key, el.Short, el, "item");
        block.appendChild(fila.wrap);
        block._marques = { el: el, fav: favAra, cb: fila.cb, fills: [] };

        var det = document.createElement("div");
        det.className = "detall ocult";
        renderRich(det, richTextOf(el));
        block.appendChild(det);
        var mostraDet = function () { mostrar(det, fila.cb.checked && det.childNodes.length > 0); };
        fila.cb.addEventListener("change", mostraDet);
        mostraDet();

        // fills
        asArray(el.Children).forEach(function (ch) {
          var ckey = itemKey(sec.Title, el.Short, ch.Short);
          var cf = filaCheckbox(ckey, ch.Short, ch, "fill");
          block.appendChild(cf.wrap);
          block._marques.fills.push({ el: ch, cb: cf.cb, wrap: cf.wrap });

          var cdet = document.createElement("div");
          cdet.className = "detall detall-fill ocult";
          renderRich(cdet, richTextOf(ch));
          block.appendChild(cdet);
          var mostraCdet = function () { mostrar(cdet, cf.cb.checked && cdet.childNodes.length > 0); };
          cf.cb.addEventListener("change", mostraCdet);
          mostraCdet();

          // propagació (com el TreeView del PC): marcar/desmarcar l'item
          // arrossega els fills (menys els que el filtre amaga).
          fila.cb.addEventListener("change", function () {
            if (cf.wrap.classList.contains("ocult")) return;
            cf.cb.checked = fila.cb.checked;
            if (fila.cb.checked) estat.keys.add(ckey); else estat.keys.delete(ckey);
            mostraCdet();
          });
        });

        cont.appendChild(block);
      });
    });
    $("filtre-def").value = "";
    $("filtre-def").oninput = Marques.filtrar;
    Marques.muntar();
  }

  function filaCheckbox(key, etiqueta, el, classe) {
    // La fila SENCERA és un <label> amb l'<input> a dins: així tocar qualsevol
    // punt de la fila marca/desmarca de manera fiable, sense dependre de cap
    // id/for (les claus tenen espais i símbols que feien fallar l'associació).
    var wrap = document.createElement("label");
    wrap.className = classe + classeMarca(el);
    wrap.dataset.text = (etiqueta || "").toLowerCase();
    var cb = document.createElement("input");
    cb.type = "checkbox";
    cb.dataset.key = key;
    cb.checked = estat.keys.has(key);
    cb.addEventListener("change", function () {
      if (cb.checked) estat.keys.add(key); else estat.keys.delete(key);
    });
    var txt = document.createElement("span");
    txt.className = "etq";
    txt.textContent = etiqueta;
    var prev = primeraLiniaText(el);
    if (prev) {
      var sp = document.createElement("span");
      sp.className = "preview";
      sp.textContent = prev;
      txt.appendChild(sp);
    }
    wrap.appendChild(cb);
    wrap.appendChild(txt);
    return { wrap: wrap, cb: cb };
  }

  // Reconstrueix estat.keys a partir de les caselles realment marcades al DOM.
  // És la font de veritat abans de generar camps, correu o paquet, de manera
  // que SelectedKeys, el correu i l'informe sempre coincideixen.
  function recollirKeysDelDOM() {
    var cont = $("arbre-def");
    if (!cont) return;
    var boxes = cont.querySelectorAll("input[type=checkbox]");
    if (!boxes.length) return; // l'arbre encara no s'ha construït: no toquem res
    var s = new Set();
    [].forEach.call(boxes, function (cb) {
      if (cb.checked && cb.dataset.key) s.add(cb.dataset.key);
    });
    estat.keys = s;
  }

  function recollirConclTitlesDelDOM() {
    var cont = $("llista-concl");
    if (!cont) return;
    var boxes = cont.querySelectorAll("input[type=checkbox]");
    if (!boxes.length) return;
    var s = new Set();
    [].forEach.call(boxes, function (cb) {
      if (cb.checked && cb.dataset.title) s.add(cb.dataset.title);
    });
    estat.conclTitles = s;
  }

  function primeraLiniaText(el) {
    var lines = asArray(el.BodyLines);
    for (var i = 0; i < lines.length; i++) {
      var s = splitTextAndUrls(lines[i]);
      if (s.text) { return s.text.length > 90 ? s.text.substring(0, 90) + "…" : s.text; }
    }
    return "";
  }

  // ------- Pas 4: conclusions -------------------------------------------------
  function muntarConclusions() {
    var cont = $("llista-concl");
    cont.innerHTML = "";
    var sel = asArray(conclusions.Selectable);
    if (!sel.length) { cont.innerHTML = '<p class="ajuda">No hi ha conclusions triables.</p>'; return; }
    sel.forEach(function (c) {
      // El títol (amb la casella) ha de ser clicable, però el cos NO pot ser-ho
      // (conté selects/inputs). Per això la casella i el títol van dins d'un
      // <label> i el cos va a fora.
      var wrap = document.createElement("div");
      wrap.className = "concl";

      var cap = document.createElement("label");
      cap.className = "concl-cap";
      var cb = document.createElement("input");
      cb.type = "checkbox";
      cb.dataset.title = c.Title;
      cb.checked = estat.conclTitles.has(c.Title);
      cb.addEventListener("change", function () {
        if (cb.checked) estat.conclTitles.add(c.Title); else estat.conclTitles.delete(c.Title);
      });
      var tit = document.createElement("span");
      tit.className = "etq";
      tit.textContent = c.Title;
      cap.appendChild(cb);
      cap.appendChild(tit);

      var cos = document.createElement("div");
      cos.className = "cos";
      renderRich(cos, c.Body);

      wrap.appendChild(cap);
      wrap.appendChild(cos);
      cont.appendChild(wrap);
    });

    // Frases fixes (::SEMPRE::): si tenen camps, també s'han de poder omplir.
    var always = asArray(conclusions.Always);
    var withFields = always.filter(function (a) { return /\[OPCIO:|\[CAMP:/.test(a); });
    if (withFields.length) {
      var fx = document.createElement("div");
      fx.className = "concl-fixes";
      var t = document.createElement("div");
      t.className = "ajuda";
      t.textContent = "Es posa sempre al final:";
      fx.appendChild(t);
      withFields.forEach(function (a) {
        var cos = document.createElement("div");
        cos.className = "cos";
        renderRich(cos, a);
        fx.appendChild(cos);
      });
      cont.appendChild(fx);
    }
  }

  // ------- Pas 5: final -------------------------------------------------------
  function muntarFinal() {
    return carregarCataleg().then(function (catalog) {
      recollirKeysDelDOM();
      recollirConclTitlesDelDOM();
      var selSections = reconstructSelection(catalog, estat.keys);
      // SENSE ELS TEXTOS NO S'ENVIA CAP CORREU. El paquet per al PC no els
      // necessita, aixi que la resta del pas segueix funcionant: val mes que
      // l'informe es pugui fer i el correu no, que no pas enviar al titular un
      // text de reserva que no es el publicat.
      if (!emailTextos) {
        estat.emailHTML = "";
        estat.emailText = "";
        $("prev-requeriments").innerHTML = '<span class="error">' + esc(emailTextosError) +
          " El paquet per al PC si que es pot enviar.</span>";
        $("btn-email").disabled = true;
        $("msg-email").innerHTML = '<span class="error">Enviament desactivat: ' + esc(emailTextosError) + "</span>";
        return;
      }
      $("btn-email").disabled = false;
      estat.emailHTML = buildEmailHTML(selSections, estat.fieldValues);
      estat.emailText = buildEmailBody(selSections, estat.fieldValues);
      $("prev-requeriments").innerHTML = estat.emailHTML;
      // Destinatari per defecte: el que diu 'dest' (titular i/o representant),
      // editable.
      if (!$("in-destinatari").value) {
        $("in-destinatari").value = destinatariPerDefecte() || ((window.CONFIG && CONFIG.EMAIL_DESTINATARI) || "");
      }
      muntarBcc();
    });
  }

  // Les adreces de 'dest' (titular -> EMAIL, representant -> EMAIL_REP), sense
  // repetides (sense distingir majuscules), separades per coma.
  function destinatariPerDefecte() {
    var h = estat.header || {}, vistes = {}, out = [];
    asArray(emailTextos && emailTextos.dest).forEach(function (d) {
      var a = String((d === "titular" ? h.EMAIL : d === "representant" ? h.EMAIL_REP : "") || "").trim();
      if (!a || vistes[a.toLowerCase()]) return;
      vistes[a.toLowerCase()] = true;
      out.push(a);
    });
    return out.join(", ");
  }

  // La Còpia Oculta: docs/cco.js (CCO sempre marcada, a triar desmarcada; del
  // Drive privat, mai del GitHub).
  function muntarBcc() { if (window.Cco) Cco.muntar($("bcc-opcions"), asArray(emailTextos && emailTextos.bcc)); }
  function bccSeleccionat() { return window.Cco ? Cco.seleccionat($("bcc-opcions")) : ""; }

  function assumpte() {
    return emailTextos ? fillPh(emailTextos.assumpte, estat.header || {}) : "";
  }

  function enviarEmail() {
    if (!emailTextos) {
      $("msg-email").innerHTML = '<span class="error">' + esc(emailTextosError) + "</span>";
      return;
    }
    var dest = $("in-destinatari").value.trim();
    var subj = assumpte();
    var msg = $("msg-email");
    if (!dest) { msg.innerHTML = '<span class="error">Indica un destinatari.</span>'; return; }
    if (window.Mail && Mail.configurat()) {
      // Un sol clic: el correu (HTML amb format) va a la cua del Drive i
      // l'envia el PC (docs/email.js; desembre 2026).
      var bcc = bccSeleccionat();
      msg.textContent = "Deixant el correu al Drive…";
      $("btn-email").disabled = true;
      Mail.enviar(dest, subj, estat.emailHTML || "", bcc, (estat.header || {}).ID_GIA).then(function () {
        estatDrive(true);
        msg.innerHTML = "✅ Correu a punt per a " + esc(dest) + (bcc ? " (CCO: " + esc(bcc) + ")" : "") +
          ". L'enviarà el PC en pocs minuts (si el programa és obert).";
      }).catch(function (e) {
        msg.innerHTML = '<span class="error">No s\'ha pogut enviar: ' + esc(e.message) + "</span>";
      }).then(function () { $("btn-email").disabled = false; });
    } else {
      // Sense Drive: obrim l'app de correu amb la versió en text (mailto no
      // admet HTML). Per tenir el format (subratllat/negreta) cal el Drive.
      window.location.href = "mailto:" + encodeURIComponent(dest) +
        "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(estat.emailText || "");
    }
  }

  function construirPaquet() {
    recollirKeysDelDOM();
    recollirConclTitlesDelDOM();
    var header = {};
    HEADER_KEYS.forEach(function (k) { header[k] = estat.header[k] || ""; });
    return {
      Version: 2,
      Origen: "mobil",
      Timestamp: new Date().toISOString(),
      CatalegBaseName: estat.cataleg,
      Header: header,
      SelectedKeys: Array.from(estat.keys),
      FieldValues: estat.fieldValues,
      ConclusionTexts: Array.from(estat.conclTitles),
      Email: { Destinatari: $("in-destinatari").value.trim(), Assumpte: assumpte() }
    };
  }

  function nomPaquet() {
    var gia = (estat.header.ID_GIA || "sense-gia").replace(/[^\w-]/g, "");
    var ts = new Date().toISOString().replace(/[:.]/g, "-");
    return "paquet_GIA" + gia + "_" + ts + ".json";
  }

  function enviarAlPc() {
    var msg = $("msg-final");
    if (!estat.keys.size) { msg.innerHTML = '<span class="error">No has seleccionat cap deficiència.</span>'; return; }
    var paquet = construirPaquet();
    var nom = nomPaquet();
    if (window.Drive && Drive.disponible()) {
      // Bloquejat mentre puja: dos tocs seguits feien dos informes.
      var btn = $("btn-enviar-pc");
      if (btn.disabled) return;
      btn.disabled = true;
      msg.textContent = "Connectant amb Drive…";
      var pas = Drive.connectat() ? Promise.resolve() : Drive.connectar();
      pas.then(function () { estatDrive(true); msg.textContent = "Pujant el paquet…"; return Drive.pujarPaquet(nom, paquet); })
        .then(function () { msg.innerHTML = "✅ Paquet enviat. L'informe es generarà al PC."; })
        .catch(function (e) { msg.innerHTML = '<span class="error">' + esc(e.message) + "</span>"; })
        .then(function () { btn.disabled = false; });
    } else {
      baixarPaquet(paquet, nom);
      msg.textContent = "Drive no configurat: s'ha baixat el paquet. Deixa'l a la carpeta Entrada del Drive.";
    }
  }

  function baixarPaquet(paquet, nom) {
    paquet = paquet || construirPaquet();
    nom = nom || nomPaquet();
    var blob = new Blob([JSON.stringify(paquet, null, 2)], { type: "application/json" });
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = nom;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  }

  // ------- Drive (estat visual) ----------------------------------------------
  function estatDrive(on) {
    var el = $("estat-drive");
    el.textContent = on ? "Drive: connectat" : "Drive: no connectat";
    el.classList.toggle("estat-on", on);
    el.classList.toggle("estat-off", !on);
  }
  function muntarDrive() {
    if (!window.Drive || !Drive.disponible()) {
      $("estat-drive").textContent = "Drive: no configurat";
    }
    $("btn-email").addEventListener("click", enviarEmail);
    $("btn-enviar-pc").addEventListener("click", enviarAlPc);
  }

  // Reinicia el formulari per fer un informe nou i torna a l'inici.
  function reinici() {
    estat.keys = new Set();
    estat.conclTitles = new Set();
    estat.fieldValues = {};
    estat.header = {};
    $("in-gia").value = "";
    buidarDadesCerca(true);
    $("msg-cerca").textContent = "";
    $("msg-final").textContent = "";
    $("msg-email").textContent = "";
    $("prev-requeriments").innerHTML = "";
    [].forEach.call($("camps-capcalera").querySelectorAll("input"), function (i) { i.value = ""; });
    // Torna l'origen al valor per defecte del mòbil (visita d'inspecció).
    estat.header.ORIGEN_TIPUS = "insp";
    [].forEach.call(document.getElementsByName("origen"), function (r) { r.checked = (r.value === "insp"); });
    renderCampsOrigen();
    $("arbre-def").innerHTML = "";
    $("llista-concl").innerHTML = "";
    // Al PRIMER pas que s'hi pot arribar, no a l'index 0 a cegues. Amb un sol
    // cataleg el pas 0 se salta, i anar al 0 des del pas final (passActual = 4)
    // saltava ENRERE fins a -1: una pantalla buida que deia "Pas 0 / 4".
    anarA(passosAbastables()[0]);
    window.scrollTo(0, 0);
  }

  // ------- Navegació ----------------------------------------------------------

  // Un pas es SALTA si no s'hi pot arribar. Ara mateix només passa amb el de
  // catàleg quan només n'hi ha un: no hi ha res a triar. El comptador ha de dir
  // el mateix que la navegació -si es salta un pas i el total no ho recull, la
  // pantalla diu "Pas 1 / 5" i l'usuari no arriba mai al 5-.
  function passAbastable(idx) {
    if (PASSOS[idx] === "cataleg") { return asArray(manifest.Catalegs).length > 1; }
    return true;
  }
  function passosAbastables() {
    var out = [];
    PASSOS.forEach(function (p, idx) { if (passAbastable(idx)) { out.push(idx); } });
    return out;
  }

  function anarA(i) {
    // Mai fora de la llista de passos: un index fora de rang no es cap pas.
    var abastables = passosAbastables();
    if (i < abastables[0]) i = abastables[0];
    if (i > abastables[abastables.length - 1]) i = abastables[abastables.length - 1];
    if (!passAbastable(i)) {
      return anarA(i + (i >= passActual ? 1 : -1));
    }
    passActual = i;
    avisNav("");
    PASSOS.forEach(function (p, idx) { mostrar($("pas-" + p), idx === i); });
    var abast = passosAbastables();
    var pos = abast.indexOf(i);
    $("btn-enrere").disabled = (pos <= 0);
    $("btn-seguent").textContent = (pos === abast.length - 1) ? "Fet" : "Següent";
    $("pas-indicador").textContent = "Pas " + (pos + 1) + " / " + abast.length;
  }

  function validarPas() {
    var p = PASSOS[passActual];
    if (p === "capcalera") {
      // L'avís, just a sobre del botó Següent (l'usuari: «no avança però no
      // em dona cap avís»; el de dalt, sota l'ID GIA, no es veia).
      if (!$("in-gia").value.trim()) return avisNav("Cal un ID GIA.");
      if (!$("chk-titular").checked) return avisNav("Marca «Confirmo que les dades del titular són correctes» per continuar.");
      if (estat.header.ORIGEN_TIPUS !== "doc" && !estat.header.MOTIU_VISITA) return avisNav("Marca el motiu de la visita: Queixa, Pla de verificació o totes dues.");
    }
    if (p === "deficiencies") {
      recollirKeysDelDOM();
      if (estat.keys.size === 0) return avisNav("Selecciona almenys una deficiència per continuar.");
    }
    return avisNav("") || true;
  }
  // El motiu per què no s'avança, en vermell sobre el botó Següent ('' l'esborra).
  function avisNav(t) { $("msg-nav").textContent = t || ""; return false; }

  function seguent() {
    if (!validarPas()) return;
    var seg = passActual + 1;
    if (seg >= PASSOS.length) { reinici(); return; } // "Fet": torna a l'inici
    // accions de preparació en entrar a certs passos
    var entrar = PASSOS[seg];
    var prep = Promise.resolve();
    if (entrar === "deficiencies") prep = carregarCataleg().then(muntarDeficiencies);
    else if (entrar === "conclusions") { muntarConclusions(); }
    else if (entrar === "final") prep = muntarFinal();
    prep.then(function () { anarA(seg); }).catch(function (e) {
      alert("Error: " + e.message);
    });
  }

  function enrere() {
    var ant = passActual - 1;
    if (ant < 0) return;
    var entrar = PASSOS[ant];
    var prep = Promise.resolve();
    if (entrar === "deficiencies") prep = carregarCataleg().then(muntarDeficiencies);
    else if (entrar === "conclusions") muntarConclusions();
    prep.then(function () { anarA(ant); });
  }

  // PROVA CREUADA AMB EL PC (suport/tests/proves/08-correu-format.ps1): en Node
  // no hi ha 'document', i la suite hi carrega aquest fitxer per comparar la
  // seleccio, els camps i el resultat d'omplir-los amb els del PC. Al navegador
  // 'module' no existeix i aquest bloc no fa res.
  if (typeof module !== "undefined" && module.exports) {
    module.exports = {
      itemKey: itemKey, reconstructSelection: reconstructSelection,
      segmentRichText: segmentRichText, richTextOf: richTextOf,
      applyFieldsToLines: applyFieldsToLines
    };
    return;
  }

  // ------- Arrencada ----------------------------------------------------------
  document.addEventListener("DOMContentLoaded", function () {
    $("btn-seguent").addEventListener("click", seguent);
    $("chk-titular").addEventListener("change", function () { if (this.checked) avisNav(""); });
    $("btn-enrere").addEventListener("click", enrere);
    inici();
  });
})();

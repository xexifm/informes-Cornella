// El correu del mòbil l'ENVIA EL PC (desembre 2026).
// -----------------------------------------------------------------------------
// Abans el mòbil enviava amb EmailJS des del navegador, i les claus són a
// config.js, que és públic: qualsevol podia enviar correus com l'Ajuntament.
// Ara el compte d'EmailJS demana la clau privada, que no pot anar a una web
// pública. El mòbil deixa el correu a la carpeta Entrada del Drive PRIVAT
// (correu_GIA..._data.json) i el programa del PC l'envia en pocs minuts amb la
// clau privada (suport/CorreuMobilCua.ps1). Sense Drive, qui crida fa el
// fallback a mailto.
//
// Exposa window.Mail amb: configurat(), enviar(dest, assumpte, missatgeHtml, bcc, gia).

(function () {
  function configurat() {
    return !!(window.Drive && Drive.disponible());
  }

  function nomCorreu(gia) {
    var g = String(gia || "sense-gia").replace(/[^\w-]/g, "");
    return "correu_GIA" + g + "_" + new Date().toISOString().replace(/[:.]/g, "-") + ".json";
  }

  function enviar(dest, assumpte, missatge, bcc, gia) {
    if (!configurat()) return Promise.reject(new Error("Drive no configurat."));
    var correu = {
      Tipus: "correu",
      Versio: 1,
      Timestamp: new Date().toISOString(),
      Gia: String(gia || ""),
      To: dest,
      Bcc: bcc || "",
      Assumpte: assumpte,
      Html: missatge
    };
    var pas = Drive.connectat() ? Promise.resolve() : Drive.connectar();
    return pas.then(function () { return Drive.pujarPaquet(nomCorreu(gia), correu); });
  }

  window.Mail = { configurat: configurat, enviar: enviar, nomCorreu: nomCorreu };
})();

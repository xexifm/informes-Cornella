# Les eines: informes, controls periodics, catalegs, editor, PDF
#
# Es DOT-SOURCE des de run-tests.ps1: mateix ambit, mateixes variables i el
# mateix comptador d'asserts. No s'executa sol.

Write-Host "`n--- Informes.ps1: _ParseDataInformeFromName ---"
AssertEq (_ParseDataInformeFromName '20260710_Req4_KRICHI.docx') '2026-07-10' 'data AAAAMMDD sense separador'
AssertEq (_ParseDataInformeFromName '2026-07-10_Req.docx')       '2026-07-10' 'data AAAA-MM-DD'
AssertEq (_ParseDataInformeFromName '20250114_Req_X.docx')       '2025-01-14' 'data AAAAMMDD (gener)'
AssertEq (_ParseDataInformeFromName '2026.05.21 informe.docx')   '2026-05-21' 'data AAAA.MM.DD'
AssertEq (_ParseDataInformeFromName '26-07-10 antic.docx')       '2026-07-10' 'data AA-MM-DD (any 2 xifres)'
AssertEq (_ParseDataInformeFromName '20261332_x.docx')          ''           'data invalida (mes/dia) -> buit'
AssertEq (_ParseDataInformeFromName 'Informe final.docx')       ''           'sense data al principi -> buit'
AssertEq (_ParseDataInformeFromName '')                         ''           'nom buit -> buit'

Write-Host "`n--- Informes.ps1: _ExtractIdGia / _ExtractExpedient ---"
$linesA = @('Deficiencies', 'ID GIA:361', 'Exp. Num: 2025/1/2563', 'Sol licitat: KRICHI')
AssertEq (_ExtractIdGia $linesA)      '361'         '_ExtractIdGia enganxat "ID GIA:361"'
AssertEq (_ExtractIdGia @('ID GIA: 1379')) '1379'   '_ExtractIdGia amb espai'
AssertEq (_ExtractIdGia @('Sol licitat: X')) ''      '_ExtractIdGia sense GIA -> buit'
AssertEq (_ExtractExpedient $linesA)  '2025/1/2563' '_ExtractExpedient de "Exp. Num:"'
AssertEq (_ExtractExpedient @('res')) ''            '_ExtractExpedient sense exp -> buit'

Write-Host "`n--- Informes.ps1: _ExtractIdGia (placeholders 'encara sense GIA') ---"
AssertEq (_ExtractIdGia @("ID GIA:`t-"))   '' '_ExtractIdGia "-" -> placeholder, tractat com a buit'
AssertEq (_ExtractIdGia @('ID GIA: XXX'))  '' '_ExtractIdGia "XXX" -> placeholder, tractat com a buit'
AssertEq (_ExtractIdGia @('ID GIA: N/A'))  '' '_ExtractIdGia "N/A" -> placeholder, tractat com a buit'
AssertEq (_ExtractIdGia @('ID GIA: --'))   '' '_ExtractIdGia "--" -> placeholder, tractat com a buit'

Write-Host "`n--- Informes.ps1: _ExtractConclusio (apostrof tipografic) ---"
$ap = [char]0x2019   # apostrof tipografic (com als informes reals)
$linesC = @(
    "INFORME:",
    "Gas. L${ap}activitat...",
    "Vist l${ap}anterior s${ap}informa que NO es pot donar per finalitzat el procediment d${ap}esmena.",
    "Ho poso al seu coneixement als efectes oportuns,",
    "Cornella de Llobregat,"
)
$cC = _ExtractConclusio $linesC
AssertEq $cC.Text "Vist l${ap}anterior s${ap}informa que NO es pot donar per finalitzat el procediment d${ap}esmena." '_ExtractConclusio captura la frase "Vist l''anterior"'
AssertEq $cC.Font 'vist_anterior' '_ExtractConclusio "Vist l''anterior" -> Font vist_anterior (fiable)'
Assert ($cC.Text -notmatch 'Ho poso') '_ExtractConclusio exclou "Ho poso al seu coneixement"'
$cNone = _ExtractConclusio @('res', 'de res')
AssertEq $cNone.Text '' '_ExtractConclusio sense cap frase coneguda -> Text buit'
AssertEq $cNone.Font '' '_ExtractConclusio sense cap frase coneguda -> Font buit'

Write-Host "`n--- Informes.ps1: _ExtractConclusio (variants reals: risc, MNS, acte extraordinari) ---"
$linesRisc = @(
    'INFORME:',
    "Tenint en consideració el risc greu o imminent de seguretat, és pertinent precintar l${ap}activitat.",
    'Ho poso al seu coneixement als efectes oportuns,',
    'Cornella de Llobregat,'
)
$cRisc = _ExtractConclusio $linesRisc
AssertEq $cRisc.Font 'risc' '_ExtractConclusio "Tenint en consideració el risc" -> Font risc (fiable)'
Assert ($cRisc.Text -match 'precintar') '_ExtractConclusio "risc" captura el text de la decisio'

$linesMns = @(
    'INFORME:',
    "S${ap}informa FAVORABLEMENT de la Modificació NO substancial presentada.",
    'Ho poso al seu coneixement als efectes oportuns,',
    'Cornella de Llobregat,'
)
$cMns = _ExtractConclusio $linesMns
AssertEq $cMns.Font 'mns' '_ExtractConclusio "S''informa FAVORABLEMENT" -> Font mns (insensible a majuscules)'

$linesAct = @(
    'INFORME:',
    "El titular és responsable d${ap}executar i mantenir les mesures de seguretat.",
    'Ho poso al seu coneixement als efectes oportuns,',
    'Cornella de Llobregat,'
)
$cAct = _ExtractConclusio $linesAct
AssertEq $cAct.Font 'act_extr' '_ExtractConclusio "El titular és responsable d''executar" -> Font act_extr'

Write-Host "`n--- Informes.ps1: _ExtractConclusio (variants de tancament) ---"
$linesDoc = @(
    'INFORME:',
    "Vist l${ap}anterior, s${ap}informa favorablement.",
    "S${ap}informa als efectes oportuns,",
    'Cornella de Llobregat,'
)
$cDoc = _ExtractConclusio $linesDoc
AssertEq $cDoc.Text "Vist l${ap}anterior, s${ap}informa favorablement." '_ExtractConclusio tanca tambe amb "S''informa als efectes oportuns,"'

$linesSign = @(
    'INFORME:',
    "Vist l${ap}anterior, s${ap}informa favorablement.",
    "A Cornella de Llobregat, en la data i amb les signatures electròniques que figuren en aquest document."
)
$cSign = _ExtractConclusio $linesSign
AssertEq $cSign.Text "Vist l${ap}anterior, s${ap}informa favorablement." '_ExtractConclusio tanca tambe amb "A Cornella de Llobregat, en la data..." (signatura electronica)'

Write-Host "`n--- Informes.ps1: _ConclusioBreu (classificacio de la conclusio en categories curtes) ---"
AssertEq (_ConclusioBreu '')     'Revisar' '_ConclusioBreu buit -> Revisar'
AssertEq (_ConclusioBreu $null)  'Revisar' '_ConclusioBreu null -> Revisar'
AssertEq (_ConclusioBreu "No s${ap}han esmenat les deficiencies indicades al requeriment anterior.") 'Requeriment' '_ConclusioBreu no esmenat -> Requeriment (pendent)'
AssertEq (_ConclusioBreu 'Per tot lo anterior, no es pot donar per finalitzat el present expedient.') 'Requeriment' '_ConclusioBreu "no es pot donar...finalitzat" -> Requeriment'
AssertEq (_ConclusioBreu 'Per tot lo anterior, es pot donar per finalitzat el present tramit.') 'FI Requeriment' '_ConclusioBreu "es pot donar...finalitzat" -> FI Requeriment'
AssertEq (_ConclusioBreu 'Es pot donar per tancada la denuncia.') 'FI Requeriment' '_ConclusioBreu denuncia tancada -> FI Requeriment (fusionat)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, no es pot donar per tancat l${ap}expedient sancionador.") 'Requeriment' '_ConclusioBreu "no es pot donar per tancat" -> Requeriment (pendent)'
AssertEq (_ConclusioBreu 'Per tot lo exposat, no es pot donar per tancada la denuncia presentada.') 'Requeriment' '_ConclusioBreu "no es pot donar per tancada la denuncia" -> Requeriment (no FI)'
AssertEq (_ConclusioBreu "Es valora aixecar el precinte de l${ap}activitat.") 'FI Precinte / Cessament' '_ConclusioBreu aixecar precinte -> FI Precinte / Cessament'
AssertEq (_ConclusioBreu "Es considera pertinent desprecintar l${ap}establiment.") 'FI Precinte / Cessament' '_ConclusioBreu pertinent desprecintar -> FI Precinte / Cessament'
AssertEq (_ConclusioBreu 'Es deixa sense efecte la comunicacio previa presentada.') 'Sense efecte' '_ConclusioBreu deixa sense efecte -> Sense efecte'
AssertEq (_ConclusioBreu "Es considera pertinent precintar l${ap}activitat.") 'Precinte / Cessament' '_ConclusioBreu pertinent precintar -> Precinte / Cessament'
AssertEq (_ConclusioBreu 'Tenint en consideracio el risc greu i imminent per a les persones.') 'Precinte / Cessament' '_ConclusioBreu risc greu -> Precinte / Cessament'
AssertEq (_ConclusioBreu "S${ap}ordeni el cessament de l${ap}activitat de manera immediata.") 'Precinte / Cessament' '_ConclusioBreu ordeni el cessament -> Precinte / Cessament'
AssertEq (_ConclusioBreu "S${ap}informa desfavorablement la sol.licitud presentada.") 'Revisar' '_ConclusioBreu desfavorable -> Revisar (mai Favorable)'
AssertEq (_ConclusioBreu "S${ap}informa favorablement la sol.licitud presentada.") 'Favorable' '_ConclusioBreu favorable -> Favorable'
AssertEq (_ConclusioBreu "Es proposa ampliar el termini per a l${ap}esmena de les deficiencies.") 'Ampliació termini' '_ConclusioBreu ampliar el termini -> Ampliacio termini'
AssertEq (_ConclusioBreu "Un cop feta la recepcio del requeriment, caldra esmenar les deficiencies indicades.") 'Requeriment' '_ConclusioBreu recepcio del requeriment -> Requeriment (nou)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, s${ap}inicia d${ap}ofici el procediment d${ap}esmena, disposant d${ap}un termini d${ap}un mes per a esmenar els defectes constatats.") 'Requeriment' '_ConclusioBreu procediment d''esmena -> Requeriment (nou)'
AssertEq (_ConclusioBreu 'Aquest text no conte cap de les formules reconegudes.') 'Revisar' '_ConclusioBreu text no reconegut -> Revisar'

Write-Host "`n--- InformesClassificacio.ps1: _ConclusioBreu (els casos reals que fallaven, octubre 2026) ---"
# Textos INVENTATS amb la forma dels reals: la classificacio de la carpeta real
# porta dades personals i el repositori es public (es valida en local amb
# ValidarClassificacio.ps1).
$amp = 'Ampliaci' + [char]0x00F3 + ' termini'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades aportant la documentació corresponent.") 'Requeriment' 'conclusio de requeriment del cataleg d''avui (sense termini) -> Requeriment (abans Revisar)'
AssertEq (_ConclusioBreu "Cal requerir l${ap}esmena de les deficiències indicades, aportant la documentació corresponent.") 'Requeriment' '"cal requerir l''esmena" sense "Vist l''anterior" (llicencia) -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades en el termini d${ap}un mes.") 'Requeriment' '"cal requerir l''esmena" amb termini -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior s${ap}informa que es pot donar per tancada la denúncia però NO donar per finalitzat el procediment d${ap}esmena.") 'Requeriment' 'denuncia tancada PERO NO finalitzat -> Requeriment (abans FI)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior s${ap}informa que es pot donar per tancada la denúncia ni donar per finalitzat el procediment d${ap}esmena.") 'Requeriment' 'denuncia tancada "ni donar per finalitzat" (el NO oblidat) -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, s${ap}inicia d${ap}ofici el procediment d${ap}esmena, disposant d${ap}un termini d${ap}un mes. En cas contrari és pertinent precintar l${ap}activitat.") 'Requeriment' 'procediment d''esmena + "en cas contrari es pertinent precintar" (advertiment) -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, s${ap}inicia d${ap}ofici el procediment d${ap}esmena, disposant d${ap}un termini d${ap}un mes. Tenint en consideració el risc per a les persones és pertinent que es retiri l${ap}element.") 'Requeriment' 'procediment d''esmena + "risc... es pertinent que es retiri" -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, s${ap}inicia d${ap}ofici el procediment d${ap}esmena. Tenint en consideració el risc greu o imminent és pertinent precintar la cuina fins a esmenar les deficiències.") 'Precinte / Cessament' 'procediment d''esmena + precinte EFECTIU -> Precinte / Cessament (com abans)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es pot desprecintar l${ap}activitat. D${ap}altra banda, es requereix l${ap}aportació de la documentació tècnica pendent.") 'Requeriment' 'desprecintar + "D''altra banda, es requereix" -> Requeriment (abans FI Precinte)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es pot aixecar el cessament. D${ap}altra banda, es requereix l${ap}aportació de la documentació pendent.") 'Requeriment' 'aixecar el cessament + "D''altra banda, es requereix" -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es valora favorablement la solució presentada tenint en consideració que s${ap}hauran de substituir les portes.") 'Requeriment' 'es valora favorablement la solucio... s''hauran de -> Requeriment (abans Favorable)'
AssertEq (_ConclusioBreu "D${ap}acord amb la documentació presentada el Control Periòdic és FAVORABLE.") 'Favorable' 'el Control Periodic es FAVORABLE -> Favorable'
AssertEq (_ConclusioBreu "D${ap}acord amb la documentació presentada el Control Periòdic és FAVORABLE. Es considera el resultat favorable incorrecte havent de ser aquest DESFAVORABLE.") 'Requeriment' 'control periodic FAVORABLE "incorrecte... DESFAVORABLE" -> Requeriment'
AssertEq (_ConclusioBreu 'Per tot lo exposat, informo favorablement.') 'Favorable' '"informo favorablement" -> Favorable'
AssertEq (_ConclusioBreu "S${ap}informa amb caràcter favorable.") 'Favorable' '"s''informa amb caracter favorable" -> Favorable'
AssertEq (_ConclusioBreu "Tenint en consideració l${ap}incompliment greu de les condicions sanitàries, sumat al risc existent, és pertinent suspendre l${ap}activitat.") 'Precinte / Cessament' '"incompliment greu... es pertinent suspendre" -> Precinte / Cessament (abans Revisar)'
AssertEq (_ConclusioBreu "Tenint en consideració que s${ap}incompleixen greument les condicions, és pertinent suspendre l${ap}activitat.") 'Precinte / Cessament' '"s''incompleixen greument... suspendre" -> Precinte / Cessament'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es ratifica que és pertinent suspendre l${ap}activitat.") 'Precinte / Cessament' '"es ratifica que es pertinent suspendre" -> Precinte / Cessament'
AssertEq (_ConclusioBreu "A l${ap}haver-se exhaurit el termini sense aportar la documentació, és pertinent suspendre l${ap}activitat.") 'Precinte / Cessament' '"exhaurit el termini... es pertinent suspendre" -> Precinte / Cessament'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es considera procedent estimar la sol·licitud d${ap}ampliació del termini.") $amp 'estimar la sol.licitud d''ampliacio del termini -> Ampliacio termini (abans Revisar)'
Assert ((_ConclusioBreu "Vist l${ap}anterior, es considera procedent desestimar la sol·licitud d${ap}ampliació del termini.") -ne $amp) '"desestimar" la sol.licitud no es una ampliacio'
# Els que ja anaven i NO s'han de moure.
AssertEq (_ConclusioBreu "Vist l${ap}anterior s${ap}informa que es pot donar per finalitzat el procediment d${ap}esmena.") 'FI Requeriment' 'finalitzat el procediment d''esmena -> FI Requeriment (el "procediment d''esmena" no el fa requeriment)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior s${ap}informa que NO es pot donar per finalitzat el procediment d${ap}esmena però es valora ampliar el termini un mes i aixecar el cessament de l${ap}activitat.") 'Requeriment' 'NO finalitzat pero aixecar cessament -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es s${ap}informa que es pot donar per tancada la denúncia. Vist l${ap}anterior, s${ap}inicia d${ap}ofici el procediment d${ap}esmena, disposant d${ap}un termini d${ap}un mes.") 'Requeriment' 'tanca la denuncia I inicia el procediment d''esmena -> Requeriment'

Write-Host "`n--- InformesClassificacio.ps1: _ExtractConclusio (frases noves i de segona) ---"
$cLlic = _ExtractConclusio @('INFORME:', "Cal requerir l${ap}esmena de les deficiències indicades, aportant la documentació corresponent.", 'Ho poso al seu coneixement als efectes oportuns,')
AssertEq "$($cLlic.Font)|$(_ConclusioBreu $cLlic.Text)" 'requeriment|Requeriment' 'requeriment de llicencia: "Cal requerir..." ja es frase d''inici'
$cCp = _ExtractConclusio @('INFORME:', "D${ap}acord amb la documentació presentada el Control Periòdic és FAVORABLE amb les dades indicades.", 'Ho poso al seu coneixement als efectes oportuns,')
AssertEq "$($cCp.Font)|$(_ConclusioBreu $cCp.Text)" 'favorable|Favorable' 'control periodic conforme: frase de segona'
# Una frase de SEGONA al cos no pot passar davant de la conclusio de debo.
$cSeg = _ExtractConclusio @("Al requeriment anterior es deia que és pertinent precintar l${ap}activitat.", 'Antecedents', "Vist l${ap}anterior s${ap}informa que es pot donar per finalitzat el procediment d${ap}esmena.", 'Ho poso al seu coneixement als efectes oportuns,')
AssertEq "$($cSeg.Font)|$(_ConclusioBreu $cSeg.Text)" 'vist_anterior|FI Requeriment' 'una frase de segona al cos no passa davant de "Vist l''anterior"'
$cSusp = _ExtractConclusio @('INFORME:', "A l${ap}haver-se exhaurit el termini, és pertinent suspendre l${ap}activitat.", 'Ho poso al seu coneixement als efectes oportuns,')
AssertEq "$($cSusp.Font)|$(_ConclusioBreu $cSusp.Text)" 'risc|Precinte / Cessament' 'suspensio sense "Tenint en consideracio el risc": es troba (segona)'

# La transmissio porta "Cornella de Llobregat," A LA MATEIXA LINIA que la frase
# d'inici: abans la tallava abans de comencar i sortia "sense conclusio".
$cTrans = _ExtractConclusio @("En relació a la sol·licitud de transmissió de la titularitat presentada a l${ap}Ajuntament de Cornellà de Llobregat, s${ap}informa FAVORABLEMENT de la transmissió de la titularitat presentada sense més observacions.", 'Ho poso al seu coneixement als efectes oportuns,', 'Cornellà de Llobregat,')
AssertEq "$(_ConclusioBreu $cTrans.Text)|$(_TipusInforme $cTrans.Text 'x.docx' '')" 'Favorable|mns' 'transmissio: "Cornella de Llobregat," a la linia d''inici no la talla'
Assert (-not $cTrans.Text.Contains('Ho poso')) '...i s''acaba on toca'

Write-Host "`n--- InformesClassificacio.ps1: _ClassificaInforme (informes SENSE frase de conclusio) ---"
$tail = @('Ho poso al seu coneixement als efectes oportuns,', 'Cornella de Llobregat,')
$k = _ClassificaInforme (@('ID GIA: 9001', "S${ap}han observat les següents deficiències que cal esmenar per poder seguir exercint l${ap}activitat:", '1. Extintors. Cal revisar-los.') + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'Requeriment|' 'requeriment antic (sense conclusio) -> Requeriment, sense motiu'
$k = _ClassificaInforme (@("S${ap}han observat les següents deficiències que cal esmenar per poder exercir l${ap}activitat:", '1. Extintors.', "07/10/2026: S${ap}aporta el certificat.", '2. Rètols.', "07/10/2026: No s${ap}aporta la documentació.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'Requeriment|' 'seguiment punt per punt amb una resposta negativa -> Requeriment'
$k = _ClassificaInforme (@('1. Extintors.', "S${ap}aporta el certificat.", '2. Rètols.', 'Es justifica.', '3. Ventilació.', "S${ap}ha portat a terme amb resultat favorable.", '4. Llums.', 'OK') + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'FI Requeriment|estat deduit, sense conclusio' 'seguiment punt per punt amb TOTES positives -> FI Requeriment, amb motiu'
foreach ($negTxt in @('No es presenta.', 'Manca aportar la documentació.', 'No es justifica.', "No s${ap}han retirat.", 'No estan esmenades.', 'No es disposa del document.')) {
    $k = _ClassificaInforme (@('1. Punt.', "S${ap}aporta.", '2. Punt.', $negTxt) + $tail) 'x.docx' ''
    AssertEq $k.Breu 'Requeriment' ("seguiment: '" + $negTxt + "' es negativa -> Requeriment")
}
foreach ($posTxt in @("S${ap}entrega.", "S${ap}aclareix.")) {
    $k = _ClassificaInforme (@('1. Punt.', $posTxt) + $tail) 'x.docx' ''
    AssertEq $k.Breu 'FI Requeriment' ("seguiment: '" + $posTxt + "' es positiva")
}
$k = _ClassificaInforme (@('Accessibilitat. Rampa d''accés.', 'Sense requeriments específics.', 'Actuació: Cap. L''establiment compleix amb el requeriment.') + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'FI Requeriment|' 'denuncia d''accessibilitat sense res a requerir -> FI Requeriment'
$k = _ClassificaInforme (@('Nota informativa sobre el tràmit.', 'Res a dir.') + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'Revisar|sense conclusio' 'sense conclusio i sense cap format conegut -> Revisar, "sense conclusio"'
$k = _ClassificaInforme (@("Vist l${ap}anterior s${ap}informa que es pot donar per tancada la denúncia.", "Vist l${ap}anterior s${ap}informa que NO es pot donar per tancada la denúncia.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'Revisar|plantilla sense omplir' 'conclusio amb el SI i el NO alhora -> Revisar, "plantilla sense omplir" (abans Requeriment)'
$k = _ClassificaInforme (@('Requeriment anterior', 'Copiar requeriment.', "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'Revisar|plantilla sense omplir' 'el cos encara diu "Copiar requeriment." -> plantilla sense omplir'
$k = _ClassificaInforme (@("Vist l${ap}anterior s${ap}informa que NO es pot donar per tancada la denúncia.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'Requeriment' 'nomes el NO (triat) -> Requeriment, no plantilla'

Write-Host "`n--- InformesClassificacio.ps1: _TipusInforme ---"
AssertEq (_TipusInforme "S${ap}informa favorablement a l${ap}espera de rebre la citada documentació en els terminis de temps especificats." 'x.docx' '') 'llicfav' 'favorable-pre de llicencia -> llicfav'
AssertEq (_TipusInforme "S${ap}informa favorablement l${ap}activitat i es dóna per tancat l${ap}expedient." 'x.docx' '') 'llicfav' 'favorable-post de llicencia -> llicfav'
# La Modificacio Substancial de la Llei 20/2009 es una llicencia (desembre 2026).
AssertEq (_TipusInforme "S${ap}informa favorablement la modificació substancial de l${ap}activitat i es dóna per tancat l${ap}expedient." 'x.docx' '') 'llicfav' 'favorable-post de modificacio substancial L20/2009 -> llicfav'
AssertEq (_TipusInforme "S${ap}informa favorablement la modificació substancial de l${ap}activitat a l${ap}espera de rebre la citada documentació." 'x.docx' '') 'llicfav' 'favorable-pre de modificacio substancial L20/2009 -> llicfav'
AssertEq (_TipusInforme "Vist l${ap}anterior i d${ap}haver realitzat la posterior visita d${ap}inspecció a l${ap}activitat s${ap}informa favorablement." 'x.docx' '') 'llicfav' 'favorable de llicencia antic (posterior visita d''inspeccio) -> llicfav'
AssertEq (_TipusInforme "S${ap}informa FAVORABLEMENT de la Modificació NO substancial presentada sense més observacions." 'x.docx' '') 'mns' 'MNS favorable -> mns'
AssertEq (_TipusInforme "S${ap}informa FAVORABLEMENT de la Modificació substancial presentada." 'x.docx' '') 'mns' 'modificacio substancial favorable -> mns'
AssertEq (_TipusInforme "S${ap}informa favorablement del canvi de nom de l${ap}activitat." 'x.docx' '') 'mns' 'canvi de nom -> mns'
AssertEq (_TipusInforme "S${ap}informa favorablement al canvi de titularitat." 'x.docx' '') 'mns' 'canvi de titularitat -> mns'
AssertEq (_TipusInforme "s${ap}informa FAVORABLEMENT de la transmissió de la titularitat presentada." 'x.docx' '') 'mns' 'transmissio de la titularitat -> mns'
AssertEq (_TipusInforme "El titular és responsable d${ap}executar i mantenir les mesures de seguretat." 'x.docx' '') 'actextr' 'activitat extraordinaria favorable -> actextr'
AssertEq (_TipusInforme "Vist l${ap}anterior, cal requerir l${ap}esmena." '2026-05-01_ActExtr-REQ_GIA 9001_Concert.docx' '') 'actextr' 'el nom del fitxer de l''ActExtr d''ara -> actextr'
AssertEq (_TipusInforme '' '2019-05-01 Req Act Extr festa.doc' '') 'actextr' 'nom antic "Act Extr" -> actextr'
AssertEq (_TipusInforme '' 'x.docx' '2019/1/2569') 'actextr' 'expedient de la serie 2569 -> actextr'
AssertEq (_TipusInforme '' 'x.docx' '2019/01/2565') 'actextr' 'expedient de la serie 2565 -> actextr'
AssertEq (_TipusInforme '' 'x.docx' '2025/1/2563') '' 'un expedient d''una altra serie -> res'
AssertEq (_TipusInforme '' 'Contracte extra.docx' '') '' '"contracte extra" no es "Act Extr"'
AssertEq (_TipusInforme "Vist l${ap}anterior, es pot donar per finalitzat el procediment d${ap}esmena." 'x.docx' '') '' 'un seguiment normal -> cap tipus'

Write-Host "`n--- InformesClassificacio.ps1: precinte DE DEBO o nomes l'advertiment, i 'es deixa sense efecte' (octubre 2026) ---"
# Textos inventats amb la forma dels casos reals que fallaven (la classificacio
# real porta dades personals).
$prec = 'Precinte / Cessament'
AssertEq (_ConclusioBreu "Tenint en consideració l${ap}incompliment greu de les condicions, és pertinent suspendre l${ap}activitat fins a esmenar les deficiències. Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades aportant la documentació corresponent.") $prec 'suspendre "fins a esmenar les deficiencies" + "cal requerir" despres -> Precinte (abans Requeriment)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, és pertinent suspendre l${ap}activitat fins que hagi obtingut la llicència. Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades.") $prec 'suspendre "fins que hagi obtingut la llicencia" + "cal requerir" -> Precinte'
AssertEq (_ConclusioBreu "És pertinent suspendre l${ap}activitat fins a aportar la documentació. Vist l${ap}anterior, s${ap}inicia d${ap}ofici el procediment d${ap}esmena, disposant d${ap}un termini d${ap}un mes.") $prec 'suspendre "fins a aportar la documentacio" + procediment d''esmena -> Precinte'
AssertEq (_ConclusioBreu "Tenint en consideració el risc per a les persones és pertinent precintar la cuina fins a disposar de la ventilació. Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades.") $prec '"es pertinent precintar la cuina fins a..." + "cal requerir" -> Precinte'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, NO es pot donar per finalitzat el procediment d${ap}esmena i és pertinent suspendre l${ap}activitat fins a esmenar les deficiències.") $prec 'NO finalitzat + suspensio directa -> Precinte (la suspensio pesa mes)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades. En cas contrari, és pertinent suspendre l${ap}activitat.") 'Requeriment' '"En cas contrari, es pertinent suspendre" (mateixa frase) -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades. Si es disposen de més elements que acreditin el risc, és pertinent precintar l${ap}activitat.") 'Requeriment' '"Si es disposen de mes elements..., es pertinent precintar" -> Requeriment'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades. Si es detecta que l${ap}activitat funciona fora d${ap}horari, és pertinent suspendre-la.") 'Requeriment' '"Si es detecta..., es pertinent suspendre" -> Requeriment'
AssertEq (_ConclusioBreu "Tenint en consideració el risc greu o imminent de seguretat sobre les persones és pertinent precintar la cuina fins a esmenar les deficiències en el cas de no presentar la documentació requerida en el termini d${ap}un mes.") 'Requeriment' '"...es pertinent precintar ... en el cas de no presentar la documentacio" -> Requeriment (nomes l''advertiment)'
AssertEq (_ConclusioBreu "Si es detecta que no s${ap}aporta, és pertinent precintar l${ap}activitat. Tenint en consideració el risc greu, és pertinent suspendre l${ap}activitat fins a esmenar les deficiències.") $prec 'una frase condicional i una altra directa -> Precinte (es mira frase a frase)'
Assert ((_ConclusioBreu "Vist l${ap}anterior, no és pertinent suspendre l${ap}activitat. Cal requerir l${ap}esmena de les deficiències indicades.") -ne $prec) '"no es pertinent suspendre" no es un precinte'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es pot aixecar el precinte. Si es detecta que torna a funcionar sense la ventilació, és pertinent precintar-la de nou.") 'FI Precinte / Cessament' 'aixecar el precinte + "Si es detecta..., es pertinent precintar" -> FI Precinte (l''advertiment no el torna a precintar)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, es deixa sense efecte la comunicació presentada. A més, s${ap}han observat les següents deficiències que cal esmenar: 1. Extintors. Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades.") 'Sense efecte' '"es deixa sense efecte la comunicacio" seguit de deficiencies i "cal requerir" -> Sense efecte (abans Requeriment)'
AssertEq (_ConclusioBreu "Es deixa sense efecte la comunicació i s${ap}inicia d${ap}ofici el procediment d${ap}esmena.") 'Sense efecte' '"es deixa sense efecte" + procediment d''esmena -> Sense efecte'
Assert ((_ConclusioBreu "Vist l${ap}anterior, no es deixa sense efecte la comunicació, però cal requerir l${ap}esmena de les deficiències indicades.") -ne 'Sense efecte') '"no es deixa sense efecte" no es Sense efecte'
# L'expedient: any/numero/SERIE. Nomes la serie diu si es activitat extraordinaria.
AssertEq (_EsExpedientActExtr '2024/2565/2562') $false 'expedient de la serie 2562 amb el NUMERO 2565 -> no es activitat extraordinaria (abans si)'
AssertEq (_EsExpedientActExtr '2024/2569/2562') $false 'expedient de la serie 2562 amb el numero 2569 -> tampoc'
AssertEq (_EsExpedientActExtr '2024/37/2569') $true 'serie 2569 -> activitat extraordinaria'
AssertEq (_EsExpedientActExtr '2024-37-2565') $true 'serie 2565 escrita amb guions -> activitat extraordinaria'
AssertEq (_EsExpedientActExtr '') $false 'sense expedient -> no'
AssertEq (_TipusInforme "S${ap}informa FAVORABLEMENT de la Modificació NO substancial presentada sense més observacions." 'x.docx' '2024/2565/2562') 'mns' 'una MNS de la serie 2562 (numero 2565) es mns, no actextr'

Write-Host "`n--- InformesClassificacio.ps1: la validacio del 8/10/2026 (textos inventats amb la forma dels casos reals) ---"
$tail = @('Ho poso al seu coneixement als efectes oportuns,', 'Cornella de Llobregat,')
# 1. Requeriments SENSE frase de conclusio: el cos llista obligacions.
$k = _ClassificaInforme (@('ID GIA: 9001', 'Llicència', "1. Projecte. S${ap}ha de presentar el projecte signat per un tècnic competent.", "2. Certificat. S${ap}haurà d${ap}entregar el certificat final.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'Requeriment|' 'sense conclusio, el cos llista "S''ha de presentar / S''haura d''entregar" -> Requeriment (abans Revisar)'
$k = _ClassificaInforme (@('ID GIA: 9002', 'Aparcament', "Cal justificar la previsió d${ap}aparcament de l${ap}activitat.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'Requeriment' '"Cal justificar la previsio d''aparcament" sense conclusio -> Requeriment'
foreach ($ob in @("S${ap}ha de justificar l${ap}aforament.", "S${ap}ha de realitzar la sonometria.", "S${ap}ha d${ap}aportar el contracte.", "S${ap}haurà de presentar el certificat.", "S${ap}haurà de realitzar la revisió.", 'Cal presentar el pla.')) {
    $k = _ClassificaInforme (@('Annex I', $ob) + $tail) 'x.docx' ''
    AssertEq $k.Breu 'Requeriment' ("sense conclusio: '" + $ob + "' -> Requeriment")
}
$k = _ClassificaInforme (@('Annex I', "El document aportat no és l${ap}estudi acústic demanat, per tant no es pot informar.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'Requeriment' '"no es l''estudi... demanat, per tant no es pot informar" -> Requeriment'
$k = _ClassificaInforme (@('Nota informativa sobre el tràmit.', "L${ap}activitat haurà de tenir en compte la normativa.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'Revisar' 'un "haura de tenir en compte" orientatiu no es cap obligacio de la llista -> Revisar'
# 2. "Vist l'anterior, s'ha de retirar / presentar..."
AssertEq (_ConclusioBreu "Vist l${ap}anterior, s${ap}ha de retirar l${ap}element i s${ap}ha de presentar el certificat.") 'Requeriment' '"Vist l''anterior, s''ha de retirar/presentar" -> Requeriment (abans Revisar)'
# 3. Control periodic FAVORABLE "De totes maneres... s'ha de presentar".
AssertEq (_ConclusioBreu "D${ap}acord amb la documentació presentada el Control Periòdic és FAVORABLE. De totes maneres, per tal de completar l${ap}expedient s${ap}ha de presentar la següent documentació: el certificat.") 'Requeriment' 'control periodic FAVORABLE + "De totes maneres... s''ha de presentar" -> Requeriment (abans Favorable)'
# ...i el favorable d'una activitat extraordinaria, que llista "S'haura de presentar", segueix Favorable.
AssertEq (_ConclusioBreu "S${ap}informa favorablement tenint en compte les següents consideracions: S${ap}haurà de presentar el certificat d${ap}instal·lació elèctrica.") 'Favorable' 'favorable d''activitat extraordinaria amb "S''haura de presentar" -> Favorable (l''obligacio no hi passa davant)'
# 4. Favorables i FI sense la frase habitual.
$k = _ClassificaInforme (@('Denúncia', 'Sonometria.', "El resultat s${ap}equipara a resultat favorable.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'Favorable' '"s''equipara a resultat favorable" -> Favorable'
$k = _ClassificaInforme (@('Denúncia', "L${ap}activitat COMPLEIX el que estableix el Decret 112/2010 amb resultat favorable.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'Favorable' '"COMPLEIX el que estableix el Decret 112/2010" + "resultat favorable" -> Favorable'
AssertEq (_ConclusioBreu "L${ap}activitat COMPLEIX el que estableix el Decret 112/2010.") 'Favorable' '"COMPLEIX el que estableix el Decret" sol -> Favorable'
AssertEq (_ConclusioBreu "L${ap}activitat NO compleix el que estableix el Decret 112/2010.") 'Revisar' '"NO compleix el que estableix" no es favorable'
$k = _ClassificaInforme (@('Requeriment', "Realitzada la visita no s${ap}aprecia cap irregularitat a l${ap}activitat.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'FI Requeriment' '"no s''aprecia cap irregularitat" -> FI Requeriment'
$k = _ClassificaInforme (@('Antecedents', "Vist l${ap}anterior, no se li poden requerir més mesures a l${ap}activitat.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'FI Requeriment' '"Vist l''anterior, no se li poden requerir mes mesures" -> FI Requeriment'
$k = _ClassificaInforme (@('Requeriment', "Es constata que les molèsties d${ap}olors no provenen de l${ap}empresa.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'FI Requeriment' '"les molesties d''olors no provenen de l''empresa" -> FI Requeriment'
# 5. "S'informa amb caracter favorable" ABANS de "El titular es responsable d'executar": mana la primera.
$k = _ClassificaInforme (@('Concert', "S${ap}informa amb caràcter favorable l${ap}activitat extraordinària.", "El titular és responsable d${ap}executar i mantenir les mesures de seguretat.") + $tail) 'x.docx' ''
AssertEq "$($k.Font)|$($k.Breu)|$($k.Tipus)" 'favorable|Favorable|actextr' '"s''informa amb caracter favorable" abans de "responsable d''executar" -> comenca a la primera, Favorable (abans Revisar)'
$k = _ClassificaInforme (@('Concert', "El titular és responsable d${ap}executar i mantenir les mesures de seguretat.", 'Per tot lo exposat, informo favorablement.') + $tail) 'x.docx' ''
AssertEq $k.Font 'act_extr' '...i a l''inreves, mana "responsable d''executar", que surt primer'
# 6. El TEXT d'una MNS mana sobre la serie de l'expedient.
AssertEq (_TipusInforme "S${ap}informa FAVORABLEMENT de la Modificació NO substancial presentada." '2026-02-11_D112_MNS_OK_X.docx' '2026/1/2565') 'mns' 'MNS amb l''expedient mal escrit (serie 2565) -> mns (abans actextr)'
AssertEq (_TipusInforme "Vist l${ap}anterior, cal requerir l${ap}esmena." 'x.docx' '2026/1/2565') 'actextr' 'sense res al text ni al nom, la serie 2565 segueix decidint'
AssertEq (_TipusInforme "S${ap}informa FAVORABLEMENT de la Modificació NO substancial presentada." '2026-02-11_ActExtr_X.docx' '') 'actextr' 'el nom del fitxer "ActExtr" segueix manant'
# 7. Seguiment amb respostes PARCIALS: algun requeriment sense resposta -> Requeriment.
$segP = @("1. Incendis. S${ap}ha d${ap}obtenir l${ap}informe favorable.", '01/06/2026: OK',
          "2. Pla d${ap}Autoprotecció. S${ap}ha de presentar el certificat d${ap}homologació.",
          "3. Assistència sanitària. S${ap}ha de justificar els dispositius.",
          "4. Responsabilitat Civil. S${ap}ha de presentar la pòlissa.", '01/06/2026: OK')
$k = _ClassificaInforme ($segP + $tail) 'Act Extr.docx' ''
AssertEq $k.Breu 'Requeriment' 'seguiment amb OK sota uns requeriments i res sota uns altres -> Requeriment (abans FI)'
$k = _ClassificaInforme (@("1. Incendis. S${ap}ha d${ap}obtenir l${ap}informe.", '01/06/2026: OK', "2. Pòlissa. S${ap}ha de presentar la pòlissa.", "01/06/2026: S${ap}aporta.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'FI Requeriment|estat deduit, sense conclusio' 'seguiment amb resposta sota TOTS els requeriments -> FI (deduit)'
$k = _ClassificaInforme (@("1. Pòlissa. S${ap}ha de presentar la pòlissa.", "2. Rètols. S${ap}ha de presentar la fotografia.", '01/06/2026: OK') + $tail) 'x.docx' ''
AssertEq $k.Breu 'Requeriment' 'el PRIMER requeriment sense resposta (el segon si) -> Requeriment'
# 8. Precinte VIGENT: "Si es detecta un us de la cuina estant precintada".
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades. Si es detecta un ús de la cuina estant precintada, és pertinent suspendre l${ap}activitat.") $prec '"Si es detecta un us de la cuina ESTANT PRECINTADA, es pertinent suspendre" -> Precinte (abans Requeriment)'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena. Si es detecta que la cuina no està precintada, és pertinent precintar-la.") 'Requeriment' '"...no esta precintada" no es un precinte vigent -> Requeriment'

Write-Host "`n--- InformesClassificacio.ps1: la validacio del 8/10/2026 a les 19:48 ---"
# Seguiment amb TOTS els punts resolts, amb les respostes reals que no es veien.
$segR = @("1. Projecte. S${ap}ha de presentar el projecte.", 'Es presenta.',
          "2. Rètols. S${ap}ha de presentar la fotografia.", 'Es presenta',
          "3. Mesures. S${ap}ha de justificar l${ap}aplicació de les mesures.", "S${ap}aplica.",
          "4. Rampa. S${ap}ha de realitzar una rampa d${ap}accés.", "No es requereix segons el nou Codi d${ap}Accessibilitat.",
          "5. Epígraf. S${ap}ha de justificar l${ap}epígraf.", 'Es tramita amb el CCAE correcte.',
          "6. Ventilació. S${ap}ha de justificar la ventilació.", 'Es justifica que no cal.',
          "7. Revisió. S${ap}ha de realitzar la revisió.", "21/02/2025: S${ap}ha realitzat.",
          "8. Elements. S${ap}han de retirar els elements. S${ap}ha de presentar la fotografia.", "S${ap}han retirat.",
          "9. Documentació. S${ap}ha d${ap}aportar la documentació.", "S${ap}aporta la documentació.",
          "10. Tot. S${ap}ha de presentar tota la documentació.", 'Es presenta tota la documentació.',
          "11. Sonometria. S${ap}ha de realitzar una sonometria.", 'No cal.')
$k = _ClassificaInforme ($segR + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$(@($k.Motius) -join ',')" 'FI Requeriment|estat deduit, sense conclusio' 'seguiment amb tots els punts resolts ("Es presenta", "S''aplica", "No es requereix", "Es tramita", "No cal"...) -> FI (abans Requeriment)'
foreach ($posTxt in @('Es presenta.', 'Es presenta', "S${ap}aplica.", "No es requereix segons el nou Codi d${ap}Accessibilitat.", 'Es tramita amb el CCAE correcte.', 'Es justifica que no cal.', "S${ap}ha realitzat.", "S${ap}han retirat.", "S${ap}aporta la documentació.", 'Es presenta tota la documentació.', 'No cal.')) {
    $k = _ClassificaInforme (@("1. Punt. S${ap}ha de presentar el document.", $posTxt) + $tail) 'x.docx' ''
    AssertEq $k.Breu 'FI Requeriment' ("seguiment: '" + $posTxt + "' resol l'obligacio")
}
$k = _ClassificaInforme (@("1. Punt. S${ap}ha de presentar el document.", 'No es presenta.', "2. Punt. S${ap}ha de presentar el pla.", 'Es presenta.') + $tail) 'x.docx' ''
AssertEq $k.Breu 'Requeriment' '"No es presenta" segueix sent negativa (no es confon amb "Es presenta")'
$k = _ClassificaInforme (@("1. Punt. S${ap}ha de presentar el document.", 'Es presentarà més endavant.') + $tail) 'x.docx' ''
AssertEq $k.Breu 'Requeriment' '"Es presentara..." no es "Es presenta": l''obligacio queda sense resposta'
# El precinte vigent ("estant precintada") NO passa per davant d'un tancament.
AssertEq (_ConclusioBreu "Si es detecta un ús de la cuina estant precintada, és pertinent suspendre l${ap}activitat. No s${ap}ha detectat ús de la cuina durant el precintament. Vist l${ap}anterior s${ap}informa que es pot donar per tancada la denúncia.") 'FI Requeriment' 'tancament que copia l''advertiment "estant precintada" i diu "es pot donar per tancada la denuncia" -> FI (abans Precinte)'
AssertEq (_ConclusioBreu "Si es detecta un ús de la cuina estant precintada, és pertinent suspendre l${ap}activitat. Vist l${ap}anterior s${ap}informa que es pot donar per finalitzat el procediment d${ap}esmena.") 'FI Requeriment' '..."es pot donar per finalitzat" -> FI'
AssertEq (_ConclusioBreu "Si es detecta un ús de la cuina estant precintada, és pertinent suspendre l${ap}activitat. Vist l${ap}anterior, es pot desprecintar la cuina.") 'FI Precinte / Cessament' '..."es pot desprecintar" -> FI Precinte'
AssertEq (_ConclusioBreu "Si es detecta un ús de la cuina estant precintada, és pertinent suspendre l${ap}activitat. Vist l${ap}anterior s${ap}informa que no es pot donar per tancada la denúncia.") $prec '..."NO es pot donar per tancada" no es un tancament -> segueix Precinte'
AssertEq (_ConclusioBreu "Vist l${ap}anterior, cal requerir l${ap}esmena de les deficiències indicades. Si es detecta un ús de la cuina estant precintada, és pertinent suspendre l${ap}activitat.") $prec 'sense tancament, el precinte vigent segueix sortint Precinte'

Write-Host "`n--- InformesClassificacio.ps1: favorable pre-llicencia i post-llicencia (octubre 2026) ---"
AssertEq $Script:EstatFavorablePre ('Favorable pre-llic' + [char]0x00E8 + 'ncia (Requeriment)') 'el nom del pre-llicencia, amb el que es (entre parentesis)'
AssertEq $Script:EstatFavorablePost ('Favorable post-llic' + [char]0x00E8 + 'ncia (Favorable)') 'el nom del post-llicencia'
Assert ($Script:ConclusioBreuOpcions -contains $Script:EstatFavorablePre -and $Script:ConclusioBreuOpcions -contains $Script:EstatFavorablePost) 'tots dos son opcions de la conclusio breu (el desplegable de l''editor)'
AssertEq "$(_EstatEquivalent $Script:EstatFavorablePre)|$(_EstatEquivalent $Script:EstatFavorablePost)|$(_EstatEquivalent 'Revisar')" 'Requeriment|Favorable|Revisar' '_EstatEquivalent: pre -> Requeriment, post -> Favorable, la resta igual'
$k = _ClassificaInforme (@('CONCLUSIONS', "S${ap}informa favorablement a l${ap}espera de rebre la citada documentació en els terminis especificats.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$($k.Tipus)" ($Script:EstatFavorablePre + '|llicfav') 'favorable "a l''espera de rebre la documentacio" -> pre-llicencia'
$k = _ClassificaInforme (@('CONCLUSIONS', "S${ap}informa favorablement l${ap}activitat i es dóna per tancat l${ap}expedient.") + $tail) 'x.docx' ''
AssertEq $k.Breu $Script:EstatFavorablePost 'favorable "l''activitat i es dona per tancat" -> post-llicencia'
$k = _ClassificaInforme (@('CONCLUSIONS', "S${ap}informa favorablement la modificació substancial de l${ap}activitat a l${ap}espera de rebre la citada documentació en els terminis especificats.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$($k.Tipus)" ($Script:EstatFavorablePre + '|llicfav') 'modificacio substancial L20/2009 "a l''espera de rebre" -> pre-llicencia'
$k = _ClassificaInforme (@('CONCLUSIONS', "S${ap}informa favorablement la modificació substancial de l${ap}activitat i es dóna per tancat l${ap}expedient.") + $tail) 'x.docx' ''
AssertEq "$($k.Breu)|$($k.Tipus)" ($Script:EstatFavorablePost + '|llicfav') 'modificacio substancial L20/2009 "i es dona per tancat" -> post-llicencia'
$k = _ClassificaInforme (@('CONCLUSIONS', "Vist l${ap}anterior i d${ap}haver realitzat la posterior visita d${ap}inspecció a l${ap}activitat s${ap}informa favorablement.") + $tail) 'x.docx' ''
AssertEq $k.Breu $Script:EstatFavorablePost 'favorable antic "posterior visita d''inspeccio" -> post-llicencia'
$k = _ClassificaInforme (@('CONCLUSIONS', "S${ap}informa FAVORABLEMENT de la Modificació NO substancial presentada sense més observacions.") + $tail) 'x.docx' ''
AssertEq $k.Breu 'Favorable' 'una MNS favorable continua sent Favorable (no es de llicencia)'
# Una MNS favorable DESPRES d'un pre-llicencia no el tapa: queda pendent.
$actPre = [pscustomobject]@{ id_gia = '9'; informes = @(
    [pscustomobject]@{ data = '2026-01-01'; fitxer = 'a'; conclusio_breu = $Script:EstatFavorablePre; tipus = 'llicfav'; ignorat = $false },
    [pscustomobject]@{ data = '2026-02-01'; fitxer = 'b'; conclusio_breu = 'Favorable'; tipus = 'mns'; ignorat = $false }) }
AssertEq (_EstatActualActivitat $actPre) $Script:EstatFavorablePre 'una MNS favorable no tapa un favorable pre-llicencia (es pendent com un requeriment)'

Write-Host "`n--- InformesClassificacio.ps1: els fitxers d'or passats pel classificador ---"
# Els textos de les plantilles, tal com surten (sense omplir): cada familia ha
# de donar el que toca. L'ACT_EXTR de requeriment no te frase de conclusio i
# sortia 'Revisar'; el favorable porta "S'haura de presentar" i no pot caure a
# Requeriment.
$orDir = Join-Path $TestsDir 'dades'
$orEsperat = [ordered]@{
    'emit-actextr-req.txt' = 'Requeriment'; 'emit-actextr-fav.txt' = 'Favorable'
    'emit-llicencia-favorable-pre.txt' = $Script:EstatFavorablePre; 'emit-llicencia-favorable-post.txt' = $Script:EstatFavorablePost
    'emit-mns-sense-punts.txt' = 'Favorable'
    'emit-trans-sense-punts.txt' = 'Favorable'
    # Les dues que porten "COPIAR REQUERIMENT" sense omplir.
    'emit-mns-amb-punts.txt' = 'Revisar'; 'emit-llicencia-requeriment.txt' = 'Revisar'
}
foreach ($orNom in $orEsperat.Keys) {
    $orRuta = Join-Path $orDir $orNom
    if (-not (Test-Path -LiteralPath $orRuta)) { Assert $false ("fitxer d'or no trobat: " + $orRuta); continue }
    $orLinies = @(Get-Content -LiteralPath $orRuta -Encoding UTF8 | ForEach-Object {
        $c = @($_ -split '\|')
        if ($c.Count -ge 2 -and $c[0] -notmatch '^(AIRE|SEPARA|LLISTA|URL)$') { (($c[1..($c.Count - 1)] | Where-Object { $_ -ne '' }) -join ' ') -replace '\*\*|//', '' }
    })
    AssertEq (_ClassificaInforme $orLinies $orNom '').Breu $orEsperat[$orNom] ("fitxer d'or " + $orNom + ' -> ' + $orEsperat[$orNom])
}

Write-Host "`n--- Informes.ps1: _ExcelActivitatActualitzada (Camp Info REQUERIT PER DECRET? / PRECINTE ACTIVITAT? amb SI) ---"
# El camp de l'Excel es 'PRECINTE ACTIVITAT?'. Aqui hi havia una prova que
# assegurava justament el contrari ('PRECINTE ACTIVITAT?' -> false) i per aixo el
# criteri equivocat va sobreviure: activitats ben marcades sortien com a
# desactualitzades. Les proves han de dir el que ha de passar, no el que passa.
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='PRECINTE ACTIVITAT?'; Valor='SI' })) $true '_ExcelActivitatActualitzada PRECINTE ACTIVITAT? + SI -> true'
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='precinte activitat?'; Valor='si, des del 2022' })) $true '_ExcelActivitatActualitzada: el nom i el valor no distingeixen majuscules'
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='REQUERIT PER DECRET?'; Valor='Si' })) $true '_ExcelActivitatActualitzada REQUERIT PER DECRET? + Si -> true'
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='PRECINTE ACTIVITAT?'; Valor='NO' })) $false '_ExcelActivitatActualitzada PRECINTE ACTIVITAT? + NO -> false'
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='PRECINTE ACTIVITAT?'; Valor='' })) $false '_ExcelActivitatActualitzada valor buit -> false'
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='ALTRA COSA?'; Valor='SI' })) $false '_ExcelActivitatActualitzada nom no objectiu -> false'
# La comparacio es EXACTA a proposit: un "comenca per precinte" agafaria
# 'PRECINTE AIXECAT?', que voldria dir exactament el contrari.
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='PRECINTE AIXECAT?'; Valor='SI' })) $false '_ExcelActivitatActualitzada: PRECINTE AIXECAT? NO val (voldria dir el contrari)'
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='PRECINTE?'; Valor='SI' })) $false '_ExcelActivitatActualitzada: PRECINTE? sol ja no existeix a l''Excel'
AssertEq (_ExcelActivitatActualitzada @(@{ Nom='X?'; Valor='' }, @{ Nom='PRECINTE ACTIVITAT?'; Valor='SI' })) $true '_ExcelActivitatActualitzada algun parell valid entre varis -> true'
AssertEq (_ExcelActivitatActualitzada @()) $false '_ExcelActivitatActualitzada sense parells -> false'
AssertEq (_ExcelActivitatActualitzada $null) $false '_ExcelActivitatActualitzada null -> false'

Write-Host "`n--- Comprovar Excel: la VISITA D'INSPECCIO i els avisos DESCARTATS (octubre 2026) ---"
# L'informe adjunt per l'usuari: "Objecte: Visita inspeccio 24/07/2026".
$cxLinies = @('ID GIA:1415', 'Exp. N' + [char]0x00FA + 'm: 2022/12/2563', ('Objecte: Visita inspecci' + [char]0x00F3 + ' 24/07/2026'), 'INFORME')
AssertEq (_ExtractVisitaInspeccio $cxLinies) '24/07/2026' '_ExtractVisitaInspeccio: la data de "Objecte: Visita inspeccio dd/mm/aaaa"'
AssertEq (_ExtractVisitaInspeccio @('Objecte: Doc. aportada amb N' + [char]0x00FA + 'm. d''anotaci' + [char]0x00F3 + ' E/123 del 01/10/2026')) '' '_ExtractVisitaInspeccio: documentacio aportada no es una visita'
AssertEq (_ExtractVisitaInspeccio @('Objecte: Visita inspecci' + [char]0x00F3 + ' 3-9-26')) '03/09/2026' '_ExtractVisitaInspeccio: tambe d-m-aa'
AssertEq ((@(_DatesDelText 'Visita 24/07/2026 i 1.10.2026; 31/02/2026; 24/07/2026')) -join ',') '24/07/2026,01/10/2026' '_DatesDelText: totes, normalitzades, sense repetides ni impossibles'
AssertEq ((@(_DatesDeCella ([datetime]'2026-07-24').ToOADate())) -join ',') '24/07/2026' '_DatesDeCella: data d''Excel (numero)'
AssertEq ((@(_DatesDeCella ([datetime]'2026-07-24'))) -join ',') '24/07/2026' '_DatesDeCella: DateTime'
AssertEq ((@(_DatesDeCella 'Inicial 12/03/2025 - verif. 24/07/2026')) -join ',') '12/03/2025,24/07/2026' '_DatesDeCella: text amb dues dates'
AssertEq @(_DatesDeCella $null).Count 0 '_DatesDeCella: buida'
# La base: 3 activitats. 1415 amb la visita a l'Excel; 1416 sense; 1417 precintada sense SI.
$cxDb = [pscustomobject]@{ activitats = @(
    [pscustomobject]@{ id_gia = '1415'; titular = 'A'; carpeta = 'c1'; estat_actual = 'Requeriment'; informes = @(
        [pscustomobject]@{ data = '2026-05-01'; fitxer = 'vell.docx'; ignorat = $false; visita = '02/05/2026' },
        [pscustomobject]@{ data = '2026-07-25'; fitxer = 'nou.docx'; ignorat = $false; visita = '24/07/2026' }) },
    [pscustomobject]@{ id_gia = '1416'; titular = 'B'; carpeta = 'c2'; estat_actual = 'Requeriment'; informes = @(
        [pscustomobject]@{ data = '2026-08-01'; fitxer = 'b.docx'; ignorat = $false; visita = '30/07/2026' },
        [pscustomobject]@{ data = '2026-09-01'; fitxer = 'ign.docx'; ignorat = $true; visita = '01/09/2026' }) },
    [pscustomobject]@{ id_gia = '1417'; titular = 'C'; carpeta = 'c3'; estat_actual = $Script:EstatPrecinte; informes = @() },
    [pscustomobject]@{ id_gia = '9999'; titular = 'D'; carpeta = 'c4'; estat_actual = $Script:EstatPrecinte; informes = @() },
    [pscustomobject]@{ id_gia = ''; titular = 'E'; carpeta = 'c5'; estat_actual = $Script:EstatPrecinte; informes = @() }) }
$cxRes = @{ Map = @{ '1415' = @(); '1416' = @(); '1417' = @(@{ Nom = 'PRECINTE ACTIVITAT?'; Valor = 'NO' }) }; DataControl = @{ '1415' = @('24/07/2026'); '1416' = @('01/09/2026') }; ColControl = $true }
$cxAv = @(Get-ComprovacioExcelAvisos $cxDb $cxRes)
AssertEq (($cxAv | ForEach-Object { $_.Clau }) -join ' ; ') 'visita|1416|30/07/2026 ; precinte|1417 ; notrobat|9999 ; sensegia|c5' 'Comprovar Excel: la darrera visita (sense els ignorats) ha de constar a l''Excel; i els precintes de sempre'
Assert (([string]($cxAv | Where-Object { $_.Grup -eq 'visitasense' }).Text).Contains("hi diu: 01/09/2026")) 'Comprovar Excel: l''avis de la visita diu que hi ha a l''Excel'
$cxRes.ColControl = $false
AssertEq @(@(Get-ComprovacioExcelAvisos $cxDb $cxRes) | Where-Object { $_.Grup -like 'visita*' }).Count 0 'Comprovar Excel: sense la columna, cap avis de visita (es diu al peu)'

Write-Host "`n--- Comprovar Excel: el MOTIU de la visita (Queixa / Pla de verificacio) ---"
# L'usuari (octubre 2026): Queixa -> columna 'Inspeccio'; Pla de verificacio ->
# 'Data control inicial/verificacio'; totes dues -> a totes dues.
$cxPla = 'Pla de verificaci' + [char]0x00F3
AssertEq (_ExtractVisitaMotiu @(('Objecte: Visita inspecci' + [char]0x00F3 + ' 22/10/2026 - Queixa'))) 'queixa' '_ExtractVisitaMotiu: Queixa'
AssertEq (_ExtractVisitaMotiu @(('Objecte: Visita inspecci' + [char]0x00F3 + ' 22/10/2026 - ' + $cxPla + ' 2026'))) 'pla' '_ExtractVisitaMotiu: Pla de verificacio'
AssertEq (_ExtractVisitaMotiu @(('Objecte: Visita inspecci' + [char]0x00F3 + ' 22/10/2026 - Queixa + ' + $cxPla + ' 2026'))) 'queixa+pla' '_ExtractVisitaMotiu: totes dues'
AssertEq (_ExtractVisitaMotiu @(('Objecte: Visita inspecci' + [char]0x00F3 + ' 22/10/2026'))) '' '_ExtractVisitaMotiu: un informe d''abans, sense motiu'
AssertEq (_ExtractVisitaInspeccio @(('Objecte: Visita inspecci' + [char]0x00F3 + ' 22/10/2026 - Queixa + ' + $cxPla + ' 2026'))) '22/10/2026' '_ExtractVisitaInspeccio: amb motiu, la data segueix sent la de la visita (no l''any del pla)'
$cxDbM = [pscustomobject]@{ activitats = @(
    [pscustomobject]@{ id_gia = '2001'; titular = 'Q'; carpeta = 'q'; estat_actual = 'Requeriment'; informes = @(
        [pscustomobject]@{ data = '2026-10-23'; fitxer = 'q.docx'; ignorat = $false; visita = '22/10/2026'; visita_motiu = 'queixa' }) },
    [pscustomobject]@{ id_gia = '2002'; titular = 'P'; carpeta = 'p'; estat_actual = 'Requeriment'; informes = @(
        [pscustomobject]@{ data = '2026-10-23'; fitxer = 'p.docx'; ignorat = $false; visita = '22/10/2026'; visita_motiu = 'pla' }) },
    [pscustomobject]@{ id_gia = '2003'; titular = 'QP'; carpeta = 'qp'; estat_actual = 'Requeriment'; informes = @(
        [pscustomobject]@{ data = '2026-10-23'; fitxer = 'qp.docx'; ignorat = $false; visita = '22/10/2026'; visita_motiu = 'queixa+pla' }) },
    [pscustomobject]@{ id_gia = '2004'; titular = 'V'; carpeta = 'v'; estat_actual = 'Requeriment'; informes = @(
        [pscustomobject]@{ data = '2026-03-01'; fitxer = 'vell.docx'; ignorat = $false; visita = '01/03/2026' },
        [pscustomobject]@{ data = '2026-10-23'; fitxer = 'nou.docx'; ignorat = $false; visita = '22/10/2026'; visita_motiu = 'pla' }) }) }
$cxM = @{ '2001' = @(); '2002' = @(); '2003' = @(); '2004' = @() }
# Cada data a la columna que NO li toca: han d'avisar totes.
$cxResM = @{ Map = $cxM; DataControl = @{ '2001' = @('22/10/2026') }; ColControl = $true; DataInspeccio = @{ '2002' = @('22/10/2026') }; ColInspeccio = $true }
AssertEq ((@(Get-ComprovacioExcelAvisos $cxDbM $cxResM) | ForEach-Object { $_.Clau }) -join ' ; ') 'visitaqueixa|2001|22/10/2026 ; visita|2002|22/10/2026 ; visita|2003|22/10/2026 ; visitaqueixa|2003|22/10/2026 ; visita|2004|22/10/2026' 'Comprovar Excel: cada motiu, a la seva columna (la de l''altra no val)'
# Cada data a la seva columna: cap avis (la visita vella sense motiu no compta).
$cxResM = @{ Map = $cxM; DataControl = @{ '2002' = @('22/10/2026'); '2003' = @('22/10/2026'); '2004' = @('22/10/2026') }; ColControl = $true; DataInspeccio = @{ '2001' = @('22/10/2026'); '2003' = @('22/10/2026') }; ColInspeccio = $true }
AssertEq @(Get-ComprovacioExcelAvisos $cxDbM $cxResM).Count 0 'Comprovar Excel: cada motiu a la seva columna -> cap avis; una visita vella sense motiu no torna a avisar'
# Queixa + Pla nomes a una de les dues: avisa la que falta.
$cxResM.DataInspeccio = @{ '2001' = @('22/10/2026') }
AssertEq ((@(Get-ComprovacioExcelAvisos $cxDbM $cxResM) | ForEach-Object { $_.Clau }) -join ' ; ') 'visitaqueixa|2003|22/10/2026' 'Comprovar Excel: Queixa + Pla nomes al control -> falta a ''Inspeccio'''
# Sense la columna 'Inspeccio', la Queixa no avisa (es diu al peu).
$cxResM.ColInspeccio = $false
AssertEq @(@(Get-ComprovacioExcelAvisos $cxDbM $cxResM) | Where-Object { $_.Grup -eq 'visitaqueixa' }).Count 0 'Comprovar Excel: sense la columna Inspeccio, cap avis de Queixa'
# Un informe d'abans sense motiu, el mes nou: val qualsevol de les dues columnes.
$cxDbS = [pscustomobject]@{ activitats = @([pscustomobject]@{ id_gia = '2005'; titular = 'S'; carpeta = 's'; estat_actual = 'Requeriment'; informes = @(
    [pscustomobject]@{ data = '2026-07-25'; fitxer = 's.docx'; ignorat = $false; visita = '24/07/2026' }) }) }
$cxResS = @{ Map = @{ '2005' = @() }; DataControl = @{}; ColControl = $true; DataInspeccio = @{ '2005' = @('24/07/2026') }; ColInspeccio = $true }
AssertEq @(Get-ComprovacioExcelAvisos $cxDbS $cxResS).Count 0 'Comprovar Excel: visita sense motiu a la columna Inspeccio -> bé'
$cxResS.DataInspeccio = @{}
$cxAvS = @(Get-ComprovacioExcelAvisos $cxDbS $cxResS)
AssertEq "$($cxAvS.Count)|$($cxAvS[0].Clau)|$($cxAvS[0].Grup)" '1|visita|2005|24/07/2026|visitasense' 'Comprovar Excel: visita sense motiu enlloc -> avisa (mateixa clau que abans: els descartats segueixen)'
Assert ([string]$cxAvS[0].Text).Contains('hi diu: buit') 'Comprovar Excel: una columna sense res diu "buit"'
$cxVm = _CxVisitesPerMotiu $cxDbM.activitats[3]
AssertEq "$($cxVm.Pla.Data)|$($cxVm.Sense.Data)|$($null -eq $cxVm.Queixa)" '22/10/2026|01/03/2026|True' '_CxVisitesPerMotiu: la mes recent de cada motiu'
# La base desa el motiu, i el torna a llegir.
$cxJm = _InformeAJson ([pscustomobject]@{ Data = '2026-10-23'; Fitxer = 'f.docx'; Ruta = 'r'; Conclusio = ''; ConclusioBreu = ''; Tipus = ''; Modificat = ''; Ignorat = $false; Motius = @(); EditatAMa = $false; Visita = '22/10/2026'; VisitaMotiu = 'queixa+pla' })
AssertEq ([string]$cxJm.visita_motiu) 'queixa+pla' '_InformeAJson: desa el motiu de la visita'
$cxFm = _FlattenInformesDb ([pscustomobject]@{ carpeta_arrel = ''; activitats = @([pscustomobject]@{ id_gia = '1'; titular = 't'; carpeta = 'c'; expedient = ''; informes = @([pscustomobject]@{ ruta = 'a.docx'; data = '2026-01-01'; fitxer = 'a.docx'; visita = '22/10/2026'; visita_motiu = 'pla' }) }) })
AssertEq ([string]@($cxFm.Values)[0].VisitaMotiu) 'pla' '_FlattenInformesDb: llegeix el motiu de la visita'
Write-Host "`n--- Inf -> GIA Comprovar: la TAULA (camp, valor, el que hi ha de dir) ---"
# L'usuari (desembre 2026): un disseny com el de l'Excel Errors, "quin te cada
# ID GIA en format taula, quin camp falla".
$cxP = @($cxAv | Where-Object { $_.Grup -eq 'precinte' })[0]
AssertEq "$($cxP.Gia)|$($cxP.Titular)|$($cxP.Valor)|$($cxP.Esperat)" '1417|C|PRECINTE ACTIVITAT? = NO|SI' 'taula: el precinte diu quin camp hi ha a l''Excel i que hi ha de dir SI'
Assert ([string]$cxP.Camp).Contains('PRECINTE ACTIVITAT?') 'taula: el camp del precinte, pel nom'
AssertEq (_CxValorsPrecinte @(@{ Nom = 'ALTRE'; Valor = 'SI' })) ('(cap d' + [char]0x2019 + 'aquests camps)') '_CxValorsPrecinte: sense cap camp de precinte ho diu'
AssertEq (_CxValorsPrecinte @(@{ Nom = 'Requerit per decret?'; Valor = '' })) 'Requerit per decret? = buit' '_CxValorsPrecinte: un camp buit diu buit'
$cxV = @($cxAv | Where-Object { $_.Grup -eq 'visitasense' })[0]
AssertEq "$($cxV.Gia)|$($cxV.Valor)|$($cxV.Esperat)|$($cxV.Informe)|$($cxV.Data)" '1416|01/09/2026|30/07/2026|b.docx|30/07/2026' 'taula: la visita diu que hi ha a l''Excel, la data que hi ha de ser i l''informe'
$cxN = @($cxAv | Where-Object { $_.Grup -eq 'notrobat' })[0]
AssertEq "$($cxN.Camp)|$($cxN.Esperat)" 'ID Activitat|9999' 'taula: la no trobada falla a la columna ID Activitat'
$cxResM2 = @{ Map = $cxM; DataControl = @{}; ColControl = $true; DataInspeccio = @{}; ColInspeccio = $true }
$cxQ = @(@(Get-ComprovacioExcelAvisos $cxDbM $cxResM2) | Where-Object { $_.Grup -eq 'visitaqueixa' })[0]
AssertEq "$($cxQ.Camp)|$($cxQ.Valor)" ('Inspecci' + [char]0x00F3 + '|buit') 'taula: la queixa falla a la columna Inspeccio'
$cxC = _CxComptes $cxAv
AssertEq "$($cxC.precinte)|$($cxC.visitasense)|$($cxC.notrobat)|$($cxC.sensegia)|$($cxC.visita)" '1|1|1|1|0' '_CxComptes: quants de cada tipus (i 0 dels que no n''hi ha)'
AssertEq ((@(_CxOrdenats $cxAv @('notrobat', 'precinte')) | ForEach-Object { $_.Grup }) -join ',') 'precinte,notrobat' '_CxOrdenats: nomes els tipus triats, en l''ordre dels tipus'
$cxO = @(_CxOrdenats @(@{ Grup = 'precinte'; Gia = '1000' }, @{ Grup = 'precinte'; Gia = '999' }, @{ Grup = 'visita'; Gia = '5' }) @('precinte', 'visita'))
AssertEq (($cxO | ForEach-Object { $_.Gia }) -join ',') '999,1000,5' '_CxOrdenats: el GIA com a numero (999 abans de 1000)'
AssertEq @(_CxOrdenats $cxAv @()).Count 0 '_CxOrdenats: cap tipus triat, cap fila'
$cxX = @(_CxFilesExport @($cxP) @{ 'precinte|1417' = '2026-10-14T10:00:00' })
AssertEq "$($cxX.Count)|$(@($cxX[0]).Count)|$($cxX[0][0])|$($cxX[0][9])" ('1|' + $Script:CxExportCapcalera.Count + '|1417|14/10/2026') '_CxFilesExport: una fila amb totes les columnes i la data del descartat'
AssertEq $Script:CxExportCapcalera.Count $Script:CxExportAmples.Count 'export: tantes amplades com columnes'
AssertEq ([string](@(_CxFilesExport @($cxN) $null)[0][9])) '' '_CxFilesExport: un actiu no porta data de descartat'
$cxPeu = _CxPeu $cxDb $cxRes
Assert ($cxPeu.Contains('PRECINTE ACTIVITAT?') -and $cxPeu.Contains("NO s'ha trobat la columna 'Inspecci")) '_CxPeu: el diagnostic dels camps i les columnes que falten'
foreach ($cxk in @($Script:CxGrups.Keys)) { Assert ($Script:CxTipusCurt.Contains($cxk)) ("cada tipus te el nom curt: " + $cxk) }
$cxF = _CxFiltraDescartats $cxAv @(@{ Clau = 'precinte|1417'; Text = 't'; El = 'x' }, @{ Clau = 'visita|1416|01/01/2020'; Text = 'vell'; El = 'x' })
AssertEq "$(@($cxF.Actius).Count)|$(@($cxF.Amagats).Count)|$((@($cxF.Descartats) | ForEach-Object { $_.Clau }) -join ',')" '3|1|precinte|1417' 'descartar: el descartat no surt, i el que ja no avisa es treu de la llista'
$cxTmp = Join-Path ([System.IO.Path]::GetTempPath()) ('cxdesc-' + [guid]::NewGuid().ToString('N') + '.json')
try {
    Save-CxDescartats @(@{ Clau = 'visita|1416|30/07/2026'; Text = 'B'; El = '2026-10-14T10:00:00' }) $cxTmp
    $cxL = @(Read-CxDescartats $cxTmp)
    AssertEq "$($cxL.Count)|$($cxL[0].Clau)|$(([datetime]$cxL[0].El).ToString('yyyy-MM-dd HH:mm'))" '1|visita|1416|30/07/2026|2026-10-14 10:00' 'descartats: es desen i es tornen a llegir (amb la data)'
    AssertEq @(Read-CxDescartats (Join-Path ([System.IO.Path]::GetTempPath()) 'no-hi-es.json')).Count 0 'descartats: sense fitxer, cap (i no peta)'
} finally { Remove-Item -LiteralPath $cxTmp -Force -ErrorAction SilentlyContinue }
# La base guarda la visita: amb el camp ('' = mirat, no es visita) i sense (base d'abans).
$cxJ = _InformeAJson ([pscustomobject]@{ Data = '2026-07-25'; Fitxer = 'f.docx'; Ruta = 'r'; Conclusio = ''; ConclusioBreu = ''; Tipus = ''; Modificat = ''; Ignorat = $false; Motius = @(); EditatAMa = $false; Visita = '' })
Assert ($null -ne $cxJ.PSObject.Properties['visita'] -and [string]$cxJ.visita -eq '') '_InformeAJson: la visita es desa tambe buida (vol dir "mirat")'
$cxFl = _FlattenInformesDb ([pscustomobject]@{ carpeta_arrel = ''; activitats = @([pscustomobject]@{ id_gia = '1'; titular = 't'; carpeta = 'c'; expedient = ''; informes = @([pscustomobject]@{ ruta = 'a.docx'; data = '2026-01-01'; fitxer = 'a.docx'; visita = '24/07/2026' }, [pscustomobject]@{ ruta = 'b.docx'; data = '2026-01-01'; fitxer = 'b.docx' }) }) })
AssertEq "$(@($cxFl.Values | Where-Object { $_.Fitxer -eq 'a.docx' })[0].Visita)|$($null -eq @($cxFl.Values | Where-Object { $_.Fitxer -eq 'b.docx' })[0].Visita)" '24/07/2026|True' '_FlattenInformesDb: la visita; d''una base d''abans, $null (Actualitzar base la llegira)'
# Diagnostic: quins camps de la familia hi ha a l'Excel (per veure un canvi de nom).
$mapDiag = @{
    '10' = @(@{ Nom='PRECINTE ACTIVITAT?'; Valor='SI' }, @{ Nom='AFORAMENT'; Valor='120' })
    '20' = @(@{ Nom='REQUERIT PER DECRET?'; Valor='NO' }, @{ Nom='PRECINTE AIXECAT?'; Valor='SI' })
    '30' = @(@{ Nom='PRECINTE ACTIVITAT?'; Valor='NO' })
}
$campsDiag = @(_ExcelCampsPrecinteTrobats $mapDiag)
AssertEq ($campsDiag -join ' | ') 'PRECINTE ACTIVITAT? | PRECINTE AIXECAT? | REQUERIT PER DECRET?' '_ExcelCampsPrecinteTrobats: els de precinte/decret, sense repetits i ordenats'
AssertEq (@(_ExcelCampsPrecinteTrobats $null).Count) 0 '_ExcelCampsPrecinteTrobats null -> buit'
AssertEq (@(_ExcelCampsPrecinteTrobats @{ '1' = @(@{ Nom='AFORAMENT'; Valor='10' }) }).Count) 0 '_ExcelCampsPrecinteTrobats: ignora els camps que no parlen de precinte ni decret'
AssertEq (_ExcelPrecinteCampsText) "'REQUERIT PER DECRET?' o 'PRECINTE ACTIVITAT?'" '_ExcelPrecinteCampsText: etiqueta dels missatges, treta de la mateixa llista'

Write-Host "`n--- Informes.ps1: _FindCampInfoPairs (localitza parells Nom/Valor dels Camp Info) ---"
$hdrCI = @('ID Activitat','Camp Info 1 - Nom','Camp Info 1 - Valor','Camp Info 2 - Nom','Camp Info 2 - Unitat','Camp Info 2 - Valor')
$pairsCI = _FindCampInfoPairs $hdrCI
AssertEq $pairsCI.Count 2 '_FindCampInfoPairs troba 2 parells (amb Unitat entremig)'
AssertEq $pairsCI[0].NomCol 2 '_FindCampInfoPairs parell 1 NomCol=2 (1-based)'
AssertEq $pairsCI[0].ValorCol 3 '_FindCampInfoPairs parell 1 ValorCol=3'
AssertEq $pairsCI[1].NomCol 4 '_FindCampInfoPairs parell 2 NomCol=4'
AssertEq $pairsCI[1].ValorCol 6 '_FindCampInfoPairs parell 2 ValorCol=6 (salta la Unitat)'
AssertEq ((_FindCampInfoPairs @('ID','Titular','Adreça')).Count) 0 '_FindCampInfoPairs sense Camp Info -> 0 parells'

Write-Host "`n--- Informes.ps1: Copiar informes en AUTOMATIC (quan toca) ---"
# LA REGLA, en una sola pregunta: "des de l'ultim VENCIMENT (les 13:00 que
# tocaven), s'ha fet cap passada automatica?". Es fa a les 13:00 amb el
# programa obert i, si L'ULTIMA VEGADA QUE TOCAVA no es va fer (el programa
# tancat), en obrir-lo: tant si era ahir com si era avui mateix (l'usuari,
# octubre 2026; abans era a les 14:30).
$ahir  = [datetime]'2026-09-07T13:00:00'
$avui  = [datetime]'2026-09-08T13:00:00'
AssertEq (_CopiaAutoVenciment ([datetime]'2026-09-08T09:00:00')) $ahir '_CopiaAutoVenciment: abans de les 13:00, el venciment es el d''ahir'
AssertEq (_CopiaAutoVenciment ([datetime]'2026-09-08T13:00:00')) $avui '_CopiaAutoVenciment: a les 13:00 en punt, ja es el d''avui'
AssertEq (_CopiaAutoVenciment ([datetime]'2026-09-08T23:59:00')) $avui '_CopiaAutoVenciment: a la nit, el d''avui'
AssertEq (_CopiaAutoVenciment ([datetime]'2026-03-01T00:10:00')) ([datetime]'2026-02-28T13:00:00') '_CopiaAutoVenciment: creua el canvi de mes sol'

Assert (_CopiaAutoToca ([datetime]'2026-09-08T09:00:00') '') 'toca: no s''ha fet mai'
Assert (_CopiaAutoToca ([datetime]'2026-09-08T09:00:00') 'aixo no es una data') 'toca: una marca il-legible val com si no n''hi hagues'
# El rellotge: el menu obert quan arriben les 13:00.
Assert (_CopiaAutoToca ([datetime]'2026-09-08T13:00:00') ([datetime]'2026-09-07T13:00:05').ToString('o')) 'toca: arriben les 13:00 i l''ultima es la d''ahir'
Assert (-not (_CopiaAutoToca ([datetime]'2026-09-08T13:01:00') ([datetime]'2026-09-08T13:00:05').ToString('o'))) 'NO toca: la d''avui ja esta feta'
# En obrir el programa: l'ultima vegada que tocava (ahir) no es va fer.
Assert (_CopiaAutoToca ([datetime]'2026-09-08T09:00:00') ([datetime]'2026-09-06T13:00:05').ToString('o')) 'toca: la d''ahir no es va fer, es recupera en obrir'
Assert (-not (_CopiaAutoToca ([datetime]'2026-09-08T09:00:00') ([datetime]'2026-09-07T13:00:05').ToString('o'))) 'NO toca: la d''ahir SI que es va fer i encara no son les 13:00'
# I si la que no es va fer es la d'AVUI (programa tancat a les 13:00): en
# obrir-lo a la tarda, toca; no s'espera a dema.
Assert (_CopiaAutoToca ([datetime]'2026-09-08T16:00:00') ([datetime]'2026-09-07T13:00:05').ToString('o')) 'toca: obres a les 16:00 i la d''avui no s''ha fet (no s''espera a dema)'
# Passant per mes d'un venciment perdut (tres dies sense obrir): UNA passada.
Assert (_CopiaAutoToca ([datetime]'2026-09-08T10:00:00') ([datetime]'2026-09-04T13:00:05').ToString('o')) 'toca: dies sense obrir el programa, una passada en obrir-lo'

Write-Host "`n--- Informes.ps1: Copiar informes, l'estat i la tria ---"
$copiaDir = Join-Path ([System.IO.Path]::GetTempPath()) ('copia-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $copiaDir -Force)
$LocalActivitatsDirVellC = $LocalActivitatsDir
$LocalActivitatsDir = $copiaDir
try {
    $e0 = _CopiaInformesEstat
    AssertEq ([string]$e0['copiat_el']) '' 'estat: sense fitxer, totes les claus buides'
    AssertEq ([bool]$e0['auto']) $false 'estat: l''interruptor arrenca apagat'
    # Desa NOMES la clau que li dones i conserva la resta: l'interruptor no pot
    # esborrar la data de l'ultima copia, ni al reves.
    [void](_CopiaInformesDesaEstat @{ copiat_el = '2026-09-01T10:00:00'; desti = 'D:\Copia'; mode = 'manual' })
    [void](_CopiaAutoDesaActiu $true)
    $e1 = _CopiaInformesEstat
    AssertEq ([bool]$e1['auto']) $true 'estat: l''interruptor es desa'
    AssertEq ([string]$e1['mode']) 'manual' 'estat: ...i no s''ha endut la marca de l''ultima copia'
    AssertEq (_CopiaAutoActiu) $true '_CopiaAutoActiu llegeix l''interruptor'
    AssertEq (_CopiaInformesUltimMode) 'manual' '_CopiaInformesUltimMode: qui va fer l''ultima copia'
    [void](_CopiaAutoDesaActiu $false)
    AssertEq (_CopiaAutoActiu) $false 'estat: l''interruptor s''apaga'
    # Es compara la DATA i no el text: el ConvertFrom-Json del pwsh 7 torna un
    # [datetime] i Read-JsonIso el normalitza a ISO round-trip ('...0000000'),
    # mentre que el del 5.1 el deixa tal com es va escriure.
    $eApagat = _CopiaInformesEstat
    AssertEq ([datetime]$eApagat['copiat_el']) ([datetime]'2026-09-01T10:00:00') 'estat: apagar-lo tampoc no toca la data'

    # La tria: nomes els modificats DESPRES i que no siguin ja al desti.
    $desti = Join-Path $copiaDir 'desti'
    [void](New-Item -ItemType Directory -Path $desti -Force)
    Set-Content -LiteralPath (Join-Path $desti '2026-09-03_Req_A.docx') -Value 'ja hi es'
    $mkF = {
        param($nom, $quan)
        $p = Join-Path $copiaDir $nom
        Set-Content -LiteralPath $p -Value 'x'
        $it = Get-Item -LiteralPath $p
        $it.LastWriteTimeUtc = $quan
        return $it
    }
    $fVell = & $mkF '2026-09-01_Req_V.docx' ([datetime]'2026-08-01T00:00:00Z')
    $fNou  = & $mkF '2026-09-02_Req_N.docx' ([datetime]'2026-09-05T00:00:00Z')
    $fJa   = & $mkF '2026-09-03_Req_A.docx' ([datetime]'2026-09-05T00:00:00Z')
    # El de l'usuari (desembre 2026): "2026-12-14_Llic_Req1_GIA 1567" no es
    # copiava. Un informe MOGUT a la carpeta de l'activitat conserva la data de
    # quan es va generar, i si era d'abans de l'ultima copia no es copiava mai.
    # Ara es copia tot el que no es al desti, sigui de quan sigui ($fVell).
    $fLlic = & $mkF '2026-12-14_Llic_Req1_GIA 1567.docx' ([datetime]'2026-01-01T00:00:00Z')
    $sub = Join-Path $copiaDir 'GIA 2'; [void](New-Item -ItemType Directory -Path $sub -Force)
    $pDup = Join-Path $sub '2026-09-02_Req_N.docx'; Set-Content -LiteralPath $pDup -Value 'y'
    $tria = _CopiaInformesTria @($fVell, $fNou, $fJa, $fLlic, (Get-Item -LiteralPath $pDup)) $desti
    AssertEq (@($tria.ToCopy | ForEach-Object { $_.Name }) -join ',') '2026-09-01_Req_V.docx,2026-09-02_Req_N.docx,2026-12-14_Llic_Req1_GIA 1567.docx' '_CopiaInformesTria: tot el que no es al desti, TAMBE el que te una data de modificacio vella (un informe mogut)'
    AssertEq ([int]$tria.Skipped) 2 '_CopiaInformesTria: el que ja hi era, i el mateix nom d''una altra carpeta, compten com a omesos'
    AssertEq (@((_CopiaInformesTria @($fNou) (Join-Path $copiaDir 'no-hi-es')).ToCopy).Count) 1 '_CopiaInformesTria: si el desti encara no existeix, ho copia tot'
    $tria = _CopiaInformesTria @($fVell, $fNou, $fJa) $desti

    # La copia de debo (la que comparteixen el manual i l'automatic).
    $resC = _CopiaInformesCopia @($tria.ToCopy) $desti $null
    AssertEq ([int]$resC.Copied) 2 '_CopiaInformesCopia: copia el que se li dona'
    AssertEq ([int]$resC.Errors) 0 '_CopiaInformesCopia: sense errors'
    Assert (Test-Path -LiteralPath (Join-Path $desti '2026-09-02_Req_N.docx')) '_CopiaInformesCopia: el fitxer es al desti'
    # I el callback pot aturar-la (es el boto Cancel.lar del mode manual).
    $resX = _CopiaInformesCopia @($fLlic, $fNou) $desti { param($fets, $total, $cop, $err) return $false }
    AssertEq ([bool]$resX.Cancelled) $true '_CopiaInformesCopia: el callback pot cancel-lar'
    AssertEq ([int]$resX.Copied) 1 '_CopiaInformesCopia: ...i s''atura al primer'
} finally {
    $LocalActivitatsDir = $LocalActivitatsDirVellC
    Remove-Item -LiteralPath $copiaDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- Informes.ps1: la passada automatica sencera (sense cap finestra) ---"
# D'extrem a extrem: preparar, cercar, triar, copiar i desar l'estat. Es pot fer
# a Linux perque el mode automatic NO toca WinForms enlloc -que es justament el
# que ha de complir- i nomes fa servir el disc.
$e2e = Join-Path ([System.IO.Path]::GetTempPath()) ('copia-e2e-' + [guid]::NewGuid().ToString('N'))
$e2eInf = Join-Path $e2e 'informes'
$e2eCop = Join-Path $e2e 'copia'
$e2eLoc = Join-Path $e2e 'local'
foreach ($d in @($e2eInf, $e2eLoc)) { [void](New-Item -ItemType Directory -Path $d -Force) }
$InformesDirVell = $InformesDir; $CopiaInformesDirVell = $CopiaInformesDir; $LocalActivitatsDirVellE = $LocalActivitatsDir
$InformesDir = $e2eInf; $CopiaInformesDir = $e2eCop; $LocalActivitatsDir = $e2eLoc
try {
    Set-Content -LiteralPath (Join-Path $e2eInf '2026-09-01_Req_A.docx') -Value 'a'
    Set-Content -LiteralPath (Join-Path $e2eInf 'plantilla sense data.docx') -Value 'b'
    Set-Content -LiteralPath (Join-Path $e2eInf '~$2026-09-02_Req_B.docx') -Value 'c'
    $r1 = Invoke-CopiarInformesAuto
    AssertEq ([bool]$r1.Ok) $true 'auto: la passada acaba be'
    AssertEq ([int]$r1.Trobats) 1 'auto: nomes compta els INFORMES (data al nom, ni temporals ni plantilles)'
    AssertEq ([int]$r1.Copiats) 1 'auto: copia el que hi ha de nou'
    Assert (Test-Path -LiteralPath (Join-Path $e2eCop '2026-09-01_Req_A.docx')) 'auto: el fitxer arriba al desti'
    Assert (-not (Test-Path -LiteralPath (Join-Path $e2eCop 'plantilla sense data.docx'))) 'auto: el que no es un informe no es copia'
    $eA = _CopiaInformesEstat
    AssertEq ([string]$eA['mode']) 'auto' 'auto: l''estat diu que l''ultima copia la va fer l''automatic (data en verd al menu)'
    Assert (-not [string]::IsNullOrWhiteSpace([string]$eA['auto_el'])) 'auto: queda apuntada la passada (el venciment ja esta servit)'
    Assert (-not (_CopiaAutoToca (Get-Date) $eA['auto_el'])) 'auto: i per tant no es torna a llancar tot seguit'
    # Incremental: sense res nou no copia res i NO reescriu qui va fer l'ultima
    # copia (si no, la data del menu deixaria de dir res).
    [void](_CopiaInformesDesaEstat @{ mode = 'manual' })
    $r2 = Invoke-CopiarInformesAuto
    AssertEq ([int]$r2.Copiats) 0 'auto: una segona passada seguida no copia res'
    AssertEq ([string](_CopiaInformesEstat)['mode']) 'manual' 'auto: una passada que no copia res no toca el mode de l''ultima copia'
    # Un informe nou si que el copia.
    Set-Content -LiteralPath (Join-Path $e2eInf '2026-09-05_Req_C.docx') -Value 'd'
    $r3 = Invoke-CopiarInformesAuto
    AssertEq ([int]$r3.Copiats) 1 'auto: un informe nou si que es copia'
    AssertEq ([string](_CopiaInformesEstat)['mode']) 'auto' 'auto: ...i llavors si que consta que l''ha fet l''automatic'
    # Sense carpeta de copia no fa res, pero apunta la passada (si no, el menu
    # la tornaria a llancar cada minut).
    $CopiaInformesDir = ''
    [void](_CopiaInformesDesaEstat @{ auto_el = '' })
    $r4 = Invoke-CopiarInformesAuto
    AssertEq ([bool]$r4.Ok) $false 'auto: sense carpeta de copia, no fa res'
    Assert (-not [string]::IsNullOrWhiteSpace([string](_CopiaInformesEstat)['auto_el'])) 'auto: ...pero apunta la passada igualment (no s''hi insisteix cada minut)'
} finally {
    $InformesDir = $InformesDirVell; $CopiaInformesDir = $CopiaInformesDirVell; $LocalActivitatsDir = $LocalActivitatsDirVellE
    Remove-Item -LiteralPath $e2e -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- ControlsPeriodics.ps1: _ControlPeriodicClassify (annex II/III o apartat 561) ---"
AssertEq (_ControlPeriodicClassify 'II' '').Qualifies      $true  '_ControlPeriodicClassify annex II -> qualifica'
AssertEq (_ControlPeriodicClassify 'II' '').IsII           $true  '_ControlPeriodicClassify annex II -> IsII'
AssertEq (_ControlPeriodicClassify 'III' '').IsIII         $true  '_ControlPeriodicClassify annex III -> IsIII'
AssertEq (_ControlPeriodicClassify 'III' '').IsII          $false '_ControlPeriodicClassify III NO es II (limit de paraula)'
AssertEq (_ControlPeriodicClassify 'Annex II' '').IsII     $true  '_ControlPeriodicClassify "Annex II" -> IsII'
AssertEq (_ControlPeriodicClassify 'I' '').Qualifies       $false '_ControlPeriodicClassify annex I (sense apartat) -> no qualifica'
AssertEq (_ControlPeriodicClassify '' '561').Is561         $true  '_ControlPeriodicClassify apartat 561 -> Is561'
AssertEq (_ControlPeriodicClassify '' '5610').Is561        $true  '_ControlPeriodicClassify apartat 5610 -> Is561'
AssertEq (_ControlPeriodicClassify '' 'Apartat 5610').Is561 $true '_ControlPeriodicClassify "Apartat 5610" -> Is561'
AssertEq (_ControlPeriodicClassify '' '1561').Is561        $false '_ControlPeriodicClassify apartat 1561 -> NO comenca per 561'
AssertEq (_ControlPeriodicClassify '' '').Qualifies        $false '_ControlPeriodicClassify buit -> no qualifica'
AssertEq (_ControlPeriodicClassify 'II' '1561').Qualifies  $true  '_ControlPeriodicClassify II tot i apartat 1561 -> qualifica per annex'

Write-Host "`n--- ControlsPeriodics.ps1: _ParseCellDate (clau d'ordenacio de dates) ---"
AssertEq ((_ParseCellDate '2024-03-01').ToString('yyyy-MM-dd')) '2024-03-01' '_ParseCellDate ISO -> data'
AssertEq ((_ParseCellDate '25/12/2024').ToString('yyyy-MM-dd')) '2024-12-25' '_ParseCellDate dd/MM/yyyy (dia 25 no ambigu) -> data'
AssertEq ([bool]($null -eq (_ParseCellDate ''))) $true '_ParseCellDate buit -> null'
AssertEq ([bool]($null -eq (_ParseCellDate $null))) $true '_ParseCellDate null -> null'
AssertEq ([bool]((_ParseCellDate ([double]45000)) -is [datetime])) $true '_ParseCellDate double OLE -> datetime'

Write-Host "`n--- ControlsPeriodics.ps1: _ControlCatalegKind (precedencia 561 > III > II) ---"
AssertEq (_ControlCatalegKind ([pscustomobject]@{ IsII=$true;  IsIII=$false; Is561=$false })) 'II'  '_ControlCatalegKind nomes II -> II'
AssertEq (_ControlCatalegKind ([pscustomobject]@{ IsII=$false; IsIII=$true;  Is561=$false })) 'III' '_ControlCatalegKind nomes III -> III'
AssertEq (_ControlCatalegKind ([pscustomobject]@{ IsII=$false; IsIII=$false; Is561=$true  })) '112' '_ControlCatalegKind nomes 561 -> 112'
AssertEq (_ControlCatalegKind ([pscustomobject]@{ IsII=$true;  IsIII=$true;  Is561=$true  })) '112' '_ControlCatalegKind II+III+561 -> 112 (561 mana)'
AssertEq (_ControlCatalegKind ([pscustomobject]@{ IsII=$true;  IsIII=$true;  Is561=$false })) 'III' '_ControlCatalegKind II+III -> III'
AssertEq ([bool]($null -eq (_ControlCatalegKind ([pscustomobject]@{ IsII=$false; IsIII=$false; Is561=$false })))) $true '_ControlCatalegKind cap -> null'

Write-Host "`n--- ControlsPeriodics.ps1: _ControlSectionTitle (titol del Titol 2 de REQ1 per regim) ---"
AssertEq (_ControlSectionTitle '112') 'Decret 112/2010 - control periòdic'        '_ControlSectionTitle 112'
AssertEq (_ControlSectionTitle 'III') 'Annex III Llei 20/2009 - control periòdic' '_ControlSectionTitle III'
AssertEq (_ControlSectionTitle 'II')  'Annex II Llei 20/2009 - control periòdic'  '_ControlSectionTitle II'
AssertEq ([bool]($null -eq (_ControlSectionTitle $null))) $true '_ControlSectionTitle desconegut -> null'

Write-Host "`n--- ControlsPeriodics.ps1: _FindItemKeysByTitle (item Titol 2 dins de REQ1) ---"
$parsedCP = [pscustomobject]@{ Sections = @(
    [pscustomobject]@{ Title = 'Controls periòdics'; Items = @(
        [pscustomobject]@{ Kind = 'item'; Short = 'Decret 112/2010 - control periòdic'; Children = @() },
        [pscustomobject]@{ Kind = 'item'; Short = 'Annex II Llei 20/2009 - control periòdic'; Children = @() }
    ) }
) }
$keysCP = @(_FindItemKeysByTitle $parsedCP 'Decret 112/2010 - control periòdic')
AssertEq $keysCP.Count 1 '_FindItemKeysByTitle troba l''item (1 clau)'
AssertEq $keysCP[0] (_ItemKey 'Controls periòdics' 'Decret 112/2010 - control periòdic') '_FindItemKeysByTitle clau correcta'
AssertEq (@(_FindItemKeysByTitle $parsedCP 'Inexistent').Count) 0 '_FindItemKeysByTitle no trobat -> 0 claus'

Write-Host "`n--- CatalegJson.ps1: _RunsToMarkup / _JsonParaToBodyLine ---"
AssertEq (_RunsToMarkup @(@{t='a'}, @{t='b'; b=$true}, @{t='c'; i=$true})) 'a**b**//c//' '_RunsToMarkup negreta + cursiva'
AssertEq (_RunsToMarkup @(@{t='sol text'})) 'sol text' '_RunsToMarkup text sense format'
AssertEq (_RunsToMarkup @()) '' '_RunsToMarkup buit -> cadena buida'
AssertEq (_JsonParaToBodyLine @{ runs=@(@{t='http://x'}); url=$true }) '[[URL]] http://x' '_JsonParaToBodyLine url -> prefix [[URL]]'
AssertEq (_JsonParaToBodyLine @{ runs=@(@{t='normal'}) }) 'normal' '_JsonParaToBodyLine normal'

Write-Host "`n--- CatalegJson.ps1: lectura dels JSON reals (REQ1.json / 0 CONCLUSIONS.json) ---"
$req1Json = Join-Path $EstructuralsDir 'REQ1.json'
if (Test-Path -LiteralPath $req1Json) {
    $reqCat = Read-CatalegJson $req1Json
    AssertEq ([bool]($reqCat.Sections.Count -gt 0)) $true 'Read-CatalegJson REQ1: te seccions'
    AssertEq $reqCat.IsFixedBody $false 'Read-CatalegJson REQ1: no es cos fix'
    $secCP = @($reqCat.Sections | Where-Object { $_.Title -eq 'Controls periòdics' })
    AssertEq ([bool]($secCP.Count -eq 1)) $true 'Read-CatalegJson REQ1: hi ha la seccio "Controls periòdics"'
    $it112 = @($secCP[0].Items | Where-Object { $_.Short -eq 'Decret 112/2010 - control periòdic' })
    AssertEq ([bool]($it112.Count -eq 1 -and $it112[0].Kind -eq 'item')) $true 'Read-CatalegJson REQ1: item "Decret 112/2010 - control periòdic"'
    AssertEq ([bool]($it112[0].BodyLines.Count -gt 0)) $true 'Read-CatalegJson REQ1: l''item te cos'
    # Fills imbricats (subitems): algun item ha de tenir Children (Kind 'child').
    $ambFills = @()
    foreach ($s in $reqCat.Sections) { foreach ($i in $s.Items) { if (@($i.Children).Count -gt 0) { $ambFills += $i } } }
    AssertEq ([bool]($ambFills.Count -gt 0)) $true 'Read-CatalegJson REQ1: hi ha items amb fills imbricats'
    AssertEq ([bool](@($ambFills[0].Children)[0].Kind -eq 'child')) $true 'Read-CatalegJson REQ1: el fill imbricat te Kind child'
} else {
    Write-Host "  (omes: no hi ha REQ1.json)" -ForegroundColor Yellow
}
Write-Host "`n--- CatalegJson.ps1: la FITXA D'AJUDA (Read-AjudaNode / Format-AjudaLinies) ---"
# La fitxa es el que respon "ho requereixo o no?" al Pas 3. Les dues regles que
# importen: una fitxa BUIDA val tant com no tenir-ne (o el boto (i) sortiria a
# tots els punts), i les linies que en surten han de sortir SEMPRE en el mateix
# ordre -la pantalla i la vista en Word les treuen de la mateixa funcio.
AssertEq (Read-AjudaNode $null) $null 'Read-AjudaNode: node nul -> $null'
AssertEq (Read-AjudaNode ([pscustomobject]@{ titol = 'x' })) $null 'Read-AjudaNode: sense clau ajuda -> $null'
$ajBuida = [pscustomobject]@{ ajuda = [pscustomobject]@{ norma = ''; criteri = '  '; aplica = $null; competencia = ''; revisat = '' } }
AssertEq (Read-AjudaNode $ajBuida) $null 'Read-AjudaNode: fitxa amb tots els camps en blanc -> $null (val com si no n''hi hagues)'
$ajPlena = [pscustomobject]@{ ajuda = [pscustomobject]@{
    norma = ' RD 355/2024, art. 11.4 '; enllac = 'https://www.boe.es/eli/es/rd/2024/04/02/355/con'
    criteri = '2, 4 o 6 anys'; vigencia = 'Cada 2, 4 o 6 anys'; aplica = 'Totes les existents'
    competencia = 'Industria'; revisat = '2026-09' } }
$aj = Read-AjudaNode $ajPlena
AssertEq $aj.Norma 'RD 355/2024, art. 11.4' 'Read-AjudaNode: retalla els espais dels extrems'
AssertEq $aj.Revisat '2026-09' 'Read-AjudaNode: llegeix la data de revisio'
$ajParcial = Read-AjudaNode ([pscustomobject]@{ ajuda = [pscustomobject]@{ norma = 'Nomes norma' } })
AssertEq ([bool]($null -ne $ajParcial)) $true 'Read-AjudaNode: amb un sol camp omplert ja es una fitxa'
AssertEq $ajParcial.Criteri '' 'Read-AjudaNode: els camps que falten queden en blanc, no a $null'

AssertEq (@(Format-AjudaLinies $null).Count) 0 'Format-AjudaLinies: sense fitxa -> cap linia'
$lin = @(Format-AjudaLinies $aj)
AssertEq $lin.Count 6 'Format-AjudaLinies: una linia per camp de text omplert (l''enllac no en fa: es un hipervincle)'
AssertEq $lin[0] 'Norma: RD 355/2024, art. 11.4' 'Format-AjudaLinies: la norma va la primera'
AssertEq $lin[1] 'Criteri: 2, 4 o 6 anys' 'Format-AjudaLinies: el criteri va el segon'
AssertEq $lin[2] 'Vigencia: Cada 2, 4 o 6 anys' 'Format-AjudaLinies: la vigencia va darrere del criteri'
AssertEq $lin[5] 'Revisat: 2026-09' 'Format-AjudaLinies: la revisio va l''ultima'
Assert (-not ($lin -match '^https')) 'Format-AjudaLinies: l''enllac NO surt com a text (el pinta Format-Url)'
AssertEq $aj.Enllac 'https://www.boe.es/eli/es/rd/2024/04/02/355/con' 'Read-AjudaNode: llegeix l''enllac al text consolidat'
AssertEq (@(Format-AjudaLinies $ajParcial).Count) 1 'Format-AjudaLinies: els camps en blanc no fan linia'

$conJson = Join-Path $EstructuralsDir '0 CONCLUSIONS.json'
if (Test-Path -LiteralPath $conJson) {
    $conReq = Read-ConclusionsJson $conJson 'REQ1'
    $reqConcl = @($conReq.Selectable | Where-Object { $_.Title -eq 'Requeriment' })
    AssertEq ([bool]($reqConcl.Count -eq 1)) $true 'Read-ConclusionsJson REQ1: hi ha la conclusio "Requeriment"'
    AssertEq ([bool]($reqConcl[0].Body.Length -gt 0)) $true 'Read-ConclusionsJson REQ1: la conclusio te cos'
    AssertEq $conReq.Always.Count 2 'Read-ConclusionsJson: 2 frases ::SEMPRE::'
    $conAll = Read-ConclusionsJson $conJson ''
    AssertEq ([bool]($conAll.Selectable.Count -ge $conReq.Selectable.Count)) $true 'Read-ConclusionsJson buit -> totes les conclusions'
} else {
    Write-Host "  (omes: no hi ha 0 CONCLUSIONS.json)" -ForegroundColor Yellow
}
$terJson = Join-Path $EstructuralsDir 'TERMINI.json'
if (Test-Path -LiteralPath $terJson) {
    $terCat = Read-CatalegJson $terJson
    AssertEq $terCat.IsFixedBody $true 'Read-CatalegJson TERMINI: es cos fix'
    AssertEq ([bool]($terCat.FixedBodyLines.Count -gt 0)) $true 'Read-CatalegJson TERMINI: te cos fix'
}
$aeJson = Join-Path $EstructuralsDir 'ACT_EXTR_REQ.json'
if (Test-Path -LiteralPath $aeJson) {
    # Un sol argument: Parse-ActExtrTemplate ja no rep el Word (llegia el .docx
    # i el respatller es va treure). Se li pot passar el .json o el .docx.
    $aeBlocks = Parse-ActExtrTemplate $aeJson
    AssertEq ([bool](@($aeBlocks).Count -gt 0)) $true 'Parse-ActExtrTemplate (des del JSON): retorna blocs keyed'
    # Els records reconstruits de l'arbre comencen amb un h1 (seccio) i duen h2 keyed.
    $aeRecs = Read-ActExtrRecordsJson $aeJson
    AssertEq ([bool](@($aeRecs).Count -gt 0)) $true 'Read-ActExtrRecordsJson: retorna records'
    AssertEq ([string](@($aeRecs)[0].Style)) 'h1' 'Read-ActExtrRecordsJson: el primer record es una seccio (h1)'
    $h2recs = @($aeRecs | Where-Object { $_.Style -eq 'h2' -and $_.Text -match '^\s*\[\[[A-Z0-9_]+\]\]' })
    AssertEq ([bool]($h2recs.Count -gt 0)) $true 'Read-ActExtrRecordsJson: hi ha blocs h2 amb [[KEY]]'
}

Write-Host "`n--- EditorCatalegs.ps1: funcions pures (segments<->runs) ---"
$edR1 = _Ed_SegmentsToRuns @(@{Text='a';Bold=$false;Italic=$false}, @{Text='b';Bold=$true;Italic=$false}, @{Text='c';Bold=$true;Italic=$false})
AssertEq (_RunsToMarkup $edR1) 'a**bc**' '_Ed_SegmentsToRuns: fusiona negreta consecutiva'
$edR2 = _Ed_SegmentsToRuns @(@{Text='x';Bold=$true;Italic=$true})
AssertEq (_RunsToMarkup $edR2) '**x**' '_Ed_SegmentsToRuns: negreta+cursiva -> nomes negreta (sense solapament)'
$edR3 = _Ed_SegmentsToRuns @(@{Text='p';Bold=$false;Italic=$true})
AssertEq (_RunsToMarkup $edR3) '//p//' '_Ed_SegmentsToRuns: cursiva'
AssertEq (@(_Ed_SegmentsToRuns @()).Count) 1 '_Ed_SegmentsToRuns: buit -> un run buit'
# CosToRich/RichToCos round-trip (aplana igual).
$cosOrig = @(@{ runs=@(@{t='Text '},@{t='fort';b=$true},@{t=' i '},@{t='inclinat';i=$true}); url=$false })
$rich = _Ed_CosToRich $cosOrig
$cosBack = _Ed_RichToCos $rich
AssertEq (_JsonParaToBodyLine @($cosBack)[0]) 'Text **fort** i //inclinat//' '_Ed_CosToRich/_Ed_RichToCos: round-trip de negreta/cursiva'
# Tipus per familia i pare (vocabulari unificat).
AssertEq (@(_Ed_TipusOptions 'cataleg' '') -join ',') 'seccio' '_Ed_TipusOptions cataleg arrel -> seccio'
AssertEq (@(_Ed_TipusOptions 'cataleg' 'seccio') -join ',') 'item,subseccio,text' '_Ed_TipusOptions cataleg sota seccio'
# Dins d'una subseccio hi pot anar un TEXT FIX (n'hi ha a REQ1: l'intro de
# cada grup de les ITC de Bombers). Abans nomes s'oferia 'item' i, com que el combo del
# Tipus es bloqueja quan nomes hi ha una opcio, des de l'editor no es podia ni
# crear ni desfer una cosa que el lector si que llegeix.
AssertEq (@(_Ed_TipusOptions 'cataleg' 'subseccio') -join ',') 'item,text' '_Ed_TipusOptions cataleg sota subseccio -> item i text'
AssertEq (@(_Ed_TipusOptions 'cataleg' 'item') -join ',') 'subitem' '_Ed_TipusOptions cataleg sota item -> subitem'

# --- El peu de botons comu (_PeuPosicions / _PeuAmple, UiFinestra.ps1) --------
# Sortir a l'esquerra, avancar a la dreta; 15 de marge i 10 entre botons.
$pp = _PeuPosicions 700 @(100, 120) @(110, 130)
AssertEq (@($pp.Esquerra) -join ',') '15,125' 'Peu: els de l''esquerra, des del marge i seguits'
AssertEq (@($pp.Dreta) -join ',') '435,555' 'Peu: els de la dreta, el darrer enganxat al marge (700-15-130=555)'
$pp0 = _PeuPosicions 500 @() @(100)
AssertEq (@($pp0.Esquerra).Count) 0 'Peu: sense botons a l''esquerra, cap posicio'
AssertEq (@($pp0.Dreta) -join ',') '385' 'Peu: un sol boto a la dreta'
AssertEq (_PeuAmple 40) 100 'Peu: un text curt ("OK", "Tancar") no fa un boto esquifit'
# Seguiment (octubre 2026): Tancar | PDF i enviar, Exportar a PDF, Exportar a
# Excel en una finestra de 470: "PDF i enviar" queia sobre "Tancar".
$ppAm = [int[]]@(114, 128, 136)
$ppMin = _PeuAmpleMinim @(100) $ppAm
Assert ($ppMin -gt 470) ('Peu: els quatre botons de Seguiment no caben en 470 (' + $ppMin + ')')
$ppS = _PeuPosicions $ppMin @(100) $ppAm
Assert ([int]$ppS.Dreta[0] -ge [int]$ppS.Esquerra[0] + 100 + 20) 'Peu: amb l''amplada minima, el primer de la dreta no trepitja el de l''esquerra'
AssertEq (_PeuAmpleMinim @() @(100)) 130 'Peu: un sol boto, els dos marges'

# --- Obrir per a l'usuari des d'un ALTRE proces (Open-PerUsuari, SegonPla.ps1) --
$opF = _ObrePerUsuariOrdre 'I:\Activitats\5.- Nom, prova\informe.docx' $false 'C:\Windows'
AssertEq "$($opF.Exe)|$($opF.Args)" 'C:\Windows\System32\rundll32.exe|shell32.dll,ShellExec_RunDLL "I:\Activitats\5.- Nom, prova\informe.docx"' 'Open-PerUsuari: un fitxer, amb rundll32 (la conversa amb el Word no la fa el programa), ruta entre cometes'
$opC = _ObrePerUsuariOrdre '"I:\Informes\"' $true 'C:\Windows\'
AssertEq "$($opC.Exe)|$($opC.Args)" 'C:\Windows\explorer.exe|"I:\Informes\"' 'Open-PerUsuari: una carpeta, amb l''explorador (sense cometes dobles repetides)'
AssertEq (Open-PerUsuari '') $false 'Open-PerUsuari: res a obrir, no fa res'
# Wait-ProcesCapturat: la sortida sencera, sense ReadToEnd() al fil de les finestres.
try {
    $wpPsi = New-Object System.Diagnostics.ProcessStartInfo
    $wpPsi.FileName = (Get-Process -Id $PID).Path
    $wpPsi.Arguments = '-NoProfile -Command "Write-Output hola; [Console]::Error.WriteLine(''err''); exit 3"'
    $wpPsi.UseShellExecute = $false; $wpPsi.RedirectStandardOutput = $true; $wpPsi.RedirectStandardError = $true; $wpPsi.CreateNoWindow = $true
    $wpP = [System.Diagnostics.Process]::Start($wpPsi)
    $wpR = Wait-ProcesCapturat $wpP
    AssertEq "$(([string]$wpR.Out).Trim())|$(([string]$wpR.Err).Trim())|$($wpP.ExitCode)" 'hola|err|3' 'Wait-ProcesCapturat: sortida, errors i codi, com abans'
} catch { Assert $false ('Wait-ProcesCapturat: excepcio ' + $_.Exception.Message) }
AssertEq (_PeuAmple 150) 182 'Peu: un text llarg, el text i 16 de cada costat'
AssertEq (_PeuAmple 150 90) 90 'Peu: una amplada fixa mana'
Assert ((_TxtEnrere).EndsWith(' Enrere') -and [int][char](_TxtEnrere)[0] -eq 0x2190) 'Peu: "<- Enrere" amb la fletxa'

# --- Scroll vertical i ajust a la pantalla (_MidaFinestraDinsPantalla) --------
# El cas real: al PC de casa la pantalla es mes baixa i pantalles d'aquest
# programa (l'editor de catalegs en fa 700 de minim) surten mes altes que l'area
# de treball; els botons de baix quedaven fora i no s'hi podia arribar.

# Si hi cap, no s'hi toca res.
$scA = _MidaFinestraDinsPantalla 900 700 800 600 100 50 0 0 1920 1040
Assert (-not [bool]$scA.Cal) 'Finestra: si hi cap, no cal tocar res'

# Mes alta que l'area: s'encongeix a l'area.
$scB = _MidaFinestraDinsPantalla 900 760 800 700 0 0 0 0 1366 728
AssertEq ([string]$scB.H) '728' 'Finestra: l alcada es retalla a l area de treball'
Assert ([bool]$scB.Cal) 'Finestra: i diu que cal aplicar-ho'

# EL MinimumSize TAMBE: si no es baixa, el Windows no deixa encongir la finestra
# i el retall de l alcada no serveix de res. Es la meitat que fa que funcioni.
AssertEq ([string]$scB.MinH) '700' 'Finestra: un minim que hi cap no es toca'
AssertEq ([string]$scB.MinW) '800' 'Finestra: l amplada minima, si hi cap, no es toca'
$scB2 = _MidaFinestraDinsPantalla 900 800 800 760 0 0 0 0 1366 728
AssertEq ([string]$scB2.MinH) '728' 'Finestra: un minim MES ALT que l area baixa fins a l area'
AssertEq ([string]$scB2.H) '728' 'Finestra: i l alcada tambe'

# La finestra ha de quedar SENCERA a dins: una centrada que sobresurt per baix
# tambe sobresurt per dalt, i llavors ni la barra de titol es pot agafar.
$scC = _MidaFinestraDinsPantalla 600 500 0 0 900 600 0 0 1366 728
AssertEq ([string]$scC.Y) '228' 'Finestra: es puja perque no sobresurti per baix'
AssertEq ([string]$scC.X) '766' 'Finestra: i es corre perque no sobresurti per la dreta'
$scD = _MidaFinestraDinsPantalla 600 500 0 0 -80 -40 0 0 1366 728
AssertEq ([string]$scD.X) '0' 'Finestra: mai per sobre de la vora esquerra'
AssertEq ([string]$scD.Y) '0' 'Finestra: ni per sobre de la vora de dalt'

# Una area mes petita que el minim: la mida final no pot ser mes gran que l area.
$scE = _MidaFinestraDinsPantalla 970 700 836 700 0 0 0 0 800 600
AssertEq ([string]$scE.W) '800' 'Finestra: amplada retallada encara que el minim fos mes gran'
AssertEq ([string]$scE.H) '600' 'Finestra: alcada retallada encara que el minim fos mes gran'

# PROVA DE FONT: cap pantalla es pot quedar sense l'ajust. Les del programa
# passen totes per _NewForm; les que es fan a ma han de cridar-lo elles.
$scFitxers = @(Get-ChildItem -Recurse -Filter '*.ps1' (Split-Path -Parent $TestsDir) |
               Where-Object { $_.FullName -notmatch '[\\/]tests[\\/]' })
$scOrfes = New-Object System.Collections.ArrayList
foreach ($scF in $scFitxers) {
    $scT = Get-Content -LiteralPath $scF.FullName -Raw
    if ($scF.Name -eq 'UiComuns.ps1' -or $scF.Name -eq 'UiFinestra.ps1') { continue }
    $scN = ([regex]::Matches($scT, 'New-Object\s+System\.Windows\.Forms\.Form\b')).Count
    if ($scN -eq 0) { continue }
    $scA2 = ([regex]::Matches($scT, '_AjustaFinestraAPantalla')).Count
    if ($scA2 -lt $scN) {
        [void]$scOrfes.Add(($scF.Name + ": " + $scN + " finestres a ma, " + $scA2 + " ajustades"))
    }
}
Assert ($scOrfes.Count -eq 0) ("Finestres a ma sense ajust a la pantalla: " + ($scOrfes -join '; '))

# --- Canviar de NIVELL un node (Treure / Ficar) ------------------------------
$mvModel = @{
    familia = 'cataleg'
    intro = (New-Object System.Collections.ArrayList)
    nodes = (New-Object System.Collections.ArrayList)
}
$mvSec = @{ tipus='seccio'; titol='S'; clau=''; cos=(New-Object System.Collections.ArrayList); fills=(New-Object System.Collections.ArrayList) }
$mvSub = @{ tipus='subseccio'; titol='Sub'; clau=''; cos=(New-Object System.Collections.ArrayList); fills=(New-Object System.Collections.ArrayList) }
$mvTxt = @{ tipus='text'; titol=''; clau=''; cos=(New-Object System.Collections.ArrayList); fills=(New-Object System.Collections.ArrayList) }
$mvIt  = @{ tipus='item'; titol='I'; clau=''; cos=(New-Object System.Collections.ArrayList); fills=(New-Object System.Collections.ArrayList) }
[void]$mvModel.nodes.Add($mvSec)
[void]$mvSec.fills.Add($mvSub)
[void]$mvSub.fills.Add($mvTxt)
[void]$mvSub.fills.Add($mvIt)

$mvP = _Ed_TrobaPare $mvModel.nodes $mvTxt
Assert ($null -ne $mvP) '_Ed_TrobaPare troba un node imbricat'
AssertEq ([string]$mvP.Pare.titol) 'Sub' '_Ed_TrobaPare: el pare es la subseccio'
AssertEq ([string]$mvP.Index) '0' '_Ed_TrobaPare: la posicio dins dels germans'
AssertEq ([string](_Ed_TrobaPare $mvModel.nodes $mvSec).Pare) '' '_Ed_TrobaPare: un node d arrel no te pare'
Assert ($null -eq (_Ed_TrobaPare $mvModel.nodes @{ tipus='item' })) '_Ed_TrobaPare: un node que no hi es -> null'

AssertEq (_Ed_TipusEnMoure 'cataleg' 'seccio' 'text') 'text' '_Ed_TipusEnMoure: si el tipus val al pare nou, es queda'
AssertEq (_Ed_TipusEnMoure 'cataleg' 'item' 'text') 'subitem' '_Ed_TipusEnMoure: si no val, el primer del pare nou'

# TREURE: el text fix surt de la subseccio i queda a la seccio, just despres.
# Es EXACTAMENT el moviment que calia per posar l'article 4 de l'Ordenanca a la
# seccio Instal-lacions i que no es podia fer des de l'editor.
$mvR = _Ed_MouNivell $mvModel $mvTxt -1
Assert ([bool]$mvR.Ok) '_Ed_MouNivell treure: es pot'
AssertEq ([string]$mvSub.fills.Count) '1' '_Ed_MouNivell treure: surt de la subseccio'
AssertEq ([string]$mvSec.fills.Count) '2' '_Ed_MouNivell treure: entra a la seccio'
Assert ([object]::ReferenceEquals($mvSec.fills[1], $mvTxt)) '_Ed_MouNivell treure: queda DESPRES del pare'
AssertEq ([string]$mvTxt.tipus) 'text' '_Ed_MouNivell treure: el tipus segueix valent a la seccio'

# I torna a entrar: FICAR el posa dins del germa de sobre (la subseccio).
$mvR2 = _Ed_MouNivell $mvModel $mvTxt 1
Assert ([bool]$mvR2.Ok) '_Ed_MouNivell ficar: es pot'
AssertEq ([string]$mvSec.fills.Count) '1' '_Ed_MouNivell ficar: surt de la seccio'
AssertEq ([string]$mvSub.fills.Count) '2' '_Ed_MouNivell ficar: torna a la subseccio'

# Un node d'arrel no es pot treure mes, i el primer germa no te on ficar-se.
$mvR3 = _Ed_MouNivell $mvModel $mvSec -1
Assert (-not [bool]$mvR3.Ok) '_Ed_MouNivell: un node d arrel no es pot treure'
Assert ([string]$mvR3.Motiu -ne '') '_Ed_MouNivell: i diu per que'
$mvR4 = _Ed_MouNivell $mvModel $mvSub 1
Assert (-not [bool]$mvR4.Ok) '_Ed_MouNivell: el primer germa no te on ficar-se'
AssertEq (@(_Ed_TipusOptions 'conclusions' '') -join ',') 'seccio,sempre' '_Ed_TipusOptions conclusions arrel'
AssertEq (@(_Ed_TipusOptions 'conclusions' 'seccio') -join ',') 'item' '_Ed_TipusOptions conclusions sota seccio -> item'
AssertEq (@(_Ed_TipusOptions 'actextr' '') -join ',') 'seccio' '_Ed_TipusOptions actextr arrel -> seccio'
AssertEq (@(_Ed_TipusOptions 'actextr' 'seccio') -join ',') 'item,subitem,text,nota,etiqueta,capcalera,paragraf' '_Ed_TipusOptions actextr sota seccio'
AssertEq (_Ed_ChildTipus 'cataleg' 'seccio') 'item' '_Ed_ChildTipus cataleg seccio -> item'
AssertEq (_Ed_ChildTipus 'cataleg' 'item') 'subitem' '_Ed_ChildTipus cataleg item -> subitem'
AssertEq (_Ed_ChildTipus 'actextr' 'seccio') 'item' '_Ed_ChildTipus actextr seccio -> item'
AssertEq ([bool](_Ed_CanAddChild 'conclusions' @{tipus='seccio'})) $true '_Ed_CanAddChild conclusions seccio'
AssertEq ([bool](_Ed_CanAddChild 'conclusions' @{tipus='item'})) $false '_Ed_CanAddChild conclusions item -> no'
AssertEq ([bool](_Ed_CanAddChild 'cataleg' @{tipus='subseccio'})) $true '_Ed_CanAddChild cataleg subseccio'
AssertEq ([bool](_Ed_CanAddChild 'actextr' @{tipus='seccio'})) $true '_Ed_CanAddChild actextr seccio'
AssertEq (@(_Ed_TipusOptions 'modtrans' '') -join ',') 'seccio' '_Ed_TipusOptions modtrans arrel -> seccio'
AssertEq (@(_Ed_TipusOptions 'modtrans' 'seccio') -join ',') 'text,item' '_Ed_TipusOptions modtrans sota seccio'
AssertEq ([bool](_Ed_CanAddChild 'modtrans' @{tipus='seccio'})) $true '_Ed_CanAddChild modtrans seccio'
AssertEq ([bool](_Ed_CanAddChild 'modtrans' @{tipus='text'})) $false '_Ed_CanAddChild modtrans text -> no'
AssertEq (_Ed_ChildTipus 'modtrans' 'seccio') 'text' '_Ed_ChildTipus modtrans -> text'
# LLIC tambe hi era: sense aixo l'editor no deixava afegir fills a cap punt.
AssertEq ([bool](_Ed_CanAddChild 'llicencia' @{tipus='item'})) $true '_Ed_CanAddChild llicencia item'
AssertEq (_Ed_ChildTipus 'llicencia' 'item') 'nodisposa' '_Ed_ChildTipus llicencia item -> nodisposa'
# Etiqueta d'arbre: [tipus] titol (vocabulari nou, sense [[KEY]] ni ::CHILD::).
AssertEq (_Ed_NodeLabel @{tipus='item';titol='Incendis';clau='INCENDIS';cos=@()}) '[item] Incendis' '_Ed_NodeLabel [tipus] titol'

Write-Host "`n--- EditorCatalegs.ps1: la FITXA D'AJUDA ---"
# Qui pot tenir fitxa: nomes els REQUERIMENTS d'un cataleg. Una seccio no es
# requereix, i a les altres families la fitxa no vol dir res.
AssertEq ([bool](Test-EdAdmetAjuda 'cataleg' @{tipus='item'}))      $true  'Test-EdAdmetAjuda: un item de cataleg si'
AssertEq ([bool](Test-EdAdmetAjuda 'cataleg' @{tipus='subitem'}))   $true  'Test-EdAdmetAjuda: un subitem de cataleg si'
AssertEq ([bool](Test-EdAdmetAjuda 'cataleg' @{tipus='seccio'}))    $false 'Test-EdAdmetAjuda: una seccio no'
AssertEq ([bool](Test-EdAdmetAjuda 'cataleg' @{tipus='subseccio'})) $false 'Test-EdAdmetAjuda: una subseccio no'
AssertEq ([bool](Test-EdAdmetAjuda 'actextr' @{tipus='item'}))      $false 'Test-EdAdmetAjuda: a ACT_EXTR no'
AssertEq ([bool](Test-EdAdmetAjuda 'llicencia' @{tipus='item'}))    $false 'Test-EdAdmetAjuda: a LLIC no'
AssertEq ([bool](Test-EdAdmetAjuda 'cataleg' $null))                $false 'Test-EdAdmetAjuda: sense node, no'

$edBuida = _Ed_AjudaFromJson $null
AssertEq $edBuida.Count 7 '_Ed_AjudaFromJson: sense fitxa -> els set camps en blanc'
AssertEq ([bool](Test-EdTeAjuda $edBuida)) $false 'Test-EdTeAjuda: cinc camps en blanc -> no en te'
AssertEq (_Ed_AjudaToJson $edBuida) $null '_Ed_AjudaToJson: una fitxa buida NO s''escriu al JSON'
AssertEq (_Ed_AjudaToJson $null) $null '_Ed_AjudaToJson: $null -> $null'

$edPlena = _Ed_AjudaFromJson ([pscustomobject]@{ norma = ' Llei 20/2009, art. 71 '; criteri = 'Cada 6 anys' })
AssertEq $edPlena['norma'] ' Llei 20/2009, art. 71 ' '_Ed_AjudaFromJson: no toca el text (el retall es fa en desar)'
AssertEq ([bool](Test-EdTeAjuda $edPlena)) $true 'Test-EdTeAjuda: amb un camp omplert ja en te'
$edJson = _Ed_AjudaToJson $edPlena
AssertEq $edJson.norma 'Llei 20/2009, art. 71' '_Ed_AjudaToJson: retalla els espais dels extrems'
AssertEq $edJson.aplica '' '_Ed_AjudaToJson: escriu tots cinc camps encara que n''hi hagi de buits'
AssertEq (@($edJson.Keys) -join ',') 'norma,enllac,criteri,vigencia,aplica,competencia,revisat' '_Ed_AjudaToJson: ordre de claus fix'
# I el que es desa es el que torna a llegir el motor: aquest es el round-trip.
$tornada = Read-AjudaNode ([pscustomobject]@{ ajuda = ([pscustomobject]$edJson) })
AssertEq $tornada.Norma 'Llei 20/2009, art. 71' 'Fitxa: el que desa l''editor es el que llegeix el Pas 3'

Write-Host "`n--- EditorCatalegs.ps1: model<->JSON sense perdues (els 5 ESTRUCTURALS) ---"
foreach ($docKey in @('REQ1', 'TERMINI', '0 CONCLUSIONS', 'ACT_EXTR_REQ', 'ACT_EXTR_FAV', 'MODTRANS')) {
    $src = Join-Path $EstructuralsDir ($docKey + '.json')
    if (-not (Test-Path -LiteralPath $src)) { continue }
    $o = Get-Content -LiteralPath $src -Raw -Encoding UTF8 | ConvertFrom-Json
    $model = _Ed_JsonToModel $o
    $back = (_Ed_ModelToJson $model) | ConvertTo-Json -Depth 40
    $tmp = [System.IO.Path]::GetTempFileName()
    [System.IO.File]::WriteAllText($tmp, $back, (New-Object System.Text.UTF8Encoding($false)))
    $fam = [string]$model.familia
    if ($fam -eq 'cataleg') {
        # Des de l'OBJECTE i no de la ruta: el lector apunta a cada element de
        # quin fitxer ve (Fitxer, per a la marca IMPORTANT), i el de la copia
        # temporal es diferent sense que el contingut ho sigui.
        $da = (Read-CatalegJson (Read-JsonFile $src)) | ConvertTo-Json -Depth 40
        $db = (Read-CatalegJson (Read-JsonFile $tmp)) | ConvertTo-Json -Depth 40
    } elseif ($fam -eq 'conclusions') {
        $da = (Read-ConclusionsJson $src '') | ConvertTo-Json -Depth 40
        $db = (Read-ConclusionsJson $tmp '') | ConvertTo-Json -Depth 40
    } elseif ($fam -eq 'modtrans') {
        # El que compta es el que en surt: els paragrafs de cada informe, amb
        # observacions i sense.
        $da = @(); $db = @()
        foreach ($fx in @('mns', 'trans')) {
            foreach ($ax in @($true, $false)) {
                $da += @(_MnsParagrafs (Read-MnsCataleg $src) $fx $ax) | ForEach-Object { ($_.Tipus + '|' + (@($_.Linies) -join "`n")) }
                $db += @(_MnsParagrafs (Read-MnsCataleg $tmp) $fx $ax) | ForEach-Object { ($_.Tipus + '|' + (@($_.Linies) -join "`n")) }
            }
        }
        $da = ($da -join '###'); $db = ($db -join '###')
    } else {
        $da = (Read-ActExtrRecordsJson $src) | ConvertTo-Json -Depth 40
        $db = (Read-ActExtrRecordsJson $tmp) | ConvertTo-Json -Depth 40
    }
    Assert ($da -eq $db) "round-trip editor ${docKey}: el model del lector es identic (sense perdues)"
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
}

Write-Host "`n--- CatalegFavorits.ps1: els FAVORITS (vermell a les pantalles de tria) ---"
try {
    $impSrc = Join-Path $EstructuralsDir 'REQ1.json'
    $impDir = Join-Path ([System.IO.Path]::GetTempPath()) ('imp-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $impDir -Force | Out-Null
    $impTmp = Join-Path $impDir 'REQ1.json'
    # El REQ1.json REAL ja porta favorits de l'usuari (desembre 2026 en tenia
    # 16) i aquestes proves compten marques: es treballa sobre una copia SENSE
    # cap marca. Si no, la suite es tornava vermella cada cop que l'usuari en
    # marcava un, sense cap defecte al codi.
    $impNet = Read-JsonFile $impSrc
    $impTreu = $null
    $impTreu = { param($n)
        foreach ($k in @('favorit', 'important', 'nousat', 'perdefecte')) { if ($n.PSObject.Properties[$k]) { $n.PSObject.Properties.Remove($k) } }
        foreach ($f in @($n.fills)) { if ($null -ne $f) { & $impTreu $f } }
    }
    foreach ($n0 in @($impNet.nodes)) { if ($null -ne $n0) { & $impTreu $n0 } }
    Write-JsonFile $impTmp $impNet 40
    $impSrc = $impTmp + '.original'
    Copy-Item -LiteralPath $impTmp -Destination $impSrc

    $impCat = Read-CatalegJson $impTmp
    $impSec = @($impCat.Sections)[0]
    $impIt  = @(@($impCat.Sections) | ForEach-Object { @($_.Items) } | Where-Object { $_.Kind -eq 'item' -and @($_.Children).Count -gt 0 })[0]
    $impCh  = @($impIt.Children)[0]
    $impSub = @(@($impCat.Sections) | ForEach-Object { @($_.Items) } | Where-Object { $_.Kind -eq 'subsection' })[0]
    AssertEq ([bool](Test-ElementFavorit $impIt)) $false 'Favorits: cap punt del cataleg en porta de bon principi'
    AssertEq $impSec.Fitxer $impTmp 'Favorits: la seccio sap de quin fitxer ve'
    AssertEq (@($impSec.Cami) -join ',') '0' 'Favorits: el cami de la primera seccio es 0'
    AssertEq ([bool](Test-ElementFavorit $null)) $false 'Test-ElementFavorit: $null no peta'
    AssertEq ([bool](Test-ElementFavorit ([pscustomobject]@{ Titol = 'propi' }))) $false 'Test-ElementFavorit: un punt sense la propietat no peta'
    AssertEq (_TitolElement $impSec) ([string]$impSec.Title) '_TitolElement: una seccio es diu pel Title'
    AssertEq (_TitolElement $impIt) ([string]$impIt.Short) '_TitolElement: un punt es diu pel Short'

    # El cami porta al MATEIX node del model de l'editor (que es el que s'escriu).
    $impModel = _Ed_JsonToModel (Read-JsonFile $impTmp)
    foreach ($e in @($impSec, $impSub, $impIt, $impCh)) {
        AssertEq ([string](_CatalegNodeDeCami $impModel.nodes ([int[]]$e.Cami)).titol) (_TitolElement $e) ("_CatalegNodeDeCami troba '" + (_TitolElement $e) + "'")
    }
    AssertEq (_CatalegNodeDeCami $impModel.nodes ([int[]]@(999))) $null '_CatalegNodeDeCami: un cami que no hi cap torna $null'

    foreach ($e in @($impSec, $impSub, $impIt, $impCh)) {
        $r = Set-ElementFavorit $e $true
        AssertEq ([bool]$r.Ok) $true ("Set-ElementFavorit desa '" + (_TitolElement $e) + "'")
        AssertEq ([bool]$e.Favorit) $true 'Set-ElementFavorit: l''element en memoria tambe queda marcat'
    }
    Assert (Test-Path -LiteralPath ($impTmp + '.bak')) 'Set-CatalegMarca: deixa la copia .bak, com l''editor'
    $impDesp = Read-CatalegJson $impTmp
    $imps = @(@($impDesp.Sections) | Where-Object { $_.Favorit }).Count
    foreach ($s2 in @($impDesp.Sections)) { foreach ($e2 in @($s2.Items)) { if ($e2.Favorit) { $imps++ }; foreach ($c2 in @($e2.Children)) { if ($c2.Favorit) { $imps++ } } } }
    AssertEq $imps 4 'Favorits: en tornar a llegir el cataleg hi ha EXACTAMENT les 4 marques (seccio, subseccio, punt i sub-punt)'
    AssertEq ([bool](@($impDesp.Sections)[0].Favorit)) $true 'Favorits: la seccio surt marcada al lector'

    # La resta del cataleg, identica: la marca no toca res mes.
    $sense = { param($c) foreach ($s3 in @($c.Sections)) { $s3.Favorit = $false; foreach ($e3 in @($s3.Items)) { $e3.Favorit = $false; foreach ($c3 in @($e3.Children)) { $c3.Favorit = $false } } }; return $c }
    $jA = (& $sense (Read-CatalegJson (Read-JsonFile $impSrc))) | ConvertTo-Json -Depth 40
    $jB = (& $sense (Read-CatalegJson (Read-JsonFile $impTmp))) | ConvertTo-Json -Depth 40
    Assert ($jA -eq $jB) 'Favorits: treient les marques, el cataleg es identic a l''original'

    # L'EDITOR LES CONSERVA: desar des de l'editor no les pot esborrar.
    $impTorna = Read-CatalegJson ((_Ed_JsonDeModel (_Ed_JsonToModel (Read-JsonFile $impTmp))) | ConvertFrom-Json)
    AssertEq ([bool](@($impTorna.Sections)[0].Favorit)) $true 'Editor: desar el cataleg conserva la marca de favorit'
    $impJson = _Ed_JsonDeModel (_Ed_JsonToModel (Read-JsonFile $impTmp))
    AssertEq ([regex]::Matches($impJson, '"favorit"').Count) 4 'Editor: nomes escriu "favorit" als nodes marcats (cap "false")'

    # LA CLAU ANTIGA: el primer dia es deien "importants". Un fitxer que encara
    # la porta es llegeix igual, i en tornar-lo a desar ja surt "favorit".
    $impVell = (Get-Content -LiteralPath $impTmp -Raw -Encoding UTF8).Replace('"favorit"', '"important"')
    $impVellObj = $impVell | ConvertFrom-Json
    AssertEq ([bool](@((Read-CatalegJson $impVellObj).Sections)[0].Favorit)) $true 'Favorits: la clau antiga "important" es segueix llegint'
    $impMig = _Ed_JsonDeModel (_Ed_JsonToModel $impVellObj)
    AssertEq "$([regex]::Matches($impMig, '"favorit"').Count)|$([regex]::Matches($impMig, '"important"').Count)" '4|0' 'Favorits: l''editor reescriu la clau antiga com a "favorit"'

    # Desmarcar torna el fitxer a l'estat d'abans.
    foreach ($e in @($impSec, $impSub, $impIt, $impCh)) { [void](Set-ElementFavorit $e $false) }
    $impJson2 = Get-Content -LiteralPath $impTmp -Raw -Encoding UTF8
    AssertEq ([regex]::Matches($impJson2, '"favorit"').Count) 0 'Favorits: treure les marques no deixa cap "favorit" al fitxer'

    # NO USAT (gris) i PER DEFECTE: el mateix cami, i les dues primeres marques
    # no conviuen.
    [void](Set-ElementMarca $impIt 'Favorit' $true)
    [void](Set-ElementMarca $impIt 'NoUsat' $true)
    [void](Set-ElementMarca $impIt 'PerDefecte' $true)
    [void](Set-ElementMarca $impSub 'NoUsat' $true)
    $mk = Get-Content -LiteralPath $impTmp -Raw -Encoding UTF8
    AssertEq (@(foreach ($k in 'favorit', 'nousat', 'perdefecte') { [regex]::Matches($mk, '"' + $k + '"').Count }) -join '|') '0|2|1' 'Marques: "no l''uso mai" treu el favorit, i "per defecte" conviu amb totes'
    AssertEq "$($impIt.Favorit)|$($impIt.NoUsat)|$($impIt.PerDefecte)" 'False|True|True' 'Marques: l''element en memoria diu el mateix que el fitxer'
    $itL = @(@((Read-CatalegJson $impTmp).Sections) | ForEach-Object { @($_.Items) } | Where-Object { $_.Kind -eq 'item' -and $_.NoUsat })
    AssertEq "$($itL.Count)|$($itL[0].Short -eq $impIt.Short)|$($itL[0].PerDefecte)" '1|True|True' 'Marques: el lector les torna a llegir al punt que toca'
    AssertEq (_Ed_JsonDeModel (_Ed_JsonToModel (Read-JsonFile $impTmp))).Trim() $mk.Trim() 'Editor: desar conserva nousat i perdefecte'
    [void](Set-ElementMarca $impIt 'Favorit' $true)
    AssertEq "$($impIt.Favorit)|$($impIt.NoUsat)" 'True|False' 'Marques: fer-lo favorit treu "no l''uso mai"'
    foreach ($k in 'Favorit', 'PerDefecte') { [void](Set-ElementMarca $impIt $k $false) }
    [void](Set-ElementMarca $impSub 'NoUsat' $false)
    AssertEq (Set-ElementMarca $impIt 'Inventada' $true).Ok $false 'Set-ElementMarca: una marca que no existeix no escriu res'

    # El color: el gris s'hereta, el vermell no.
    $cap = [pscustomobject]@{ Favorit = $false; NoUsat = $false }
    $fav = [pscustomobject]@{ Favorit = $true; NoUsat = $false }
    $gri = [pscustomobject]@{ Favorit = $false; NoUsat = $true }
    AssertEq (@((_ColorMarca $cap), (_ColorMarca $fav), (_ColorMarca $gri), (_ColorMarca $cap $true), (_ColorMarca $fav $true), (_ColorMarca $null)) -join '|') '|favorit|nousat|nousat|favorit|' '_ColorMarca: gris heretat, i un favorit dins d''una seccio grisa segueix vermell'

    # EL FILTRE PER MARQUES (desembre 2026).
    $fm = { param($s) @{ Favorit = $s -match 'F'; Normal = $s -match 'N'; NoUsat = $s -match 'G' } }
    AssertEq (@('FNG', '', 'F', 'NG' | ForEach-Object { _FiltreMarquesActiu (& $fm $_) }) -join ',') 'False,False,True,True' 'Filtre: totes o cap casella es no filtrar'
    $fi = { param($n, $c = '', $fills = @(), $k = 'item') [pscustomobject]@{ Kind = $k; Short = $n; Favorit = ($c -eq 'F'); NoUsat = ($c -eq 'G'); Children = @($fills) } }
    $fs1 = [pscustomobject]@{ Title = 'S'; Favorit = $false; NoUsat = $false; Items = @((& $fi 'a'), (& $fi 'b' 'F' @((& $fi 'b1'), (& $fi 'b2' 'G'))), (& $fi 'U' '' @() 'subsection'), (& $fi 'c' 'G'), (& $fi 'V' 'F' @() 'subsection'), (& $fi 'd'), (& $fi 'e' 'G'), (& $fi 'f' '' @((& $fi 'f1' 'F')))) }
    $fv = { param($sel, $marcats = @(), $needle = '') $cs = @{}; foreach ($m in $marcats) { $cs["S::$m"] = $true }
        (@((_ArbreVisible $fs1 $needle $cs (& $fm $sel)) | Where-Object { $_.ShowMe } | ForEach-Object { $_.El.Short; @($_.ChildShows) | ForEach-Object { $_.Short } }) -join ' ') }
    AssertEq (& $fv 'FNG') 'a b b1 b2 U c V d e f f1' 'Filtre: sense filtrar, tot'
    AssertEq (& $fv 'F') 'b b1 V d f f1' 'Filtre favorits: els vermells i el que hi ha dins d''un vermell, menys els grisos'
    AssertEq (& $fv 'N') 'a b b1 V d f f1' 'Filtre normals: un favorit amb un sub-punt normal surt per no deixar-lo penjat'
    AssertEq (& $fv 'G') 'b b2 U c V e' 'Filtre no habituals'
    AssertEq (& $fv 'F' @('a', 'c')) 'a b b1 U c V d f f1' 'Filtre: el que esta marcat es veu sempre'
    AssertEq (& $fv 'F' @() 'd') 'V d' 'Filtre: s''ajunta amb el text'
    $dirV = $Script:SettingsDir
    try {
        $Script:SettingsDir = Join-Path ([System.IO.Path]::GetTempPath()) ('fm-' + [guid]::NewGuid().ToString('N')); $Script:FiltreMarques = $null
        $f0 = Get-FiltreMarques; Set-FiltreMarques $true $true $false; $Script:FiltreMarques = $null; $f1 = Get-FiltreMarques
        AssertEq "$($f0.NoUsat)|$($f1.Favorit)|$($f1.Normal)|$($f1.NoUsat)" 'True|True|True|False' 'Filtre: de sortida tot, i es recorda en tornar a obrir'
    } finally { Remove-Item -LiteralPath $Script:SettingsDir -Recurse -Force -ErrorAction SilentlyContinue; $Script:SettingsDir = $dirV; $Script:FiltreMarques = $null }
    # A tot arreu on es trien requeriments.
    foreach ($nf in 'SeleccioItems.ps1', 'LlicenciaPantalles.ps1', 'LlicenciaDb.ps1') {
        AssertEq ([regex]::Matches([System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) $nf)), 'Add-FiltreMarques \$').Count) 1 "Filtre: hi es a $nf"
    }

    # SI EL CATALEG HA CANVIAT, no es marca res: el cami podria apuntar a un altre.
    $impMal = [pscustomobject]@{ Short = 'Un titol que no hi es'; Favorit = $false; Cami = $impIt.Cami; Fitxer = $impTmp }
    $rMal = Set-ElementFavorit $impMal $true
    AssertEq ([bool]$rMal.Ok) $false 'Set-ElementFavorit: si el titol no coincideix, no escriu'
    AssertEq ([bool]$impMal.Favorit) $false 'Set-ElementFavorit: i l''element no queda marcat en memoria'
    $rSense = Set-ElementFavorit ([pscustomobject]@{ Titol = 'propi' }) $true
    AssertEq ([bool]$rSense.Ok) $false 'Set-ElementFavorit: un punt propi (sense cataleg) no es pot marcar'

    # La SECCIO i la SUBSECCIO per titol (la pantalla de documentacio de Llicencia).
    AssertEq (_TitolElement (_ContenidorDeCataleg $impCat ([string]$impSec.Title))) ([string]$impSec.Title) '_ContenidorDeCataleg: troba la seccio pel titol'
    $impSecDeSub = @(@($impCat.Sections) | Where-Object { @($_.Items) -contains $impSub })[0]
    AssertEq ([string](_ContenidorDeCataleg $impCat ([string]$impSecDeSub.Title) ([string]$impSub.Short)).Short) ([string]$impSub.Short) '_ContenidorDeCataleg: troba la subseccio'
    AssertEq (_ContenidorDeCataleg $impCat 'No hi es') $null '_ContenidorDeCataleg: una seccio que no hi es -> $null'
    AssertEq (_ContenidorDeCataleg $null 'X') $null '_ContenidorDeCataleg: sense cataleg -> $null'

    # Els punts de Llicencia que venen de REQ1 porten el seu element.
    $impIdx = _LlicIndexReq1 $impCat
    Assert ($null -ne $impIdx) 'Favorits: hi ha index de REQ1 per a Llicencia'

    # Els punts PROPIS de LLIC.json tambe es marquen, al seu fitxer. (Sobre una
    # copia, i sense dependre de quins ha triat l'usuari.)
    $llTmp = Join-Path $impDir 'LLIC.json'
    Copy-Item -LiteralPath (Join-Path $EstructuralsDir 'LLIC.json') -Destination $llTmp
    $blocD = 'DESPRES'
    foreach ($nD in @((Read-LlicCataleg $llTmp).nodes)) { if ([string]$nD.titol -match '^DESPR.S$') { $blocD = [string]$nD.titol } }
    $certifD = { @((_LlicPuntsPerBloc (Read-LlicCataleg $llTmp) $impIdx $blocD $impCat).Punts | Where-Object { [string]$_.Titol -like 'Certificat Final*' })[0] }
    $pCert = & $certifD
    $abansM = [bool]$pCert.Req1El.PerDefecte
    AssertEq (Set-ElementMarca $pCert.Req1El 'PerDefecte' (-not $abansM)).Ok $true 'Llicencia: un punt propi de LLIC es pot marcar'
    AssertEq ([bool](& $certifD).Req1El.PerDefecte) (-not $abansM) 'Llicencia: i la marca es llegeix del LLIC.json'
    # Al pas Projecte les seccions son copies filtrades: han de dur el cami.
    $secsP = @(_LlicSeccionsSenseSubseccions @($impCat.Sections) @())
    Assert ($secsP.Count -gt 0 -and @($secsP | Where-Object { $null -eq $_.PSObject.Properties['Cami'] }).Count -eq 0) 'Pas Projecte: les seccions conserven el cami (es pinten i es poden marcar)'
} catch {
    Assert $false ('CatalegFavorits: el bloc de proves ha petat: ' + $_.Exception.Message)
} finally {
    if ($impDir -and (Test-Path -LiteralPath $impDir)) { Remove-Item -LiteralPath $impDir -Recurse -Force -ErrorAction SilentlyContinue }
}

Write-Host "`n--- PdfSignar.ps1: funcions pures (rutes, decisió, arguments AutoFirma) ---"
AssertEq (_PdfPathForDoc 'C:\Inf\2026-01-02 informe.docx') 'C:\Inf\2026-01-02 informe.pdf' '_PdfPathForDoc canvia extensio a .pdf'
AssertEq (_PdfShouldConvert $false ([datetime]'2026-01-01') ([datetime]::MinValue) $false) $true '_PdfShouldConvert: PDF no existeix -> si'
AssertEq (_PdfShouldConvert $true ([datetime]'2026-02-01') ([datetime]'2026-01-01') $false) $true '_PdfShouldConvert: Word mes nou -> si'
AssertEq (_PdfShouldConvert $true ([datetime]'2026-01-01') ([datetime]'2026-02-01') $false) $false '_PdfShouldConvert: PDF al dia -> no'
AssertEq (_PdfShouldConvert $true ([datetime]'2026-01-01') ([datetime]'2026-02-01') $true) $true '_PdfShouldConvert: overwrite -> sempre si'
AssertEq (_CertFilterValue '') '' '_CertFilterValue buit -> sense filtre'
AssertEq (_CertFilterValue '  12345678Z ') 'subject.contains:12345678Z' '_CertFilterValue -> subject.contains:'
# L'ULTIM INFORME GENERAT (valor per defecte del quadre de l'eina).
$tmpGen = Join-Path ([System.IO.Path]::GetTempPath()) ('cornella-ultim-' + [Guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tmpGen -Force)
try {
    AssertEq (_UltimInformeGenerat $tmpGen) '' '_UltimInformeGenerat: carpeta buida -> cadena buida'
    $base = Get-Date '2026-07-01 09:00:00'
    $fitxers = @(
        @{ N = 'vell.docx';             T = $base }
        @{ N = 'ultim.docx';            T = $base.AddHours(3) }   # el mes nou dels Word
        @{ N = 'mitja.doc';             T = $base.AddHours(1) }
        @{ N = '~$ultim.docx';          T = $base.AddHours(9) }   # temporal del Word
        @{ N = 'mes-nou-de-tots.pdf';   T = $base.AddHours(9) }   # no es Word
        @{ N = 'notes.txt';             T = $base.AddHours(9) }
    )
    foreach ($x in $fitxers) {
        $p = Join-Path $tmpGen $x.N
        Set-Content -LiteralPath $p -Value 'x' -Encoding UTF8
        (Get-Item -LiteralPath $p).LastWriteTime = [datetime]$x.T
    }
    AssertEq ([System.IO.Path]::GetFileName((_UltimInformeGenerat $tmpGen))) 'ultim.docx' '_UltimInformeGenerat: el Word mes nou (ignora ~$, .pdf i .txt)'
    AssertEq (_UltimInformeGenerat (Join-Path $tmpGen 'no-hi-es')) '' '_UltimInformeGenerat: carpeta inexistent -> cadena buida'
    AssertEq (_UltimInformeGenerat $null) (_UltimInformeGenerat) '_UltimInformeGenerat: $null es tracta com a "sense carpeta"'
} finally {
    Remove-Item -LiteralPath $tmpGen -Recurse -Force -ErrorAction SilentlyContinue
}
$afArgs = @(_BuildAutoFirmaSignArgv 'C:\a b\in.pdf' 'C:\a b\out.pdf' 'subject.contains:X' '')
AssertEq ($afArgs[0]) 'sign' '_BuildAutoFirmaSignArgv: comenca per sign'
AssertEq ([bool]($afArgs -contains 'windows')) $true '_BuildAutoFirmaSignArgv: magatzem windows'
AssertEq ([bool]($afArgs -contains 'pades')) $true '_BuildAutoFirmaSignArgv: format pades'
AssertEq ($afArgs[[Array]::IndexOf($afArgs, '-i') + 1]) 'C:\a b\in.pdf' '_BuildAutoFirmaSignArgv: entrada com a element propi'
AssertEq ($afArgs[[Array]::IndexOf($afArgs, '-o') + 1]) 'C:\a b\out.pdf' '_BuildAutoFirmaSignArgv: sortida com a element propi'
AssertEq ($afArgs[[Array]::IndexOf($afArgs, '-filter') + 1]) 'subject.contains:X' '_BuildAutoFirmaSignArgv: filtre inclos'
AssertEq ([bool]($afArgs -contains 'SHA256withRSA')) $true '_BuildAutoFirmaSignArgv: algoritme per defecte'
$afNoFilter = @(_BuildAutoFirmaSignArgv 'in.pdf' 'out.pdf' '' 'SHA512withRSA')
AssertEq ([bool]($afNoFilter -contains '-filter')) $false '_BuildAutoFirmaSignArgv: sense filtre si no s''indica'

# COMPATIBILITAT amb els ordinadors dels altres. Comparant el CMS d'un informe
# nostre amb el d'un de signat a ma (mateix certificat!), les uniques
# diferencies eren el SubFilter i que nosaltres encastavem TOTA la cadena
# (arrel + subCA + signant) i el que funciona, nomes el signant.
# ASPECTE del caixeti. Per defecte, el que dibuixa l'AutoFirma (el mateix que
# l'eina "Utilizar un certificado" de l'Adobe): nomes se li diu ON va. El
# caixeti propi (lletra, contorn, escut) NO s'ha esborrat: es recupera posant
# $Script:CaixetiAspecte a 'propi'.
AssertEq ([string]$Script:CaixetiAspecte) 'defecte' 'CaixetiAspecte: per defecte, el de l''AutoFirma'
$casDef = @(_CaixetiCascada "Nom`nCarrec")
AssertEq $casDef.Count 2 '_CaixetiCascada: aspecte per defecte -> el de l''AutoFirma i, si queda invisible, el de text'
AssertEq ([string]$casDef[0].Mode) 'defecte' '_CaixetiCascada: el primer es el mode defecte'
AssertEq ([string]$casDef[1].Mode) 'text' '_CaixetiCascada: ...i el segon, el text d''una linia (abans de signar sense caixeti)'
AssertEq (@(_CaixetiCascada '').Count) 0 '_CaixetiCascada: sense caixeti no hi ha cap intent'
# El codi 259 (STILL_ACTIVE: el llancador de l'AutoFirma no ha esperat el Java)
# amb "ha terminado correctamente" es un exit: per haver-lo donat per fallat, la
# MNS GIA 132 (octubre 2026) es va tornar a signar sense caixeti.
AssertEq (_AutoFirmaCodiEfectiu 259 'La operacion ha terminado correctamente') 0 '_AutoFirmaCodiEfectiu: 259 + "terminado correctamente" = ha anat be'
AssertEq (_AutoFirmaCodiEfectiu 259 "algo`nLa operación ha finalizado correctamente.") 0 '_AutoFirmaCodiEfectiu: tambe "finalizado", amb accents i al mig de la sortida'
AssertEq (_AutoFirmaCodiEfectiu 259 '') 259 '_AutoFirmaCodiEfectiu: 259 sense que digui que ha acabat be, segueix sent un error'
AssertEq (_AutoFirmaCodiEfectiu 1 'La operacion ha terminado correctamente') 1 '_AutoFirmaCodiEfectiu: cap altre codi no es reinterpreta'
AssertEq (_AutoFirmaCodiEfectiu 0 '') 0 '_AutoFirmaCodiEfectiu: el 0, com sempre'
$epDef = _AutoFirmaVisibleExtraParams "Nom`nCarrec" $null 'defecte'
Assert ($epDef.Contains('signaturePage=1')) '_AutoFirmaVisibleExtraParams: el mode defecte diu ON va'
Assert (-not $epDef.Contains('layer2Text')) '_AutoFirmaVisibleExtraParams: ...i cap text nostre'
Assert (-not $epDef.Contains('signatureRubricImage')) '_AutoFirmaVisibleExtraParams: ...ni cap imatge'
AssertEq (@($epDef -split '\\n').Count) 5 '_AutoFirmaVisibleExtraParams: el mode defecte son NOMES les 5 linies de posicio'
AssertEq (_AutoFirmaVisibleExtraParams '' $null 'defecte') '' '_AutoFirmaVisibleExtraParams: sense caixeti, signatura invisible (com sempre)'
# El caixeti propi segueix sencer al fitxer: si algun dia es vol tornar, hi es.
$capPropi = $Script:CaixetiAspecte
$Script:CaixetiAspecte = 'propi'
$casPropi = @(_CaixetiCascada "Nom`nCarrec")
AssertEq $casPropi.Count 2 '_CaixetiCascada: amb ''propi'' tornen els dos intents (imatge i text)'
AssertEq ([string]$casPropi[0].Mode) 'imatge' '_CaixetiCascada: ...i el primer segueix sent la imatge'
$Script:CaixetiAspecte = $capPropi

$afCompat = @(_AutoFirmaCompatLines)
Assert ([bool]($afCompat -contains 'signatureSubFilter=adbe.pkcs7.detached')) '_AutoFirmaCompatLines: SubFilter classic, com el que valida arreu'
# El nom del parametre porta DUES ENES ("Signning") al Client @firma. Si algu
# el "corregeix", AutoFirma l'ignora en silenci i tornem a encastar la cadena.
Assert ([bool]($afCompat -contains 'includeOnlySignningCertificate=true')) '_AutoFirmaCompatLines: nomes el certificat del signant (ull: Signning, amb dues enes)'
# L'atribut ESS en la versio ANTIGA (RFC 2634): la V2 hi porta un camp 'policies'
# amb les politiques del certificat i el RFC 5035 obliga a validar la cadena
# RESTRINGIDA a aquelles politiques. Es l'unica diferencia que quedava amb la
# signatura de l'Adobe, que valida a tot arreu.
Assert ([bool]($afCompat -contains 'signingCertificateV2=false')) '_AutoFirmaCompatLines: l''atribut ESS sense el camp de politiques'
# Hi han de ser SEMPRE, tambe quan no hi ha caixeti: abans el -config nomes
# existia si hi havia caixeti i una signatura invisible no se n'hauria
# beneficiat.
$afSenseCaix = @(_BuildAutoFirmaSignArgv 'in.pdf' 'out.pdf' '' '' '')
Assert ([bool]($afSenseCaix -contains '-config')) '_BuildAutoFirmaSignArgv: hi ha -config fins i tot sense caixeti'
$cfgSense = $afSenseCaix[[Array]::IndexOf($afSenseCaix, '-config') + 1]
Assert ($cfgSense.Contains('adbe.pkcs7.detached')) '_BuildAutoFirmaSignArgv: la compatibilitat hi es sense caixeti'
Assert (-not $cfgSense.Contains('signaturePage')) '_BuildAutoFirmaSignArgv: sense caixeti no s''hi cola cap posicio'
# ...i amb caixeti, les dues coses al mateix -config, amb el separador LITERAL.
$afAmbCaix = @(_BuildAutoFirmaSignArgv 'in.pdf' 'out.pdf' '' '' "Nom`nCarrec" 'text')
$cfgAmb = $afAmbCaix[[Array]::IndexOf($afAmbCaix, '-config') + 1]
Assert ($cfgAmb.Contains('adbe.pkcs7.detached')) '_BuildAutoFirmaSignArgv: compatibilitat + caixeti al mateix -config'
Assert ($cfgAmb.Contains('signaturePage=1')) '_BuildAutoFirmaSignArgv: i la posicio del caixeti tambe'
AssertEq ([bool]($cfgAmb -like "*`n*")) $false '_BuildAutoFirmaSignArgv: cap salt de linia REAL al -config (el separador es el \n LITERAL)'
AssertEq ([bool]($afNoFilter -contains 'SHA512withRSA')) $true '_BuildAutoFirmaSignArgv: algoritme indicat'
AssertEq ([bool](@(_AutoFirmaCandidatePaths).Count -gt 0)) $true '_AutoFirmaCandidatePaths: retorna candidats'
AssertEq ([bool](@(_AutoFirmaCandidatePaths) -like '*AutoFirma.exe')) $true '_AutoFirmaCandidatePaths: apunten a AutoFirma.exe'
AssertEq ([bool]((@(_AutoFirmaCandidatePaths))[0] -is [string])) $true '_AutoFirmaCandidatePaths: elements son cadenes (no la llista sencera)'
AssertEq (_CertCommonName 'CN=NOM COGNOM - 12345678Z, OU=X, O=Y, C=ES') 'NOM COGNOM - 12345678Z' '_CertCommonName extreu el CN'
AssertEq (_CertCommonName 'sense cn') 'sense cn' '_CertCommonName sense CN -> retorna el subjecte'
AssertEq (_CertCommonName '') '' '_CertCommonName buit -> buit'
# Signatura VISIBLE (caixetí).
AssertEq (_AutoFirmaVisibleExtraParams '') '' '_AutoFirmaVisibleExtraParams buit -> buit'
$cxDef = _CaixetiAmbNom (_DefaultCaixeti) 'Nom Cognom Exemple'
Assert (-not (_DefaultCaixeti).Contains('Nom Cognom')) '_DefaultCaixeti: no porta cap nom escrit (repositori public)'
AssertEq ([bool]($cxDef -like "*Nom Cognom Exemple*")) $true '_CaixetiAmbNom: hi posa el nom'
AssertEq (_CaixetiAmbNom 'Persona Ja Desada' 'Un Altre') 'Persona Ja Desada' '_CaixetiAmbNom: un caixeti ja desat no es toca'
AssertEq (_CaixetiAmbNom (_DefaultCaixeti) '') (_DefaultCaixeti) '_CaixetiAmbNom: sense nom, tal qual'
AssertEq (_CaixetiNomDelCert 'NOM COGNOM SEGON - 12345678Z') 'Nom Cognom Segon' '_CaixetiNomDelCert: sense el DNI i en majuscula inicial'
AssertEq (_CaixetiNomDelCert 'NOM COGNOM (AUTENTICACION)') 'Nom Cognom' '_CaixetiNomDelCert: sense el que va entre parentesis'
AssertEq (_CaixetiNomDelCert '') '' '_CaixetiNomDelCert: buit'
AssertEq ([bool]($cxDef -like '*$$SIGNDATE=*')) $true '_DefaultCaixeti: conté el marcador de data'
$ep = _AutoFirmaVisibleExtraParams $cxDef
AssertEq ([bool]($ep -like '*signaturePage=1*')) $true '_AutoFirmaVisibleExtraParams: signaturePage=1'
$cxP = $Script:AutoFirmaCaixetiPos
AssertEq ([bool]($ep -like ('*signaturePositionOnPageLowerLeftX=' + [int]$cxP.LLX + '*'))) $true '_AutoFirmaVisibleExtraParams: hi va la X de la posicio configurada'
AssertEq ([bool]($ep -like ('*signaturePositionOnPageUpperRightY=' + [int]$cxP.URY + '*'))) $true '_AutoFirmaVisibleExtraParams: hi va la Y de la posicio configurada'
# ALINEACIO amb la capçalera de l'informe. Els numeros de referencia son MESURATS
# d'un informe ja generat (descomprimint el flux de contingut de la pagina 1):
#   · la imatge del logo es col·loca amb el seu dalt a y=806,52, pero porta 18 px
#     de blanc a dalt (de 199) = 6,51 pt, o sigui que la punta de l'escut es a
#     y=800,01;
#   · el requadre de la "Nota:" de l'informe va de x=85,58 a x=552,45, que es el
#     marge dret del text.
# Si algu mou el caixeti, aquestes dues proves l'obliguen a saber respecte de que
# l'esta movent.
$refEscutDalt = 800.01
# El marge dret del text NO es un numero congelat: surt de Format.ps1, que es qui
# mana en el format del document. Amb un 552,45 escrit aqui, canviar el marge de
# la plantilla hauria deixat el caixeti despenjat del text sense que ho digues
# ningu -que es exactament el que va passar en passar a 2,5 cm.
$refTextDreta = $Script:A4AmplePt - $Script:ReportFormatConfig.PageMarginRightPt
Assert ([bool]([Math]::Abs([double]$cxP.URY - $refEscutDalt) -le 1.0)) 'AutoFirmaCaixetiPos: el dalt del caixeti va alineat amb la punta de l''escut de la capcalera'
Assert ([bool]([Math]::Abs([double]$cxP.URX - $refTextDreta) -le 1.0)) 'AutoFirmaCaixetiPos: la dreta del caixeti va alineada amb el marge dret del text'

# ELS QUATRE VALORS HAN DE SER ENTERS, i aixo NO es cosmetica: AutoFirma llegeix
# signaturePositionOnPage* com a nombres ENTERS. Amb un "324.48" es queda sense
# la configuracio del caixeti i la signatura surt INVISIBLE, sense dir res ni
# donar cap codi d'error. Va passar de debo en fer que la dreta sortis del marge
# del text: el calcul donava 524,476 i el caixeti va desapareixer.
foreach ($k in @('Page', 'LLX', 'LLY', 'URX', 'URY')) {
    $v = $cxP[$k]
    Assert ([bool]([double]$v -eq [Math]::Floor([double]$v))) ('AutoFirmaCaixetiPos: ' + $k + ' es un ENTER (AutoFirma no accepta decimals)')
}
# I el que se li passa de debo tampoc pot portar cap punt decimal.
foreach ($ln in @(_AutoFirmaPosLines)) {
    $val = ([string]$ln -split '=', 2)[1]
    Assert ([bool]($val -match '^\d+$')) ('AutoFirmaPosLines: "' + $ln + '" ha de ser un enter pelat')
}
AssertEq ([int]$cxP.URX - [int]$cxP.LLX) 200 'AutoFirmaCaixetiPos: l''amplada del caixeti no ha canviat (nomes s''ha mogut)'
AssertEq ([int]$cxP.URY - [int]$cxP.LLY) 48  'AutoFirmaCaixetiPos: l''alcada del caixeti no ha canviat (nomes s''ha mogut)'
# SEPARADOR: el \n LITERAL (2 caracters), MAI un salt de linia real. Ho fa
# CommandLineLauncher.buildProperties() d'AutoFirma amb indexOf("\\n"), que en
# Java busca els caracters \ + n. Amb salts REALS no en troba cap i es queda amb
# UNA propietat (signaturePage = tota la resta) -> signa pero SENSE caixeti.
AssertEq ([bool]($ep -like '*layer2Text=*')) $true '_AutoFirmaVisibleExtraParams: hi ha layer2Text'
AssertEq ([bool]($ep -match "`n")) $false '_AutoFirmaVisibleExtraParams: cap salt de linia REAL (AutoFirma no els parteix)'
AssertEq (@($ep -split '\\n').Count) 8 '_AutoFirmaVisibleExtraParams: 8 parells separats pel \n LITERAL'
# El layer2Text ha d'anar en UNA SOLA LINIA: si hi posessim el separador, el tros
# seguent no tindria cap '=' i AutoFirma petaria amb "begin 0, end -1, length 21"
# (21 = els caracters de "Enginyer d'Activitats"). Comprovat al registre real.
$valLayer2 = (@($ep -split '\\n') | Where-Object { $_ -like 'layer2Text=*' })
AssertEq ([bool]($valLayer2 -like ('*Nom Cognom Exemple ' + [char]0x00B7 + ' Enginyer*'))) $true '_AutoFirmaVisibleExtraParams: el text va en una linia amb punt volat'
AssertEq ([bool]([string]$valLayer2 -like '*\*')) $false '_AutoFirmaVisibleExtraParams: cap barra invertida dins del layer2Text'
# Mode IMATGE: l'unica manera de tenir el caixeti de diverses linies.
$epImg = _AutoFirmaVisibleExtraParams $cxDef $ara 'imatge'
if ([string]::IsNullOrWhiteSpace($epImg)) {
    Write-Host "  (omes: mode imatge no disponible sense System.Drawing)" -ForegroundColor Yellow
} else {
    AssertEq ([bool]($epImg -like '*signatureRubricImage=*')) $true '_AutoFirmaVisibleExtraParams imatge: hi ha signatureRubricImage'
    AssertEq ([bool]($epImg -like '*layer2Text=*')) $false '_AutoFirmaVisibleExtraParams imatge: sense layer2Text (la imatge ja ho porta tot)'
    AssertEq ([bool]($epImg -like '*signaturePage=1*')) $true '_AutoFirmaVisibleExtraParams imatge: manté la posició'
    AssertEq ([bool]((_AutoFirmaArgvToText @('-config', $epImg)) -like '*<imatge base64, *')) $true '_AutoFirmaArgvToText: al registre la imatge surt resumida, no sencera'
}
# ARGV (array) : AutoFirma agafa el -config TAL QUAL (sense Base64) i el parteix
# pel \n LITERAL; per aixo va com un element propi de l'array, no enganxat.
$argvSense = @(_BuildAutoFirmaSignArgv 'C:\a b\in.pdf' 'C:\a b\out.pdf' 'subject.contains:X' '')
AssertEq ($argvSense[0]) 'sign' '_BuildAutoFirmaSignArgv: primer element sign'
AssertEq ([bool]($argvSense -contains 'C:\a b\in.pdf')) $true '_BuildAutoFirmaSignArgv: la ruta va SENSE cometes (element propi)'
# Abans aqui s'hi comprovava que sense caixeti NO hi hagues -config. Ja no val:
# les linies de COMPATIBILITAT (SubFilter classic + nomes el certificat del
# signant) hi van sempre, perque son el que fa que la firma es validi als
# ordinadors dels altres, i amb caixeti o sense fa igual.
AssertEq ([bool]($argvSense -contains '-config')) $true '_BuildAutoFirmaSignArgv: sense caixetí, el -config hi es igualment (compatibilitat)'
$valSense = [string]$argvSense[[Array]::IndexOf($argvSense, '-config') + 1]
AssertEq (@($valSense -split '\\n').Count) 3 '_BuildAutoFirmaSignArgv: sense caixetí, nomes les linies de compatibilitat'
AssertEq ([bool]($argvSense -contains 'subject.contains:X')) $true '_BuildAutoFirmaSignArgv: filtre com a element'
$argvCx = @(_BuildAutoFirmaSignArgv 'i.pdf' 'o.pdf' '' '' $cxDef)
$iCfg = [Array]::IndexOf($argvCx, '-config')
AssertEq ([bool]($iCfg -ge 0)) $true '_BuildAutoFirmaSignArgv: amb caixetí -> hi ha -config'
$valCfg = [string]$argvCx[$iCfg + 1]
AssertEq ([bool]($valCfg -like '*signaturePage=1*' -and $valCfg -like '*layer2Text=*')) $true '_BuildAutoFirmaSignArgv: el -config es el TEXT PLA dels extraParams'
AssertEq (@($valCfg -split '\\n').Count) 11 '_BuildAutoFirmaSignArgv: el -config porta 11 propietats (3 de compatibilitat + 8 del caixetí) separades pel \n LITERAL'
AssertEq ([bool]($valCfg -match "`n")) $false '_BuildAutoFirmaSignArgv: el -config no porta cap salt de linia REAL'
AssertEq ([bool]($valCfg -match '^[A-Za-z0-9+/=]+$')) $false '_BuildAutoFirmaSignArgv: el -config NO va en Base64'
AssertEq ([bool]((_AutoFirmaArgvToText $argvCx) -like '*<LF>*')) $false '_AutoFirmaArgvToText: ja no hi ha salts REALS a marcar amb <LF>'
# Caixeti INVISIBLE: codi 0 no vol dir que es vegi res.
AssertEq (_PdfTextCaixetiInvisible '/Type/XObject/Subtype/Form/BBox[0 0 0 0]/FormType 1') $true '_PdfTextCaixetiInvisible: /BBox[0 0 0 0] -> signatura invisible'
AssertEq (_PdfTextCaixetiInvisible '/Type/XObject/Subtype/Form/BBox[0 0 200 75]/FormType 1') $false '_PdfTextCaixetiInvisible: BBox amb mida -> caixeti visible'
AssertEq (_PdfTextCaixetiInvisible '') $false '_PdfTextCaixetiInvisible: text buit -> no es pot dir que sigui invisible'
# L'AutoFirma REESCRIU el PDF quan no hi ha cap signatura previa: l'aparenca
# buida queda AL PRINCIPI del fitxer, fora del tros "afegit al final". Va
# passar amb una MNS amb adjunts (octubre 2026) i el programa la va donar per
# bona. Ara es llegeix el widget de debo.
$dirPdfVis = Join-Path $TestsDir (Join-Path 'dades' 'pdf')
$pdfReescrit = Join-Path $dirPdfVis 'signat-reescrit-invisible.pdf'
$visR = Get-PdfSignaturesVisibles $pdfReescrit
AssertEq "$($visR.Signatures)|$($visR.Visibles)" '1|0' 'Get-PdfSignaturesVisibles: signatura amb /Rect[0 0 0 0] -> no es veu'
AssertEq (_PdfCaixetiEsInvisible $pdfReescrit (Get-Item -LiteralPath $pdfReescrit).Length) $true '_PdfCaixetiEsInvisible: el caixeti buit AL PRINCIPI d''un PDF reescrit es detecta'
AssertEq (_PdfCaixetiEsInvisible (Join-Path $dirPdfVis 'heretat-girat-enllac.pdf') 0) $false '_PdfCaixetiEsInvisible: una signatura amb caixeti -> visible'
AssertEq "$((Get-PdfSignaturesVisibles (Join-Path $dirPdfVis 'dues-signatures.pdf')).Visibles)" '1' 'Get-PdfSignaturesVisibles: de dues signatures, la que es veu'
# Barres invertides FINALS: dins de cometes escaparien la cometa de tancament.
AssertEq (_ArgvToCommandLine @('C:\a b\')) '"C:\a b\\"' '_ArgvToCommandLine: barra final duplicada dins de cometes'
# La data la resolem NOSALTRES: AutoFirma no ha de veure cap marcador $$...$$
# (amb ells petava amb "begin 0, end -1, length 21" i no signava).
$ara = [datetime]'2026-07-28 11:39:41'
AssertEq (_ResolveCaixetiDate 'Data: $$SIGNDATE=yyyy.MM.dd HH:mm:ss$$' $ara) 'Data: 2026.07.28 11:39:41' '_ResolveCaixetiDate: substitueix el marcador per la data'
AssertEq (_ResolveCaixetiDate 'sense marcador' $ara) 'sense marcador' '_ResolveCaixetiDate: text sense marcador no es toca'
AssertEq (_ResolveCaixetiDate 'x $$SUBJECTCN$$ y' $ara) 'x  y' '_ResolveCaixetiDate: treu els altres marcadors (AutoFirma no els paeix)'
AssertEq (_ResolveCaixetiDate '' $ara) '' '_ResolveCaixetiDate: buit -> buit'
AssertEq ([bool]((_AutoFirmaVisibleExtraParams $cxDef $ara) -like '*$$*')) $false '_AutoFirmaVisibleExtraParams: cap marcador $$ arriba a AutoFirma'
AssertEq ([bool]((_AutoFirmaVisibleExtraParams $cxDef $ara) -like '*2026.07.28 11:39:41*')) $true '_AutoFirmaVisibleExtraParams: hi surt la data ja resolta'
AssertEq (_CaixetiUnaLinia "a`nb`nc") ('a ' + [char]0x00B7 + ' b ' + [char]0x00B7 + ' c') '_CaixetiUnaLinia: ajunta les linies amb un punt volat'
AssertEq (_CaixetiUnaLinia 'nomes una') 'nomes una' '_CaixetiUnaLinia: una sola linia no canvia'
# LINIA D'ORDRES: PS 5.1 no enquota els elements de -ArgumentList; ho fem nosaltres.
# Sense aixo, "5.- Nom Cognom" arribava tallat i AutoFirma deia "El fichero de
# entrada no existe: I:\...\5.-".
$cmdEspais = _ArgvToCommandLine @('sign', '-i', 'I:\5.- Nom Cognom\a.pdf', '-store', 'windows')
AssertEq ([bool]($cmdEspais -like '*"I:\5.- Nom Cognom\a.pdf"*')) $true '_ArgvToCommandLine: enquota les rutes amb espais'
AssertEq ([bool]($cmdEspais -like 'sign -i *')) $true '_ArgvToCommandLine: els que no tenen espais van sense cometes'
AssertEq ([bool]($cmdEspais -like '*-store windows')) $true '_ArgvToCommandLine: manté l''ordre dels arguments'
$cmdCx = _ArgvToCommandLine @('-config', (_AutoFirmaVisibleExtraParams $cxDef))
AssertEq ([bool]($cmdCx -like '-config "*')) $true '_ArgvToCommandLine: el -config multilínia va entre cometes'
AssertEq ([bool]($cmdCx -like "*signaturePage=1*")) $true '_ArgvToCommandLine: el -config conserva les propietats'
# Dins de les cometes s'hi han de conservar els 8 parells, separats pel \n
# LITERAL (dos caracters). Salts de linia REALS no n'hi ha d'haver cap: AutoFirma
# no els parteix (ho comprova tambe l'asserció de mes amunt).
AssertEq (@($cmdCx -split '\\n').Count) 8 '_ArgvToCommandLine: el -config conserva els 8 parells separats pel \n LITERAL'
AssertEq (@($cmdCx -split "`n").Count) 1 '_ArgvToCommandLine: cap salt de línia REAL a la línia d''ordres'
# LIMIT de la linia d'ordres de Windows (32767). La imatge del caixeti viatja en
# base64 dins de l'ordre; si no hi cap, AutoFirma ni s'arrenca ("El nombre del
# archivo o la extension es demasiado largo"). Per aixo hi ha topalls.
AssertEq ([bool]($Script:MaxCommandLine -le 32767 -and $Script:MaxCommandLine -ge 10000)) $true 'MaxCommandLine: topall sota el limit de Windows amb marge'
AssertEq ([bool]($Script:MaxCaixetiBase64 -lt $Script:MaxCommandLine)) $true 'MaxCaixetiBase64: la imatge ha de deixar lloc per a les rutes'
# Mesurat en una ordre REAL del registre de l'usuari (rutes a la unitat de
# xarxa, filtre amb el CN sencer i les 6 propietats de posicio): tot el que no es
# la imatge ocupa 628 caracters. El marge ha de ser prou gran per a aixo amb
# folgança, i tot plegat ha de quedar sota el limit dur de Windows.
AssertEq ([bool](($Script:MaxCommandLine - $Script:MaxCaixetiBase64) -ge 1200)) $true 'MaxCaixetiBase64: hi ha d''haver marge per a la resta de l''ordre'
AssertEq ([bool]($Script:MaxCommandLine -le 32767)) $true 'MaxCommandLine: per sota del limit dur de Windows'

Write-Host "`n--- PdfSignar.ps1: aspecte del caixeti-imatge ---"
# L'ESCUT ha d'existir de debo: la signatura el dibuixa de fons i, si no hi es,
# el caixeti surt sense escut i ningu no se n'assabenta.
$cxIco = _CaixetiEscutPath
Assert ([bool]($cxIco -like '*cornella.ico')) '_CaixetiEscutPath: apunta a l''escut'
Assert (Test-Path -LiteralPath $cxIco)        '_CaixetiEscutPath: l''escut hi es de debo'
# Els intents van de MES a MENYS qualitat: el primer que hi capiga es el que
# s'usa, o sigui que si l'ordre s'inverteix sempre sortiria el pitjor.
$cxInt = @($Script:CaixetiIntents)
Assert ([bool]($cxInt.Count -ge 2)) 'CaixetiIntents: hi ha respatller si el millor no hi cap'
# NOMES JPEG. Es va provar el PNG (ocupa molt menys amb text pla) i AutoFirma el
# va rebutjar: "Se ha proporcionado una imagen de rubrica que no esta codificada
# en JPEG". El caixeti va caure al respatller de text i no va sortir la imatge.
$cxNoJpeg = @($cxInt | Where-Object { [string]$_.Format -ne 'jpeg' })
AssertEq $cxNoJpeg.Count 0 'CaixetiIntents: TOTS en JPEG (AutoFirma nomes accepta JPEG per a la rubrica)'
$cxSenseQ = @($cxInt | Where-Object { $null -eq $_.Qualitat })
AssertEq $cxSenseQ.Count 0 'CaixetiIntents: cada intent JPEG diu la seva qualitat'
$cxOk = $true
for ($i = 1; $i -lt $cxInt.Count; $i++) {
    # Dins del mateix format, l'escala ha d'anar baixant.
    if ([string]$cxInt[$i].Format -eq [string]$cxInt[$i - 1].Format -and
        [int]$cxInt[$i].Escala -gt [int]$cxInt[$i - 1].Escala) { $cxOk = $false }
}
Assert $cxOk 'CaixetiIntents: ordenats de mes a menys resolucio'

# --- Lectura del .ico de l'escut -----------------------------------------------
# El .ico es un CONTENIDOR amb diverses mides a dins i el de l'Ajuntament les
# porta TOTES en PNG. El .NET, amb icones aixi, no les descomprimeix be amb
# Icon.ToBitmap() i l'escut sortia BUIT al caixeti, sense dir-ho ningu. Per aixo
# ens llegim la taula del .ico i n'agafem el PNG que toca.
$icoRaw = [System.IO.File]::ReadAllBytes((_CaixetiEscutPath))
$fr128 = _IcoTriaFrame $icoRaw 128
Assert ($null -ne $fr128)        '_IcoTriaFrame: llegeix el .ico de l''escut'
AssertEq ([int]$fr128.Amplada) 128 '_IcoTriaFrame: demanant-ne 128 dona la de 128'
Assert ([bool]$fr128.EsPng)      '_IcoTriaFrame: les imatges del nostre .ico son PNG (per aixo peta Icon.ToBitmap)'
# Els bytes triats han de ser un PNG de debo (signatura de 8 bytes).
$sig = @(0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A)
$okSig = $true
for ($i = 0; $i -lt 8; $i++) { if ($icoRaw[[int]$fr128.Offset + $i] -ne $sig[$i]) { $okSig = $false } }
Assert $okSig '_IcoTriaFrame: l''offset apunta al principi d''un PNG'
Assert ([bool](([int]$fr128.Offset + [int]$fr128.Mida) -le $icoRaw.Length)) '_IcoTriaFrame: el tros cau dins del fitxer'
# La mes petita que ja sigui prou gran (no la mes gran de totes: no cal
# arrossegar 256x256 per a un escut de 130 px).
AssertEq ([int](_IcoTriaFrame $icoRaw 40).Amplada)  48  '_IcoTriaFrame: agafa la mes petita que hi arribi'
AssertEq ([int](_IcoTriaFrame $icoRaw 64).Amplada)  64  '_IcoTriaFrame: mida exacta'
AssertEq ([int](_IcoTriaFrame $icoRaw 200).Amplada) 256 '_IcoTriaFrame: si en cal una de gran, la gran'
AssertEq ([int](_IcoTriaFrame $icoRaw 9999).Amplada) 256 '_IcoTriaFrame: si cap no hi arriba, la mes gran de totes'
Assert ($null -eq (_IcoTriaFrame $null 32))                   '_IcoTriaFrame: $null -> $null'
Assert ($null -eq (_IcoTriaFrame ([byte[]]@(1, 2, 3)) 32))     '_IcoTriaFrame: massa curt -> $null'
Assert ($null -eq (_IcoTriaFrame ([byte[]](@(0) * 40)) 32))    '_IcoTriaFrame: no es un .ico -> $null'
# El requadre ha de ser prou alt per a les linies del caixeti (si no, la lletra
# sortiria minuscula) i prou baix per no menjar-se la capcalera de l'informe.
$cxPos = $Script:AutoFirmaCaixetiPos
$cxAlt = [int]$cxPos.URY - [int]$cxPos.LLY
$cxNLin = @((_DefaultCaixeti) -split "`n").Count
Assert ([bool](($cxAlt / $cxNLin) -ge 9))  'AutoFirmaCaixetiPos: hi caben les linies amb una mida llegible'
Assert ([bool](($cxAlt / $cxNLin) -le 16)) 'AutoFirmaCaixetiPos: sense espai buit de sobres entre linies'
Assert ([bool]([int]$cxPos.URY -le 842))   'AutoFirmaCaixetiPos: no se surt de la pagina A4'
Assert ([bool]([int]$cxPos.URX -le 595))   'AutoFirmaCaixetiPos: no se surt per la dreta'
AssertEq ([bool]($Script:CaixetiEstil.FactorLletra -gt 0.6)) $true 'CaixetiEstil: la lletra omple la linia (menys espai entre files)'
AssertEq ([bool]($Script:CaixetiEstil.EscutOpacitat -gt 0 -and $Script:CaixetiEstil.EscutOpacitat -lt 1)) $true 'CaixetiEstil: l''escut es de FONS (ni invisible ni opac)'
$argvLlarg = @('sign', '-i', 'a.pdf', '-config', ('x=' + ('A' * 40000)))
AssertEq ([bool]((_ArgvToCommandLine $argvLlarg).Length -gt $Script:MaxCommandLine)) $true '_ArgvToCommandLine: es pot mesurar si una ordre no hi cabria'

# ARREL DE LES PROVES DE RUTES. El programa nomes corre a Windows i munta rutes
# de Windows amb Join-Path / [System.IO.Path], pero totes dues coses depenen de
# la plataforma: Join-Path RESOL LA UNITAT (fora de Windows, 'C:\...' peta amb
# "A drive with the name 'C' does not exist") i [System.IO.Path] no reconeix la
# '\' com a separador en un Linux. Per poder executar la suite a totes dues
# bandes, aquestes proves fan servir una arrel valida a la plataforma on corren i
# comparen amb el separador d'aquella plataforma: el que es comprova es la
# LOGICA (quin nom de carpeta, quin nivell), que es el que ha de ser correcte.
$tstSep   = [string][System.IO.Path]::DirectorySeparatorChar
$tstEstr  = if ($env:OS -eq 'Windows_NT') { 'C:\E' }      else { '/tmp/E' }
$tstVist  = if ($env:OS -eq 'Windows_NT') { 'C:\L\vistes' } else { '/tmp/L/vistes' }
$tstClone = if ($env:OS -eq 'Windows_NT') { 'C:\clone' }  else { '/tmp/clone' }

Write-Host "`n--- VistaWord.ps1: vistes en Word dels catalegs (des dels JSON) ---"
AssertEq (_VistaWordPathFor ($tstEstr + $tstSep + 'REQ1.json') $tstVist) ($tstVist + $tstSep + 'REQ1.docx') "_VistaWordPathFor: mateix nom, .docx, a la carpeta de vistes"
AssertEq (_VistaWordPathFor ($tstEstr + $tstSep + '0 CONCLUSIONS.json') $tstVist) ($tstVist + $tstSep + '0 CONCLUSIONS.docx') '_VistaWordPathFor: respecta els espais del nom'
AssertEq ([bool](_VistaEsProtegit ($tstEstr + $tstSep + '0 CAPCALERA.json'))) $true '_VistaEsProtegit: 0 CAPCALERA no es toca mai'
AssertEq ([bool](_VistaEsProtegit ($tstEstr + $tstSep + 'REQ1.json'))) $false '_VistaEsProtegit: la resta si'
Assert (-not (_VistaEsProtegit 'C:\x\LLIC.json')) '_VistaEsProtegit: LLIC SI que te vista (_VistaLlicencia: els punts resolts contra REQ1 i el que hi afegeix cada bloc)'

Write-Host "`n--- Activitats.ps1: _ClassificacioText (linia de la capcalera de Llicencia) ---"
AssertEq (_ClassificacioText 'II' '12.25')  ('Llei 20/2009; Annex II; Ep' + [char]0x00ED + 'graf 12.25') '_ClassificacioText: annex + apartat'
AssertEq (_ClassificacioText 'III' '')      'Llei 20/2009; Annex III' '_ClassificacioText: nomes annex'
AssertEq (_ClassificacioText '' '')         '' '_ClassificacioText: sense dades -> buit (no s''inventa res)'
AssertEq (_ClassificacioText '  ' '  ')     '' '_ClassificacioText: nomes espais -> buit'
# Si a l'Excel ja hi diu "Annex II" o "Epigraf x", no s'ha de repetir la paraula.
AssertEq (_ClassificacioText 'Annex II' '12.25') ('Llei 20/2009; Annex II; Ep' + [char]0x00ED + 'graf 12.25') '_ClassificacioText: no repeteix "Annex"'
AssertEq (_ClassificacioText 'II' ('Ep' + [char]0x00ED + 'graf 3.1')) ('Llei 20/2009; Annex II; Ep' + [char]0x00ED + 'graf 3.1') '_ClassificacioText: no repeteix "Epigraf"'

Write-Host "`n--- Document.ps1: blocs de 0 CAPCALERA.docx ---"
AssertEq (_CapMarcador '[[CAP:ACT_EXTR]]') 'ACT_EXTR' '_CapMarcador: reconeix el marcador'
AssertEq (_CapMarcador '  [[CAP:LLIC]]  ') 'LLIC'     '_CapMarcador: amb espais al voltant'
AssertEq (_CapMarcador 'ID GIA: 1234')     ''         '_CapMarcador: un paragraf normal no ho es'
AssertEq (_CapMarcador '')                 ''         '_CapMarcador: buit'
AssertEq (_CapMarcador '[[CAP:]]')         ''         '_CapMarcador: sense nom no val'
# La plantilla ha de portar els tres blocs: generic (REQ1/TERMINI), ACT_EXTR i
# LLIC. Es mira al .docx de debo, que es l'unica plantilla de Word que queda.
$capPath = Join-Path $EstructuralsDir '0 CAPCALERA.docx'
if (Test-Path -LiteralPath $capPath) {
    $capTxt = _ReadDocxPartText $capPath 'word/document.xml'
    # INTEGRITAT del .docx, ABANS de mirar-ne el contingut. Aixo va passar de
    # debo: una cirurgia feta amb un serialitzador d'XML (ElementTree) va
    # reescriure document.xml deixant 3 espais de noms dels 19, inventant-se
    # prefixos 'ns0:' i perdent el mc:Ignorable. Word deia "El archivo parece
    # estar corrompido" i NO ES PODIA GENERAR CAP INFORME -de cap tipus, no
    # nomes Llicencia-, perque tots parteixen d'aquesta capcalera.
    # Regla: aquesta plantilla es toca amb edicions de TEXT sobre el XML, mai
    # reserialitzant-lo.
    Assert ($capTxt.Contains('mc:Ignorable')) '0 CAPCALERA.docx: conserva el mc:Ignorable (si no, Word el dona per corrupte)'
    Assert (-not ($capTxt -match 'ns\d+:')) '0 CAPCALERA.docx: cap prefix d''espai de noms inventat (ns0:, ns1:...)'
    Assert ($capTxt.Contains('standalone="yes"')) '0 CAPCALERA.docx: conserva la declaracio XML original'
    $capNs = ([regex]::Matches($capTxt.Substring(0, [Math]::Min(2000, $capTxt.Length)), 'xmlns:')).Count
    Assert ($capNs -ge 15) ('0 CAPCALERA.docx: hi ha tots els espais de noms (' + $capNs + ', n''hi ha d''haver 19)')
    # Amb .Contains() i NO amb -like: en un patro de -like, '[[CAP:LLIC]' es una
    # CLASSE DE CARACTERS, o sigui que '*[[CAP:LLIC]]*' li dona per bo qualsevol
    # text que porti un dels caracters '[ C A P : L I' seguit d'un ']'. Amb
    # aquest .docx encertava de casualitat (no hi ha cap ']'), pero una prova que
    # nomes funciona per casualitat no protegeix res.
    Assert ($capTxt.Contains('[[CAP:ACT_EXTR]]')) '0 CAPCALERA.docx: hi ha el bloc ACT_EXTR'
    # UNA SOLA CAPCALERA per a tot menys ACT_EXTR (desembre 2026, l'usuari: "la
    # capcalera normal i la de llicencia passen a ser la mateixa"). El bloc
    # [[CAP:LLIC]] era identic al generic: dues copies acaben divergint.
    Assert (-not $capTxt.Contains('[[CAP:LLIC]]')) '0 CAPCALERA.docx: ja no hi ha el bloc LLIC (es el generic)'
    # LA CLASSIFICACIO A TOTS DOS BLOCS (desembre 2026, l'usuari: "a partir
    # d'ara tambe es pot posar la classificacio a tots els altres informes").
    # Abans era NOMES de Llicencia i aqui es vigilava que no sortis als REQ1.
    AssertEq ([regex]::Matches($capTxt, 'CLASSIFICACIO').Count) 2 '0 CAPCALERA.docx: la classificacio, una vegada a cada bloc'

    # A partir d'aqui, sobre el text DESCODIFICAT dels paragrafs: al XML cru el
    # marcador surt escapat ('&lt;&lt;CLASSIFICACIO&gt;&gt;') i buscar-hi
    # '<<CLASSIFICACIO>>' no trobaria mai res.
    $capDoc = _LoadDocxXml $capPath
    $capBloc = ''
    $capLinies = @{ '' = (New-Object System.Collections.ArrayList) }
    foreach ($p in $capDoc.Body.SelectNodes('.//w:p', $capDoc.Ns)) {
        $t = ([string](_ParagraphTextXml $p $capDoc.Ns)).Trim()
        $marca = _CapMarcador $t
        if (-not [string]::IsNullOrWhiteSpace($marca)) {
            $capBloc = $marca
            if (-not $capLinies.ContainsKey($marca)) { $capLinies[$marca] = New-Object System.Collections.ArrayList }
            continue
        }
        if ($t.Length -gt 0) { [void]$capLinies[$capBloc].Add($t) }
    }
    Assert ([bool](@($capLinies['']) | Where-Object { $_.Contains('<<CLASSIFICACIO>>') })) '0 CAPCALERA.docx: el bloc generic porta la classificacio'
    Assert ([bool](@($capLinies['ACT_EXTR']) | Where-Object { $_.Contains('<<CLASSIFICACIO>>') })) '0 CAPCALERA.docx: el bloc ACT_EXTR porta la classificacio'
    # CAP PLANTILLA ESCRIU EL MUNICIPI: el posa _AdrecaAmbMunicipi a totes les
    # capcaleres. Si una plantilla el portes escrit (com feia ACT_EXTR), amb una
    # adreca de l'Excel sortiria dues vegades.
    foreach ($bloc in @('', 'ACT_EXTR')) {
        $lAdr = @(@($capLinies[$bloc]) | Where-Object { $_.Contains('<<ADRECA>>') })
        AssertEq $lAdr.Count 1 ('0 CAPCALERA.docx [' + $bloc + ']: una linia d''adreca')
        Assert (-not ([string]$lAdr[0]).ToLower().Contains('cornell')) ('0 CAPCALERA.docx [' + $bloc + ']: l''adreca no porta el municipi escrit')
    }

    # Cap ETIQUETA SENSE MARCADOR. Una linia com "Classificacio:" sense cap
    # <<...>> al darrere nomes pot sortir BUIDA a l'informe, i es exactament el
    # que hi havia al bloc generic: sortia una "Classificacio:" en blanc a tots
    # els REQ1 i TERMINI. Aixo ho enxampa vingui d'on vingui.
    $capBuides = New-Object System.Collections.ArrayList
    foreach ($bloc in $capLinies.Keys) {
        foreach ($t in @($capLinies[$bloc])) {
            if (([string]$t).Length -ge 2 -and ([string]$t).EndsWith(':')) { [void]$capBuides.Add($t) }
        }
    }
    AssertEq $capBuides.Count 0 ('0 CAPCALERA.docx: cap etiqueta sense marcador (' + ($capBuides -join ' | ') + ')')
    # LA CLASSIFICACIO NO VA EN NEGRETA. A la resta de linies de la capcalera
    # l'etiqueta es en negreta i el VALOR no; el bloc [[CAP:LLIC]] es va escriure
    # amb tot en un sol run bold, i "Llei 20/2009; Annex III..." sortia en
    # negreta a l'informe. El valor ha de tenir el seu propi run, sense <w:b/>.
    $paraCl = @([regex]::Matches($capTxt, '<w:p[ >].*?</w:p>', 'Singleline') |
                Where-Object { $_.Value -match 'Classificaci' })
    AssertEq $paraCl.Count 2 '0 CAPCALERA.docx: hi ha els dos paragrafs de la classificacio'
    foreach ($pc in $paraCl) {
        $runCl = @([regex]::Matches($pc.Value, '<w:r[ >].*?</w:r>', 'Singleline') |
                   Where-Object { $_.Value -match 'CLASSIFICACIO' })
        AssertEq $runCl.Count 1 '0 CAPCALERA.docx: el marcador de la classificacio va en un run propi'
        Assert (-not ($runCl[0].Value -match '<w:b/>')) '0 CAPCALERA.docx: ...i aquell run NO va en negreta'
        Assert ([bool]($pc.Value -match 'Classificaci[^<]*</w:t>')) '0 CAPCALERA.docx: l''etiqueta "Classificacio:" va a part'
    }
    # Un sol _GoBack: en copiar el paragraf de la classificacio de Llicencia als
    # altres blocs, el marcador del Word s'hi hauria duplicat amb el mateix id.
    Assert ([regex]::Matches($capTxt, 'w:name="_GoBack"').Count -le 1) '0 CAPCALERA.docx: cap marcador de Word duplicat'
}

# "Planols" sortia partit en TRES caselles (Pl / a / nols): dins d'un @(...) la
# coma lliga MES FORT que el '+'. Ja esta avisat a CLAUDE.md i hi vam caure
# igualment; per aixo la llista es una funcio PURA i es pot COMPTAR.
# LA MATEIXA TRAMPA, EN ARGUMENTS D'UNA CRIDA, i a TOT el codi de suport/.
#
#   _AddBrandHeader $form 'X' 'refer' + [char]0x00E8 + 'ncia' 56
#
# PowerShell NO concatena: passa 'refer', '+', 'e', '+', 'ncia' i 56 com a
# arguments SOLTS, o sigui que el 56 (l'alcada) acaba en un altre parametre i
# la crida peta amb "no se puede convertir el valor '+' al tipo System.Int32".
# Va passar de debo al boto "Omplir..." de Llicencia.
#
# La deteccio la fa EL PROPI PARSER i no te falsos positius: un argument que
# sigui LITERALMENT '+' nomes pot venir d'una concatenacio sense parentesis.
$plusSolts = New-Object System.Collections.ArrayList
Get-ChildItem -Recurse -Filter *.ps1 (Split-Path -Parent $TestsDir) | ForEach-Object {
    $fitxer = $_
    $arbre = [System.Management.Automation.Language.Parser]::ParseFile($fitxer.FullName, [ref]$null, [ref]$null)
    foreach ($cmd in $arbre.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        foreach ($el in $cmd.CommandElements) {
            if ($el -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $el.Value -eq '+') {
                [void]$plusSolts.Add(($fitxer.Name + ':' + $el.Extent.StartLineNumber))
                break
            }
        }
    }
}
AssertEq $plusSolts.Count 0 ("cap concatenacio sense parentesis en arguments d'una crida (" + ($plusSolts -join ', ') + ')')

# UNA CLOSURE QUE ES CRIDA A SI MATEIXA, i a TOT el codi de suport/.
#
#   $pinta = { ... & $pinta $idx ... }.GetNewClosure()
#
# .GetNewClosure() copia el VALOR de les variables EN EL MOMENT de crear el
# scriptblock, i en aquell moment $pinta encara val $null. En cridar-la peta
# amb "l'expressio que segueix a & ... no es un nom d'ordre ni un scriptblock"
# (un dialeg gris de .NET, sense fitxer ni linia). Va passar de debo a la
# pantalla de documentacio de Llicencia, en triar "Es disposa del document".
#
# La variant SILENCIOSA es encara pitjor: $cerca = $null; ... { $cerca.Text
# }.GetNewClosure() ... $cerca = _AddSearchBox ... -> la closure es queda amb
# $null, $null.Text no peta, i el cercador simplement NO FILTRA MAI.
#
# SOLUCIO: un hashtable de funcions ($fn = @{}; $fn.Pinta = { ... & $fn.Pinta
# ... }.GetNewClosure()), que es captura per REFERENCIA i es resol en cridar-lo.
# Un scriptblock SENSE .GetNewClosure() no te el problema (resol en temps
# d'execucio), o sigui que nomes es miren els que la fan servir.
$closuresRecursives = New-Object System.Collections.ArrayList
Get-ChildItem -Recurse -Filter *.ps1 (Split-Path -Parent $TestsDir) | ForEach-Object {
    $fitxer = $_
    $arbre = [System.Management.Automation.Language.Parser]::ParseFile($fitxer.FullName, [ref]$null, [ref]$null)
    foreach ($asg in $arbre.FindAll({ param($x) $x -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
        $esq = $asg.Left -as [System.Management.Automation.Language.VariableExpressionAst]
        if ($null -eq $esq) { continue }
        $nom = $esq.VariablePath.UserPath
        $tancades = $asg.Right.FindAll({ param($x)
            $x -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
            ([string]$x.Member.Value -eq 'GetNewClosure') }, $true)
        foreach ($c in $tancades) {
            $trobat = $false
            foreach ($v in $c.Expression.FindAll({ param($x) $x -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                if ($v.VariablePath.UserPath -eq $nom) { $trobat = $true; break }
            }
            if ($trobat) {
                [void]$closuresRecursives.Add(($fitxer.Name + ':' + $asg.Extent.StartLineNumber + ' ($' + $nom + ')'))
                break
            }
        }
    }
}
AssertEq $closuresRecursives.Count 0 ("cap .GetNewClosure() es refereix a la variable que s'hi assigna (" + ($closuresRecursives -join ', ') + ')')

# LA SEGONA CARA DE LA MATEIXA TRAMPA: UNA CLOSURE DINS D'UNA ALTRA.
#
# .GetNewClosure() copia NOMES els LOCALS del context que la crida. Una closure
# creada A DINS d'una altra es queda, doncs, amb els locals d'aquella invocacio
# -parametres i variables que s'hi assignen- i PERD tot el que venia del modul
# de la closure de fora:
#
#   $fn = @{}; $fora = 'x'
#   $fn.Pinta = { param($idx)
#       $local = 'l'
#       $inner = { "$local $idx $fora $fn" }.GetNewClosure()   # <- $fora i $fn: NULL
#   }.GetNewClosure()
#
# Va passar al handler dels radios de la pantalla de documentacio: $fn hi
# arribava buit i "& $fn.Pinta" petava en triar "Es disposa del document".
# El detector de mes amunt (una closure que es refereix a SI MATEIXA) no el veu.
#
# S'exclouen les automatiques i les de $Script:/$Global:/$env:, que si que es
# resolen en temps d'execucio.
$Global:_autoTancades = @('_','null','true','false','args','this','PSItem','input','error',
                          'matches','host','PSScriptRoot','PSCommandPath','MyInvocation',
                          'LASTEXITCODE','sender','e','ev','s','o')
function _LocalsDeScriptBlock($sb) {
    $set = New-Object System.Collections.Generic.HashSet[string] ([StringComparer]::OrdinalIgnoreCase)
    if ($sb.ParamBlock) {
        foreach ($p in $sb.ParamBlock.Parameters) { [void]$set.Add($p.Name.VariablePath.UserPath) }
    }
    foreach ($a in $sb.FindAll({ param($x) $x -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
        $l = $a.Left -as [System.Management.Automation.Language.VariableExpressionAst]
        if ($l) { [void]$set.Add($l.VariablePath.UserPath) }
    }
    foreach ($f in $sb.FindAll({ param($x) $x -is [System.Management.Automation.Language.ForEachStatementAst] }, $true)) {
        [void]$set.Add($f.Variable.VariablePath.UserPath)
    }
    # Amb la coma: si no, PowerShell ENUMERA el HashSet i el retorn es una
    # cadena (o $null si es buit), i despres .Contains() peta.
    return ,$set
}
$closuresImbricades = New-Object System.Collections.ArrayList
Get-ChildItem -Recurse -Filter *.ps1 (Split-Path -Parent $TestsDir) | ForEach-Object {
    $fitxer = $_
    $arbre = [System.Management.Automation.Language.Parser]::ParseFile($fitxer.FullName, [ref]$null, [ref]$null)
    $esTancada = { param($x)
        $x -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
        ([string]$x.Member.Value -eq 'GetNewClosure') }
    foreach ($fora in $arbre.FindAll($esTancada, $true)) {
        $sbFora = $fora.Expression -as [System.Management.Automation.Language.ScriptBlockExpressionAst]
        if ($null -eq $sbFora) { continue }
        $localsFora = _LocalsDeScriptBlock $sbFora.ScriptBlock
        foreach ($dins in $sbFora.ScriptBlock.FindAll($esTancada, $true)) {
            $sbDins = $dins.Expression -as [System.Management.Automation.Language.ScriptBlockExpressionAst]
            if ($null -eq $sbDins) { continue }
            $localsDins = _LocalsDeScriptBlock $sbDins.ScriptBlock
            $perdudes = @()
            foreach ($v in $sbDins.ScriptBlock.FindAll({ param($x) $x -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                $n = $v.VariablePath.UserPath
                if ($v.VariablePath.IsGlobal -or $v.VariablePath.IsScript -or $n -like 'env:*') { continue }
                if ($Global:_autoTancades -contains $n) { continue }
                if ($localsDins.Contains($n) -or $localsFora.Contains($n)) { continue }
                if ($perdudes -notcontains $n) { $perdudes += $n }
            }
            if ($perdudes.Count -gt 0) {
                [void]$closuresImbricades.Add(($fitxer.Name + ':' + $dins.Extent.StartLineNumber +
                                               ' ($' + ($perdudes -join ', $') + ')'))
            }
        }
    }
}
AssertEq $closuresImbricades.Count 0 ('cap closure imbricada depen del que ve de fora (' + ($closuresImbricades -join ', ') + ')')

# UN EMOJI ASTRAL AMB [char]: EL PROGRAMA NO S'OBRE.
#
#   Icon = [string][char]0x1F5C2 + [char]0xFE0F
#
# [char] es de 16 bits (max 0xFFFF) i 0x1F5C2 (128450) NO hi cap: PowerShell
# peta amb "no se puede convertir el valor 128450 al tipo System.Char". Va
# passar al xip "Dades" del menu, i com que aquell codi construeix la PRIMERA
# pantalla, el programa no arrencava gens.
#
# La manera bona ja era al fitxer dues linies mes amunt:
#   [System.Char]::ConvertFromUtf32(0x1F5C2)
#
# PER QUE CAL LA PROVA: Select-Mode es WinForms i les proves no el criden mai,
# o sigui que aixo no ho enxampa cap prova de comportament. El parser, en canvi,
# ho veu sense executar res i sense falsos positius: un [char] amb una constant
# mes gran que 0xFFFF no pot ser correcte MAI.
$charsForaDeRang = New-Object System.Collections.ArrayList
Get-ChildItem -Recurse -Filter *.ps1 (Split-Path -Parent $TestsDir) | ForEach-Object {
    $fitxer = $_
    $arbre = [System.Management.Automation.Language.Parser]::ParseFile($fitxer.FullName, [ref]$null, [ref]$null)
    foreach ($cast in $arbre.FindAll({ param($x) $x -is [System.Management.Automation.Language.ConvertExpressionAst] }, $true)) {
        $tipus = [string]$cast.Type.TypeName.FullName
        if ($tipus -notin @('char', 'System.Char')) { continue }
        $const = $cast.Child -as [System.Management.Automation.Language.ConstantExpressionAst]
        if ($null -eq $const) { continue }
        $n = 0
        if (-not [int]::TryParse([string]$const.Value, [ref]$n)) { continue }
        if ($n -gt 0xFFFF) {
            [void]$charsForaDeRang.Add(($fitxer.Name + ':' + $cast.Extent.StartLineNumber + ' ' + $cast.Extent.Text))
        }
    }
}
AssertEq $charsForaDeRang.Count 0 ("cap [char] amb un codi mes gran que 0xFFFF -fes servir [System.Char]::ConvertFromUtf32- (" + ($charsForaDeRang -join ', ') + ')')

# EL DESPATXADOR DEL MENU HA D'APUNTAR A FUNCIONS QUE EXISTEIXIN.
#
# El 'switch' de Main (Wizard.ps1) reparteix cada rajola del menu cap a la seva
# funcio. Si algu la reanomena -o l'afegeix al switch abans d'escriure-la-, el
# programa arrenca igual i nomes peta EN CLICAR aquella rajola. Cap prova de
# comportament ho veu: totes aquestes funcions obren finestres.
#
# Aqui es treuen del PROPI switch (AST) els noms d'ordre que invoca i es
# comprova que tots es resolen amb el motor ja carregat.
$accionsSenseFuncio = New-Object System.Collections.ArrayList
$wizardPath = Join-Path (Split-Path -Parent $TestsDir) 'Wizard.ps1'
if (Test-Path -LiteralPath $wizardPath) {
    $astW = [System.Management.Automation.Language.Parser]::ParseFile($wizardPath, [ref]$null, [ref]$null)
    $mainFn = $astW.Find({ param($x)
        $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq 'Main' }, $true)
    Assert ($null -ne $mainFn) 'Wizard.ps1: hi ha la funcio Main'
    $sw = $mainFn.Find({ param($x) $x -is [System.Management.Automation.Language.SwitchStatementAst] }, $true)
    Assert ($null -ne $sw) 'Main: hi ha el switch del despatxador'
    foreach ($cmd in $sw.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $nom = [string]$cmd.GetCommandName()
        if ([string]::IsNullOrWhiteSpace($nom)) { continue }
        # Nomes ens interessen les funcions del programa (Verb-Nom).
        if ($nom -notmatch '^[A-Za-z]+-[A-Za-z]') { continue }
        if (-not (Get-Command $nom -ErrorAction SilentlyContinue)) {
            [void]$accionsSenseFuncio.Add($nom)
        }
    }
}
AssertEq $accionsSenseFuncio.Count 0 ('el despatxador del menu apunta a funcions que no existeixen (' + ($accionsSenseFuncio -join ', ') + ')')

$docsLl = @(_LlicDocsSignats)
AssertEq $docsLl.Count 3 '_LlicDocsSignats: TRES documents (no cinc: la coma dins d''un @() parteix el text)'
AssertEq $docsLl[1] ('Pl' + [char]0x00E0 + 'nols') '_LlicDocsSignats: Planols, sencer'
# I cap element pot ser un tros solt d'una paraula.
Assert (-not (@($docsLl) | Where-Object { $_.Length -le 2 })) '_LlicDocsSignats: cap element trencat'

# Les DADES de cada document ("Es disposa (Id Firmadoc: ...; Expedient: ...)").
# Els XXX del Word de l'usuari son forats: al cataleg han de ser [CAMP: ...].
$txtSi = @('Es disposa de l''informe (Id Firmadoc: [CAMP: Id Firmadoc]; Expedient: [CAMP: Expedient])')
$campsSi = @(_LlicCampsDelText $txtSi)
AssertEq $campsSi.Count 2 '_LlicCampsDelText: troba els dos camps'
AssertEq $campsSi[0] 'Id Firmadoc' '_LlicCampsDelText: el primer'
AssertEq $campsSi[1] 'Expedient'   '_LlicCampsDelText: el segon'
AssertEq (@(_LlicCampsDelText @('sense cap camp')).Count) 0 '_LlicCampsDelText: sense camps, cap'
AssertEq (@(_LlicCampsDelText @()).Count) 0 '_LlicCampsDelText: sense text, cap'
# El mateix camp repetit compta un cop (surt una sola casella al dialeg).
AssertEq (@(_LlicCampsDelText @('[CAMP: A] i [CAMP: A]')).Count) 1 '_LlicCampsDelText: el mateix camp, una vegada'
$resolt = @(_LlicAplicaCamps $txtSi @{ 'Id Firmadoc' = '2024/123'; 'Expedient' = 'E-9' })
Assert ($resolt[0].Contains('Id Firmadoc: 2024/123')) '_LlicAplicaCamps: hi posa el valor'
Assert ($resolt[0].Contains('Expedient: E-9')) '_LlicAplicaCamps: i el segon'
Assert (-not ($resolt[0] -match '\[CAMP:')) '_LlicAplicaCamps: no queda cap marcador al text'
# Un camp sense valor no deixa el marcador a la vista: queda buit.
$buit = @(_LlicAplicaCamps $txtSi @{})
Assert (-not ($buit[0] -match '\[CAMP:')) '_LlicAplicaCamps: sense valor, el marcador desapareix igualment'
# La clau amb que es recorda cada punt en tornar ENRERE.
AssertEq (_LlicClauPunt ([pscustomobject]@{ Clau='S::T'; Titol='X' })) 'S::T' '_LlicClauPunt: la clau de REQ1 si en te'
AssertEq (_LlicClauPunt ([pscustomobject]@{ Clau=''; Titol='Propi' })) '#Propi' '_LlicClauPunt: i el titol si es un punt propi'

# Al CATALEG real: cap "Es disposa" pot quedar amb XXX (seria un forat que
# l'usuari no pot omplir des del programa).
$llicPathX = Join-Path $EstructuralsDir 'LLIC.json'
if (Test-Path -LiteralPath $llicPathX) {
    $llicTxt = Get-Content -LiteralPath $llicPathX -Raw -Encoding UTF8
    Assert (-not $llicTxt.Contains('XXX')) 'LLIC.json: cap XXX (els forats son camps [CAMP: ...])'
    # ...i cada "Es disposa" ha de demanar com a minim l'Id Firmadoc.
    $llicJ = $llicTxt | ConvertFrom-Json
    $senseId = New-Object System.Collections.ArrayList
    foreach ($sx in @($llicJ.nodes)) {
        foreach ($itx in @($sx.fills)) {
            foreach ($fx in @($itx.fills)) {
                if ([string]$fx.tipus -ne 'sidisposa') { continue }
                $tx = -join (@($fx.cos) | ForEach-Object { @($_.runs) | ForEach-Object { [string]$_.t } })
                if ($tx -notmatch '\[CAMP:') { [void]$senseId.Add([string]$itx.titol) }
            }
        }
    }
    AssertEq $senseId.Count 0 ("LLIC.json: tot 'Es disposa' demana dades (" + ($senseId -join ', ') + ')')
}

# La pantalla de tria de documentacio de LLICENCIA va quedar MORTA: cap boto
# responia. La causa: _StyleListGrid fa Dock='Fill' (pensat per a graelles dins
# d'un panell) i la graella, posada directament al formulari, ocupava TOTA la
# finestra i tapava els botons. Prova de FONT: despres de l'estil, el Dock s'ha
# de desfer i la posicio s'ha de fixar DESPRES (abans, l'estil la trepitjava).
$srcLlic = _SrcLlicencia
# La pantalla de documentacio ja NO es una graella: es llista + detall, com
# Select-Items, per poder omplir els camps INLINE (i per aixo tampoc pot
# tornar a passar que el Dock='Fill' de _StyleListGrid tapi els botons).
Assert (-not $srcLlic.Contains('_StyleListGrid')) 'Llicencia: la pantalla ja no es una graella (llista + detall, com REQ1)'
Assert ($srcLlic.Contains('_RenderRichInto')) 'Llicencia: els camps es pinten amb la MATEIXA funcio que REQ1'
Assert (-not $srcLlic.Contains('DataGridViewButtonColumn')) 'Llicencia: fora el boto "Omplir..."'
# I el Word, DIFERIT: al pas 3 nomes cal el JSON; si s'arrenca alla, la tria de
# punts triga i un usuari que tira enrere deixa un Word obert per res.
# Ara hi ha DOS camins que generen (l'informe llarg i els dos curts), o sigui
# que la prova mira que CADA arrencada del Word vagi seguida d'un Build-...
$iPas3 = $srcLlic.IndexOf('# Aqui nomes cal REQ1')
Assert ($iPas3 -ge 0) 'Llicencia: el pas 3 nomes llegeix el JSON'
$nWord = 0
$posW = $srcLlic.IndexOf('$word = New-WordApp')
while ($posW -ge 0) {
    $nWord++
    $tros = $srcLlic.Substring($posW, [Math]::Min(1200, $srcLlic.Length - $posW))
    Assert ($tros.Contains('Build-')) 'Llicencia: el Word s''arrenca DIFERIT (al pas de generar, no abans)'
    $posW = $srcLlic.IndexOf('$word = New-WordApp', $posW + 1)
}
Assert ($nWord -ge 2) 'Llicencia: els dos camins de generacio arrenquen el Word'

Write-Host "`n--- ComprovaActualitzacio.ps1: l'avis d'actualitzacio en obrir el menu ---"
AssertEq (_ArgsFetchActualitzacio 'X:\Generador informes\') '-C "X:\Generador informes" -c maintenance.auto=false -c gc.auto=0 fetch --quiet origin main' 'Actualitzacio: el fetch va entre cometes (espais) i sense el manteniment del git'
$avTxt1 = _TextAvisActualitzacio @('Favorits al mobil')
Assert ($avTxt1.Contains('(1 canvi nou)') -and $avTxt1.Contains('  - Favorits al mobil')) 'Actualitzacio: amb 1 canvi es diu en singular i se''n veu el titol'
$avTxt8 = _TextAvisActualitzacio @(1..8 | ForEach-Object { "canvi $_" })
Assert ($avTxt8.Contains('(8 canvis nous)') -and $avTxt8.Contains('canvi 6') -and -not $avTxt8.Contains('canvi 7') -and $avTxt8.Contains('... i 2 m' + [char]0x00E9 + 's')) 'Actualitzacio: amb molts canvis se''n llisten 6 i la resta es compta'
Assert ($avTxt8.Contains('Vols actualitzar ara?')) 'Actualitzacio: pregunta si s''actualitza ara'
AssertEq (Test-ComprovacioActualitzacio) $null 'Actualitzacio: sense cap fetch engegat no hi ha res a dir'

$avGit = Get-Command git -ErrorAction SilentlyContinue
if ($null -eq $avGit) { Write-Host '  (sense git: no es prova el fetch de debo)' } else {
$avDir = Join-Path ([System.IO.Path]::GetTempPath()) ('act-' + [guid]::NewGuid().ToString('N'))
try {
    New-Item -ItemType Directory -Path $avDir -Force | Out-Null
    $avRemot = Join-Path $avDir 'remot.git'; $avPc = Join-Path $avDir 'pc amb espais'; $avAltre = Join-Path $avDir 'altre'
    & git -c init.defaultBranch=main init -q --bare $avRemot 2>$null
    & git -c init.defaultBranch=main init -q $avAltre 2>$null
    $avCfg = @('-c', 'user.name=t', '-c', 'user.email=t@t', '-c', 'commit.gpgsign=false')
    & git -C $avAltre @avCfg commit -q --allow-empty -m 'inicial' 2>$null
    & git -C $avAltre push -q $avRemot HEAD:main 2>$null
    & git clone -q $avRemot $avPc 2>$null
    $esperaFetch = {
        $t = [DateTime]::Now.AddSeconds(30)
        do { $r = Test-ComprovacioActualitzacio; if ($null -ne $r) { return ,$r }; Start-Sleep -Milliseconds 100 } while ([DateTime]::Now -lt $t)
        return $null
    }
    # Al dia: no hi ha res nou.
    Request-ComprovacioActualitzacio
    Start-ComprovacioActualitzacio $avPc
    $avR = & $esperaFetch
    Assert ($null -ne $avR -and @($avR).Count -eq 0) 'Actualitzacio: un clone al dia no te res pendent'
    # Sense demanar-ho de nou (tornar al menu despres d'una eina) NO es torna a mirar.
    Start-ComprovacioActualitzacio $avPc
    AssertEq (Test-ComprovacioActualitzacio) $null 'Actualitzacio: nomes es mira quan s''ha demanat (en obrir, o en tornar de la safata)'
    # Dos canvis nous a GitHub.
    & git -C $avAltre @avCfg commit -q --allow-empty -m 'Primer canvi' 2>$null
    & git -C $avAltre @avCfg commit -q --allow-empty -m 'Segon canvi' 2>$null
    & git -C $avAltre push -q $avRemot HEAD:main 2>$null
    Request-ComprovacioActualitzacio
    Start-ComprovacioActualitzacio $avPc
    $avR = & $esperaFetch
    AssertEq (@($avR) -join '|') 'Segon canvi|Primer canvi' 'Actualitzacio: el fetch en segon pla troba els 2 canvis nous (el mes nou primer)'
    AssertEq (Test-ComprovacioActualitzacio) $null 'Actualitzacio: el resultat es dona UN sol cop'
    # Sense xarxa (el remot no hi es): silenci, no un error.
    & git -C $avPc remote set-url origin (Join-Path $avDir 'no-hi-es.git') 2>$null
    Request-ComprovacioActualitzacio
    Start-ComprovacioActualitzacio $avPc
    $avR = & $esperaFetch
    Assert ($null -ne $avR -and @($avR).Count -eq 0) 'Actualitzacio: si el fetch falla (sense xarxa) no es diu res'
} finally {
    Remove-Item -LiteralPath $avDir -Recurse -Force -ErrorAction SilentlyContinue
}
}

Write-Host "`n--- AvisAbansAuto.ps1: l'avis abans d'un automatisme (la base del GIA al dia?) ---"
$avS0 = [pscustomobject]@{}
AssertEq "$(Get-AvisAbansAuto 'seguimentgia' $avS0)|$(Get-AvisAbansAuto 'excelerrors' $avS0)|$(Get-AvisAbansAuto 'copiarinformes' $avS0)" 'True|True|False' 'avis per defecte: Seguiment i Excel Errors si, la resta no'
$avS1 = [pscustomobject]@{ AvisAbansAuto = [pscustomobject]@{ seguimentgia = $false; planol = $true }; AvisAbansMinuts = 12 }
AssertEq "$(Get-AvisAbansAuto 'seguimentgia' $avS1)|$(Get-AvisAbansAuto 'planol' $avS1)|$(Get-AvisAbansAuto 'excelerrors' $avS1)" 'False|True|True' 'avis: el de Configuracio mana; el que no hi es, el per defecte'
AssertEq "$(Get-AvisAbansMinuts $avS0)|$(Get-AvisAbansMinuts $avS1)|$(Get-AvisAbansMinuts ([pscustomobject]@{ AvisAbansMinuts = 9999 }))" '5|12|240' 'avis: 5 minuts per defecte, el de Configuracio, i amb sostre'
# LA PORTA: marcat, no es llanca fins que la base es la del dia.
$avAra = [datetime]'2026-12-14T13:05:00'; $avVella = [datetime]'2026-12-13'
$avLl = @{ N = 0 }
$avLlanca = { $avLl.N++; $true }
Clear-AvisAbansPendents; $Script:AvisAbans.Propera = [datetime]::MinValue
AssertEq "$(Invoke-AutoConfirmat 'excelerrors' $avLlanca $avS0 $avAra $avVella)|$($avLl.N)|$(@($Script:AvisAbans.Pendents.Keys) -join ',')" 'False|0|excelerrors' 'base d''ahir: no es llanca, queda pendent'
$avBaix = $Script:AvisAbansBaixar; $avB = @{ N = 0 }; $Script:AvisAbansBaixar = { $avB.N++ }
Resolve-AvisAbans 'si' $avAra 5
AssertEq "$($avLl.N)|$($avB.N)|$($Script:AvisAbans.Propera.ToString('HH:mm'))" '0|0|13:10' 'cap resposta no el llanca amb la base vella; es torna a avisar al cap dels minuts'
Resolve-AvisAbans 'baixar' $avAra 5
AssertEq "$($avLl.N)|$($avB.N)" '0|1' '"Baixar-la jo": obre la baixada, i encara no llanca res'
$Script:AvisAbansBaixar = $avBaix
$avPropera = $Script:AvisAbans.Propera
Show-AvisAbansSiCal $avAra.AddMinutes(2)
AssertEq $Script:AvisAbans.Propera $avPropera '...i abans d''hora no avisa (ni obre res)'
Clear-AvisAbansPendents
AssertEq "$(Invoke-AutoConfirmat 'excelerrors' $avLlanca $avS0 $avAra.AddMinutes(1) $avAra.Date)|$($avLl.N)|$($Script:AvisAbans.Pendents.Count)" 'True|1|0' 'arriba la base d''avui: es llanca sol, sense esperar l''avis seguent'
AssertEq "$(Invoke-AutoConfirmat 'excelerrors' $avLlanca $avS0 $avAra.AddDays(1) $avAra.Date)|$($avLl.N)" 'False|1' 'l''endema, la d''avui ja no val'
AssertEq "$(Invoke-AutoConfirmat 'copiarinformes' $avLlanca $avS0 $avAra $avVella)|$($avLl.N)" 'True|2' 'sense marcar: es llanca com sempre'
Clear-AvisAbansPendents; $Script:AvisAbans.Propera = [datetime]::MinValue
# ELS RECORDATORIS (la tasca del Windows): no envien i ho deixen apuntat.
$recO = @{}; foreach ($n in 'Test-AutoFaltaBase', '_RecTascaActiva', 'Start-RecordatorisAuto', '_RecAutoStatePath') { $recO[$n] = (Get-Item "function:$n").ScriptBlock }
$recP = Join-Path ([System.IO.Path]::GetTempPath()) ('rec-' + [guid]::NewGuid().ToString('N') + '.json')
$recX = @{ Falta = $true; N = 0; Tasca = $true }
try {
    ${function:_RecAutoStatePath} = { $recP }
    ${function:Test-AutoFaltaBase} = { $recX.Falta }
    ${function:_RecTascaActiva} = { $recX.Tasca }
    ${function:Start-RecordatorisAuto} = { $recX.N++; $true }
    AssertEq "$(Invoke-RecordatorisSiEsperen)|$($recX.N)" 'False|0' 'recordatoris: si la tasca no ha deixat res, el rellotge no els llanca'
    AssertEq "$(Test-RecordatorisEsperaBase)|$(Invoke-RecordatorisSiEsperen)|$($recX.N)|$(@($Script:AvisAbans.Pendents.Keys) -join ',')" 'True|False|0|recordatoris' 'recordatoris: falta la base, la tasca no envia i el programa avisa'
    $recX.Falta = $false
    AssertEq "$(Invoke-RecordatorisSiEsperen)|$($recX.N)" 'True|1' 'recordatoris: amb la base, es llancen'
    AssertEq "$(Test-RecordatorisEsperaBase)|$(Invoke-RecordatorisSiEsperen)|$($recX.N)" 'False|False|1' '...una vegada'
    $recX.Falta = $true; [void](Test-RecordatorisEsperaBase); $recX.Falta = $false; $recX.Tasca = $false
    AssertEq "$(Invoke-RecordatorisSiEsperen)|$($recX.N)|$((_RecAutoEstat)['espera_base'])" 'False|1|' 'recordatoris: si s''han posat en manual, no s''envien'
} finally {
    foreach ($n in $recO.Keys) { Set-Item "function:$n" $recO[$n] }
    Remove-Item -LiteralPath $recP -Force -ErrorAction SilentlyContinue; Clear-AvisAbansPendents
}
$recAutoSrc = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $TestsDir) 'RecordatorisAuto.ps1'))
Assert ($recAutoSrc -match '(?s)if \(Test-RecordatorisEsperaBase\) \{.*?exit 0.*?Invoke-RecordatorisTanda') 'RecordatorisAuto: mira la base ABANS d''enviar'
# EL TEXT: la data de l'ultima base (l'usuari: "que em digui la data").
$avTxt = _AvisAbansText @('Seguiment', 'Excel Errors') @{ Nom = 'ExportacioActivitats_20261209.xls'; Data = [datetime]'2026-12-09' } $avAra
Assert ($avTxt.Contains('Seguiment') -and $avTxt.Contains('Excel Errors') -and $avTxt.Contains('09/12/2026 (fa 5 dies)') -and $avTxt.Contains('ExportacioActivitats_20261209.xls')) 'el text: els dos automatismes, i la data de l''ultima base i fa quants dies'
Assert ((_AvisAbansText @('Seguiment') @{ Nom = 'x'; Data = [datetime]'2026-12-14' } $avAra).Contains('(avui)') -and (_AvisAbansText @('Seguiment') $null $avAra).Contains('No trobo cap Excel')) 'el text: avui, i sense cap Excel ho diu'
$Script:AvisAbans.Obert = $true
AssertEq "$(Start-AvisAbansVolta)" 'False' 'amb la pregunta oberta, el rellotge no fa la volta'
$Script:AvisAbans.Obert = $false
$Script:AvisAbans.Pendents['x'] = @{}
AssertEq "$(Start-AvisAbansVolta)|$($Script:AvisAbans.Pendents.Count)" 'True|0' 'a cada volta, els pendents es tornen a omplir des de zero'

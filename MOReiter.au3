#Region ;**** Directives created by AutoIt3Wrapper_GUI ****
#AutoIt3Wrapper_Icon=MOReiter.ico
#AutoIt3Wrapper_Outfile=MOReiter.exe
#EndRegion ;**** Directives created by AutoIt3Wrapper_GUI ****
; MOReiter - Tastenkuerzel fuer Medical Office. Copyright (C) 2026 Gerald Schade
; Freie Software unter der GNU General Public License, Version 3 oder spaeter (s. LICENSE); ohne jede Gewaehrleistung.
; Quelle: https://github.com/libelle17/MOReiter
; Kompilieren mit Icon: Aut2exe.exe /in MOReiter.au3 /out MOReiter.exe /icon MOReiter.ico
; MOReiter: waehlt in Medical Office den Reiter "Kartei", "Krankenblatt", "ePA" oder "ePAAbr" per Mausklick
; Aufruf:  MOReiter.exe Kartei | Krankenblatt | ePA | ePAAbr  -> einmal klicken und beenden (z.B. aus VB6 per Shell)
;          MOReiter.exe LetztePatienten | Menue  -> Pfeil neben der Patientensuche bzw. drei Striche links oben
;          MOReiter.exe Unten                    -> Liste im Container Karteikarte aktivieren
;          MOReiter.exe Filter n                 -> Kartei und dort den n-ten Filter waehlen
;          MOReiter.exe Diagnose n               -> in der Diagnoseerfassung die n-te Kurzwahl rechts anklicken
;          MOReiter.exe Wechsel                  -> Kartei, bzw. Krankenblatt, wenn Kartei schon aktiv ist
;          MOReiter.exe ePAWechsel               -> ePA, bzw. ePAAbr, wenn ePA schon aktiv ist
;          MOReiter.exe                          -> bleibt resident mit Hotkeys:
;            Strg+Alt+K        Kartei, ist Kartei schon aktiv: Krankenblatt
;            Strg+Alt+L        Krankenblatt
;            Strg+Alt+P        ePA, ist ePA schon aktiv: ePAAbr
;            Strg+Alt+U        ("unten") die Liste im Container Karteikarte aktivieren (Fokus hinein), notfalls
;                              vorher zum Krankenblatt wechseln; [Karteikarte] Art=Klick klickt statt dessen
;                              in die markierte (sonst oberste) Zeile
;            Strg+Alt+T        aus jedem Programm: Termine des Patienten zeigen, solange Strg+Alt+T gehalten
;                              wird (Medical Office nach vorn, F6, Alt+T; beim Loslassen F6 und zurueck ins
;                              vorige Fenster)
;            Strg+Alt+F1       bildschirmfuellende Hilfe (Text aus MOReiter-Hilfe.txt, in die exe eingebettet),
;                              Esc oder nochmals Strg+Alt+F1 schliesst sie (MO-Hilfe weiter mit Strg+F1)
;            Strg+Alt+D        Explorer mit dem Dokumentenordner des Patienten (p:\dok\<Pat_id>), in jedem
;                              Fenster von Medical Office (sonst nur der Auftrag im Krankenblatt), auch in der
;                              Tagesuebersicht mit dem Patienten der markierten Zeile
;            Strg+Alt+Z        Liste der zuletzt geoeffneten Patienten (Pfeil rechts neben der Patientensuche)
;            Strg+Alt+Leertaste  Hauptmenue (drei Striche links oben)
;            Strg+Alt+H        in der markierten Zeile der Krankenblatt-Liste den hellblauen Pfeil nach
;                              oben anklicken (in die ePA hochladen), im folgenden Fenster "Hochladen" druecken
;                              und einen danach erscheinenden Leistungsdialog mit "Uebernehmen" bestaetigen
;            Strg+Alt+A        nur in der MO-Tagesuebersicht bei "Offene To-Dos": markierte Zeile als
;                              erledigt abhaken und die nachrueckende Zeile markieren
;            Strg+Umsch+G      ([Aufrufe] Strg+Umsch+G=Datum) Karteikarte: fragt ein Datum ab, blaettert zur
;                              ersten Zeile ab diesem Tag (Datumsspalte per Texterkennung) und klickt sie an
;                              (13.12.26: zuerst schnell ueber das Suchfeld: Filter TT.MM.JJ, Zeile des Tages markieren,
;                              Filter mit dem Kreuz leeren; [Karteikarte] Filter=0 schaltet das ab)
;            Strg+Umsch+F      ([Aufrufe] Strg+Umsch+F=Typ) Karteikarte: fragt ein Typ-Kuerzel ab und springt zum
;                              naechstaelteren Eintrag dieses Typs (Datenbank, Spalte "Typ" per Texterkennung)
;            Strg+P, Strg+Umsch+P, Strg+A, Strg+I, Strg+O (alle [Aufrufe] mit {pat} oder Portal:) auch in der Tagesuebersicht, mit
;                              dem Patienten der markierten Zeile (aus der Statuszeile unten links)
;                              (16.12.26: Strg+I im Filter Diagnosen der Karteikarte mit markierter Zeile geht an Medical
;                              Office, inaktiviert dort die Diagnose; [Filter] StrgIDurch=)
;            Strg+Ue           ([Aufrufe] Strg+Ue=...Dateilese.exe vonmo {pat}) Einzeluebertrag des Patienten von
;                              Medical Office (medoff) nach quelle; meldet, wenn Dateilese damit fertig ist
;            Strg+Alt+Umsch+A  in der Tagesuebersicht: Maus auf die Spalte "Bereich" halten und druecken
;            Alt+Pfeil hoch/runter  nur in der MO-Tagesuebersicht: in der Bereichsauswahl links den Eintrag
;                              ueber bzw. unter dem gelb umrandeten anklicken (vom obersten zum untersten
;                              und umgekehrt, der Trennstrich wird uebersprungen), danach rechts die oberste
;                              Zeile der Liste (Alt darf fuer mehrere Schritte gehalten bleiben)
;            Alt+O             in der MO-Tagesuebersicht: Knopf "Offene To-Dos" druecken
;            Alt+1 ... Alt+0   13.12.26: in einer Tabelle (LibreOffice Calc/Excel), deren Fenstertitel [Beispiele] Titel=
;                              (Vorgabe "Rechtschreibung") enthaelt: 1. ... 10. Beispiel der Zeile in Medical Office zeigen.
;                              Beispiele = Zellen "<Pat_id> TT.MM.JJJJ" (von links gezaehlt); MOReiter kopiert die Zeile
;                              (Umsch+Leertaste, Strg+C), oeffnet den Patienten (oeffnemo:), waehlt die Kartei und
;                              filtert die Karteikarte nach dem Wort der ersten Spalte, markiert die Zeile vom Datum und
;                              leert den Filter wieder (sonst wie Strg+Umsch+G)
;            Alt+G             ("gehe zu") im Hauptfenster von Medical Office: Cursor in das Suchfeld oben in der
;                              Kopfleiste, alter Inhalt markiert; Patientennummer, Geburtsdatum oder Name tippen,
;                              Enter (schneller als F4 "Patient auswaehlen")
;            Strg+Alt+Umsch+K  Kalibrieren: Maus auf Reiter "Kartei" halten und druecken
;            Strg+Alt+Umsch+L  Kalibrieren: Maus auf Reiter "Krankenblatt" halten und druecken
;            Strg+Alt+Umsch+P  Kalibrieren: Maus auf Reiter "ePA" halten und druecken
;            Strg+Alt+Umsch+A  Kalibrieren: Maus auf Reiter "ePAAbr" halten und druecken
;            Strg+Alt+ ^ 1 2 3 4 5 6 7 8 9 0 sz Akut F2 .. F12
;                              Kartei (Reiter in [Filter] Reiter=) und dort der 1., 2., ... 24. Filter
;                              links ("Alle Eintraege", "Dateien", "RR Gewicht", ...)
;            Strg+Alt+Umsch+ dieselbe Taste  Kalibrieren: Maus auf diesen Filter halten und druecken;
;                              beim 1. Filter (^) wird die Position gemerkt, bei den anderen der Zeilenabstand
;            Strg+Alt+ ^ 1 2 ... F12 in der Diagnoseerfassung: stattdessen die 1., 2., ... 24. Diagnose-
;                              Kurzwahl rechts (erst die linke Spalte von oben nach unten, dann die naechste;
;                              [Diagnosen] Reihenfolge=Zeilen zaehlt zeilenweise); ohne Kalibrieren, die
;                              Knoepfe werden bei jedem Druck am Bildschirm gesucht
;            Strg+Alt+S        in der Diagnoseerfassung (1. und 2. Stufe): Diagnosesuche (fehlertolerant in eigenen
;                              Diagnosetexten, Alphabet und ICD-10-GM, MOReiter-Diagnosesuche.ps1), traegt ueber die
;                              2. Stufe ein; oeffnet sich auch von selbst, wenn die Suche der 1. Stufe nach Enter
;                              nichts findet ([Diagnosesuche] Automatisch=0 schaltet das ab)
;            Strg+Alt halten und auf dem Ziffernblock eine Nummer tippen (bis 3 Stellen, mit und ohne
;                              NumLock): beim Loslassen von Strg bzw. Alt wird der Filter bzw. in der
;                              Diagnoseerfassung die Kurzwahl mit dieser Nummer gewaehlt, auch jenseits von 24;
;                              gezaehlt ab 0 wie die Tasten ^ 1 2 ..., so dass Ziffernblock 1-9 dasselbe waehlt
;                              wie die Tasten 1-9 (0 = ^, 10 = Taste 0, 11 = sz, 12 = Akut, 13 = F2 ...)
;            ohne Ziffernblock: Strg+Alt halten und mehrere Ziffern der oberen Reihe tippen, z.B. 1 7:
;                              in der Kartei wird sofort Filter 1 gewaehlt und mit der 7 dann Filter 17
;                              (wie Ziffernblock 17); in der Diagnoseerfassung wird erst beim Loslassen
;                              gewaehlt, damit nicht nebenbei Kurzwahl 1 angeklickt wird (eine einzelne 0
;                              bleibt dort die Taste 0, also Nr. 10). Die Folge endet mit dem Loslassen
;                              von Strg oder Alt, nach 3 Ziffern oder nach [Allgemein] FolgeZeit ms Pause
;            Strg+Alt zweimal kurz antippen ([Allgemein] DoppelEinblendung=700 ms, 0 = aus): dieselben Schildchen
;                              ohne Halten, bis EinblendungDauer=5000 ms um sind, eine Taste kommt oder ein anderes
;                              Fenster vorn ist (ueber RemotePC kommt das Halten nicht an, Strg wird nach ~150 ms los)
;            Strg+Alt eine halbe Sekunde halten ([Allgemein] Einblendung=ms, 0 = nie): bis Strg oder
;                              Alt losgelassen wird, stehen gelbe Schildchen an allen Stellen im aktiven
;                              Fenster, auf die eine Taste gerade wirken wuerde:
;                              Hauptfenster: K, L, P an den Reitern (K bzw. P an dem, zu dem gewechselt
;                              wuerde), U an der Karteikarte, darunter "Gehe zu:" Strg+Umsch+G bei Datum und "Suchen:"
;                              Strg+Umsch+F bei Typ, am rechten Rand Strg+Alt+T und M, dann die externen Aufrufe aus
;                              [Aufrufe], Strg+Alt+D und Strg+Umsch+T, ausser erkennbar nicht wirksamen (Aufrufe im Eingabefeld,
;                              Programm fehlt, Portal ohne Url=, Dokumentenordner fehlt),
;                              Z am Pfeil neben der Patientensuche, Leer am Menueknopf, H am
;                              Hochladen-Pfeil der markierten Zeile, an den Filtern der Kartei die
;                              Ziffernblock-Nummer und dahinter die direkte Taste, wenn sie anders heisst
;                              (z.B. "0 ^", "5", "11 sz"); Diagnoseerfassung: ebenso an den Kurzwahlen;
;                              Tagesuebersicht: A in der markierten Zeile, Alt+Pfeil an den Bereichen,
;                              am rechten Rand die dort wirksamen Aufrufe ({pat} und Portal:, z.B. Strg+P, Strg+O)
;                              und Strg+Alt+D;
;                              Briefversand: die Buchstaben an den Klickstellen
;                              31.12.26: Mausklick auf ein Schildchen loest dessen Aktion aus (Strg+Alt darf gehalten bleiben;
;                              Zuckerportale: Doppelklick = auch herunterladen, wie zweimal tippen)
;            Die Tasten werden per Tastatur-Hook abgefangen (nicht per HotKeySet), weil nur so linkes Alt
;            von AltGr unterschieden werden kann: AltGr kommt als linke Strg + rechte Alt an und bleibt
;            unberuehrt, so dass AltGr+2 3 7 8 9 0 sz weiterhin hoch2 hoch3 { [ ] } \ liefern.
;            RemotePC liefert AltGr als linke Strg + linke Alt, die Alt aber mit Scancode 0x38 (echte linke
;            Alt: 0); das gilt ebenfalls als AltGr ([Allgemein] AltGrAbstand=ms, 0 = aus).
;            (Das fruehere Durchreichen per Send liess gelegentlich die Strg-Taste haengen.)
;            im Fenster "MEDICAL OFFICE - Briefversand" statt der obigen Belegung:
;            Strg+Alt+K Kontaktverzeichnis, I KIM-Verzeichnis, R Krankenblatt, O Ordner (Anhaenge),
;                              E Kaestchen "Empfangsbestaetigung anfordern", B Betreff-Zeile, M oberster
;                              Empfaenger, F Brief-Vorschau, V Versenden/Drucken; Esc allein: Abbrechen
;                              (geklickt wird mit der echten Maus, Strg+Alt darf dabei gehalten bleiben,
;                              z.B. fuer E und dann V);
;                              beim Halten von Strg+Alt erscheinen die Buchstaben gelb an den Klickstellen
;            F2 allein im Editor von Medical Office (Fenster der Klasse TDocumentForm, z.B. "Autotext - ABSTR" aus dem
;                              Datenpflegesystem): Strg+S (Speichern und Schliessen) und, wenn der Editor danach noch
;                              offen ist (nichts geaendert), schliessen wie Alt+F4; F2 speichert dort nicht immer;
;                              Strg+Umsch+S Speichern unter, Alt+D Datei-Menue; Strg+Alt halten zeigt die drei an;
;                              landet Alt+Tab auf dem gesperrten Fenster darunter, dem der Editor gehoert, holt
;                              MOReiter den Editor nach vorn (sonst nahm er scheinbar keine Tasten mehr an)
;            Strg+Alt+M, dann P bzw. K  in Medical Office: Metformin-Steigerungsplan fuer den aktuellen Patienten
;                              (fragt zuerst den Therapiebeginn ab, Vorgabe heute, Enter/Esc;
;                              Filter Medplan, juengsten Dosierplan aendern (w) bzw. neuen anlegen, viermal
;                              Metformin 1000 mg N3 eintragen: abends 0,5 / 1 / morgens 0,5 abends 1 / 1-0-1, je
;                              eine Woche, mit "(nach dem Essen)"; P: Privatrezept, nicht nur rabattierte, Grund
;                              "Stoffwechsel"; K: Kassenrezept, nur rabattierte, Grund "Zucker"; Zeilen 2-4 als
;                              Fremdverordnung; zuletzt F2), Esc bricht ab
;            Strg+Alt+B, dann M  in Medical Office: BMI des geoeffneten Patienten nach dem juengsten Gewicht, dazu
;                              Groesse, Gewicht und deren Datum (BMIAnzeigen): zuerst aus quelle (eintraege, sonst
;                              anamnesebogen), was dort fehlt, aus Medical Office (ltag, FICdcode GEW/GR, Kategorien gew/groe)
;            b, e              schnell nacheinander in der Liste der Karteikarte ([BriefEinfuegen] Folge=, Zeit=600 ms):
;                              im offenen Word- bzw. LibreOffice-Fenster mit dem juengsten Arztbrief des Patienten ("PID n,
;                              Arztbrief vom TT.MM.JJ hhmmss" im Titel) alles markieren und kopieren, in MO einen Brief
;                              aus der Vorlage eArztbrief anlegen (Kuerzel q e a), einfuegen, F2; Esc bricht ab.
;                              Kommt das e nicht rechtzeitig, erreichen das b und die naechste Taste MO wie getippt;
;                              das b zaehlt nur nach VorPause=500 ms ohne Tastendruck (nicht mitten im Tippen); waehrend
;                              des Ablaufs ist die Tastatur gesperrt (nur Esc); derselbe Brief ein zweites Mal nur nach
;                              Rueckfrage; folgt auf b, e binnen NachPause=500 ms eine weitere Taste (z.B. "bew", Autotext
;                              Bewegung), gehen alle drei wie getippt an MO
;            m, ae             schnell nacheinander in der Liste der Karteikarte ([MedplanAendern] Folge=, Zeiten wie
;                              [BriefEinfuegen]): letzten Medikamentenplan aendern (Filter Medplan, Strg+Ende,
;                              Pfeil hoch, w); Tastatur waehrend des Ablaufs gesperrt, Esc bricht ab
;            Strg+Alt+Ue       Medikationsplan (BMP) als XML nach P:\BMP (BmpErzeugen, BmpLesen.exe): in der Karteikarte aus
;                              dem Dokument der markierten Zeile (Texterkennung Datum/Uhrzeit, Dateien aus medoff),
;                              im FreeCommander (Alt+Einfg) bzw. Explorer aus den markierten Dateien
;            Strg+M, Strg+P    nur im Windows-Explorer (10.12.26): Patient der markierten Datei ", PID <Pat_id>,"
;                              in Medical Office bzw. dessen Laufzettel ([Aufrufe] Strg+P), s. FremdTaste
;            Alt+W             im Medikamentenkatalog: Klappliste "Alle Wirkstaerken" aufklappen; dort ausserdem
;                              Alt+F Favoriten, Alt+L Alle, Alt+M Meistgenutzt, Alt+R "nur rabattierte" um-
;                              schalten, Alt+S Schliessen, Alt+P Pfeil an "<Alle Produkte>", Strg+F ins Suchfeld, Alt+Umsch+M erster Listeneintrag
;            Strg+Alt+Umsch+D  Liste der Controls im aktiven Fenster (Klasse, Nummer, Text, Lage) in die
;                              Zwischenablage und nach %APPDATA%\MOReiter\Fenster.txt, zum Einrichten neuer Tasten
;            Beenden ueber das Tray-Menue (kein Strg+Alt+Q, das waere AltGr+Q = @)
; Laeuft Medical Office noch nicht, startet jeder Aufruf die Zentrale (medoff.exe) zum Anmelden.
; Die Reiterleiste ist ein Delphi-Control (TmoTabSet) ohne eigene Handles je Reiter,
; deshalb wird relativ zur linken oberen Ecke dieses Controls geklickt.
#include <Misc.au3>
#include <Date.au3>
#include <WinAPI.au3>
#include <WindowsNotifsConstants.au3>
#include <ScreenCapture.au3>
#include <GUIConstantsEx.au3>
#include <WindowsConstants.au3>
#include <StaticConstants.au3>
#include <EditConstants.au3>
#include <ButtonConstants.au3>
#include <ComboConstants.au3>
#include <GuiRichEdit.au3>
#include <GuiDateTimePicker.au3>
#include <DateTimeConstants.au3>
#include <GuiListView.au3>
#include <GuiMenu.au3>
Opt("MustDeclareVars", 1)
Opt("WinTitleMatchMode", 4)
; keine 250 ms Pause nach jedem Fensterbefehl; wo ein Fenster Zeit braucht, wird ausdruecklich gewartet
Opt("WinWaitDelay", 0)

Const $MOFenster = "[REGEXPTITLE:^Medical Office; CLASS:OWL_Window]"
; INI im Benutzerprofil, weil das Programmverzeichnis unter "Program Files" nicht beschreibbar ist;
; hier stehen nur die eigenen Einstellungen und Kalibrierungen dieses Benutzers
Const $Ini = @AppDataDir & "\MOReiter\MOReiter.ini"
; Einstellungen dieser Praxis neben der exe (Kennungen, Ablage, was sie nutzt; schreibt "MOReiter.exe Praxis", nicht
; im oeffentlichen Repo), gelten, wo $Ini nichts angibt; ein leerer Wert schaltet einen Eintrag der Vorgaben ab
Const $IniPraxis = @ScriptDir & "\MOReiter-Praxis.ini"
; allgemeine Voreinstellungen neben der exe (aus dem Repo, verteilt z.B. NVerb), gelten, wo beide nichts angeben
Const $IniVorgaben = @ScriptDir & "\MOReiter-Vorgaben.ini"

; Voreinstellungen (Pixel relativ zum Control), werden durch Kalibrieren in der INI ueberschrieben
Const $defCtrl = "[CLASS:TmoTabSet; INSTANCE:1]"
; (nur noch, wenn die Reiter am Bildschirm nicht zu erkennen sind; Reihenfolge Krankenblatt, Kartei, ePA, ePAAbr)
Const $defKarteiX = 122, $defKarteiY = 10, $defKrbX = 48, $defKrbY = 10
Const $defEpaX = 164, $defEpaY = 14, $defEpaAbrX = 212, $defEpaAbrY = 10
; Hintergrund des aktiven Reiters (hellblau, gemessen RGB 210,226,247), inaktive Reiter sind weiss
Const $defAktivFarbe = 0xD2E2F7, $defToleranz = 12
; Filterliste links in der Kartei: Mitte von "Alle Eintraege" relativ zur Reiterleiste und Zeilenabstand
; (geschaetzt aus einem Bildschirmfoto, genauer per Strg+Alt+Umsch+^ und z.B. Strg+Alt+Umsch+F12)
Const $defFilterReiter = "Kartei", $defFilterX = 46, $defFilterY = 83, $defFilterAbstand = 29
Const $defFilterWarten = 400 ; ms nach dem Reiterwechsel, bis die Filterliste steht
; Filter-Registrierkarten-Reiter unten ([Filter] Lage=unten, in Medical Office einstellbar: links oder unten): Mitte
; der Reiterzeile unter dem unteren Rand der Karteikarte (geschaetzt aus einem Bildschirmfoto, genauer per
; Strg+Alt+Umsch+^); die Reiter selbst sucht MOReiter jedes Mal am Bildschirm, ihre Breite haengt an der Beschriftung
Const $defFilterLage = "auto", $defFilterUntenY = 10
; die wievielte Anwenderansicht (Reiter oben) die Krankenblattfilter hat ([Filter] Ansicht=, Vorgabe auto: die zuletzt
; offene, die Filter zeigte; bis dahin die zweite); deren Reiter werden beim ersten
; Gebrauch am Bildschirm gesucht und gemerkt, solange die Reiterleiste gleich bleibt
Const $defFilterAnsicht = "auto", $defFilterAnsichtZahl = 2
Global $gAnsichten = 0, $gAnsichtenFuer = ""
; bei Lage=auto: erkannte Lage der Filter-Reiter ("links"/"unten", "" = noch nicht erkannt)
Global $gFilterLage = ""
; was FilterLageErkennen zuletzt gesehen hat (fuers Protokoll, wenn ein Filterkuerzel die Ansicht wechselt)
Global $gFilterInfo = ""
; Tagesuebersicht (gemessen 28.9.26, Pixel relativ zur Liste): Spalten "Bereich" und "Name",
; farbige Randspalte links, Kopfzeile, Zeilenhoehe, Farbe des eingedrueckten Knopfs "Offene To-Dos"
Const $TagesKlasse = "TfrmTagesUebersicht"
; zentrale Datei mit den Zugangsdaten zu quelle, dieselbe wie bei Dateilese ([Allgemein] QuelleZugang=, 9.12.26: nur
; in MOReiter-Praxis.ini, wie Zugang=; Orte von Zugangsdateien stehen nicht im oeffentlichen Repo)
Const $defQuelleZugang = ""
Const $defBereichX = 470, $defNameX = 150, $defAbhakenWarten = 300, $defPfeilX = 26, $defPfeilY = 18, _
		$defAbhakenRuhe = 500, $defAbhakenNachkontrolle = 500, _
		$defWartVon = 380, $defWartBis = 485
Const $RandSpalteX = 10, $KopfHoehe = 22, $ZeilenHoehe = 20, $OffenFarbe = 0x7ABEE7
; Bereichsauswahl links (gemessen 30.9.26): der gewaehlte Eintrag hat 2 Pixel eingerueckt einen gelben
; Rahmen (8F8F1E, innen E2E178); die blaue Hervorhebung unter der Maus kann auf jedem Eintrag liegen und
; auch den gewaehlten bis auf einen gelben Rand links und rechts ueberdecken, deshalb zaehlt nur der Rahmen.
; Die Eintraege haben einen grauen Rand (C1C6CF) und 1 Pixel Abstand; der Trennstrich ist innen weiss.
; Briefversand: Titel des Fensters; Betreff, Empfaengerliste und Vorschau werden nach der Klasse
; vermutet, falls in [Briefversand] kein Control angegeben ist; erste Empfaengerzeile relativ zur Liste
Const $BriefTitel = "MEDICAL OFFICE - Briefversand"
; Editor von Medical Office (Autotext, ...): Fensterklasse; ms nach Strg+S ("Speichern und Schliessen"), bis der
; noch offene Editor geschlossen wird ([Editor] Warten=)
Const $EditorKlasse = "TDocumentForm", $defEditorWarten = 350
; Metforminplan: Fensterklassen von Medikamentenkatalog, Dosierplan und "Medikament verordnen"; wie lange nach
; Strg+Alt+M auf P bzw. K gewartet wird; Beginn dieses Wartens (0 = keins) und ob dessen Hinweis steht
Const $KatalogKlasse = "TAMISForm", $PlanKlasse = "TDosierplanForm", $VerordnenKlasse = "TfrmMedVerordnung"
Const $MetWartenMs = 5000, $defMetFilter = 3, $defMetWarten = 1000, $defMetSuchWarten = 5000
Global $gMetWarten = 0, $gMetAnzeige = False
; 21.11.26: Strg+Alt+B, dann M (BMI): Beginn des Wartens auf die zweite Taste (0 = keins, Dauer wie $MetWartenMs), ob
; dessen Hinweis steht; wie lange die BMI-Anzeige stehen bleibt ([BMI] Anzeige=ms)
Global $gBWarten = 0, $gBAnzeige = False
; 22.11.26: Strg+Alt+Ue (Medikationsplan als XML, BmpErzeugen): virtueller Tastencode des Ue nach dem Tastaturlayout
; (deutsch VK_OEM_1), Ablagen im Dateispeicher von Medical Office und deren Wurzel (BmpMODatei)
Global $gUeVk = UeTaste(), $gBmpAblagen = 0, $gBmpAblagenWurzel = ""
Const $defBMIAnzeige = 15000
; Therapiebeginn (JJJJ/MM/TT), aus dem Fenster "Therapiebeginn" (MetBeginn)
Global $gMetBeginn = ""
; zuletzt gesehenes Vordergrundfenster (EditorNachVorn prueft nur bei einem Wechsel)
Global $gVornZuletzt = 0
Const $defEmpfaengerX = 150, $defEmpfaengerY = 33
Const $defBereichRahmen = 0x8F8F1E, $BereichRand = 0xC1C6CF, $defBereichWarten = 1500
; Krankenblatt-Liste (gemessen 28.9.26): Hintergrund der markierten Zeile, Kopfzeilenhoehe, Hoehe des
; Pfeilschafts ab Zeilenoberkante; Pfeil nach oben hellblau = noch nicht in der ePA, dunkel = schon drin
Const $KbMarkiertFarbe = 0xD3E3F7, $KbKopfHoehe = 18, $KbPfeilY = 11
Const $KbPfeilHell = 0x6CC1EF, $KbPfeilDunkel = 0x233658, $KbPfeilArm = 0x809FBA
; Fenster nach dem Pfeilklick, darin wird der Knopf "Hochladen" nach $defHochladenWarten ms gedrueckt
; (100 ms reichten nur, solange nach jedem Fensterbefehl noch 250 ms WinWaitDelay dazukamen)
Const $EpaDialog = "[REGEXPTITLE:^MEDICAL OFFICE - ePA; CLASS:TClientWindowForm]", $defHochladenWarten = 300
; danach evtl. Dialog zur Leistungsdokumentation mit "Uebernehmen", wird bis zu $defLeistungWarten ms erwartet
Const $LeistungDialog = "[TITLE:Medical Office; CLASS:TfrmDialogContainer]", $defLeistungWarten = 1500
; Diagnoseerfassung (gemessen 30.9.26): Kurzwahl-Knoepfe rechts grau (182) auf etwas hellerem Grau (192),
; Toleranz je Farbanteil; der Knopf mit dem Fokus ist dunkler und blau umrandet
Const $DiagFenster = "[REGEXPTITLE:^Diagnoseerfassung]", $DiagTitel = "Diagnoseerfassung"
Const $defDiagKnopfFarbe = 0xB6B6B6, $defDiagToleranz = 6, $defDiagReihenfolge = "Spalten"
; 22.11.26: Diagnosesuche (Strg+Alt+S, automatisch nach erfolglosem Enter im Suchfeld der 1. Stufe): Fensterklassen der
; 1. Stufe ("Diagnoseerfassung") und 2. Stufe ("Diagnosenerfassung - ICD ..."); Suchprozess (PowerShell), dessen ungelesene
; Ausgabe, ob er "BEREIT" gemeldet hat bzw. schon vorab gestartet wurde; Zeitpunkt des letzten Enter in der 1. Stufe (0 = keins)
Const $DiagKlasse1 = "TfrmDiagnoseeingabe", $DiagKlasse2 = "TfrmDiagnoseeingabeDetails"
Global $gDiagPid = 0, $gDiagPuffer = "", $gDiagBereit = False, $gDiagStartVersucht = False, $gDiagEnter = 0
; Sanduhr als Mauszeiger gesetzt (SanduhrAn/SanduhrAus)
Global $gSanduhr = False, $gSanduhrHinweis = 0
; Zahl der bisher gezeigten Hinweise (SanduhrAus nimmt nur den eigenen weg, nicht eine inzwischen gezeigte Meldung)
Global $gHinweisZahl = 0
; virtuelle Tastencodes fuer die Filter 1..24 (deutsches Layout: ^ = OEM_5, sz = OEM_4, Akut = OEM_6)
Global $FilterTasten[24] = [0xDC, 0x31, 0x32, 0x33, 0x34, 0x35, 0x36, 0x37, 0x38, 0x39, 0x30, 0xDB, 0xDD, _
		0x71, 0x72, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7A, 0x7B]
; Beschriftung dieser Tasten fuer die Einblendung
Global $TastenNamen[24] = ["^", "1", "2", "3", "4", "5", "6", "7", "8", "9", "0", ChrW(223), ChrW(180), _
		"F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12"]
; Labor ([Aufrufe] Strg+O=Portal:Labor, nur wenn [Labor] Url= gesetzt ist): Seitentitel des Portals, Gesamtzeit, Zahl der
; durchsuchten Tabs
Const $defLaborTitel = "Onlinebefunde", $defLaborZeit = 30000, $defLaborTabs = 5
; Installationsquelle des Benutzerskripts: Tampermonkey bietet beim Oeffnen einer *.user.js-Adresse die Installation an
Const $defLaborSkript = "https://raw.githubusercontent.com/libelle17/MOReiter/main/MOReiter-Labor.user.js"
; andere Portale: Benutzerskript MOReiter-<Abschnitt>.user.js daneben
Const $defSkriptBasis = "https://raw.githubusercontent.com/libelle17/MOReiter/main/MOReiter-"
Const $defTermineWarten = 200 ; ms zwischen F6 und Alt+T bzw. nach dem zweiten F6
Const $defEinblendung = 500 ; ms Strg+Alt halten, bis die Nummern eingeblendet werden
; Ziffernblock: im Hook gesammelte Nummer, ihr Ziel ("Filter"/"Diagnose"), geschluckte, noch
; gedrueckte Ziffertasten als ",vk,", und die gerade angezeigte Nummer
Global $gNummer = "", $gNummerZiel = "", $gUnten = "", $gNummerAngezeigt = ""
; die Nummer stammt von der oberen Ziffernreihe (dann heisst eine einzelne 0 Nr. 10, wie die Taste 0)
Global $gNummerOben = False
; Kartei: bei gehaltenem Strg+Alt bisher getippte Ziffern der oberen Reihe und Zeit der letzten
Global $gFolge = "", $gFolgeZeit = 0
; Strg links/rechts und Alt links, wie sie der Hook zuletzt gesehen hat (ohne die eigenen, mit
; $Kennung eingespeisten Tasten); gilt statt GetAsyncKeyState, solange MOReiter sie Windows gegenueber
; als losgelassen gemeldet hat ($gLosGemeldet), obwohl sie noch gehalten werden (hoechstens 10 s)
Global $gGehaltenMod[3] = [False, False, False], $gLosGemeldet = False, $gLosZeit = 0
; AltGr ueber Fernsteuerungen: RemotePC liefert AltGr als linke Strg + linke Alt, also wie Strg+Alt, die Alt
; aber mit Scancode 0x38, eine echte linke Alt dagegen mit Scancode 0 (beide eingespeist, beide ohne
; Extended-Bit, Strg und Alt in beiden Faellen rund 16 ms nacheinander). Eingespeiste linke Alt mit Scancode
; 0x38 und Strg hoechstens [Allgemein] AltGrAbstand ms (0 = aus) nacheinander gelten deshalb als AltGr, bis
; Strg oder Alt losgelassen ist. Zeitpunkte des letzten Drueckens von Strg bzw. linker Alt, deren Scancode,
; Verdacht, Abstand; [Allgemein] TastenProtokoll=1: Strg/Alt/Umsch und Tasten waehrend Strg oder Alt mit
; Scancode, Flags und Abstand nach %APPDATA%\MOReiter\Aufrufe.log
Global $gStrgZeit = 0, $gAltZeit = 0, $gAltScan = 0, $gAltGrVerdacht = False, $gAltGrAbstand = 50, $gTastenProtokoll = False, _
		$gTasteZuletzt = TimerInit()
Const $Kennung = 0x4D4F5231 ; "MOR1" in dwExtraInfo eigener Tastenereignisse
Const $defFolgeZeit = 2000 ; ms, eine laengere Pause zwischen zwei Ziffern beginnt eine neue Folge
; Brief einfuegen: b, e schnell nacheinander in der Liste der Karteikarte ([BriefEinfuegen] Folge=, Zeit= ms, 0 = aus);
; virtuelle Tastencodes beider Buchstaben, Zeitpunkt des zurueckgehaltenen ersten (0 = keiner) und dessen Scancode;
; Kuerzel der Briefvorlage, die MOReiter dann in der Karteikarte tippt
Const $defBEFolge = "be", $defBEZeit = 600, $defBEKuerzel = "qea", $defBEWarten = 10000, $defBEPause = 500, $defBEVorPause = 500
Global $gBEErst = 0, $gBEZweit = 0, $gBEZeit = 0, $gBEOffen = 0, $gBEScan = 0, $gBEVorPause = $defBEVorPause
; nach b, e noch [BriefEinfuegen] NachPause= ms warten: folgt eine weitere Taste (z.B. das w des Autotexts "bew"), gehen
; b, e und diese Taste an Medical Office, sonst wird der Brief eingefuegt; Zeitpunkt des zurueckgehaltenen e (0 = keins)
Const $defBENachPause = 500
Global $gBENachPause = $defBENachPause, $gBEZweitOffen = 0, $gBEScan2 = 0
; 26.11.26: weitere Zweierfolgen mit derselben Zeitlogik (Zeit, VorPause, NachPause aus [BriefEinfuegen]): m, ae =
; letzten Medikamentenplan aendern ([MedplanAendern] Folge=). Je Folge: Tastencode erster, zweiter Buchstabe, Aufgabe;
; $gBEErst/$gBEZweit/$gBEAufgabe gelten fuer die gerade begonnene
Const $defMAFolge = "m" & ChrW(0xE4), $defMAFilter = 3, $defMAWarten = 10000
Global $gFolgen[0][3], $gBEAufgabe = "BriefEinfuegen"
; letzter echter Tastendruck (ausser Strg, Alt, Umsch): b zaehlt nur nach [BriefEinfuegen] VorPause= ms Ruhe, damit
; ein b, e mitten im fluessigen Tippen den Brief nicht einfuegt
Global $gTasteZeit = 0
; zuletzt eingefuegter Arztbrief ("PID n, Arztbrief vom TT.MM.JJ hhmmss") und wann: ein zweites Mal nur nach Rueckfrage
Global $gBEEingefuegt = "", $gBEEingefuegtUm = ""
; solange MOReiter Fenster wechselt und Tasten einspeist (Brief einfuegen): echte Tasten verschlucken, Esc bricht ab
Global $gTastenSperre = False
; 15.12.26: Aufgabe, die nach dem Start bzw. der Anmeldung von MO (MOStarten -> "MOBereit warten") von selbst wiederholt
; wird, die PID dieses MOBereit und seit wann gewartet wird
Global $gNachAnmeldung = "", $gNachAnmeldungPid = 0, $gNachAnmeldungZeit = 0
; Einblendung: Fenster mit den Schildchen, zugehoeriges Fenster und dessen Kurzwahl-Knoepfe,
; Beginn des Haltens von Strg+Alt (0 = nicht gehalten), schon versucht
Global $gEinblendung = 0, $gEinblendungWnd = 0, $gEinblendungKnoepfe = 0, $gHaltStart = 0, $gEinblendungVersucht = False
; 9.12.26: Strg+Alt zweimal kurz antippen zeigt die Schildchen ebenfalls (RemotePC laesst Strg nach etwa 150 ms selbst los,
; auch wenn es gehalten wird, so dass das Halten dort nie ankommt): Beginn des laufenden Tipps (beide gehalten, 0 = keiner),
; noch keine andere Taste dabei, Ende des ersten Tipps (0 = keiner); hoechstens [Allgemein] DoppelEinblendung= ms (0 = aus)
; zwischen den Tipps; dann stehen die Schildchen ab $gEinblendungFest bis [Allgemein] EinblendungDauer= ms, bis zur
; naechsten Taste oder bis ein anderes Fenster vorn ist ($gFestWnd)
Const $defDoppelEinblendung = 700, $defEinblendungDauer = 5000
Global $gTippBeginn = 0, $gTippSauber = False, $gTippErst = 0, $gDoppelEinblendung = $defDoppelEinblendung, _
		$gEinblendungFest = 0, $gFestWnd = 0
; 31.12.26: Mausklick auf ein Schildchen (SchildKlick): je Schildchen [Control-ID, Aufgabe]; angeklickte Aufgabe, die auf das
; Loslassen der Maustaste wartet, und das Fenster, zu dem sie gehoert; $gDoppelKlick: $gDoppelAufgabe stammt von einem Klick
Global $gSchilder[0][2], $gKlickAufgabe = "", $gKlickWnd = 0, $gDoppelKlick = False
; Tastatur-Hook: der Rueckruf merkt sich nur die Aufgabe, ausgefuehrt wird sie in der Hauptschleife,
; weil Windows einen Hook, der zu lange braucht, stillschweigend abhaengt
Global $gHook = 0, $gAufgabe = "", $gGehalten = 0, $gGehaltenZeit = 0
Global $gBriefFenster = 0, $gBriefWeg = False, $gBriefZeit = 0
; Strg+Alt+Esc: MOReiter neu starten (NeustartPruefen), auch wenn es gerade in einer Aufgabe haengt
Global $gNeustart = False, $gHookAdlib = TimerInit()
; gerade laufende Aufgabe und seit wann; $gBesetzt: Taste, die waehrenddessen kam (NeustartPruefen meldet das)
Global $gLaeuft = "", $gLaeuftZeit = 0, $gBesetzt = ""
; Zustand des Hooks fuer die Momentaufnahme beim Neustart (NeustartPruefen): letzter Aufruf des Rueckrufs, letzte
; ausgewertete Taste mit ihrer Aufgabe, letztes Einhaengen, ob Strg+Alt+Esc ueber den Hook oder den Hotkey kam
Global $gHookZeit = TimerInit(), $gHookLetzte = "", $gErneuertZeit = TimerInit(), $gErneuertOk = True, $gNeustartWeg = ""
; Strg+Alt+A ist als durchgelassen protokolliert, bis A wieder los ist (TasteADurchPruefen)
Global $gADurch = False
; offenes Hilfefenster (0 = keins), sein Textfeld (RichEdit-Handle) und dessen Text (Zeilenende @CR wie im RichEdit),
; das Suchfeld, die unsichtbaren Controls fuer die Tasten (Strg+A, Strg+F, F3/Enter, Bild auf/ab, Strg+Pos1/Ende,
; Esc) und die Stelle des letzten Treffers (0 = von vorn)
Global $gHilfe = 0, $gHilfeText = 0, $gHilfeInhalt = "", $gHilfeSuch = 0, $gHilfePos = 0
Global $gHilfeAlles = 0, $gHilfeSuchen = 0, $gHilfeWeiter = 0, $gHilfeHoch = 0, $gHilfeRunter = 0, $gHilfeAnfang = 0, _
		$gHilfeEnde = 0, $gHilfeZu = 0
; [Aufrufe]: externe Programme auf Strg[+Umsch]+Buchstabe in Medical Office, je Zeile Name, Taste (vk), Umsch, Befehl
Global $gAufrufe[0][4]
; Einzeluebertrag (Dateilese vonmo, Strg+Ue): laufender Prozess (Nummer und Handle fuer den Exit-Code), Patient und
; Startzeit fuer die Fertig-Meldung
Global $gUebertragPid = 0, $gUebertragHandle = 0, $gUebertragName = "", $gUebertragZeit = 0
; [Aufrufe] Protokoll=1: jede passende Taste mit Fokus und Entscheidung nach %APPDATA%\MOReiter\Aufrufe.log
; (im Hook nur gesammelt, geschrieben in der Hauptschleife)
Global $gAufrufProtokoll = False, $gProtokoll = "", $gFokusInfo = ""
; 16.12.26: Strg+I im Filter Diagnosen (StrgIDurch): gelesene Filternamen je Pixel-Pruefsumme ihrer Beschriftung,
; Rechteck der noch ungelesenen Beschriftung, was zuletzt gesehen wurde (Protokoll)
Global $gFilterNamen = 0, $gStrgIBereich = 0, $gStrgIInfo = ""
; Beschreibung des letzten COM-Fehlers (ADODB); ohne Handler wuerde jeder COM-Fehler das Programm beenden
Global $gComFehler = "", $gComHandler = ObjEvent("AutoIt.Error", "ComFehler")
; Patient (Nachname|Vorname|Geburtsdatum), den Strg+S in Smart Pix nur ueber den Nachnamen fand: ein zweites
; Strg+S binnen 10 min traegt dem angeklickten Patienten das Geburtsdatum ein
Global $gSmartPixNachtrag = "", $gSmartPixNachtragZeit = 0
; Text der letzten Warnung von Smart Pix (z.B. "Keine Schreibrechte fuer die Datensaetze"), s. SmartPixWarnungWeg
Global $gSmartPixWarnung = ""
; Text der letzten Meldung (fuer die Abschlussmeldung der Smart Pix-Liste, wo der Hinweis sonst verloren ginge)
Global $gMeldung = ""
; Strg+Umsch+G: zuletzt eingegebenes Datum; laufende Texterkennung (PowerShell) und deren noch nicht gelesene Ausgabe
Global $gKarteiDatum = "", $gOcrPid = 0, $gOcrPuffer = ""
; Strg+Umsch+F: zuletzt gesuchter Typ, Kuerzel -> Eintragsarten aus mosystem (einmal je Lauf), Datumssuche nur zum
; Merken der Stelle statt Klick und deren Ergebnis
Global $gZeileDatum = "" ; 13.12.26: Datum der zuletzt angeklickten Karteizeile (KarteiZeileKlicken)
Global $gKarteiTyp = "", $gTypArten = 0, $gNurSuchen = False, $gTrefferY = 0, $gTrefferDatum = ""
; Strg+Umsch+F: Richtung der letzten Suche (1 = abwaerts) und wann; Datenbank-Ergebnis der letzten zwei Minuten
Global $gTypPatNr = 0, $gTypCacheNr = 0, $gSucheLaeuft = False, $gSucheAbbruch = False, $gTypArt = "", $gVScroll = -1, $gTypLetztY = -999, $gTypRichtung = -1, $gTypZeit = 0, $gTypCache = 0, $gTypCacheSchluessel = "", $gTypCacheZeit = 0
; Ablaufprotokoll der Smart Pix-Liste (Pfad, waehrend des Durchgangs; "" = keins)
Global $gSpLog = "", $gSpNochmal = False, $gSpTabs = 0
; Geburtsdatum in der Smart Pix-Liste: Tag, Monat, Jahr (2- oder 4-stellig), getrennt durch Punkte (auch doppelt),
; Komma, Schraegstrich oder Bindestrich
Global Const $gSpGebMuster = "^(\d{1,2})\s*[.,/-]+\s*(\d{1,2})\s*[.,/-]+\s*(\d\d|\d{4})$"
; Verschiebung (y) der Klickstelle [SmartPix] Dateiname=, mit der das Feld zuletzt lesbar war (s. SmartPixDialog)
Global $gSmartPixDateiDy = 0
; warum OffeneToDos zuletzt False lieferte (fuer die Meldung)
Global $gOffenGrund = ""
; ob "Offene To-Dos" beim letzten Blick auf den Knopf gewaehlt war (-1 = noch nie gesehen); gilt, solange
; die Symbolleiste eingeklappt ist
Global $gOffenZuletzt = -1
; [Portal] Ablage= und Datei=: nach "fertig" kommende PDFs des Patienten aus dem Download-Ordner dorthin
; verschieben; je Auftrag eine Zeile: Portal, Ziel, Beginn (TimerInit), vorher vorhandene PDFs ("|a.pdf|"),
; Name;Groesse;Zeit des Kandidaten, regulaerer Ausdruck fuer den Dateinamen, neuer Name, Zeitraum, Patient
; (Nachname, Vorname, Geburtsdatum durch @LF getrennt, fuer DokEinordnen), Patientennummer (falls bekannt)
Global $gAblagen[0][10], $gAblagenGeprueft = 0
; Patientennummer des laufenden Portal-Abrufs, falls schon bekannt (Laufzettel-Link)
Global $gPortalPid = ""
; Patientennummer, die TagesPatient zuletzt erfolgreich aus der Statuszeile der Tagesuebersicht gelesen hat (fuer Strg+Alt+D)
Global $gTagesPatNr = 0
; Aenderungsmeldung von Windows fuer den Download-Ordner (FindFirstChangeNotification) und dessen Pfad: der Ordner
; wird nur gelesen, wenn sich darin etwas getan hat. Das Lesen haelt die Hauptschleife auf; dauert es (Ordner auf
; dem Server, viele Dateien) zu lange, haengt Windows den Tastatur-Hook ab, und alle 2 s gelesen blieb MOReiter
; nach einem Laborabruf bis zu 30 min taub
Global $gDlWache = 0, $gDlWacheOrdner = ""
; eingelesener Bildschirmausschnitt fuer die Pfeilpruefung (BildLesen/BildFarbe)
Global $gBild = 0, $gBildX = 0, $gBildY = 0, $gBildB = 0
; Aufruf ueber einen Link "moreiter:..." (Patientenlaufzettel, s. LinkAufruf): Patient und Markierungen aus dem
; Link statt aus Medical Office
Global $gLink = False, $gLinkNach = "", $gLinkVor = "", $gLinkGeb = "", $gLinkPid = "", $gLinkMark[0]
; 6.12.26: Aufruf aus FreeCommander bzw. Explorer (FremdAusfuehren): Patient ebenfalls aus $gLinkNach usw., aber
; Markierungen (Strg+Z) aus Medical Office
Global $gFremd = False
; 6.12.26: Patient des vorderen FreeCommander- bzw. Explorer-Fensters (FremdPruefen, alle 300 ms): Fenster, dessen Titel,
; "FC" bzw. "Explorer" (leer: keins vorn), Pat_id aus dem Ordner p:\dok\<Pat_id>, Ordnername "Nachname, Vorname,
; TT.MM.JJJJ" (Dok-Ordner ohne Pat_id), True in der Ablage der Downloads (p:\, Patient aus der markierten Datei)
Global $gFremdHwnd = 0, $gFremdTitel = "", $gFremdOrt = "", $gFremdPid = 0, $gFremdName = "", $gFremdAuswahl = False
Global $gFCTitelGeprueft = 0
; 9.12.26: Explorer- und FreeCommander-Fenster mit einem Patientenordner: Fensternummer (Text) -> TimerInit seit dem ersten Sehen (DokFensterZu)
Global $gDokFenster = ObjCreate("Scripting.Dictionary")
; 6.12.26: Zuckerportale einmal getippt nur zeigen, zweimal schnell (innerhalb [Aufrufe] DoppelZeit= ms) auch
; herunterladen; $gSpeichern gilt fuer den laufenden Aufruf, $gDoppelAufgabe wartet auf den zweiten Tipp;
; [Aufrufe] EinmalTippen=speichern: schon ein Tipp laedt herunter ($gEinmalSpeichern, dann ohne Warten)
Global $gSpeichern = False, $gDoppelAufgabe = "", $gDoppelZeit = 0, $gDoppelMs = 400, $gEinmalSpeichern = False
; 8.12.26: Ergebnis des automatischen Briefversands (BriefversandAuto)
Global $gBVErgebnis = ObjCreate("Scripting.Dictionary")
; 11.12.26: Brief als RTF-Datei (Briefversand rtf=), statt ihn aus dem offenen Word-/LibreOffice-Fenster zu kopieren
Global $gBVRtf = ""
Global $gBVAblegen = False ; 12.12.26: "ablegen": Brief nur in die Kartei und die ePA, nicht versenden (Brief mit v)
Global $gDropNachricht = False, $gImportProbe = False ; 15.12.26: DateiImport drop=nachricht, probe
Global $gBVOhneEPA = False ; 15.12.26: "ohneepa": eArztbrief nicht hochladen (zu lang, s. BVePA; der Briefversand laedt die docx hoch)
Global $gBVLtag = 0 ; 16.12.26: "ltag=<n>": schon eingefuegte, nicht verschickte Briefzeile <n> fortsetzen (s. BriefversandAblauf)
Global $gBVAnhang = "" ; 30.12.26: "anhang=<Datei>|<Datei>...": im Briefversand ueber "Ordner" anhaengen (s. BVAnhaengen)
Global $gBVOhne = "" ; 22.12.26: "ohne=<Vorname Nachname>|...": diese Aerzte im Briefversand abhaken (s. BVAbgewaehlt)
; 16.12.26: Aufruf durch die Automatik (Briefversand, MOBereit, DateiImport, ePANachholen): Fenster ueber dem MO-Suchfeld
; werden weggeraeumt (MOVerdeckerWeg); bei der Bedienung von Hand nicht
Global $gAuto = False

; Aufrufe mit Parametern ("Praxis", Laufzettel-Links, Filter ...) ohne Tray-Symbol, sonst saehe es aus, als liefe
; MOReiter doppelt; das residente MOReiter zeigt seins von Anfang an (ein Programm mit Tastatur-Hook, das unsichtbar
; startet, haelt der Virenschutz eher fuer einen Keylogger)
If $CmdLine[0] > 0 And $CmdLine[1] <> "Neustart" Then Opt("TrayIconHide", 1)
If $CmdLine[0] > 0 And $CmdLine[1] = "Neustart" Then
	; von NeustartPruefen gestartet: warten, bis sich die alte Instanz beendet hat
	Local $seit = TimerInit()
	While _Singleton("MOReiter_resident", 1) = 0
		If TimerDiff($seit) > 15000 Then Exit
		Sleep(200)
	WEnd
ElseIf $CmdLine[0] > 1 And $CmdLine[1] = "Filter" Then
	Exit FilterWahl(Int($CmdLine[2]) - 1) ? 0 : 1
ElseIf $CmdLine[0] > 1 And $CmdLine[1] = "Diagnose" Then
	Exit DiagnoseWahl(Int($CmdLine[2]) - 1) ? 0 : 1
ElseIf $CmdLine[0] > 0 And $CmdLine[1] = "Praxis" Then
	Exit PraxisEinrichten() ? 0 : 1
; 8.12.26: automatischer Briefversand, Medical Office bereitstellen, Anmeldekennwort hinterlegen (s. BriefversandAuto)
ElseIf $CmdLine[0] > 0 And $CmdLine[1] = "Briefversand" Then
	$gAuto = True
	Exit BriefversandAuto()
ElseIf $CmdLine[0] > 0 And $CmdLine[1] = "MOBereit" Then
	$gAuto = True
	; 15.12.26: "MOBereit warten": ohne hinterlegtes Kennwort auf die Anmeldung durch den Anwender warten
	Exit MOBereit($CmdLine[0] > 1 And $CmdLine[2] = "warten") ? 0 : 1
; 10.12.26: Fehlersuche: Patient oeffnen, Anwenderansicht ePA, Bildschirmfoto und Texte der Steuerelemente ablegen
ElseIf $CmdLine[0] > 2 And $CmdLine[1] = "KarteiTastenTest" Then
	Exit KarteiTastenTest(Int($CmdLine[2]), $CmdLine[3], ($CmdLine[0] > 3) ? $CmdLine[4] : @TempDir & "\kartei_tasten")
ElseIf $CmdLine[0] > 1 And $CmdLine[1] = "ePATest" Then
	Exit EPATestAufruf(Int($CmdLine[2]), ($CmdLine[0] > 2) ? $CmdLine[3] : "")
; 15.12.26: Fehlersuche: eArztbrief aus einer RTF-Datei anlegen und hochladen, Ergebnis abwarten (EPAStueckAufruf)
ElseIf $CmdLine[0] > 1 And $CmdLine[1] = "ePAStueck" Then
	Exit EPAStueckAufruf()
; 15.12.26: Datei in die Kartei importieren (wie Ziehen aus dem Explorer), optional hochladen (DateiImportAufruf)
ElseIf $CmdLine[0] > 1 And $CmdLine[1] = "DateiImport" Then
	$gAuto = True
	Exit DateiImportAufruf()
ElseIf $CmdLine[0] > 1 And $CmdLine[1] = "ePAAnsicht" Then
	Exit EPAAnsichtAufruf(Int($CmdLine[2]), ($CmdLine[0] > 2) ? $CmdLine[3] : @TempDir & "\epa_ansicht")
; 14.12.26: verschickte eArztbriefe ohne ePA-Upload nachtraeglich hochladen (EPANachholenAufruf)
ElseIf $CmdLine[0] > 0 And $CmdLine[1] = "ePANachholen" Then
	$gAuto = True
	Exit EPANachholenAufruf(($CmdLine[0] > 1) ? $CmdLine[2] : "", ($CmdLine[0] > 2) ? Int($CmdLine[3]) : 9999, ($CmdLine[0] > 3) ? Int($CmdLine[4]) : 0)
; 11.12.26: Pruefaufruf: verdeckende Fenster wie "Patienteninfo" verkleinern (BVVerdeckendeVerkleinern), Exitcode = Anzahl
ElseIf $CmdLine[0] > 0 And $CmdLine[1] = "Verkleinern" Then
	Exit BVVerdeckendeVerkleinern(WinGetHandle($MOFenster))
ElseIf $CmdLine[0] > 0 And $CmdLine[1] = "Kennwort" Then
	Exit KennwortHinterlegen() ? 0 : 1
ElseIf $CmdLine[0] > 0 And StringLeft($CmdLine[1], 9) = "moreiter:" Then
	Exit LinkAufruf($CmdLine[1]) ? 0 : 1
ElseIf $CmdLine[0] > 0 Then
	Exit Ausfuehren($CmdLine[1]) ? 0 : 1
ElseIf _Singleton("MOReiter_resident", 1) = 0 Then ; laeuft schon
	; z.B. aus dem Startmenue nochmals aufgerufen: kurz sagen, warum nichts weiter passiert (kein MsgBox, das stuende
	; beim Anmelden womoeglich unbeachtet herum)
	ToolTip("MOReiter laeuft schon (Symbol im Infobereich der Taskleiste; Hilfe: Strg+Alt+F1, Neustart: Strg+Alt+Esc)", Default, Default, "MOReiter")
	Sleep(3000)
	Exit
EndIf

; Icon aus der Datei daneben laden, falls es beim Kompilieren nicht in die exe gekommen ist
If FileExists(@ScriptDir & "\MOReiter.ico") Then TraySetIcon(@ScriptDir & "\MOReiter.ico")
AutostartAufraeumen()
TraySetToolTip("MOReiter " & Stand() & ": Strg+Alt+F1 Hilfe, K Kartei/Wechsel, L Krankenblatt, P ePA/ePAAbr, U Karteikarte, T Termine, D Explorer, J Sprungmenue, Z letzte Patienten, Leertaste Menue, ^..F12 oder Ziffernblock Filter bzw. Diagnose-Kurzwahl")
; sonst haelt ein Klick aufs Tray-Symbol das Skript an, und Windows haengt den unbeantworteten Hook ab
Opt("TrayAutoPause", 0)
AufrufeLaden()
LinkSchemaEintragen()
Global $gRueckruf = DllCallbackRegister("TastenHook", "lresult", "int;wparam;lparam")
If Not HookErneuern() Then
	MsgBox(16, "MOReiter", "Tastatur-Hook konnte nicht eingerichtet werden.", 10)
	Exit 1
EndIf
OnAutoItExitRegister("HookEntfernen")
OnAutoItExitRegister("DiagSucheBeenden")
OnAutoItExitRegister("SanduhrAus")
; Adlib laeuft auch waehrend der Sleeps in einer gerade laufenden Aufgabe
AdlibRegister("NeustartPruefen", 250)
; 6.12.26: Patient im vorderen FreeCommander/Explorer fuer Alt+Buchstabe merken
FCTitelEinstellen()
AdlibRegister("FremdPruefen", 300)
; 31.12.26: Mausklick auf die Schildchen der Einblendung
GUIRegisterMsg($WM_COMMAND, "SchildKlick")
GUIRegisterMsg($WM_MOUSEACTIVATE, "SchildNichtAktivieren")
; 9.12.26: Explorer- und FreeCommander-Fenster mit Patientenordnern nach [Dokumente] ExplorerZu= Minuten schliessen,
; gleich wer sie geoeffnet hat
AdlibRegister("DokFensterZu", 60000)
; Strg+Alt+Esc auch als Hotkey des Systems: haengt MOReiter in einer Aufgabe, hat Windows den Hook evtl.
; schon abgehaengt (dann kaeme Alt+Esc, Fensterwechsel, durch); laeuft der Hook, schluckt er die Taste vorher
HotKeySet("^!{ESC}", "NeustartTaste")
; der Hinweis der alten Instanz verschwindet mit ihr: hier 3 s lang bestaetigen
If $CmdLine[0] > 0 And $CmdLine[1] = "Neustart" Then Hinweis("MOReiter neu gestartet")
Local $erneuert = TimerInit()
; kurzes Sleep, damit der Hook die Tastatur nicht spuerbar verzoegert
While 1
	Sleep(10)
	; zurueckgehaltenes b ohne rechtzeitiges e: doch noch an Medical Office
	If $gBEOffen And TimerDiff($gBEOffen) > $gBEZeit Then
		$gBEOffen = 0
		BENachliefern()
	EndIf
	; b, e und danach Ruhe: jetzt den Brief einfuegen
	If $gBEZweitOffen And TimerDiff($gBEZweitOffen) > $gBENachPause Then
		$gBEZweitOffen = 0
		If $gLaeuft <> "" Then $gBesetzt = $gBEAufgabe
		$gAufgabe = $gBEAufgabe
	EndIf
	; 6.12.26: Zuckerportal nur einmal getippt: nach der Doppeltipp-Zeit nur zeigen
	If $gDoppelAufgabe <> "" And $gAufgabe = "" And TimerDiff($gDoppelZeit) > $gDoppelMs Then
		If $gDoppelKlick Then
			$gKlickAufgabe = $gDoppelAufgabe
		Else
			$gAufgabe = $gDoppelAufgabe
		EndIf
		$gDoppelAufgabe = ""
		$gDoppelKlick = False
	EndIf
	; 31.12.26: angeklicktes Schildchen, sobald die Maustaste los ist (1, 2 = linke, rechte Taste, evtl. vertauscht); sonst kaeme
	; das Loslassen nach dem Ausblenden im Fenster darunter an und stoerte eigene Mausklicks der Aufgabe
	If $gKlickAufgabe <> "" And $gAufgabe = "" And Not (Gedrueckt(1) Or Gedrueckt(2)) Then SchildAusloesen()
	; Tastensperre nie ueber das Ende der Aufgabe hinaus
	If $gTastenSperre And $gLaeuft = "" And $gAufgabe = "" Then $gTastenSperre = False
	; 15.12.26: nach der Anmeldung in MO die Aufgabe wiederholen, die MO gebraucht hat (s. MOStarten)
	If $gNachAnmeldung <> "" And $gAufgabe = "" And $gLaeuft = "" Then NachAnmeldungPruefen()
	If $gAufgabe <> "" Then
		Local $aufgabe = $gAufgabe
		$gAufgabe = ""
		; eine andere Taste: die gemerkte Aufgabe nicht mehr nachholen
		If $gNachAnmeldung <> "" And $aufgabe <> $gNachAnmeldung Then $gNachAnmeldung = ""
		$gLaeuft = $aufgabe
		$gLaeuftZeit = TimerInit()
		$gMeldung = ""
		Local $ok = Ausfuehren($aufgabe)
		; lange Aufgaben ins Protokoll (Aufrufe.log), um ein Haengen nachvollziehen zu koennen
		If TimerDiff($gLaeuftZeit) > 5000 Then Protokoll("Aufgabe " & $aufgabe & ": " & Round(TimerDiff($gLaeuftZeit) / 1000) & _
				" s, " & ($ok ? "erledigt" : "Fehler (" & $gMeldung & ")"))
		If $aufgabe = "Abhaken" And Not $ok And $gAufrufProtokoll Then Protokoll("Abhaken abgebrochen: " & _
				(($gMeldung = "") ? "ohne Meldung" : $gMeldung) & "; Vordergrund " & VordergrundText())
		$gLaeuft = ""
		$gHaltStart = 0
		$gEinblendungVersucht = False
	EndIf
	NummerPruefen()
	EinblendungPruefen()
	DiagEnterPruefen()
	If $gHilfe Then HilfePruefen()
	EditorNachVorn()
	; Strg+Alt+M ohne P/K: Hinweis wieder weg
	If $gMetAnzeige And (Not $gMetWarten Or TimerDiff($gMetWarten) >= $MetWartenMs) Then
		$gMetWarten = 0
		$gMetAnzeige = False
		ToolTip("")
	EndIf
	; Strg+Alt+B ohne M: Hinweis wieder weg
	If $gBAnzeige And (Not $gBWarten Or TimerDiff($gBWarten) >= $MetWartenMs) Then
		$gBWarten = 0
		$gBAnzeige = False
		ToolTip("")
	EndIf
	TasteADurchPruefen()
	If $gProtokoll <> "" Then ProtokollSchreiben()
	If UBound($gAblagen) And TimerDiff($gAblagenGeprueft) > 2000 Then AblagenPruefen()
	; Windows entfernt einen Hook stillschweigend, wenn er einmal zu langsam antwortet (z.B. bei hoher
	; Last, Sperren, Aufwachen), das Programm liefe dann taub weiter; daher regelmaessig neu einhaengen
	If TimerDiff($erneuert) > 5000 Then
		HookErneuern()
		$erneuert = TimerInit()
	EndIf
WEnd

; haengt den neuen Hook ein, bevor der alte entfernt wird, damit keine Taste verloren geht
Func HookErneuern()
	Local $neu = _WinAPI_SetWindowsHookEx($WH_KEYBOARD_LL, DllCallbackGetPtr($gRueckruf), _WinAPI_GetModuleHandle(0))
	$gErneuertZeit = TimerInit()
	$gErneuertOk = ($neu <> 0)
	If $neu = 0 Then Return False
	Local $alt = $gHook
	$gHook = $neu
	If $alt Then _WinAPI_UnhookWindowsHookEx($alt)
	Return True
EndFunc

Func HookEntfernen()
	If $gHook Then _WinAPI_UnhookWindowsHookEx($gHook)
EndFunc

; faengt linke Alt + Strg [+ Umsch] + eigene Taste ab; alles andere, auch AltGr, geht unveraendert weiter
Func TastenHook($nCode, $wParam, $lParam)
	$gHookZeit = TimerInit()
	If $nCode >= 0 Then
		Local $kb = DllStructCreate($tagKBDLLHOOKSTRUCT, $lParam)
		; selbst eingespeiste Tasten (ModifierAus, TasteEinspeisen) unbesehen weiter, sonst loeste
		; z.B. das fuer Strg+Alt+T gesendete Alt+T bei noch gehaltenem Strg+Alt erneut Termine aus
		If $kb.dwExtraInfo = $Kennung Then Return _WinAPI_CallNextHookEx($gHook, $nCode, $wParam, $lParam)
		Local $vk = $kb.vkCode
		; Strg/Alt mitverfolgen, eigene eingespeiste Ereignisse nicht
		If $vk >= 0xA2 And $vk <= 0xA4 And $kb.dwExtraInfo <> $Kennung Then
			Local $unten = Not ($wParam = $WM_KEYUP Or $wParam = $WM_SYSKEYUP)
			If Not $unten Then
				$gAltGrVerdacht = False
			ElseIf Not $gGehaltenMod[$vk - 0xA2] Then
				; neu gedrueckt (nicht die automatische Wiederholung): AltGr einer Fernsteuerung?
				; 0x10 = LLKHF_INJECTED, die echte Tastatur bleibt unberuehrt
				Local $strg = ($vk <> 0xA4), $andere = $strg ? $gGehaltenMod[2] : ($gGehaltenMod[0] Or $gGehaltenMod[1])
				If $strg Then
					$gStrgZeit = TimerInit()
				Else
					$gAltZeit = TimerInit()
					$gAltScan = BitAND($kb.flags, 0x10) ? $kb.scanCode : 0
				EndIf
				If $andere And $gAltGrAbstand > 0 And BitAND($kb.flags, 0x10) And $gAltScan = 0x38 _
						And TimerDiff($strg ? $gAltZeit : $gStrgZeit) <= $gAltGrAbstand Then $gAltGrVerdacht = True
			EndIf
			; 9.12.26: Doppeltipp Strg+Alt (s. $gTippBeginn): ein Tipp beginnt mit dem ersten gedrueckten Strg/Alt
			If $unten And Not ($gGehaltenMod[0] Or $gGehaltenMod[1] Or $gGehaltenMod[2]) Then
				$gTippBeginn = 0
				$gTippSauber = True
			EndIf
			$gGehaltenMod[$vk - 0xA2] = $unten
			If $unten And $gTippBeginn = 0 And ($gGehaltenMod[0] Or $gGehaltenMod[1]) And $gGehaltenMod[2] Then $gTippBeginn = TimerInit()
			; AltGr einer Fernsteuerung ist kein Tipp
			If $gAltGrVerdacht Then $gTippSauber = False
			If Not ($gGehaltenMod[0] Or $gGehaltenMod[1] Or $gGehaltenMod[2]) Then
				$gLosGemeldet = False
				; Tipp zu Ende: kurz, beide gehalten, keine andere Taste dabei
				If Not $unten Then
					If $gDoppelEinblendung > 0 And $gTippBeginn And $gTippSauber And TimerDiff($gTippBeginn) < $gDoppelEinblendung Then
						If $gTippErst And TimerDiff($gTippErst) <= $gDoppelEinblendung Then
							$gTippErst = 0
							$gEinblendungFest = TimerInit()
						Else
							$gTippErst = TimerInit()
						EndIf
					Else
						$gTippErst = 0
					EndIf
					$gTippBeginn = 0
				EndIf
			EndIf
		ElseIf Not ($wParam = $WM_KEYUP Or $wParam = $WM_SYSKEYUP) Then
			; jede andere Taste (auch Umsch, AltGr, Windowstaste) macht den laufenden und den ersten Tipp ungueltig
			$gTippSauber = False
			$gTippErst = 0
		EndIf
		If $gTastenProtokoll Then TasteProtokollieren($kb, $wParam)
		If $wParam = $WM_KEYUP Or $wParam = $WM_SYSKEYUP Then
			; zum geschluckten Druecken auch das Loslassen schlucken
			If StringInStr($gUnten, "," & $vk & ",") Then
				$gUnten = StringReplace($gUnten, "," & $vk & ",", "", 1)
				Return 1
			EndIf
			; Strg bzw. linke Alt losgelassen: Ziffernfolge der oberen Reihe ist zu Ende
			If $vk = 0xA2 Or $vk = 0xA3 Or $vk = 0xA4 Then $gFolge = ""
			If $vk = $gGehalten Then
				$gGehalten = 0
				Return 1
			EndIf
		Else
			; Ruhe vor dieser Taste (fuer b, e), automatische Wiederholung und Strg/Alt/Umsch zaehlen nicht als Tippen
			Local $ruhe = TimerDiff($gTasteZeit)
			If Not (($vk >= 0x10 And $vk <= 0x12) Or ($vk >= 0xA0 And $vk <= 0xA5)) And Not StringInStr($gUnten, "," & $vk & ",") Then $gTasteZeit = TimerInit()
			; Tastensperre (Brief einfuegen): echte Tasten kaemen sonst mitten in die eingespeisten (z.B. als Strg+E in
			; Word/LibreOffice) bzw. in gerade gewechselte Fenster; Esc bricht ab, Strg+Alt+Esc startet neu. Das Loslassen
			; geht weiter, damit nichts haengen bleibt
			If $gTastenSperre Then
				If $vk = 0x1B Then
					If StrgAlt() Then
						$gNeustartWeg = "Hook"
						$gNeustart = True
					Else
						$gSucheAbbruch = True
					EndIf
				EndIf
				Return 1
			EndIf
			; b, e in der Karteikarte: das b wird zurueckgehalten; folgt rechtzeitig das e, wird der Brief eingefuegt,
			; sonst kommen das b und die naechste Taste in dieser Reihenfolge doch noch an
			; nach b, e noch eine Taste innerhalb NachPause (z.B. "bew", Autotext Bewegung): alle drei an Medical Office
			If $gBEZweitOffen Then
				If $vk = $gBEZweit Then Return 1 ; automatische Wiederholung des gehaltenen e
				$gBEZweitOffen = 0
				BENachliefern(True)
				DllCall("user32.dll", "none", "keybd_event", "byte", $vk, "byte", $kb.scanCode, "dword", BitAND($kb.flags, 1), "ulong_ptr", $Kennung)
				Return 1
			EndIf
			If $gBEOffen Then
				If $vk = $gBEErst Then Return 1 ; automatische Wiederholung des gehaltenen b
				Local $beZeit = TimerDiff($gBEOffen)
				$gBEOffen = 0
				If $vk = $gBEZweit And $beZeit <= $gBEZeit And OhneModifier() Then
					If Not StringInStr($gUnten, "," & $vk & ",") Then $gUnten &= "," & $vk & ","
					; erst nach NachPause ohne weitere Taste (Hauptschleife), sonst sofort
					If $gBENachPause > 0 Then
						$gBEScan2 = $kb.scanCode
						$gBEZweitOffen = TimerInit()
						Return 1
					EndIf
					If $gLaeuft <> "" Then $gBesetzt = $gBEAufgabe
					$gAufgabe = $gBEAufgabe
					Return 1
				EndIf
				BENachliefern()
				; die jetzige Taste hinter dem b nochmals einspeisen (ihr Loslassen kommt dann von selbst)
				DllCall("user32.dll", "none", "keybd_event", "byte", $vk, "byte", $kb.scanCode, "dword", BitAND($kb.flags, 1), "ulong_ptr", $Kennung)
				Return 1
			EndIf
			; nicht, solange nach Strg+Alt+B bzw. Strg+Alt+M die zweite Taste erwartet wird (sonst finge die Folge
			; m, ae das kleine m von Strg+Alt+B, m ab; mit Umschalt ging es, weil die Folge nur ohne Modifier greift)
			If Not ($gBWarten And TimerDiff($gBWarten) < $MetWartenMs) And Not ($gMetWarten And TimerDiff($gMetWarten) < $MetWartenMs) _
					And FolgeBeginn($vk) And $gBEZeit > 0 And $ruhe >= $gBEVorPause And $gLaeuft = "" And $gAufgabe = "" And OhneModifier() And KarteiFokus() Then
				If Not StringInStr($gUnten, "," & $vk & ",") Then $gUnten &= "," & $vk & ","
				$gBEScan = $kb.scanCode
				$gBEOffen = TimerInit()
				Return 1
			EndIf
			; Ziffernblock bei Strg+Alt: Ziffer an die Nummer haengen, gewaehlt wird beim Loslassen
			; (NummerPruefen); geschluckt, damit auch keine Alt+Ziffernblock-Zeichencodes entstehen
			; in der Diagnoseerfassung ebenso die obere Ziffernreihe (ohne Umschalt, das ist dort frei)
			Local $z = ZifferVon($vk, $kb.flags), $oben = False
			If $z < 0 And $vk >= 0x30 And $vk <= 0x39 And StrgAlt() And DiagAktiv() And Not Gedrueckt(0x10) Then
				$z = $vk - 0x30
				$oben = True
			EndIf
			If $z >= 0 And StrgAlt() Then
				; schon gedrueckt: automatische Wiederholung
				If Not StringInStr($gUnten, "," & $vk & ",") Then
					$gUnten &= "," & $vk & ","
					If $gNummer = "" Then
						$gNummerZiel = DiagAktiv() ? "Diagnose" : "Filter"
						$gNummerOben = $oben
					EndIf
					If StringLen($gNummer) < 3 Then $gNummer &= $z
				EndIf
				Return 1
			EndIf
			; Strg+Alt+Esc in jedem Programm: neu starten; nicht ueber $gAufgabe, das wartet auf die laufende Aufgabe
			; Esc waehrend Strg+Umsch+F/G: nur die Suche abbrechen, nicht an Medical Office weitergeben (meldet sonst ab)
			If $vk = 0x1B And $gSucheLaeuft Then
				$gSucheAbbruch = True
				If Not StringInStr($gUnten, "," & $vk & ",") Then $gUnten &= "," & $vk & ","
				Return 1
			EndIf
			If $vk = 0x1B And StrgAlt() Then
				$gNeustartWeg = "Hook"
				$gNeustart = True
				Return 1
			EndIf
			; auch kuenstlich erzeugte Tasten (LLKHF_INJECTED) auswerten: RemotePC, TeamViewer u.ae.
			; liefern alle Tasten so; MOReiter selbst sendet nie Strg+Alt+Taste
			; automatische Wiederholung beim Festhalten schlucken, auch wenn die Taste im jetzt aktiven Fenster nichts
			; mehr bedeutet (Strg+Alt+V im Briefversand: das Fenster schliesst sich, ModifierAus hat Strg/Alt schon
			; losgelassen gemeldet, die Wiederholungen kaemen sonst als V bzw. Strg+V in der Karteikarte an); nur
			; innerhalb 1 s, weil Fernsteuerungen das Loslassen manchmal verschlucken und die Taste sonst taub bliebe
			If $vk = $gGehalten And TimerDiff($gGehaltenZeit) < 1000 Then
				$gGehaltenZeit = TimerInit()
				Return 1
			EndIf
			; nach Strg+Alt+M waehlt die naechste Taste: P privat, K Kasse, Esc bricht ab, jede andere beendet das Warten
			If $gMetWarten And Not (($vk >= 0x10 And $vk <= 0x12) Or ($vk >= 0xA0 And $vk <= 0xA5)) Then
				Local $mWarte = TimerDiff($gMetWarten) < $MetWartenMs
				$gMetWarten = 0
				If $mWarte And ($vk = 0x50 Or $vk = 0x4B Or $vk = 0x1B) Then
					If Not StringInStr($gUnten, "," & $vk & ",") Then $gUnten &= "," & $vk & ","
					$gAufgabe = ($vk = 0x1B) ? "Metformin:Abbruch" : (($vk = 0x50) ? "Metformin:p" : "Metformin:k")
					Return 1
				EndIf
			EndIf
			; nach Strg+Alt+B waehlt die naechste Taste: M BMI, Esc bricht ab, jede andere beendet das Warten
			; (Strg+Alt duerfen dabei gehalten bleiben, Strg+Alt+M ist dann nicht der Metforminplan)
			If $gBWarten And Not (($vk >= 0x10 And $vk <= 0x12) Or ($vk >= 0xA0 And $vk <= 0xA5)) Then
				Local $bWarte = TimerDiff($gBWarten) < $MetWartenMs
				$gBWarten = 0
				If $bWarte And ($vk = 0x4D Or $vk = 0x1B) Then
					If Not StringInStr($gUnten, "," & $vk & ",") Then $gUnten &= "," & $vk & ","
					$gAufgabe = ($vk = 0x1B) ? "BWahl:Abbruch" : "BMI"
					Return 1
				EndIf
			EndIf
			; Enter in der 1. Stufe der Diagnoseerfassung: geht an Medical Office, DiagEnterPruefen schaut danach, ob die Liste
			; leer blieb (dann Diagnosesuche)
			If $vk = 0x0D And OhneModifier() And _WinAPI_GetClassName(_WinAPI_GetForegroundWindow()) = $DiagKlasse1 Then $gDiagEnter = TimerInit()
			Local $aufgabe = HookAufgabe($vk)
			If $aufgabe = "MetforminWahl" Then $gMetWarten = TimerInit()
			If $aufgabe = "BWahl" Then $gBWarten = TimerInit()
			; Strg, Alt, Umsch selbst nicht, sonst stuende beim Neustart nur das Druecken von Strg+Alt da
			If Not (($vk >= 0x10 And $vk <= 0x12) Or ($vk >= 0xA0 And $vk <= 0xA5)) Then $gHookLetzte = "Taste " & Hex($vk, 2) & " -> """ & $aufgabe & """, " & BriefTastenStand() & ", LosGemeldet " & $gLosGemeldet
			If $aufgabe <> "" Then
				; 6.12.26: Zuckerportal (Strg+L ..., Strg+Z; ausserhalb von Medical Office Alt+Umsch+L ...): der erste Tipp
				; wartet auf einen zweiten (Hauptschleife); kommt er rechtzeitig, wird auch heruntergeladen
				If DoppelBar($aufgabe) Then
					$gDoppelKlick = False
					$gGehalten = $vk
					$gGehaltenZeit = TimerInit()
					If $gDoppelAufgabe = $aufgabe And TimerDiff($gDoppelZeit) <= $gDoppelMs Then
						$gDoppelAufgabe = ""
						$aufgabe = "Doppelt:" & $aufgabe
					Else
						$gDoppelAufgabe = $aufgabe
						$gDoppelZeit = TimerInit()
						Return 1
					EndIf
				EndIf
				If $gLaeuft <> "" Then $gBesetzt = $aufgabe
				$gGehalten = $vk
				$gGehaltenZeit = TimerInit()
				$gAufgabe = FolgeAufgabe($vk, $aufgabe)
				Return 1
			EndIf
		EndIf
	EndIf
	Return _WinAPI_CallNextHookEx($gHook, $nCode, $wParam, $lParam)
EndFunc

; Aufgabe zur Taste $vk, falls gerade Strg + linke Alt (ohne AltGr) gehalten werden, sonst ""
Func HookAufgabe($vk)
	; Alt+Pfeil hoch/runter (ohne Strg und Umschalt) nur in der Tagesuebersicht
	If ($vk = 0x26 Or $vk = 0x28) And AltAllein() And Not Gedrueckt(0x10) And TagesAktiv() Then Return ($vk = 0x26) ? "BereichHoch" : "BereichRunter"
	; 26.11.26: Alt+O dort: Knopf "Offene To-Dos"
	If $vk = 0x4F And AltAllein() And Not Gedrueckt(0x10) And TagesAktiv() Then Return "OffeneToDosKlick"
	; 9.12.26: Alt+G im Hauptfenster von Medical Office: Suchfeld der Kopfleiste ("gehe zu" Patient)
	If $vk = 0x47 And AltAllein() And Not Gedrueckt(0x10) And MOAktiv() Then Return "GeheZu"
	; Esc allein im Briefversand: Abbrechen
	If $vk = 0x1B And Not (Gedrueckt(0x10) Or Gedrueckt(0x11) Or Gedrueckt(0x12) Or Gedrueckt(0x5B) Or Gedrueckt(0x5C)) _
			And BriefAktiv() Then Return "Brief:Abbrechen"
	; im Editor: F2 allein speichern und schliessen, Strg+Umsch+S speichern unter, Alt+D Datei-Menue
	If $vk = 0x71 And Not (Gedrueckt(0x10) Or Gedrueckt(0x11) Or Gedrueckt(0x12) Or Gedrueckt(0x5B) Or Gedrueckt(0x5C)) _
			And EditorAktiv() Then Return "Editor:Speichern"
	If $vk = 0x53 And StrgAllein() And Gedrueckt(0x10) And EditorAktiv() Then Return "Editor:SpeichernUnter"
	If $vk = 0x44 And AltAllein() And Not Gedrueckt(0x10) And EditorAktiv() Then Return "Editor:Datei"
	; im Medikamentenkatalog: Alt+W klappt "Alle Wirkstaerken" auf
	If $vk = 0x57 And AltAllein() And Not Gedrueckt(0x10) And KatalogAktiv() Then Return "Katalog:Wirkstaerke"
	; 26.11.26: dort ausserdem Alt+F/L/M Favoriten/Alle/Meistgenutzt, Alt+R "nur rabattierte", Alt+S Schliessen,
	; Alt+Umsch+M erster Eintrag der Liste, Strg+F Suchfeld
	If AltAllein() And KatalogAktiv() Then
		If Gedrueckt(0x10) Then Return ($vk = 0x4D) ? "Katalog:Erster" : ""
		Switch $vk
			Case 0x46
				Return "Katalog:Favoriten"
			Case 0x4C
				Return "Katalog:Alle"
			Case 0x4D
				Return "Katalog:Meistgenutzt"
			Case 0x52
				Return "Katalog:Rabattiert"
			Case 0x53
				Return "Katalog:Schliessen"
			Case 0x50
				Return "Katalog:Produkte"
		EndSwitch
	EndIf
	If $vk = 0x46 And StrgAllein() And Not Gedrueckt(0x10) And KatalogAktiv() Then Return "Katalog:Suchen"
	; 6.12.26: FreeCommander bzw. Explorer mit einem Patientenordner (s. FremdPruefen): Alt+Buchstabe wie im
	; Patientenlaufzettel, Strg+Alt+D Explorer, Strg+Alt+J Sprungmenue
	; 13.12.26: Alt+1 ... Alt+0 in der Rechtschreibtabelle (s. BeispielFenster): n-tes Beispiel der Zeile in Medical Office
	If $vk >= 0x30 And $vk <= 0x39 And AltAllein() And Not Gedrueckt(0x10) And BeispielFenster() Then _
			Return "Beispiel:" & (($vk = 0x30) ? 10 : $vk - 0x30)
	If $gFremdOrt <> "" Then
		Local $fremd = FremdTaste($vk)
		If $fremd <> "" Then Return $fremd
	EndIf
	; Strg[+Umsch]+Buchstabe aus [Aufrufe], nur in Medical Office und nicht in einem Eingabefeld
	If UBound($gAufrufe) > 0 And StrgAllein() Then
		For $i = 0 To UBound($gAufrufe) - 1
			If $vk = $gAufrufe[$i][1] And Gedrueckt(0x10) = $gAufrufe[$i][2] Then
				Local $mo = MOAktiv(), $text = $mo ? TextFokus() : False
				If $gAufrufProtokoll Then Protokoll($gAufrufe[$i][0] & ": " & ($mo ? "Medical Office" : "nicht Medical Office (" & _
						_WinAPI_GetClassName(_WinAPI_GetForegroundWindow()) & " """ & _WinAPI_GetWindowText(_WinAPI_GetForegroundWindow()) & """)") & _
						($mo ? ", " & $gFokusInfo : "") & " -> " & (($mo And (Not $text Or $gAufrufe[$i][3] = "Datum" Or $gAufrufe[$i][3] = "Typ")) ? "Aufruf" : "durchgelassen"))
				; 16.12.26: Strg+I im Filter "Diagnosen" der Karteikarte mit markierter Zeile: an Medical Office (inaktiviert dort
				; die Diagnose); ist der Name des gewaehlten Filters noch nicht gelesen, erst nach der Texterkennung (StrgIFilter)
				If $mo And Not $text And $vk = 0x49 And Not Gedrueckt(0x10) Then
					Local $durch = StrgIDurch()
					If $gAufrufProtokoll Then Protokoll("Strg+I: " & $gStrgIInfo)
					If $durch = 1 Then ExitLoop
					If $durch = -1 Then Return "StrgIFilter:" & $i
				EndIf
				If $mo And Not $text Then Return "Aufruf:" & $i
				; Strg+Umsch+G=Datum und Strg+Umsch+F=Typ auch aus einem Eingabefeld (z.B. "Suchtext" der Karteikarte, wo der Cursor oft steht)
				If $mo And ($gAufrufe[$i][3] = "Datum" Or $gAufrufe[$i][3] = "Typ") Then Return "Aufruf:" & $i
				; Befehlszeilen mit {pat} (Laufzettel, FreeCommander ...) und Portale (Strg+O Onlinebefunde ...) auch
				; in der Tagesuebersicht, mit dem Patienten der markierten Zeile (aus der Statuszeile)
				If TagesAufruf($gAufrufe[$i][3]) And TagesAktiv() Then Return "Aufruf:" & $i
				; Strg+S auch in der Patientenliste von Smart Pix (Geburtsdatum nachtragen)
				If $gAufrufe[$i][3] = "SmartPix" And SmartPixListeAktiv() Then Return "Aufruf:" & $i
				ExitLoop
			EndIf
		Next
	EndIf
	If Not StrgAlt() Then Return ""
	Local $kalib = Gedrueckt(0x10)
	; Ue: Medikationsplan als XML (Karteikarte in Medical Office, FreeCommander, Explorer)
	If $vk = $gUeVk Then
		If $kalib Then Return ""
		If MOAktiv() Then Return "BMP:MO"
		Local $kl = _WinAPI_GetClassName(_WinAPI_GetForegroundWindow())
		If StringLeft($kl, 13) = "FreeCommander" Then Return "BMP:FC"
		If $kl = "CabinetWClass" Then Return "BMP:Explorer"
		Return ""
	EndIf
	If $vk = 0x44 And $kalib Then Return "Fensterliste" ; D
	If BriefAktiv() Then
		Local $brief = BriefTaste($vk)
		If $brief <> "" Then Return $kalib ? "" : "Brief:" & $brief
	EndIf
	Switch $vk
		Case 0x4B ; K
			Return $kalib ? "Kalib:Kartei" : "Wechsel"
		Case 0x4C ; L
			Return $kalib ? "Kalib:Krankenblatt" : "Krankenblatt"
		Case 0x50 ; P
			Return $kalib ? "Kalib:ePA" : "ePAWechsel"
		Case 0x41 ; A, in der Tagesuebersicht: abhaken bzw. Spalte "Bereich" kalibrieren
			If TagesAktiv() Then Return $kalib ? "KalibBereich" : "Abhaken"
			Return $kalib ? "Kalib:ePAAbr" : ""
		Case 0x48 ; H, nur in Medical Office
			Return ($kalib Or Not MOAktiv()) ? "" : "Hochladen"
		Case 0x55 ; U
			Return $kalib ? "" : "Unten"
		Case 0x54 ; T
			Return $kalib ? "" : "Termine"
		Case 0x44 ; D, nur in Medical Office (Strg+Alt+Umsch+D ist oben die Fensterliste)
			Return (MOAktiv() Or TagesAktiv()) ? "Explorer" : ""
		Case 0x4A ; J, 6.12.26: Sprungmenue zu den anderen Programmen mit diesem Patienten
			Return ($kalib Or Not (MOAktiv() Or TagesAktiv())) ? "" : "Sprungmenue"
		Case 0x70 ; F1
			Return $kalib ? "" : "Hilfe"
		Case 0x5A ; Z
			Return $kalib ? "" : "LetztePatienten"
		Case 0x20 ; Leertaste
			Return $kalib ? "" : "Menue"
		Case 0x4D ; M, nur in Medical Office: Metforminplan, P bzw. K folgt
			Return ($kalib Or Not MOAktiv()) ? "" : "MetforminWahl"
		Case 0x42 ; B, nur in Medical Office: M (BMI) folgt
			Return ($kalib Or Not MOAktiv()) ? "" : "BWahl"
		Case 0x53 ; S, nur in der Diagnoseerfassung: Diagnosesuche
			Return ($kalib Or Not DiagStufeAktiv()) ? "" : "Diagnosesuche"
	EndSwitch
	For $i = 0 To UBound($FilterTasten) - 1
		If $vk <> $FilterTasten[$i] Then ContinueLoop
		; in der Diagnoseerfassung waehlen dieselben Tasten die Diagnose-Kurzwahl (nichts zu kalibrieren)
		If DiagAktiv() Then Return $kalib ? "" : "Diagnose:" & $i
		Return ($kalib ? "KalibFilter:" : "Filter:") & $i
	Next
	Return ""
EndFunc

; Strg + linke Alt gehalten, aber nicht AltGr (kommt als linke Strg + rechte Alt)
Func StrgAlt()
	; AltGr einer Fernsteuerung (nach den selbst mitverfolgten Tasten, GetAsyncKeyState hinkt dem Hook
	; hinterher und meldete die gerade gedrueckte Alt noch als los)
	If $gAltGrVerdacht Then
		If ($gGehaltenMod[0] Or $gGehaltenMod[1]) And $gGehaltenMod[2] Then Return False
		$gAltGrVerdacht = False
	EndIf
	If $gLosGemeldet And TimerDiff($gLosZeit) > 10000 Then $gLosGemeldet = False
	If $gLosGemeldet Then Return ($gGehaltenMod[0] Or $gGehaltenMod[1]) And $gGehaltenMod[2] And Not Gedrueckt(0xA5)
	Return (Gedrueckt(0xA2) Or Gedrueckt(0xA3)) And Gedrueckt(0xA4) And Not Gedrueckt(0xA5)
EndFunc

; Strg ohne Alt und Windowstaste
Func StrgAllein()
	Return Gedrueckt(0x11) And Not (Gedrueckt(0x12) Or Gedrueckt(0x5B) Or Gedrueckt(0x5C))
EndFunc

; hat im Vordergrundfenster ein Eingabefeld den Fokus (blinkender Textcursor oder Klasse wie Edit, Memo,
; Combo)? Dort behalten Strg+A, Strg+P usw. ihre gewohnte Bedeutung; $gFokusInfo beschreibt den Fokus
Func TextFokus()
	$gFokusInfo = "Fokus unbekannt"
	Local $gti = DllStructCreate("dword cbSize;dword flags;hwnd hwndActive;hwnd hwndFocus;hwnd hwndCapture;" & _
			"hwnd hwndMenuOwner;hwnd hwndMoveSize;hwnd hwndCaret;long left;long top;long right;long bottom")
	DllStructSetData($gti, "cbSize", DllStructGetSize($gti))
	Local $tid = _WinAPI_GetWindowThreadProcessId(_WinAPI_GetForegroundWindow(), 0)
	Local $r = DllCall("user32.dll", "bool", "GetGUIThreadInfo", "dword", $tid, "struct*", $gti)
	If @error Or Not $r[0] Then Return False
	Local $f = DllStructGetData($gti, "hwndFocus"), $kl = $f ? _WinAPI_GetClassName($f) : ""
	; 1 = GUI_CARETBLINKING; ein bloss angelegter, unsichtbarer Textcursor zaehlt nicht
	Local $cursor = BitAND(DllStructGetData($gti, "flags"), 1) <> 0
	$gFokusInfo = "Fokus " & ($f ? $kl : "keiner") & ($cursor ? ", Textcursor" : "")
	Return $cursor Or ($f And StringRegExp($kl, "(?i)edit|memo|rich|combo"))
EndFunc

; 16.12.26: Strg+I in der Karteikarte an Medical Office durchlassen (dort: markierte Diagnose inaktivieren)? Ja (1), wenn
; der gewaehlte Filter links einer aus [Filter] StrgIDurch= (Vorgabe Diagnosen) ist und in der Liste eine Zeile markiert
; ist; nein (0); -1, wenn der Name des gewaehlten Filters noch nicht bekannt ist (dann merkt sich $gStrgIBereich das
; Rechteck seiner Beschriftung fuer StrgIFilter). Der gewaehlte Filter ist hellblau hinterlegt wie die markierte Zeile;
; seine Beschriftung wird an ihrer Pixel-Pruefsumme wiedererkannt ($gFilterNamen), gelesen nur einmal je Filter.
; Im Hook, muss schnell sein: nur Pixel, keine Texterkennung. Filter-Reiter unten werden nicht erkannt (dann 0)
; Aufruf in: HookAufgabe
Func StrgIDurch()
	$gStrgIInfo = "keine Karteikarte"
	Local $namen = Einst("Filter", "StrgIDurch", "Diagnosen")
	If StringStripWS($namen, 8) = "" Then Return 0
	Local $hGrid = KarteiListe(_WinAPI_GetForegroundWindow())
	If Not $hGrid Then Return 0
	Local $markiert
	KarteiMarkiertY($hGrid, $markiert)
	If Not $markiert Then
		$gStrgIInfo = "keine Zeile markiert"
		Return 0
	EndIf
	; die Karteikarte (TKarteikarteForm) enthaelt links die Filter und rechts die Liste
	Local $hForm = $hGrid
	For $i = 1 To 6
		$hForm = _WinAPI_GetParent($hForm)
		If Not $hForm Or _WinAPI_GetClassName($hForm) = "TKarteikarteForm" Then ExitLoop
	Next
	$gStrgIInfo = "keine Filter links"
	If Not $hForm Or _WinAPI_GetClassName($hForm) <> "TKarteikarteForm" Then Return 0
	Local $f = WinGetPos($hForm), $g = WinGetPos($hGrid)
	If Not IsArray($f) Or Not IsArray($g) Or $g[0] - $f[0] < 60 Then Return 0
	Opt("PixelCoordMode", 1)
	Local $m = PixelSearch($f[0] + 8, $g[1], $f[0] + 8, $g[1] + $g[3] - 3, $KbMarkiertFarbe, 6)
	If @error Then
		$gStrgIInfo = "kein Filter hinterlegt"
		Return 0
	EndIf
	; Beschriftung: ab dem Beginn der Hinterlegung (5 Pixel vom Rand; mit 12 fehlte der Stamm des D, gelesen wurde
	; "Piagnosen") bis vor die Bildlaufknoepfe rechts in der Filterleiste
	Local $x1 = $f[0] + 6, $y1 = $m[1] + 1, $x2 = $g[0] - 24, $y2 = $m[1] + 18
	Local $summe = PixelChecksum($x1, $y1, $x2, $y2)
	If Not IsObj($gFilterNamen) Then $gFilterNamen = ObjCreate("Scripting.Dictionary")
	If Not $gFilterNamen.Exists($summe) Then
		Local $b[5] = [$x1, $y1, $x2, $y2, $summe]
		$gStrgIBereich = $b
		$gStrgIInfo = "Name des gewaehlten Filters noch nicht gelesen"
		Return -1
	EndIf
	Local $name = $gFilterNamen.Item($summe)
	$gStrgIInfo = "Filter """ & $name & """, Zeile markiert"
	Return StrgIName($name, $namen) ? 1 : 0
EndFunc

; ist $name einer der Filter in $namen (Komma-getrennt; Gross/Klein und Leerzeichen egal, bei Namen ab 5 Zeichen
; darf die Texterkennung ein Zeichen falsch gelesen haben)?
; Aufruf in: StrgIDurch, StrgIFilter
Func StrgIName($name, $namen)
	Local $n = StringLower(StringStripWS($name, 8))
	If $n = "" Then Return False
	For $w In StringSplit($namen, ",", 2)
		Local $z = StringLower(StringStripWS($w, 8))
		If $n = $z Then Return True
		If StringLen($z) < 5 Or StringLen($n) <> StringLen($z) Then ContinueLoop
		Local $abw = 0
		For $k = 1 To StringLen($z)
			If StringMid($n, $k, 1) <> StringMid($z, $k, 1) Then $abw += 1
		Next
		If $abw <= 1 Then Return True
	Next
	Return False
EndFunc

; 16.12.26: Strg+I, waehrend der Name des gewaehlten Filters noch unbekannt war (StrgIDurch = -1): Beschriftung lesen und
; merken; ist es ein Filter aus [Filter] StrgIDurch=, Strg+I an Medical Office weitergeben, sonst den Aufruf Nr. $i
; Aufruf in: Ausfuehren
Func StrgIFilter($i)
	Local $b = $gStrgIBereich
	If Not IsArray($b) Then Return Aufruf($i)
	; noch derselbe Filter wie beim Druecken?
	If PixelChecksum($b[0], $b[1], $b[2], $b[3]) <> $b[4] Then Return Aufruf($i)
	Local $bild = @AppDataDir & "\MOReiter\Filtername.png"
	DirCreate(@AppDataDir & "\MOReiter")
	If Not FilterBild($bild, $b[0], $b[1], $b[2], $b[3]) Then Return Aufruf($i)
	If OcrBereit() <> "" Then Return Aufruf($i)
	Local $woerter = OcrLesen($bild)
	Local $err = @error
	OcrSpaeterBeenden()
	If $err Then Return Aufruf($i)
	Local $name = ""
	For $w In StringSplit(StringStripCR($woerter), @LF, 2)
		Local $t = StringSplit($w, ";", 2)
		If UBound($t) >= 4 Then $name &= (($name = "") ? "" : " ") & $t[3]
	Next
	If $name = "" Then Return Aufruf($i)
	If Not IsObj($gFilterNamen) Then $gFilterNamen = ObjCreate("Scripting.Dictionary")
	$gFilterNamen.Item($b[4]) = $name
	Local $durch = StrgIName($name, Einst("Filter", "StrgIDurch", "Diagnosen"))
	If $gAufrufProtokoll Then Protokoll("Strg+I: Filter """ & $name & """ gelesen -> " & ($durch ? "an Medical Office" : "Aufruf"))
	If Not $durch Then Return Aufruf($i)
	If Not MOAktiv() Then Return False
	TasteEinspeisen(0x49, False, True)
	Return True
EndFunc

; 16.12.26: Bildschirmrechteck $x1,$y1 - $x2,$y2 (Beschriftung eines hinterlegten Filters) fuer die Texterkennung als
; $datei: Graustufen, Hintergrund weiss, mit 12 Pixel weissem Rand (direkt vom Bildschirm las sie auf dem
; hellblauen Grund "Piagnosen" bzw. "anosen", der Wortanfang am Bildrand ging verloren)
; Aufruf in: StrgIFilter
Func FilterBild($datei, $x1, $y1, $x2, $y2)
	Local $hBmp = _ScreenCapture_Capture("", $x1, $y1, $x2, $y2, False)
	If Not $hBmp Then Return False
	_GDIPlus_Startup()
	Local $quelle = _GDIPlus_BitmapCreateFromHBITMAP($hBmp)
	_WinAPI_DeleteObject($hBmp)
	Local $w = _GDIPlus_ImageGetWidth($quelle), $h = _GDIPlus_ImageGetHeight($quelle), $rand = 12
	Local $ziel = _GDIPlus_BitmapCreateFromScan0($w + 2 * $rand, $h + 2 * $rand)
	Local $gr = _GDIPlus_ImageGetGraphicsContext($ziel)
	_GDIPlus_GraphicsClear($gr, 0xFFFFFFFF)
	_GDIPlus_GraphicsDispose($gr)
	For $y = 0 To $h - 1
		For $x = 0 To $w - 1
			Local $c = _GDIPlus_BitmapGetPixel($quelle, $x, $y)
			; Helligkeit (Schrift mit ClearType farbig gesaeumt) auf Grau gestreckt: bis 60 schwarz, ab 215 (Hintergrund
			; hellblau ca. 228) weiss; hart schwarz/weiss las die Texterkennung "Diagrosen"
			Local $l = (BitAND(BitShift($c, 16), 0xFF) + BitAND(BitShift($c, 8), 0xFF) + BitAND($c, 0xFF)) / 3
			Local $v = Int(($l - 60) * 255 / 155)
			If $v < 0 Then $v = 0
			If $v < 255 Then _GDIPlus_BitmapSetPixel($ziel, $x + $rand, $y + $rand, 0xFF000000 + $v * 0x10101)
		Next
	Next
	Local $ok = _GDIPlus_ImageSaveToFile($ziel, $datei)
	_GDIPlus_BitmapDispose($quelle)
	_GDIPlus_BitmapDispose($ziel)
	_GDIPlus_Shutdown()
	Return $ok
EndFunc

; Alt ohne Strg gehalten (wie StrgAlt nach ModifierAus an den selbst mitverfolgten Tasten)
Func AltAllein()
	If $gLosGemeldet And TimerDiff($gLosZeit) > 10000 Then $gLosGemeldet = False
	If $gLosGemeldet Then Return $gGehaltenMod[2] And Not ($gGehaltenMod[0] Or $gGehaltenMod[1])
	Return Gedrueckt(0x12) And Not Gedrueckt(0x11)
EndFunc

; meldet gehaltenes Strg und Alt Windows gegenueber als losgelassen, damit ein folgender echter
; Mausklick ohne sie ankommt, obwohl sie noch gedrueckt sind; der Hook erkennt Strg+Alt+Taste dann
; weiter an den selbst mitverfolgten Tasten. Alt zuerst, solange Strg noch gilt (dann ist es kein
; Alt allein, das die Menueleiste aufruft); das Loslassen der echten Tasten kommt spaeter doppelt an,
; was nichts ausloest.
Func ModifierAus()
	If Not (Gedrueckt(0x11) Or Gedrueckt(0x12)) Then Return
	AltMaskieren()
	$gLosGemeldet = True
	$gLosZeit = TimerInit()
	For $vk In StringSplit("164,165,163,162", ",", 2) ; LAlt, RAlt, RStrg, LStrg
		; 1 = KEYEVENTF_EXTENDEDKEY (rechte Tasten), 2 = KEYEVENTF_KEYUP
		If Gedrueckt(Int($vk)) Then DllCall("user32.dll", "none", "keybd_event", "byte", Int($vk), "byte", 0, _
				"dword", 2 + ((Int($vk) = 163 Or Int($vk) = 165) ? 1 : 0), "ulong_ptr", $Kennung)
	Next
EndFunc

; Ziffer 0-9 einer Ziffernblocktaste, -1 fuer andere Tasten; ohne NumLock liefert der Ziffernblock
; Pfeil- und Blaettertasten, die sich vom eigenen Pfeilblock nur durch das fehlende Extended-Bit
; (LLKHF_EXTENDED = 1) unterscheiden
Func ZifferVon($vk, $flags)
	If $vk >= 0x60 And $vk <= 0x69 Then Return $vk - 0x60
	If BitAND($flags, 1) Then Return -1
	Switch $vk
		Case 0x2D ; Einfg
			Return 0
		Case 0x23 ; Ende
			Return 1
		Case 0x28 ; Pfeil runter
			Return 2
		Case 0x22 ; Bild runter
			Return 3
		Case 0x25 ; Pfeil links
			Return 4
		Case 0x0C ; Clear
			Return 5
		Case 0x27 ; Pfeil rechts
			Return 6
		Case 0x24 ; Pos1
			Return 7
		Case 0x26 ; Pfeil hoch
			Return 8
		Case 0x21 ; Bild hoch
			Return 9
	EndSwitch
	Return -1
EndFunc

; Kartei, obere Ziffernreihe: die erste Ziffer waehlt wie gewohnt sofort (Taste 1 = Filter 1), jede
; weitere bei durchgehend gehaltenem Strg+Alt haengt sich an und waehlt den Filter mit der ganzen
; Nummer (1, 7 = Filter 17 wie Ziffernblock 17); liefert die auszufuehrende Aufgabe
Func FolgeAufgabe($vk, $aufgabe)
	If $vk < 0x30 Or $vk > 0x39 Or StringLeft($aufgabe, 7) <> "Filter:" Then
		$gFolge = ""
		Return $aufgabe
	EndIf
	Local $d = String($vk - 0x30)
	If $gFolge <> "" And StringLen($gFolge) < 3 _
			And TimerDiff($gFolgeZeit) < Int(Einst("Allgemein", "FolgeZeit", $defFolgeZeit)) Then
		$gFolge &= $d
		$aufgabe = "Filter:" & Int($gFolge)
	Else
		$gFolge = $d
	EndIf
	$gFolgeZeit = TimerInit()
	Return $aufgabe
EndFunc

; zeigt die getippte Nummer an und waehlt sie, sobald Strg oder Alt losgelassen ist
Func NummerPruefen()
	If $gNummer = "" Then Return
	If StrgAlt() Then
		If $gNummer <> $gNummerAngezeigt Then
			$gNummerAngezeigt = $gNummer
			AdlibUnRegister("HinweisWeg")
			ToolTip("Nr. " & $gNummer, Default, Default, "MOReiter")
		EndIf
		Return
	EndIf
	Local $n = Int($gNummer), $ziel = $gNummerZiel
	; einzelne 0 der oberen Reihe: wie die Taste 0 die 11. Kurzwahl
	If $gNummerOben And $gNummer = "0" Then $n = 10
	$gNummer = ""
	$gNummerAngezeigt = ""
	$gUnten = ""
	ToolTip("")
	; ab 0 gezaehlt wie die Tasten ^ 1 2 ...
	If $ziel = "Diagnose" Then Return DiagnoseWahl($n)
	Return FilterWahl($n)
EndFunc

; blendet nach $defEinblendung ms Halten von Strg+Alt (ohne Umschalt) die Nummern ein, beim
; Loslassen wieder aus; je Halten nur ein Versuch, weil die Knopfsuche Zeit kostet
Func EinblendungPruefen()
	; 31.12.26: Schildchen angeklickt: stehen lassen, bis die Maustaste los bzw. die Zeit fuer den Doppelklick um ist
	If $gKlickAufgabe <> "" Or ($gDoppelKlick And $gDoppelAufgabe <> "") Then Return
	; 9.12.26: nach Doppeltipp von Strg+Alt stehen die Schildchen ohne Halten, bis EinblendungDauer um ist, eine Taste
	; gedrueckt wurde oder ein anderes Fenster vorn ist (Strg+Alt+Taste blendet sie in Ausfuehren ohnehin aus)
	If $gEinblendungFest Then
		Local $vorn = _WinAPI_GetForegroundWindow()
		If $gFestWnd = 0 Then
			$gFestWnd = $vorn
			$gHaltStart = 0
			EinblendungWeg()
			EinblendungZeigen()
			$gEinblendungVersucht = True
			Return
		EndIf
		If TimerDiff($gEinblendungFest) < Int(Einst("Allgemein", "EinblendungDauer", $defEinblendungDauer)) _
				And TimerDiff($gTasteZeit) > TimerDiff($gEinblendungFest) And $vorn = $gFestWnd Then Return
		$gEinblendungFest = 0
		$gFestWnd = 0
		$gEinblendungVersucht = False
		If $gEinblendung Then EinblendungWeg()
		; haelt man Strg+Alt gerade (echte Tastatur), gilt wieder das Halten
		If StrgAlt() Then $gEinblendungVersucht = True
		Return
	EndIf
	If Not StrgAlt() Or Gedrueckt(0x10) Then
		$gHaltStart = 0
		$gEinblendungVersucht = False
		If $gEinblendung Then EinblendungWeg()
		Return
	EndIf
	If $gHaltStart = 0 Then $gHaltStart = TimerInit()
	Local $ms = Int(Einst("Allgemein", "Einblendung", $defEinblendung))
	If $ms <= 0 Or $gEinblendungVersucht Or TimerDiff($gHaltStart) < $ms Then Return
	$gEinblendungVersucht = True
	EinblendungZeigen()
EndFunc

; Schildchen "Nummer Taste" links an jeder Diagnose-Kurzwahl bzw. an jedem Filter der Kartei; ein
; einziges durchsichtiges Fenster (Farbschluessel Magenta) ueber dem Zielfenster
; 31.12.26: die Schildchen sind anklickbar (SchildKlick), daher ohne $WS_EX_TRANSPARENT; auf den durchsichtigen Flaechen gehen
; Klicks wegen des Farbschluessels weiter an das Fenster darunter
Func EinblendungZeigen()
	; $pos: linker Rand des Schildchens, Mitte y, Text, Mitte x (-1: linksbuendig angesetzt), Aufgabe bei Mausklick
	Local $hWnd = _WinAPI_GetForegroundWindow(), $pos[0][5]
	If BriefAktiv() Then
		BriefPositionen($hWnd, $pos)
	ElseIf DiagAktiv() Then
		Local $k = DiagKnoepfe($hWnd)
		If IsArray($k) Then
			$gEinblendungKnoepfe = $k
			ReDim $pos[UBound($k)][5]
			For $i = 0 To UBound($k) - 1
				$pos[$i][0] = $k[$i][3] + 2
				$pos[$i][1] = $k[$i][1]
				$pos[$i][2] = NummerText($i)
				$pos[$i][3] = -1
				$pos[$i][4] = "Diagnose:" & $i
			Next
		EndIf
		; S (Diagnosesuche) am Suchfeld
		KnopfPos($pos, DiagSuchfeld($hWnd), "S", "Diagnosesuche")
	ElseIf _WinAPI_GetClassName($hWnd) = $DiagKlasse2 Then
		KnopfPos($pos, DiagControl($hWnd, "TAlnumMemo", True), "S", "Diagnosesuche")
	ElseIf EditorAktiv() Then
		EditorPositionen($hWnd, $pos)
	ElseIf KatalogAktiv() Then
		KatalogPositionen($hWnd, $pos)
	ElseIf TagesAktiv() Then
		TagesPositionen($hWnd, $pos)
	ElseIf MOAktiv() Then
		MOPositionen($hWnd, $pos)
	ElseIf $gFremdOrt <> "" And $hWnd = $gFremdHwnd Then
		FremdPositionen($hWnd, $pos)
	EndIf
	Local $n = UBound($pos)
	If $n = 0 Then Return
	Local $f = WinGetPos($hWnd)
	If @error Then Return
	Local $g = GUICreate("MOReiter-Einblendung", $f[2], $f[3], $f[0], $f[1], $WS_POPUP, _
			BitOR($WS_EX_LAYERED, $WS_EX_TOOLWINDOW, $WS_EX_TOPMOST, $WS_EX_NOACTIVATE))
	GUISetBkColor(0xFF00FF, $g)
	; 1 = LWA_COLORKEY: Magenta ist durchsichtig
	DllCall("user32.dll", "bool", "SetLayeredWindowAttributes", "hwnd", $g, "dword", 0xFF00FF, "byte", 255, "dword", 1)
	ReDim $gSchilder[$n][2]
	For $i = 0 To $n - 1
		Local $t = $pos[$i][2]
		; mehrzeilig (@LF im Text): Mitte y bleibt; $SS_CENTERIMAGE liesse nur eine Zeile zu
		Local $zeilen = UBound(StringSplit($t, @LF, 2))
		$gSchilder[$i][0] = GUICtrlCreateLabel($t, $pos[$i][0] - $f[0], $pos[$i][1] - $f[1] - 8 * $zeilen, SchildBreite($t), 16 * $zeilen, _
				BitOR($SS_NOTIFY, $SS_CENTER, ($zeilen > 1) ? 0 : $SS_CENTERIMAGE))
		$gSchilder[$i][1] = $pos[$i][4]
		GUICtrlSetBkColor(-1, 0xFFE45C)
		GUICtrlSetColor(-1, 0x000000)
		GUICtrlSetFont(-1, 8.5, 700, 0, "Segoe UI")
		; 0 = Hand
		If $pos[$i][4] <> "" Then GUICtrlSetCursor(-1, 0)
	Next
	GUISetState(@SW_SHOWNOACTIVATE, $g)
	$gEinblendung = $g
	$gEinblendungWnd = $hWnd
EndFunc

Func EinblendungWeg()
	If $gEinblendung Then
		GUIDelete($gEinblendung)
		; bis der Bildschirm ohne die Schildchen neu gezeichnet ist, sonst stoeren sie Bildschirmpruefungen
		Sleep(50)
	EndIf
	$gEinblendung = 0
	$gEinblendungWnd = 0
	$gEinblendungKnoepfe = 0
	ReDim $gSchilder[0][2]
EndFunc

; 31.12.26: Mausklick auf ein Schildchen der Einblendung: dessen Aufgabe merken, ausgefuehrt wird sie in der Hauptschleife
; (SchildAusloesen). Bei Zuckerportalen wartet der erste Klick wie der erste Tipp auf einen zweiten (dann auch herunterladen)
; Aufruf in: WM_COMMAND (GUIRegisterMsg)
Func SchildKlick($hWnd, $iMsg, $wParam, $lParam)
	#forceref $iMsg, $lParam
	If Not $gEinblendung Or $hWnd <> $gEinblendung Then Return $GUI_RUNDEFMSG
	; 0 = STN_CLICKED, 1 = STN_DBLCLK (kommt statt des zweiten STN_CLICKED)
	If BitAND(BitShift($wParam, 16), 0xFFFF) > 1 Or $gKlickAufgabe <> "" Or $gAufgabe <> "" Or $gLaeuft <> "" Then Return $GUI_RUNDEFMSG
	Local $id = BitAND($wParam, 0xFFFF), $a = ""
	For $i = 0 To UBound($gSchilder) - 1
		If $gSchilder[$i][0] = $id Then $a = $gSchilder[$i][1]
	Next
	If $a = "" Then Return $GUI_RUNDEFMSG
	$gKlickWnd = $gEinblendungWnd
	If Not DoppelBar($a) Then
		; ein noch auf den zweiten Klick wartendes anderes Schildchen gilt nicht mehr
		$gDoppelAufgabe = ""
		$gDoppelKlick = False
		$gKlickAufgabe = $a
	ElseIf $gDoppelAufgabe = $a And TimerDiff($gDoppelZeit) <= $gDoppelMs Then
		$gDoppelAufgabe = ""
		$gDoppelKlick = False
		$gKlickAufgabe = "Doppelt:" & $a
	Else
		$gDoppelAufgabe = $a
		$gDoppelZeit = TimerInit()
		$gDoppelKlick = True
	EndIf
	Return $GUI_RUNDEFMSG
EndFunc

; 31.12.26: der Klick auf ein Schildchen soll das Zielfenster nicht aus dem Vordergrund nehmen
; Aufruf in: WM_MOUSEACTIVATE (GUIRegisterMsg)
Func SchildNichtAktivieren($hWnd, $iMsg, $wParam, $lParam)
	#forceref $iMsg, $wParam, $lParam
	; 3 = MA_NOACTIVATE
	If $gEinblendung And $hWnd = $gEinblendung Then Return 3
	Return $GUI_RUNDEFMSG
EndFunc

; 31.12.26: Aufgabe des angeklickten Schildchens an die Hauptschleife geben, als waere seine Taste gedrueckt worden
; Aufruf in: Hauptschleife
Func SchildAusloesen()
	Local $a = $gKlickAufgabe
	$gKlickAufgabe = ""
	$gEinblendungFest = 0
	$gFestWnd = 0
	; Strg+Alt sind beim Klicken meist noch gehalten: fuer die Aufgabe loslassen
	ModifierAus()
	If $gKlickWnd And _WinAPI_GetForegroundWindow() <> $gKlickWnd Then
		WinActivate($gKlickWnd)
		If Not WinWaitActive($gKlickWnd, "", 1) Then Return
	EndIf
	; wie im Hook: die naechste Taste waehlt P bzw. K
	If $a = "MetforminWahl" Then $gMetWarten = TimerInit()
	$gAufgabe = $a
EndFunc

; Beschriftung fuer Filter bzw. Diagnose-Kurzwahl Nr. $i: Ziffernblock-Nummer (ab 0), dahinter die
; direkte Taste, falls sie nicht gleich heisst
Func NummerText($i)
	Local $t = String($i)
	If $i < UBound($TastenNamen) And $TastenNamen[$i] <> $t Then $t &= " " & $TastenNamen[$i]
	Return $t
EndFunc

Func SchildBreite($t)
	Local $max = 0
	For $z In StringSplit($t, @LF, 2)
		If StringLen($z) > $max Then $max = StringLen($z)
	Next
	Return 7 * $max + 8
EndFunc

; haengt ein Schildchen mittig ueber dem Bildschirmpunkt $x,$y an $pos an; wirken zwei Tasten auf
; dieselbe Stelle, kommen sie auf ein gemeinsames Schildchen (ein Mausklick darauf loest die erste aus)
Func PosDazu(ByRef $pos, $x, $y, $text, $aufgabe)
	Local $n = UBound($pos)
	For $i = 0 To $n - 1
		If $pos[$i][3] >= 0 And Abs($pos[$i][3] - $x) <= 4 And Abs($pos[$i][1] - $y) <= 4 Then
			$pos[$i][2] &= " " & $text
			$pos[$i][0] = $pos[$i][3] - Int(SchildBreite($pos[$i][2]) / 2)
			Return
		EndIf
	Next
	ReDim $pos[$n + 1][5]
	$pos[$n][0] = $x - Int(SchildBreite($text) / 2)
	$pos[$n][1] = $y
	$pos[$n][2] = $text
	$pos[$n][3] = $x
	$pos[$n][4] = $aufgabe
EndFunc

; Medical Office Hauptfenster: K, L, P an den Reitern, auf die sie jetzt wirken, Z am Pfeil neben
; der Patientensuche, Leer am Menueknopf, H am Hochladen-Pfeil, dazu die Filter der Kartei
Func MOPositionen($hWnd, ByRef $pos)
	Local $hCtrl = ControlGetHandle($hWnd, "", Einst("Allgemein", "Control", $defCtrl))
	If Not @error And BitAND(WinGetState($hCtrl), 2) Then
		Local $p = WinGetPos($hCtrl), $x, $y
		If Not @error Then
			If HolPos(ReiterAktiv("Kartei", $hWnd, $hCtrl) ? "Krankenblatt" : "Kartei", $x, $y) Then PosDazu($pos, $p[0] + $x, $p[1] + $y, "K", "Wechsel")
			If HolPos("Krankenblatt", $x, $y) Then PosDazu($pos, $p[0] + $x, $p[1] + $y, "L", "Krankenblatt")
			If HolPos(ReiterAktiv("ePA", $hWnd, $hCtrl) ? "ePAAbr" : "ePA", $x, $y) Then PosDazu($pos, $p[0] + $x, $p[1] + $y, "P", "ePAWechsel")
		EndIf
	EndIf
	KnopfPos($pos, LetztePatKnopf($hWnd), "Z", "LetztePatienten")
	KnopfPos($pos, MOSuchfeld($hWnd), "Alt+G", "GeheZu")
	KnopfPos($pos, MenueKnopf($hWnd), "Leer", "Menue")
	Local $hGrid = KarteiListe($hWnd), $hx, $hy
	If $hGrid And HochladenStelle($hGrid, $hx, $hy) = "" Then PosDazu($pos, $hx, $hy, "H", "Hochladen")
	; U mitten auf die Kopfzeile der Karteikarte
	Local $g = $hGrid ? WinGetPos($hGrid) : 0
	If IsArray($g) Then
		PosDazu($pos, $g[0] + Int($g[2] / 2), $g[1] + Int($KbKopfHoehe / 2), "U", "Unten")
		; Strg+Umsch+G bzw. F unter den Spaltenkoepfen "Datum" und "Typ"
		KarteiSuchPos($pos, $g, "Datum", "Gehe zu:", 2)
		KarteiSuchPos($pos, $g, "Typ", "Suchen:", Int(Einst("Karteikarte", "TypAb", "98")))
	EndIf
	FilterPositionen($hWnd, $pos)
	AufrufPositionen($hWnd, $pos)
EndFunc

; Schildchen "Taste Programm" untereinander am rechten Rand: Strg+Alt+T und M, eine Zeile frei, die externen Aufrufe
; aus [Aufrufe], Strg+Alt+D, eine Zeile frei, die Benutzerskripte. Weg bleibt, was jetzt erkennbar nicht wirken wuerde: alle Aufrufe in einem
; Eingabefeld (die Taste bleibt dort beim Feld, s. Hook; Strg+Alt wirkt auch dort), einzelne nach AufrufAnwendbar,
; Strg+Alt+D ohne den Ordner der Patientendokumente
Func AufrufPositionen($hWnd, ByRef $pos)
	Local $f = WinGetPos($hWnd)
	If @error Then Return
	; ab der Unterkante der Reiterleiste, sonst etwa dort
	Local $y = $f[1] + 148
	Local $hCtrl = ControlGetHandle($hWnd, "", Einst("Allgemein", "Control", $defCtrl))
	If Not @error And BitAND(WinGetState($hCtrl), 2) Then
		Local $p = WinGetPos($hCtrl)
		If Not @error Then $y = $p[1] + $p[3] + 12
	EndIf
	Local $rechts = $f[0] + $f[2] - 18, $unten = $f[1] + $f[3] - 18
	RandSchild($pos, $rechts, $y, "Strg+Alt+T Termine kurz anzeigen", "Termine:Klick")
	RandSchild($pos, $rechts, $y, "Strg+Alt+M Metforminplan", "MetforminWahl")
	RandSchild($pos, $rechts, $y, "Strg+Alt+B, M BMI-Anzeige", "BMI")
	RandSchild($pos, $rechts, $y, "Strg+Alt+" & ChrW(220) & " Medikationsplan der markierten Zeile nach P:\BMP", "BMP:MO")
	$y += 18
	Local $skripte = "", $skripteNr = 0
	If Not TextFokus() Then
		For $i = 0 To UBound($gAufrufe) - 1
			If $y > $unten Then ExitLoop
			If Not AufrufAnwendbar($gAufrufe[$i][3]) Then ContinueLoop
			Local $t = $gAufrufe[$i][0] & " " & AufrufKurz($gAufrufe[$i][3])
			If $gAufrufe[$i][3] = "Skripte" Then
				$skripte = $t
				$skripteNr = $i
			Else
				RandSchild($pos, $rechts, $y, $t, "Aufruf:" & $i)
			EndIf
		Next
	EndIf
	If FileExists(Einst("Dokumente", "Dok", "p:\dok")) Then RandSchild($pos, $rechts, $y, "Strg+Alt+D Explorer", "Explorer")
	RandSchild($pos, $rechts, $y, "Strg+Alt+J Sprungmen" & ChrW(252), "Sprungmenue")
	If $skripte <> "" Then
		$y += 18
		RandSchild($pos, $rechts, $y, $skripte, "Aufruf:" & $skripteNr)
	EndIf
EndFunc

; Schildchen $t (Mausklick: $aufgabe) mit dem rechten Rand bei $rechts, Mitte $y; $y danach eine Zeile tiefer
Func RandSchild(ByRef $pos, $rechts, ByRef $y, $t, $aufgabe)
	Local $n = UBound($pos)
	ReDim $pos[$n + 1][5]
	$pos[$n][0] = $rechts - SchildBreite($t)
	$pos[$n][1] = $y
	$pos[$n][2] = $t
	$pos[$n][3] = -1
	$pos[$n][4] = $aufgabe
	$y += 18
EndFunc

; False, wenn der Befehl aus [Aufrufe] erkennbar nichts bewirken kann oder ein eigenes Schildchen hat; ob ein Patient
; geoeffnet ist oder er passende Markierungen hat, laesst sich hier nicht schnell genug feststellen und zaehlt nicht
Func AufrufAnwendbar($b)
	If $b = "Datum" Or $b = "Typ" Then Return False
	If StringLeft($b, 7) = "Portal:" Then Return Einst(StringStripWS(StringTrimLeft($b, 7), 3), "Url", "") <> ""
	If $b = "SmartPix" Or $b = "SmartPixListe" Then Return FileExists(Einst("SmartPix", "Programm", "C:\AccuChek\SPIXSW\Accu-Chek Smart Pix Software.exe")) <> 0
	If $b = "Zucker" Then Return True
	If $b = "Skripte" Then
		For $i = 0 To UBound($gAufrufe) - 1
			If StringLeft($gAufrufe[$i][3], 7) = "Portal:" And AufrufAnwendbar($gAufrufe[$i][3]) Then Return True
		Next
		Return False
	EndIf
	; Befehlszeile: Programm mit Pfad muss da sein; ohne Pfad sucht es Windows, das bleibt offen
	Local $exe = AufrufProgramm($b)
	Return Not StringInStr($exe, "\") Or FileExists($exe) <> 0
EndFunc

; Programm einer Befehlszeile: das in Anfuehrungszeichen, sonst das erste Wort
Func AufrufProgramm($b)
	Local $m = StringRegExp($b, "^\s*(?:""([^""]+)""|(\S+))", 1)
	If @error Then Return ""
	Return (UBound($m) > 1) ? $m[1] : $m[0]
EndFunc

; kurze Bezeichnung eines Befehls aus [Aufrufe] fuer das Schildchen (ausfuehrlich: AufrufBeschreibung)
Func AufrufKurz($b)
	Switch $b
		Case "Skripte"
			Return "Benutzerskripte einrichten"
		Case "SmartPix"
			Return "Smart Pix"
		Case "SmartPixListe"
			Return "Smart Pix-Abgleich"
		Case "Zucker"
			Return "Zuckerportale"
	EndSwitch
	If $b = "Portal:Labor" Then Return "Onlinebefunde"
	If StringLeft($b, 7) = "Portal:" Then Return StringStripWS(StringTrimLeft($b, 7), 3)
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+plz\b") Then Return "Laufzettel"
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+nplz\b") Then Return "Laufzettel neu"
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+ab\b") Then Return "Arztbrief"
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+vonmo\b") Then Return ChrW(220) & "bertrag nach quelle"
	If StringRegExp($b, "(?i)fcaufruf\.exe") Then Return "FreeCommander"
	; sonst der Programmname ohne Pfad und Endung
	Return StringRegExpReplace(AufrufProgramm($b), "^.*\\|\.[^.\\]*$", "")
EndFunc

; Schildchen "$titel" und darunter die Taste, die in [Aufrufe] den Befehl $befehl ausloest (keines, wenn abgeschaltet),
; linksbuendig $dx Pixel vom linken Rand der Liste, oben buendig mit der ersten Zeile unter der Kopfzeile
Func KarteiSuchPos(ByRef $pos, $g, $befehl, $titel, $dx)
	For $i = 0 To UBound($gAufrufe) - 1
		If $gAufrufe[$i][3] <> $befehl Then ContinueLoop
		Local $n = UBound($pos)
		ReDim $pos[$n + 1][5]
		$pos[$n][0] = $g[0] + $dx
		$pos[$n][1] = $g[1] + $KbKopfHoehe + 16
		$pos[$n][2] = $titel & @LF & $gAufrufe[$i][0]
		$pos[$n][3] = -1
		$pos[$n][4] = "Aufruf:" & $i
		Return
	Next
EndFunc

; Schildchen mitten auf den sichtbaren Knopf $h
Func KnopfPos(ByRef $pos, $h, $text, $aufgabe)
	If Not $h Or Not BitAND(WinGetState($h), 2) Then Return
	Local $p = WinGetPos($h)
	If @error Then Return
	PosDazu($pos, $p[0] + Int($p[2] / 2), $p[1] + Int($p[3] / 2), $text, $aufgabe)
EndFunc

; wirkt der Befehl aus [Aufrufe] auch in der Tagesuebersicht (mit dem Patienten der markierten Zeile)?
; Befehlszeilen mit {pat} (Laufzettel, Arztbrief, FreeCommander ...) und Portale (Strg+O Onlinebefunde ...)
Func TagesAufruf($b)
	Return StringInStr($b, "{pat}") > 0 Or StringLeft($b, 7) = "Portal:"
EndFunc

; Tagesuebersicht: A in der markierten Zeile (Spalte Bereich, nur bei "Offene To-Dos"),
; Alt+Pfeil an den Eintraegen der Bereichsauswahl, die Alt+Pfeil hoch bzw. runter waehlen wuerde, und
; am rechten Rand die Aufrufe aus [Aufrufe], die hier wirken (s. TagesAufruf), und Strg+Alt+D
Func TagesPositionen($hWnd, ByRef $pos)
	Local $hGrid = ControlGetHandle($hWnd, "", "[CLASS:TNewStringGrid; INSTANCE:1]")
	If @error Then Return
	Local $g = WinGetPos($hGrid)
	If @error Then Return
	Local $f = WinGetPos($hWnd)
	If Not @error Then
		Local $rechts = $f[0] + $f[2] - 18, $y = $g[1] + 30, $unten = $f[1] + $f[3] - 18
		For $i = 0 To UBound($gAufrufe) - 1
			If $y > $unten Then ExitLoop
			If Not TagesAufruf($gAufrufe[$i][3]) Or Not AufrufAnwendbar($gAufrufe[$i][3]) Then ContinueLoop
			RandSchild($pos, $rechts, $y, $gAufrufe[$i][0] & " " & AufrufKurz($gAufrufe[$i][3]), "Aufruf:" & $i)
		Next
		If $y <= $unten And FileExists(Einst("Dokumente", "Dok", "p:\dok")) Then RandSchild($pos, $rechts, $y, "Strg+Alt+D Explorer", "Explorer")
		If $y <= $unten Then RandSchild($pos, $rechts, $y, "Strg+Alt+J Sprungmen" & ChrW(252), "Sprungmenue")
	EndIf
	Local $hOffen = ControlGetHandle($hWnd, "", "[CLASS:TAdvGlowButton; TEXT:Offene To-Dos]")
	If Not @error Then KnopfPos($pos, $hOffen, "Alt+O", "OffeneToDosKlick")
	Opt("PixelCoordMode", 1)
	If OffeneToDos($hWnd) Then
		Local $mitte = MarkierteZeile($g)
		If $mitte >= 0 Then PosDazu($pos, $g[0] + Int(Einst("Tagesuebersicht", "BereichX", $defBereichX)), $mitte, "A", "Abhaken")
	EndIf
	Local $eintr, $akt, $mx, $h
	If BereichSuchen($hWnd, $hGrid, $eintr, $akt, $mx, $h) <> "" Then Return
	Local $n = UBound($eintr)
	If $n < 2 Then Return
	PosDazu($pos, $mx, $eintr[Mod($akt - 1 + $n, $n)] + Int($h / 2), "Alt+" & ChrW(0x2191), "BereichHoch")
	PosDazu($pos, $mx, $eintr[Mod($akt + 1, $n)] + Int($h / 2), "Alt+" & ChrW(0x2193), "BereichRunter")
EndFunc

; haengt Bildschirmpunkte (linker Rand der Filterliste, Mitte des Filters) aller sichtbaren Filter an
; $pos an; nur wenn die Kartei (bzw. [Filter] Reiter) schon aktiv ist
Func FilterPositionen($hWnd, ByRef $pos)
	Local $hCtrl = ControlGetHandle($hWnd, "", Einst("Allgemein", "Control", $defCtrl))
	If @error Or Not BitAND(WinGetState($hCtrl), 2) Then Return 0
	; nur in einer Anwenderansicht, die gerade Filter zeigt
	Local $hier = FilterHier($hWnd, $hCtrl)
	If $hier = "" Then Return 0
	If $hier = "unten" Then
		; Filter-Reiter unten: das Schildchen mitten auf den Reiter
		Local $uy = 0
		Local $mitten = FilterUntenReiter($hWnd, $uy)
		If Not IsArray($mitten) Then Return 0
		For $i = 0 To UBound($mitten) - 1
			PosDazu($pos, $mitten[$i], $uy, NummerText($i), "Filter:" & $i)
		Next
		Return UBound($mitten)
	EndIf
	Local $p = WinGetPos($hCtrl)
	If @error Then Return 0
	Local $x = $p[0] + Int(Einst("Filter", "X", $defFilterX))
	Local $y0 = $p[1] + Int(Einst("Filter", "Y", $defFilterY))
	Local $abst = Number(Einst("Filter", "Abstand", $defFilterAbstand))
	If $abst < 5 Then Return 0
	Local $pt = DllStructCreate("int X;int Y"), $hListe = 0, $links = 0, $unten = 0, $n = 0, $m = UBound($pos)
	; so lange, wie der Punkt noch auf derselben Filterliste liegt
	While $n < 200
		Local $y = Round($y0 + $n * $abst)
		$pt.X = $x
		$pt.Y = $y
		Local $h = _WinAPI_WindowFromPoint($pt)
		If $n = 0 Then
			If $h = 0 Or _WinAPI_GetAncestor($h, 2) <> $hWnd Then Return 0
			$hListe = $h
			Local $r = WinGetPos($h)
			If @error Then Return 0
			$links = $r[0] + 2
			; bis zum unteren Rand der Liste, abzueglich einer halben Zeile
			$unten = $r[1] + $r[3] - $abst / 2
		ElseIf $h <> $hListe Or $y > $unten Then
			ExitLoop
		EndIf
		ReDim $pos[$m + $n + 1][5]
		$pos[$m + $n][0] = $links
		$pos[$m + $n][1] = $y
		$pos[$m + $n][2] = NummerText($n)
		$pos[$m + $n][3] = -1
		$pos[$m + $n][4] = "Filter:" & $n
		$n += 1
	WEnd
	Return $n
EndFunc

Func Gedrueckt($vk)
	Local $r = DllCall("user32.dll", "short", "GetAsyncKeyState", "int", $vk)
	Return Not @error And BitAND($r[0], 0x8000) <> 0
EndFunc

Func Ausfuehren($aufgabe)
	; die Schildchen stoeren sonst Bildschirmpruefungen; Diagnose/Filter nehmen sie selbst weg
	If StringLeft($aufgabe, 9) <> "Diagnose:" And StringLeft($aufgabe, 7) <> "Filter:" Then EinblendungWeg()
	; 6.12.26: "Doppelt:" = Zuckerportal zweimal getippt, auch herunterladen (s. DoppelBar)
	$gSpeichern = $gEinmalSpeichern
	If StringLeft($aufgabe, 8) = "Doppelt:" Then
		$gSpeichern = True
		$aufgabe = StringTrimLeft($aufgabe, 8)
	EndIf
	If StringLeft($aufgabe, 6) = "Fremd:" Then Return FremdAufruf(StringTrimLeft($aufgabe, 6))
	If StringLeft($aufgabe, 9) = "Beispiel:" Then Return BeispielSprung(Int(StringTrimLeft($aufgabe, 9)))
	If $aufgabe = "Sprungmenue" Then Return SprungMenue(TagesAktiv() ? "Tages" : "MO")
	If $aufgabe = "LetztePatienten" Then Return LetztePatienten()
	If $aufgabe = "Menue" Then Return Menue()
	If $aufgabe = "Unten" Then Return Unten()
	If $aufgabe = "Termine" Then Return Termine()
	If $aufgabe = "Termine:Klick" Then Return Termine(True)
	If $aufgabe = "Hilfe" Then Return Hilfe()
	If $aufgabe = "Explorer" Then Return Explorer()
	; Aufruf von aussen (MOReiter.exe Labor), die Taste ist Strg+O
	If $aufgabe = "Labor" Then Return Portal("Labor")
	If StringLeft($aufgabe, 7) = "Aufruf:" Then Return Aufruf(Int(StringTrimLeft($aufgabe, 7)))
	If StringLeft($aufgabe, 12) = "StrgIFilter:" Then Return StrgIFilter(Int(StringTrimLeft($aufgabe, 12)))
	If StringLeft($aufgabe, 7) = "Portal:" Then Return Portal(StringTrimLeft($aufgabe, 7))
	If $aufgabe = "Abhaken" Then Return Abhaken()
	If $aufgabe = "BereichHoch" Then Return BereichWechsel(-1)
	If $aufgabe = "OffeneToDosKlick" Then Return OffeneToDosKlick()
	If $aufgabe = "GeheZu" Then Return GeheZu()
	If $aufgabe = "BereichRunter" Then Return BereichWechsel(1)
	If $aufgabe = "Hochladen" Then Return Hochladen()
	If $aufgabe = "Fensterliste" Then Return FensterListe()
	If $aufgabe = "KalibBereich" Then Return KalibBereich()
	If $aufgabe = "MetforminWahl" Then
		$gMetAnzeige = True
		HinweisStehend("Metforminplan: P = privat, K = Kasse, Esc = abbrechen")
		Return True
	EndIf
	If $aufgabe = "Metformin:Abbruch" Then
		$gMetAnzeige = False
		Hinweis("Metforminplan abgebrochen")
		Return True
	EndIf
	If StringLeft($aufgabe, 10) = "Metformin:" Then
		$gMetAnzeige = False
		Return MetforminPlan(StringTrimLeft($aufgabe, 10) = "k")
	EndIf
	If $aufgabe = "BWahl" Then
		$gBAnzeige = True
		HinweisStehend("Strg+Alt+B: M = BMI-Anzeige, Esc = abbrechen")
		Return True
	EndIf
	If $aufgabe = "BWahl:Abbruch" Then
		$gBAnzeige = False
		HinweisWeg()
		Return True
	EndIf
	If $aufgabe = "BMI" Then
		$gBAnzeige = False
		Return BMIAnzeigen()
	EndIf
	If $aufgabe = "Katalog:Wirkstaerke" Then Return KatalogWirkstaerke()
	If StringLeft($aufgabe, 8) = "Katalog:" Then Return KatalogTaste(StringTrimLeft($aufgabe, 8))
	If $aufgabe = "Diagnosesuche" Then Return Diagnosesuche()
	If $aufgabe = "BriefEinfuegen" Then Return BriefEinfuegen()
	If $aufgabe = "MedplanAendern" Then Return MedplanAendern()
	If StringLeft($aufgabe, 4) = "BMP:" Then Return BmpErzeugen(StringTrimLeft($aufgabe, 4))
	Local $teil = StringSplit($aufgabe, ":", 2)
	If UBound($teil) = 1 Then Return Reiter($aufgabe)
	Switch $teil[0]
		Case "Kalib"
			Kalibrieren($teil[1])
		Case "Filter"
			FilterWahl(Int($teil[1]))
		Case "KalibFilter"
			KalibrierFilter(Int($teil[1]))
		Case "Diagnose"
			DiagnoseWahl(Int($teil[1]))
		Case "Brief"
			BriefKlick($teil[1])
		Case "Editor"
			Return EditorTaste($teil[1])
	EndSwitch
EndFunc

; ist der Editor von Medical Office das aktive Fenster? (im Hook, muss schnell sein)
Func EditorAktiv()
	Return _WinAPI_GetClassName(_WinAPI_GetForegroundWindow()) = $EditorKlasse
EndFunc

; Tasten im Editor ($was: Speichern, SpeichernUnter, Datei)
; F2 = Speichern: Strg+S ("Speichern und Schliessen"); ist das grau, weil nichts geaendert wurde, bleibt der Editor
; offen und wird dann wie mit Alt+F4 geschlossen, aber nur, wenn er noch vorn und bedienbar ist (sonst steht z.B.
; eine Rueckfrage nach dem Speichern vorn, die nicht weggeklickt werden darf)
; Alt+D = Datei: Knopf "Datei" anklicken (per Nachricht, die Maus bleibt, wo sie ist; das Menue ist ein
; gewoehnliches Windows-Menue); Strg+Umsch+S = SpeichernUnter: ebenso und dann "i" (Spe_i_chern unter ...).
; Beides erst, wenn die gehaltenen Tasten los sind: ein spaet losgelassenes Alt schloesse das Menue wieder,
; ein gehaltenes Strg machte aus dem "i" Strg+I
Func EditorTaste($was)
	Local $hWnd = _WinAPI_GetForegroundWindow()
	If _WinAPI_GetClassName($hWnd) <> $EditorKlasse Then Return False
	If $was <> "Speichern" Then
		; Alt allein losgelassen sprange sonst in die Menueleiste
		AltMaskieren()
		Local $t0 = TimerInit()
		While ($gGehaltenMod[0] Or $gGehaltenMod[1] Or $gGehaltenMod[2] Or Gedrueckt(0x10)) And TimerDiff($t0) < 3000
			Sleep(20)
		WEnd
		If _WinAPI_GetForegroundWindow() <> $hWnd Then Return False
		Local $h = ControlGetHandle($hWnd, "", "[CLASS:TAdvShapeButton; TEXT:Datei]")
		If @error Then Return Meldung("Knopf ""Datei"" im Editor nicht gefunden")
		ControlClick($hWnd, "", $h)
		If $was = "Datei" Then Return True
		Local $m = 0
		$t0 = TimerInit()
		While Not $m And TimerDiff($t0) < 1500
			Sleep(20)
			Local $l = WinList("[CLASS:#32768]")
			For $i = 1 To $l[0][0]
				If BitAND(WinGetState($l[$i][1]), 2) Then $m = $l[$i][1]
			Next
		WEnd
		If Not $m Then Return Meldung("Datei-Menue des Editors ging nicht auf")
		TasteEinspeisen(0x49, False)
		Return True
	EndIf
	TasteEinspeisen(0x53, False, True)
	Local $t = TimerInit(), $ms = Int(Einst("Editor", "Warten", $defEditorWarten))
	While WinExists($hWnd) And TimerDiff($t) < $ms
		Sleep(50)
	WEnd
	If Not WinExists($hWnd) Then Return True
	If _WinAPI_GetForegroundWindow() <> $hWnd Or Not BitAND(WinGetState($hWnd), 4) Then Return True
	WinClose($hWnd)
	Return True
EndFunc

; Alt+Tab (oder das Schliessen eines anderen Fensters) aktiviert statt des Editors manchmal das Fenster, dem er
; gehoert (z.B. "MO-Datenpflegesystem"); das liegt maximiert unsichtbar darunter und ist gesperrt, solange der
; Editor offen ist, alle Tasten verpufften dort. Dann den Editor nach vorn holen (je Wechsel einmal) und, hat danach
; kein Control den Fokus (kein Textcursor, Getipptes ginge verloren), den Fokus ins Textfeld setzen
Func EditorNachVorn()
	Local $v = _WinAPI_GetForegroundWindow()
	If $v = $gVornZuletzt Then Return
	$gVornZuletzt = $v
	If Not $v Or _WinAPI_GetClassName($v) <> "OWL_Window" Or BitAND(WinGetState($v), 4) Then Return
	Local $l = WinList("[CLASS:" & $EditorKlasse & "]")
	For $i = 1 To $l[0][0]
		If _WinAPI_GetWindow($l[$i][1], 4) = $v And BitAND(WinGetState($l[$i][1]), 6) = 6 Then
			Local $h = $l[$i][1]
			WinActivate($h)
			If Not WinWaitActive($h, "", 1) Then Return
			Local $t = TimerInit()
			While TimerDiff($t) < 500
				If ControlGetFocus($h) <> "" Then Return
				Sleep(50)
			WEnd
			ControlFocus($h, "", "[CLASS:TWPRichText; INSTANCE:1]")
			Return
		EndIf
	Next
EndFunc

; Schildchen fuer die Einblendung im Editor: die drei Tasten untereinander, linksbuendig ab dem Knopf "Datei"
Func EditorPositionen($hWnd, ByRef $pos)
	Local $h = ControlGetHandle($hWnd, "", "[CLASS:TAdvShapeButton; TEXT:Datei]")
	If @error Then Return
	Local $p = WinGetPos($h), $f = WinGetPos($hWnd)
	If @error Then Return
	Local $x = ($p[0] > $f[0] + 8 ? $p[0] : $f[0] + 8) + 2, $y = $p[1] + Int($p[3] / 2)
	Local $t[3] = ["Alt+D Datei", "F2 Speichern und Schlie" & ChrW(223) & "en", "Strg+Umsch+S Speichern unter"]
	Local $a[3] = ["Datei", "Speichern", "SpeichernUnter"]
	ReDim $pos[3][5]
	For $i = 0 To 2
		$pos[$i][0] = $x
		$pos[$i][1] = $y + 20 * $i
		$pos[$i][2] = $t[$i]
		$pos[$i][3] = -1
		$pos[$i][4] = "Editor:" & $a[$i]
	Next
EndFunc

; weder Umschalt noch Strg, Alt oder Windowstaste gedrueckt (im Hook)
Func OhneModifier()
	Return Not (Gedrueckt(0x10) Or Gedrueckt(0x11) Or Gedrueckt(0x12) Or Gedrueckt(0x5B) Or Gedrueckt(0x5C))
EndFunc

; hat in Medical Office die Liste der Karteikarte den Fokus (kein Eingabefeld)? (im Hook, muss schnell sein)
Func KarteiFokus()
	If Not MOAktiv() Then Return False
	Local $gti = DllStructCreate("dword cbSize;dword flags;hwnd hwndActive;hwnd hwndFocus;hwnd hwndCapture;" & _
			"hwnd hwndMenuOwner;hwnd hwndMoveSize;hwnd hwndCaret;long left;long top;long right;long bottom")
	DllStructSetData($gti, "cbSize", DllStructGetSize($gti))
	Local $tid = _WinAPI_GetWindowThreadProcessId(_WinAPI_GetForegroundWindow(), 0)
	Local $r = DllCall("user32.dll", "bool", "GetGUIThreadInfo", "dword", $tid, "struct*", $gti)
	If @error Or Not $r[0] Then Return False
	; 1 = GUI_CARETBLINKING
	If BitAND(DllStructGetData($gti, "flags"), 1) Then Return False
	Local $f = DllStructGetData($gti, "hwndFocus")
	Return $f <> 0 And KarteiGrid($f)
EndFunc

; beginnt mit $vk eine der Zweierfolgen (b, e; m, ae)? Dann gelten $gBEErst, $gBEZweit und $gBEAufgabe fuer sie
; (im Hook, muss schnell sein)
Func FolgeBeginn($vk)
	For $i = 0 To UBound($gFolgen) - 1
		If $vk = $gFolgen[$i][0] Then
			$gBEErst = $gFolgen[$i][0]
			$gBEZweit = $gFolgen[$i][1]
			$gBEAufgabe = $gFolgen[$i][2]
			Return True
		EndIf
	Next
	Return False
EndFunc

; Zweierfolge $folge (zwei Buchstaben, auch Umlaute, ohne Umschalt) mit der Aufgabe $aufgabe eintragen; leer = aus
Func FolgeDazu($folge, $aufgabe)
	If StringLen($folge) <> 2 Then Return
	Local $vk[2]
	For $i = 0 To 1
		Local $r = DllCall("user32.dll", "short", "VkKeyScanW", "word", AscW(StringMid($folge, $i + 1, 1)))
		; hohes Byte = noetige Umschalttasten: nur einfache Tasten
		If @error Or $r[0] = -1 Or BitAND($r[0], 0xFF00) Then Return
		$vk[$i] = BitAND($r[0], 0xFF)
	Next
	; gleicher erster Buchstabe wie eine schon eingetragene Folge: nicht moeglich
	For $j = 0 To UBound($gFolgen) - 1
		If $gFolgen[$j][0] = $vk[0] Then Return
	Next
	Local $n = UBound($gFolgen)
	ReDim $gFolgen[$n + 1][3]
	$gFolgen[$n][0] = $vk[0]
	$gFolgen[$n][1] = $vk[1]
	$gFolgen[$n][2] = $aufgabe
EndFunc

; das zurueckgehaltene erste Zeichen von [BriefEinfuegen] Folge (mit $beide auch das zweite) doch noch an Medical Office
; (Druecken und Loslassen; das echte Loslassen schluckt der Hook ueber $gUnten)
Func BENachliefern($beide = False)
	DllCall("user32.dll", "none", "keybd_event", "byte", $gBEErst, "byte", $gBEScan, "dword", 0, "ulong_ptr", $Kennung)
	DllCall("user32.dll", "none", "keybd_event", "byte", $gBEErst, "byte", $gBEScan, "dword", 2, "ulong_ptr", $Kennung)
	If Not $beide Then Return
	DllCall("user32.dll", "none", "keybd_event", "byte", $gBEZweit, "byte", $gBEScan2, "dword", 0, "ulong_ptr", $Kennung)
	DllCall("user32.dll", "none", "keybd_event", "byte", $gBEZweit, "byte", $gBEScan2, "dword", 2, "ulong_ptr", $Kennung)
EndFunc

; b, e in der Liste der Karteikarte: im offenen Word- oder LibreOffice-Fenster mit dem juengsten Arztbrief des in Medical Office geoeffneten
; Patienten (Dateiname von Dateilese "Name Vorname, PID <Pat_id>, Arztbrief vom TT.MM.JJ hhmmss ...") den ganzen Text
; markieren und kopieren, in Medical Office einen Brief aus der Vorlage ([BriefEinfuegen] Kuerzel=qea, eArztbrief)
; anlegen, den Text dort einfuegen und mit F2 speichern. Danach kommt der alte Inhalt der Zwischenablage zurueck;
; geht etwas schief, bleibt der Brieftext in der Zwischenablage (zum Einfuegen von Hand). Esc bricht ab.
; 11.12.26: $rtf = RTF-Datei des Briefs (Briefversand rtf=): dann kein Word-/LibreOffice-Fenster noetig
; Aufruf in: MOReiter.Ausfuehren (b, e), MOReiter.BriefversandAblauf
Func BriefEinfuegen($rtf = "")
	Local $hMO = WinGetHandle($MOFenster)
	If @error Then Return Meldung("Medical Office nicht gefunden")
	Local $pid = MOOffenePatId($hMO)
	If Not $pid Then Return Meldung("Brief einfuegen: Patientennummer des geoeffneten Patienten nicht feststellbar")
	Local $hWord = ($rtf = "") ? BriefWordFenster($pid) : 0
	If $rtf = "" And Not $hWord Then Return Meldung("Brief einfuegen: kein offener Arztbrief zu Pat. " & $pid & " in Word oder LibreOffice" & @CRLF & _
			"(Fenstertitel mit ""PID " & $pid & ", Arztbrief vom TT.MM.JJ hhmmss"")")
	Local $brief = StringRegExp($hWord ? WinGetTitle($hWord) : "", "PID " & $pid & ", Arztbrief vom \d{1,2}\.\d{1,2}\.\d{2} \d{6}", 1)
	$brief = @error ? "" : $brief[0]
	; ab hier keine echten Tasten mehr (auch nicht in die Rueckfrage: ein getipptes j beantwortete sie sonst)
	$gSucheAbbruch = False
	$gTastenSperre = True
	If $brief <> "" And $brief == $gBEEingefuegt Then
		Local $antwort = MsgBox(4 + 48 + 256 + 262144, "MOReiter - Brief einfuegen", "Dieser Arztbrief wurde um " & $gBEEingefuegtUm & _
				" schon in Medical Office eingefuegt." & @CRLF & @CRLF & "Noch einmal einfuegen?" & @CRLF & @CRLF & _
				"(bitte mit der Maus waehlen, die Tastatur ist bis dahin gesperrt)")
		If $antwort <> 6 Then
			$gTastenSperre = False
			Return Meldung("Brief einfuegen: nicht noch einmal eingefuegt")
		EndIf
		$gSucheAbbruch = False
	EndIf
	Local $alt = AblageSichern(), $altOk = Not @error
	$gSucheLaeuft = True
	HinweisStehend("Brief einfuegen ... Tastatur gesperrt, Esc bricht ab")
	Local $ok = BriefEinfuegenAblauf($hMO, $hWord, $brief, $rtf)
	$gSucheLaeuft = False
	$gTastenSperre = False
	If $gSucheAbbruch Then
		$gSucheAbbruch = False
		Return Meldung("Brief einfuegen abgebrochen (Esc); der Brieftext steht ggf. in der Zwischenablage")
	EndIf
	If Not $ok Then Return False
	; erst jetzt: MO hat das Einfuegen laengst verarbeitet
	If $altOk Then AblageZurueck($alt)
	Hinweis("Arztbrief eingefuegt und gespeichert")
	Return True
EndFunc

Func BriefEinfuegenAblauf($hMO, $hWord, $brief, $rtf = "")
	Local $pause = Int(Einst("BriefEinfuegen", "Pause", $defBEPause))
	If $rtf <> "" Then
		If Not AblageRtf($rtf) Then Return Meldung("Brief einfuegen: RTF-Datei nicht in die Zwischenablage: " & $rtf)
	Else
		; Word bzw. LibreOffice: alles markieren und kopieren
		If Not MetVorn($hWord) Then Return Meldung("Brief einfuegen: Fenster des Arztbriefs laesst sich nicht aktivieren")
		DllCall("user32.dll", "bool", "OpenClipboard", "hwnd", 0)
		DllCall("user32.dll", "bool", "EmptyClipboard")
		DllCall("user32.dll", "bool", "CloseClipboard")
		; Strg+A; in LibreOffice markiert es in einer Tabelle erst die Zelle, dann die Tabelle, erst dann alles
		For $i = 1 To 3
			TasteEinspeisen(0x41, False, True)
			Sleep(100)
		Next
		Sleep(50)
		TasteEinspeisen(0x43, False, True) ; Strg+C
		Local $t = TimerInit()
		While ClipGet() = ""
			If $gSucheAbbruch Then Return False
			If TimerDiff($t) > 5000 Then Return Meldung("Brief einfuegen: Word bzw. LibreOffice hat nichts in die Zwischenablage kopiert")
			Sleep(50)
		WEnd
	EndIf
	; Medical Office: Fokus in die Karteikarte, Kuerzel der Vorlage tippen
	If Not MetVorn($hMO) Then Return Meldung("Brief einfuegen: Medical Office laesst sich nicht aktivieren")
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return Meldung("Brief einfuegen: Karteikarte nicht gefunden; der Brieftext steht in der Zwischenablage")
	ControlFocus($hMO, "", $hGrid)
	Sleep(100)
	Local $kz = StringSplit(StringUpper(Einst("BriefEinfuegen", "Kuerzel", $defBEKuerzel)), "", 2)
	For $c In $kz
		If Not StringRegExp($c, "^[A-Z0-9]$") Then ContinueLoop
		TasteEinspeisen(Asc($c), False)
		Sleep(40)
	Next
	Local $hEd = BriefEditorWarten($hMO, $hWord, Int(Einst("BriefEinfuegen", "Warten", $defBEWarten)))
	If Not $hEd Then Return $gSucheAbbruch ? False : Meldung("Brief einfuegen: Brief aus der Vorlage ging nicht auf; der Brieftext steht in der Zwischenablage")
	Sleep($pause)
	If $gSucheAbbruch Then Return False
	If Not MetVorn($hEd) Then Return Meldung("Brief einfuegen: Brieffenster laesst sich nicht aktivieren; der Brieftext steht in der Zwischenablage")
	Local $hText = ControlGetHandle($hEd, "", "[CLASS:TWPRichText; INSTANCE:1]")
	If Not @error Then ControlFocus($hEd, "", $hText)
	TasteEinspeisen(0x56, False, True) ; Strg+V
	; ab jetzt steht der Text in Medical Office: ein weiteres Mal nur nach Rueckfrage
	If $brief <> "" Then
		$gBEEingefuegt = $brief
		$gBEEingefuegtUm = @HOUR & ":" & @MIN
	EndIf
	Sleep($pause)
	If $gSucheAbbruch Then Return False
	If Not MetVorn($hEd) Then Return Meldung("Brief einfuegen: Brieffenster nicht mehr vorn, nicht gespeichert")
	; im Editor (TDocumentForm) wie F2 dort: Strg+S, sonst F2 an das Fenster
	If _WinAPI_GetClassName($hEd) = $EditorKlasse Then Return EditorTaste("Speichern")
	TasteEinspeisen(0x71, False)
	Return True
EndFunc

; Fenster von Word (OpusApp) oder LibreOffice Writer (SALFRAME) mit dem juengsten Arztbrief zu $pid nach Datum und
; Uhrzeit im Titel, 0 wenn keins
Func BriefWordFenster($pid)
	Local $l = WinList("[REGEXPCLASS:^(OpusApp|SALFRAME)$]"), $best = 0, $bestZeit = ""
	For $i = 1 To $l[0][0]
		If Not BitAND(WinGetState($l[$i][1]), 2) Then ContinueLoop
		Local $m = StringRegExp($l[$i][0], "PID " & $pid & ", Arztbrief vom (\d{1,2})\.(\d{1,2})\.(\d{2}) (\d{6})", 1)
		If @error Then ContinueLoop
		Local $zeit = $m[2] & StringFormat("%02d%02d", $m[1], $m[0]) & $m[3]
		If $zeit > $bestZeit Then
			$bestZeit = $zeit
			$best = $l[$i][1]
		EndIf
	Next
	Return $best
EndFunc

; wartet bis $ms auf das Brieffenster aus der Vorlage: vorn, weder Hauptfenster noch Word, Klasse [BriefEinfuegen]
; Fenster= (Vorgabe TDocumentForm) oder mit einem Textfeld TWPRichText; 0 bei Zeitablauf oder Esc
Func BriefEditorWarten($hMO, $hWord, $ms)
	Local $klasse = Einst("BriefEinfuegen", "Fenster", $EditorKlasse), $t = TimerInit()
	While TimerDiff($t) < $ms
		If $gSucheAbbruch Then Return 0
		Local $v = _WinAPI_GetForegroundWindow()
		If $v And $v <> $hMO And $v <> $hWord Then
			If _WinAPI_GetClassName($v) = $klasse Then Return $v
			ControlGetHandle($v, "", "[CLASS:TWPRichText; INSTANCE:1]")
			If Not @error Then Return $v
		EndIf
		Sleep(100)
	WEnd
	Return 0
EndFunc

; ist der Medikamentenkatalog das aktive Fenster? (im Hook, muss schnell sein)
Func KatalogAktiv()
	Return _WinAPI_GetClassName(_WinAPI_GetForegroundWindow()) = $KatalogKlasse
EndFunc

; Klappliste "Alle Wirkstaerken" im Medikamentenkatalog: die sichtbare TComboBox, die "Alle Wirkst..." oder eine
; Staerke wie "779,86" zeigt (die Herstellerliste zeigt "Alle Hersteller", die Diagnoseliste ist unsichtbar)
Func KatalogWirkCombo($hKat)
	For $i = 1 To 10
		Local $h = ControlGetHandle($hKat, "", "[CLASS:TComboBox; INSTANCE:" & $i & "]")
		If @error Then ExitLoop
		If Not _WinAPI_IsWindowVisible($h) Then ContinueLoop
		If StringRegExp(ControlCommand($hKat, "", $h, "GetCurrentSelection", ""), "^(Alle Wirkst|\d+,\d+$)") Then Return $h
	Next
	Return 0
EndFunc

; Alt+W im Medikamentenkatalog: Fokus in "Alle Wirkstaerken" und aufklappen (dann waehlt z.B. "7" 779,86)
Func KatalogWirkstaerke()
	Local $hKat = _WinAPI_GetForegroundWindow()
	If _WinAPI_GetClassName($hKat) <> $KatalogKlasse Then Return False
	; Alt allein losgelassen sprange sonst in die Menueleiste und schloesse die Liste wieder
	AltMaskieren()
	Local $h = KatalogWirkCombo($hKat)
	If Not $h Then Return Meldung("Klappliste ""Alle Wirkstaerken"" nicht gefunden")
	ControlFocus($hKat, "", $h)
	; 0x14F = CB_SHOWDROPDOWN
	_SendMessage($h, 0x14F, 1, 0)
	Return True
EndFunc

; sichtbarer Knopf der Klasse $klasse im Medikamentenkatalog mit der Beschriftung $text (ohne &), sonst 0;
; nach der Beschriftung, weil die Nummern (INSTANCE) mit den Reitern und Einstellungen wechseln
Func KatalogKnopf($hKat, $klasse, $text)
	For $i = 1 To 40
		Local $h = ControlGetHandle($hKat, "", "[CLASS:" & $klasse & "; INSTANCE:" & $i & "]")
		If @error Then ExitLoop
		If _WinAPI_IsWindowVisible($h) And StringReplace(_WinAPI_GetWindowText($h), "&", "") = $text Then Return $h
	Next
	Return 0
EndFunc

; Kaestchen "nur rabattierte Praeparate anzeigen" im Medikamentenkatalog, sichtbar, sonst 0
Func KatalogKaestchen($hKat)
	Local $h = ControlGetHandle($hKat, "", "[CLASS:TNewCheckBox; INSTANCE:1]")
	If @error Or Not _WinAPI_IsWindowVisible($h) Or StringLeft(_WinAPI_GetWindowText($h), 15) <> "nur rabattierte" Then Return 0
	Return $h
EndFunc

; die sichtbare Praeparateliste im Medikamentenkatalog (TMOListView), sonst 0
Func KatalogListe($hKat)
	For $i = 1 To 5
		Local $h = ControlGetHandle($hKat, "", "[CLASS:TMOListView; INSTANCE:" & $i & "]")
		If @error Then ExitLoop
		If _WinAPI_IsWindowVisible($h) Then Return $h
	Next
	Return 0
EndFunc

; Knopf "<Alle Produkte>" im Medikamentenkatalog (zeigt nach der Wahl die Produktart, daher der breite TNewBitBtn
; rechts von "Eigenmed."), sonst 0
Func KatalogProdukte($hKat)
	Local $h = KatalogKnopf($hKat, "TNewBitBtn", "<Alle Produkte>")
	If $h Then Return $h
	Local $e = KatalogKnopf($hKat, "TNewBitBtn", "Eigenmed.")
	If Not $e Then Return 0
	Local $pe = WinGetPos($e)
	For $i = 1 To 40
		$h = ControlGetHandle($hKat, "", "[CLASS:TNewBitBtn; INSTANCE:" & $i & "]")
		If @error Then ExitLoop
		If Not _WinAPI_IsWindowVisible($h) Then ContinueLoop
		Local $p = WinGetPos($h)
		If $p[1] = $pe[1] And $p[0] > $pe[0] + $pe[2] And $p[0] < $pe[0] + $pe[2] + 30 And $p[2] > 100 Then Return $h
	Next
	Return 0
EndFunc

; Strg+Alt-Einblendung im Medikamentenkatalog: Schildchen an den Knoepfen, am Kaestchen, am Suchfeld und oben in der Liste
Func KatalogPositionen($hKat, ByRef $pos)
	KnopfPos($pos, KatalogWirkCombo($hKat), "Alt+W", "Katalog:Wirkstaerke")
	KnopfPos($pos, KatalogKnopf($hKat, "TNewBitBtn", "Favoriten"), "Alt+F", "Katalog:Favoriten")
	KnopfPos($pos, KatalogKnopf($hKat, "TNewBitBtn", "Alle"), "Alt+L", "Katalog:Alle")
	KnopfPos($pos, KatalogKnopf($hKat, "TNewBitBtn", "Meistgenutzt"), "Alt+M", "Katalog:Meistgenutzt")
	KnopfPos($pos, KatalogKnopf($hKat, "TmoButton", "Schlie" & ChrW(0xDF) & "en"), "Alt+S", "Katalog:Schliessen")
	KnopfPos($pos, KatalogKaestchen($hKat), "Alt+R", "Katalog:Rabattiert")
	KnopfPos($pos, KatalogProdukte($hKat), "Alt+P", "Katalog:Produkte")
	Local $h = ControlGetHandle($hKat, "", "[CLASS:TAlnumEdit; INSTANCE:1]")
	If Not @error Then KnopfPos($pos, $h, "Strg+F", "Katalog:Suchen")
	$h = KatalogListe($hKat)
	Local $p = $h ? WinGetPos($h) : 0
	; unter den Spaltenkoepfen, auf dem ersten Eintrag
	If IsArray($p) Then PosDazu($pos, $p[0] + Int($p[2] / 2), $p[1] + 36, "Alt+Umsch+M", "Katalog:Erster")
EndFunc

; 26.11.26: Tasten im Medikamentenkatalog: Favoriten, Alle, Meistgenutzt (Knoepfe oben), Rabattiert (Kaestchen "nur
; rabattierte Praeparate anzeigen" umschalten), Schliessen, Suchen (Strg+F: ins Suchfeld, Inhalt markiert),
; Erster (ersten Eintrag der Liste markieren)
Func KatalogTaste($was)
	Local $hKat = _WinAPI_GetForegroundWindow()
	If _WinAPI_GetClassName($hKat) <> $KatalogKlasse Then Return False
	; Alt allein losgelassen sprange sonst in die Menueleiste
	AltMaskieren()
	Local $h
	Switch $was
		Case "Favoriten", "Alle", "Meistgenutzt"
			$h = KatalogKnopf($hKat, "TNewBitBtn", $was)
			If Not $h Then Return Meldung("Knopf """ & $was & """ nicht gefunden")
			ControlClick($hKat, "", $h)
		Case "Produkte"
			; der Pfeil ist kein eigenes Control, sondern rechts in den Knopf "<Alle Produkte>" (bzw. die gewaehlte
			; Produktart) gezeichnet: dorthin klicken
			$h = KatalogProdukte($hKat)
			If Not $h Then Return Meldung("Knopf ""<Alle Produkte>"" nicht gefunden")
			Local $p = WinGetPos($h)
			If @error Then Return False
			ControlClick($hKat, "", $h, "left", 1, $p[2] - 10, Int($p[3] / 2))
		Case "Schliessen"
			$h = KatalogKnopf($hKat, "TmoButton", "Schlie" & ChrW(0xDF) & "en")
			If Not $h Then Return Meldung("Knopf ""Schliessen"" nicht gefunden")
			ControlClick($hKat, "", $h)
		Case "Rabattiert"
			; ohne KatalogRabattiert: dessen Ablesen am Bildschirm dauert spuerbar, umschalten braucht den Zustand nicht
			$h = KatalogKaestchen($hKat)
			If Not $h Then Return Meldung("Kaestchen ""nur rabattierte"" nicht zu sehen")
			ControlClick($hKat, "", $h, "left", 1, 8, 8)
		Case "Suchen"
			$h = ControlGetHandle($hKat, "", "[CLASS:TAlnumEdit; INSTANCE:1]")
			If @error Or Not _WinAPI_IsWindowVisible($h) Then Return Meldung("Suchfeld im Medikamentenkatalog nicht gefunden")
			ControlFocus($hKat, "", $h)
			; 0xB1 = EM_SETSEL: alles markieren, damit Tippen den alten Suchbegriff ersetzt
			_SendMessage($h, 0xB1, 0, -1)
		Case "Erster"
			$h = KatalogListe($hKat)
			If Not $h Then Return Meldung("Liste im Medikamentenkatalog nicht gefunden")
			If ControlListView($hKat, "", $h, "GetItemCount") < 1 Then Return Meldung("Liste ist leer")
			ControlFocus($hKat, "", $h)
			; Pos1 markiert den ersten Eintrag samt Tastaturcursor wie von Hand; vorher Alt und Umschalt los,
			; sonst kaeme Umsch+Pos1 (Auswahl erweitern) an
			If Not ModifierLos() Then Return Meldung("Alt und Umschalt bitte loslassen")
			TasteEinspeisen(0x24, False)
	EndSwitch
	Return True
EndFunc

; ist "nur rabattierte Praeparate anzeigen" angehakt? 1 / 0, -1 = nicht zu sehen. Das Kaestchen (TNewCheckBox)
; meldet seinen Zustand nicht (BM_GETCHECK immer 0) und zeichnet sich nicht per PrintWindow, daher am Bildschirm:
; angehakt hat es ein dunkles Kreuz (gemessen 3.11.26: 30 dunkle Punkte, leer 0)
Func KatalogRabattiert($hKat, ByRef $hBox)
	$hBox = ControlGetHandle($hKat, "", "[CLASS:TNewCheckBox; INSTANCE:1]")
	If @error Or StringLeft(ControlGetText($hKat, "", $hBox), 15) <> "nur rabattierte" Then Return -1
	Local $p = WinGetPos($hBox)
	If @error Then Return -1
	Local $pt = DllStructCreate("int X;int Y")
	$pt.X = $p[0] + 8
	$pt.Y = $p[1] + 8
	If _WinAPI_WindowFromPoint($pt) <> $hBox Then Return -1
	Opt("PixelCoordMode", 1)
	Local $n = 0
	For $y = 2 To 13
		For $x = 2 To 14
			If BitAND(PixelGetColor($p[0] + $x, $p[1] + $y), 0xFF) < 128 Then $n += 1
		Next
	Next
	Return ($n >= 10) ? 1 : 0
EndFunc

; wartet bis $ms auf ein sichtbares Fenster der Klasse $klasse (Handle, 0 = keins oder Esc gedrueckt)
Func FensterDerKlasse($klasse, $ms)
	Local $t = TimerInit()
	While 1
		Local $l = WinList("[CLASS:" & $klasse & "]")
		For $i = 1 To $l[0][0]
			If BitAND(WinGetState($l[$i][1]), 2) Then Return $l[$i][1]
		Next
		If $gSucheAbbruch Or TimerDiff($t) > $ms Then Return 0
		Sleep(100)
	WEnd
EndFunc

; wartet bis $ms, bis das Fenster $h zu ist
Func FensterZu($h, $ms)
	Local $t = TimerInit()
	While WinExists($h) And BitAND(WinGetState($h), 2)
		If $gSucheAbbruch Or TimerDiff($t) > $ms Then Return False
		Sleep(100)
	WEnd
	Return True
EndFunc

; holt $h nach vorn; False, wenn das nicht gelingt
Func MetVorn($h)
	If _WinAPI_GetForegroundWindow() = $h Then Return True
	WinActivate($h)
	Return WinWaitActive($h, "", 3) <> 0
EndFunc

; Datum heute + $tage als "3.11.26"
Func MetDatum($tage)
	Local $d = StringSplit(_DateAdd("D", $tage, $gMetBeginn), "/", 2)
	Return Int($d[2]) & "." & Int($d[1]) & "." & StringRight($d[0], 2)
EndFunc

; Fenster "Therapiebeginn" mit Datumsfeld (Vorgabe heute), immer im Vordergrund (TOPMOST, und solange es offen
; ist, holt es sich den Fokus zurueck, damit niemand uebersieht, dass der Metforminplan darauf wartet); Enter
; bestaetigt, Esc bricht ab (@error). Rueckgabe JJJJ/MM/TT wie _NowCalcDate
Func MetBeginn()
	Local $g = GUICreate("Metforminplan", 260, 100, -1, -1, BitOR($WS_CAPTION, $WS_SYSMENU), $WS_EX_TOPMOST)
	GUICtrlCreateLabel("Therapiebeginn:", 12, 16, 90, 20)
	Local $d = GUICtrlCreateDate("", 104, 12, 140, 22, $DTS_SHORTDATEFORMAT)
	_GUICtrlDTP_SetFormat(GUICtrlGetHandle($d), "ddd dd.MM.yyyy")
	Local $ok = GUICtrlCreateButton("OK", 76, 60, 80, 28, $BS_DEFPUSHBUTTON)
	Local $ab = GUICtrlCreateButton("Abbrechen", 164, 60, 80, 28)
	GUISetState(@SW_SHOW, $g)
	WinActivate($g)
	GUICtrlSetState($d, $GUI_FOCUS)
	Local $erg = "", $fehler = 1
	While 1
		Local $msg = GUIGetMsg(1)
		If $msg[1] = $g Then
			; Esc kommt als GUI_EVENT_CLOSE
			If $msg[0] = $GUI_EVENT_CLOSE Or $msg[0] = $ab Then ExitLoop
			If $msg[0] = $ok Then
				Local $st = _GUICtrlDTP_GetSystemTime(GUICtrlGetHandle($d))
				$erg = StringFormat("%04d/%02d/%02d", $st[0], $st[1], $st[2])
				$fehler = 0
				ExitLoop
			EndIf
		EndIf
		; nicht im Vordergrund (z.B. weggeklickt): zurueckholen, aber nicht, solange der Kalender aufgeklappt ist
		If Not WinActive($g) And Not _GUICtrlDTP_GetMonthCal(GUICtrlGetHandle($d)) Then
			WinActivate($g)
		EndIf
	WEnd
	GUIDelete($g)
	Return SetError($fehler, 0, $erg)
EndFunc

; 26.11.26: m, ae in der Liste der Karteikarte: letzten Medikamentenplan aendern. Kartei-Filter Medplan ([MedplanAendern]
; Filter=, Vorgabe 3 wie Strg+Alt+3), Strg+Ende (neue Zeile), Pfeil hoch (juengster Dosierplan), w (aendern); ruckt die
; Markierung bei Pfeil hoch nicht nach oben, gibt es keinen Plan. Wartet bis Warten= ms auf den Dosierplan. Waehrend des
; Ablaufs ist die Tastatur gesperrt, Esc bricht ab.
Func MedplanAendern()
	Local $hWnd = WinGetHandle($MOFenster)
	If @error Then Return Meldung("Medical Office nicht gefunden")
	$gSucheAbbruch = False
	$gTastenSperre = True
	$gSucheLaeuft = True
	HinweisStehend("Medikamentenplan aendern ... Esc bricht ab")
	Local $ok = MedplanAendernAblauf($hWnd)
	$gSucheLaeuft = False
	$gTastenSperre = False
	If $gSucheAbbruch Then
		$gSucheAbbruch = False
		Return Meldung("Medikamentenplan aendern abgebrochen (Esc)")
	EndIf
	If $ok Then HinweisWeg()
	Return $ok
EndFunc

Func MedplanAendernAblauf($hWnd)
	If Not FilterWahl(Int(Einst("MedplanAendern", "Filter", $defMAFilter))) Then Return False
	Sleep(Int(Einst("Filter", "Warten", $defFilterWarten)))
	If $gSucheAbbruch Then Return False
	If Not Unten() Then Return False
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return Meldung("Karteikarte nicht gefunden")
	TasteEinspeisen(0x23, False, True) ; Strg+Ende: neue Zeile
	Sleep(400)
	Local $ok1, $ok2
	Local $y1 = KarteiMarkiertY($hGrid, $ok1)
	TasteEinspeisen(0x26, False) ; Pfeil hoch: letzte Zeile
	Sleep(400)
	Local $y2 = KarteiMarkiertY($hGrid, $ok2)
	If $gSucheAbbruch Then Return False
	If Not ($ok2 And (Not $ok1 Or $y2 < $y1 - 3)) Then Return Meldung("Kein Medikamentenplan in der Karteikarte gefunden")
	TasteEinspeisen(0x57, False) ; w: Medplan aendern
	If Not FensterDerKlasse($PlanKlasse, Int(Einst("MedplanAendern", "Warten", $defMAWarten))) Then Return $gSucheAbbruch ? False : Meldung("Dosierplan ging nicht auf")
	Return True
EndFunc

; Strg+Alt+M, P bzw. K: Metformin-Steigerungsplan. Kartei-Filter Medplan ([Metformin] Filter=, Vorgabe 3 wie
; Strg+Alt+3), Strg+Ende, Pfeil hoch, w (juengsten Dosierplan aendern); ruckt die Markierung bei Pfeil hoch
; nicht nach oben, gibt es keinen Plan, dann "mp" (neuer Plan). Im Dosierplan viermal Metformin eintragen
; (MetforminZeile), zuletzt F2. Esc bricht zwischen zwei Schritten ab.
Func MetforminPlan($kasse)
	If Not ModifierLos() Then Return Meldung("Strg/Alt/Umsch noch gedrueckt")
	ToolTip("")
	Local $hWnd = WinGetHandle($MOFenster)
	If @error Then Return Meldung("Medical Office nicht gefunden")
	; vor $gSucheLaeuft, sonst schluckte der Hook das Esc des Fensters
	$gMetBeginn = MetBeginn()
	If @error Then Return Meldung("Metforminplan abgebrochen")
	If Not MetVorn($hWnd) Then Return Meldung("Medical Office laesst sich nicht aktivieren")
	$gSucheAbbruch = False
	$gSucheLaeuft = True
	Local $ok = MetforminAblauf($hWnd, $kasse)
	$gSucheLaeuft = False
	If $gSucheAbbruch Then
		$gSucheAbbruch = False
		Return Meldung("Metforminplan abgebrochen (Esc)")
	EndIf
	If $ok Then Hinweis("Metforminplan " & ($kasse ? "(Kasse)" : "(privat)") & " gespeichert")
	Return $ok
EndFunc

Func MetforminAblauf($hWnd, $kasse)
	HinweisStehend("Metforminplan " & ($kasse ? "(Kasse)" : "(privat)") & " ... Esc bricht ab")
	If Not FilterWahl(Int(Einst("Metformin", "Filter", $defMetFilter))) Then Return False
	Sleep(Int(Einst("Filter", "Warten", $defFilterWarten)))
	If Not Unten() Then Return False
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return Meldung("Karteikarte nicht gefunden")
	TasteEinspeisen(0x23, False, True) ; Strg+Ende
	Sleep(400)
	Local $ok1, $ok2
	Local $y1 = KarteiMarkiertY($hGrid, $ok1)
	TasteEinspeisen(0x26, False) ; Pfeil hoch
	Sleep(400)
	Local $y2 = KarteiMarkiertY($hGrid, $ok2)
	If $gSucheAbbruch Then Return False
	If $ok2 And (Not $ok1 Or $y2 < $y1 - 3) Then
		TasteEinspeisen(0x57, False) ; w: Dosierplan aendern
	Else
		; kein Dosierplan: neuer ueber das Kuerzel
		TasteEinspeisen(0x23, False, True)
		Sleep(300)
		Send("mp", 1)
	EndIf
	Local $hPlan = FensterDerKlasse($PlanKlasse, 10000)
	If Not $hPlan Then Return $gSucheAbbruch ? False : Meldung("Dosierplan ging nicht auf")
	Sleep(Int(Einst("Metformin", "Warten", $defMetWarten)))
	Local $grund = $kasse ? "Zucker" : "Stoffwechsel", $essen = " (nach dem Essen)"
	If Not MetforminZeile($hPlan, $kasse, "", "0,5", $kasse ? "Kasse" : "Privat", MetDatum(0) & " - " & MetDatum(6) & $essen, $grund) Then Return False
	If Not MetforminZeile($hPlan, $kasse, "", "1", "Fremd", MetDatum(7) & " - " & MetDatum(13) & $essen, $grund) Then Return False
	If Not MetforminZeile($hPlan, $kasse, "0,5", "1", "Fremd", MetDatum(14) & " - " & MetDatum(20) & $essen, $grund) Then Return False
	If Not MetforminZeile($hPlan, $kasse, "1", "1", "Fremd", "ab " & MetDatum(21) & $essen, $grund) Then Return False
	If Not MetVorn($hPlan) Then Return Meldung("Dosierplan laesst sich nicht aktivieren")
	TasteEinspeisen(0x71, False) ; F2 speichern
	Return True
EndFunc

; eine Zeile im Dosierplan: Strg+A (Medikamentenkatalog), "Metformin" suchen, "nur rabattierte" bei Kasse an,
; sonst aus, Wirkstaerke 779,86 (1000 mg Metformin-HCl), N3, Enter (Medikament verordnen); dort morgens/abends,
; Rezeptart ("Privat", "Kasse" (ist sie gesperrt, bleibt die Vorgabe), "Fremd"), OK; Katalog mit Esc schliessen;
; im Dosierplan Strg+Ende, 6x Pfeil links (Hinweise), Hinweis, Tab, Pfeil rechts, Grund, Tab
Func MetforminZeile($hPlan, $kasse, $morgens, $abends, $rezept, $hinweis, $grund)
	If $gSucheAbbruch Then Return False
	If Not MetVorn($hPlan) Then Return Meldung("Dosierplan laesst sich nicht aktivieren")
	TasteEinspeisen(0x41, False, True) ; Strg+A: neues Medikament
	Local $hKat = FensterDerKlasse($KatalogKlasse, 8000)
	If Not $hKat Then Return $gSucheAbbruch ? False : Meldung("Medikamentenkatalog ging nicht auf")
	If Not MetVorn($hKat) Then Return Meldung("Medikamentenkatalog laesst sich nicht aktivieren")
	Sleep(300)
	; suchen
	Local $hSuch = ControlGetHandle($hKat, "", "[CLASS:TAlnumEdit; INSTANCE:1]")
	If @error Then Return Meldung("Suchfeld im Medikamentenkatalog nicht gefunden")
	ControlFocus($hKat, "", $hSuch)
	TasteEinspeisen(0x41, False, True) ; Strg+A: alles markieren
	Send("Metformin", 1)
	; die Liste der Wirkstaerken fuellt sich mit dem Suchergebnis; kommt 779,86 nicht, die Lupe druecken
	Local $hW = 0, $t = TimerInit(), $lupe = False
	While 1
		$hW = KatalogWirkCombo($hKat)
		If $hW And ControlCommand($hKat, "", $hW, "FindString", "779,86") <> -1 And Not @error Then ExitLoop
		If $gSucheAbbruch Then Return False
		If TimerDiff($t) > Int(Einst("Metformin", "SuchWarten", $defMetSuchWarten)) Then
			If $lupe Then Return Meldung("Metformin 779,86 nicht im Medikamentenkatalog gefunden")
			$lupe = True
			ControlClick($hKat, "", "[CLASS:TNewBitBtn; INSTANCE:8]")
			$t = TimerInit()
		EndIf
		Sleep(200)
	WEnd
	; nur rabattierte: Kasse an, privat aus
	Local $hBox, $r = KatalogRabattiert($hKat, $hBox)
	If $r < 0 Then Return Meldung("Kaestchen ""nur rabattierte"" nicht zu sehen")
	If $r <> ($kasse ? 1 : 0) Then
		ControlClick($hKat, "", $hBox, "left", 1, 8, 8)
		Sleep(800)
		If KatalogRabattiert($hKat, $hBox) <> ($kasse ? 1 : 0) Then Return Meldung("Kaestchen ""nur rabattierte"" laesst sich nicht umschalten")
	EndIf
	; Wirkstaerke: aufklappen, "7" (erste mit 7 ist 779,86), Enter
	$hW = KatalogWirkCombo($hKat)
	If Not $hW Then Return Meldung("Klappliste ""Alle Wirkstaerken"" nicht gefunden")
	ControlFocus($hKat, "", $hW)
	_SendMessage($hW, 0x14F, 1, 0) ; CB_SHOWDROPDOWN
	Sleep(200)
	TasteEinspeisen(0x37, False) ; 7
	Sleep(100)
	TasteEinspeisen(0x0D, False) ; Enter
	Sleep(600)
	If ControlCommand($hKat, "", $hW, "GetCurrentSelection", "") <> "779,86" Then Return Meldung("Wirkstaerke 779,86 nicht gewaehlt")
	TasteEinspeisen(0x33, True) ; Alt+3: N3
	Sleep(800)
	If $gSucheAbbruch Then Return False
	TasteEinspeisen(0x0D, False) ; Enter: Medikament verordnen
	Local $hDlg = FensterDerKlasse($VerordnenKlasse, 6000)
	If Not $hDlg Then Return $gSucheAbbruch ? False : Meldung("Fenster ""Medikament verordnen"" ging nicht auf")
	If Not MetVorn($hDlg) Then Return Meldung("""Medikament verordnen"" laesst sich nicht aktivieren")
	Sleep(300)
	; zur Sicherheit: verordnet wird Metformin 1000 mg (das Rezeptfeld steht links oben)
	Local $rp = ControlGetText($hDlg, "", "[CLASS:TAlnumMemo; INSTANCE:1]")
	If $rp <> "" And Not StringRegExp($rp, "(?i)metformin.*1000") Then Return Meldung("Unerwartetes Medikament: " & $rp)
	If Not MetDosis($hDlg, "M&orgens", $morgens) Then Return False
	If Not MetDosis($hDlg, "A&bends", $abends) Then Return False
	Local $radio = ($rezept = "Fremd") ? "&Fremdverordnung" : (($rezept = "Kasse") ? "Kassen&rezept" : "&Privatrezept")
	Local $hRadio = ControlGetHandle($hDlg, "", "[CLASS:TRadioButton; TEXT:" & $radio & "]")
	If @error Then Return Meldung("Rezeptart " & StringReplace($radio, "&", "") & " nicht gefunden")
	If ControlCommand($hDlg, "", $hRadio, "IsEnabled", "") Then
		ControlClick($hDlg, "", $hRadio)
		Sleep(200)
		If Not ControlCommand($hDlg, "", $hRadio, "IsChecked", "") Then Return Meldung("Rezeptart " & StringReplace($radio, "&", "") & " nicht gewaehlt")
	EndIf
	If $gSucheAbbruch Then Return False
	ControlClick($hDlg, "", "[CLASS:TmoButton; TEXT:OK]")
	If Not FensterZu($hDlg, 6000) Then Return $gSucheAbbruch ? False : Meldung("""Medikament verordnen"" blieb offen (Rueckfrage?)")
	; Katalog schliessen
	If Not MetVorn($hKat) Then Return Meldung("Medikamentenkatalog laesst sich nicht aktivieren")
	TasteEinspeisen(0x1B, False) ; Esc
	If Not FensterZu($hKat, 5000) Then Return $gSucheAbbruch ? False : Meldung("Medikamentenkatalog blieb offen")
	; Hinweis und Grund in die neue (letzte) Zeile
	If Not MetVorn($hPlan) Then Return Meldung("Dosierplan laesst sich nicht aktivieren")
	Sleep(500)
	TasteEinspeisen(0x23, False, True) ; Strg+Ende
	Sleep(200)
	For $i = 1 To 6
		TasteEinspeisen(0x25, False) ; Pfeil links
		Sleep(60)
	Next
	Send($hinweis, 1)
	Sleep(100)
	TasteEinspeisen(0x09, False) ; Tab
	Sleep(150)
	TasteEinspeisen(0x27, False) ; Pfeil rechts
	Sleep(100)
	Send($grund, 1)
	Sleep(100)
	TasteEinspeisen(0x09, False) ; Tab
	Sleep(300)
	Return True
EndFunc

; "Medikament verordnen": Dosis $wert ("" = nichts) in das Feld rechts neben dem Knopf $knopf (z.B. "A&bends")
Func MetDosis($hDlg, $knopf, $wert)
	If $wert = "" Then Return True
	Local $k = ControlGetPos($hDlg, "", "[CLASS:TmoButton; TEXT:" & $knopf & "]")
	If @error Then Return Meldung("Knopf " & StringReplace($knopf, "&", "") & " nicht gefunden")
	For $i = 1 To 10
		Local $h = ControlGetHandle($hDlg, "", "[CLASS:TFloatxMemo; INSTANCE:" & $i & "]")
		If @error Then ExitLoop
		Local $p = ControlGetPos($hDlg, "", $h)
		If @error Or Abs($p[1] - $k[1]) > 4 Or $p[0] <= $k[0] Or $p[0] > $k[0] + $k[2] + 40 Then ContinueLoop
		ControlFocus($hDlg, "", $h)
		Send("{HOME}+{END}")
		Send($wert, 1)
		Sleep(100)
		If ControlGetText($hDlg, "", $h) <> $wert Then Return Meldung(StringReplace($knopf, "&", "") & ": " & $wert & " nicht eingetragen")
		Return True
	Next
	Return Meldung("Feld " & StringReplace($knopf, "&", "") & " nicht gefunden")
EndFunc

; ist der Briefversand das aktive Fenster? (im Hook, muss schnell sein)
Func BriefAktiv()
	Return StringLeft(_WinAPI_GetWindowText(_WinAPI_GetForegroundWindow()), StringLen($BriefTitel)) = $BriefTitel
EndFunc

; Aufgabe zur Taste im Briefversand, "" wenn die Taste dort nicht belegt ist
Func BriefTaste($vk)
	Switch $vk
		Case 0x4B ; K
			Return "Kontakt"
		Case 0x49 ; I
			Return "KIM"
		Case 0x52 ; R
			Return "Krankenblatt"
		Case 0x4F ; O
			Return "Ordner"
		Case 0x45 ; E
			Return "Empfang"
		Case 0x42 ; B
			Return "Betreff"
		Case 0x4D ; M
			Return "Empfaenger"
		Case 0x46 ; F
			Return "Vorschau"
		Case 0x56 ; V
			Return "Versenden"
	EndSwitch
	Return ""
EndFunc

; Briefversand: klickt mit der echten Maus auf das zu $was gehoerende Control, erst nach dem
; Melden von Strg und Alt als losgelassen (sonst kaeme ein Strg+Alt+Klick an); so koennen, ohne Strg+Alt
; loszulassen, mehrere Tasten nacheinander folgen, z.B. E und V
Func BriefKlick($was)
	Local $hWnd = _WinAPI_GetForegroundWindow()
	If StringLeft(_WinAPI_GetWindowText($hWnd), StringLen($BriefTitel)) <> $BriefTitel Then Return False
	Local $x, $y
	If Not BriefZiel($hWnd, $was, $x, $y) Then Return Meldung($was & " im Briefversand nicht gefunden (Strg+Alt+Umsch+D listet die Controls)")
	BriefLog($was & " bei " & $x & "," & $y & ", gehalten: " & BriefTastenStand())
	; Versenden: erst klicken, wenn Strg und Alt wirklich losgelassen sind (ueber Fernsteuerungen wie RemotePC
	; kommt das von ModifierAus gemeldete Loslassen womoeglich nicht an, der Knopf nimmt Strg+Alt+Klick nicht an)
	If $was = "Versenden" Then
		Local $t = TimerInit()
		While ($gGehaltenMod[0] Or $gGehaltenMod[1] Or $gGehaltenMod[2]) And TimerDiff($t) < 5000
			Sleep(50)
		WEnd
		BriefLog("nach " & Round(TimerDiff($t)) & " ms: " & BriefTastenStand())
	EndIf
	ModifierAus()
	Opt("MouseCoordMode", 1)
	Local $alt = MouseGetPos()
	MouseClick("left", $x, $y, 1, 0)
	; "Versenden/Drucken" reagiert womoeglich erst auf den zweiten Klick: steht der Briefversand nach einer Pause
	; unveraendert vorn und ist bedienbar, noch einmal
	If $was = "Versenden" Then
		Sleep(Int(Einst("Briefversand", "ZweitKlick", "800")))
		If _WinAPI_GetForegroundWindow() = $hWnd And BitAND(WinGetState($hWnd), 4) Then
			BriefLog("Versenden: zweiter Klick")
			MouseClick("left", $x, $y, 1, 0)
		EndIf
	EndIf
	MouseMove($alt[0], $alt[1], 0)
	BriefLog("vorn danach: " & BriefFensterText(_WinAPI_GetForegroundWindow()))
	; nach der Auswahl eines Anhangs (bzw. Esc) steht sonst die Zentrale vorn, nicht wieder der Briefversand
	If $was = "Krankenblatt" Or $was = "Ordner" Then
		$gBriefFenster = $hWnd
		$gBriefWeg = False
		$gBriefZeit = TimerInit()
		AdlibRegister("BriefZurueck", 250)
	EndIf
	Return True
EndFunc

; wartet, bis die Anhang-Auswahl zu ist, und holt dann den Briefversand wieder nach vorn, falls ein anderes Fenster
; von Medical Office (die Zentrale) bzw. keins den Fokus bekam (Strg+Alt zeigte sonst die Kuerzel der Karteikarte,
; die Tasten gingen in die Zentrale); ein Wechsel in ein anderes Programm bleibt unberuehrt
Func BriefZurueck()
	Local $vorn = _WinAPI_GetForegroundWindow()
	If Not WinExists($gBriefFenster) Or TimerDiff($gBriefZeit) > 600000 Then Return AdlibUnRegister("BriefZurueck")
	If $vorn = $gBriefFenster Then
		If $gBriefWeg Then
			BriefLog("Briefversand wieder vorn")
			AdlibUnRegister("BriefZurueck")
		EndIf
		Return
	EndIf
	If Not $gBriefWeg Then BriefLog("Auswahl vorn: " & BriefFensterText($vorn))
	$gBriefWeg = True
	; noch ein Fenster, das dem Briefversand gehoert (die Auswahl selbst): weiter warten
	If $vorn And _WinAPI_GetAncestor($vorn, 3) = $gBriefFenster Then Return
	If $vorn And _WinAPI_GetWindow($vorn, 4) = $gBriefFenster Then Return
	If $vorn And WinGetProcess($vorn) <> WinGetProcess($gBriefFenster) Then Return
	If BitAND(WinGetState($gBriefFenster), 4) = 0 Then Return
	BriefLog("vorn statt Briefversand: " & BriefFensterText($vorn))
	WinActivate($gBriefFenster)
	If WinWaitActive($gBriefFenster, "", 2) Then
		BriefLog("Briefversand nach vorn geholt")
		AdlibUnRegister("BriefZurueck")
	EndIf
EndFunc

Func BriefFensterText($h)
	If Not $h Then Return "(keins)"
	Return _WinAPI_GetClassName($h) & " """ & StringLeft(_WinAPI_GetWindowText($h), 40) & """"
EndFunc

Func BriefTastenStand()
	Return "Strg " & ($gGehaltenMod[0] Or $gGehaltenMod[1]) & ", Alt " & $gGehaltenMod[2] & ", Strg async " & Gedrueckt(0x11) & ", Alt async " & Gedrueckt(0x12)
EndFunc

; Protokoll fuer die Briefversand-Tasten: %APPDATA%\MOReiter\Briefversand.log
Func BriefLog($txt)
	DirCreate(@AppDataDir & "\MOReiter")
	FileWriteLine(@AppDataDir & "\MOReiter\Briefversand.log", @YEAR & "-" & @MON & "-" & @MDAY & " " & @HOUR & ":" & @MIN & ":" & @SEC & "." & @MSEC & "  " & $txt)
EndFunc

; Schildchen fuer die Einblendung im Briefversand: Buchstabe der Taste an der Klickstelle
Func BriefPositionen($hWnd, ByRef $pos)
	Local $tasten[10][2] = [["Kontakt", "K"], ["KIM", "I"], ["Krankenblatt", "R"], ["Ordner", "O"], _
			["Empfang", "E"], ["Betreff", "B"], ["Empfaenger", "M"], ["Vorschau", "F"], ["Versenden", "V"], _
			["Abbrechen", "Esc"]]
	Local $x, $y
	For $i = 0 To UBound($tasten) - 1
		If BriefZiel($hWnd, $tasten[$i][0], $x, $y) Then PosDazu($pos, $x, $y, $tasten[$i][1], "Brief:" & $tasten[$i][0])
	Next
EndFunc

; Bildschirmpunkt $x,$y, auf den fuer $was im Briefversand geklickt wird; False, wenn nicht gefunden
Func BriefZiel($hWnd, $was, ByRef $x, ByRef $y)
	Local $h = 0, $p
	$x = -1
	$y = -1
	Switch $was
		Case "Kontakt"
			$h = TextControl($hWnd, "Kontaktverzeichnis")
		Case "KIM"
			$h = TextControl($hWnd, "KIM-Verzeichnis")
		Case "Krankenblatt"
			$h = TextControl($hWnd, "Krankenblatt")
		Case "Ordner"
			$h = TextControl($hWnd, "Ordner")
		Case "Versenden"
			$h = TextControl($hWnd, "Versenden/Drucken")
		Case "Abbrechen"
			$h = TextControl($hWnd, "Abbrechen")
		Case "Empfang"
			; das Kaestchen sitzt am linken Rand des Controls
			$h = TextControl($hWnd, "Empfangsbest" & ChrW(228) & "tigung anfordern")
			If $h Then
				$p = WinGetPos($h)
				$x = $p[0] + 7
				$y = $p[1] + Int($p[3] / 2)
			EndIf
		Case "Betreff", "Empfaenger", "Vorschau"
			$h = BriefControl($hWnd, $was)
			If $h And $was = "Empfaenger" Then
				; in die erste Zeile, rechts vom Kaestchen, damit es nicht umgeschaltet wird
				$p = WinGetPos($h)
				$x = $p[0] + Int(Einst("Briefversand", "EmpfaengerX", $defEmpfaengerX))
				$y = $p[1] + Int(Einst("Briefversand", "EmpfaengerY", $defEmpfaengerY))
			EndIf
	EndSwitch
	If Not $h Then Return False
	If $x < 0 Then
		$p = WinGetPos($h)
		If @error Then Return False
		$x = $p[0] + Int($p[2] / 2)
		$y = $p[1] + Int($p[3] / 2)
	EndIf
	Return True
EndFunc

; sichtbares Control mit genau diesem Text, 0 wenn keins
Func TextControl($hWnd, $text)
	Local $h = ControlGetHandle($hWnd, "", "[TEXT:" & $text & "]")
	If @error Or Not BitAND(WinGetState($h), 2) Then Return 0
	Return $h
EndFunc

; Betreff-Zeile, Empfaengerliste bzw. Vorschau: aus [Briefversand] $was=<Control in AutoIt-Schreibweise>,
; sonst vermutet: Betreff das oberste einzeilige Eingabefeld, Empfaenger die oberste Liste,
; Vorschau das groesste Control ohne Unterfenster unterhalb des Betreffs in der linken Haelfte
Func BriefControl($hWnd, $was)
	Local $ctl = Einst("Briefversand", $was, "")
	If $ctl <> "" Then
		Local $hc = ControlGetHandle($hWnd, "", $ctl)
		If @error Or Not BitAND(WinGetState($hc), 2) Then Return 0
		Return $hc
	EndIf
	Local $liste = _WinAPI_EnumChildWindows($hWnd)
	If @error Then Return 0
	Local $f = WinGetPos($hWnd), $best = 0, $bestWert = 0, $betreffY = -1
	If $was = "Vorschau" Then
		Local $hb = BriefControl($hWnd, "Betreff")
		If $hb Then
			Local $pb = WinGetPos($hb)
			$betreffY = $pb[1] + $pb[3]
		EndIf
	EndIf
	For $i = 1 To $liste[0][0]
		Local $h = $liste[$i][0], $kl = $liste[$i][1]
		If Not BitAND(WinGetState($h), 2) Then ContinueLoop
		Local $p = WinGetPos($h)
		If @error Then ContinueLoop
		Local $wert = 0
		Switch $was
			Case "Betreff"
				If StringRegExp($kl, "(?i)edit") And Not StringRegExp($kl, "(?i)memo|rich|inner") _
						And $p[2] >= 150 And $p[3] <= 40 Then $wert = 100000 - $p[1]
			Case "Empfaenger"
				If StringRegExp($kl, "(?i)grid|list|tree") And $p[3] >= 40 Then $wert = 100000 - $p[1]
			Case "Vorschau"
				; 5 = GW_CHILD: nur Controls ohne Unterfenster
				If _WinAPI_GetWindow($h, 5) = 0 And $p[1] > $betreffY _
						And $p[0] + $p[2] / 2 < $f[0] + $f[2] / 2 Then $wert = $p[2] * $p[3]
		EndSwitch
		If $wert > $bestWert Then
			$best = $h
			$bestWert = $wert
		EndIf
	Next
	Return $best
EndFunc

; Strg+Alt+Umsch+D: alle Controls des aktiven Fensters mit Klasse, AutoIt-Nummer (INSTANCE), sichtbar,
; Lage relativ zum Fenster und Text in die Zwischenablage und nach Fenster.txt
Func FensterListe()
	Local $hWnd = _WinAPI_GetForegroundWindow()
	Local $f = WinGetPos($hWnd)
	If @error Then Return False
	Local $txt = "Fenster: """ & _WinAPI_GetWindowText($hWnd) & """  Klasse " & _WinAPI_GetClassName($hWnd) _
			& "  Lage " & $f[0] & "," & $f[1] & " " & $f[2] & "x" & $f[3] & @CRLF
	Local $liste = _WinAPI_EnumChildWindows($hWnd, False)
	If Not @error Then
		; INSTANCE zaehlt je Klasse in der Reihenfolge dieser Aufzaehlung
		Local $nr = ObjCreate("Scripting.Dictionary"), $hFokus = ControlGetHandle($hWnd, "", ControlGetFocus($hWnd))
		TextFokus()
		$txt &= $gFokusInfo & @CRLF
		For $i = 1 To $liste[0][0]
			Local $h = $liste[$i][0], $kl = $liste[$i][1]
			$nr.Item($kl) = $nr.Item($kl) + 1
			Local $p = WinGetPos($h)
			If @error Then ContinueLoop
			$txt &= "[CLASS:" & $kl & "; INSTANCE:" & $nr.Item($kl) & "]" _
					& (BitAND(WinGetState($h), 2) ? "" : " (unsichtbar)") & (($h = $hFokus) ? " (Fokus)" : "") _
					& "  " & ($p[0] - $f[0]) & "," & ($p[1] - $f[1]) & " " & $p[2] & "x" & $p[3] _
					& "  """ & StringLeft(_WinAPI_GetWindowText($h), 60) & """" & @CRLF
		Next
	EndIf
	DirCreate(@AppDataDir & "\MOReiter")
	Local $datei = @AppDataDir & "\MOReiter\Fenster.txt"
	; 2 = ueberschreiben, 128 = UTF-8 mit BOM
	Local $fh = FileOpen($datei, 2 + 128)
	FileWrite($fh, $txt)
	FileClose($fh)
	ClipPut($txt)
	Hinweis("Controls in der Zwischenablage und in " & $datei)
	Return True
EndFunc

; ist die Diagnoseerfassung das aktive Fenster? (im Hook, muss schnell sein)
Func DiagAktiv()
	Return StringLeft(_WinAPI_GetWindowText(_WinAPI_GetForegroundWindow()), StringLen($DiagTitel)) = $DiagTitel
EndFunc

; Diagnoseerfassung: klickt die Kurzwahl Nr. $i (0-basiert) in der rechten Fensterhaelfte an
Func DiagnoseWahl($i)
	If $i < 0 Then Return Meldung("Unbekannte Diagnose-Kurzwahl")
	Local $hWnd = WinGetHandle($DiagFenster)
	If @error Then Return Meldung("Diagnoseerfassung nicht geoeffnet")
	If Not WinActive($hWnd) Then
		WinActivate($hWnd)
		If Not WinWaitActive($hWnd, "", 2) Then Return False
		Sleep(100) ; bis das Fenster neu gezeichnet ist
	EndIf
	; bei eingeblendeten Nummern deren Knoepfe nehmen, die Schildchen verdecken sonst die Suche
	Local $k = ($gEinblendung And $gEinblendungWnd = $hWnd) ? $gEinblendungKnoepfe : 0
	EinblendungWeg()
	If Not IsArray($k) Then $k = DiagKnoepfe($hWnd)
	If Not IsArray($k) Then Return Meldung("Keine Diagnose-Kurzwahl gefunden")
	If $i >= UBound($k) Then Return Meldung("Nur " & UBound($k) & " Diagnose-Kurzwahlen sichtbar")
	Return KlickPunkt($hWnd, $k[$i][0], $k[$i][1], "Diagnose-Kurzwahl verdeckt oder nicht sichtbar")
EndFunc

; sucht die Kurzwahl-Knoepfe am Bildschirm und liefert [n][4] in Bildschirmkoordinaten (Mitte x, y,
; Sortierschluessel, linker Rand), geordnet nach [Diagnosen] Reihenfolge, oder 0.
; Die Knoepfe stehen in Spalten dicht untereinander:
; zuerst werden in den ersten Knopfzeilen lange knopfgraue Strecken gesucht (textfreie Pixelzeilen
; eines Knopfs), deren Enden die Spalten ergeben; dann wird je Spalte kurz vor dem rechten Rand
; senkrecht nach den Luecken in der Hintergrundfarbe getastet. Der blaue Fokusrahmen fuellt die
; Luecken um seinen Knopf, solche zusammenhaengenden Stuecke werden nach dem Zeilenabstand geteilt.
Func DiagKnoepfe($hWnd)
	Local $pt = DllStructCreate("int X;int Y")
	_WinAPI_ClientToScreen($hWnd, $pt)
	Local $gr = WinGetClientSize($hWnd)
	If @error Then Return 0
	Local $farbe = Int(Einst("Diagnosen", "KnopfFarbe", $defDiagKnopfFarbe))
	Local $tol = Int(Einst("Diagnosen", "Toleranz", $defDiagToleranz))
	Local $x1 = $pt.X + Int($gr[0] / 2), $x2 = $pt.X + $gr[0] - 1, $y1 = $pt.Y, $y2 = $pt.Y + $gr[1] - 1
	If Not BildLesen($x1, $y1, $x2, $y2) Then Return 0
	; Spalten [n][2]: linker und rechter Rand; nur Strecken ab ca. 100 Pixel, so lang ist in der Mitte
	; zentrierter Text nie auf einer Seite frei
	Local $spalten[0][2], $oben = -1
	For $y = $y1 To $y2 Step 2
		If $oben >= 0 And $y > $oben + 60 Then ExitLoop
		Local $n = 0
		For $x = $x1 To $x2 + 5 Step 5
			If FarbeNah($x, $y, $farbe, $tol) Then
				$n += 1
				ContinueLoop
			EndIf
			If $n >= 20 Then
				Local $e = $x - 5
				While FarbeNah($e + 1, $y, $farbe, $tol)
					$e += 1
				WEnd
				SpalteMerken($spalten, $x - 5 * $n, $e)
				If $oben < 0 Then $oben = $y
			EndIf
			$n = 0
		Next
	Next
	If UBound($spalten) = 0 Then
		$gBild = 0
		Return 0
	EndIf
	Local $zeilen = (Einst("Diagnosen", "Reihenfolge", $defDiagReihenfolge) = "Zeilen")
	Local $k[0][4], $m = 0
	For $c = 0 To UBound($spalten) - 1
		Local $li = $spalten[$c][0], $re = $spalten[$c][1], $mx = Int(($li + $re) / 2)
		; Hintergrund rechts neben der Spalte
		Local $hg = BildFarbe($re + 2, $oben)
		If $hg < 0 Then ContinueLoop
		Local $st[0], $lg[0], $start = -1
		For $y = $oben To $y2 + 1
			Local $luecke = ($y > $y2) Or (FarbeNah($re - 1, $y, $hg, $tol) And FarbeNah($re - 3, $y, $hg, $tol))
			If Not $luecke And $start < 0 Then $start = $y
			If $luecke And $start >= 0 Then
				If $y - $start >= 8 Then
					ReDim $st[UBound($st) + 1], $lg[UBound($lg) + 1]
					$st[UBound($st) - 1] = $start
					$lg[UBound($lg) - 1] = $y - $start
				EndIf
				$start = -1
			EndIf
		Next
		If UBound($st) = 0 Then ContinueLoop
		; typische Knopfhoehe und Luecke
		Local $h = Median($lg), $abst[UBound($st)], $na = 0
		For $j = 1 To UBound($st) - 1
			$abst[$na] = $st[$j] - $st[$j - 1] - $lg[$j - 1]
			$na += 1
		Next
		ReDim $abst[$na]
		Local $l = ($na > 0) ? Median($abst) : 2
		For $j = 0 To UBound($st) - 1
			Local $anz = Round(($lg[$j] + $l) / ($h + $l))
			ReDim $k[$m + ($anz > 1 ? $anz : 1)][4]
			If $anz <= 1 Then
				$k[$m][0] = $mx
				$k[$m][1] = $st[$j] + Int($lg[$j] / 2)
				$k[$m][3] = $li
				$m += 1
			Else
				For $z = 0 To $anz - 1
					$k[$m][0] = $mx
					$k[$m][1] = $st[$j] + $z * ($h + $l) + Int($h / 2)
					$k[$m][3] = $li
					$m += 1
				Next
			EndIf
		Next
	Next
	$gBild = 0
	If $m = 0 Then Return 0
	; Sortierschluessel: spaltenweise ergibt sich die Reihenfolge schon so, zeilenweise nach y, dann x
	For $j = 0 To $m - 1
		$k[$j][2] = $zeilen ? Round($k[$j][1] / 4) * 100000 + $k[$j][0] : $j
	Next
	For $j = 1 To $m - 1
		Local $kx = $k[$j][0], $ky = $k[$j][1], $ks = $k[$j][2], $kl = $k[$j][3], $q = $j
		While $q > 0 And $k[$q - 1][2] > $ks
			For $s = 0 To 3
				$k[$q][$s] = $k[$q - 1][$s]
			Next
			$q -= 1
		WEnd
		$k[$q][0] = $kx
		$k[$q][1] = $ky
		$k[$q][2] = $ks
		$k[$q][3] = $kl
	Next
	Return $k
EndFunc

; nimmt eine Strecke $a..$e als Spalte auf, falls nicht schon eine mit (fast) demselben rechten Rand
; da ist, und haelt die Spalten nach links sortiert
Func SpalteMerken(ByRef $spalten, $a, $e)
	Local $n = UBound($spalten)
	For $i = 0 To $n - 1
		If Abs($spalten[$i][1] - $e) <= 3 Then
			If $a < $spalten[$i][0] Then $spalten[$i][0] = $a
			If $e > $spalten[$i][1] Then $spalten[$i][1] = $e
			Return
		EndIf
	Next
	ReDim $spalten[$n + 1][2]
	While $n > 0 And $spalten[$n - 1][1] > $e
		$spalten[$n][0] = $spalten[$n - 1][0]
		$spalten[$n][1] = $spalten[$n - 1][1]
		$n -= 1
	WEnd
	$spalten[$n][0] = $a
	$spalten[$n][1] = $e
EndFunc

; Median eines Zahlenfelds
Func Median($a)
	For $i = 1 To UBound($a) - 1
		Local $v = $a[$i], $j = $i
		While $j > 0 And $a[$j - 1] > $v
			$a[$j] = $a[$j - 1]
			$j -= 1
		WEnd
		$a[$j] = $v
	Next
	Return $a[Int(UBound($a) / 2)]
EndFunc

; ---- Diagnosesuche (22.11.26): fehlertolerante Suche in ICD-10-GM, Alphabet und eigenen Diagnosetexten ----
; Strg+Alt+S in der Diagnoseerfassung (beide Stufen), und automatisch, wenn die Suche der 1. Stufe nach Enter nichts
; findet ([Diagnosesuche] Automatisch=0 schaltet das ab). Gesucht wird in MOReiter-Diagnosesuche.ps1 (eingebettet,
; laeuft als PowerShell im Hintergrund, s. dort); eingetragen wird ueber das Fenster der 2. Stufe von Medical Office
; ("manuelle Eingabe"): ICD-Code, Diagnosetext, Zusatztext (getippt und geprueft), Prioritaet, Status, Sicherheit, Seite;
; ist alles uebertragen, drueckt MOReiter OK und schliesst die 1. Stufe ([Diagnosesuche] OK=0 bzw. Schliessen=0: nicht).

; ist eine der beiden Stufen der Diagnoseerfassung vorn? (im Hook, muss schnell sein)
Func DiagStufeAktiv()
	Local $k = _WinAPI_GetClassName(_WinAPI_GetForegroundWindow())
	Return $k = $DiagKlasse1 Or $k = $DiagKlasse2
EndFunc

; Hauptschleife: nach Enter im Suchfeld der 1. Stufe warten, ob die Liste "ICD-Code Text" leer bleibt
Func DiagEnterPruefen()
	If Not $gDiagEnter Then
		; Suchprozess vorab starten, sobald die Diagnoseerfassung vorn ist (der erste Start laedt einige Sekunden)
		If $gDiagPid = 0 And Not $gDiagStartVersucht And DiagStufeAktiv() Then
			$gDiagStartVersucht = True
			DiagSucheStarten()
		EndIf
		Return
	EndIf
	Local $ms = TimerDiff($gDiagEnter)
	If $ms < 250 Then Return
	If Einst("Diagnosesuche", "Automatisch", "1") <> "1" Then
		$gDiagEnter = 0
		Return
	EndIf
	Local $h = _WinAPI_GetForegroundWindow()
	If _WinAPI_GetClassName($h) <> $DiagKlasse1 Or $gLaeuft <> "" Then
		$gDiagEnter = 0
		Return
	EndIf
	Local $hEd = DiagSuchfeld($h), $hLv = DiagListe($h)
	; Medical Office setzt den Fokus nach Enter in die Liste, auch wenn sie leer bleibt
	Local $fok = ControlGetHandle($h, "", ControlGetFocus($h))
	If Not $hEd Or Not $hLv Or ($fok <> $hEd And $fok <> $hLv) Then
		$gDiagEnter = 0
		Return
	EndIf
	; 0x1004 = LVM_GETITEMCOUNT
	If _SendMessage($hLv, 0x1004) > 0 Then
		$gDiagEnter = 0
		Return
	EndIf
	If $ms < Int(Einst("Diagnosesuche", "Warten", "1200")) Then Return
	$gDiagEnter = 0
	If StringStripWS(ControlGetText($h, "", $hEd), 3) = "" Then Return
	$gAufgabe = "Diagnosesuche"
EndFunc

; sichtbares Control der Klasse $klasse im Fenster $h mit der groessten Flaeche (bzw. das oberste bei $oben)
Func DiagControl($h, $klasse, $oben = False, $nr = 1)
	Local $best = 0, $wert = -1, $liste[0][2]
	For $i = 1 To 30
		Local $c = ControlGetHandle($h, "", "[CLASS:" & $klasse & "; INSTANCE:" & $i & "]")
		If @error Or Not $c Then ExitLoop
		If Not _WinAPI_IsWindowVisible($c) Then ContinueLoop
		Local $p = WinGetPos($c)
		If @error Then ContinueLoop
		ReDim $liste[UBound($liste) + 1][2]
		$liste[UBound($liste) - 1][0] = $c
		$liste[UBound($liste) - 1][1] = $oben ? $p[1] : -$p[2] * $p[3]
	Next
	; $nr-tes nach dem Schluessel (aufsteigend)
	For $n = 1 To $nr
		$best = 0
		$wert = 0
		Local $bi = -1
		For $i = 0 To UBound($liste) - 1
			If $liste[$i][0] = 0 Then ContinueLoop
			If $bi < 0 Or $liste[$i][1] < $wert Then
				$bi = $i
				$wert = $liste[$i][1]
			EndIf
		Next
		If $bi < 0 Then Return 0
		$best = $liste[$bi][0]
		$liste[$bi][0] = 0
	Next
	Return $best
EndFunc

Func DiagSuchfeld($h)
	Return DiagControl($h, "TAlnumEdit", True)
EndFunc

Func DiagListe($h)
	Return DiagControl($h, "TMOListView")
EndFunc

; Suchprozess starten (ohne zu warten); "" oder Fehlertext
Func DiagSucheStarten($neu = False)
	DiagSucheBeenden()
	Local $ps = @TempDir & "\MOReiter-Diagnosesuche.ps1"
	If Not FileInstall("MOReiter-Diagnosesuche.ps1", $ps, 1) And Not FileExists($ps) Then Return "kann " & $ps & " nicht schreiben"
	; 32-bit-PowerShell: nur dort gibt es den MySQL-ODBC-Treiber (MOReiter.exe ist 32 bit, ohne Umleitung trotzdem ausdruecklich)
	Local $exe = @WindowsDir & "\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
	If Not FileExists($exe) Then $exe = "powershell.exe"
	Local $zugang = Einst("Allgemein", "Zugang", "")
	Local $server = RegWertDL("MOServer", "wser") & "," & RegWertDL("MORes", "wres")
	$gDiagPid = Run('"' & $exe & '" -NoProfile -ExecutionPolicy Bypass -File "' & $ps & '" -Zugang "' & $zugang & '" -Server "' & $server & _
			'" -Port "' & Einst("Allgemein", "MOPort", "2020") & '" -Zwischen "' & @AppDataDir & '\MOReiter\Diagnosen.tsv" -Stunden "' & _
			Einst("Diagnosesuche", "Stunden", "20") & '" -Neu "' & ($neu ? "1" : "0") & '"', "", @SW_HIDE, 1 + 2 + 4)
	If Not $gDiagPid Then Return "PowerShell nicht gestartet"
	$gDiagPuffer = ""
	$gDiagBereit = False
	Return ""
EndFunc

; wartet, bis der Suchprozess bereit ist (startet ihn noetigenfalls); "" oder Fehlertext
Func DiagSucheBereit()
	AdlibUnRegister("DiagSucheBeenden")
	If Not $gDiagPid Or Not ProcessExists($gDiagPid) Then
		Local $f = DiagSucheStarten()
		If $f <> "" Then Return $f
	EndIf
	If $gDiagBereit Then Return ""
	HinweisStehend("Diagnosesuche: lade ICD-10-GM, Alphabet und eigene Diagnosetexte ...")
	Local $a = DiagAntwort("BEREIT", 90000)
	HinweisWeg()
	If @error Then
		DiagSucheBeenden()
		Return $a
	EndIf
	$gDiagBereit = True
	Return ""
EndFunc

Func DiagSucheBeenden()
	AdlibUnRegister("DiagSucheBeenden")
	If $gDiagPid And ProcessExists($gDiagPid) Then
		StdinWrite($gDiagPid)
		ProcessWaitClose($gDiagPid, 2)
		If ProcessExists($gDiagPid) Then ProcessClose($gDiagPid)
	EndIf
	$gDiagPid = 0
	$gDiagBereit = False
	$gDiagStartVersucht = False
EndFunc

; liest bis zur Zeile, die mit $marke beginnt; Rueckgabe der Text davor (bei BEREIT die Zeile selbst), bei Fehler @error
Func DiagAntwort($marke, $ms)
	Local $t = TimerInit()
	While 1
		$gDiagPuffer &= BinaryToString(StdoutRead($gDiagPid, False, True), 4)
		Local $p = StringRegExp($gDiagPuffer, "(?s)^(.*?)(?:^|\r?\n)(" & $marke & "[^\r\n]*)\r?\n", 1)
		If Not @error Then
			$gDiagPuffer = StringMid($gDiagPuffer, StringLen($p[0]) + StringLen($p[1]) + 3)
			$gDiagPuffer = StringRegExpReplace($gDiagPuffer, "^\r?\n", "")
			Return ($marke = "BEREIT") ? $p[1] : $p[0]
		EndIf
		If StringInStr($gDiagPuffer, "FEHLER:") And $marke = "BEREIT" Then Return SetError(1, 0, "Diagnosesuche: " & StringStripWS($gDiagPuffer, 3))
		If Not ProcessExists($gDiagPid) Then
			Local $err = StringStripWS(BinaryToString(StderrRead($gDiagPid, False, True), 4) & " " & $gDiagPuffer, 3)
			Return SetError(1, 0, "Diagnosesuche beendet" & (($err = "") ? "" : ": " & StringLeft($err, 300)))
		EndIf
		If TimerDiff($t) > $ms Then Return SetError(1, 0, "Diagnosesuche antwortet nicht")
		Sleep(10)
	WEnd
EndFunc

; Suchanfrage; Rueckgabe [n][7] (Code, Herkunft, Anzahl, Treffertext, Vorgabetext, Hinweis, Unterschluessel) oder
; @error mit Text
Func DiagSuchen($text)
	Local $leer[0][7]
	$text = StringStripWS(StringRegExpReplace($text, "[\t\r\n]", " "), 3)
	If $text = "" Then Return $leer
	StdinWrite($gDiagPid, StringToBinary("S" & @TAB & $text & @CRLF, 4))
	Local $a = DiagAntwort("ENDE", 10000)
	If @error Then Return SetError(1, 0, $a)
	Local $z = StringSplit(StringStripCR($a), @LF, 2), $erg[UBound($z)][7], $n = 0
	For $l In $z
		Local $f = StringSplit($l, @TAB, 2)
		If UBound($f) < 7 Then ContinueLoop
		For $i = 0 To 6
			$erg[$n][$i] = $f[$i]
		Next
		$n += 1
	Next
	ReDim $erg[$n][7]
	Return $erg
EndFunc

; Strg+Alt+S bzw. automatisch: Suchfenster; Vorgabe fuer die Suche aus dem Suchfeld der 1. bzw. dem Diagnosetext der 2. Stufe
Func Diagnosesuche()
	Local $h = _WinAPI_GetForegroundWindow(), $kl = _WinAPI_GetClassName($h), $vorgabe = ""
	If $kl = $DiagKlasse1 Then
		Local $hEd = DiagSuchfeld($h)
		If $hEd Then $vorgabe = ControlGetText($h, "", $hEd)
	ElseIf $kl = $DiagKlasse2 Then
		Local $hT = DiagControl($h, "TAlnumMemo", True)
		If $hT Then $vorgabe = ControlGetText($h, "", $hT)
	Else
		Return Meldung("Diagnosesuche nur in der Diagnoseerfassung von Medical Office")
	EndIf
	$vorgabe = StringStripWS(StringRegExpReplace($vorgabe, "[\r\n]+", " "), 7)
	Local $f = DiagSucheBereit()
	If $f <> "" Then Return Meldung($f)
	Local $w = DiagSuchFenster($vorgabe)
	If @error Then
		WinActivate($h)
		AdlibRegister("DiagSucheBeenden", 1800000)
		Return True
	EndIf
	AdlibRegister("DiagSucheBeenden", 1800000)
	; waehrend des Eintragens Sanduhr als Mauszeiger und ein Hinweis, damit niemand dazwischen klickt oder tippt
	SanduhrAn()
	Local $ok = DiagEintragen($h, $w)
	SanduhrAus()
	Return $ok
EndFunc

; Mauszeiger systemweit als Sanduhr (der normale Pfeil und die Textmarke werden ersetzt), Hinweis oben links im
; Fenster der Diagnosenerfassung (nicht ueber den Kaestchen, die am Bildschirm abgelesen werden); SanduhrAus stellt
; die Zeiger des Benutzers wieder her (auch beim Beenden von MOReiter)
Func SanduhrAn()
	If $gSanduhr Then Return
	$gSanduhr = True
	; 32514 = OCR_WAIT; ersetzt 32512 = OCR_NORMAL und 32513 = OCR_IBEAM (SetSystemCursor verbraucht die Kopie)
	For $id In StringSplit("32512|32513", "|", 2)
		Local $k = DllCall("user32.dll", "handle", "LoadCursorW", "handle", 0, "int", 32514)
		If @error Or Not $k[0] Then ContinueLoop
		Local $kopie = DllCall("user32.dll", "handle", "CopyIcon", "handle", $k[0])
		If @error Or Not $kopie[0] Then ContinueLoop
		DllCall("user32.dll", "bool", "SetSystemCursor", "handle", $kopie[0], "dword", Int($id))
	Next
	Local $f = WinGetPos("[CLASS:" & $DiagKlasse1 & "]")
	If @error Then
		HinweisStehend("MOReiter tr" & ChrW(228) & "gt die Diagnose ein, bitte warten ...")
	Else
		AdlibUnRegister("HinweisWeg")
		ToolTip("MOReiter tr" & ChrW(228) & "gt die Diagnose ein, bitte warten ...", $f[0] + 200, $f[1] + 2, "MOReiter")
	EndIf
	$gSanduhrHinweis = $gHinweisZahl
EndFunc

Func SanduhrAus()
	If Not $gSanduhr Then Return
	$gSanduhr = False
	; 0x57 = SPI_SETCURSORS: die eingestellten Zeiger neu laden
	DllCall("user32.dll", "bool", "SystemParametersInfoW", "uint", 0x57, "uint", 0, "ptr", 0, "uint", 0)
	If $gHinweisZahl = $gSanduhrHinweis Then ToolTip("")
EndFunc

; Fenster "MOReiter Diagnosesuche"; Rueckgabe [7]: Code, Diagnosetext, Prioritaet ("" = wie MO), Zusatztext,
; Status-, Sicherheits-, Seiten-Kaestchen (Text in MO oder ""); Abbruch: @error
Func DiagSuchFenster($vorgabe)
	; fast bildschirmfuellend (Arbeitsflaeche ohne Taskleiste), damit moeglichst viel Text lesbar ist; die Trefferliste
	; bekommt die Hoehe, die der feste untere Teil (ab $u) uebrig laesst
	Local $wa = _WinAPI_GetWorkArea()
	Local $b = $wa.Right - $wa.Left - 40, $hoe = $wa.Bottom - $wa.Top - 70
	If $b < 1000 Then $b = 1000
	If $hoe < 720 Then $hoe = 720
	Local $u = $hoe - 354
	Local $g = GUICreate("MOReiter Diagnosesuche", $b, $hoe, $wa.Left + 20, $wa.Top + 10, BitOR($WS_CAPTION, $WS_SYSMENU), $WS_EX_TOPMOST)
	GUISetFont(9, 400, 0, "Segoe UI")
	GUICtrlCreateLabel("&Suche:", 12, 15, 60, 20)
	Local $such = GUICtrlCreateInput($vorgabe, 75, 12, $b - 87, 24)
	Local $lv = GUICtrlCreateListView("ICD|Treffer|Herkunft|Vorgabetext (ICD-10-GM)", 12, 44, $b - 24, $u - 50, _
			BitOR($LVS_REPORT, $LVS_SINGLESEL, $LVS_SHOWSELALWAYS, $LVS_NOSORTHEADER), BitOR($LVS_EX_FULLROWSELECT, $LVS_EX_GRIDLINES))
	Local $hLv = GUICtrlGetHandle($lv)
	_GUICtrlListView_SetColumnWidth($hLv, 0, 70)
	Local $breit1 = Int(($b - 24 - 70 - 95 - 25) * 0.45)
	_GUICtrlListView_SetColumnWidth($hLv, 1, $breit1)
	_GUICtrlListView_SetColumnWidth($hLv, 2, 95)
	_GUICtrlListView_SetColumnWidth($hLv, 3, $b - 24 - 70 - $breit1 - 95 - 25)
	Local $info = GUICtrlCreateEdit("", 12, $u, $b - 24, 56, BitOR($ES_READONLY, $ES_MULTILINE, $ES_AUTOVSCROLL))
	GUICtrlSetBkColor($info, 0xF4F4F4)
	GUICtrlCreateLabel("&Diagnosetext:", 12, $u + 67, 85, 20)
	Local $dt = GUICtrlCreateInput($vorgabe, 100, $u + 64, $b - 112, 24)
	GUICtrlCreateLabel("Text:", 100, $u + 96, 35, 20)
	Local $rEigen = GUICtrlCreateRadio("&eigener Text (wie gesucht)", 140, $u + 94, 190, 20)
	Local $rFund = GUICtrlCreateRadio("&Fundtext", 340, $u + 94, 90, 20)
	Local $rVorg = GUICtrlCreateRadio("Vorgabete&xt (ICD-10-GM)", 440, $u + 94, 200, 20)
	GUICtrlSetState($rEigen, $GUI_CHECKED)
	; Prioritaet und Zusatztext
	GUICtrlCreateLabel("&Priorit" & ChrW(228) & "t:", 12, $u + 131, 70, 20)
	Local $prio = GUICtrlCreateCombo("", 85, $u + 128, 200, 24, $CBS_DROPDOWNLIST)
	Local $prioVorgabe = "(wie Medical Office)"
	GUICtrlSetData($prio, $prioVorgabe & "|Hauptdiagnose|Nebendiagnose", $prioVorgabe)
	GUICtrlCreateLabel("freier Zusatz&text:", 300, $u + 131, 110, 20)
	Local $zus = GUICtrlCreateInput("", 410, $u + 128, $b - 422, 24)
	; Kaestchen wie in Medical Office (Beschriftung und Taste gleich), je Gruppe hoechstens eins
	Local $gruppen[3] = ["Status", "Sicherheit", "Seite"]
	Local $texte[3][5] = [["A&kutdiagnose", "Da&uerdiagnose", "a&namnest. Diagnose", "h&istorische Diagnose", "abgeschl&ossene Diagnose"], _
			["&Gesichert", "&Verdacht auf", "&Zustand nach", "&Ausschluss von", ""], ["&Rechts", "&Links", "&Beiderseits", "", ""]]
	Local $kk[3][5], $gw = Int(($b - 24 - 16) / 3), $gx[3] = [12, 12 + $gw + 8, 12 + 2 * ($gw + 8)]
	For $gi = 0 To 2
		GUICtrlCreateGroup($gruppen[$gi] & " (leer: wie Medical Office)", $gx[$gi], $u + 164, $gw, 135)
		For $j = 0 To 4
			$kk[$gi][$j] = 0
			If $texte[$gi][$j] = "" Then ContinueLoop
			$kk[$gi][$j] = GUICtrlCreateCheckbox($texte[$gi][$j], $gx[$gi] + 12, $u + 184 + 22 * $j, $gw - 30, 20)
		Next
		GUICtrlCreateGroup("", -99, -99, 1, 1)
	Next
	Local $ok = GUICtrlCreateButton("Eintragen (Enter)", $b - 272, $hoe - 42, 130, 30, $BS_DEFPUSHBUTTON)
	Local $ab = GUICtrlCreateButton("Abbrechen (Esc)", $b - 134, $hoe - 42, 122, 30)
	GUICtrlCreateLabel("Enter: markierten Treffer in Medical Office eintragen, speichern und die Diagnoseerfassung schlie" & ChrW(223) & "en, Esc: abbrechen; " & _
			"Tippfehler und Schreibweisen (c/k/z, ae/" & ChrW(228) & ", ph/f ...) werden toleriert; Pfeile im Suchfeld w" & ChrW(228) & "hlen den Treffer", 12, $hoe - 36, $b - 300, 32)
	GUICtrlSetColor(-1, 0x606060)
	GUISetState(@SW_SHOW, $g)
	WinActivate($g)
	GUICtrlSetState($such, $GUI_FOCUS)
	; markiert den Suchtext, damit man gleich ueberschreiben kann; 0xB1 = EM_SETSEL
	GUICtrlSendMsg($such, 0xB1, 0, -1)
	; Pfeil hoch/runter im Suchfeld bewegen die Markierung in der Trefferliste (Tastenkuerzel nur, solange das Suchfeld
	; den Fokus hat, sonst gehoeren die Pfeile den anderen Controls)
	; Enter und Esc ausdruecklich als Tastenkuerzel (ueberall, auch in der Liste; Enter in der aufgeklappten Klappliste
	; schliesst nur diese)
	Local $hoch = GUICtrlCreateDummy(), $runter = GUICtrlCreateDummy(), $bhoch = GUICtrlCreateDummy(), $brunter = GUICtrlCreateDummy()
	Local $enter = GUICtrlCreateDummy(), $esc = GUICtrlCreateDummy()
	Local $akzImmer[2][2] = [["{ENTER}", $enter], ["{ESC}", $esc]]
	Local $akz[6][2] = [["{ENTER}", $enter], ["{ESC}", $esc], ["{UP}", $hoch], ["{DOWN}", $runter], ["{PGUP}", $bhoch], ["{PGDN}", $brunter]]
	Local $akzAn = False, $tipp = ""
	GUISetAccelerators($akzImmer, $g)
	Local $erg[7], $fehler = 1, $t = TimerInit(), $treffer = 0, $sel = -2
	Local $gesucht = Chr(1), $gelesen = Chr(1), $geaendert = TimerInit()
	; Art des Diagnosetexts; $dtAuto: zuletzt automatisch eingesetzter Text (von Hand geaendert: bleibt stehen)
	Local $art = "eigen", $dtAuto = $vorgabe, $neuSetzen = False
	While 1
		Local $msg = GUIGetMsg(1)
		If $msg[1] = $g Then
			If $msg[0] = $enter Then
				; 0x157 = CB_GETDROPPEDSTATE, 0x14F = CB_SHOWDROPDOWN
				Local $hPrio = GUICtrlGetHandle($prio)
				If _SendMessage($hPrio, 0x157) Then
					_SendMessage($hPrio, 0x14F, 0)
					ContinueLoop
				EndIf
				$msg[0] = $ok
			EndIf
			Switch $msg[0]
				Case $GUI_EVENT_CLOSE, $ab, $esc
					ExitLoop
				Case $ok
					Local $i = _GUICtrlListView_GetNextItem($hLv)
					If $i < 0 Or Not IsArray($treffer) Or $i >= UBound($treffer) Then
						Hinweis("Bitte einen Treffer markieren")
						ContinueLoop
					EndIf
					; nicht endstellig: die endstelligen Codes darunter zur Auswahl stellen (der Diagnosetext bleibt)
					If $treffer[$i][5] = "nicht endstellig" Then
						If GUICtrlRead($dt) = $dtAuto Then $dtAuto = Chr(1)
						GUICtrlSetData($such, StringTrimRight($treffer[$i][0], StringRight($treffer[$i][0], 1) = "-" ? 1 : 0))
						GUICtrlSetState($such, $GUI_FOCUS)
						ContinueLoop
					EndIf
					$erg[0] = $treffer[$i][0]
					$erg[1] = StringStripWS(GUICtrlRead($dt), 3)
					$erg[2] = (GUICtrlRead($prio) = $prioVorgabe) ? "" : GUICtrlRead($prio)
					$erg[3] = StringStripWS(GUICtrlRead($zus), 3)
					For $gi = 0 To 2
						$erg[4 + $gi] = ""
						For $j = 0 To 4
							If $kk[$gi][$j] And BitAND(GUICtrlRead($kk[$gi][$j]), $GUI_CHECKED) Then $erg[4 + $gi] = $texte[$gi][$j]
						Next
					Next
					$fehler = 0
					ExitLoop
				Case $rEigen, $rFund, $rVorg
					$art = ($msg[0] = $rEigen) ? "eigen" : (($msg[0] = $rFund) ? "fund" : "vorg")
					$neuSetzen = True
				Case $hoch, $runter, $bhoch, $brunter
					If IsArray($treffer) And UBound($treffer) > 0 Then
						Local $schritt = ($msg[0] = $hoch) ? -1 : (($msg[0] = $runter) ? 1 : (($msg[0] = $bhoch) ? -10 : 10))
						Local $ni = _GUICtrlListView_GetNextItem($hLv) + $schritt
						If $ni < 0 Then $ni = 0
						If $ni > UBound($treffer) - 1 Then $ni = UBound($treffer) - 1
						_GUICtrlListView_SetItemSelected($hLv, $ni, True, True)
						_GUICtrlListView_EnsureVisible($hLv, $ni)
					EndIf
			EndSwitch
			; je Gruppe hoechstens ein Kaestchen
			For $gi = 0 To 2
				For $j = 0 To 4
					If $kk[$gi][$j] = 0 Or $msg[0] <> $kk[$gi][$j] Then ContinueLoop
					If Not BitAND(GUICtrlRead($msg[0]), $GUI_CHECKED) Then ContinueLoop
					For $q = 0 To 4
						If $q <> $j And $kk[$gi][$q] Then GUICtrlSetState($kk[$gi][$q], $GUI_UNCHECKED)
					Next
				Next
			Next
		EndIf
		Local $imSuch = (ControlGetHandle($g, "", ControlGetFocus($g)) = GUICtrlGetHandle($such))
		If $imSuch <> $akzAn Then
			$akzAn = $imSuch
			GUISetAccelerators($akzAn ? $akz : $akzImmer, $g)
		EndIf
		; Suche bei jeder Aenderung, nach 150 ms Ruhe
		Local $s = GUICtrlRead($such)
		If $s <> $gelesen Then
			$gelesen = $s
			$geaendert = TimerInit()
		EndIf
		If $s <> $gesucht And TimerDiff($geaendert) > 150 Then
			$gesucht = $s
			Local $r = DiagSuchen($s)
			If @error Then
				GUICtrlSetData($info, $r)
			Else
				$treffer = $r
				_GUICtrlListView_BeginUpdate($hLv)
				_GUICtrlListView_DeleteAllItems($hLv)
				For $i = 0 To UBound($r) - 1
					Local $he = ($r[$i][1] = "E") ? "eigen (" & $r[$i][2] & ")" : (($r[$i][1] = "A") ? "Alphabet" : "ICD-10-GM")
					_GUICtrlListView_AddItem($hLv, $r[$i][0])
					_GUICtrlListView_AddSubItem($hLv, $i, $r[$i][3], 1)
					_GUICtrlListView_AddSubItem($hLv, $i, $he, 2)
					_GUICtrlListView_AddSubItem($hLv, $i, (($r[$i][5] = "") ? "" : "[" & $r[$i][5] & "] ") & $r[$i][4], 3)
				Next
				_GUICtrlListView_EndUpdate($hLv)
				; markiert und mit dem Tastaturfokus, sonst braucht Pfeil runter nach Tab in die Liste zwei Druecke
				If UBound($r) > 0 Then _GUICtrlListView_SetItemSelected($hLv, 0, True, True)
				If UBound($r) = 0 Then GUICtrlSetData($info, ($s = "") ? "" : "keine Treffer")
			EndIf
			$sel = -2
		EndIf
		; Auswahl, Suchtext oder Art geaendert: Vorgabetext zeigen, Diagnosetext nach der gewaehlten Art (solange er nicht
		; von Hand geaendert wurde; ein Klick auf die Art setzt ihn immer)
		Local $i = _GUICtrlListView_GetNextItem($hLv)
		If ($i <> $sel Or $neuSetzen) And IsArray($treffer) Then
			$sel = $i
			Local $neu = StringStripWS($gesucht, 3)
			If $i >= 0 And $i < UBound($treffer) Then
				GUICtrlSetData($info, $treffer[$i][0] & ": " & (($treffer[$i][4] = "") ? "(nicht im aktuellen ICD-10-GM)" : $treffer[$i][4]) & _
						(($treffer[$i][5] = "") ? "" : "   [" & $treffer[$i][5] & "]") & _
						(($treffer[$i][6] = "") ? "" : @CRLF & "Enter zeigt die endstelligen: " & $treffer[$i][6]))
				; Tipp mit dem ICD-Text unter der markierten Zeile (auch bei Pfeiltasten)
				$tipp = $treffer[$i][0] & ": " & (($treffer[$i][4] = "") ? "(nicht im aktuellen ICD-10-GM)" : $treffer[$i][4]) & _
						(($treffer[$i][5] = "") ? "" : @CRLF & "[" & $treffer[$i][5] & "]") & _
						(($treffer[$i][6] = "") ? "" : @CRLF & "Enter zeigt die endstelligen: " & StringReplace($treffer[$i][6], "; ", @CRLF))
				DiagTipp($hLv, $i, $tipp)
				If $art = "fund" Then $neu = $treffer[$i][3]
				If $art = "vorg" And $treffer[$i][4] <> "" Then $neu = $treffer[$i][4]
			EndIf
			If $neuSetzen Or GUICtrlRead($dt) = $dtAuto Then
				GUICtrlSetData($dt, $neu)
				$dtAuto = $neu
			EndIf
			$neuSetzen = False
		EndIf
		If TimerDiff($t) < 3000 And Not WinActive($g) Then WinActivate($g)
		; Tipp weg, solange ein anderes Fenster vorn ist, danach wieder
		If $tipp <> "" And Not WinActive($g) Then
			ToolTip("")
			$tipp = ""
			$sel = -2
		EndIf
		Sleep(10)
	WEnd
	ToolTip("")
	GUIDelete($g)
	Return SetError($fehler, 0, $erg)
EndFunc

; Tipp $text unter der Zeile $i der Liste (rechts neben der Code-Spalte), bzw. darueber, wenn unten kein Platz ist
Func DiagTipp($hLv, $i, $text)
	Local $r = _GUICtrlListView_GetItemRect($hLv, $i)
	Local $pt = DllStructCreate("int X;int Y")
	$pt.X = $r[0] + 80
	$pt.Y = $r[3] + 2
	_WinAPI_ClientToScreen($hLv, $pt)
	Local $lv = WinGetPos($hLv), $zeilen = UBound(StringSplit($text, @LF, 2))
	If @error Or $pt.Y < $lv[1] Or $pt.Y > $lv[1] + $lv[3] Then Return ToolTip("")
	Local $y = $pt.Y
	If $y + 18 * $zeilen + 10 > @DesktopHeight Then $y = $pt.Y - ($r[3] - $r[1]) - 18 * $zeilen - 14
	ToolTip($text, $pt.X, $y)
EndFunc

; traegt die Auswahl ins Fenster der 2. Stufe ein (oeffnet es noetigenfalls ueber "manuelle Eingabe" der 1. Stufe)
Func DiagEintragen($hVorher, $w)
	Local $tEin = TimerInit()
	Local $h2 = WinGetHandle("[CLASS:" & $DiagKlasse2 & "]")
	If @error Or Not BitAND(WinGetState($h2), 2) Then
		Local $h1 = WinGetHandle("[CLASS:" & $DiagKlasse1 & "]")
		If @error Then Return Meldung("Diagnoseerfassung nicht mehr offen")
		WinActivate($h1)
		If Not WinWaitActive($h1, "", 2) Then Return Meldung("Diagnoseerfassung laesst sich nicht aktivieren")
		If Not ControlClick($h1, "", "[CLASS:TmoButton; TEXT:&manuelle Eingabe]") Then Return Meldung("Knopf ""manuelle Eingabe"" nicht gefunden")
		$h2 = WinWait("[CLASS:" & $DiagKlasse2 & "]", "", 5)
		If Not $h2 Then Return Meldung("Fenster der Diagnosenerfassung (2. Stufe) erscheint nicht")
	EndIf
	WinActivate($h2)
	If Not WinWaitActive($h2, "", 2) Then Return Meldung("Diagnosenerfassung (2. Stufe) laesst sich nicht aktivieren")
	Sleep(150)
	; ICD-Code eintippen und mit Tab bestaetigen, Medical Office fuellt dann den Vorgabetext ein
	Local $hIcd = DiagControl($h2, "TAlnumEdit", True)
	If Not $hIcd Then Return Meldung("ICD-Feld nicht gefunden")
	Local $hText = DiagControl($h2, "TAlnumMemo", True, 1), $hZus = DiagControl($h2, "TAlnumMemo", True, 2)
	Local $textVorher = $hText ? ControlGetText($h2, "", $hText) : ""
	ControlFocus($h2, "", $hIcd)
	ControlSetText($h2, "", $hIcd, "")
	Send($w[0], 1)
	Send("{TAB}")
	; bis der Vorgabetext da ist (oder sich geaendert hat), hoechstens 2 s
	Local $t = TimerInit()
	While TimerDiff($t) < 2000
		Sleep(50)
		If Not WinActive($h2) Then ExitLoop
		If $hText And ControlGetText($h2, "", $hText) <> $textVorher And ControlGetText($h2, "", $hText) <> "" Then ExitLoop
	WEnd
	If Not WinActive($h2) Then Return Meldung("Medical Office hat nach dem ICD-Code " & $w[0] & " ein anderes Fenster geoeffnet, bitte dort weiter")
	Sleep(100)
	; Text und Zusatztext tippen: per WM_SETTEXT gesetzt, zeigte Medical Office sie zwar, speicherte aber den Vorgabetext
	Local $fehlt = ""
	If $hText And $w[1] <> "" And Not DiagTippen($h2, $hText, $w[1]) Then $fehlt &= ", Text"
	If $hZus And $w[3] <> "" And Not DiagTippen($h2, $hZus, $w[3]) Then $fehlt &= ", Zusatztext"
	If $w[2] <> "" Then DiagPrioritaet($h2, $w[2])
	Local $gruppen[3][5] = [["A&kutdiagnose", "Da&uerdiagnose", "a&namnest. Diagnose", "h&istorische Diagnose", "abgeschl&ossene Diagnose"], _
			["&Gesichert", "&Verdacht auf", "&Zustand nach", "&Ausschluss von", ""], ["&Rechts", "&Links", "&Beiderseits", "", ""]]
	Local $nicht = ""
	For $gi = 0 To 2
		If $w[4 + $gi] = "" Then ContinueLoop
		If Not DiagKaestchen($h2, $w[4 + $gi], True) Then $nicht &= ", " & StringReplace($w[4 + $gi], "&", "")
		; die anderen der Gruppe aus (Medical Office tut das nicht immer selbst)
		For $j = 0 To 4
			If $gruppen[$gi][$j] <> "" And $gruppen[$gi][$j] <> $w[4 + $gi] Then
				If Not DiagKaestchen($h2, $gruppen[$gi][$j], False) Then $nicht &= ", " & StringReplace($gruppen[$gi][$j], "&", "") & " aus"
			EndIf
		Next
	Next
	If $nicht <> "" Then $fehlt &= ", " & $nicht
	Protokoll("Diagnosesuche: eingetragen in " & Round(TimerDiff($gLaeuftZeit) / 1000, 1) & " s seit Aufgabenbeginn, davon Eintragen " & _
			Round(TimerDiff($tEin) / 1000, 1) & " s")
	Local $okKnopf = "[CLASS:TmoButton; TEXT:OK]"
	; nicht alles uebertragen oder [Diagnosesuche] OK=0: der Benutzer prueft und drueckt OK selbst
	If $fehlt <> "" Or Einst("Diagnosesuche", "OK", "1") <> "1" Then
		ControlFocus($h2, "", $okKnopf)
		If $fehlt <> "" Then Hinweis("Bitte selbst pr" & ChrW(252) & "fen und mit OK speichern: " & StringTrimLeft($fehlt, 2), 8000)
		Return True
	EndIf
	; speichern; bleibt das Fenster offen (Rueckfrage, Pflichtfeld), uebernimmt der Benutzer
	ControlClick($h2, "", $okKnopf)
	If Not WinWaitClose($h2, "", 5) Then Return Meldung("Medical Office hat die Diagnose noch nicht gespeichert, bitte im Fenster nachsehen")
	; danach die Diagnoseerfassung (1. Stufe) schliessen wie mit Esc ([Diagnosesuche] Schliessen=0: offen lassen)
	If Einst("Diagnosesuche", "Schliessen", "1") <> "1" Then Return True
	Local $h1 = WinWait("[CLASS:" & $DiagKlasse1 & "]", "", 3)
	If Not $h1 Then Return True
	WinActivate($h1)
	If Not WinWaitActive($h1, "", 2) Then Return True
	Sleep(200)
	If Not ControlClick($h1, "", "[CLASS:TmoButton; TEXT:Schlie" & ChrW(223) & "en]") Then Send("{ESC}")
	WinWaitClose($h1, "", 3)
	Return True
EndFunc

; tippt $text in das Textfeld $hFeld der 2. Stufe (vorhandenen Text ersetzen) und prueft ihn; True, wenn er dasteht
Func DiagTippen($h2, $hFeld, $text)
	If Not WinActive($h2) Then
		WinActivate($h2)
		If Not WinWaitActive($h2, "", 1) Then Return False
	EndIf
	ControlFocus($h2, "", $hFeld)
	Sleep(50)
	Send("^{HOME}^+{END}{DEL}")
	Sleep(50)
	Send(StringRegExpReplace($text, "[\r\n]+", " "), 1)
	Sleep(150)
	Return StringStripWS(StringRegExpReplace(ControlGetText($h2, "", $hFeld), "\s+", " "), 3) = StringStripWS(StringRegExpReplace($text, "\s+", " "), 3)
EndFunc

; Kaestchen der 2. Stufe auf $an setzen (per Klick, damit Medical Office es mitbekommt); False, wenn sein Zustand nicht
; abzulesen ist oder der Klick nicht wirkte
Func DiagKaestchen($h2, $text, $an)
	Local $c = ControlGetHandle($h2, "", "[CLASS:TNewCheckBox; TEXT:" & $text & "]")
	If @error Or Not $c Then Return False
	; abgelesen wird am Bildschirm: das Fenster muss vorn sein
	If Not WinActive($h2) Then
		WinActivate($h2)
		WinWaitActive($h2, "", 1)
		Sleep(100)
	EndIf
	Local $ist = KaestchenAn($c)
	If $ist < 0 Then Return DiagKaestchenFehler($text, "verdeckt", $c)
	If $ist = ($an ? 1 : 0) Then Return True
	ControlClick($h2, "", $c)
	Sleep(80)
	$ist = KaestchenAn($c)
	If $ist = ($an ? 1 : 0) Then Return True
	Return DiagKaestchenFehler($text, "nach dem Klick " & $ist, $c)
EndFunc

; ins Protokoll (Aufrufe.log), was das Kaestchen verdeckt (nur die Fensterklasse, Titel koennen Patientennamen tragen)
Func DiagKaestchenFehler($text, $grund, $c)
	Local $p = WinGetPos($c), $pt = DllStructCreate("int X;int Y")
	If Not @error Then
		$pt.X = $p[0] + 7
		$pt.Y = $p[1] + Int($p[3] / 2)
	EndIf
	Protokoll("Diagnosesuche: Kaestchen " & StringReplace($text, "&", "") & " " & $grund & ", an der Stelle " & _
			_WinAPI_GetClassName(_WinAPI_WindowFromPoint($pt)) & ", vorn " & _WinAPI_GetClassName(_WinAPI_GetForegroundWindow()))
	Return False
EndFunc

; ist das Kaestchen $c (TNewCheckBox) angekreuzt? 1 / 0, -1 = verdeckt bzw. nicht zu sehen. Es meldet seinen Zustand
; nicht (BM_GETCHECK immer 0), daher am Bildschirm: Kaestchen links, senkrecht mittig, das Kreuz hat dunkle bzw. blaue
; Punkte mit wenig Rot und Gruen (gemessen 22.11.26 in der Diagnosenerfassung: angekreuzt 24, leer 0)
Func KaestchenAn($c)
	Local $p = WinGetPos($c)
	If @error Then Return -1
	Local $ym = $p[1] + Int($p[3] / 2), $pt = DllStructCreate("int X;int Y")
	$pt.X = $p[0] + 7
	$pt.Y = $ym
	If _WinAPI_WindowFromPoint($pt) <> $c Then Return -1
	; ein Bildschirmfoto des Kaestchens statt 81 einzelner PixelGetColor (die brauchen je einige ms)
	If Not BildLesen($p[0] + 3, $ym - 4, $p[0] + 11, $ym + 4) Then Return -1
	Local $n = 0
	For $x = $p[0] + 3 To $p[0] + 11
		For $y = $ym - 4 To $ym + 4
			Local $f = BildFarbe($x, $y)
			If $f >= 0 And BitAND(BitShift($f, 16), 255) < 150 And BitAND(BitShift($f, 8), 255) < 150 Then $n += 1
		Next
	Next
	$gBild = 0
	Return ($n >= 8) ? 1 : 0
EndFunc

; Prioritaet in der Klappliste der 2. Stufe waehlen (Eintrag, der mit $text beginnt) und Medical Office melden
Func DiagPrioritaet($h2, $text)
	Local $hCb = DiagControl($h2, "TNewComboBox")
	If Not $hCb Then Return
	; 0x14C = CB_FINDSTRING, 0x14E = CB_SETCURSEL; WM_COMMAND mit CBN_SELCHANGE (1) an das Elternfenster
	Local $i = _SendMessage($hCb, 0x14C, -1, $text, 0, "int", "wstr")
	If $i < 0 Then Return
	_SendMessage($hCb, 0x14E, $i)
	_SendMessage(_WinAPI_GetParent($hCb), 0x111, BitOR(_WinAPI_GetDlgCtrlID($hCb), BitShift(1, -16)), $hCb)
EndFunc

; ist das Hauptfenster von Medical Office aktiv? (im Hook, muss schnell sein)
Func MOAktiv()
	Local $h = _WinAPI_GetForegroundWindow()
	Return _WinAPI_GetClassName($h) = "OWL_Window" And StringLeft(_WinAPI_GetWindowText($h), 14) = "Medical Office"
EndFunc

; Krankenblatt-Liste (Container in Kartei, Krankenblatt, ePA): in der markierten Zeile auf den Pfeil
; nach oben klicken, der hellblau ist, solange der Eintrag noch nicht in die ePA hochgeladen ist.
; Die Liste (TmoStringGrid) hat keine ansprechbaren Zeilen, daher per Bildschirm: markierte Zeile an
; ihrem Hintergrund suchen, in ihrer ersten Textzeile nach einem hellblauen senkrechten Pfeilschaft
; tasten und zur Sicherheit die beiden schraegen Arme der Pfeilspitze pruefen (Text kann durch
; Kantenglaettung einzelne hellblaue Pixel haben, aber keine Pfeilspitze).
Func Hochladen()
	Local $hWnd = WinGetHandle($MOFenster)
	If @error Or Not WinActive($hWnd) Then Return False
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return Meldung("Keine Krankenblatt-Liste gefunden")
	If Not ModifierLos() Then Return Meldung("Strg und Alt bitte loslassen")
	Local $x, $y
	Local $fehler = HochladenStelle($hGrid, $x, $y)
	If $fehler <> "" Then Return Meldung($fehler)
	Opt("MouseCoordMode", 1)
	Local $alt = MouseGetPos()
	MouseClick("left", $x, $y, 1, 0)
	MouseMove($alt[0], $alt[1], 0)
	; im Fenster "MEDICAL OFFICE - ePA3.0 - Datensatz" kurz nach dem Erscheinen "Hochladen" druecken
	; 8.12.26: bei Arztbriefen kommt kein Fenster, MO laedt direkt hoch und faerbt den Pfeil nach einigen s schwarz
	Local $hDlg = 0, $tDlg = TimerInit()
	While TimerDiff($tDlg) < 15000
		$hDlg = WinGetHandle($EpaDialog)
		If Not @error And $hDlg Then ExitLoop
		$hDlg = 0
		If TimerDiff($tDlg) > 2000 And HochladenStelle($hGrid, $x, $y) = "Schon in der ePA (Pfeil ist schwarz)" Then Return True
		Sleep(500)
	WEnd
	If Not $hDlg Then Return Meldung("Fenster ""MEDICAL OFFICE - ePA"" ist nicht erschienen, Pfeil nicht schwarz geworden")
	Local $hKnopf = KnopfBereit($hDlg, "Hochladen", 5000)
	If Not $hKnopf Then Return Meldung("Knopf ""Hochladen"" nicht bereit")
	Sleep(Int(Einst("Hochladen", "Warten", $defHochladenWarten)))
	; schon offene Dialoge merken, damit nur ein neu erscheinender Leistungsdialog bestaetigt wird
	Local $vorher = WinList($LeistungDialog)
	For $i = 1 To $vorher[0][0]
		$vorher[$i][0] = BitAND(WinGetState($vorher[$i][1]), 2) ? "sichtbar" : ""
	Next
	If Not KnopfKlick($hDlg, $hKnopf) Then Return False
	; manchmal folgt nach dem Hochladen ein Dialog zur Leistungsdokumentation: dort "Uebernehmen"
	If Not WinWaitClose($hDlg, "", 30) Then Return True
	Local $t = TimerInit(), $max = Int(Einst("Hochladen", "LeistungWarten", $defLeistungWarten))
	While TimerDiff($t) < $max
		Local $liste = WinList($LeistungDialog)
		For $i = 1 To $liste[0][0]
			If Not BitAND(WinGetState($liste[$i][1]), 2) Or InWinList($vorher, $liste[$i][1]) Then ContinueLoop
			Local $hUeb = KnopfBereit($liste[$i][1], ChrW(220) & "bernehmen", 1000)
			If $hUeb Then
				Sleep(Int(Einst("Hochladen", "Warten", $defHochladenWarten)))
				Return KnopfKlick($liste[$i][1], $hUeb)
			EndIf
		Next
		Sleep(50)
	WEnd
	Return True
EndFunc

; sucht in der markierten Zeile der Liste $hGrid den hellblauen Pfeil nach oben und liefert seine
; Bildschirmstelle in $x,$y; Rueckgabe "" bei Erfolg, sonst der Grund
Func HochladenStelle($hGrid, ByRef $x, ByRef $y)
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Krankenblatt-Liste nicht sichtbar"
	Opt("PixelCoordMode", 1)
	Local $p = PixelSearch($g[0] + 4, $g[1] + $KbKopfHoehe, $g[0] + 4, $g[1] + $g[3] - 3, $KbMarkiertFarbe, 6)
	If @error Then Return "Keine markierte Zeile sichtbar"
	$y = $p[1] + $KbPfeilY
	; den Streifen um die Suchhoehe einmal einlesen, statt jedes Pixel einzeln (je ca. 15-20 ms) abzufragen
	If Not BildLesen($g[0] + 2, $y - 27, $g[0] + $g[2] - 18, $y + 9) Then Return "Bildschirm nicht lesbar"
	; 15.12.26: liegt die rote Quartalslinie ueber der markierten Zeile, beginnt die Markierungsfarbe ein paar Pixel tiefer
	; und die Suchhoehe trifft das dunklere Pixel im Schaft: auch etwas darueber und darunter suchen
	Local $dys[5] = [0, -2, 2, -3, 3], $dunkel = -1
	$x = -1
	For $dy In $dys
		$x = PfeilSchaft($g[0] + 4, $g[0] + $g[2] - 20, $y + $dy, $KbPfeilHell, True)
		If $x >= 0 Then
			$y += $dy
			ExitLoop
		EndIf
	Next
	If $x < 0 Then
		For $dy In $dys
			$dunkel = PfeilSchaft($g[0] + 4, $g[0] + $g[2] - 20, $y + $dy, $KbPfeilDunkel, False)
			If $dunkel >= 0 Then ExitLoop
		Next
	EndIf
	$gBild = 0
	If $x >= 0 Then Return ""
	If $dunkel >= 0 Then Return "Schon in der ePA (Pfeil ist schwarz)"
	Return "Kein Pfeil zum Hochladen in der markierten Zeile"
EndFunc

; wartet bis zu $ms, bis das Fenster $hDlg sichtbar und sein Knopf $text sichtbar und bedienbar ist
; (Delphi legt Fenster erst unsichtbar an, ein Klick zu frueh geht ins Leere); liefert den Knopf oder 0
Func KnopfBereit($hDlg, $text, $ms)
	Local $t = TimerInit()
	While TimerDiff($t) < $ms
		Local $h = ControlGetHandle($hDlg, "", "[CLASS:TmoButtonFlat; TEXT:" & $text & "]")
		If Not @error And BitAND(WinGetState($hDlg), 2) And BitAND(WinGetState($h), 2) _
				And ControlCommand($hDlg, "", $h, "IsEnabled", "") Then Return $h
		Sleep(20)
	WEnd
	Return 0
EndFunc

; nur sichtbare zaehlen: ein versteckt vorgehaltener Dialog, der spaeter erscheint, gilt als neu
Func InWinList($liste, $h)
	For $i = 1 To $liste[0][0]
		If $liste[$i][1] = $h And $liste[$i][0] = "sichtbar" Then Return True
	Next
	Return False
EndFunc

; Wert aus der eigenen INI, sonst aus den Praxis-Vorgaben, sonst $def; geschrieben (Kalibrieren) wird
; immer nur in die eigene INI, so dass ein neu verteiltes MOReiter-Vorgaben.ini sie nicht ueberschreibt
; [Aufrufe] aus der eigenen INI und MOReiter-Vorgaben.ini (die eigene geht vor) nach $gAufrufe; Schluessel
; "Strg+P" bzw. "Strg+Umsch+P" (Buchstaben, Umlaute als Ae, Oe, Ue, s. AufrufTaste), Wert die Befehlszeile, {pat}
; wird zu "Nachname;Vorname;TT.MM.JJJJ"
Func AufrufeLaden()
	VorgabenPruefen()
	; eine Taste gilt aus der ersten Datei, die sie nennt; ein leerer Wert schaltet sie dort ab
	Local $n = 0, $quelle[3] = [$Ini, $IniPraxis, $IniVorgaben], $gesehen = "|"
	ReDim $gAufrufe[0][4]
	For $datei In $quelle
		Local $a = IniReadSection($datei, "Aufrufe")
		If @error Then ContinueLoop
		For $i = 1 To $a[0][0]
			Local $vk, $umsch, $tname
			If Not AufrufTaste($a[$i][0], $vk, $umsch, $tname) Then ContinueLoop
			If StringInStr($gesehen, "|" & $vk & ($umsch ? "U" : "") & "|") Then ContinueLoop
			$gesehen &= $vk & ($umsch ? "U" : "") & "|"
			If StringStripWS($a[$i][1], 3) = "" Then ContinueLoop
			ReDim $gAufrufe[$n + 1][4]
			$gAufrufe[$n][0] = $tname
			$gAufrufe[$n][1] = $vk
			$gAufrufe[$n][2] = $umsch
			$gAufrufe[$n][3] = StringStripWS($a[$i][1], 3)
			$n += 1
		Next
	Next
	$gAufrufProtokoll = (Einst("Aufrufe", "Protokoll", "0") = "1")
	$gDoppelMs = Int(Einst("Aufrufe", "DoppelZeit", "400"))
	If $gDoppelMs < 100 Then $gDoppelMs = 400
	$gEinmalSpeichern = (Einst("Aufrufe", "EinmalTippen", "zeigen") = "speichern")
	$gAltGrAbstand = Int(Einst("Allgemein", "AltGrAbstand", "50"))
	$gTastenProtokoll = (Einst("Allgemein", "TastenProtokoll", "0") = "1")
	$gDoppelEinblendung = Int(Einst("Allgemein", "DoppelEinblendung", $defDoppelEinblendung))
	; Brief einfuegen: zwei Buchstaben a-z, sonst aus
	Local $beFolge = StringLower(StringStripWS(Einst("BriefEinfuegen", "Folge", $defBEFolge), 8))
	$gBEZeit = Int(Einst("BriefEinfuegen", "Zeit", $defBEZeit))
	$gBEVorPause = Int(Einst("BriefEinfuegen", "VorPause", $defBEVorPause))
	$gBENachPause = Int(Einst("BriefEinfuegen", "NachPause", $defBENachPause))
	; Zweierfolgen: b, e Brief einfuegen; m, ae letzten Medikamentenplan aendern
	ReDim $gFolgen[0][3]
	If StringRegExp($beFolge, "^[a-z]{2}$") Then FolgeDazu($beFolge, "BriefEinfuegen")
	Local $maFolge = StringStripWS(Einst("MedplanAendern", "Folge", $defMAFolge), 8)
	; ae aus einer UTF-8-INI liest IniRead als zwei ANSI-Zeichen ("A~" + Waehrungszeichen): zurueckwandeln
	If StringInStr($maFolge, ChrW(0xC3)) Then $maFolge = BinaryToString(StringToBinary($maFolge, 1), 4)
	FolgeDazu(StringLower($maFolge), "MedplanAendern")
	If UBound($gFolgen) = 0 Then $gBEZeit = 0
	If $gAufrufProtokoll Then Protokoll("MOReiter gestartet (" & @ScriptFullPath & ", Stand " & Stand() & "), " & $n & " Aufrufe eingerichtet")
EndFunc

; Schluessel aus [Aufrufe] wie "Strg+P", "Strg+Umsch+P" oder "Strg+Ue" (die INI-Dateien sind ASCII, Umlaute
; deshalb als Ae, Oe, Ue; die Umlaute selbst aus einer ANSI-Datei gehen auch): virtueller Tastencode nach dem
; Tastaturlayout (Ue ist auf der deutschen Tastatur VK_OEM_1), Umschalt und Anzeigename (mit dem Umlaut);
; False bei anderen Schluesseln
Func AufrufTaste($k, ByRef $vk, ByRef $umsch, ByRef $name)
	Local $m = StringRegExp($k, "(?i)^Strg\+(Umsch\+)?([A-Z]|Ae|Oe|Ue|" & ChrW(196) & "|" & ChrW(214) & "|" & ChrW(220) & ")$", 1)
	If @error Then Return False
	$umsch = ($m[0] <> "")
	Local $b = StringUpper($m[1])
	If StringLen($b) = 1 And AscW($b) < 128 Then
		$vk = Asc($b)
	Else
		If $b = "AE" Then $b = ChrW(196)
		If $b = "OE" Then $b = ChrW(214)
		If $b = "UE" Then $b = ChrW(220)
		Local $r = DllCall("user32.dll", "short", "VkKeyScanW", "word", AscW(StringLower($b)))
		If @error Or $r[0] = -1 Then Return False
		$vk = BitAND($r[0], 0xFF)
	EndIf
	$name = ($umsch ? "Strg+Umsch+" : "Strg+") & $b
	Return True
EndFunc

; fehlt MOReiter-Vorgaben.ini neben der exe (geloescht, nur die exe weitergegeben), die beim Kompilieren eingebettete
; Fassung dorthin schreiben; False, wenn sie fehlt und sich nicht anlegen laesst
Func VorgabenPruefen()
	If FileExists($IniVorgaben) Then Return True
	If FileInstall("MOReiter-Vorgaben.ini", $IniVorgaben) And FileExists($IniVorgaben) Then
		Protokoll("MOReiter-Vorgaben.ini fehlte, aus der exe wiederhergestellt: " & $IniVorgaben)
		Hinweis("MOReiter-Vorgaben.ini fehlte und ist wiederhergestellt")
		Return True
	EndIf
	Protokoll("MOReiter-Vorgaben.ini fehlt und l" & ChrW(228) & "sst sich nicht anlegen: " & $IniVorgaben)
	Return False
EndFunc

; [Allgemein] TastenProtokoll=1: Strg, Alt, Umsch, Windowstaste und alle Tasten, solange Strg oder Alt gehalten
; werden (sonst nichts, damit kein geschriebener Text im Protokoll landet)
Func TasteProtokollieren($kb, $wParam)
	Local $vk = $kb.vkCode, $mod = ($vk >= 0x10 And $vk <= 0x12) Or ($vk >= 0xA0 And $vk <= 0xA5) Or $vk = 0x5B Or $vk = 0x5C
	If Not $mod And Not (Gedrueckt(0x11) Or Gedrueckt(0x12)) Then Return
	Local $ms = Round(TimerDiff($gTasteZuletzt), 1)
	$gTasteZuletzt = TimerInit()
	Protokoll("Taste " & Hex($vk, 2) & (($wParam = $WM_KEYUP Or $wParam = $WM_SYSKEYUP) ? " los" : " ab ") & _
			", Scan " & Hex($kb.scanCode, 3) & ", Flags " & Hex($kb.flags, 2) & _
			", +" & $ms & " ms, AltGr-Verdacht " & $gAltGrVerdacht)
EndFunc

Func Protokoll($txt)
	$gProtokoll &= @YEAR & "-" & @MON & "-" & @MDAY & " " & @HOUR & ":" & @MIN & ":" & @SEC & "  " & $txt & @CRLF
EndFunc

Func VordergrundText()
	Local $h = _WinAPI_GetForegroundWindow()
	Return _WinAPI_GetClassName($h) & " """ & _WinAPI_GetWindowText($h) & """"
EndFunc

; Fehlersuche, nur mit [Aufrufe] Protokoll=1: Strg+Alt+A kam beim aktiven Fenster an, statt von MOReiter ausgewertet
; zu werden. Eine geschluckte Taste sieht GetAsyncKeyState nicht, ist A hier also gedrueckt, hat sie der Hook nicht
; geschluckt. Steht bei "zuletzt" nicht Taste 41, hat er sie gar nicht erst bekommen
Func TasteADurchPruefen()
	If Not $gAufrufProtokoll Then Return
	If Not Gedrueckt(0x41) Then
		$gADurch = False
		Return
	EndIf
	If $gADurch Or Not (Gedrueckt(0x11) And Gedrueckt(0x12)) Then Return
	$gADurch = True
	Protokoll("Strg+Alt+A durchgelassen: Vordergrund " & VordergrundText() & "; Hook zuletzt aufgerufen vor " & _
			Round(TimerDiff($gHookZeit) / 1000, 1) & " s, zuletzt eingehaengt vor " & Round(TimerDiff($gErneuertZeit) / 1000, 1) & _
			" s (" & ($gErneuertOk ? "ok" : "fehlgeschlagen") & "); zuletzt " & $gHookLetzte & "; AltGr async " & Gedrueckt(0xA5))
EndFunc

Func ProtokollSchreiben()
	DirCreate(@AppDataDir & "\MOReiter")
	; 1 = anhaengen, 128 = UTF-8 mit BOM
	Local $fh = FileOpen(@AppDataDir & "\MOReiter\Aufrufe.log", 1 + 128)
	If $fh <> -1 Then
		FileWrite($fh, $gProtokoll)
		FileClose($fh)
	EndIf
	$gProtokoll = ""
EndFunc

; Strg[+Umsch]+Buchstabe aus [Aufrufe]: Programm mit den Daten des geoeffneten Patienten starten
Func Aufruf($i)
	If $i < 0 Or $i >= UBound($gAufrufe) Then Return False
	Local $hMO = MOZentrale()
	If @error Then Return MOStarten()
	Local $befehl = $gAufrufe[$i][3]
	; Strg+Z=Zucker: alle Portale bzw. Programme nach den Zucker-Markierungen des Patienten
	If $befehl = "Zucker" Then Return Zucker()
	; Strg+Umsch+G=Datum: Karteikarte zu einem Datum blaettern
	If $befehl = "Datum" Then Return KarteiDatum()
	; Strg+Umsch+F=Typ: Karteikarte zum naechstaelteren Eintrag eines Typs
	If $befehl = "Typ" Then Return KarteiTyp()
	Return AufrufBefehl($gAufrufe[$i][0], $befehl)
EndFunc

; fuehrt einen Befehl aus [Aufrufe] bzw. [Zucker] aus: "Portal:Abschnitt" oder eine Befehlszeile mit {pat}
Func AufrufBefehl($name, $befehl)
	Local $hMO = MOZentrale()
	If @error And Not ($gLink Or $gFremd) Then Return MOStarten()
	; Portal im Firefox mit eigenem Benutzerskript, z.B. Strg+L=Portal:LibreView
	If StringLeft($befehl, 7) = "Portal:" Then Return Portal(StringStripWS(StringTrimLeft($befehl, 7), 3))
	; Accu-Chek Smart Pix Software: Patient in der Patientenliste suchen und waehlen
	If $befehl = "SmartPix" Then Return SmartPix()
	If $befehl = "SmartPixListe" Then Return SmartPixListe()
	If $befehl = "Skripte" Then Return SkripteEinrichten()
	Local $nach = "", $vor = "", $geb = ""
	If StringInStr($befehl, "{pat}") Then
		; F6 (falls die Personalien fehlen) darf nicht als Strg+F6 ankommen
		If Not ModifierLos() Then Return Meldung("Strg bitte loslassen")
		If Not ($gLink Or $gFremd) And TagesAktiv() Then
			Local $tfehler = TagesPatient($nach, $vor, $geb)
			If $tfehler <> "" Then Return Meldung($tfehler)
		ElseIf Not PatientDaten($hMO, $nach, $vor, $geb) Then
			Return Meldung("Name und Geburtsdatum des Patienten nicht gefunden (Seite Personalien)")
		EndIf
		$befehl = StringReplace($befehl, "{pat}", '"' & $nach & ";" & $vor & ";" & $geb & '"')
	EndIf
	Local $pid = Run($befehl), $fehler = @error
	If $gAufrufProtokoll Then Protokoll($name & ": " & $befehl & ($fehler ? " -> nicht gestartet" : " -> gestartet, Prozess " & $pid))
	If $fehler Then Return Meldung($name & ": Programm nicht gefunden: " & $befehl)
	; Einzeluebertrag (Strg+Ue): melden, solange Dateilese laeuft und wann es fertig ist
	If StringRegExp($befehl, "(?i)dateilese\.exe""?\s+vonmo\b") Then
		If $gUebertragHandle Then DllCall("kernel32.dll", "bool", "CloseHandle", "handle", $gUebertragHandle)
		$gUebertragPid = $pid
		; 0x1000 = PROCESS_QUERY_LIMITED_INFORMATION, reicht fuer GetExitCodeProcess
		Local $h = DllCall("kernel32.dll", "handle", "OpenProcess", "dword", 0x1000, "bool", False, "dword", $pid)
		$gUebertragHandle = @error ? 0 : $h[0]
		$gUebertragName = StringStripWS($vor & " " & $nach, 3)
		$gUebertragZeit = TimerInit()
		HinweisStehend(ChrW(220) & "bertrag" & ($gUebertragName = "" ? "" : " von " & $gUebertragName) & " aus Medical Office nach quelle l" & ChrW(228) & "uft ...")
		AdlibRegister("UebertragPruefen", 500)
	EndIf
	Return True
EndFunc

; wartet auf das Ende von Dateilese beim Einzeluebertrag (Strg+Ue) und meldet es mit dessen Ergebnis (Exit-Code, s.
; doPatvonMO in Dateilese: 1 uebertragen, 4 mit aufgefangenem Fehler, 2 Fehler beim Speichern, 3 nicht in Medical Office,
; 5 keine Verbindung; 0 = ohne Ergebnis, z.B. Patient nicht gefunden oder aelteres Dateilese); nach 30 min nicht mehr
Func UebertragPruefen()
	If ProcessExists($gUebertragPid) And TimerDiff($gUebertragZeit) < 1800000 Then Return
	AdlibUnRegister("UebertragPruefen")
	Local $code = -1
	If $gUebertragHandle Then
		Local $r = DllCall("kernel32.dll", "bool", "GetExitCodeProcess", "handle", $gUebertragHandle, "dword*", 0)
		If Not @error And $r[0] Then $code = $r[2]
		DllCall("kernel32.dll", "bool", "CloseHandle", "handle", $gUebertragHandle)
		$gUebertragHandle = 0
	EndIf
	; 259 = STILL_ACTIVE: nach 30 min noch nicht fertig
	If $code = 259 Or ProcessExists($gUebertragPid) Then Return
	Local $wer = ChrW(220) & "bertrag" & ($gUebertragName = "" ? "" : " von " & $gUebertragName), $s = " (" & Round(TimerDiff($gUebertragZeit) / 1000) & " s)"
	Switch $code
		Case 1
			Hinweis($wer & " nach quelle erfolgreich" & $s, 2000)
		Case 4
			Hinweis($wer & " nach quelle beendet, aber mit Fehlermeldung" & $s, 5000)
		Case 2
			Hinweis($wer & ": Fehler beim Speichern in quelle" & $s, 5000)
		Case 3
			Hinweis($wer & ": Patient in Medical Office nicht gefunden", 5000)
		Case 5
			Hinweis($wer & ": keine Verbindung zur Datenbank von Medical Office", 5000)
		Case Else
			Hinweis($wer & " aus Medical Office nach quelle beendet" & $s)
	EndSwitch
EndFunc

; Strg+Z ([Aufrufe] Strg+Z=Zucker): Markierungen des geoeffneten Patienten aus der Datenbank von Medical Office
; lesen und fuer jede, deren Text einen Schluessel aus [Zucker] enthaelt (z.B. Libre=Portal:LibreView, auch
; "Libre Lesegeraet"), dessen Befehl ausfuehren: Portal:Abschnitt, eine Befehlszeile oder eine Taste aus
; [Aufrufe] wie Strg+S; mehrere nacheinander, jeden Befehl nur einmal
Func Zucker()
	Local $hMO = MOZentrale()
	If @error And Not ($gLink Or $gFremd) Then Return MOStarten()
	If Not ModifierLos() Then Return Meldung("Strg bitte loslassen")
	Local $nach, $vor, $geb
	If Not PatientDaten($hMO, $nach, $vor, $geb) Then Return Meldung("Name und Geburtsdatum des Patienten nicht gefunden (Seite Personalien)")
	; vom Laufzettel: die dort angeklickte Markierung bzw. bei Alt+Z alle; ohne Markierungen im Link (Sprungmenue,
	; FreeCommander, Explorer) aus Medical Office
	Local $mark = $gLinkMark
	If Not $gLink Or UBound($mark) = 0 Then
		HinweisStehend("Markierungen von " & $vor & " " & $nach & " werden gelesen ...")
		$mark = MOMarkierungen($nach, $vor, $geb)
		If @error Then Return Meldung($mark)
	EndIf
	If UBound($mark) = 0 Then Return Meldung($vor & " " & $nach & ": keine Markierungen in Medical Office")
	; Schluessel aus [Zucker], eigene INI vor der der Praxis vor den Vorgaben, in der Reihenfolge der Datei
	Local $regeln[0][2], $quelle[3] = [$Ini, $IniPraxis, $IniVorgaben]
	For $datei In $quelle
		Local $a = IniReadSection($datei, "Zucker")
		If @error Then ContinueLoop
		For $i = 1 To $a[0][0]
			Local $k = StringStripWS($a[$i][0], 3), $neu = True
			For $j = 0 To UBound($regeln) - 1
				If $regeln[$j][0] = $k Then $neu = False
			Next
			If Not $neu Then ContinueLoop
			ReDim $regeln[UBound($regeln) + 1][2]
			$regeln[UBound($regeln) - 1][0] = $k
			$regeln[UBound($regeln) - 1][1] = StringStripWS($a[$i][1], 3)
		Next
	Next
	; je Markierung die erste passende Regel; leerer Befehl = bewusst kein Abruf
	Local $befehle[0][2], $ohne = ""
	For $m In $mark
		Local $treffer = -1
		For $j = 0 To UBound($regeln) - 1
			If StringInStr($m, $regeln[$j][0]) Then
				$treffer = $j
				ExitLoop
			EndIf
		Next
		If $treffer < 0 Then ContinueLoop
		If $regeln[$treffer][1] = "" Then
			$ohne &= ", " & $m
			ContinueLoop
		EndIf
		Local $da = False
		For $j = 0 To UBound($befehle) - 1
			If $befehle[$j][1] = $regeln[$treffer][1] Then $da = True
		Next
		If $da Then ContinueLoop
		ReDim $befehle[UBound($befehle) + 1][2]
		$befehle[UBound($befehle) - 1][0] = $m
		$befehle[UBound($befehle) - 1][1] = $regeln[$treffer][1]
	Next
	If UBound($befehle) = 0 Then Return Meldung($vor & " " & $nach & ": keine abrufbare Zucker-Markierung" & _
			(($ohne = "") ? "" : " (ohne Abruf: " & StringTrimLeft($ohne, 2) & ")"))
	Local $n = UBound($befehle)
	For $j = 0 To $n - 1
		Local $b = $befehle[$j][1], $name = ($gLink ? "Laufzettel " : "Strg+Z ") & ($j + 1) & "/" & $n & " (" & $befehle[$j][0] & ")"
		Hinweis($name & ": " & $b)
		Sleep(1000)
		; Verweis auf eine Taste aus [Aufrufe], z.B. Strg+S fuer Smart Pix
		If StringRegExp($b, "(?i)^Strg\+(Umsch\+)?[A-Z]$") Then
			Local $gef = False
			For $i = 0 To UBound($gAufrufe) - 1
				If StringUpper($gAufrufe[$i][0]) = StringUpper($b) Then
					AufrufBefehl($name, $gAufrufe[$i][3])
					$gef = True
					ExitLoop
				EndIf
			Next
			If Not $gef Then Meldung($name & ": " & $b & " ist in [Aufrufe] nicht eingerichtet")
		Else
			AufrufBefehl($name, $b)
		EndIf
		; die Meldung des vorigen Abrufs soll lesbar bleiben
		If $j < $n - 1 Then Sleep(2000)
	Next
	If $ohne <> "" Then Hinweis("Ohne Abruf: " & StringTrimLeft($ohne, 2))
	Return True
EndFunc

; [Aufrufe] Strg+S=SmartPix: Accu-Chek Smart Pix Software ([SmartPix] Programm=) starten bzw. nach vorn holen,
; "Patientenliste oeffnen" anklicken, im Feld "Suchen" das Geburtsdatum eingeben und, wenn genau ein Patient
; uebrig bleibt, ihn per Doppelklick waehlen; sonst bleibt die Liste (nach Geburtsdatum, ersatzweise nach
; Nachname gefiltert) zum Waehlen stehen. Das Qt-Programm hat keine Controls, deshalb wird an festen Stellen
; relativ zum Fensterinneren geklickt ([SmartPix] Knopf=, Suche=, Zeile= als x,y; negatives y = vom unteren Rand)
; und am Bildschirm nach dunkler Schrift in der Spalte Nachname gesehen
; Ohne Treffer beim Geburtsdatum wird nach dem Nachnamen gefiltert; den richtigen Patienten anklicken und nochmal
; Strg+S (auch in der Patientenliste): dann wird ihm das Geburtsdatum eingetragen, wenn der Name passt und es fehlt
Func SmartPix()
	Local $hMO = MOZentrale()
	If @error And Not ($gLink Or $gFremd) Then Return MOStarten()
	If Not ModifierLos() Then Return Meldung("Strg bitte loslassen")
	Local $nach, $vor, $geb
	If Not PatientDaten($hMO, $nach, $vor, $geb) Then Return Meldung("Name und Geburtsdatum des Patienten nicht gefunden (Seite Personalien)")
	; zweites Strg+S nach einer Suche nach dem Nachnamen: der in der Liste angeklickte Patient bekommt das Geburtsdatum
	Local $nachtrag = ($gSmartPixNachtrag = $nach & "|" & $vor & "|" & $geb And TimerDiff($gSmartPixNachtragZeit) < 600000)
	$gSmartPixNachtrag = ""
	Local $hListe = SmartPixListeOeffnen()
	Local $warDa = @extended
	If Not $hListe Then Return False
	If $nachtrag And $warDa Then Return SmartPixNachtragen($hListe, $nach, $vor, $geb)
	Local $n = SmartPixSuche($hListe, $geb), $perName = False
	If $n = 0 Then
		$n = SmartPixSuche($hListe, $nach)
		$perName = True
	EndIf
	If $n < 0 Then Return False
	; weder Geburtsdatum noch Nachname: nach einer zweiten, langsameren Suche neu anlegen
	If $n = 0 Then
		Sleep(1500)
		$n = SmartPixSuche($hListe, $geb, 2)
		$perName = False
		If $n = 0 Then
			$n = SmartPixSuche($hListe, $nach, 2)
			$perName = True
		EndIf
		If $n < 0 Then Return False
		If $n = 0 Then Return SmartPixNeu($hListe, $nach, $vor, $geb)
	EndIf
	; nur andere Patienten mit diesem Nachnamen, alle mit (anderem) Geburtsdatum: der Gesuchte fehlt, also anlegen
	If $perName And Not SmartPixOhneGeb($hListe) Then Return SmartPixNeu($hListe, $nach, $vor, $geb)
	If $n = 1 And Not $perName Then
		If Not SmartPixKlick($hListe, Einst("SmartPix", "Zeile", "60,88"), 2) Then Return False
		If Not SmartPixWeg($hListe, 10000) Then Return Meldung("Smart Pix: Patient nicht gewaehlt, bitte selbst ""Auswaehlen""")
		Hinweis("Smart Pix: " & $vor & " " & $nach & ", " & $geb)
		Return True
	EndIf
	If $perName Then
		$gSmartPixNachtrag = $nach & "|" & $vor & "|" & $geb
		$gSmartPixNachtragZeit = TimerInit()
		HinweisStehend("Smart Pix: kein Eintrag mit " & $geb & ", " & ($n = 1 ? "ein" : "mehrere") & " mit Nachname " & $nach & _
				": bitte " & $vor & " " & $nach & " anklicken und nochmal Strg+S, dann wird das Geburtsdatum dort eingetragen" & _
				" (oder selbst waehlen)")
		AdlibRegister("HinweisWeg", 15000)
		Return True
	EndIf
	HinweisStehend("Smart Pix: mehrere Patienten mit " & $geb & ": bitte " & $vor & " " & $nach & " selbst waehlen")
	AdlibRegister("HinweisWeg", 8000)
	Return True
EndFunc

; startet Smart Pix bzw. holt es nach vorn und oeffnet die Patientenliste; Handle der aktiven Liste (@extended = 1,
; wenn sie schon offen war) oder 0 nach einer Meldung
Func SmartPixListeOeffnen()
	Local $haupt = "[TITLE:Accu-Chek Smart Pix Software; CLASS:Qt5QWindowIcon]"
	Local $liste = "[TITLE:Patientenliste; CLASS:Qt5QWindowIcon]"
	; Qt legt zu jedem Titel auch unsichtbare Fenster an, daher nur sichtbare zaehlen
	Local $hListe = SmartPixFenster($liste), $warDa = ($hListe <> 0)
	If Not $hListe Then
		Local $hHaupt = SmartPixFenster($haupt)
		If Not $hHaupt And SmartPixFenster($haupt, False) Then
			; nach dem Schliessen laeuft Smart Pix versteckt im Infobereich weiter und laesst sich nicht mehr
			; zeigen (nur leerer Rahmen): dann beenden und neu starten; nur Smart Pix selbst, nicht etwa das
			; "Accu-Chek Smart Pix Connection Framework" im Infobereich
			HinweisStehend("Smart Pix laeuft versteckt im Infobereich, wird neu gestartet ...")
			Local $pl = ProcessList(SmartPixExe())
			For $i = 1 To $pl[0][0]
				ProcessClose($pl[$i][1])
				ProcessWaitClose($pl[$i][1], 10)
			Next
			If SmartPixFenster($haupt, False) Then Return Meldung("Smart Pix laesst sich nicht beenden, bitte ueber das Symbol im Infobereich beenden")
			Sleep(1000)
		EndIf
		If Not $hHaupt Then
			; nach hartem Beenden (oder Absturz) haengen die Sperren dieses PCs noch in palock.xml
			SmartPixSperrenAufraeumen()
			Local $exe = Einst("SmartPix", "Programm", "C:\AccuChek\SPIXSW\Accu-Chek Smart Pix Software.exe")
			If Not FileExists($exe) Then Return Meldung("Smart Pix nicht gefunden: " & $exe & " ([SmartPix] Programm=)")
			HinweisStehend("Smart Pix wird gestartet ...")
			Run('"' & $exe & '"', StringLeft($exe, StringInStr($exe, "\", 0, -1) - 1))
			If @error Then Return Meldung("Smart Pix liess sich nicht starten: " & $exe)
			Local $t = TimerInit()
			While Not $hHaupt And TimerDiff($t) < 90000
				SmartPixInfoWeg()
				Sleep(500)
				$hHaupt = SmartPixFenster($haupt)
			WEnd
			If Not $hHaupt Then Return Meldung("Smart Pix: Hauptfenster nach 90 s nicht da")
			Sleep(2000)
		EndIf
		; beim Start kann noch "Wichtige Informationen" kommen und den Fokus nehmen: bis 10 s versuchen
		Local $t2 = TimerInit()
		Do
			SmartPixInfoWeg()
			WinActivate($hHaupt)
			If WinWaitActive($hHaupt, "", 1) Then ExitLoop
		Until TimerDiff($t2) > 10000
		If Not WinActive($hHaupt) Then Return Meldung("Smart Pix laesst sich nicht nach vorn holen")
		Sleep(500)
		HinweisStehend("Smart Pix: Patientenliste wird geoeffnet ...")
		If Not SmartPixKlick($hHaupt, Einst("SmartPix", "Knopf", "256,20"), 1) Then Return False
		; die Liste braucht beim ersten Mal etwa 10 s
		Local $t3 = TimerInit(), $warten = Int(Einst("SmartPix", "Warten", "30")) * 1000
		While Not $hListe And TimerDiff($t3) < $warten
			Sleep(500)
			$hListe = SmartPixFenster($liste)
		WEnd
		If Not $hListe Then Return Meldung("Smart Pix: Patientenliste nicht erschienen")
	EndIf
	WinActivate($hListe)
	If Not WinWaitActive($hListe, "", 5) Then Return Meldung("Smart Pix: Patientenliste nicht aktiv")
	Sleep(500)
	Return SetExtended($warDa ? 1 : 0, $hListe)
EndFunc

; Tasten fuer die Liste nur, wenn sie das aktive Fenster ist: ein (zu spaet erschienener) Dialog "Patientendaten
; bearbeiten" bzw. eine Warnung bekaeme sie sonst (Strg+A, Entf leerten dort den Nachnamen); die werden verworfen,
; dann die Liste nach vorn; False, wenn das nicht gelingt
Func SmartPixListeVorn()
	If SmartPixListeAktiv() Then Return True
	SmartPixLog("Patientenliste nicht aktiv: " & WinGetTitle("[ACTIVE]"))
	SmartPixHaengtWarten()
	For $v = 1 To 3
		SmartPixWarnungWeg()
		SmartPixDialogWeg(0)
		WinActivate("[TITLE:Patientenliste; CLASS:Qt5QWindowIcon]")
		Sleep(500)
		If SmartPixListeAktiv() Then Return True
		Sleep(1000 * $v)
	Next
	Return False
EndFunc

; antwortet Smart Pix nicht (Windows zeigt dann ein Ersatzfenster "... (Keine Rueckmeldung)"), bis [SmartPix] HaengtMax= ms warten
Func SmartPixHaengtWarten()
	Local $h = WinGetHandle("[TITLE:Patientenliste; CLASS:Qt5QWindowIcon]"), $t = TimerInit()
	Local $max = Int(Einst("SmartPix", "HaengtMax", "300000"))
	While SmartPixHaengt($h)
		If TimerDiff($t) > $max Then
			SmartPixLog("Smart Pix antwortet nach " & Round(TimerDiff($t) / 1000) & " s noch immer nicht")
			Return False
		EndIf
		Sleep(1000)
	WEnd
	If TimerDiff($t) > 1500 Then
		SmartPixLog("Smart Pix antwortet wieder nach " & Round(TimerDiff($t) / 1000) & " s")
		Sleep(5000)
	EndIf
	Return True
EndFunc

Func SmartPixPause($ms)
	SmartPixLog("suche nach " & Round($ms / 1000) & " s Pause noch einmal")
	Sleep($ms)
	Return True
EndFunc

Func SmartPixHaengt($h)
	Local $a = _WinAPI_GetForegroundWindow()
	If _WinAPI_GetClassName($a) = "Ghost" Or StringInStr(_WinAPI_GetWindowText($a), "(Keine R") Then Return True
	If Not $h Then Return False
	Local $r = DllCall("user32.dll", "bool", "IsHungAppWindow", "hwnd", $h)
	Return Not @error And $r[0]
EndFunc

; True, wenn die Patientenliste von Smart Pix das aktive Fenster ist (fuer den Tastatur-Hook, daher ohne Warten)
Func SmartPixListeAktiv()
	Local $h = _WinAPI_GetForegroundWindow()
	Return _WinAPI_GetClassName($h) = "Qt5QWindowIcon" And _WinAPI_GetWindowText($h) = "Patientenliste"
EndFunc

; True, wenn das Fenster innerhalb $ms zu oder unsichtbar ist (Qt versteckt Fenster womoeglich nur)
Func SmartPixWeg($h, $ms)
	Local $t = TimerInit()
	While WinExists($h) And BitAND(WinGetState($h), 2)
		If TimerDiff($t) > $ms Then Return False
		Sleep(250)
	WEnd
	Return True
EndFunc

; zweites Strg+S: dem in der Liste angeklickten Patienten fehlt das Geburtsdatum; nach Pruefung des Namens wird
; es in "Patientendaten bearbeiten" eingetragen, ebenso eine fehlende Patienten-ID (Patientennummer aus Medical
; Office), und der Patient dann ueber die Suche nach dem Geburtsdatum gewaehlt
Func SmartPixNachtragen($hListe, $nach, $vor, $geb)
	; Nummer vorher holen, damit der Dialog nicht waehrend der Datenbankabfrage offen steht
	Local $nrFehler = ""
	Local $nr = MOPatNr($nach, $vor, $geb)
	If @error Then
		$nrFehler = $nr
		$nr = ""
	EndIf
	Local $alt = ClipGet(), $f[4], $fehler = "", $neu = ""
	Local $hDlg = SmartPixDialog($hListe, $f)
	If Not $hDlg Then
		ClipPut($alt)
		Return False
	EndIf
	Local $gebNeu = ($f[2] = "") ? $geb : "", $idNeu = ($f[3] = "") ? $nr : ""
	If Not SmartPixNamePasst($f[0], $f[1], $nach, $vor) Then
		$fehler = "angeklickt ist " & $f[1] & " " & $f[0] & ", nicht " & $vor & " " & $nach
		SmartPixDialogZu($hDlg)
	ElseIf $f[2] <> "" And $f[2] <> $geb Then
		$fehler = $f[1] & " " & $f[0] & " hat dort schon das Geburtsdatum " & $f[2]
		SmartPixDialogZu($hDlg)
	ElseIf $gebNeu = "" And $idNeu = "" Then
		SmartPixDialogZu($hDlg)
	ElseIf Not SmartPixSetzen($hDlg, $gebNeu, $idNeu, $f[1]) Then
		$fehler = "Geburtsdatum bzw. Patienten-ID liessen sich nicht eintragen"
	Else
		$neu = (($gebNeu <> "") ? "Geburtsdatum" : "") & (($gebNeu <> "" And $idNeu <> "") ? " und " : "") & _
				(($idNeu <> "") ? "Patienten-ID " & $idNeu : "") & " eingetragen, "
	EndIf
	ClipPut($alt)
	If $fehler <> "" Then Return Meldung("Smart Pix: " & $fehler)
	If $nrFehler <> "" And $f[3] = "" Then $neu &= "(Patientennummer nicht gefunden: " & $nrFehler & ") "
	; jetzt findet die Suche nach dem Geburtsdatum den Patienten
	If SmartPixSuche($hListe, $geb) = 1 And SmartPixKlick($hListe, Einst("SmartPix", "Zeile", "60,88"), 2) And SmartPixWeg($hListe, 10000) Then
		Hinweis("Smart Pix: " & $neu & $vor & " " & $nach & ", " & $geb & " gewaehlt")
	Else
		Hinweis("Smart Pix: " & $neu & $vor & " " & $nach & ", bitte selbst waehlen")
	EndIf
	Return True
EndFunc

; True, wenn in der gefilterten Liste ein Patient ohne Geburtsdatum steht (dunkle Schrift in der Spalte Nachname,
; keine in der Spalte Geburtsdatum, [SmartPix] GebSpalte= als x von,bis im Fensterinneren) oder wenn die Liste
; bis unten reicht und darunter noch mehr stehen koennten (dann vorsichtshalber auch True)
Func SmartPixOhneGeb($hListe)
	Local $z = SmartPixPunkt($hListe, Einst("SmartPix", "Zeile", "60,88"))
	If @error Then Return True
	Local $unten = SmartPixPunkt($hListe, "0,-125"), $hoehe = Int(Einst("SmartPix", "Zeilenhoehe", "28"))
	Local $sp = StringSplit(Einst("SmartPix", "GebSpalte", "370,455"), ",", 2)
	If UBound($sp) <> 2 Then Return True
	Local $g1 = SmartPixPunkt($hListe, Int($sp[0]) & ",0"), $g2 = SmartPixPunkt($hListe, Int($sp[1]) & ",0"), $y
	Opt("PixelCoordMode", 1)
	For $y = $z[1] To $unten[1] - $hoehe / 2 Step $hoehe
		; letzte ganze Zeile belegt: es koennten weitere Patienten folgen
		If $y + $hoehe > $unten[1] - $hoehe / 2 Then
			PixelSearch($z[0] - 36, $y - 8, $z[0] + 790, $y + 8, 0x606060, 0x60)
			Return Not @error
		EndIf
		PixelSearch($z[0] - 36, $y - 8, $z[0] + 120, $y + 8, 0x303030, 0x30)
		If @error Then ContinueLoop
		PixelSearch($g1[0], $y - 8, $g2[0], $y + 8, 0x303030, 0x30)
		If @error Then Return True
	Next
	Return False
EndFunc

; Patient weder ueber Geburtsdatum noch ueber Nachname gefunden (bzw. nur andere mit Geburtsdatum): ueber
; "Neuer Patient..." anlegen mit Nachname,
; Vorname, Geburtsdatum und (wenn in Medical Office eindeutig) der Patientennummer als Patienten-ID, jedes Feld
; zurueckgelesen; danach ueber die Suche nach dem Geburtsdatum waehlen
Func SmartPixNeu($hListe, $nach, $vor, $geb)
	Local $nrFehler = ""
	Local $nr = MOPatNr($nach, $vor, $geb)
	If @error Then
		$nrFehler = $nr
		$nr = ""
	EndIf
	Local $dlg = "[TITLE:Patientendaten bearbeiten; CLASS:Qt5QWindowIcon]", $alt = ClipGet(), $fehler = ""
	HinweisStehend("Smart Pix: " & $vor & " " & $nach & " nicht in der Patientenliste, wird angelegt ...")
	WinActivate($hListe)
	If Not WinWaitActive($hListe, "", 3) Then Return Meldung("Smart Pix: Patientenliste nicht aktiv")
	If Not SmartPixKlick($hListe, Einst("SmartPix", "Neu", "710,-76"), 1) Then Return False
	Local $t = TimerInit(), $h = 0
	While Not $h And TimerDiff($t) < 10000
		Sleep(200)
		$h = SmartPixFenster($dlg)
	WEnd
	If Not $h Then Return Meldung("Smart Pix: ""Neuer Patient"" nicht erschienen ([SmartPix] Neu=)")
	WinActivate($h)
	If Not WinWaitActive($h, "", 3) Then
		SmartPixDialogZu($h)
		Return Meldung("Smart Pix: ""Neuer Patient"" nicht aktiv")
	EndIf
	Sleep(Int(Einst("SmartPix", "DialogWarten", "500")))
	; leerer Nachname: wirklich der Dialog fuer einen neuen Patienten
	If SmartPixFeld() <> "" Then
		$fehler = "der Dialog ist nicht leer"
	Else
		Send($nach, 1)
		If SmartPixFeld() <> $nach Then $fehler = "Nachname"
	EndIf
	If $fehler = "" Then
		Send("{TAB}")
		Send($vor, 1)
		If SmartPixFeld() <> $vor Then $fehler = "Vorname"
	EndIf
	If $fehler = "" Then
		Send("{TAB}{HOME}")
		Send(StringRegExpReplace($geb, "\D", ""), 1)
		If SmartPixDatum(SmartPixFeld()) <> $geb Then $fehler = "Geburtsdatum"
	EndIf
	If $fehler = "" And $nr <> "" Then
		Send("{TAB}")
		Send($nr, 1)
		If SmartPixFeld() <> $nr Then $fehler = "Patienten-ID"
	EndIf
	If $fehler = "" And Not WinActive($h) Then $fehler = "Dialog nicht mehr aktiv"
	If $fehler = "" Then $fehler = SmartPixBestaetigen($h, ($nr <> "") ? "id" : "geb", $vor)
	ClipPut($alt)
	If $fehler <> "" Then
		SmartPixDialogZu($h)
		Return Meldung("Smart Pix: neuer Patient nicht angelegt (" & $fehler & "), bitte selbst ""Neuer Patient...""")
	EndIf
	Local $info = ($nr = "") ? " (ohne Patienten-ID: " & $nrFehler & ")" : ", Patienten-ID " & $nr
	If SmartPixSuche($hListe, $geb) = 1 And SmartPixKlick($hListe, Einst("SmartPix", "Zeile", "60,88"), 2) And SmartPixWeg($hListe, 10000) Then
		Hinweis("Smart Pix: " & $vor & " " & $nach & ", " & $geb & " neu angelegt und gewaehlt" & $info)
	Else
		Hinweis("Smart Pix: " & $vor & " " & $nach & ", " & $geb & " neu angelegt" & $info & ", bitte selbst waehlen")
	EndIf
	Return True
EndFunc

; oeffnet "Patientendaten bearbeiten" zum markierten Patienten der Liste und liest ueber die Zwischenablage
; Nachname, Vorname, Geburtsdatum (TT.MM.JJJJ, "" wenn leer), Patienten-ID und mit $mitDatei den Dateinamen nach
; $f; Handle des Dialogs (der Cursor steht dann in der Patienten-ID) oder 0 nach einer Meldung
Func SmartPixDialog($hListe, ByRef $f, $mitDatei = False)
	Local $dlg = "[TITLE:Patientendaten bearbeiten; CLASS:Qt5QWindowIcon]"
	SmartPixFreiWarten()
	WinActivate($hListe)
	If Not WinWaitActive($hListe, "", 3) Then Return Meldung("Smart Pix: Patientenliste nicht aktiv")
	If Not SmartPixKlick($hListe, Einst("SmartPix", "Bearbeiten", "849,-76"), 1) Then Return 0
	Local $t = TimerInit(), $h = 0, $w = "", $max = Int(Einst("SmartPix", "DialogMax", "30000")), $nochmal = 10000
	While Not $h And TimerDiff($t) < $max
		Sleep(200)
		; der Klick auf den Knopf kommt bei beschaeftigtem Smart Pix manchmal nicht an: alle 10 s noch einmal
		If TimerDiff($t) > $nochmal And Not SmartPixFenster($dlg) Then
			SmartPixLog("Patientendaten bearbeiten: Knopf noch einmal")
			WinActivate($hListe)
			If WinActive($hListe) Then SmartPixKlick($hListe, Einst("SmartPix", "Bearbeiten", "849,-76"), 1)
			$nochmal += 10000
		EndIf
		$h = SmartPixFenster($dlg)
		If Not $h Then $w = SmartPixWarnungWeg()
		If $w <> "" Then Return Meldung("Smart Pix: " & $w)
	WEnd
	If Not $h Then Return Meldung("Smart Pix: ""Patientendaten bearbeiten"" nicht erschienen ([SmartPix] Bearbeiten=)")
	WinActivate($h)
	If Not WinWaitActive($h, "", 3) Then
		SmartPixDialogZu($h)
		Return Meldung("Smart Pix: ""Patientendaten bearbeiten"" nicht aktiv")
	EndIf
	Sleep(Int(Einst("SmartPix", "DialogWarten", "500")))
	; beim Oeffnen steht der Cursor im Nachnamen, mit Tab folgen Vorname, Geburtsdatum, Patienten-ID
	$f[0] = SmartPixFeld()
	Send("{TAB}")
	$f[1] = SmartPixFeld()
	Send("{TAB}")
	$f[2] = SmartPixDatum(SmartPixFeld())
	Send("{TAB}")
	$f[3] = SmartPixFeld()
	; Dateiname des Tagebuchs (nur lesbar, fuer das letzte Auslesen aus palist.xml): danach steht der Cursor dort
	If UBound($f) > 4 Then $f[4] = ""
	; Lage je nach PC (Skalierung) etwas verschieden: sonst 16 bzw. 32 Punkte hoeher versuchen (nicht tiefer, darunter
	; liegen die Spaltenkoepfe der Geraeteliste), die passende Verschiebung gilt dann fuer die folgenden Patienten
	If $mitDatei And UBound($f) > 4 Then
		Local $xy = StringSplit(Einst("SmartPix", "Dateiname", "300,318"), ",", 2), $dys[4] = [$gSmartPixDateiDy, 0, -16, -32], $dy, $versucht = "|"
		If UBound($xy) = 2 Then
			For $dy In $dys
				If StringInStr($versucht, "|" & $dy & "|") Then ContinueLoop
				$versucht &= $dy & "|"
				If Not SmartPixKlick($h, Int($xy[0]) & "," & (Int($xy[1]) + $dy), 1) Then ExitLoop
				$f[4] = SmartPixFeld()
				If StringRegExp($f[4], "^\{[0-9A-Fa-f-]{36}\}\.dia$") Then
					$gSmartPixDateiDy = $dy
					ExitLoop
				EndIf
				$f[4] = ""
			Next
		EndIf
	EndIf
	If $f[0] = "" Or Not WinActive($h) Then
		SmartPixDialogZu($h)
		Return Meldung("Smart Pix: Felder in ""Patientendaten bearbeiten"" nicht lesbar")
	EndIf
	SmartPixLog("geoeffnet: " & SmartPixKurz($f))
	Return $h
EndFunc

; Inhalt des Eingabefelds mit dem Cursor (Strg+A, Strg+C), "" wenn leer
Func SmartPixFeld()
	ClipPut("")
	Send("^a^c")
	Local $t = TimerInit(), $s = ""
	Do
		Sleep(50)
		$s = ClipGet()
	Until $s <> "" Or TimerDiff($t) > 300
	Return StringStripWS($s, 3)
EndFunc

; Geburtsdatum aus dem Feld mit Eingabemaske: "" ohne Ziffern, TT.MM.JJJJ bei 8 Ziffern, sonst wie gelesen
Func SmartPixDatum($s)
	Local $z = StringRegExpReplace($s, "\D", "")
	If $z = "" Then Return ""
	If StringLen($z) = 8 Then Return StringLeft($z, 2) & "." & StringMid($z, 3, 2) & "." & StringRight($z, 4)
	Return $s
EndFunc

; traegt im offenen Dialog (Cursor in der Patienten-ID) das Geburtsdatum ein, prueft es und bestaetigt mit OK;
; sonst wird der Dialog verworfen
Func SmartPixGebSetzen($h, $geb)
	Return SmartPixSetzen($h, $geb, "")
EndFunc

; wie SmartPixGebSetzen, dazu (falls nicht leer) die Patienten-ID $id; $vor = Vorname im Dialog (fuer
; "Dieser Patient besteht bereits!", s. SmartPixBestaetigen)
Func SmartPixSetzen($h, $geb, $id, $vor = "")
	If Not WinActive($h) Then
		SmartPixDialogZu($h)
		Return False
	EndIf
	If $id <> "" Then
		Send("^a")
		Send($id, 1)
		If SmartPixFeld() <> $id Or Not WinActive($h) Then
			SmartPixDialogZu($h)
			Return False
		EndIf
	EndIf
	If $geb <> "" Then
		Send("+{TAB}{HOME}")
		Send(StringRegExpReplace($geb, "\D", ""), 1)
		If SmartPixDatum(SmartPixFeld()) <> $geb Or Not WinActive($h) Then
			SmartPixDialogZu($h)
			Return False
		EndIf
	EndIf
	If SmartPixBestaetigen($h, ($geb <> "") ? "geb" : "id", $vor) = "" Then Return True
	SmartPixDialogZu($h)
	Return False
EndFunc

; OK im Dialog (Enter bzw. [SmartPix] OK=); "" wenn er sich schliesst, sonst der Fehler. Meldet Smart Pix
; "Dieser Patient besteht bereits!" (gleicher Name und Geburtsdatum wie ein anderer Eintrag), wird die Warnung
; weggeklickt und an den Vornamen ein Leerzeichen angehaengt, bis es geht (hoechstens fuenfmal); $feld: Feld mit
; dem Cursor ("geb" oder "id"), $vor: Vorname im Dialog (leer: kein Anhaengen)
Func SmartPixBestaetigen($h, $feld, $vor)
	Local $ok = Einst("SmartPix", "OK", ""), $w, $t, $palist = Einst("SmartPixListe", "Palist", "P:\Datenbanken\AccuChek\Diaries\palist.xml")
	Local $stand = SmartPixDateiStand($palist)
	For $n = 0 To 5
		If $ok = "" Then
			Send("{ENTER}")
		ElseIf Not SmartPixKlick($h, $ok, 1) Then
			Return "OK"
		EndIf
		$w = ""
		$t = TimerInit()
		While TimerDiff($t) < 5000
			Sleep(250)
			If Not WinExists($h) Or Not BitAND(WinGetState($h), 2) Then
				SmartPixFreiWarten(True)
				If Not SmartPixGeschrieben($palist, $stand) Then
					SmartPixLog("Dialog zu, aber palist.xml unveraendert: nicht gespeichert")
					$gSmartPixWarnung = "Speichern nicht angekommen (palist.xml unveraendert)"
					Return "Smart Pix: " & $gSmartPixWarnung
				EndIf
				SmartPixLog("gespeichert")
				Return ""
			EndIf
			$w = SmartPixWarnungWeg()
			If $w <> "" Then ExitLoop
		WEnd
		If $w = "" Then
			SmartPixLog("Speichern: Dialog bleibt offen")
			Return "OK"
		EndIf
		SmartPixLog("Speichern gescheitert: " & $w)
		If Not StringInStr($w, "besteht bereits") Or $vor = "" Or $n = 5 Then Return "Smart Pix: " & $w
		; zurueck in den Vornamen und ans Ende; nach der Warnung steht der Fokus womoeglich auf einem Knopf, daher
		; mit Tab reihum, bis das Feld den Vornamen enthaelt
		WinActivate($h)
		If Not WinWaitActive($h, "", 2) Then
			SmartPixLog("Speichern: Dialog nicht mehr aktiv")
			Return "Dialog nicht mehr aktiv"
		EndIf
		Local $da = False
		For $k = 1 To 25
			If SmartPixFeld() = StringStripWS($vor, 3) Then
				$da = True
				ExitLoop
			EndIf
			Send("{TAB}")
			Sleep(100)
		Next
		If Not $da Then
			SmartPixLog("Speichern: Vorname nicht wiedergefunden")
			Return "Vorname nicht wiedergefunden"
		EndIf
		Send("{END} ")
	Next
	Return "OK"
EndFunc

; Aenderungszeit und Groesse einer Datei, zum Erkennen, ob Smart Pix sie geschrieben hat
Func SmartPixDateiStand($datei)
	Return FileGetTime($datei, 0, 1) & "|" & FileGetSize($datei)
EndFunc

; hat Smart Pix palist.xml seit $stand neu geschrieben? Der Dialog schliesst sich auch, wenn das Speichern im
; Hintergrund scheitert (dann ist die Ergaenzung nach dem naechsten Neustart weg); bis [SmartPixListe] Pruefen= ms
; (Vorgabe 10000, 0 = nicht pruefen) warten
Func SmartPixGeschrieben($datei, $stand)
	Local $ms = Int(Einst("SmartPixListe", "Pruefen", "10000"))
	If $ms <= 0 Or Not FileExists($datei) Then Return True
	Local $t = TimerInit()
	While SmartPixDateiStand($datei) = $stand
		If TimerDiff($t) > $ms Then Return False
		Sleep(250)
	WEnd
	Return True
EndFunc

; Warnung von Smart Pix ("Accu-Chek Smart Pix Software - Warnung"): Text lesen (Qt-Meldungen kopieren ihn mit
; Strg+C), nach $gSmartPixWarnung merken und mit OK wegklicken; "" wenn keine offen ist
Func SmartPixWarnungWeg()
	Local $h = SmartPixFenster("[REGEXPTITLE:(?i)^Accu-Chek Smart Pix Software.*Warn; CLASS:Qt5QWindowIcon]")
	If Not $h Then Return ""
	WinActivate($h)
	WinWaitActive($h, "", 2)
	Local $alt = ClipGet()
	ClipPut("")
	Send("^c")
	Sleep(300)
	Local $txt = StringStripWS(StringRegExpReplace(ClipGet(), "(?m)^-+\R?|\R+", " "), 7)
	ClipPut($alt)
	If $txt = "" Then $txt = "Warnung (Text nicht lesbar)"
	If WinActive($h) Then Send("{ENTER}")
	If Not SmartPixWeg($h, 3000) Then WinClose($h)
	$gSmartPixWarnung = $txt
	SmartPixLog("Warnung: " & $txt)
	Return $txt
EndFunc

; eine Zeile ins Ablaufprotokoll der Smart Pix-Liste (%APPDATA%\MOReiter\SmartPixListe.log, [SmartPixListe]
; Protokoll=0 = keins), mit Uhrzeit auf die Millisekunde
Func SmartPixLog($txt)
	If $gSpLog = "" Then Return
	FileWriteLine($gSpLog, @HOUR & ":" & @MIN & ":" & @SEC & "." & @MSEC & " " & $txt)
EndFunc

; Patient fuers Protokoll ohne Namen: Anfangsbuchstaben, Laenge der Namen, ob Geburtsdatum bzw. ID vorhanden
Func SmartPixKurz(ByRef $f)
	Return StringLeft($f[0], 1) & StringLen($f[0]) & "/" & StringLeft($f[1], 1) & StringLen($f[1]) & _
			" geb=" & (($f[2] = "") ? "-" : "ja") & " id=" & (($f[3] = "") ? "-" : "ja")
EndFunc

; verwirft den Dialog (Esc, notfalls Fenster schliessen); eine offene Warnung vorher wegklicken
Func SmartPixDialogZu($h)
	SmartPixWarnungWeg()
	WinActivate($h)
	If WinActive($h) Then Send("{ESC}")
	If Not SmartPixWeg($h, 3000) Then WinClose($h)
	SmartPixFreiWarten(True)
	Return True
EndFunc

; Smart Pix gibt die Sperre eines Patienten nach dem Schliessen des Dialogs erst verzoegert frei; wird er (bzw. der
; naechste) vorher geoeffnet, scheitert das Speichern mit "Kein Schreibzugriff" (von Hand ist man nie so schnell):
; warten, bis palock.xml.lck weg ist und palock.xml keine Patientensperre dieses PCs mehr enthaelt
; ([SmartPixListe] FreiWarten= ms, 0 = nicht warten); False, wenn die Zeit ablief. $nachSchliessen: danach noch
; [SmartPixListe] Nachlauf= ms (Vorgabe 1000, 0 = nicht) warten, das Freigeben allein genuegt nicht immer
Func SmartPixFreiWarten($nachSchliessen = False)
	If $nachSchliessen Then
		Local $ok = SmartPixFreiWarten()
		Sleep(Int(Einst("SmartPixListe", "Nachlauf", "1000")))
		Return $ok
	EndIf
	Local $ms = Int(Einst("SmartPixListe", "FreiWarten", "5000"))
	If $ms <= 0 Then Return True
	Local $datei = SmartPixSperrDatei(), $t = TimerInit()
	Local $ich = StringRegExpReplace(SmartPixIch(), "([\\^$.|?*+()\[\]{}])", "\\$1")
	While TimerDiff($t) < $ms
		If Not FileExists($datei & ".lck") And Not StringRegExp(FileRead($datei), '(?i)<PATIENTLOCK\b[^>]*\bUser="' & $ich & '"') Then Return True
		Sleep(100)
	WEnd
	SmartPixLog("Sperre nach " & $ms & " ms nicht frei")
	Return False
EndFunc

; Name fuer Vergleiche: klein, Umlaute ausgeschrieben, ohne Sterne u.ae. und "zzz" (verstorben) vorn, nur Buchstaben
Func SmartPixNorm($s)
	$s = StringLower(StringStripWS($s, 3))
	$s = StringReplace(StringReplace(StringReplace(StringReplace($s, ChrW(228), "ae"), ChrW(246), "oe"), ChrW(252), "ue"), ChrW(223), "ss")
	$s = StringRegExpReplace($s, "^[*^\s\-_.#+]+", "")
	$s = StringRegExpReplace($s, "^zzz[*^\s\-_.#+]*", "")
	Local $t = StringRegExpReplace($s, "[^\pL]+", " ")
	If @error Then $t = StringRegExpReplace($s, "[^a-z]+", " ")
	Return StringStripWS($t, 7)
EndFunc

; gleicher Nachname und gleicher Vorname bzw. gleicher erster Vorname
Func SmartPixNamePasst($spNach, $spVor, $nach, $vor)
	If SmartPixNorm($spNach) <> SmartPixNorm($nach) Then Return False
	Local $a = SmartPixNorm($spVor), $b = SmartPixNorm($vor)
	Return $a = $b Or StringRegExpReplace($a, " .*", "") = StringRegExpReplace($b, " .*", "")
EndFunc

; tippt $text ins Feld "Suchen" der Patientenliste; Ergebnis: 0 = kein Treffer, 1 = genau ein Patient (nur die
; erste Zeile hat einen Nachnamen, weitere Geraete desselben Patienten stehen ohne Namen darunter), 2 = mehrere,
; -1 = Fehler
Func SmartPixSuche($hListe, $text, $mal = 1)
	If Not SmartPixKlick($hListe, Einst("SmartPix", "Suche", "357,-76"), 1) Then Return -1
	Send("^a")
	Send($text, 1)
	Sleep(Int(Einst("SmartPix", "SuchWarten", "1500")) * $mal)
	Local $z = SmartPixPunkt($hListe, Einst("SmartPix", "Zeile", "60,88"))
	If @error Then Return -1
	Local $unten = SmartPixPunkt($hListe, "0,-125")
	Opt("PixelCoordMode", 1)
	; dunkle Schrift (bis etwa 0x60 je Farbanteil) in der Spalte Nachname
	PixelSearch($z[0] - 36, $z[1] - 8, $z[0] + 120, $z[1] + 8, 0x303030, 0x30)
	If @error Then Return 0
	; weitere Patienten darunter, bis kurz ueber die waagrechte Bildlaufleiste
	PixelSearch($z[0] - 36, $z[1] + 16, $z[0] + 120, $unten[1], 0x303030, 0x30)
	Return @error ? 1 : 2
EndFunc

; "x,y" relativ zum Fensterinneren (negatives x vom rechten, negatives y vom unteren Rand) als Bildschirmpunkt [x, y]
Func SmartPixPunkt($hWnd, $xy)
	Local $m = StringRegExp($xy, "^\s*(-?\d+)\s*,\s*(-?\d+)\s*$", 1)
	If @error Then Return SetError(1, 0, 0)
	Local $pt = DllStructCreate("int X;int Y"), $gr = WinGetClientSize($hWnd)
	If @error Then Return SetError(1, 0, 0)
	_WinAPI_ClientToScreen($hWnd, $pt)
	Local $p[2] = [$pt.X + ((Int($m[0]) < 0) ? $gr[0] + Int($m[0]) : Int($m[0])), $pt.Y + ((Int($m[1]) < 0) ? $gr[1] + Int($m[1]) : Int($m[1]))]
	Return $p
EndFunc

; klickt ($anz = 2: doppelt) mit der echten Maus an "x,y" im Fensterinneren und stellt die Maus zurueck
Func SmartPixKlick($hWnd, $xy, $anz)
	Local $p = SmartPixPunkt($hWnd, $xy)
	If @error Then Return Meldung("Smart Pix: Stelle """ & $xy & """ unlesbar ([SmartPix] in der INI)")
	Local $alt = MouseGetPos()
	Opt("MouseCoordMode", 1)
	MouseClick("left", $p[0], $p[1], $anz, 0)
	MouseMove($alt[0], $alt[1], 0)
	Return True
EndFunc

; Handle des ersten sichtbaren (mit $sichtbar = False: irgendeines) Fensters zu $titel, das zum Prozess von Smart
; Pix gehoert (ein minimiertes wird wiederhergestellt), sonst 0
Func SmartPixFenster($titel, $sichtbar = True)
	Local $fe = WinList($titel), $pl = ProcessList(SmartPixExe()), $dabei
	For $i = 1 To $fe[0][0]
		$dabei = False
		For $j = 1 To $pl[0][0]
			If WinGetProcess($fe[$i][1]) = $pl[$j][1] Then $dabei = True
		Next
		If Not $dabei Then ContinueLoop
		If Not $sichtbar Then Return $fe[$i][1]
		If Not BitAND(WinGetState($fe[$i][1]), 2) Then ContinueLoop
		If BitAND(WinGetState($fe[$i][1]), 16) Then
			WinSetState($fe[$i][1], "", @SW_RESTORE)
			Sleep(1000)
		EndIf
		Return $fe[$i][1]
	Next
	Return 0
EndFunc

; Dateiname des Programms von Smart Pix ([SmartPix] Programm=)
Func SmartPixExe()
	Local $exe = Einst("SmartPix", "Programm", "C:\AccuChek\SPIXSW\Accu-Chek Smart Pix Software.exe")
	Return StringMid($exe, StringInStr($exe, "\", 0, -1) + 1)
EndFunc

; schliesst das Fenster "Wichtige Informationen" (Accu-Chek-Uebersicht), falls es beim Start erscheint
Func SmartPixInfoWeg()
	Local $info = "[TITLE:Wichtige Informationen; REGEXPCLASS:^WindowsForms10\.Window]"
	If WinExists($info) Then WinClose($info)
EndFunc

; [Aufrufe] Strg+Umsch+S=SmartPixListe: geht die ganze Patientenliste von Smart Pix Zeile fuer Zeile durch (je
; "Patientendaten bearbeiten", Felder ueber die Zwischenablage) und schreibt sie nach [SmartPixListe] Datei=.
; Probelauf: nur lesen, mit Abgleich gegen Medical Office (patstamm) und quelle (namen), Nachnamen ohne "zzz"
; der Verstorbenen; fehlt das Geburtsdatum und ist es dort eindeutig, steht es unter Vorschlag mit Eintragen=j.
; Eintragen: traegt die Vorschlaege der Zeilen mit Eintragen=j aus dieser Datei ein (gleiche Nummer und gleicher
; Name, also bei unveraenderter Liste) und schreibt dazu ...-eingetragen.csv. Abbruch mit Esc
Func SmartPixListe()
	If Not ModifierLos() Then Return SmartPixFehler("Strg bitte loslassen")
	Local $datei = Einst("SmartPixListe", "Datei", @MyDocumentsDir & "\SmartPix-Patienten.csv")
	Local $a = MsgBox(3 + 32 + 262144, "MOReiter: Smart Pix-Patientenliste", "Ja: die ganze Patientenliste lesen und mit " & _
			"Medical Office und quelle abgleichen, nach" & @CRLF & $datei & @CRLF & "(danach die Frage, ob gleich eingetragen " & _
			"werden soll)" & @CRLF & @CRLF & _
			"Nein: fehlende Geburtsdaten und Patienten-IDs eintragen, laut Spalte Eintragen=j dieser Datei" & @CRLF & @CRLF & _
			"Das dauert Stunden (etwa 2 s je Patient), den PC solange nicht benutzen; Abbruch mit Esc.")
	If $a <> 6 And $a <> 7 Then Return False
	; Lesen und gleich eintragen: eindeutige Vorschlaege sofort, die CSV entsteht trotzdem (Eintragen=eingetragen)
	Local $sofort = False
	If $a = 6 Then
		$a = MsgBox(3 + 32 + 256 + 262144, "MOReiter: Smart Pix-Patientenliste", "Eindeutige Vorschlaege (Eintragen=j) gleich " & _
				"beim Lesen eintragen?" & @CRLF & @CRLF & "Ja: lesen und gleich eintragen, ohne Rueckfragen; die CSV zeigt " & _
				"danach je Zeile ""eingetragen"" bzw. ""Fehler""" & @CRLF & "Nein: nur Probelauf")
		If $a <> 6 And $a <> 7 Then Return False
		$sofort = ($a = 6)
		$a = 6
	EndIf
	Local $eintragen = ($a = 7), $vorschlag = ObjCreate("Scripting.Dictionary"), $db = ObjCreate("Scripting.Dictionary")
	Local $ausgelesen = ObjCreate("Scripting.Dictionary"), $puids = ObjCreate("Scripting.Dictionary"), $ziel = $datei, $fehlerText
	; endete der letzte Durchgang gleicher Art vor dem Ende der Liste (Abbruch, Esc, Max=), dahinter weitermachen?
	Local $art = $eintragen ? "eintragen" : ($sofort ? "sofort" : "lesen"), $stand = @AppDataDir & "\MOReiter\SmartPixListe-Stand.ini"
	Local $ab[4], $abNr = 0, $abWeiter = 0, $abMarkiert = False, $abBasis = 0
	; Ablaufprotokoll (ohne Namen), waechst bis 2 MB, dann neu
	$gSpLog = ""
	If Einst("SmartPixListe", "Protokoll", "1") <> "0" Then
		$gSpLog = @AppDataDir & "\MOReiter\SmartPixListe.log"
		If FileGetSize($gSpLog) > 2000000 Then FileDelete($gSpLog)
		SmartPixLog("=== " & @MDAY & "." & @MON & "." & @YEAR & " Durchgang " & $art & ", " & @ComputerName)
	EndIf
	; ist die Patientenliste schon offen, auf Wunsch beim dort markierten Patienten anfangen (nicht beim Eintragen
	; aus der CSV, dort gehoeren die Nummern zum Schluessel); die Nummern zaehlen hinter dem letzten Stand weiter
	If Not $eintragen And SmartPixFenster("[TITLE:Patientenliste; CLASS:Qt5QWindowIcon]") Then
		Local $wm = MsgBox(3 + 32 + 256 + 262144, "MOReiter: Smart Pix-Patientenliste", "Die Patientenliste von Smart Pix ist offen." & _
				@CRLF & @CRLF & "Ja: beim dort markierten Patienten anfangen, die CSV-Dateien werden ergaenzt" & @CRLF & _
				"Nein: wie sonst (hinter dem letzten Durchgang bzw. von vorn)")
		If $wm <> 6 And $wm <> 7 Then Return False
		$abMarkiert = ($wm = 6)
	EndIf
	If $abMarkiert Then
		If IniRead($stand, "Stand", "Art", "") = $art Then $abBasis = Int(IniRead($stand, "Stand", "Nr", "0")) + Int(IniRead($stand, "Stand", "Weiter", "0"))
	ElseIf IniRead($stand, "Stand", "Art", "") = $art And Int(IniRead($stand, "Stand", "Nr", "0")) > 0 Then
		For $i = 0 To 3
			$ab[$i] = IniRead($stand, "Stand", "F" & $i, "")
		Next
		Local $w = MsgBox(3 + 32 + 262144, "MOReiter: Smart Pix-Patientenliste", "Der letzte Durchgang (" & IniRead($stand, "Stand", "Zeit", "") & _
				") endete beim " & IniRead($stand, "Stand", "Nr", "") & ". Patienten (" & $ab[1] & " " & $ab[0] & ")." & @CRLF & @CRLF & _
				"Ja: hinter ihm weitermachen, die CSV-Dateien werden ergaenzt" & @CRLF & "Nein: von vorn, die CSV-Dateien werden neu geschrieben")
		If $w <> 6 And $w <> 7 Then Return False
		If $w = 6 Then
			$abNr = Int(IniRead($stand, "Stand", "Nr", "0"))
			$abWeiter = Int(IniRead($stand, "Stand", "Weiter", "0"))
		EndIf
	EndIf
	If $eintragen Then
		If Not SmartPixVorschlaege($datei, $vorschlag) Then Return False
		$ziel = StringRegExpReplace($datei, "(?i)\.csv$", "") & "-eingetragen.csv"
	Else
		HinweisStehend("Smart Pix-Liste: Patienten aus Medical Office und quelle werden gelesen ...")
		; Fehler hier als Fenster, nicht als kurzer Hinweis, damit sie nicht uebersehen werden
		Local $ohne = ""
		Local $dbNamen[2] = ["medoff", "quelle"]
		For $welche In $dbNamen
			$fehlerText = DBPatienten($welche, $db)
			If @error Then
				ToolTip("")
				If $ohne <> "" Then
					MsgBox(16 + 262144, "MOReiter", $fehlerText & @CRLF & @CRLF & "Weder Medical Office noch quelle lesbar, Abbruch.")
					Return False
				EndIf
				If MsgBox(4 + 48 + 262144, "MOReiter", $fehlerText & @CRLF & @CRLF & "Ohne " & $welche & " weitermachen?") <> 6 Then Return False
				$ohne = $welche
			EndIf
		Next
		; ohne quelle: Fallbeginne aus Medical Office ab der Umstellung 2025 gelten als unbekannt, denn ob die
		; frueheren Faelle (aus Turbomed) dort alle stehen, ist nicht gesichert; das ist vorsichtig, weil dann eher
		; mehrere Patienten passen und der Eintrag uebergangen wird
		If $ohne = "quelle" Then
			For $fk In $db.Keys
				If StringLeft($fk, 2) = "F|" And Int($db.Item($fk)) >= Int(Einst("SmartPixListe", "MOAb", "20250101")) Then $db.Remove($fk)
			Next
		EndIf
		; letztes Auslesen je Patient: wer erst danach in die Praxis kam, kommt nicht in Frage
		Local $palist = Einst("SmartPixListe", "Palist", "P:\Datenbanken\AccuChek\Diaries\palist.xml")
		$ausgelesen = SmartPixAuslesen($palist)
		If @error Then
			ToolTip("")
			If MsgBox(4 + 48 + 262144, "MOReiter", $palist & " nicht lesbar ([SmartPixListe] Palist=)" & @CRLF & @CRLF & _
					"Ohne Pruefung des letzten Auslesens weitermachen?") <> 6 Then Return False
		EndIf
		; der Dateiname im Dialog laesst sich nicht lesen: Patienten ueber die Protokolle von Smart Pix zuordnen
		HinweisStehend("Smart Pix-Liste: Protokolle von Smart Pix werden gelesen ...")
		SmartPixProtokolle($palist, $puids)
	EndIf
	Local $hListe = SmartPixListeOeffnen()
	If Not $hListe Then Return False
	ToolTip("")
	; beim markierten Patienten: kein Neustart (die Markierung ginge verloren), nur ein Hinweis
	If $abMarkiert Then
		SmartPixSperren()
		If @extended > 1 Then Return SmartPixFehler("Smart Pix-Liste: eigene Listensperre in palock.xml hochgezaehlt, " & _
				"bitte Smart Pix schliessen und ohne ""beim markierten Patienten"" anfangen")
	EndIf
	; hochgezaehlte eigene Listensperre (Smart Pix frueher hart beendet): dann scheitert jedes Speichern, also neu starten
	; (offenes Smart Pix auf anderen PCs stoert nicht, danach wird nicht mehr gefragt)
	If Not $abMarkiert Then
		SmartPixSperren()
		If @extended > 1 Then
			$hListe = SmartPixNeustart()
			If Not $hListe Then Return False
		EndIf
	EndIf
	If Not $abMarkiert And Not SmartPixListeOben($hListe) Then Return False
	Local $zurueck = Einst("SmartPixListe", "ZurTabelle", "")
	Local $neustarts = Int(Einst("SmartPixListe", "Neustarts", "5")), $neugestartet = 0
	If $neustarts < 1 Then $neustarts = 1
	; ohne jeden Patienten zu oeffnen: die Zellen der Liste mit Strg+C lesen ([SmartPixListe] Zellen=0 = wie frueher)
	If Einst("SmartPixListe", "Zellen", "1") <> "0" Then Return SmartPixListeZellen($hListe, $zurueck, $eintragen, $sofort, $art, _
			$stand, $ab, $abNr, $abMarkiert, $abBasis, $ziel, $vorschlag, $db, $neustarts, $puids, $ausgelesen)
	; scheitert das Wiederfinden (meist "Kein Schreibzugriff" beim Oeffnen des Patienten), Smart Pix neu starten
	; und noch einmal suchen, erst dann fragen
	Local $gefunden = ($abNr = 0)
	For $i = 0 To $neustarts
		If $gefunden Then ExitLoop
		If $i > 0 Then
			$neugestartet += 1
			$hListe = SmartPixNeustart()
			If Not $hListe Or Not SmartPixListeOben($hListe) Then Return False
		EndIf
		$gSmartPixWarnung = ""
		$gefunden = SmartPixAnspringen($hListe, $ab, $zurueck)
		; Ergaenzung nicht gespeichert: dieser Patient noch einmal (mit seiner Nummer), die uebersprungenen danach auch
		If $gefunden And $gSpNochmal Then
			$abNr -= 1
			$abWeiter = 0
		ElseIf $gefunden Then
			$gefunden = SmartPixUeberspringen($hListe, $zurueck, $abWeiter)
		EndIf
		If _IsPressed("1B") Then Return False
	Next
	If Not $gefunden Then
		ToolTip("")
		If MsgBox(4 + 48 + 262144, "MOReiter: Smart Pix-Patientenliste", $ab[1] & " " & $ab[0] & " nicht wiedergefunden" & _
				(($gSmartPixWarnung = "") ? "" : " (Smart Pix: " & $gSmartPixWarnung & ")") & "." & @CRLF & @CRLF & "Von vorn anfangen (die CSV-Dateien werden neu geschrieben)?") <> 6 Then Return False
		$abNr = 0
		$abWeiter = 0
		If Not SmartPixListeOben($hListe) Then Return False
	EndIf
	; beim Weitermachen anhaengen (1), sonst neu schreiben (2)
	Local $modus = ($abNr > 0 Or $gSpNochmal Or ($abMarkiert And FileExists($ziel))) ? 1 : 2
	Local $h = FileOpen($ziel, $modus + 8 + 128)
	If $h = -1 Then Return SmartPixFehler("Smart Pix-Liste: " & $ziel & " laesst sich nicht schreiben ([SmartPixListe] Datei=)")
	Local $kopf = "Nr;Nachname;Vorname;Geburtsdatum;Patienten-ID;Letztes Auslesen;Medical Office;quelle;Vorschlag;Vorschlag-ID;Eintragen"
	If $modus = 2 Then FileWriteLine($h, $kopf)
	; beim Lesen zusaetzlich die Liste zum Nachsehen: weder in Medical Office noch in quelle bzw. mehrere passende
	Local $pruefen = StringRegExpReplace($ziel, "(?i)\.csv$", "") & "-pruefen.csv", $h2 = -1, $grund
	If Not $eintragen Then
		$h2 = FileOpen($pruefen, $modus + 8 + 128)
		If $h2 = -1 Then Return SmartPixFehler("Smart Pix-Liste: " & $pruefen & " laesst sich nicht schreiben")
		If $modus = 2 Then FileWriteLine($h2, $kopf & ";Grund")
	EndIf
	Local $alt = ClipGet(), $max = Int(Einst("SmartPixListe", "Max", "0"))
	Local $pause = Int(Einst("SmartPixListe", "Pause", "200")), $grenze = Int(Einst("SmartPixListe", "Gleich", "30"))
	Local $wiederholt = 0, $mitDatei = (Einst("SmartPixListe", "Dateiname", "0") = "1")
	; beim Weitermachen zaehlt die Nummer weiter (beim Eintragen gehoert sie zum Schluessel aus der CSV)
	Local $nr = $abNr + $abWeiter + $abBasis, $nr0 = $abNr + $abBasis, $gleich = 0, $vorher = "", $f[5], $fehlt = 0, $neu = 0, $fehler = 0, $ende = "Ende der Liste", $hDlg, $k
	Local $imMO, $inQu, $vs, $vid, $geb, $id, $teile, $la, $fa, $ids, $ohneDatei = 0, $mehrdeutig = 0, $ein, $f2[4]
	; hinter dem zuletzt gelesenen uebersprungene Patienten (lassen sich auch nach einem Neustart nicht oeffnen)
	Local $skip = $abWeiter, $uebersprungen = 0, $aufgeben = False, $leer[4]
	Local $t0 = TimerInit()
	While 1
		If _IsPressed("1B") Then
			$ende = "mit Esc abgebrochen"
			ExitLoop
		EndIf
		$gSmartPixWarnung = ""
		$gMeldung = ""
		; ohne Klick ins Feld "Dateiname" (laesst sich nicht kopieren; Klicks daneben koennen Kaestchen umschalten),
		; das letzte Auslesen kommt ueber die Protokolle (SmartPixLetztesAuslesen); [SmartPixListe] Dateiname=1 = doch
		$hDlg = SmartPixDialog($hListe, $f, Not $eintragen And $mitDatei)
		; unbeaufsichtigt: noch einmal versuchen, bevor abgebrochen wird; "Kein Schreibzugriff" bzw. "Keine
		; Schreibrechte" kommt bei schnellem Arbeiten ueber das Netz voruebergehend (Sperrdatei palock.xml.lck noch
		; nicht frei): dann mit wachsender Pause, nach jedem dritten Versuch Smart Pix neu starten, erst nach
		; [SmartPixListe] Neustarts= (Vorgabe 5) vergeblichen Neustarts beim selben Patienten abbrechen
		Local $wdh = 0, $schreib = StringInStr($gSmartPixWarnung, "Schreib"), $verloren = False, $hier = 0
		While Not $hDlg And $wdh < (($schreib Or $verloren) ? 3 * $neustarts : 3)
			$wdh += 1
			$wiederholt += 1
			SmartPixLog("Patient " & ($nr + 1) & ": " & $wdh & ". Wiederholung" & ($verloren ? " (Stelle verloren)" : ""))
			ToolTip("Smart Pix-Liste: Patient " & ($nr + 1) & ", " & $wdh & ". Wiederholung" & (($gSmartPixWarnung = "") ? "" : _
					" (" & $gSmartPixWarnung & ")"), @DesktopWidth - 330, 0, "MOReiter")
			Sleep(3000 * (Mod($wdh - 1, 3) + 1))
			SmartPixInfoWeg()
			SmartPixWarnungWeg()
			; hilft das Warten nicht, Smart Pix neu starten (raeumt die eigenen Sperren auf) und zurueck zum Patienten
			; hinter dem zuletzt gelesenen
			; ist die Liste verschwunden (oder liess sich nicht nach vorn holen), sie neu oeffnen und ebenso zurueck
			Local $weg = Not BitAND(WinGetState($hListe), 2)
			; nach gescheitertem Wiederfinden steht die Liste irgendwo: dann jedes Mal neu starten und neu suchen
			If (Mod($wdh, 3) = 0 And $schreib) Or $weg Or $verloren Then
				; ab dem markierten Patienten, aber noch keiner gelesen: nach einem Neustart unauffindbar
				If $abMarkiert And $vorher = "" Then ExitLoop
				If Not $weg Then $neugestartet += 1
				$hListe = $weg ? SmartPixListeOeffnen() : SmartPixNeustart()
				If Not $hListe Or Not SmartPixListeOben($hListe) Then ExitLoop
				$gSmartPixWarnung = ""
				$gMeldung = ""
				If $vorher <> "" Then
					Local $vab = StringSplit($vorher, "|", 2)
					$verloren = Not SmartPixAnspringen($hListe, $vab, $zurueck)
				ElseIf $abNr > 0 Then
					$verloren = Not SmartPixAnspringen($hListe, $ab, $zurueck)
				EndIf
				; Ergaenzung des zuletzt gelesenen nicht gespeichert: er kommt mit seiner Nummer noch einmal dran
				If Not $verloren And $gSpNochmal Then
					SmartPixLog("Patient " & $nr & " noch einmal")
					$nr -= 1
					$skip = 0
					$hier = -1
				ElseIf Not $verloren Then
					$verloren = Not SmartPixUeberspringen($hListe, $zurueck, $skip)
				EndIf
				If _IsPressed("1B") Then ExitLoop
				If $verloren Then
					If StringInStr($gSmartPixWarnung, "Schreib") Then $schreib = True
					ContinueLoop
				EndIf
				; hat schon ein Neustart bei diesem Patienten nicht geholfen, liegt es an ihm (z.B. auf einem anderen
				; PC geoeffnet, Sperre in palock.xml): ueberspringen, in der Liste vermerken, beim naechsten weiter
				If Not $weg Then $hier += 1
				If $hier >= 2 And $schreib Then
					If Not SmartPixWeiter($hListe, $zurueck) Then
						$verloren = True
						ContinueLoop
					EndIf
					Sleep($pause)
					$nr += 1
					$skip += 1
					$uebersprungen += 1
					SmartPixLog("Patient " & $nr & " uebersprungen")
					$leer[0] = "?"
					$leer[1] = "(nach " & (($vorher <> "") ? StringReplace($vorher, "|", " ") : $ab[0] & " " & $ab[1]) & ")"
					SmartPixZeile($h, $nr, $leer, "", "", "", "", "", "uebersprungen")
					If $h2 <> -1 Then SmartPixZeile($h2, $nr, $leer, "", "", "", "", "", "uebersprungen;laesst sich nicht oeffnen (Smart Pix: " & _
							$gSmartPixWarnung & ")")
					IniWrite($stand, "Stand", "Weiter", $skip)
					If $skip >= 5 Then
						$ende = "abgebrochen, " & $skip & " Patienten hintereinander nicht zu oeffnen (Smart Pix: " & $gSmartPixWarnung & ")"
						$aufgeben = True
						ExitLoop
					EndIf
					$wdh = 0
					$hier = 0
				EndIf
			EndIf
			$gSmartPixWarnung = ""
			$gMeldung = ""
			$hDlg = SmartPixDialog($hListe, $f, Not $eintragen And $mitDatei)
			If StringInStr($gSmartPixWarnung, "Schreib") Then $schreib = True
		WEnd
		If $aufgeben Then ExitLoop
		If Not $hDlg Then
			$ende = "abgebrochen, Dialog nicht lesbar" & (($gSmartPixWarnung = "") ? (($gMeldung = "") ? "" : " (" & $gMeldung & ")") : _
					" (Smart Pix: " & $gSmartPixWarnung & ")")
			ExitLoop
		EndIf
		; weitere Geraete desselben Patienten bzw. das Ende der Liste liefern dieselben Daten
		If $f[0] & "|" & $f[1] & "|" & $f[2] & "|" & $f[3] = $vorher Then
			$gleich += 1
			SmartPixDialogZu($hDlg)
			If $gleich >= $grenze Then ExitLoop
		Else
			$gleich = 0
			$skip = 0
			$vorher = $f[0] & "|" & $f[1] & "|" & $f[2] & "|" & $f[3]
			$nr += 1
			SmartPixLog("Patient " & $nr & ": " & SmartPixKurz($f))
			$k = $nr & "|" & SmartPixNorm($f[0]) & "|" & SmartPixNorm($f[1])
			If $eintragen Then
				$geb = ""
				$id = ""
				If $vorschlag.Exists($k) Then
					; nur was in Smart Pix noch fehlt
					$teile = StringSplit($vorschlag.Item($k), "|", 2)
					If $f[2] = "" Then $geb = $teile[0]
					If $f[3] = "" Then $id = $teile[1]
				EndIf
				If $geb <> "" Or $id <> "" Then
					If SmartPixSetzen($hDlg, $geb, $id, $f[1]) Then
						$neu += 1
						SmartPixGemerkt($f, $vorher, $geb, $id)
						SmartPixZeile($h, $nr, $f, "", "", "", $geb, $id, "eingetragen")
					Else
						$fehler += 1
						SmartPixZeile($h, $nr, $f, "", "", "", $geb, $id, "Fehler")
					EndIf
				Else
					SmartPixDialogZu($hDlg)
				EndIf
			Else
				SmartPixDialogZu($hDlg)
				$imMO = SmartPixAbgleich($db, $f, "M")
				$inQu = SmartPixAbgleich($db, $f, "Q")
				$grund = ""
				If StringLeft($imMO, 2) <> "ja" And StringLeft($inQu, 2) <> "ja" Then
					$fehlt += 1
					$grund = "nicht gefunden"
				EndIf
				$la = ""
				$fa = 0
				If $f[4] <> "" And $ausgelesen.Exists(StringLower($f[4])) Then
					$la = $ausgelesen.Item(StringLower($f[4]))
					If $ausgelesen.Exists("E|" & StringLower($f[4])) Then $fa = Int($ausgelesen.Item("E|" & StringLower($f[4])))
				Else
					$la = SmartPixLetztesAuslesen($puids, $ausgelesen, $f)
					$fa = @extended
					If $la = "" Then $ohneDatei += 1
				EndIf
				; Vorschlag nur bei genau einem passenden Patienten, der vor dem letzten Auslesen schon da war (und
				; nicht erst lange nach dem ersten); mehrere stehen zur Ansicht da, ohne Eintragen=j
				$ids = SmartPixKandidaten($db, $f, $la, $fa)
				$vs = ""
				$vid = ""
				For $i = 0 To UBound($ids) - 1
					If $f[2] = "" And $db.Item("P|" & $ids[$i]) <> "" Then $vs &= ($vs = "" ? "" : ", ") & $db.Item("P|" & $ids[$i])
					If $f[3] = "" Then $vid &= ($vid = "" ? "" : ", ") & $ids[$i]
				Next
				If UBound($ids) > 1 Then $mehrdeutig += 1
				$ein = (UBound($ids) = 1 And $vs & $vid <> "") ? "j" : ""
				If $sofort And $ein = "j" Then
					; neu oeffnen, damit der Cursor wieder in der Patienten-ID steht, und pruefen, dass es derselbe ist
					$ein = "Fehler"
					$hDlg = SmartPixDialog($hListe, $f2)
					If $hDlg Then
						If $f2[0] = $f[0] And $f2[1] = $f[1] And $f2[2] = $f[2] And $f2[3] = $f[3] Then
							If SmartPixSetzen($hDlg, $vs, $vid, $f[1]) Then $ein = "eingetragen"
						Else
							SmartPixDialogZu($hDlg)
						EndIf
					EndIf
					If $ein = "eingetragen" Then
						$neu += 1
						SmartPixGemerkt($f, $vorher, $vs, $vid)
					Else
						$fehler += 1
					EndIf
				EndIf
				$la = ($la = "") ? "" : StringRight($la, 2) & "." & StringMid($la, 5, 2) & "." & StringLeft($la, 4)
				SmartPixZeile($h, $nr, $f, $la, $imMO, $inQu, $vs, $vid, $ein)
				If UBound($ids) > 1 Then $grund = "mehrere passende: " & SmartPixListeText($ids)
				If $grund <> "" Then SmartPixZeile($h2, $nr, $f, $la, $imMO, $inQu, $vs, $vid, $ein & ";" & $grund)
			EndIf
			; scheitert das Eintragen wiederholt an fehlenden Schreibrechten (z.B. Sperre eines anderen Smart Pix in
			; palock.xml), scheitert auch jeder weitere Patient
			If (StringInStr($gSmartPixWarnung, "Schreib") Or StringInStr($gSmartPixWarnung, "nicht angekommen")) And $fehler >= 5 Then
				$ende = "abgebrochen, Smart Pix: " & $gSmartPixWarnung & " (Sperre in palock.xml? Smart Pix ueberall schliessen)"
				ExitLoop
			EndIf
			; erreichter Stand, fuer das Weitermachen beim naechsten Mal
			IniWrite($stand, "Stand", "Art", $art)
			IniWrite($stand, "Stand", "Nr", $nr)
			IniWrite($stand, "Stand", "Weiter", 0)
			For $i = 0 To 3
				IniWrite($stand, "Stand", "F" & $i, $f[$i])
			Next
			IniWrite($stand, "Stand", "Zeit", @MDAY & "." & @MON & "." & @YEAR & " " & @HOUR & ":" & @MIN)
			If $max > 0 And $nr - $nr0 >= $max Then
				$ende = "nach [SmartPixListe] Max=" & $max
				ExitLoop
			EndIf
			; fest oben rechts, nicht an der Maus ueber der Liste
			If Mod($nr, 10) = 0 Then ToolTip("Smart Pix-Liste: " & $nr & " Patienten, " & Round(TimerDiff($t0) / 60000) & _
					" min (Esc = Abbruch)", @DesktopWidth - 330, 0, "MOReiter")
		EndIf
		; zurueck in die Tabelle und zum naechsten Patienten
		If Not WinActive($hListe) Then WinActivate($hListe)
		If Not WinWaitActive($hListe, "", 3) Then
			$ende = "abgebrochen, Patientenliste nicht aktiv"
			ExitLoop
		EndIf
		If Not SmartPixWeiter($hListe, $zurueck) Then
			$ende = "abgebrochen, markierte Zeile nicht gefunden (s. %APPDATA%\MOReiter\SmartPixKante.txt und .png)"
			ExitLoop
		EndIf
		Sleep($pause)
	WEnd
	FileClose($h)
	If $h2 <> -1 Then FileClose($h2)
	ClipPut($alt)
	ToolTip("")
	If $nr = $nr0 + 1 And $ende = "Ende der Liste" Then $ende = "die Zeile wechselt nicht, [SmartPixListe] ZurTabelle= pruefen"
	; ganz durch: beim naechsten Mal wieder von vorn
	If $ende = "Ende der Liste" Then FileDelete($stand)
	SmartPixLog("Ende bei Patient " & $nr & ": " & $ende)
	$gSpLog = ""
	MsgBox(64 + 262144, "MOReiter: Smart Pix-Patientenliste", (($nr0 > 0 Or $abMarkiert) ? "ab dem " & ($nr0 + 1) & ". bis zum " : "") & _
			$nr & (($nr0 > 0 Or $abMarkiert) ? "." : "") & " Patienten, " & $ende & ", " & Round(TimerDiff($t0) / 60000) & " min" & _
			(($wiederholt = 0) ? "" : ", " & $wiederholt & " Wiederholungen") & _
			(($neugestartet = 0) ? "" : ", " & $neugestartet & " Neustarts von Smart Pix") & _
			(($uebersprungen = 0) ? "" : ", " & $uebersprungen & " Patienten nicht zu oeffnen (uebersprungen)") & _
			@CRLF & ($eintragen ? $neu & " Patienten ergaenzt, " & $fehler & " Fehler" : $fehlt & _
			" weder in Medical Office noch in quelle, " & $mehrdeutig & " mehrdeutig (uebergangen), " & $ohneDatei & _
			" ohne bekanntes letztes Auslesen (ohne diese Pruefung)" & ($sofort ? ", " & $neu & _
			" Patienten ergaenzt, " & $fehler & " Fehler" : "")) & @CRLF & @CRLF & $ziel & _
			($eintragen ? "" : @CRLF & $pruefen))
	Return True
EndFunc

; Smart Pix-Liste ueber die Zellen der Tabelle, ohne jeden Patienten zu oeffnen: Strg+C kopiert die Zelle mit dem
; (unsichtbaren) Zellcursor, Pfeil rechts/links wechselt die Spalte, Pfeil runter die Zeile. Jedes Geraet ist eine
; Zeile, nur die erste eines Patienten traegt Name, Geburtsdatum und Patienten-ID; das letzte Auslesen steht je
; Geraet da. Geoeffnet wird ein Patient nur noch zum Eintragen ([SmartPixListe] Zellen=0 = wie frueher)
Func SmartPixListeZellen($hListe, $zurueck, $eintragen, $sofort, $art, $stand, ByRef $ab, $abNr, $abMarkiert, $abBasis, $ziel, ByRef $vorschlag, ByRef $db, $neustarts, ByRef $puids, ByRef $ausgelesen)
	Local $sp = SmartPixSpalten()
	If @error Then Return SmartPixFehler("Smart Pix-Liste: [SmartPixListe] Spalten= unlesbar (Spalten von Nachname, Vorname, " & _
			"Geburtsdatum, Patienten-ID und Letztes Auslesen, ab 0 gezaehlt, z.B. 0,1,2,3,6)")
	Local $alt = ClipGet(), $r[5], $p[5], $f[5], $erledigt = False, $nochmal = False
	; Anfang: oben (die Liste ist schon nach oben gestellt), beim markierten bzw. beim gemerkten Patienten
	If $abMarkiert Then
		; erst ohne Klick (die Tabelle hat noch den Fokus und den Zellcursor vom Markieren), dann mit Klick in die Markierung
		SmartPixLog("beim markierten Patienten anfangen")
		Local $start = SmartPixListeVorn() And SmartPixZurErstenZeile()
		If Not $start And SmartPixListeVorn() Then
			SmartPixLog("markierter Patient: noch einmal mit Klick in die Markierung")
			$start = SmartPixWeiter($hListe, $zurueck, False) And SmartPixZurErstenZeile()
		EndIf
		If Not $start Or Not SmartPixReiheLesen($r, $sp) Then
			ClipPut($alt)
			; liefert Strg+C selbst in der ersten Zeile der Liste nichts, liegt es nicht an der Markierung
			If Not $start And Not SmartPixKopiertProbe($hListe) Then Return SmartPixFehler("Smart Pix-Liste: Strg+C liefert in " & _
					"der Patientenliste nur leere Zellen, Smart Pix neu starten (hilft das nicht: Windows neu starten)")
			Return SmartPixFehler("Smart Pix-Liste: markierter Patient nicht gefunden")
		EndIf
		; womoeglich ueber das Suchfeld gefunden (die Liste zeigt dann nur die passenden): Suche leeren und ihn in der
		; ganzen Liste wieder anspringen
		If Not SmartPixZellenFinden($hListe, $r, $sp) Then
			ClipPut($alt)
			Return SmartPixFehler("Smart Pix-Liste: markierter Patient nach dem Leeren der Suche nicht wiedergefunden")
		EndIf
	ElseIf $abNr > 0 Then
		If SmartPixZellenFinden($hListe, $ab, $sp) Then
			; fehlt ihm die gemerkte Ergaenzung (nicht gespeichert), kommt er mit seiner Nummer noch einmal dran,
			; sonst wird er nur ueberlesen
			$nochmal = (@extended = 1)
			If $nochmal Then $abNr -= 1
			$erledigt = Not $nochmal
		Else
			ToolTip("")
			If MsgBox(4 + 48 + 262144, "MOReiter: Smart Pix-Patientenliste", $ab[1] & " " & $ab[0] & " nicht wiedergefunden." & _
					@CRLF & @CRLF & "Von vorn anfangen (die CSV-Dateien werden neu geschrieben)?") <> 6 Then
				ClipPut($alt)
				Return False
			EndIf
			$abNr = 0
			If Not SmartPixListeOben($hListe) Then Return False
		EndIf
	EndIf
	; beim Weitermachen anhaengen (1), sonst neu schreiben (2)
	Local $modus = ($abNr > 0 Or $nochmal Or ($abMarkiert And FileExists($ziel))) ? 1 : 2
	Local $h = FileOpen($ziel, $modus + 8 + 128)
	If $h = -1 Then Return SmartPixFehler("Smart Pix-Liste: " & $ziel & " laesst sich nicht schreiben ([SmartPixListe] Datei=)")
	Local $kopf = "Nr;Nachname;Vorname;Geburtsdatum;Patienten-ID;Letztes Auslesen;Medical Office;quelle;Vorschlag;Vorschlag-ID;Eintragen"
	If $modus = 2 Then FileWriteLine($h, $kopf)
	Local $pruefen = StringRegExpReplace($ziel, "(?i)\.csv$", "") & "-pruefen.csv", $h2 = -1, $grund
	If Not $eintragen Then
		$h2 = FileOpen($pruefen, $modus + 8 + 128)
		If $h2 = -1 Then Return SmartPixFehler("Smart Pix-Liste: " & $pruefen & " laesst sich nicht schreiben")
		If $modus = 2 Then FileWriteLine($h2, $kopf & ";Grund")
	EndIf
	Local $max = Int(Einst("SmartPixListe", "Max", "0")), $grenze = Int(Einst("SmartPixListe", "GleichZeilen", "10"))
	Local $zp = Int(Einst("SmartPixListe", "ZeilePause", "30"))
	Local $nr = $abNr + $abBasis, $nr0 = $nr, $fehlt = 0, $neu = 0, $fehler = 0, $ende = "Ende der Liste", $k, $vorher = ""
	Local $imMO, $inQu, $vs, $vid, $geb, $id, $teile, $la, $fa, $ohneDatei = 0, $mehrdeutig = 0, $ein, $zeilen, $daten, $n
	Local $pla, $pfa, $varianten, $fx, $t, $idsV, $ids[0], $kurz
	Local $gelesen = False, $listeEnde = False, $neuLesen = False, $scheinEnde = -1, $gleich, $vorig, $warum, $folge = 0, $neugestartet = 0, $neustartFolge = 0, $leerRettung = 0
	Local $t0 = TimerInit()
	SmartPixLog("Zellen lesen ab Patient " & ($nr + 1))
	While 1
		If _IsPressed("1B") Then
			$ende = "mit Esc abgebrochen"
			ExitLoop
		EndIf
		If Not WinActive($hListe) Then
			WinActivate($hListe)
			If Not WinWaitActive($hListe, "", 3) Then
				$ende = "abgebrochen, Patientenliste nicht aktiv"
				ExitLoop
			EndIf
		EndIf
		; $r ist die erste Zeile des Patienten (schon gelesen, wenn $gelesen)
		If Not $gelesen And Not SmartPixReiheLesen($r, $sp) Then
			$ende = "abgebrochen, Zelle nicht lesbar oder unerwartet (s. %APPDATA%\MOReiter\SmartPixListe.log, [SmartPixListe] Spalten=)"
			ExitLoop
		EndIf
		$gelesen = False
		If $r[0] = "" Then
			; liefert Strg+C nur noch leere Zellen (Smart Pix bzw. Windows klemmt), Smart Pix neu starten, wieder hinter
			; den letzten Patienten (bzw. oben) und weiter; hoechstens dreimal je Durchgang
			If $leerRettung < 3 And ($nr > $nr0 Or $nr0 = 0) Then
				$leerRettung += 1
				$warum = SmartPixKopierenRetten($hListe)
				If $warum = "" And ($nr = $nr0 Or SmartPixZellenFinden($hListe, $p, $sp)) Then
					If $nr > $nr0 Then $erledigt = True
					ContinueLoop
				EndIf
				If $warum <> "" Then
					$ende = "abgebrochen, " & $warum
					ExitLoop
				EndIf
			EndIf
			$ende = "abgebrochen, Zeile ohne Nachnamen am Anfang eines Patienten (Zellcursor verloren?)"
			ExitLoop
		EndIf
		$p = $r
		$la = ""
		$fa = 0
		$daten = SmartPixDatumDazu($r[4], $la, $fa)
		$zeilen = 1
		; weitere Geraete: folgende Zeilen ohne Nachnamen; am Ende der Liste bleibt Pfeil runter in der letzten Zeile
		$vorig = SmartPixReiheText($r)
		$gleich = 0
		While 1
			If _IsPressed("1B") Then ExitLoop
			Send("{DOWN}")
			Sleep($zp)
			If Not SmartPixReiheLesen($r, $sp) Then ExitLoop
			If SmartPixReiheText($r) = $vorig Then
				$gleich += 1
				If $gleich >= $grenze Then
					; bei demselben Patienten nur einmal anzweifeln (sonst ohne Ende, falls Strg+Ende/Pos1 woanders hinfuehren)
					If $scheinEnde = $nr Or SmartPixEndeEcht($hListe, $vorig, $sp) Then
						$listeEnde = True
						ExitLoop
					EndIf
					; Pfeil runter ging nur nicht (Smart Pix klemmte): diesen Patienten wieder anspringen und neu lesen
					If Not SmartPixZellenFinden($hListe, $p, $sp) Then
						$ende = "abgebrochen, Liste blieb stehen, Patient " & ($nr + 1) & " nicht wiedergefunden"
						ExitLoop 2
					EndIf
					SmartPixLog("weiter bei Patient " & ($nr + 1))
					$scheinEnde = $nr
					$neuLesen = True
					ExitLoop
				EndIf
				ContinueLoop
			EndIf
			$gleich = 0
			$vorig = SmartPixReiheText($r)
			If $r[0] <> "" Then
				$gelesen = True
				ExitLoop
			EndIf
			$daten += SmartPixDatumDazu($r[4], $la, $fa)
			$zeilen += 1
		WEnd
		If $neuLesen Then
			$neuLesen = False
			ContinueLoop
		EndIf
		If Not $gelesen And Not $listeEnde Then
			$ende = _IsPressed("1B") ? "mit Esc abgebrochen" : "abgebrochen, Zelle nicht lesbar oder unerwartet (s. %APPDATA%\MOReiter\SmartPixListe.log, [SmartPixListe] Spalten=)"
			ExitLoop
		EndIf
		For $i = 0 To 3
			$f[$i] = $p[$i]
		Next
		$f[4] = ""
		; der gemerkte, schon fertige Patient beim Weitermachen
		If $erledigt Then
			$erledigt = False
			$vorher = $f[0] & "|" & $f[1] & "|" & $f[2] & "|" & $f[3]
			If $listeEnde Then ExitLoop
			ContinueLoop
		EndIf
		$nr += 1
		SmartPixLog("Patient " & $nr & ": " & SmartPixKurz($f) & ", " & $zeilen & " Zeilen, " & $daten & " Daten")
		$geb = ""
		$id = ""
		$ein = ""
		$vs = ""
		$vid = ""
		If $eintragen Then
			$k = $nr & "|" & SmartPixNorm($f[0]) & "|" & SmartPixNorm($f[1])
			If $vorschlag.Exists($k) Then
				; nur was in Smart Pix noch fehlt
				$teile = StringSplit($vorschlag.Item($k), "|", 2)
				If $f[2] = "" Then $geb = $teile[0]
				If $f[3] = "" Then $id = $teile[1]
			EndIf
		Else
			; die Liste zeigt womoeglich nicht alle Geraete (verbundene Zellen): dazu das Auslesen aus palist.xml
			$pla = SmartPixLetztesAuslesen($puids, $ausgelesen, $f)
			$pfa = @extended
			If $pla <> "" And ($la = "" Or Int($pla) > Int($la)) Then $la = $pla
			If $pfa > 0 And ($fa = 0 Or $pfa < $fa) Then $fa = $pfa
			If $la = "" Then $ohneDatei += 1
			; Geburtsdatum mit zweistelligem Jahr bzw. einstelligem Tag/Monat: jede moegliche Lesart pruefen (19.. und
			; 20.., hoechstens [SmartPixListe] HoechstAlter= Jahre, Vorgabe 125); Vorschlag nur bei genau einem
			; passenden Patienten, der vor dem letzten Auslesen schon da war (und nicht erst lange nach dem ersten);
			; mehrere stehen zur Ansicht da, ohne Eintragen=j
			$varianten = SmartPixGebVarianten($f[2])
			$fx = $f
			$imMO = ""
			$inQu = ""
			ReDim $ids[0]
			For $g In $varianten
				$fx[2] = $g
				$t = SmartPixAbgleich($db, $fx, "M")
				If $imMO = "" Or (StringLeft($t, 2) = "ja" And StringLeft($imMO, 2) <> "ja") Then $imMO = $t
				$t = SmartPixAbgleich($db, $fx, "Q")
				If $inQu = "" Or (StringLeft($t, 2) = "ja" And StringLeft($inQu, 2) <> "ja") Then $inQu = $t
				$idsV = SmartPixKandidaten($db, $fx, $la, $fa)
				For $i = 0 To UBound($idsV) - 1
					If SmartPixHat($ids, $idsV[$i]) Then ContinueLoop
					ReDim $ids[UBound($ids) + 1]
					$ids[UBound($ids) - 1] = $idsV[$i]
				Next
			Next
			If UBound($varianten) > 1 Or ($f[2] <> "" And $varianten[0] <> $f[2]) Then SmartPixLog("Geburtsdatum " & StringLen($f[2]) & _
					" Zeichen, " & UBound($varianten) & " Lesarten, " & UBound($ids) & " passende")
			; so kurz laesst Smart Pix es beim Speichern nicht stehen ("Ungueltiger Eintrag"): mit ersetzen
			$kurz = ($f[2] <> "" And (UBound($varianten) > 1 Or $varianten[0] <> $f[2]))
			$grund = ""
			If StringLeft($imMO, 2) <> "ja" And StringLeft($inQu, 2) <> "ja" Then
				$fehlt += 1
				$grund = "nicht gefunden"
			EndIf
			For $i = 0 To UBound($ids) - 1
				If ($f[2] = "" Or ($kurz And SmartPixHat($varianten, $db.Item("P|" & $ids[$i])))) And $db.Item("P|" & $ids[$i]) <> "" Then _
						$vs &= ($vs = "" ? "" : ", ") & $db.Item("P|" & $ids[$i])
				If $f[3] = "" Then $vid &= ($vid = "" ? "" : ", ") & $ids[$i]
			Next
			If UBound($ids) > 1 Then $mehrdeutig += 1
			$ein = (UBound($ids) = 1 And $vs & $vid <> "") ? "j" : ""
			If $sofort And $ein = "j" Then
				$geb = $vs
				$id = $vid
			EndIf
		EndIf
		; eintragen: zurueck in eine Zeile dieses Patienten (damit ist er markiert), oeffnen, eintragen, danach in die
		; erste Zeile des naechsten
		If $geb <> "" Or $id <> "" Then
			; Pfeil hoch so oft, wie der Patient Zeilen hat (am Ende der Liste eine weniger): in seine erste Zeile
			$n = $listeEnde ? $zeilen - 1 : $zeilen
			If $n > 0 Then Send("{UP " & $n & "}")
			Sleep(200)
			$warum = SmartPixZellenSetzen($hListe, $f, $geb, $id)
			; kein Fehler von Smart Pix: weder Neustart noch Fehlerzaehlung
			If $warum = "schon da" Or StringInStr($warum, "in der Liste nicht gelesen") Then
				$ein = $warum
			ElseIf $warum = "" Then
				$neu += 1
				$folge = 0
				$neustartFolge = 0
				SmartPixGemerkt($f, $vorher, $geb, $id)
				$ein = "eingetragen"
			Else
				SmartPixLog("Patient " & $nr & ": " & $warum)
				$folge += 1
				; scheitert es mehrmals hintereinander, Smart Pix neu starten und diesen Patienten noch einmal
				If $folge >= 3 Then
					$neustartFolge += 1
					If $neustartFolge > $neustarts Then
						$ende = "abgebrochen, " & $folge & " Patienten hintereinander nicht eingetragen, auch nach " & $neustarts & _
								" Neustarts (" & $warum & ")"
						ExitLoop
					EndIf
					$folge = 0
					$neugestartet += 1
					$hListe = SmartPixNeustart()
					If Not $hListe Then
						$ende = "abgebrochen, Smart Pix laesst sich nicht neu starten"
						ExitLoop
					EndIf
					If Not SmartPixZellenFinden($hListe, $f, $sp) Then
						$ende = "abgebrochen, nach dem Neustart von Smart Pix Patient " & $nr & " nicht wiedergefunden"
						ExitLoop
					EndIf
					$nr -= 1
					$gelesen = False
					$listeEnde = False
					ContinueLoop
				EndIf
				$fehler += 1
				$ein = "Fehler"
			EndIf
			; nach dem Speichern sortiert Smart Pix die Liste womoeglich neu (geaenderter Vorname bzw. Geburtsdatum),
			; der gelesene naechste ist dann ein anderer: hinter dem eben bearbeiteten weitermachen
			If Not $listeEnde And Not SmartPixZellenZurueck($hListe, $zurueck, $f, $r, $sp) Then
				; zuletzt (Smart Pix nach dem Speichern womoeglich noch traege) nach einer Pause beide noch einmal
				If SmartPixZellenFinden($hListe, $f, $sp) Then
					SmartPixLog("weiter hinter Patient " & $nr)
					$erledigt = True
				ElseIf SmartPixPause(10000) And SmartPixZellenFinden($hListe, $r, $sp) Then
					SmartPixLog("weiter beim naechsten")
				ElseIf SmartPixZellenFinden($hListe, $f, $sp) Then
					SmartPixLog("weiter hinter Patient " & $nr)
					$erledigt = True
				Else
					; zuletzt Smart Pix neu starten (Zwischenablage bzw. Fokus der Tabelle verloren)
					Local $hNeu = SmartPixNeustart()
					If $hNeu Then
						$hListe = $hNeu
						$neugestartet += 1
					EndIf
					If $hNeu And SmartPixZellenFinden($hListe, $r, $sp) Then
						SmartPixLog("nach dem Neustart weiter beim naechsten")
					ElseIf $hNeu And SmartPixZellenFinden($hListe, $f, $sp) Then
						SmartPixLog("nach dem Neustart weiter hinter Patient " & $nr)
						$erledigt = True
					Else
						$ende = "abgebrochen, nach dem Eintragen weder den naechsten noch diesen Patienten wiedergefunden"
						SmartPixZeilenSchreiben($h, $h2, $nr, $f, $la, $imMO, $inQu, $vs, $vid, $ein, $grund, $ids, $eintragen, $geb, $id)
						ExitLoop
					EndIf
				EndIf
				$gelesen = False
			EndIf
		EndIf
		SmartPixZeilenSchreiben($h, $h2, $nr, $f, $la, $imMO, $inQu, $vs, $vid, $ein, $grund, $ids, $eintragen, $geb, $id)
		; erreichter Stand, fuer das Weitermachen beim naechsten Mal
		IniWrite($stand, "Stand", "Art", $art)
		IniWrite($stand, "Stand", "Nr", $nr)
		IniWrite($stand, "Stand", "Weiter", 0)
		For $i = 0 To 3
			IniWrite($stand, "Stand", "F" & $i, $f[$i])
		Next
		IniWrite($stand, "Stand", "Zeit", @MDAY & "." & @MON & "." & @YEAR & " " & @HOUR & ":" & @MIN)
		If $listeEnde Then ExitLoop
		If $max > 0 And $nr - $nr0 >= $max Then
			$ende = "nach [SmartPixListe] Max=" & $max
			ExitLoop
		EndIf
		If Mod($nr, 10) = 0 Then ToolTip("Smart Pix-Liste: " & $nr & " Patienten, " & Round(TimerDiff($t0) / 60000) & _
				" min (Esc = Abbruch)", @DesktopWidth - 330, 0, "MOReiter")
	WEnd
	FileClose($h)
	If $h2 <> -1 Then FileClose($h2)
	ClipPut($alt)
	ToolTip("")
	; ganz durch: beim naechsten Mal wieder von vorn
	If $ende = "Ende der Liste" Then FileDelete($stand)
	SmartPixLog("Ende bei Patient " & $nr & ": " & $ende)
	$gSpLog = ""
	MsgBox(64 + 262144, "MOReiter: Smart Pix-Patientenliste", (($nr0 > 0 Or $abMarkiert) ? "ab dem " & ($nr0 + 1) & ". bis zum " : "") & _
			$nr & (($nr0 > 0 Or $abMarkiert) ? "." : "") & " Patienten, " & $ende & ", " & Round(TimerDiff($t0) / 60000) & " min" & _
			(($neugestartet = 0) ? "" : ", " & $neugestartet & " Neustarts von Smart Pix") & _
			@CRLF & ($eintragen ? $neu & " Patienten ergaenzt, " & $fehler & " Fehler" : $fehlt & _
			" weder in Medical Office noch in quelle, " & $mehrdeutig & " mehrdeutig (uebergangen), " & $ohneDatei & _
			" ohne bekanntes letztes Auslesen (ohne diese Pruefung)" & ($sofort ? ", " & $neu & _
			" Patienten ergaenzt, " & $fehler & " Fehler" : "")) & @CRLF & @CRLF & $ziel & _
			($eintragen ? "" : @CRLF & $pruefen))
	Return True
EndFunc

; die Zeilen eines Patienten in die CSV-Dateien (beim Eintragen nur die eingetragenen bzw. gescheiterten)
Func SmartPixZeilenSchreiben($h, $h2, $nr, ByRef $f, $la, $imMO, $inQu, $vs, $vid, $ein, $grund, ByRef $ids, $eintragen, $geb, $id)
	If $eintragen Then
		If $ein <> "" Then SmartPixZeile($h, $nr, $f, "", "", "", $geb, $id, $ein)
		Return
	EndIf
	$la = ($la = "") ? "" : StringRight($la, 2) & "." & StringMid($la, 5, 2) & "." & StringLeft($la, 4)
	SmartPixZeile($h, $nr, $f, $la, $imMO, $inQu, $vs, $vid, $ein)
	If UBound($ids) > 1 Then $grund = "mehrere passende: " & SmartPixListeText($ids)
	If $grund <> "" Then SmartPixZeile($h2, $nr, $f, $la, $imMO, $inQu, $vs, $vid, $ein & ";" & $grund)
EndFunc

; True, wenn das Feld $a den Wert $v enthaelt
Func SmartPixHat(ByRef $a, $v)
	For $i = 0 To UBound($a) - 1
		If $a[$i] = $v Then Return True
	Next
	Return False
EndFunc

; moegliche Geburtsdaten TT.MM.JJJJ zu einem so in Smart Pix eingetragenen: "" bleibt "", T.M. wird aufgefuellt,
; ein zweistelliges Jahr wird 19.. und/oder 20.. (nicht in der Zukunft, hoechstens [SmartPixListe] HoechstAlter=
; Jahre alt, Vorgabe 125); Unlesbares bleibt wie es ist
Func SmartPixGebVarianten($g)
	Local $m = StringRegExp($g, $gSpGebMuster, 1), $erg[1] = [$g]
	If @error Then Return $erg
	Local $tm = StringRight("0" & $m[0], 2) & "." & StringRight("0" & $m[1], 2) & "."
	If StringLen($m[2]) = 4 Then
		$erg[0] = $tm & $m[2]
		Return $erg
	EndIf
	Local $min = Int(@YEAR) - Int(Einst("SmartPixListe", "HoechstAlter", "125")), $j, $n = 0
	ReDim $erg[2]
	For $jh = 1900 To 2000 Step 100
		$j = $jh + Int($m[2])
		If $j > Int(@YEAR) Or $j < $min Then ContinueLoop
		$erg[$n] = $tm & $j
		$n += 1
	Next
	If $n = 0 Then
		$erg[0] = $g
		$n = 1
	EndIf
	ReDim $erg[$n]
	Return $erg
EndFunc

; Spalten der Liste fuer Nachname, Vorname, Geburtsdatum, Patienten-ID und Letztes Auslesen ([SmartPixListe]
; Spalten=, ab 0 gezaehlt, aufsteigend)
Func SmartPixSpalten()
	Local $s = StringSplit(StringStripWS(Einst("SmartPixListe", "Spalten", "0,1,2,3,6"), 8), ",", 2), $sp[5]
	If UBound($s) <> 5 Then Return SetError(1, 0, 0)
	For $i = 0 To 4
		If Not StringIsDigit($s[$i]) Then Return SetError(1, 0, 0)
		$sp[$i] = Int($s[$i])
		If $i > 0 And $sp[$i] <= $sp[$i - 1] Then Return SetError(1, 0, 0)
	Next
	Return $sp
EndFunc

; Inhalt der Zelle mit dem Zellcursor (Strg+C), "" wenn leer: vorher steht ein Merkzeichen in der Zwischenablage;
; eine leere Zelle ersetzt es sofort durch nichts, bleibt es [SmartPixListe] Kopieren= ms (Vorgabe 300) stehen,
; ging das Strg+C verloren: noch bis zu zweimal, dann @error = 1; ist die Zwischenablage gerade nicht zugaenglich
; (von einem anderen Programm geoeffnet), zaehlt das nicht als leere Zelle: warten, sonst @error = 2
Func SmartPixZelle()
	Local $merk = "<MOReiter " & Random(100000, 999999, 1) & ">", $ms = Int(Einst("SmartPixListe", "Kopieren", "300")), $s, $e, $t
	For $v = 1 To 10
		If ClipPut($merk) And ClipGet() == $merk Then ExitLoop
		If $v = 10 Then
			SmartPixLog("Zwischenablage nicht zugaenglich")
			Return SetError(2, 0, "")
		EndIf
		Sleep(300)
	Next
	For $n = 1 To 3
		Send("^c")
		$t = TimerInit()
		Do
			Sleep(10)
			$s = ClipGet()
			$e = @error
			; @extended 1 = Zwischenablage leer, 2 = kein Text
			If $e < 3 And $s <> $merk Then Return SetExtended($e, StringStripWS($s, 3))
		Until TimerDiff($t) > $ms * $n
	Next
	; @extended: 0 = Merkzeichen blieb (Strg+C kam nicht an), 3/4 = Zwischenablage nicht lesbar
	Return SetError(1, $e, "")
EndFunc

; eine Zeile der Liste lesen; der Zellcursor steht vorher und nachher in der ersten Spalte. $r[0..3] Nachname,
; Vorname, Geburtsdatum, Patienten-ID (nur in der ersten Zeile eines Patienten), $r[4] Letztes Auslesen (bei
; mehreren Geraeten womoeglich mehrere Daten in einer Zelle); False, wenn ein Datum nicht wie eines aussieht
; (Spalten verschoben?), dann steht die Zelle unkenntlich gemacht im Protokoll
Func SmartPixReiheLesen(ByRef $r, ByRef $sp)
	If Not SmartPixListeVorn() Then Return False
	Local $c, $falsch, $ohneGeraet = 0, $zp = Int(Einst("SmartPixListe", "ZellePause", "50")), $zleer = Int(Einst("SmartPixListe", "LeerPause", "250"))
	; ging ein Strg+C oder eine Pfeiltaste verloren (Datum, wo keins sein kann; meist beim Rollen der Liste), die
	; Zeile noch zweimal, vorher sicher in die erste Spalte; dann abbrechen (False)
	For $n = 1 To 3
		If $n > 1 Then
			Sleep(500 * $n)
			; ein zu spaet erschienener Dialog bzw. eine Warnung nimmt der Liste den Fokus
			SmartPixWarnungWeg()
			If SmartPixDialogWeg(0) Then Send("+{TAB " & (($gSpTabs > 0) ? $gSpTabs : 2) & "}")
			Send("{LEFT " & ($sp[4] + 2) & "}")
			Sleep(200)
		EndIf
		$c = 0
		$falsch = ""
		For $i = 0 To 4
			$r[$i] = ""
			If $i >= 1 And $i <= 3 And $r[0] = "" Then ContinueLoop
			If $sp[$i] > $c Then
				Send("{RIGHT " & ($sp[$i] - $c) & "}")
				Sleep($zp)
			EndIf
			$c = $sp[$i]
			$r[$i] = SmartPixZelle()
			If @error Then
				$falsch &= ", Strg+C ohne Ergebnis in Spalte " & $sp[$i]
				If $i = 4 Then $ohneGeraet += 1
			EndIf
			; Smart Pix liefert gelegentlich eine gefuellte Zelle leer: leer erst, wenn es nach einer Pause so bleibt
			If $r[$i] = "" And $falsch = "" Then
				Sleep($zleer)
				$r[$i] = SmartPixZelle()
				If @error Then $falsch &= ", Strg+C ohne Ergebnis in Spalte " & $sp[$i]
				If $r[$i] <> "" Then SmartPixLog("Spalte " & $sp[$i] & " erst beim zweiten Mal gelesen")
			EndIf
		Next
		If $c > 0 Then Send("{LEFT " & $c & "}")
		$r[4] = SmartPixHeute($r[4])
		; Geburtsdatum auch mit zweistelligem Jahr oder einstelligem Tag/Monat, mit doppeltem oder anderem Trennzeichen
		; (so eingegeben, z.B. "1..2.1960"; SmartPixGebVarianten liest es als Datum)
		If $r[2] <> "" And Not StringRegExp($r[2], $gSpGebMuster) Then $falsch &= ", Geburtsdatum unerwartet: " & _
				SmartPixMaske($r[2]) & " (Spalte " & $sp[2] & ")"
		If $r[4] <> "" And Not StringRegExp($r[4], "\d\d\.\d\d\.\d{4}") Then $falsch &= ", Letztes Auslesen unerwartet: " & _
				SmartPixMaske($r[4]) & " (Spalte " & $sp[4] & ")"
		If $falsch = "" Then Return True
		; ein Patient ganz ohne Geraet hat in den Geraetespalten keine Zelle, Strg+C kopiert dort nichts: kam das zweimal
		; als einziger Fehler, gilt das letzte Auslesen als leer
		If $ohneGeraet >= 2 And $falsch = ", Strg+C ohne Ergebnis in Spalte " & $sp[4] Then
			SmartPixLog("Spalte " & $sp[4] & " auch beim zweiten Mal ohne Ergebnis: Patient ohne Geraet")
			$r[4] = ""
			Return True
		EndIf
		SmartPixLog(StringTrimLeft($falsch, 2) & (($n < 3) ? ", Zeile noch einmal" : ""))
	Next
	Return False
EndFunc

; blieb Pfeil runter [SmartPixListe] GleichZeilen= mal in derselben Zeile, ist das nur das Ende der Liste, wenn auch
; Strg+Ende (letzte Zeile) dort hinfuehrt und es auch nach einem Neustart von Smart Pix dabei bleibt (False nach dem
; Neustart, der Aufrufer liest den Patienten noch einmal); klemmte Smart Pix bzw. ist es weg, vorher abwarten bzw. neu
; starten
Func SmartPixEndeEcht(ByRef $hListe, $vorig, ByRef $sp)
	Local $t[5], $hNeu
	SmartPixHaengtWarten()
	Sleep(3000)
	If Not WinExists("[TITLE:Patientenliste; CLASS:Qt5QWindowIcon]") Then
		SmartPixLog("Ende der Liste? Patientenliste weg, Smart Pix neu starten")
		$hNeu = SmartPixNeustart()
		If Not $hNeu Then Return True
		$hListe = $hNeu
		Return False
	EndIf
	If Not SmartPixListeVorn() Then Return True
	; Strg+Ende fuehrt in die letzte Spalte, Pos1 wirkt in Smart Pix nicht: nach links in die erste
	Send("^{END}")
	Sleep(500)
	Send("{LEFT 30}")
	Sleep(500)
	If Not SmartPixReiheLesen($t, $sp) Then
		SmartPixLog("Ende der Liste? letzte Zeile nicht lesbar")
		Return False
	EndIf
	If SmartPixReiheText($t) <> $vorig Then
		SmartPixLog("Ende der Liste nur scheinbar, die letzte Zeile ist eine andere")
		Return False
	EndIf
	; auch Strg+Ende kann zu frueh enden (die Liste womoeglich nach dem Speichern noch nicht ganz geladen): Smart
	; Pix neu starten, der Aufrufer springt den Patienten wieder an und liest weiter; endet es dann wieder hier, gilt es
	SmartPixLog("Ende der Liste? auch Strg+Ende endet hier, zur Sicherheit Smart Pix neu starten")
	$hNeu = SmartPixNeustart()
	If Not $hNeu Then Return True
	$hListe = $hNeu
	Return False
EndFunc

; Smart Pix zeigt beim letzten Auslesen "Heute" bzw. "Gestern" statt des Datums: als TT.MM.JJJJ
Func SmartPixHeute($s)
	Local $g = StringSplit(_DateAdd("D", -1, _NowCalcDate()), "/")
	$s = StringRegExpReplace($s, "(?i)\b(heute|today)\b", @MDAY & "." & @MON & "." & @YEAR)
	Return StringRegExpReplace($s, "(?i)\b(gestern|yesterday)\b", $g[3] & "." & $g[2] & "." & $g[1])
EndFunc

; Zelleninhalt fuers Protokoll ohne Patientendaten: Ziffern als 9, Buchstaben als x, Zeilenwechsel als |
Func SmartPixMaske($s)
	$s = StringRegExpReplace(StringRegExpReplace(StringRegExpReplace($s, "\R", "|"), "\d", "9"), "[^9|.,:;/() -]", "x")
	Return StringLen($s) & " Zeichen: " & StringLeft($s, 120)
EndFunc

; Zeile als Text zum Vergleich (gleiche Zeile = Pfeil runter ging nicht weiter, Ende der Liste); das Datum zaehlt nur
; in Geraetezeilen, in der ersten Zeile eines Patienten kam es gelegentlich verschieden an
Func SmartPixReiheText(ByRef $r)
	Return $r[0] & "|" & $r[1] & "|" & $r[2] & "|" & $r[3] & (($r[0] = "") ? "|" & $r[4] : "")
EndFunc

; Daten TT.MM.JJJJ der Geraete (eins je Zeile oder mehrere in einer Zelle): $la = spaetestes (JJJJMMTT), $fa =
; fruehestes (Zahl JJJJMMTT); gibt die Zahl der Daten zurueck
Func SmartPixDatumDazu($d, ByRef $la, ByRef $fa)
	Local $a = StringRegExp($d, "(\d\d)\.(\d\d)\.(\d{4})", 4), $j, $m
	If @error Then Return 0
	For $i = 0 To UBound($a) - 1
		$m = $a[$i]
		$j = $m[3] & $m[2] & $m[1]
		If $la = "" Or Int($j) > Int($la) Then $la = $j
		If $fa = 0 Or Int($j) < $fa Then $fa = Int($j)
	Next
	Return UBound($a)
EndFunc

; von einer Zeile des markierten Patienten hinauf in seine erste (die mit dem Nachnamen)
Func SmartPixZurErstenZeile()
	Local $z, $tot = 0, $art = ""
	Sleep(200)
	; nach links in die erste Spalte (Nachname; Pos1 wirkt in Smart Pix nicht): stand der Zellcursor in einer
	; anderen Spalte, etwa einer, die oft leer ist, liefe er sonst durch die ganze Liste hinauf
	Send("{LEFT 30}")
	Sleep(300)
	For $i = 1 To 60
		$z = SmartPixZelle()
		If @error Then
			; kopiert Strg+C gar nichts mehr, nicht durch die ganze Liste hinauf
			$tot += 1
			If $tot >= 5 Then
				SmartPixLog("markierter Patient: Strg+C kopiert nichts (" & ((@extended = 0) ? "Zwischenablage unveraendert" : _
						"Zwischenablage nicht lesbar") & "), Smart Pix bzw. Windows neu starten?")
				Return False
			EndIf
		Else
			If $i = 1 Then $art = (@extended = 2) ? "kein Text" : (@extended = 1) ? "Zwischenablage leer" : "leerer Text"
			$tot = 0
			If $z <> "" Then
				If $i > 1 Then SmartPixLog("markierter Patient: " & ($i - 1) & " Zeilen hinauf zu seiner ersten")
				Return True
			EndIf
		EndIf
		Send("{UP}")
		Sleep(30)
	Next
	SmartPixLog("markierter Patient: 60 Zeilen hinauf ohne Nachnamen (Strg+C: " & $art & ", aktiv: " & _
			StringLeft(WinGetTitle("[ACTIVE]"), 40) & ", Fokus: " & ControlGetFocus("[ACTIVE]") & ")")
	Return False
EndFunc

; Patient $ab (Nachname, Vorname, Geburtsdatum, Patienten-ID) in der Liste suchen: Suche leeren, oben anfangen, die
; Anfangsbuchstaben tippen (springt zum ersten so beginnenden Nachnamen) und von dort die Zeilen vergleichen; True
; mit dem Zellcursor in seiner ersten Zeile, @extended = 1, wenn ihm die gemerkte Ergaenzung fehlt
Func SmartPixZellenFinden(ByRef $hListe, ByRef $ab, ByRef $sp)
	Local $anfang = StringRegExpReplace($ab[0], "\s.*$", ""), $r[5], $vorig = "", $gleich = 0, $passt, $ohne, $z, $nochmal = False, $erster = True
	If $anfang = "" Then Return False
	HinweisStehend("Smart Pix-Liste: suche " & $ab[1] & " " & $ab[0] & " ...")
	SmartPixLog("suche " & SmartPixKurz($ab))
	; die Anfangsbuchstaben muessen in die Tabelle gehen, nicht ins Suchfeld (das filterte die Liste): vorher pruefen,
	; dass Strg+C eine Zelle liefert, sonst noch einmal von oben
	Local $ok = False, $ze, $zx, $hNeu
	For $v = 1 To 4
		; kopiert Strg+C gar nichts mehr (Smart Pix beschaeftigt, Sanduhr), Smart Pix einmal neu starten
		If $v = 4 Then
			; Zwischenablage nicht lesbar: kein Neustart; ohne Wirkung bzw. leer (die erste Zeile hat immer einen Nachnamen)
			If $ze <> 0 And $zx <> 0 Then ExitLoop
			SmartPixLog("suche: Strg+C " & (($ze = 0) ? "liefert nur Leeres" : "ohne Wirkung") & ", Smart Pix neu starten")
			$hNeu = SmartPixNeustart()
			If Not $hNeu Then Return False
			$hListe = $hNeu
		EndIf
		If Not SmartPixListeOben($hListe) Then Return False
		$z = SmartPixZelle()
		$ze = @error
		$zx = @extended
		If Not $ze And $z <> "" Then
			$ok = True
			ExitLoop
		EndIf
		SmartPixLog("suche: Tabelle hat den Fokus nicht" & (($ze = 0) ? " (leere Zelle)" : ($zx = 0) ? _
				" (Strg+C ohne Wirkung)" : " (Zwischenablage nicht lesbar)"))
		Sleep(2000)
	Next
	If Not $ok Or Not SmartPixListeVorn() Then Return False
	Send($anfang, 1)
	Sleep(1500)
	For $i = 1 To 5000
		If _IsPressed("1B") Then Return False
		If Not SmartPixReiheLesen($r, $sp) Then
			SmartPixLog("suche: Zelle nicht lesbar")
			Return False
		EndIf
		SmartPixLog("suche: " & ($erster ? "gesprungen nach " : "dann ") & SmartPixKurz($r))
		If $r[0] <> "" Then
			If StringLeft(StringLower($r[0]), StringLen($anfang)) <> StringLower($anfang) Then
				; der Sprung per Anfangsbuchstaben klappte nicht: einmal noch tippen
				If $erster And Not $nochmal Then
					$nochmal = True
					Sleep(1000)
					If Not SmartPixListeVorn() Then Return False
					Send($anfang, 1)
					Sleep(1500)
					ContinueLoop
				EndIf
				SmartPixLog("suche: hinter den so beginnenden (" & SmartPixKurz($r) & ")")
				ExitLoop
			EndIf
			$passt = SmartPixPasst($r, $ab)
			$ohne = @extended
			If $passt Then
				ToolTip("")
				SmartPixLog($ohne ? "gefunden, aber ohne die eingetragenen Werte (nicht gespeichert): noch einmal" : "gefunden")
				Return SetExtended($ohne, True)
			EndIf
		EndIf
		If SmartPixReiheText($r) = $vorig Then
			$gleich += 1
			If $gleich >= 10 Then ExitLoop
		Else
			$gleich = 0
		EndIf
		$vorig = SmartPixReiheText($r)
		$erster = False
		Send("{DOWN}")
		Sleep(30)
	Next
	ToolTip("")
	SmartPixLog("suche: nicht gefunden")
	Return False
EndFunc

; den markierten Patienten oeffnen, pruefen, dass der Dialog $f zeigt, und $geb bzw. $id eintragen; "" wenn
; gespeichert, "schon da", wenn der Dialog den fehlenden Wert schon zeigt (aus der Zelle nicht kopiert), sonst der
; Grund. Ein in der Liste leer gelesenes Geburtsdatum, das der Dialog zeigt, laesst ihn aus (der Vorschlag beruhte
; dann nur auf dem Namen)
Func SmartPixZellenSetzen($hListe, ByRef $f, ByRef $geb, ByRef $id)
	Local $f2[4], $hDlg, $a, $b
	$gSmartPixWarnung = ""
	$gMeldung = ""
	$hDlg = SmartPixDialog($hListe, $f2)
	If Not $hDlg Then
		SmartPixDialogWeg(Int(Einst("SmartPix", "DialogMax", "30000")))
		Return "nicht zu oeffnen" & (($gSmartPixWarnung = "") ? "" : " (Smart Pix: " & $gSmartPixWarnung & ")")
	EndIf
	For $i = 0 To 3
		$a = StringStripWS($f[$i], 3)
		$b = StringStripWS($f2[$i], 3)
		If $a = $b Then ContinueLoop
		If $i = 2 And $a = "" Then
			SmartPixLog("Geburtsdatum im Dialog, in der Liste leer gelesen: ausgelassen")
			SmartPixDialogZu($hDlg)
			Return "Geburtsdatum in der Liste nicht gelesen"
		EndIf
		If $i = 3 And $a = "" Then
			SmartPixLog("Patienten-ID im Dialog, in der Liste leer gelesen")
			$f[3] = $b
			$id = ""
			ContinueLoop
		EndIf
		SmartPixLog("Dialog zeigt einen anderen Patienten: " & SmartPixKurz($f2))
		SmartPixDialogZu($hDlg)
		Return "Dialog zeigt einen anderen Patienten"
	Next
	If $geb = "" And $id = "" Then
		SmartPixDialogZu($hDlg)
		Return "schon da"
	EndIf
	If SmartPixSetzen($hDlg, $geb, $id, $f[1]) Then Return ""
	Return "nicht gespeichert" & (($gSmartPixWarnung = "") ? "" : " (Smart Pix: " & $gSmartPixWarnung & ")")
EndFunc

; ein (zu spaet erschienener) Dialog "Patientendaten bearbeiten" steht noch offen: verwerfen, bis 5 s darauf warten
Func SmartPixDialogWeg($ms = 5000)
	Local $t = TimerInit(), $d
	Do
		$d = SmartPixFenster("[TITLE:Patientendaten bearbeiten; CLASS:Qt5QWindowIcon]")
		If $d Then
			SmartPixLog("Dialog erschien zu spaet, verworfen")
			Return SmartPixDialogZu($d)
		EndIf
		Sleep(250)
	Until TimerDiff($t) > $ms
	Return False
EndFunc

; nach dem Dialog zurueck in die Tabelle, in die erste Zeile des naechsten Patienten ($r, schon gelesen): der Fokus
; liegt dann auf einem Knopf, mit Umschalt+Tab zurueck in die Tabelle (dort steht der Zellcursor noch beim eben
; geoeffneten Patienten $f, die Zahl der Tabs wird gemerkt) und Pfeil runter; sonst in die Markierung klicken, sonst
; suchen
Func SmartPixZellenZurueck(ByRef $hListe, $zurueck, ByRef $f, ByRef $r, ByRef $sp)
	Local $t[5], $z
	SmartPixDialogWeg(0)
	WinActivate($hListe)
	If Not WinWaitActive($hListe, "", 3) Then Return False
	Sleep(300)
	For $k = 1 To 8
		Send("+{TAB}")
		Sleep(150)
		If $gSpTabs > 0 And $k < $gSpTabs Then ContinueLoop
		$z = SmartPixZelle()
		If @error Or $z <> StringStripWS($f[0], 3) Then ContinueLoop
		If $gSpTabs <> $k Then SmartPixLog("Tabelle nach " & $k & "x Umschalt+Tab")
		$gSpTabs = $k
		Send("{DOWN}")
		Sleep(200)
		If SmartPixReiheLesen($t, $sp) And $t[0] = $r[0] And $t[1] = $r[1] And $t[2] = $r[2] And $t[3] = $r[3] Then Return True
		SmartPixLog("nach Umschalt+Tab in einer anderen Zeile: " & SmartPixKurz($t))
		ExitLoop
	Next
	If SmartPixWeiter($hListe, $zurueck) Then
		Sleep(200)
		If SmartPixReiheLesen($t, $sp) And $t[0] = $r[0] And $t[1] = $r[1] And $t[2] = $r[2] And $t[3] = $r[3] Then Return True
		SmartPixLog("nach dem Dialog in einer anderen Zeile: " & SmartPixKurz($t))
	EndIf
	Return SmartPixZellenFinden($hListe, $r, $sp)
EndFunc

; zum naechsten Patienten der Liste: ohne [SmartPixListe] ZurTabelle= wird die dunkle Unterkante der Markierung
; (alle Zeilen des markierten Patienten) in der Spalte Nachname gesucht, knapp darueber in dessen letzte Zeile
; geklickt (damit hat die Tabelle den Fokus) und Pfeil runter gedrueckt; sonst erst die Tasten aus ZurTabelle=
; ganze Liste: Suche leeren, eine Zeile anklicken (damit die Tabelle den Fokus hat) und mit Strg+Pos1 nach oben
Func SmartPixListeOben($hListe)
	If Not SmartPixListeVorn() Then Return False
	If Not SmartPixKlick($hListe, Einst("SmartPix", "Suche", "357,-76"), 1) Then Return False
	If Not SmartPixListeAktiv() Then Return False
	Send("^a{DEL}")
	Sleep(Int(Einst("SmartPixListe", "ListeWarten", "5000")))
	If Not SmartPixKlick($hListe, Einst("SmartPix", "Zeile", "60,88"), 1) Then Return False
	Sleep(300)
	Send("^{HOME}")
	Sleep(500)
	Return True
EndFunc

; kopiert Strg+C ueberhaupt? Liste nach oben (Suche leeren), die erste Zeile hat immer einen Nachnamen
Func SmartPixKopiertProbe($hListe)
	If Not SmartPixListeOben($hListe) Then Return False
	Send("{LEFT 30}")
	Sleep(300)
	Local $z = SmartPixZelle()
	If @error Then
		SmartPixLog("Probe: Strg+C ohne Ergebnis in der ersten Zeile")
		Return False
	EndIf
	If $z = "" Then SmartPixLog("Probe: Strg+C liefert in der ersten Zeile " & ((@extended = 1) ? "eine leere Zwischenablage" : "leeren Text"))
	Return $z <> ""
EndFunc

; Strg+C lieferte eine leere Zelle, wo ein Nachname stehen muss: kopiert es auch oben nichts, Smart Pix neu starten
; und noch einmal pruefen; "" = kopiert (die Liste steht dann oben), sonst der Grund des Abbruchs
Func SmartPixKopierenRetten(ByRef $hListe)
	If SmartPixKopiertProbe($hListe) Then
		SmartPixLog("Probe: Strg+C kopiert, weiter")
		Return ""
	EndIf
	SmartPixLog("Strg+C liefert nur Leeres, Smart Pix neu starten")
	Local $hNeu = SmartPixNeustart()
	If Not $hNeu Then Return "Smart Pix laesst sich nicht neu starten"
	$hListe = $hNeu
	If SmartPixKopiertProbe($hListe) Then
		SmartPixLog("nach dem Neustart kopiert Strg+C wieder")
		Return ""
	EndIf
	Return "Strg+C liefert auch nach dem Neustart von Smart Pix nur leere Zellen, Windows neu starten"
EndFunc

; Smart Pix beenden (nur das Programm selbst, nicht das Connection Framework) und mit der Patientenliste neu starten;
; SmartPixListeOeffnen raeumt vor dem Start die Sperren dieses PCs auf. Handle der Liste oder 0
Func SmartPixNeustart()
	SmartPixLog("Neustart von Smart Pix")
	HinweisStehend("Smart Pix wird neu gestartet (Sperren in palock.xml) ...")
	Local $pl = ProcessList(SmartPixExe())
	For $i = 1 To $pl[0][0]
		ProcessClose($pl[$i][1])
		ProcessWaitClose($pl[$i][1], 10)
	Next
	Sleep(1000)
	Return SmartPixListeOeffnen()
EndFunc

; Sperrdatei von Smart Pix: palock.xml neben palist.xml ([SmartPixListe] Palist=)
Func SmartPixSperrDatei()
	Local $p = Einst("SmartPixListe", "Palist", "P:\Datenbanken\AccuChek\Diaries\palist.xml")
	Return StringLeft($p, StringInStr($p, "\", 0, -1)) & "palock.xml"
EndFunc

; so steht dieser PC in palock.xml (User="PC/Benutzer")
Func SmartPixIch()
	Return @ComputerName & "/" & @UserName
EndFunc

; Sperren laut palock.xml: Rueckgabe die anderer PCs als Text ("" = keine), @extended = LockCount der eigenen
; Listensperre (0 = keine)
Func SmartPixSperren()
	Local $t = FileRead(SmartPixSperrDatei()), $eigen = 0, $fremd = "", $u, $c
	Local $m = StringRegExp($t, '<PATIENT(?:LIST)?LOCK\b[^>]*>', 3)
	If @error Then Return SetExtended(0, "")
	For $e In $m
		$u = StringRegExp($e, 'User="([^"]*)"', 1)
		If @error Then ContinueLoop
		$c = StringRegExp($e, 'LockCount="(\d+)"', 1)
		If StringLower($u[0]) = StringLower(SmartPixIch()) Then
			If StringInStr($e, "PATIENTLISTLOCK") And IsArray($c) Then $eigen = Int($c[0])
		Else
			$fremd &= ", " & $u[0] & (StringInStr($e, "PATIENTLISTLOCK") ? " (Liste)" : " (Patient)")
		EndIf
	Next
	Return SetExtended($eigen, StringTrimLeft($fremd, 2))
EndFunc

; entfernt die Sperren dieses PCs aus palock.xml, aber nur, wenn Smart Pix hier nicht laeuft: hart beendet gibt es
; sie nicht frei und zaehlt sie beim naechsten Start weiter (LockCount 2, 3 ...), dann scheitert jedes Speichern
; ("Kein Schreibzugriff"); Sperren anderer PCs bleiben
Func SmartPixSperrenAufraeumen()
	If ProcessExists(SmartPixExe()) Then Return False
	Local $datei = SmartPixSperrDatei(), $t = FileRead($datei)
	If @error Then Return False
	Local $ich = StringRegExpReplace(SmartPixIch(), "([\\^$.|?*+()\[\]{}])", "\\$1")
	Local $neu = StringRegExpReplace($t, '(?i)[ \t]*<PATIENT(?:LIST)?LOCK\b[^>]*\bUser="' & $ich & '"[^>]*/>\r?\n?', "")
	If $neu == $t Then Return True
	$neu = StringRegExpReplace($neu, '<PATIENTLOCKS>\s*</PATIENTLOCKS>', '<PATIENTLOCKS/>')
	; 2 = ueberschreiben, 256 = UTF-8 ohne BOM wie bei Smart Pix
	Local $h = FileOpen($datei, 2 + 256)
	If $h = -1 Then Return False
	FileWrite($h, $neu)
	FileClose($h)
	Return True
EndFunc

; nach Strg+Pos1 zum Patienten $ab (Nachname, Vorname, Geburtsdatum, Patienten-ID wie gelesen) springen und auf den
; naechsten stellen: das Tippen des Nachnamens (bis zum ersten Leerzeichen, das waehlt sonst die Zeile) springt in der
; Tabelle zum ersten so beginnenden; von dort mit SmartPixWeiter weiter, bis alle vier Felder passen, solange der
; Nachname noch so beginnt. False, wenn nicht gefunden
Func SmartPixAnspringen($hListe, ByRef $ab, $zurueck)
	Local $anfang = StringRegExpReplace($ab[0], "\s.*$", ""), $f[4], $h, $passt, $ohne
	$gSpNochmal = False
	If $anfang = "" Then Return False
	HinweisStehend("Smart Pix-Liste: suche " & $ab[1] & " " & $ab[0] & " ...")
	SmartPixLog("suche " & SmartPixKurz($ab))
	Send($anfang, 1)
	Sleep(1500)
	For $i = 1 To 500
		If _IsPressed("1B") Then Return False
		; "Kein Schreibzugriff" beim Oeffnen ist meist voruebergehend: bis zu dreimal versuchen
		For $j = 1 To 3
			$h = SmartPixDialog($hListe, $f)
			If $h Then ExitLoop
			Sleep(2000 * $j)
			SmartPixInfoWeg()
			SmartPixWarnungWeg()
		Next
		If Not $h Then
			SmartPixLog("suche: Oeffnen gescheitert")
			Return False
		EndIf
		SmartPixDialogZu($h)
		$passt = SmartPixPasst($f, $ab)
		$ohne = @extended
		If $passt Then
			ToolTip("")
			; die gemerkte Ergaenzung ist in Smart Pix nicht angekommen: auf ihm stehenbleiben, er kommt noch einmal dran
			If $ohne Then
				SmartPixLog("gefunden, aber ohne die eingetragenen Werte (nicht gespeichert): noch einmal")
				$gSpNochmal = True
				Return True
			EndIf
			SmartPixLog("gefunden")
			Return SmartPixWeiter($hListe, $zurueck)
		EndIf
		; das Springen hat nicht geklappt bzw. schon an allen so beginnenden vorbei
		If StringLeft(StringLower($f[0]), StringLen($anfang)) <> StringLower($anfang) Then
			SmartPixLog("suche: an allen so beginnenden vorbei, nicht gefunden")
			Return False
		EndIf
		If Not SmartPixWeiter($hListe, $zurueck) Then Return False
		Sleep(Int(Einst("SmartPixListe", "Pause", "200")))
	Next
	Return False
EndFunc

; nach dem Eintragen gilt der Patient mit den neuen Werten (Wiederfinden nach einem Neustart, Stand, gleiche Daten
; bei weiteren Geraeten); $vs, $vid: eingetragenes Geburtsdatum bzw. Patienten-ID ("" = unveraendert)
Func SmartPixGemerkt(ByRef $f, ByRef $vorher, $vs, $vid)
	If $vs <> "" Then $f[2] = $vs
	If $vid <> "" Then $f[3] = $vid
	$vorher = $f[0] & "|" & $f[1] & "|" & $f[2] & "|" & $f[3]
EndFunc

; gelesener Patient $f = gemerkter $ab? Leerzeichen am Rand zaehlen nicht (beim Speichern womoeglich an den Vornamen
; angehaengt), ein gemerkt leeres Geburtsdatum bzw. leere Patienten-ID passt auf jeden Wert (inzwischen ergaenzt);
; ist es in Smart Pix leer, gemerkt aber nicht (Ergaenzung nicht gespeichert), passt es auch, mit @extended = 1
Func SmartPixPasst(ByRef $f, ByRef $ab)
	Local $a, $b, $verloren = 0
	For $i = 0 To 3
		$a = StringStripWS($ab[$i], 3)
		$b = StringStripWS($f[$i], 3)
		If $a = $b Or ($i >= 2 And $a = "") Then ContinueLoop
		If $i >= 2 And $b = "" Then
			$verloren = 1
			ContinueLoop
		EndIf
		Return False
	Next
	Return SetExtended($verloren, True)
EndFunc

; nach dem Wiederfinden noch $n Patienten weiter (die zuvor uebersprungenen); False, wenn es nicht weitergeht
Func SmartPixUeberspringen($hListe, $zurueck, $n)
	For $i = 1 To $n
		Sleep(Int(Einst("SmartPixListe", "Pause", "200")))
		If Not SmartPixWeiter($hListe, $zurueck) Then Return False
	Next
	Return True
EndFunc

Func SmartPixWeiter($hListe, $zurueck, $runter = True)
	If $zurueck <> "" Then
		Send($zurueck)
		Sleep(200)
		If $runter Then Send("{DOWN}")
		Return True
	EndIf
	Local $z = SmartPixPunkt($hListe, Einst("SmartPix", "Zeile", "60,88"))
	If @error Then Return False
	Local $unten = SmartPixPunkt($hListe, "0,-125"), $x = $z[0] + Int(Einst("SmartPixListe", "KanteX", "40"))
	Local $farbe = Int(Einst("SmartPixListe", "Kante", "0x0DA69E")), $p, $ok = False
	Opt("PixelCoordMode", 1)
	; von unten nach oben, damit die untere Kante gefunden wird; Qt zeichnet nach dem Dialog womoeglich erst spaeter
	For $i = 1 To 5
		Sleep(200)
		$p = PixelSearch($x, $unten[1], $x, $z[1] - 14, $farbe, 0x20)
		If Not @error Then
			$ok = True
			ExitLoop
		EndIf
	Next
	If Not $ok Then
		SmartPixKanteDiagnose($x, $z[1] - 14, $unten[1])
		Return False
	EndIf
	; folgt unter der gefundenen Kante noch Markierung (tuerkis getoent), ist es die Oberkante eines Patienten, der
	; unten aus dem Bild ragt: dann in die unterste sichtbare Zeile klicken
	Local $y = $p[1] - 8, $c
	If $p[1] + 4 < $unten[1] Then
		$c = PixelGetColor($x, $p[1] + 4)
		If BitAND(BitShift($c, 8), 0xFF) - BitShift($c, 16) > 8 Then $y = $unten[1] - 6
	EndIf
	Local $alt = MouseGetPos()
	Opt("MouseCoordMode", 1)
	MouseClick("left", $x, $y, 1, 0)
	MouseMove($alt[0], $alt[1], 0)
	Sleep(200)
	If $runter Then Send("{DOWN}")
	Return True
EndFunc

; Kante nicht gefunden: Farben entlang der Spalte (bei Wechsel) und ein Bild der Liste nach
; %APPDATA%\MOReiter\SmartPixKante.txt bzw. .png, zum Einstellen von Kante= und KanteX=
Func SmartPixKanteDiagnose($x, $oben, $unten)
	Local $t = "Spalte x=" & $x & ", y " & $oben & " bis " & $unten & @CRLF, $vorher = -1, $c
	For $y = $oben To $unten
		$c = PixelGetColor($x, $y)
		If $c <> $vorher Then $t &= "y=" & $y & " 0x" & Hex($c, 6) & @CRLF
		$vorher = $c
	Next
	DirCreate(@AppDataDir & "\MOReiter")
	Local $h = FileOpen(@AppDataDir & "\MOReiter\SmartPixKante.txt", 2)
	FileWrite($h, $t)
	FileClose($h)
	_ScreenCapture_Capture(@AppDataDir & "\MOReiter\SmartPixKante.png", $x - 300, $oben - 40, $x + 900, $unten, False)
EndFunc

; Fehler beim Durchlauf der ganzen Liste als Fenster (ein Hinweis an der Maus wird leicht uebersehen)
Func SmartPixFehler($t)
	ToolTip("")
	MsgBox(48 + 262144, "MOReiter: Smart Pix-Patientenliste", $t)
	Return False
EndFunc

; Patientennummern durch Leerzeichen getrennt (ohne Komma, wegen der CSV-Zelle)
Func SmartPixListeText(ByRef $a)
	Local $s = ""
	For $i = 0 To UBound($a) - 1
		$s &= ($s = "" ? "" : " ") & $a[$i]
	Next
	Return $s
EndFunc

Func SmartPixZeile($h, $nr, ByRef $f, $la, $mo, $qu, $vs, $vid, $ein)
	Local $z = $nr
	For $i = 0 To 3
		$z &= ";" & StringReplace($f[$i], ";", ",")
	Next
	FileWriteLine($h, $z & ";" & $la & ";" & $mo & ";" & $qu & ";" & $vs & ";" & $vid & ";" & $ein)
EndFunc

; Vorschlaege mit Eintragen=j aus dem Probelauf: Schluessel Nr|Nachname|Vorname (wie SmartPixNorm) ->
; Geburtsdatum|Patienten-ID (je leer, wenn kein Vorschlag)
Func SmartPixVorschlaege($datei, ByRef $vorschlag)
	Local $z = FileReadToArray($datei), $s
	If @error Then Return SmartPixFehler("Smart Pix-Liste: erst den Probelauf machen (" & $datei & " fehlt)")
	For $i = 1 To UBound($z) - 1
		$s = StringSplit($z[$i], ";", 2)
		If UBound($s) < 11 Then ContinueLoop
		If StringLower(StringStripWS($s[10], 3)) <> "j" Then ContinueLoop
		If Not StringRegExp($s[8], "^(\d\d\.\d\d\.\d{4})?$") Or Not StringRegExp($s[9], "^\d*$") Or $s[8] & $s[9] = "" Then ContinueLoop
		$vorschlag.Item($s[0] & "|" & SmartPixNorm($s[1]) & "|" & SmartPixNorm($s[2])) = $s[8] & "|" & $s[9]
	Next
	If $vorschlag.Count = 0 Then Return SmartPixFehler("Smart Pix-Liste: keine Zeile mit Eintragen=j in " & $datei & " (Probelauf von vor dieser Version?)")
	Return True
EndFunc

; liest die Patienten von Medical Office ("medoff") bzw. quelle in das gemeinsame Dictionary $d (die
; Patientennummer ist in beiden dieselbe): N|nach|vor, E|nach|erster Vorname, G|nach|geb -> Patientennummern
; (durch Komma getrennt), P|nr -> Geburtsdatum, F|nr -> Beginn des ersten Behandlungsfalls (JJJJMMTT, aus
; beiden der fruehere), M|nr bzw. Q|nr -> 1 (vorhanden), Z|nr -> 1 (als verstorben mit "zzz" gefuehrt);
; bei Fehler @error und der Fehlertext
Func DBPatienten($welche, $d)
	Local $cn = DBVerbinden($welche)
	If @error Then Return SetError(1, 0, $cn)
	Local $sql, $kz
	If $welche = "medoff" Then
		$kz = "M"
		; ohne die kuenstlichen Faelle vom 1.1.2025 (FVon 49308 = Tage seit 1.1.1890, Scheintyp 0, Tarif 0)
		$sql = "SELECT p.FSurogat, p.FNachname, p.FVorname, DATE_FORMAT(p.FGeburtsdatum,'%d.%m.%Y'), " & _
				"DATE_FORMAT(DATE_ADD('1890-01-01', INTERVAL f.v DAY),'%Y%m%d') FROM patstamm p LEFT JOIN " & _
				"(SELECT FPatnr, MIN(FVon) v FROM patfall WHERE NOT (FVon=49308 AND FScheintyp=0 AND FTarif=0) " & _
				"GROUP BY FPatnr) f ON f.FPatnr=p.FSurogat"
	Else
		$kz = "Q"
		; bhfb (Beginn des Behandlungsfalls) ist bei allen Faellen befuellt, auch bei denen aus Medical Office
		$sql = "SELECT n.pat_id, n.Nachname, n.Vorname, DATE_FORMAT(n.GebDat,'%d.%m.%Y'), DATE_FORMAT(f.b,'%Y%m%d') " & _
				"FROM namen n LEFT JOIN (SELECT pat_id, MIN(bhfb) b FROM faelle GROUP BY pat_id) f ON f.pat_id=n.pat_id"
	EndIf
	$gComFehler = ""
	$cn.CommandTimeout = 300
	Local $rs = $cn.Execute($sql)
	If $gComFehler <> "" Or Not IsObj($rs) Then
		Local $t = $gComFehler
		$cn.Close
		Return SetError(1, 0, "Abfrage der Patienten in " & $welche & " fehlgeschlagen: " & $t)
	EndIf
	Local $nr, $nach, $vor, $geb, $fb
	While Not $rs.EOF
		$nr = String($rs.Fields(0).Value)
		$nach = SmartPixNorm(String($rs.Fields(1).Value))
		$vor = SmartPixNorm(String($rs.Fields(2).Value))
		$geb = String($rs.Fields(3).Value)
		$fb = String($rs.Fields(4).Value)
		SmartPixDazu($d, "N|" & $nach & "|" & $vor, $nr)
		SmartPixDazu($d, "E|" & $nach & "|" & StringRegExpReplace($vor, " .*", ""), $nr)
		If $geb <> "" Then SmartPixDazu($d, "G|" & $nach & "|" & $geb, $nr)
		If Not $d.Exists("P|" & $nr) Or $d.Item("P|" & $nr) = "" Then $d.Item("P|" & $nr) = $geb
		If StringRegExp($fb, "^\d{8}$") Then
			If Not $d.Exists("F|" & $nr) Then
				$d.Item("F|" & $nr) = $fb
			ElseIf Int($fb) < Int($d.Item("F|" & $nr)) Then
				$d.Item("F|" & $nr) = $fb
			EndIf
		EndIf
		$d.Item($kz & "|" & $nr) = 1
		If StringRegExp(String($rs.Fields(1).Value), "(?i)^[*^\s]*zzz") Then $d.Item("Z|" & $nr) = 1
		$rs.MoveNext
	WEnd
	$rs.Close
	$cn.Close
	Return True
EndFunc

; haengt $w an die Komma-Liste unter $k an, wenn noch nicht enthalten
Func SmartPixDazu($d, $k, $w)
	If Not $d.Exists($k) Then
		$d.Item($k) = $w
	ElseIf $w <> "" And Not StringInStr("," & $d.Item($k) & ",", "," & $w & ",") Then
		$d.Item($k) = ($d.Item($k) = "" ? "" : $d.Item($k) & ",") & $w
	EndIf
EndFunc

; Patientennummern unter $k, nur die mit Geburtsdatum $geb (leer = alle) und vorhanden in $kz ("M", "Q", leer = beide)
Func SmartPixIds($d, $k, $geb = "", $kz = "")
	Local $erg[0], $l
	If Not $d.Exists($k) Then Return $erg
	$l = StringSplit($d.Item($k), ",", 2)
	For $i = 0 To UBound($l) - 1
		If $l[$i] = "" Then ContinueLoop
		If $geb <> "" And $d.Item("P|" & $l[$i]) <> $geb Then ContinueLoop
		If $kz <> "" And Not $d.Exists($kz & "|" & $l[$i]) Then ContinueLoop
		ReDim $erg[UBound($erg) + 1]
		$erg[UBound($erg) - 1] = $l[$i]
	Next
	Return $erg
EndFunc

; Spalte Medical Office ($kz "M") bzw. quelle ("Q"): "ja" (Name und, falls in Smart Pix vorhanden, Geburtsdatum),
; "ja, verstorben", "ja, erster Vorname", "ja, Vorname anders" (Nachname und Geburtsdatum), "Name, Geb. ..."
; (gleicher Name, anderes Geburtsdatum: wohl jemand anderes) oder ""
Func SmartPixAbgleich($d, ByRef $f, $kz)
	Local $nach = SmartPixNorm($f[0]), $vor = SmartPixNorm($f[1]), $erst = StringRegExpReplace($vor, " .*", ""), $ids
	$ids = SmartPixIds($d, "N|" & $nach & "|" & $vor, $f[2], $kz)
	If UBound($ids) > 0 Then Return "ja" & ($d.Exists("Z|" & $ids[0]) ? ", verstorben" : "")
	$ids = SmartPixIds($d, "E|" & $nach & "|" & $erst, $f[2], $kz)
	If UBound($ids) > 0 Then Return "ja, erster Vorname"
	If $f[2] = "" Then Return ""
	$ids = SmartPixIds($d, "G|" & $nach & "|" & $f[2], "", $kz)
	If UBound($ids) > 0 Then Return "ja, Vorname anders"
	$ids = SmartPixIds($d, "N|" & $nach & "|" & $vor, "", $kz)
	If UBound($ids) = 0 Then Return ""
	Local $s = "Name, Geb."
	For $i = 0 To UBound($ids) - 1
		$s &= " " & $d.Item("P|" & $ids[$i])
	Next
	Return $s
EndFunc

; Patienten aus Medical Office und quelle, die zu diesem Smart Pix-Eintrag passen: gleicher Name (sonst gleicher
; erster Vorname) und, falls in Smart Pix vorhanden, gleiches Geburtsdatum; ohne die, deren erster
; Behandlungsfall erst nach dem letzten Auslesen $bis (JJJJMMTT, leer = ohne diese Pruefung) begann, und ohne die,
; deren erster Fall mehr als [SmartPixListe] Vorlauf= Monate (Vorgabe 3, 0 = ohne) nach dem ersten Auslesen begann;
; das erste Auslesen steht nicht in palist.xml, $frueh (JJJJMMTT, 0 = unbekannt) ist das frueheste letzte Auslesen
; der Geraete, das erste lag nicht spaeter: so wird eher zu wenig als zu viel gestrichen
Func SmartPixKandidaten($d, ByRef $f, $bis, $frueh = 0)
	Local $nach = SmartPixNorm($f[0]), $vor = SmartPixNorm($f[1]), $erg[0], $fall
	Local $monate = Int(Einst("SmartPixListe", "Vorlauf", "3")), $grenze = 0
	If $monate > 0 And Int($frueh) > 0 Then
		; JJJJMMTT plus $monate Monate (Tag bleibt, fuer den Vergleich genuegt das)
		Local $mm = Int(StringMid($frueh, 5, 2)) - 1 + $monate
		$grenze = (Int(StringLeft($frueh, 4)) + Floor($mm / 12)) * 10000 + (Mod($mm, 12) + 1) * 100 + Int(StringRight($frueh, 2))
	EndIf
	Local $ids = SmartPixIds($d, "N|" & $nach & "|" & $vor, $f[2])
	If UBound($ids) = 0 Then $ids = SmartPixIds($d, "E|" & $nach & "|" & StringRegExpReplace($vor, " .*", ""), $f[2])
	For $i = 0 To UBound($ids) - 1
		If $d.Exists("F|" & $ids[$i]) Then
			$fall = Int($d.Item("F|" & $ids[$i]))
			If $bis <> "" And $fall > Int($bis) Then ContinueLoop
			If $grenze > 0 And $fall > $grenze Then ContinueLoop
		EndIf
		ReDim $erg[UBound($erg) + 1]
		$erg[UBound($erg) - 1] = $ids[$i]
	Next
	Return $erg
EndFunc

; letztes Auslesen je Tagebuch aus palist.xml von Smart Pix (dort unverschluesselt): "{...}.dia" (klein) -> JJJJMMTT
Func SmartPixAuslesen($datei)
	Local $d = ObjCreate("Scripting.Dictionary")
	Local $t = FileRead($datei)
	If @error Then Return SetError(1, 0, $d)
	Local $teile = StringSplit($t, "<PATIENT ", 1), $dia, $daten, $max, $min, $z
	For $i = 2 To $teile[0]
		$dia = StringRegExp($teile[$i], 'DiaryFileName="([^"]+)"', 1)
		If @error Then ContinueLoop
		$daten = StringRegExp($teile[$i], 'LastUpload="(\d{4})-(\d\d)-(\d\d)"', 3)
		If @error Then ContinueLoop
		$max = 0
		$min = 99999999
		For $j = 0 To UBound($daten) - 3 Step 3
			$z = Int($daten[$j] & $daten[$j + 1] & $daten[$j + 2])
			If $z > $max Then $max = $z
			If $z > 0 And $z < $min Then $min = $z
		Next
		$d.Item(StringLower($dia[0])) = String($max)
		; frueheste letzte Auslesen der Geraete: das erste Auslesen lag nicht spaeter (SmartPixKandidaten)
		If $min < 99999999 Then $d.Item("E|" & StringLower($dia[0])) = String($min)
		; auch je interner Nummer, fuer die Zuordnung ueber die Protokolle (SmartPixProtokolle)
		$dia = StringRegExp($teile[$i], '^UID="(\d+)"', 1)
		If Not @error Then
			$d.Item("U|" & $dia[0]) = String($max)
			If $min < 99999999 Then $d.Item("V|" & $dia[0]) = String($min)
		EndIf
	Next
	Return $d
EndFunc

; Zuordnung Patient -> interne Nummer (UID in palist.xml) aus den Protokollen von Smart Pix neben palist.xml
; (Log_JJMM.AccessInterface.csv: bei jedem Oeffnen und Auslesen "-PUID 'n' -lname1 '..' -fname2 '..' -bdate '..'
; -extid '..'"), nach $d: "I|Patienten-ID", "N|Nachname|Vorname|TT.MM.JJJJ" und "M|Nachname|Vorname" (Namen wie
; SmartPixNorm) -> UID, "" bei mehreren; "?" -> JJJJMMTT des Beginns der Protokolle
Func SmartPixProtokolle($palist, $d)
	Local $verz = StringLeft($palist, StringInStr($palist, "\", 0, -1)), $such = FileFindFirstFile($verz & "Log_????.AccessInterface.csv")
	If $such = -1 Then Return
	Local $f, $t, $m, $erst = "9999", $k, $g, $z
	While 1
		$f = FileFindNextFile($such)
		If @error Then ExitLoop
		If StringMid($f, 5, 4) < $erst Then $erst = StringMid($f, 5, 4)
		$t = FileRead($verz & $f)
		$m = StringRegExp($t, "-PUID '(\d+)' -lname1 '([^']*)' -fname2 '([^']*)' -bdate '([^']*)'((?: -extid '[^']*')?)", 3)
		If @error Then ContinueLoop
		For $i = 0 To UBound($m) - 5 Step 5
			; Geburtsdatum als JJJJ-MM-TT oder TT.MM.JJJJ, sonst leer
			$z = StringRegExp($m[$i + 3], "^(\d{4})-(\d\d)-(\d\d)$", 1)
			If @error Then
				$g = StringRegExp($m[$i + 3], "^\d\d\.\d\d\.\d{4}$") ? $m[$i + 3] : ""
			Else
				$g = $z[2] & "." & $z[1] & "." & $z[0]
			EndIf
			$k = SmartPixNorm($m[$i + 1]) & "|" & SmartPixNorm($m[$i + 2])
			SmartPixUidDazu($d, "N|" & $k & "|" & $g, $m[$i])
			SmartPixUidDazu($d, "M|" & $k, $m[$i])
			; die letzte Gruppe ist immer belegt (sonst fehlte sie im Ergebnis und verschoebe die folgenden)
			$z = StringStripWS(StringRegExpReplace($m[$i + 4], "^ -extid '|'$", ""), 3)
			If $z <> "" Then SmartPixUidDazu($d, "I|" & $z, $m[$i])
		Next
	WEnd
	FileClose($such)
	If $erst <> "9999" Then $d.Item("?") = "20" & $erst & "01"
EndFunc

; Schluessel -> UID; dieselbe UID mehrfach ist gleich, eine andere macht den Schluessel mehrdeutig ("")
Func SmartPixUidDazu($d, $k, $uid)
	If Not $d.Exists($k) Then
		$d.Item($k) = $uid
	ElseIf $d.Item($k) <> $uid Then
		$d.Item($k) = ""
	EndIf
EndFunc

; letztes Auslesen (JJJJMMTT) des Patienten mit den Feldern $f ueber die Protokolle: erst ueber die Patienten-ID, dann
; Name und Geburtsdatum, dann nur den Namen; kommt der Name in den Protokollen gar nicht vor, wurde er seit deren
; Beginn nicht ausgelesen, dann gilt dieser Beginn als spaetestes Datum. "" wenn unbekannt bzw. mehrdeutig;
; @extended: fruehestes letztes Auslesen der Geraete (JJJJMMTT, 0 = unbekannt)
Func SmartPixLetztesAuslesen($puids, $ausgelesen, ByRef $f)
	If $puids.Count = 0 Then Return SetExtended(0, "")
	Local $k = SmartPixNorm($f[0]) & "|" & SmartPixNorm($f[1]), $schl[3] = ["I|" & $f[3], "N|" & $k & "|" & $f[2], "M|" & $k], $uid
	For $i = 0 To 2
		If $i = 0 And $f[3] = "" Then ContinueLoop
		If Not $puids.Exists($schl[$i]) Then ContinueLoop
		$uid = $puids.Item($schl[$i])
		If $uid = "" Then Return SetExtended(0, "")
		If $ausgelesen.Exists("U|" & $uid) Then Return SetExtended($ausgelesen.Exists("V|" & $uid) ? _
				Int($ausgelesen.Item("V|" & $uid)) : 0, $ausgelesen.Item("U|" & $uid))
		Return SetExtended(0, "")
	Next
	Return SetExtended(0, $puids.Exists("?") ? $puids.Item("?") : "")
EndFunc

; Texte der Markierungen (Tabellen patmark/markier) des Patienten in Medical Office, sortiert nach Nummer der
; Markierung; Zugangsdaten [medoff] uid=, pwd= aus der Zugang.ini von Dateilese ([Allgemein] Zugang=), Server
; wie bei Dateilese aus der Registry (MOServer, sonst MORes); bei Fehler @error und der Fehlertext
Func MOMarkierungen($nach, $vor, $geb)
	Local $d = StringSplit($geb, ".", 2)
	If UBound($d) <> 3 Then Return SetError(1, 0, "Geburtsdatum " & $geb & " unlesbar")
	Local $sql = "SELECT DISTINCT m.FText, m.FSurogat FROM patmark pm JOIN markier m ON pm.FMarkiernr=m.FSurogat" & _
			" JOIN patstamm p ON p.FSurogat=pm.FPatnr WHERE p.FNachname='" & SqlText($nach) & "' AND p.FVorname='" & _
			SqlText($vor) & "' AND DATE(p.FGeburtsdatum)=DATE(" & $d[2] & $d[1] & $d[0] & ") ORDER BY m.FSurogat"
	Local $cn = DBVerbinden("medoff")
	If @error Then Return SetError(1, 0, $cn)
	$gComFehler = ""
	Local $rs = $cn.Execute($sql), $erg[0]
	If $gComFehler <> "" Or Not IsObj($rs) Then
		Local $t = $gComFehler
		$cn.Close
		Return SetError(1, 0, "Abfrage der Markierungen fehlgeschlagen: " & $t)
	EndIf
	While Not $rs.EOF
		ReDim $erg[UBound($erg) + 1]
		$erg[UBound($erg) - 1] = StringStripWS($rs.Fields(0).Value, 3)
		$rs.MoveNext
	WEnd
	$rs.Close
	$cn.Close
	Return $erg
EndFunc

; Patientennummer (patstamm.FSurogat) in Medical Office zu Name und Geburtsdatum; bei Fehler oder nicht genau
; einem Treffer @error und der Grund
Func MOPatNr($nach, $vor, $geb)
	Local $d = StringSplit($geb, ".", 2)
	If UBound($d) <> 3 Then Return SetError(1, 0, "Geburtsdatum " & $geb & " unlesbar")
	Local $cn = DBVerbinden("medoff")
	If @error Then Return SetError(1, 0, $cn)
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT FSurogat FROM patstamm WHERE FNachname='" & SqlText($nach) & "' AND FVorname='" & _
			SqlText($vor) & "' AND DATE(FGeburtsdatum)=DATE(" & $d[2] & $d[1] & $d[0] & ")"), $nr = "", $n = 0
	If $gComFehler <> "" Or Not IsObj($rs) Then
		Local $t = $gComFehler
		$cn.Close
		Return SetError(1, 0, "Abfrage fehlgeschlagen: " & $t)
	EndIf
	While Not $rs.EOF
		$nr = String($rs.Fields(0).Value)
		$n += 1
		$rs.MoveNext
	WEnd
	$rs.Close
	$cn.Close
	If $n <> 1 Then Return SetError(1, 0, $n & " Treffer")
	Return $nr
EndFunc

; 9.11.26: Pat_id (patstamm.FSurogat) des in Medical Office geoeffneten Patienten, gelesen aus dem Titel des versteckten
; MO-Fensters "Erinnerung - [<Pat_id>] Name, Vorname, Geburtsdatum (Alter)" (Klasse TFrmErinnerung) im selben Prozess
; wie $hWnd: ohne Datenbank, ohne Tastendruck und ohne Mehrdeutigkeit bei Name und Geburtsdatum. MO aktualisiert den Titel
; bei jedem Patientenwechsel (geprueft 9.11.26). 0, wenn nicht eindeutig feststellbar (dann wie bisher ueber die Personalien)
Func MOOffenePatId($hWnd)
	Local $pidMO = WinGetProcess($hWnd)
	If $pidMO = -1 Then Return 0
	Local $l = WinList("[CLASS:TFrmErinnerung]"), $nr = 0
	For $i = 1 To $l[0][0]
		If WinGetProcess($l[$i][1]) <> $pidMO Then ContinueLoop
		Local $m = StringRegExp($l[$i][0], "\[(\d{1,9})\]", 1)
		If @error Then ContinueLoop
		If $nr = 0 Then
			$nr = Int($m[0])
		ElseIf $nr <> Int($m[0]) Then
			Return 0
		EndIf
	Next
	Return $nr
EndFunc

; 9.11.26: Nachname, Vorname und Geburtsdatum (TT.MM.JJJJ) zur Pat_id $nr aus Medical Office (patstamm); False bei Fehler
Func MOPatDatenNr($nr, ByRef $nach, ByRef $vor, ByRef $geb)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return False
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT FNachname, FVorname, DATE_FORMAT(FGeburtsdatum, '%d.%m.%Y') FROM patstamm WHERE FSurogat=" & Int($nr))
	If $gComFehler <> "" Or Not IsObj($rs) Then
		$cn.Close
		Return False
	EndIf
	Local $n = "", $v = "", $g = "", $ok = Not $rs.EOF
	If $ok Then
		$n = StringStripWS($rs.Fields(0).Value, 3)
		$v = StringStripWS($rs.Fields(1).Value, 3)
		$g = String($rs.Fields(2).Value)
	EndIf
	$rs.Close
	$cn.Close
	If Not $ok Or $n = "" Or Not StringRegExp($g, "^\d\d\.\d\d\.\d{4}$") Then Return False
	$nach = $n
	$vor = $v
	$geb = $g
	Return True
EndFunc

; 21.11.26: Strg+Alt+B, M: BMI des in Medical Office geoeffneten Patienten nach dem juengsten Gewicht, dazu die
; zugrundegelegte Groesse, das Gewicht und das Datum beider. Erste Wahl ist quelle (bis auf alte Anamnesebogen-Eintraege,
; Papieranamnesen bis ca. 2007, aus Medical Office uebertragen, aber schneller als das Einlesen der Kategorien aus
; mosystem), gelesen wie in Dateilese (ErmittleDMP): eintraege Art gew/gw/gewi..., Groesse GR bzw. GROESSE, sonst
; anamnesebogen Gewicht bzw. Groesse. Was dort fehlt (z.B. noch nicht uebertragen), aus Medical Office: ltag wie in
; BMIArten (FICdcode GEW bzw. GR gleich welcher Eintragsart, auch aus dem Laborauftrag, FEintragsart 7, und die
; Kategorien gew bzw. groe; Zahl aus FText wie "Gewicht: 97,0 kg", "97,3 kg", "Koerpergroesse: 1,7 m 1,70",
; "Groesse: 1,84 m"). Die Pat_id ist in beiden die Patientennummer von Medical Office (Dateilese: setzPid). Unplausible Werte
; (Gewicht ausserhalb 20-350 kg, Groesse ausserhalb 1,00-2,30 m) werden uebergangen, dann gilt der naechstaeltere
Func BMIAnzeigen()
	Local $hMO = WinGetHandle($MOFenster)
	If @error Then Return Meldung("Medical Office nicht gefunden")
	Local $nr = MOOffenePatId($hMO)
	If Not $nr Then
		Local $nach, $vor, $geb
		If Not PatientDaten($hMO, $nach, $vor, $geb) Then Return Meldung("BMI: kein Patient ge" & ChrW(246) & "ffnet")
		$nr = MOPatNr($nach, $vor, $geb)
		If @error Then Return Meldung("BMI: Patientennummer nicht feststellbar (" & $nr & ")")
	EndIf
	$nr = Int($nr)
	HinweisStehend("BMI von Pat. " & $nr & " wird ermittelt ...")
	; je [Wert, Datum TT.MM.JJJJ, Herkunft]
	Local $gew[3] = [0, "", ""], $gr[3] = [0, "", ""], $fehler = ""
	Local $cn = DBVerbinden("quelle")
	If @error Then
		$fehler &= @CRLF & "quelle: " & $cn
	Else
		Local $gross = "Gr" & ChrW(246) & ChrW(223) & "e"
		BMISuche($cn, "SELECT CAST(Inhalt AS CHAR), DATE_FORMAT(zeitpunkt, '%d.%m.%Y') FROM eintraege WHERE pat_id=" & $nr & _
				" AND Art RLIKE '^(gew|gw)$|^gewi' ORDER BY zeitpunkt DESC LIMIT 50", False, "quelle", $gew, $fehler)
		If $gew[0] = 0 Then BMISuche($cn, "SELECT CAST(Gewicht AS CHAR), DATE_FORMAT(AktZeit, '%d.%m.%Y') FROM anamnesebogen WHERE Pat_ID=" & $nr & _
				" AND Gewicht>0 ORDER BY AktZeit DESC LIMIT 10", False, "quelle, Anamnesebogen", $gew, $fehler)
		BMISuche($cn, "SELECT CAST(Inhalt AS CHAR), DATE_FORMAT(zeitpunkt, '%d.%m.%Y') FROM eintraege WHERE pat_id=" & $nr & _
				" AND Art IN ('GR', 'GR" & ChrW(214) & "SSE', 'GROESSE') ORDER BY zeitpunkt DESC LIMIT 50", True, "quelle", $gr, $fehler)
		If $gr[0] = 0 Then BMISuche($cn, "SELECT CAST(`" & $gross & "` AS CHAR), DATE_FORMAT(AktZeit, '%d.%m.%Y') FROM anamnesebogen WHERE Pat_ID=" & $nr & _
				" AND `" & $gross & "`>0 ORDER BY AktZeit DESC LIMIT 10", True, "quelle, Anamnesebogen", $gr, $fehler)
		$cn.Close
	EndIf
	; Medical Office nur fuer das, was in quelle fehlt (BMIArten liest beim ersten Mal die Kategorien aus mosystem, dauert)
	If $gew[0] = 0 Or $gr[0] = 0 Then
		$cn = DBVerbinden("medoff")
		If @error Then
			$fehler &= @CRLF & "Medical Office: " & $cn
		Else
			Local $mo = "Medical Office", $tag = "DATE_FORMAT(DATE('1890-01-01') + INTERVAL FDatum DAY, '%d.%m.%Y')"
			Local $sel = "SELECT CAST(FText AS CHAR), " & $tag & " FROM ltag WHERE FPatnr=" & $nr & " AND "
			Local $ord = " ORDER BY FDatum DESC, FZeit DESC, FSurogat DESC LIMIT 50"
			If $gew[0] = 0 Then BMISuche($cn, $sel & BMIArten("GEW", "gew") & $ord, False, $mo, $gew, $fehler)
			If $gr[0] = 0 Then BMISuche($cn, $sel & BMIArten("GR", "groe") & $ord, True, $mo, $gr, $fehler)
			$cn.Close
		EndIf
	EndIf
	Local $txt = "", $ms = Int(Einst("BMI", "Anzeige", $defBMIAnzeige))
	If $gew[0] > 0 And $gr[0] > 0 Then
		Local $bmi = $gew[0] / ($gr[0] / 100) ^ 2
		$txt = "BMI " & BMIKomma($bmi, 1) & " kg/m" & ChrW(178) & " (" & BMIKlasse($bmi) & ")" & @CRLF
	Else
		$txt = "BMI nicht berechenbar" & @CRLF
	EndIf
	$txt &= "Gewicht: " & (($gew[0] > 0) ? BMIKomma($gew[0], 1) & " kg vom " & $gew[1] & " (" & $gew[2] & ")" : "nicht gefunden") & @CRLF
	$txt &= "Gr" & ChrW(246) & ChrW(223) & "e: " & (($gr[0] > 0) ? BMIKomma($gr[0] / 100, 2) & " m vom " & $gr[1] & " (" & $gr[2] & ")" : "nicht gefunden")
	; Verbindungsfehler nur zeigen, wenn deswegen etwas fehlt
	If ($gew[0] = 0 Or $gr[0] = 0) And $fehler <> "" Then $txt &= @CRLF & $fehler
	ToolTip($txt, Default, Default, "MOReiter: Pat. " & $nr)
	AdlibRegister("HinweisWeg", $ms)
	Return $gew[0] > 0 And $gr[0] > 0
EndFunc

; Bedingung fuer die ltag-Zeilen eines Messwerts wie in Dateilese (doPatvonMO): Kuerzel $code in FICdcode (Messwert,
; Laborauftrag), "gew#gew" in FICdcode bzw. "gew#gew:" am Anfang von FText (nach Datenuebertragung) oder die
; Eintragsart der selbst definierten Kategorie $kat aus mosystem (TypArten; gew = Text - Gewicht, groe = Groesse)
Func BMIArten($code, $kat)
	Local $arten = TypArten($kat), $b = "(FICdcode IN ('" & $code & "', '" & $kat & "#" & $kat & "') OR FText LIKE '" & $kat & "#" & $kat & ":%'"
	If $arten <> "" Then $b &= " OR FEintragsart IN (" & StringReplace(StringTrimLeft(StringTrimRight($arten, 1), 1), "|", ",") & ")"
	Return $b & ")"
EndFunc

; erster plausibler Wert aus der Abfrage $sql (Spalten: Text mit der Zahl, Datum) nach $erg ([Wert, Datum, Herkunft]);
; $groesse: Wert in cm (unter 3 als m gelesen), sonst Gewicht in kg; Abfragefehler haengen sich an $fehler
Func BMISuche($cn, $sql, $groesse, $herkunft, ByRef $erg, ByRef $fehler)
	$gComFehler = ""
	Local $rs = $cn.Execute($sql)
	If $gComFehler <> "" Or Not IsObj($rs) Then
		$fehler &= @CRLF & $herkunft & ": Abfrage fehlgeschlagen: " & $gComFehler
		Return False
	EndIf
	Local $gefunden = False
	While Not $rs.EOF
		; in der Kategorie Gewicht steht vereinzelt ein Bauchumfang ("110 cm"), umgekehrt kein Gewicht als Groesse
		Local $t = String($rs.Fields(0).Value)
		Local $m = StringRegExp($t, "(\d{1,3}(?:[.,]\d+)?)", 1)
		If Not @error And Not StringRegExp($t, $groesse ? "(?i)\d\s*kg\b" : "(?i)\d\s*cm\b") Then
			Local $z = Number(StringReplace($m[0], ",", "."))
			If $groesse And $z > 0 And $z < 3 Then $z *= 100
			If ($groesse And $z >= 100 And $z <= 230) Or (Not $groesse And $z >= 20 And $z <= 350) Then
				$erg[0] = $z
				$erg[1] = String($rs.Fields(1).Value)
				$erg[2] = $herkunft
				$gefunden = True
				ExitLoop
			EndIf
		EndIf
		$rs.MoveNext
	WEnd
	$rs.Close
	Return $gefunden
EndFunc

; Zahl mit $stellen Nachkommastellen und Dezimalkomma
Func BMIKomma($z, $stellen)
	Return StringReplace(StringFormat("%." & $stellen & "f", $z), ".", ",")
EndFunc

; Einteilung nach WHO
Func BMIKlasse($bmi)
	If $bmi < 18.5 Then Return "Untergewicht"
	If $bmi < 25 Then Return "Normalgewicht"
	If $bmi < 30 Then Return ChrW(220) & "bergewicht"
	If $bmi < 35 Then Return "Adipositas Grad I"
	If $bmi < 40 Then Return "Adipositas Grad II"
	Return "Adipositas Grad III"
EndFunc

; ADODB-Verbindung zu "medoff" (Medical Office, Server wie bei Dateilese aus der Registry: MOServer, sonst MORes)
; oder "quelle" ([SmartPixListe] QuelleServer=, QuellePort=); Zugangsdaten [medoff] bzw. [quelle] uid=, pwd= aus
; der Zugang.ini von Dateilese ([Allgemein] Zugang=); bei Fehler @error und der Fehlertext
Func DBVerbinden($welche)
	Local $zugang = Einst("Allgemein", "Zugang", "")
	Local $uid = IniRead($zugang, $welche, "uid", ""), $pwd = IniRead($zugang, $welche, "pwd", "")
	If $welche = "quelle" Then ZentraleZugangsdaten($uid, $pwd)
	If $uid = "" Then Return SetError(1, 0, "Keine Zugangsdaten zu " & $welche & " (" & _
			(($welche = "quelle") ? Einst("Allgemein", "QuelleZugang", $defQuelleZugang) & " nicht lesbar und kein " : "") & _
			"[" & $welche & "] uid=, pwd= in " & $zugang & ")")
	Local $verb = "DRIVER={MySQL ODBC 8.0 Unicode Driver};option=0;database=" & $welche & ";uid=" & $uid & ";pwd=" & $pwd & ";port="
	Local $server[2]
	If $welche = "medoff" Then
		$verb &= Einst("Allgemein", "MOPort", "2020") & ";server="
		$server[0] = RegWertDL("MOServer", "wser")
		$server[1] = RegWertDL("MORes", "wres")
	Else
		$verb &= Einst("SmartPixListe", "QuellePort", "3306") & ";server="
		ReDim $server[1]
		$server[0] = Einst("SmartPixListe", "QuelleServer", "linux1")
	EndIf
	Local $cn = ObjCreate("ADODB.Connection"), $fehler = ""
	If Not IsObj($cn) Then Return SetError(1, 0, "ADODB nicht verfuegbar")
	For $srv In $server
		$gComFehler = ""
		$cn.ConnectionTimeout = 5
		$cn.Open($verb & $srv)
		If $gComFehler = "" And $cn.State = 1 Then Return $cn
		$fehler &= @CRLF & $srv & ": " & $gComFehler
	Next
	Return SetError(1, 0, "Keine Verbindung zur Datenbank " & $welche & ":" & $fehler)
EndFunc

; Zugangsdaten zu quelle aus der zentralen Datei wie Dateilese (LiesZentraleDatei in DBVerb.frm), damit eine Aenderung
; des Passworts nur dort noetig ist; steht dort nichts oder ist sie nicht lesbar, bleiben $uid und $pwd unveraendert
Func ZentraleZugangsdaten(ByRef $uid, ByRef $pwd)
	Local $datei = Einst("Allgemein", "QuelleZugang", $defQuelleZugang)
	If $datei = "" Then Return
	Local $u = "", $p = "", $z, $k
	For $zeile In StringSplit(StringStripCR(FileRead($datei)), @LF, 2)
		$z = StringInStr($zeile, "=")
		If $z < 2 Then ContinueLoop
		$k = StringStripWS(StringLeft($zeile, $z - 1), 3)
		If $k = "uid" And $u = "" Then $u = StringMid($zeile, $z + 1)
		If $k = "pwd" And $p = "" Then $p = StringMid($zeile, $z + 1)
	Next
	If $u = "" Or $p = "" Then Return
	$uid = $u
	$pwd = $p
EndFunc

; Wert aus HKCU\Software\GSProducts\Dateilese (Einstellungen von Dateilese), sonst $vorgabe
Func RegWertDL($wert, $vorgabe)
	Local $v = RegRead("HKCU\Software\GSProducts\Dateilese", $wert)
	If @error Or $v = "" Then Return $vorgabe
	Return $v
EndFunc

; Text fuer ein SQL-Literal in '...' (MySQL: Backslash und Hochkomma verdoppeln)
Func SqlText($t)
	Return StringReplace(StringReplace($t, "\", "\\"), "'", "''")
EndFunc

Func ComFehler($o)
	$gComFehler = StringStripWS($o.description, 3)
	If $gComFehler = "" Then $gComFehler = "COM-Fehler 0x" & Hex($o.number, 8)
EndFunc

; Stand des laufenden Programms: Aenderungszeit der exe (= Kompilierzeit, Kopieren erhaelt sie), TT.MM.JJJJ hh:mm
Func Stand()
	Local $t = FileGetTime(@AutoItExe, 0)
	If @error Then Return "?"
	Return $t[2] & "." & $t[1] & "." & $t[0] & " " & $t[3] & ":" & $t[4]
EndFunc

; Liste der eingerichteten Aufrufe fuer die Hilfe
Func AufrufeText()
	If UBound($gAufrufe) = 0 Then Return "(hier keine eingerichtet)"
	Local $t = ""
	For $i = 0 To UBound($gAufrufe) - 1
		$t &= StringFormat("%-20s", $gAufrufe[$i][0]) & AufrufBeschreibung($gAufrufe[$i][3]) & @CRLF
	Next
	Return StringTrimRight($t, 2)
EndFunc

; Beschreibung eines Befehls aus [Aufrufe] fuer die Hilfe: eingebaute Befehle und bekannte Programme in Worten,
; sonst die Befehlszeile
Func AufrufBeschreibung($b)
	Switch $b
		Case "Skripte"
			Return "Benutzerskripte in Tampermonkey laden bzw. erneuern"
		Case "SmartPix"
			Return "Accu-Chek Smart Pix: Patient in der Patientenliste w" & ChrW(228) & "hlen"
		Case "SmartPixListe"
			Return "Smart Pix-Patientenliste mit Medical Office abgleichen"
		Case "Zucker"
			Return "alle Zuckerportale nach den Markierungen"
		Case "Datum"
			Return "Karteikarte: zu einem Datum bl" & ChrW(228) & "ttern"
		Case "Typ"
			Return "Karteikarte: voriger Eintrag eines Typs (Spalte Typ)"
	EndSwitch
	If $b = "Portal:Labor" Then Return "Onlinebefunde des Labors im Firefox"
	If StringLeft($b, 7) = "Portal:" Then Return "Portal " & StringTrimLeft($b, 7) & " im Firefox"
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+plz\b") Then Return "Patientenlaufzettel " & ChrW(246) & "ffnen (ggf. erstellen)"
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+nplz\b") Then Return "Patientenlaufzettel neu erstellen"
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+ab\b") Then Return "Arztbrief erstellen"
	If StringRegExp($b, "(?i)dateilese\.exe""?\s+vonmo\b") Then Return "Einzel" & ChrW(252) & "bertrag von Medical Office nach quelle"
	If StringRegExp($b, "(?i)fcaufruf\.exe") Then Return "FreeCommander mit p: und dem Patientenordner"
	Return $b
EndFunc

; Tastentabelle fuer die Hilfe: jede Taste aus [Aufrufe] mit ihren Gegenstuecken im Patientenlaufzettel (dort
; Alt+Buchstabe bzw. bei den einzelnen Portalen Alt+Umsch+Buchstabe, s. Laufzettelneu.bas in Dateilesen), im FreeCommander
; und Explorer (6.12.26, s. FremdTaste) und in der Liste "Pathologische Laborwerte" von Dateilese (Buchstabe allein, s.
; PatListe1.frm), dazu die Tasten, die es nur an einigen dieser Stellen gibt
Func TastenTabelle()
	Local $f = "%-40s%-15s%-20s%-17s%s", $s = ChrW(8211)
	Local $t = StringFormat($f, "Aktion", "Medical Office", "Laufzettel", "FreeCmd/Explorer", "Laborliste") & @CRLF & _
			StringFormat($f, "------", "--------------", "----------", "----------------", "----------") & @CRLF
	For $i = 0 To UBound($gAufrufe) - 1
		Local $k = $gAufrufe[$i][0], $lz = $s, $b = StringRegExpReplace($k, "^.*\+", ""), $bef = $gAufrufe[$i][3]
		Local $umsch = $gAufrufe[$i][2]
		If $k = "Strg+Umsch+P" Then
			$lz = "Alt+P, Alt+Umsch+P"
		ElseIf $bef = "Zucker" Then
			$lz = "Alt+Z"
		ElseIf Not $umsch And $b = ChrW(220) Then
			$lz = "Alt+Umsch+" & ChrW(220)
		ElseIf Not $umsch And StringInStr("OAI", $b) Then
			$lz = "Alt+" & $b
		ElseIf Not $umsch And StringInStr("LDGYES", $b) Then
			$lz = "Alt+Umsch+" & $b
		EndIf
		Local $fc = $s, $art = AufrufArt($bef)
		If $art <> "" And FremdAufrufNr($gAufrufe[$i][1], $umsch Or $art = "Portal") = $i Then $fc = FremdTasteName($i)
		Local $lab = $s
		If StringRegExp($bef, "(?i)dateilese\.exe""?\s+plz\b") Then $lab = "p, Enter"
		If StringRegExp($bef, "(?i)dateilese\.exe""?\s+nplz\b") Then $lab = "Umsch+p"
		If StringRegExp($bef, "(?i)dateilese\.exe""?\s+ab\b") Then $lab = "a"
		If StringRegExp($bef, "(?i)dateilese\.exe""?\s+vonmo\b") Then $lab = ChrW(252)
		If StringRegExp($bef, "(?i)fcaufruf\.exe") Then $lab = "i"
		If $bef = "Portal:Labor" Then $lab = "o"
		Local $text = AufrufBeschreibung($bef)
		; zu lang: ohne die Klammer am Ende, sonst die kurze Bezeichnung
		If StringLen($text) > 39 Then
			Local $kl = StringInStr($text, " (", 0, -1)
			$text = ($kl > 1 And $kl <= 40) ? StringLeft($text, $kl - 1) : AufrufKurz($bef)
		EndIf
		If DoppelBar("Aufruf:" & $i) Then $text = StringRegExpReplace($text, " im Firefox$", "") & " (2x: herunterl.)"
		$t &= StringFormat($f, StringLeft($text, 39), $k, $lz, $fc, $lab) & @CRLF
	Next
	Local $nur[10][5] = [["Patient in Medical Office " & ChrW(246) & "ffnen", "Tagesliste: v", "Alt+M", "Alt+M, Alt+V", "m, v, Leertaste"], _
			["Explorer mit dem Patientenordner", "Strg+Alt+D", "Strg+Alt+D", "Strg+Alt+D", "Strg+Alt+D"], _
			["Sprungmen" & ChrW(252) & " (alle Ziele zum Patienten)", "Strg+Alt+J", "Strg+Alt+J", "Strg+Alt+J", "Strg+Alt+J"], _
			["einzelnes Zuckerportal der Markierung", $s, "Klick darauf", $s, $s], _
			["Medikationsverlauf", $s, "Alt+Umsch+M", $s, $s], _
			["Bez" & ChrW(252) & "ge / E-Mail-Adresse", $s, "Alt+B / Alt+E", $s, $s], _
			["nach oben / zur KG (Ausdruck ab dort)", $s, "Alt+T/Alt+Umsch+K", $s, $s], _
			["anwesend, Vorb., Beh.; Felder MA, Bh", $s, "Alt+W/R,V,N/.;:,H", $s, $s], _
			["Laufzettel-Listen Vorb./Beh./Fertig", $s, "Alt+1/2/3", $s, $s], _
			["alle Laufzettel; voriger Laufzettel", $s, "Alt+" & ChrW(220) & "; Alt+L", $s, $s]]
	For $i = 0 To UBound($nur) - 1
		$t &= StringFormat($f, $nur[$i][0], $nur[$i][1], $nur[$i][2], $nur[$i][3], $nur[$i][4]) & @CRLF
	Next
	; 10.12.26: Strg+M/Strg+P im Explorer zur markierten Datei mit PID (s. FremdTaste)
	If FremdStrgAufrufNr(0x50) >= 0 Then $t &= "Explorer, markierte Datei "", PID <Pat_id>,"": Strg+M Medical Office, Strg+P Laufzettel" & @CRLF
	Return StringTrimRight($t, 2)
EndFunc

; was in dieser Praxis eingerichtet ist (fuer die Hilfe, nur aus INI und Registry, also ohne Wartezeit):
; Labor ([Labor] Url=), Zucker (ein Portal ausser Labor oder Strg+Z=Zucker in [Aufrufe]), SmartPix, Portale (Labor
; oder Zucker) und Laufzettel (ein Aufruf von Dateilese oder dessen Linkschema oeffneplz:)
Func HilfeMerkmale()
	Local $m = ObjCreate("Scripting.Dictionary")
	$m.Item("Labor") = (Einst("Labor", "Url", "") <> "")
	$m.Item("Zucker") = False
	$m.Item("SmartPix") = False
	$m.Item("Laufzettel") = (RegRead("HKCU\Software\Classes\oeffneplz", "") <> "")
	For $i = 0 To UBound($gAufrufe) - 1
		Local $b = $gAufrufe[$i][3]
		If $b = "Zucker" Or (StringLeft($b, 7) = "Portal:" And $b <> "Portal:Labor") Then $m.Item("Zucker") = True
		If StringLeft($b, 8) = "SmartPix" Then $m.Item("SmartPix") = True
		If StringInStr($b, "dateilese.exe") Then $m.Item("Laufzettel") = True
	Next
	$m.Item("Portale") = ($m.Item("Labor") Or $m.Item("Zucker"))
	Return $m
EndFunc

; MOReiter.exe Praxis (Kompilieren.bat, solange es keine MOReiter-Praxis.ini gibt): fragt, was die Praxis nutzt und
; welche praxiseigenen Werte gelten, und schreibt beides in MOReiter-Praxis.ini neben der exe (die Vorgaben aus dem
; Repo bleiben unveraendert, so dass ein Update sie ersetzen kann). Abgeschaltet wird mit leeren Werten: Labor
; ([Labor] Url=, Strg+O), Zuckerportale (Url= der Portale, Strg+L/D/G/Y/E/Z), Smart Pix (Strg+S, Strg+Umsch+S),
; Patientenlaufzettel (Dateilese und FCAufruf: Strg+P, Strg+Umsch+P, Strg+A, Strg+Ue, Strg+I); Strg+Umsch+T bleibt, solange
; es ein Portal gibt. Reihenfolge nach Verbreitung; was von einem Kaestchen abhaengt, ist grau, solange es aus ist
Func PraxisEinrichten()
	; ohne Vorgaben gibt es keine Programmaufrufe und Portal-Adressen, die sich einschalten liessen (AufrufeLaden legt
	; sie aus der exe wieder an, wenn das geht)
	AufrufeLaden()
	If Not FileExists($IniVorgaben) Then Return PraxisFehlt($IniVorgaben & " fehlt und l" & ChrW(228) & "sst sich nicht anlegen. Bitte aus dem Repo " & _
			"wiederherstellen (https://github.com/libelle17/MOReiter), sonst lassen sich Labor, Zuckerportale, Smart Pix und Laufzettel nicht einschalten.")
	Local $an = PraxisStand()
	; 25 Zeilen zu 28 Pixeln ab y = 52, darunter die Knoepfe
	Local $g = GUICreate("MOReiter einrichten", 900, 818), $y = 52
	GUICtrlCreateLabel("Was nutzt die Praxis, und welche Werte gelten hier? MOReiter schreibt das nach " & $IniPraxis & _
			" (wieder aufzurufen mit ""MOReiter.exe Praxis"").", 15, 12, 870, 36)
	; Kaestchen (Name -> Control) und Eingabefelder (Name -> Control)
	Local $k = ObjCreate("Scripting.Dictionary"), $e = ObjCreate("Scripting.Dictionary")
	$k.Item("Labor") = PraxisKaestchen("Labor: das Labor stellt seine Befunde " & ChrW(252) & "ber onlinebefunde.labor-staber.de bereit (Strg+O)", 0, $y, $an.Item("Labor"))
	$e.Item("KennungLabor") = PraxisFeld("Benutzerkennung onlinebefunde (leer: wie im Firefox gespeichert)", 20, $y, Einst("Labor", "Kennung", ""))
	$k.Item("Ablage") = PraxisKaestchen("heruntergeladene PDFs (Laborbefunde, Zuckerberichte) des Patienten in einen Ordner verschieben und umbenennen", 20, $y, $an.Item("Ablage"))
	$e.Item("Ablage") = PraxisFeld("Ablageordner", 40, $y, (PraxisAblage() <> "") ? PraxisAblage() : Einst("Dokumente", "AblageGemerkt", ""))
	$k.Item("Einordnen") = PraxisKaestchen("dort weitergehend einordnen:", 40, $y, $an.Item("Einordnen"))
	$k.Item("Sicherung") = PraxisKaestchen("Sicherheitskopie aufbewahren", 60, $y, $an.Item("Sicherung"))
	$e.Item("Eingelesen") = PraxisFeld("Ordner der Sicherheitskopien (darunter je Jahr)", 80, $y, Einst("Dokumente", "Eingelesen", ""))
	$k.Item("Datenbank") = PraxisKaestchen("in die Datenbank quelle eintragen (nur mit eigener quelle-Datenbank)", 80, $y, $an.Item("Datenbank"))
	$k.Item("Patientenordner") = PraxisKaestchen("in einen Ordner je Patient verschieben (Pat_id; ohne Datenbank von Medical Office: Name, Geburtsdatum)", _
			60, $y, $an.Item("Patientenordner"))
	$e.Item("Dok") = PraxisFeld("Ordner der Patientendokumente", 80, $y, Einst("Dokumente", "Dok", ""))
	$k.Item("PdfText") = PraxisKaestchen("Berichtszeitraum mit pdftotext.exe aus dem PDF lesen (f" & ChrW(252) & "r die Dateinamen der Zuckerberichte)", 40, $y, $an.Item("PdfText"))
	$e.Item("PdfText") = PraxisFeld("Pfad f" & ChrW(252) & "r/von pdftotext.exe (Datei oder Ordner; fehlt sie, l" & ChrW(228) & "dt MOReiter sie)", 60, $y, _
			Einst("Allgemein", "PdfText", Einst("Allgemein", "PdfTextGemerkt", @ScriptDir & "\pdftotext.exe")))
	$e.Item("AddOn") = PraxisFeld("Pfad f" & ChrW(252) & "r/von Tampermonkey (.xpi-Datei oder Ordner; fehlt sie, l" & ChrW(228) & "dt MOReiter sie; leer: Internet)", 20, $y, _
			Einst("Labor", "AddOn", @ScriptDir & "\"))
	$k.Item("Zucker") = PraxisKaestchen("Zuckerwerte aus LibreView, Dexcom Clarity, Glooko, YourLoops bzw. EasyView herunterladen (Strg+L, D, G, Y, E, Z)", 0, $y, $an.Item("Zucker"))
	Local $portale[5] = ["LibreView", "Dexcom", "Glooko", "YourLoops", "EasyView"]
	; die Kennwoerter kommen aus Firefox, MOReiter speichert keine
	GUICtrlCreateLabel("Kennw" & ChrW(246) & "rter (auch f" & ChrW(252) & "rs Labor) bitte im Kennwortspeicher von Firefox hinterlegen: einmal von Hand " & _
			"anmelden und speichern lassen. MOReiter speichert keine.", 35, $y + 3, 850, 22)
	$y += 28
	For $s In $portale
		$e.Item("Kennung" & $s) = PraxisFeld("Benutzerkennung " & $s & (($s = "LibreView") ? " (n" & ChrW(246) & "tig f" & ChrW(252) & "r die automatische Anmeldung)" : _
				" (leer: die erste im Firefox gespeicherte)"), 20, $y, Einst($s, "Kennung", ""))
		If $s = "Dexcom" Then $e.Item("SpeichernAuf") = PraxisFeld("Dexcom: PCs, die den Bericht als PDF speichern (durch Komma getrennt)", _
				20, $y, Einst("Dexcom", "SpeichernAuf", ""))
	Next
	$k.Item("SmartPix") = PraxisKaestchen("Accu-Chek Smart Pix (Strg+S Patient w" & ChrW(228) & "hlen, Strg+Umsch+S Patientenliste abgleichen)", 0, $y, $an.Item("SmartPix"))
	$k.Item("Laufzettel") = PraxisKaestchen("Patientenlaufzettel, Arztbrief usw. aus Dateilese.exe, FreeCommander " & ChrW(252) & "ber FCAufruf.exe (Strg+P, A, " & ChrW(220) & ", I)", 0, $y, $an.Item("Laufzettel"))
	; Krankenblattfilter: Anwenderansicht (Reiter) und Lage der Filter-Registrierkarten-Reiter
	GUICtrlCreateLabel("Krankenblattfilter (Strg+Alt+^ 1 2 ...): Anwenderansicht Nr. (von links)", 15, $y + 3, 475, 22)
	Local $filterAnsicht = GUICtrlCreateCombo("", 495, $y, 140, 200, $CBS_DROPDOWNLIST)
	Local $ansicht = Einst("Filter", "Ansicht", $defFilterAnsicht)
	GUICtrlSetData(-1, "automatisch|1|2|3|4|5|6|7|8|9", (StringIsDigit($ansicht) And Int($ansicht) > 0) ? Int($ansicht) : "automatisch")
	GUICtrlCreateLabel("Filter-Reiter", 650, $y + 3, 90, 22)
	Local $filterLage = GUICtrlCreateCombo("", 745, $y, 140, 200, $CBS_DROPDOWNLIST)
	Local $lage = Einst("Filter", "Lage", $defFilterLage)
	GUICtrlSetData(-1, "automatisch|links|unten", ($lage = "links" Or $lage = "unten") ? $lage : "automatisch")
	$y += 28
	$k.Item("Autostart") = PraxisKaestchen("MOReiter beim Anmelden starten (Verkn" & ChrW(252) & "pfung im Autostart-Ordner, legt Einrichten.bat an; " & _
			"nicht n" & ChrW(246) & "tig, wo es ein Anmeldeskript startet)", 0, $y, $an.Item("Autostart"))
	Local $ok = GUICtrlCreateButton("OK", 680, $y + 10, 95, 30), $ab = GUICtrlCreateButton("Abbrechen", 790, $y + 10, 95, 30)
	PraxisGrau($k, $e)
	GUISetState(@SW_SHOW, $g)
	Local $erg = False
	While 1
		Local $msg = GUIGetMsg()
		Switch $msg
			Case $GUI_EVENT_CLOSE, $ab
				ExitLoop
			Case $ok
				For $n In $k.Keys
					$an.Item($n) = PraxisAn($k.Item($n))
				Next
				Local $w = ObjCreate("Scripting.Dictionary")
				For $n In $e.Keys
					$w.Item($n) = StringStripWS(GUICtrlRead($e.Item($n)), 3)
				Next
				$w.Item("FilterAnsicht") = GUICtrlRead($filterAnsicht)
				$w.Item("FilterLage") = GUICtrlRead($filterLage)
				$erg = PraxisSchreiben($an, $w)
				If $erg Then ExitLoop
			Case Else
				If $msg > 0 Then PraxisGrau($k, $e)
		EndSwitch
	WEnd
	GUIDelete($g)
	Return $erg
EndFunc

; Kaestchen in der Praxis-Abfrage (eingerueckt um $x), $y rueckt weiter
Func PraxisKaestchen($text, $x, ByRef $y, $an)
	Local $c = GUICtrlCreateCheckbox($text, 15 + $x, $y, 870 - $x, 22)
	If $an Then GUICtrlSetState($c, $GUI_CHECKED)
	$y += 28
	Return $c
EndFunc

; Beschriftung und Eingabefeld in einer Zeile
Func PraxisFeld($text, $x, ByRef $y, $wert)
	GUICtrlCreateLabel($text, 15 + $x, $y + 3, 480 - $x, 22)
	Local $c = GUICtrlCreateInput($wert, 495, $y, 390, 22)
	$y += 28
	Return $c
EndFunc

Func PraxisAn($c)
	Return BitAND(GUICtrlRead($c), $GUI_CHECKED) = $GUI_CHECKED And BitAND(GUICtrlGetState($c), $GUI_ENABLE) = $GUI_ENABLE
EndFunc

; grau, was von einem ausgeschalteten Kaestchen abhaengt (die Haken bleiben, gelten aber erst wieder mit dem Kaestchen)
Func PraxisGrau($k, $e)
	Local $portal = PraxisAn($k.Item("Labor")) Or PraxisAn($k.Item("Zucker"))
	PraxisAktiv($k.Item("Ablage"), $portal)
	Local $ablage = PraxisAn($k.Item("Ablage"))
	PraxisAktiv($e.Item("Ablage"), $ablage)
	PraxisAktiv($k.Item("Einordnen"), $ablage)
	PraxisAktiv($k.Item("PdfText"), $ablage)
	Local $einordnen = PraxisAn($k.Item("Einordnen"))
	PraxisAktiv($k.Item("Sicherung"), $einordnen)
	PraxisAktiv($k.Item("Patientenordner"), $einordnen)
	Local $sicherung = PraxisAn($k.Item("Sicherung"))
	PraxisAktiv($e.Item("Eingelesen"), $sicherung)
	PraxisAktiv($k.Item("Datenbank"), $sicherung)
	PraxisAktiv($e.Item("Dok"), PraxisAn($k.Item("Patientenordner")))
	PraxisAktiv($e.Item("PdfText"), PraxisAn($k.Item("PdfText")))
	PraxisAktiv($e.Item("AddOn"), $portal)
	Local $zucker = PraxisAn($k.Item("Zucker"))
	For $n In $e.Keys
		If (StringLeft($n, 7) = "Kennung" And $n <> "KennungLabor") Or $n = "SpeichernAuf" Then PraxisAktiv($e.Item($n), $zucker)
	Next
	PraxisAktiv($e.Item("KennungLabor"), PraxisAn($k.Item("Labor")))
EndFunc

Func PraxisAktiv($c, $an)
	If (BitAND(GUICtrlGetState($c), $GUI_ENABLE) = $GUI_ENABLE) <> $an Then GUICtrlSetState($c, $an ? $GUI_ENABLE : $GUI_DISABLE)
EndFunc

; gemeinsamer Ablageordner der Portale (der erste, der einen nennt)
Func PraxisAblage()
	Local $portale[6] = ["Labor", "LibreView", "Dexcom", "Glooko", "YourLoops", "EasyView"]
	For $s In $portale
		If Einst($s, "Ablage", "") <> "" Then Return Einst($s, "Ablage", "")
	Next
	Return ""
EndFunc

; was gerade eingeschaltet ist (Dictionary Name -> True/False), aus allen INI-Dateien zusammen
Func PraxisStand()
	Local $an = ObjCreate("Scripting.Dictionary")
	$an.Item("Labor") = (Einst("Labor", "Url", "") <> "")
	$an.Item("Zucker") = False
	$an.Item("SmartPix") = False
	$an.Item("Laufzettel") = False
	$an.Item("Einordnen") = (Einst("Dokumente", "Einordnen", "0") = "1")
	$an.Item("Sicherung") = (Einst("Dokumente", "Sicherung", "1") = "1")
	$an.Item("Datenbank") = (Einst("Dokumente", "Datenbank", "1") = "1")
	$an.Item("Patientenordner") = (Einst("Dokumente", "Patientenordner", "1") = "1")
	$an.Item("Ablage") = (PraxisAblage() <> "")
	$an.Item("PdfText") = (Einst("Allgemein", "PdfText", "") <> "")
	$an.Item("Autostart") = (Einst("Allgemein", "Autostart", "1") = "1")
	For $i = 0 To UBound($gAufrufe) - 1
		Local $gr = PraxisGruppe("Aufrufe", $gAufrufe[$i][0], $gAufrufe[$i][3])
		If $gr = "Zucker" Or $gr = "SmartPix" Or $gr = "Laufzettel" Then $an.Item($gr) = True
	Next
	If FileExists($IniPraxis) Then Return $an
	; noch keine Praxis-INI (erstes Einrichten): die Vorgaben schalten alles ein, vorgeschlagen wird aber nur, was
	; auf diesem PC da ist (Smart Pix, Dateilese bzw. FCAufruf); Labor, Zuckerportale und Einordnen waehlt man selbst
	$an.Item("Labor") = False
	$an.Item("Zucker") = False
	$an.Item("Einordnen") = False
	; die Datenbank quelle hat ausser der Praxis des Autors kaum jemand
	$an.Item("Datenbank") = False
	$an.Item("Ablage") = False
	$an.Item("PdfText") = False
	$an.Item("SmartPix") = FileExists(Einst("SmartPix", "Programm", "C:\AccuChek\SPIXSW\Accu-Chek Smart Pix Software.exe"))
	Local $lz = False
	For $i = 0 To UBound($gAufrufe) - 1
		Local $exe = StringRegExp($gAufrufe[$i][3], '^"([^"]+)"', 1)
		If Not @error And PraxisGruppe("Aufrufe", $gAufrufe[$i][0], $gAufrufe[$i][3]) = "Laufzettel" And FileExists($exe[0]) Then $lz = True
	Next
	$an.Item("Laufzettel") = $lz
	Return $an
EndFunc

; Gruppe einer INI-Zeile ($sektion, Schluessel, Wert), "" wenn sie keine hat
Func PraxisGruppe($sektion, $k, $w)
	If $sektion = "Labor" And $k = "Url" Then Return "Labor"
	If StringRegExp($sektion, "(?i)^(LibreView|Dexcom|Glooko|YourLoops|EasyView)$") And $k = "Url" Then Return "Zucker"
	Local $vk, $umsch, $tname
	If $sektion <> "Aufrufe" Or Not AufrufTaste($k, $vk, $umsch, $tname) Then Return ""
	$w = StringStripWS($w, 3)
	If $w = "Portal:Labor" Then Return "Labor"
	If $w = "Zucker" Or StringLeft($w, 7) = "Portal:" Then Return "Zucker"
	If StringLeft($w, 8) = "SmartPix" Then Return "SmartPix"
	If $w = "Skripte" Then Return "Portale"
	If StringRegExp($w, "(?i)dateilese\.exe|fcaufruf\.exe") Then Return "Laufzettel"
	Return ""
EndFunc

; schreibt die Auswahl nach MOReiter-Praxis.ini: abgeschaltete Gruppen als leere Werte, eingeschaltete ohne eigenen
; Eintrag (dann gelten die Vorgaben); praxiseigene Werte, leere werden entfernt (dann gelten die Vorgaben); fehlt
; pdftotext.exe, wird sie zuerst geholt; False (Fenster bleibt offen), wenn etwas fehlt
Func PraxisSchreiben($an, $w)
	If $an.Item("Ablage") And $w.Item("Ablage") = "" Then Return PraxisFehlt("Bitte den Ablageordner angeben.")
	If $an.Item("Sicherung") And $w.Item("Eingelesen") = "" Then Return PraxisFehlt("Bitte den Ordner der Sicherheitskopien angeben.")
	If $an.Item("Patientenordner") And $w.Item("Dok") = "" Then Return PraxisFehlt("Bitte den Ordner der Patientendokumente angeben.")
	; vorher pruefen, ob sich die Praxis-INI schreiben laesst (IniWrite scheitert sonst unbemerkt, z.B. ohne Rechte
	; auf dem Netzlaufwerk)
	Local $fh = FileOpen($IniPraxis, 1)
	If $fh = -1 Then Return PraxisNichtBeschreibbar()
	FileClose($fh)
	If $an.Item("PdfText") Then
		If $w.Item("PdfText") = "" Then Return PraxisFehlt("Bitte den Pfad f" & ChrW(252) & "r pdftotext.exe angeben.")
		If Not FileExists(PdfTextDatei($w.Item("PdfText"))) And Not PdfTextHolen(PdfTextDatei($w.Item("PdfText"))) Then Return False
	EndIf
	$an.Item("Portale") = ($an.Item("Labor") Or $an.Item("Zucker"))
	; Tampermonkey als Datei (fuer PCs ohne Internet bzw. ohne Umweg ueber addons.mozilla.org): fehlt sie, holen
	Local $xpi = XpiDatei($w.Item("AddOn"))
	If $an.Item("Portale") And $xpi <> "" And Not StringRegExp($xpi, "(?i)^https?://") And Not FileExists($xpi) Then
		ToolTip("Lade Tampermonkey ...", Default, Default, "MOReiter")
		DirCreate(StringRegExpReplace($xpi, "\\[^\\]*$", ""))
		Local $geholt = (InetGet(Einst("Labor", "AddOnQuelle", "https://addons.mozilla.org/firefox/downloads/latest/tampermonkey/latest.xpi"), _
				$xpi, 1) > 0) And FileExists($xpi)
		ToolTip("")
		If Not $geholt Then Return PraxisFehlt("Tampermonkey lie" & ChrW(223) & " sich nicht nach " & $xpi & " herunterladen. Bitte den Pfad pr" & _
				ChrW(252) & "fen oder das Feld leeren, dann installiert Firefox es aus dem Internet.")
	EndIf
	; Tasten aus den Vorgaben und der Praxis-INI (deren eigene Befehle bleiben, solange ihre Gruppe an ist)
	Local $quelle[2] = [$IniVorgaben, $IniPraxis]
	For $datei In $quelle
		Local $a = IniReadSection($datei, "Aufrufe")
		If @error Then ContinueLoop
		For $i = 1 To $a[0][0]
			Local $gr = PraxisGruppe("Aufrufe", $a[$i][0], $a[$i][1])
			If $gr = "" Then ContinueLoop
			If Not $an.Item($gr) Then
				IniWrite($IniPraxis, "Aufrufe", $a[$i][0], "")
			ElseIf IniRead($IniPraxis, "Aufrufe", $a[$i][0], Chr(1)) = "" Then
				IniDelete($IniPraxis, "Aufrufe", $a[$i][0])
			EndIf
		Next
	Next
	Local $portale[6] = ["Labor", "LibreView", "Dexcom", "Glooko", "YourLoops", "EasyView"]
	For $s In $portale
		If Not $an.Item(PraxisGruppe($s, "Url", "")) Then
			IniWrite($IniPraxis, $s, "Url", "")
		ElseIf IniRead($IniPraxis, $s, "Url", Chr(1)) = "" Then
			IniDelete($IniPraxis, $s, "Url")
		EndIf
		; ein Ablageordner fuer alle Portale
		PraxisWert($s, "Ablage", $an.Item("Ablage") ? $w.Item("Ablage") : "")
		If Not PraxisWert($s, "Kennung", $w.Item("Kennung" & $s)) Then Return PraxisNichtBeschreibbar()
	Next
	IniWrite($IniPraxis, "Dokumente", "Einordnen", ($an.Item("Ablage") And $an.Item("Einordnen") And _
			($an.Item("Sicherung") Or $an.Item("Patientenordner"))) ? "1" : "0")
	IniWrite($IniPraxis, "Allgemein", "Autostart", $an.Item("Autostart") ? "1" : "0")
	IniWrite($IniPraxis, "Dokumente", "Sicherung", $an.Item("Sicherung") ? "1" : "0")
	IniWrite($IniPraxis, "Dokumente", "Datenbank", $an.Item("Datenbank") ? "1" : "0")
	IniWrite($IniPraxis, "Dokumente", "Patientenordner", $an.Item("Patientenordner") ? "1" : "0")
	PraxisWert("Dokumente", "Eingelesen", $w.Item("Eingelesen"))
	PraxisWert("Dokumente", "Dok", $w.Item("Dok"))
	; ausgeschaltet: der Pfad gilt nicht, bleibt aber fuer das naechste Einschalten gemerkt
	PraxisWert("Dokumente", "AblageGemerkt", $an.Item("Ablage") ? "" : $w.Item("Ablage"))
	Local $pdf = ($an.Item("Ablage") And $an.Item("PdfText"))
	PraxisWert("Allgemein", "PdfText", $pdf ? $w.Item("PdfText") : "")
	PraxisWert("Allgemein", "PdfTextGemerkt", $pdf ? "" : $w.Item("PdfText"))
	; auch leer (= aus dem Internet) speichern, sonst stuende beim naechsten Mal wieder der Vorschlag im Feld
	IniWrite($IniPraxis, "Labor", "AddOn", $w.Item("AddOn"))
	PraxisWert("Dexcom", "SpeichernAuf", $w.Item("SpeichernAuf"))
	PraxisWert("Filter", "Ansicht", ($w.Item("FilterAnsicht") = "automatisch") ? "" : $w.Item("FilterAnsicht"))
	; automatisch ist die Vorgabe: kein eigener Eintrag
	PraxisWert("Filter", "Lage", ($w.Item("FilterLage") = "automatisch") ? "" : $w.Item("FilterLage"))
	If Not FileExists($IniPraxis) Then Return PraxisFehlt($IniPraxis & " nicht beschreibbar")
	MsgBox(64, "MOReiter", "Gespeichert in " & $IniPraxis & ".", 10)
	Return True
EndFunc

; Wert in die Praxis-INI schreiben, ein leerer entfernt ihn (dann gelten die Vorgaben); False, wenn das nicht ging
Func PraxisWert($s, $k, $v)
	If $v = "" Then
		IniDelete($IniPraxis, $s, $k)
		Return IniRead($IniPraxis, $s, $k, Chr(1)) = Chr(1)
	EndIf
	Return IniWrite($IniPraxis, $s, $k, $v) = 1
EndFunc

Func PraxisNichtBeschreibbar()
	Return PraxisFehlt($IniPraxis & " l" & ChrW(228) & "sst sich nicht schreiben (Rechte, schreibgesch" & ChrW(252) & "tzt?); nichts gespeichert.")
EndFunc

Func PraxisFehlt($txt)
	MsgBox(48, "MOReiter", $txt)
	Return False
EndFunc

; pdftotext.exe aus den Xpdf-Werkzeugen (xpdfreader.com, [Allgemein] PdfTextZip=) holen und nach $ziel legen; klappt das
; nicht, die Downloadseite oeffnen
Func PdfTextHolen($ziel)
	Local $url = Einst("Allgemein", "PdfTextZip", "https://dl.xpdfreader.com/xpdf-tools-win-4.06.zip")
	Local $tmp = @TempDir & "\MOReiter-xpdf", $zip = $tmp & ".zip"
	ToolTip("Lade pdftotext.exe von " & $url & " ...", Default, Default, "MOReiter")
	DirRemove($tmp, 1)
	DirCreate($tmp)
	Local $ok = (InetGet($url, $zip, 1) > 0)
	If $ok Then $ok = (RunWait(@ComSpec & ' /c tar -xf "' & $zip & '" -C "' & $tmp & '"', "", @SW_HIDE) = 0)
	Local $exe = ""
	If $ok Then
		Local $such = FileFindFirstFile($tmp & "\xpdf-tools-win-*")
		If $such <> -1 Then
			$exe = $tmp & "\" & FileFindNextFile($such) & (@OSArch = "X86" ? "\bin32" : "\bin64") & "\pdftotext.exe"
			FileClose($such)
		EndIf
		$ok = FileExists($exe)
	EndIf
	If $ok Then $ok = FileCopy($exe, $ziel, 1 + 8)
	ToolTip("")
	FileDelete($zip)
	DirRemove($tmp, 1)
	If $ok Then Return True
	ShellExecute("https://www.xpdfreader.com/download.html")
	Return PraxisFehlt("pdftotext.exe lie" & ChrW(223) & " sich nicht herunterladen. Bitte die ""Xpdf command line tools"" f" & ChrW(252) & "r Windows " & _
			"von der eben ge" & ChrW(246) & "ffneten Seite holen und pdftotext.exe (aus bin64) nach " & $ziel & " legen, oder einen anderen Pfad angeben.")
EndFunc

; Abschnitte "{WENN Merkmal}" ... "{ENDE Merkmal}" (je auf eigener Zeile) behalten oder weglassen
Func HilfeBedingt($txt)
	Local $m = HilfeMerkmale()
	For $k In $m.Keys
		If $m.Item($k) Then
			$txt = StringRegExpReplace($txt, "(?m)^\{(WENN|ENDE) " & $k & "\}\r?\n", "")
		Else
			$txt = StringRegExpReplace($txt, "(?s)\{WENN " & $k & "\}\r?\n.*?\{ENDE " & $k & "\}\r?\n", "")
		EndIf
	Next
	Return $txt
EndFunc

Func Einst($sektion, $schluessel, $def)
	Local $v = IniRead($Ini, $sektion, $schluessel, Chr(1))
	If $v <> Chr(1) Then Return $v
	$v = IniRead($IniPraxis, $sektion, $schluessel, Chr(1))
	If $v <> Chr(1) Then Return $v
	Return IniRead($IniVorgaben, $sektion, $schluessel, $def)
EndFunc

; Portal im Firefox (Abschnitt $s in der INI, z.B. [LibreView], aufgerufen ueber [Aufrufe] Strg+L=Portal:LibreView,
; die Laborbefunde mit Strg+O=Portal:Labor). MOReiter waehlt den Tab mit dem Portal
; (oder einen neuen) und oeffnet dort die Portaladresse mit dem Auftrag "#mor=Nachname;Vorname;Geburtsdatum;
; Kennung;Nr;PC-Name;Art;Tage"; die Arbeit auf der Seite macht das Benutzerskript MOReiter-<Abschnitt>.user.js
; (Tampermonkey), das seinen Fortschritt im Seitentitel "MOR:Nr:Zustand" meldet.
; Strg+Alt+D: Explorer mit dem Dokumentenordner des Patienten (wie der Auftrag "Datei" im Krankenblatt, der
; ExpAufruf.exe startet, aber ohne die turbcust.gdt; die Patientennummer kommt aus dem Erinnerung-Fenster von MO
; (MOOffenePatId), sonst aus der Datenbank; in der Tagesuebersicht die des Patienten der markierten Zeile)
Func Explorer()
	Local $hMO = MOZentrale()
	If @error Then Return MOStarten()
	If Not ModifierLos() Then Return Meldung("Strg und Alt bitte loslassen")
	Local $pid = 0
	If TagesAktiv() Then
		Local $tn, $tv, $tg, $tfehler = TagesPatient($tn, $tv, $tg)
		If $tfehler <> "" Then Return Meldung($tfehler)
		$pid = $gTagesPatNr
	Else
		; 9.11.26: Pat_id direkt aus dem Erinnerung-Fenster von MO, sonst wie bisher ueber Name und Geburtsdatum
		$pid = MOOffenePatId($hMO)
	EndIf
	If $pid = 0 Then
		Local $nach, $vor, $geb
		If Not PatientDaten($hMO, $nach, $vor, $geb) Then Return Meldung("Name und Geburtsdatum des Patienten nicht gefunden (Seite Personalien)")
		$pid = MOPatNr($nach, $vor, $geb)
		If @error Then Return Meldung("Patientennummer von " & $vor & " " & $nach & " nicht eindeutig (" & $pid & ")")
	EndIf
	Return ExplorerOeffnen($pid)
EndFunc

; 6.12.26: Explorer mit dem Dokumentenordner Dok\<Pat_id> (aus Explorer, auch aus FreeCommander und dem Sprungmenue)
Func ExplorerOeffnen($pid)
	If Int($pid) <= 0 Then Return Meldung("Patientennummer unbekannt")
	Local $vz = StringRegExpReplace(Einst("Dokumente", "Dok", "p:\dok"), "\\$", "") & "\" & Int($pid)
	If Not FileExists($vz) Then Return Meldung("Dokumentenordner " & $vz & " (noch) nicht vorhanden")
	Local $alt = WinList("[CLASS:CabinetWClass]")
	ShellExecute("explorer.exe", '"' & $vz & '"')
	ExplorerWaechter($alt)
	Return True
EndFunc

; das eben geoeffnete Explorer-Fenster (nicht in $alt, Ergebnis von WinList) nach einer Stunde schliessen lassen: Expaufruf.exe
; ([Dokumente] ExpAufruf=) startet dafuer einen Waechter, s. FensterZu.bas in ExpAufruf. Aeltere Expaufruf.exe kennen
; "/waechter" nicht und oeffnen stattdessen den Patienten aus turbcust.gdt, deshalb nur ab diesem Stand; sonst bleibt das Fenster offen
Func ExplorerWaechter(ByRef $alt)
	Local $exe = Einst("Dokumente", "ExpAufruf", "C:\Program Files (x86)\Expaufruf.exe")
	If Number(FileGetTime($exe, 0, 1)) < 20261106000000 Then Return
	Local $t = TimerInit()
	While TimerDiff($t) < 8000
		Local $jetzt = WinList("[CLASS:CabinetWClass]")
		For $i = 1 To $jetzt[0][0]
			Local $bekannt = False
			For $j = 1 To $alt[0][0]
				If $jetzt[$i][1] = $alt[$j][1] Then
					$bekannt = True
					ExitLoop
				EndIf
			Next
			If Not $bekannt Then
				Run('"' & $exe & '" /waechter ' & Int($jetzt[$i][1]), "", @SW_HIDE)
				Return
			EndIf
		Next
		Sleep(100)
	WEnd
EndFunc

; 9.12.26: Adlib (jede Minute): Explorer-Fenster, deren Reiter alle einen Patientenordner (Dok\... bzw. DokUNC\...)
; zeigen, und FreeCommander, dessen Titel mit einem solchen Ordner beginnt ("<Pfad> - FreeCommander", s.
; FCTitelEinstellen), nach [Dokumente] ExplorerZu= Minuten (Vorgabe 60, 0 = nie) schliessen. Ergaenzt die Waechter von
; Expaufruf.exe bzw. FCAufruf.exe, die je Aufruf gestartet werden (am 9.12.26 standen Patientenordner vom Vortag ohne
; Waechter offen), und erfasst auch anders geoeffnete Fenster (von Hand, alte Exe auf einem PC). Gezaehlt wird ab dem
; ersten Sehen, nach einem Neustart von MOReiter also ab dann; zeigt ein Fenster zwischendurch keinen Patientenordner,
; beginnt die Zeit neu. Wie bei den Waechtern bleibt ein Fenster offen, solange es (bzw. ein Fenster seines Prozesses)
; vorn ist und in den letzten 5 Minuten Maus oder Tastatur benutzt wurden; der FreeCommander ausserdem, solange er
; ein weiteres Fenster offen hat (Kopieren, Meldung, Einstellungen) oder sein Hauptfenster gesperrt ist.
Func DokFensterZu()
	Local $min = Number(Einst("Dokumente", "ExplorerZu", "60"))
	If $min <= 0 Then Return
	Local $wurzeln[0]
	For $w0 In StringSplit(Einst("Dokumente", "Dok", "p:\dok") & "|" & Einst("Dokumente", "DokUNC", "\\linux1\daten\Patientendokumente\dok"), "|", 2)
		Local $w = StringRegExpReplace(StringStripWS($w0, 3), "\\+$", "")
		If $w = "" Then ContinueLoop
		ReDim $wurzeln[UBound($wurzeln) + 1]
		$wurzeln[UBound($wurzeln) - 1] = $w
	Next
	; je Fenster (Nummer als Text: Zahlen als Schluessel findet das Dictionary nicht wieder): True, wenn alle seine
	; Reiter in einem Patientenordner stehen; dazu der Ordner des ersten (relativ zu Dok) und "Explorer" bzw. "FC"
	Local $jetzt = ObjCreate("Scripting.Dictionary"), $ordner = ObjCreate("Scripting.Dictionary"), $art = ObjCreate("Scripting.Dictionary")
	Local $sh = ObjCreate("Shell.Application")
	If IsObj($sh) Then
		; laeuft als Adlib evtl. mitten in einer Aufgabe, die $gComFehler gerade auswertet
		Local $comVorher = $gComFehler
		$gComFehler = ""
		For $f In $sh.Windows()
			Local $h = String(Int($f.HWND)), $p = $f.Document.Folder.Self.Path
			If $gComFehler <> "" Or $h = "0" Then
				$gComFehler = ""
				ContinueLoop
			EndIf
			If _WinAPI_GetClassName(HWnd(Int($h))) <> "CabinetWClass" Then ContinueLoop
			Local $rest = DokRest($p, $wurzeln)
			If $jetzt.Exists($h) Then
				$jetzt.Item($h) = $jetzt.Item($h) And $rest <> ""
			Else
				$jetzt.Item($h) = ($rest <> "")
				$ordner.Item($h) = $rest
				$art.Item($h) = "Explorer"
			EndIf
		Next
		$gComFehler = $comVorher
	EndIf
	Local $fc = WinList("[REGEXPCLASS:^FreeCommander]")
	For $i = 1 To $fc[0][0]
		If Not BitAND(WinGetState($fc[$i][1]), 2) Then ContinueLoop
		Local $hf = String(Int($fc[$i][1])), $rf = DokRest(FremdPfad($fc[$i][1], "FC"), $wurzeln)
		$jetzt.Item($hf) = ($rf <> "")
		$ordner.Item($hf) = $rf
		$art.Item($hf) = "FC"
	Next
	For $h In $gDokFenster.Keys()
		If Not $jetzt.Exists($h) Then
			$gDokFenster.Remove($h)
		ElseIf Not $jetzt.Item($h) Then
			$gDokFenster.Remove($h)
		EndIf
	Next
	Local $hVorn = _WinAPI_GetForegroundWindow(), $vorn = String(Int($hVorn))
	Local $pidVorn = WinGetProcess($hVorn), $aktiv = (LeerlaufMs() < 300000)
	For $h In $jetzt.Keys()
		If Not $jetzt.Item($h) Then ContinueLoop
		If Not $gDokFenster.Exists($h) Then
			$gDokFenster.Item($h) = TimerInit()
			ContinueLoop
		EndIf
		If TimerDiff($gDokFenster.Item($h)) < $min * 60000 Then ContinueLoop
		Local $hw = HWnd(Int($h))
		If $art.Item($h) = "FC" Then
			Local $pid = WinGetProcess($hw)
			If $aktiv And $pid = $pidVorn Then ContinueLoop
			If FCBeschaeftigt($hw, $pid) Then ContinueLoop
		ElseIf $aktiv And $h = $vorn Then
			ContinueLoop
		EndIf
		; nur die Nummer des Patientenordners ins Protokoll (Ordner ohne Pat_id tragen den Namen)
		Local $nr = StringRegExpReplace($ordner.Item($h), "^(\d+)(?:\\.*)?$|^.*$", "$1")
		Protokoll((($art.Item($h) = "FC") ? "FreeCommander" : "Explorer-Fenster") & " " & $h & " mit Patientenordner " & _
				(($nr = "") ? "(ohne Nummer)" : $nr) & " nach " & $min & " min geschlossen")
		_WinAPI_PostMessage($hw, 0x10, 0, 0) ; WM_CLOSE
		$gDokFenster.Remove($h)
	Next
EndFunc

; 9.12.26: Teil von $p hinter einer der Wurzeln (Dok, DokUNC), "" wenn $p nicht in einem Ordner darunter liegt
Func DokRest($p, ByRef $wurzeln)
	If $p = "" Then Return ""
	$p = StringRegExpReplace($p, "\\+$", "")
	For $w In $wurzeln
		If StringLeft($p, StringLen($w) + 1) = $w & "\" And StringLen($p) > StringLen($w) + 1 Then Return StringMid($p, StringLen($w) + 2)
	Next
	Return ""
EndFunc

; 9.12.26: der FreeCommander $h (Prozess $pid) hat ausser dem Hauptfenster ein sichtbares Fenster offen (Kopieren,
; Meldung, Einstellungen, Betrachter; das unsichtbare TApplication zaehlt nicht) oder sein Hauptfenster ist gesperrt:
; dann nicht schliessen (wie SchliessVersuch in FCAufruf\FensterZu.bas, aber ohne Meldungen wegzuklicken)
Func FCBeschaeftigt($h, $pid)
	If Not BitAND(WinGetState($h), 4) Then Return True
	Local $l = WinList()
	For $i = 1 To $l[0][0]
		If $l[$i][1] = $h Or WinGetProcess($l[$i][1]) <> $pid Then ContinueLoop
		If Not BitAND(WinGetState($l[$i][1]), 2) Then ContinueLoop
		Local $kl = _WinAPI_GetClassName($l[$i][1])
		If StringLeft($kl, 13) = "FreeCommander" Or $kl = "TApplication" Then ContinueLoop
		Return True
	Next
	Return False
EndFunc

; 9.12.26: Millisekunden seit der letzten Eingabe mit Maus oder Tastatur
Func LeerlaufMs()
	Local $t = DllStructCreate("uint;dword")
	DllStructSetData($t, 1, DllStructGetSize($t))
	Local $r = DllCall("user32.dll", "bool", "GetLastInputInfo", "struct*", $t)
	If @error Or Not $r[0] Then Return 0
	Local $k = DllCall("kernel32.dll", "dword", "GetTickCount")
	If @error Then Return 0
	Local $d = $k[0] - DllStructGetData($t, 2)
	If $d < 0 Then $d += 4294967296 ; GetTickCount nach 49 Tagen wieder bei 0
	Return $d
EndFunc

; 6.12.26: Zuckerportal-Aufgabe ("Aufruf:Nr" bzw. "Fremd:Nr" mit Portal:... ausser Labor, oder Zucker), bei der ein
; zweiter schneller Tipp "auch herunterladen" bedeutet; mit [Aufrufe] EinmalTippen=speichern nie (dann ohne Warten)
Func DoppelBar($a)
	If $gEinmalSpeichern Then Return False
	Local $i = -1
	If StringRegExp($a, "^(Aufruf|Fremd):\d+$") Then $i = Int(StringRegExpReplace($a, "^.*:", ""))
	If $i < 0 Or $i >= UBound($gAufrufe) Then Return False
	Return ZuckerPortal($gAufrufe[$i][3]) Or $gAufrufe[$i][3] = "Zucker"
EndFunc

; Portal:Abschnitt eines Zuckerportals (alle Portale ausser den Onlinebefunden des Labors)
Func ZuckerPortal($b)
	Return StringLeft($b, 7) = "Portal:" And StringStripWS(StringTrimLeft($b, 7), 3) <> "Labor"
EndFunc

; 6.12.26: Art eines Befehls aus [Aufrufe] fuer die Tasten ausserhalb von Medical Office (wie im Patientenlaufzettel):
; "Portal" = Zuckerportale und Smart Pix (Alt+Umsch+Buchstabe), "Programm" = Befehlszeile mit {pat}, Onlinebefunde,
; Zucker (Alt+Buchstabe), "" = nicht patientenbezogen (Skripte, Smart Pix-Abgleich, Datum, Typ)
Func AufrufArt($b)
	If $b = "SmartPix" Then Return "Portal"
	If StringLeft($b, 7) = "Portal:" Then Return ZuckerPortal($b) ? "Portal" : "Programm"
	If $b = "Zucker" Or StringInStr($b, "{pat}") Then Return "Programm"
	Return ""
EndFunc

; 6.12.26: Nummer in $gAufrufe zu Alt[+Umsch]+Taste im FreeCommander/Explorer, -1 ohne: Alt+Buchstabe = Strg+Buchstabe
; fuer Programme, Onlinebefunde und Zucker, Alt+Umsch+Buchstabe = Strg+Umsch+Buchstabe (z.B. Laufzettel neu), sonst
; Strg+Buchstabe fuer Zuckerportale und Smart Pix (Alt+D bleibt so im Explorer die Adresszeile) und fuer Strg+Ue
; (im Laufzettel ist Alt+Ue belegt, dort Alt+Umsch+Ue)
Func FremdAufrufNr($vk, $umsch)
	For $runde = ($umsch ? 1 : 2) To 2
		For $i = 0 To UBound($gAufrufe) - 1
			If $gAufrufe[$i][1] <> $vk Or $gAufrufe[$i][2] <> ($runde = 1) Then ContinueLoop
			Local $art = AufrufArt($gAufrufe[$i][3])
			If $art = "" Then ContinueLoop
			If $runde = 1 Then
				If $art = "Programm" Then Return $i
				ContinueLoop
			EndIf
			If $umsch = ($art = "Portal") Or ($umsch And $vk = $gUeVk) Then Return $i
		Next
	Next
	Return -1
EndFunc

; Taste zu $gAufrufe[$i] ausserhalb von Medical Office (Sprungmenue, Einblendung)
Func FremdTasteName($i)
	Local $b = StringRegExpReplace($gAufrufe[$i][0], "^.*\+", "")
	If AufrufArt($gAufrufe[$i][3]) = "Portal" Or $gAufrufe[$i][2] Then Return "Alt+Umsch+" & $b
	Return "Alt+" & $b
EndFunc

; 6.12.26: Aufgabe zu einer Taste im FreeCommander/Explorer mit erkanntem Patienten (im Hook, s. FremdPruefen):
; Alt+M bzw. Alt+V Patient in Medical Office, Alt[+Umsch]+Buchstabe s. FremdAufrufNr (nicht in Eingabefeldern wie
; Umbenennen oder Adresszeile), Strg+Alt+D Explorer, Strg+Alt+J Sprungmenue; "" = Taste geht normal weiter
; 10.12.26: Strg+M bzw. Strg+P nur im Windows-Explorer, in jedem Ordner: Patient aus der markierten Datei mit
; ", PID <Pat_id>," im Namen (sonst wie Alt+M/Alt+P aus dem Ordner); ob eine solche markiert ist, prueft erst
; FremdAufruf (die Auswahl per COM zu lesen dauert fuer den Hook zu lange). Nicht im FreeCommander (Strg+M =
; Mehrfaches Umbenennen); Strg+P ist der Befehl unter [Aufrufe] Strg+P (Vorgabe Laufzettel oeffnen/erstellen)
; 31.12.26: ebenso Strg+O (Onlinebefunde; auch im FreeCommander) und im Explorer Strg+I (FreeCommander; dort selbst ist Strg+I
; die Miniaturansicht), s. FremdStrgFrei; Strg+Alt+D im FreeCommander auch ohne Patientenordner (Patient der markierten Datei)
; 31.12.26: im FreeCommander auch Strg+P (Laufzettel) und Strg+Alt+M (Medical Office, statt Strg+M); Strg+V bleibt dort Einfuegen
Func FremdTaste($vk)
	If _WinAPI_GetForegroundWindow() <> $gFremdHwnd Then Return ""
	If FremdStrgFrei($vk) And StrgAllein() And Not Gedrueckt(0x10) Then
		Local $ziel = "MO"
		If $vk <> 0x4D Then
			$ziel = FremdStrgAufrufNr($vk)
			If $ziel < 0 Then Return ""
		EndIf
		If TextFokus() Then Return ""
		Return "Fremd:Datei:" & $ziel
	EndIf
	If $gFremdPid = 0 And $gFremdName = "" And Not $gFremdAuswahl Then
		If $gFremdOrt = "FC" And ($vk = 0x44 Or $vk = 0x4D) And StrgAlt() And Not Gedrueckt(0x10) Then _
				Return ($vk = 0x44) ? "Fremd:Datei:Explorer" : "Fremd:Datei:MO"
		Return ""
	EndIf
	If Gedrueckt(0x5B) Or Gedrueckt(0x5C) Then Return ""
	Local $umsch = Gedrueckt(0x10)
	If StrgAlt() Then
		If $umsch Then Return ""
		If $vk = 0x44 Then Return "Fremd:Explorer"
		If $vk = 0x4A Then Return "Fremd:Menue"
		If $vk = 0x4D And $gFremdOrt = "FC" Then Return "Fremd:MO"
		Return ""
	EndIf
	If Not AltAllein() Then Return ""
	Local $was = ""
	If ($vk = 0x4D Or $vk = 0x56) And Not $umsch Then
		$was = "MO"
	Else
		Local $i = FremdAufrufNr($vk, $umsch)
		If $i < 0 Then Return ""
		$was = $i
	EndIf
	If TextFokus() Then Return ""
	Return "Fremd:" & $was
EndFunc

; 31.12.26: wirkt Strg+Buchstabe $vk im jetzigen fremden Fenster in jedem Ordner? O, P ueberall, M, I nur im Explorer
; (im FreeCommander sind Strg+M und Strg+I selbst belegt)
; Aufruf in: FremdTaste, FremdPositionen
Func FremdStrgFrei($vk)
	If $vk = 0x4F Or $vk = 0x50 Then Return $gFremdOrt <> ""
	Return $gFremdOrt = "Explorer" And ($vk = 0x4D Or $vk = 0x49)
EndFunc

; 10.12.26: Nummer in $gAufrufe zu Strg+Buchstabe (ohne Umsch) mit einer Befehlszeile {pat} o.ae. (AufrufArt
; "Programm"), -1 ohne
; Aufruf in: FremdTaste, FremdPositionen
Func FremdStrgAufrufNr($vk)
	For $i = 0 To UBound($gAufrufe) - 1
		If $gAufrufe[$i][1] = $vk And Not $gAufrufe[$i][2] And AufrufArt($gAufrufe[$i][3]) = "Programm" Then Return $i
	Next
	Return -1
EndFunc

; 10.12.26: Pat_id aus den im Explorer-Fenster (31.12.26: bzw. bei $ort = "FC" im FreeCommander) markierten Dateien (Name mit ", PID <Pat_id>,"), 0 ohne;
; @error = 1, wenn die markierten Dateien zu verschiedenen Patienten gehoeren
; Aufruf in: FremdAufruf
Func AuswahlPid($ort)
	Local $dateien = ($ort = "FC") ? BmpFCAuswahl() : BmpExplorerAuswahl(), $pid = 0
	If @error Then Return 0
	For $d In $dateien
		Local $m = StringRegExp(StringRegExpReplace($d, "^.*\\", ""), "(?i), ?PID (\d{1,9})\b", 1)
		If @error Then ContinueLoop
		If $pid And Int($m[0]) <> $pid Then Return SetError(1, 0, 0)
		$pid = Int($m[0])
	Next
	Return $pid
EndFunc

; 6.12.26: Adlib (300 ms): ist ein FreeCommander- oder Explorer-Fenster vorn, nach jedem Titelwechsel den Patienten
; seines Ordners feststellen (FremdErmitteln), damit der Hook schnell entscheiden kann; nebenbei die Titel-Einstellung
; des FreeCommanders pruefen, sobald keiner laeuft
Func FremdPruefen()
	If TimerDiff($gFCTitelGeprueft) > 60000 Then FCTitelEinstellen()
	Local $h = _WinAPI_GetForegroundWindow(), $kl = _WinAPI_GetClassName($h), $ort = ""
	If StringLeft($kl, 13) = "FreeCommander" Then $ort = "FC"
	If $kl = "CabinetWClass" Then $ort = "Explorer"
	If $ort = "" Then
		$gFremdOrt = ""
		$gFremdHwnd = 0
		Return
	EndIf
	Local $t = WinGetTitle($h)
	If $h = $gFremdHwnd And $t = $gFremdTitel And $gFremdOrt = $ort Then Return
	$gFremdHwnd = $h
	$gFremdTitel = $t
	$gFremdOrt = $ort
	FremdErmitteln($h, $ort)
EndFunc

; Patient zum Ordner des Fensters $h ("FC" bzw. "Explorer"): $gFremdPid aus Dok\<Pat_id> (auch Unterordner; ebenso
; unter [Dokumente] DokUNC=), $gFremdName aus Dok\<Nachname, Vorname, TT.MM.JJJJ> (so legt DokEinordnen ohne
; Datenbank an), $gFremdAuswahl in der Ablage der Downloads (Patient dann aus dem Namen der markierten Datei)
Func FremdErmitteln($h, $ort)
	$gFremdPid = 0
	$gFremdName = ""
	$gFremdAuswahl = False
	Local $pfad = StringRegExpReplace(FremdPfad($h, $ort), "\\+$", "")
	If $pfad = "" Then Return
	Local $rest = ""
	For $w0 In StringSplit(Einst("Dokumente", "Dok", "p:\dok") & "|" & Einst("Dokumente", "DokUNC", "\\linux1\daten\Patientendokumente\dok"), "|", 2)
		Local $w = StringRegExpReplace(StringStripWS($w0, 3), "\\+$", "")
		If $w <> "" And StringLeft($pfad & "\", StringLen($w) + 1) = $w & "\" Then $rest = StringMid($pfad, StringLen($w) + 2)
	Next
	If $rest <> "" Then
		Local $ordner = StringRegExpReplace($rest, "\\.*$", "")
		If StringRegExp($ordner, "^\d{1,9}$") Then
			$gFremdPid = Int($ordner)
		ElseIf StringRegExp($ordner, "^[^,]+, [^,]+, \d\d\.\d\d\.\d{4}$") Then
			$gFremdName = $ordner
		EndIf
		Return
	EndIf
	For $s In StringSplit("Labor|LibreView|Dexcom|Glooko|YourLoops|EasyView|Tidepool", "|", 2)
		Local $a = StringRegExpReplace(Einst($s, "Ablage", ""), "\\+$", "")
		If $a <> "" And $a = $pfad Then $gFremdAuswahl = True
	Next
EndFunc

; Ordner des FreeCommander- bzw. Explorer-Fensters $h, "" wenn nicht feststellbar. FreeCommander: aus dem Titel
; "<Pfad der aktiven Seite> - FreeCommander XE" (s. FCTitelEinstellen; zeigt er nur den Ordnernamen, gilt nichts);
; Explorer: ueber Shell.Application, bei mehreren Reitern (Windows 11) der, dessen Name vorn im Fenstertitel steht
Func FremdPfad($h, $ort)
	If $ort = "FC" Then
		Local $m = StringRegExp(WinGetTitle($h), "^(.+?) - FreeCommander", 1)
		If @error Then Return ""
		If Not StringRegExp($m[0], "^(?:[A-Za-z]:\\|\\\\)") Then Return ""
		Return $m[0]
	EndIf
	$gComFehler = ""
	Local $sh = ObjCreate("Shell.Application")
	If Not IsObj($sh) Then Return ""
	Local $t = WinGetTitle($h), $p = ""
	For $w In $sh.Windows()
		If Int($w.HWND) <> Int($h) Then ContinueLoop
		Local $q = $w.Document.Folder.Self.Path, $n = $w.LocationName
		If $gComFehler <> "" Then
			$gComFehler = ""
			ContinueLoop
		EndIf
		If $p = "" Or ($n <> "" And StringLeft($t, StringLen($n)) = $n) Then $p = $q
	Next
	Return $p
EndFunc

; 6.12.26: der FreeCommander soll im Fenstertitel den ganzen Pfad der aktiven Seite zeigen ([Form]
; MainWindowTitle=[path] statt der Voreinstellung [folder]), sonst ist ein Patientenordner nicht sicher zu erkennen
; (ein Ordner "2026" in p:\eingelesen saehe aus wie eine Pat_id). Nur, solange kein FreeCommander laeuft (er schreibt
; seine INI beim Beenden zurueck); die INI ist UTF-8, daher als Text ersetzt statt mit IniWrite (s. FCAufruf).
; [Dokumente] FCPfadTitel=0 laesst sie unberuehrt
Func FCTitelEinstellen()
	$gFCTitelGeprueft = TimerInit()
	If Einst("Dokumente", "FCPfadTitel", "1") <> "1" Or ProcessExists("FreeCommander.exe") Then Return
	Local $ini = @LocalAppDataDir & "\FreeCommanderXE\Settings\FreeCommander.ini"
	If Not FileExists($ini) Then Return
	Local $enc = FileGetEncoding($ini), $f = FileOpen($ini, 0 + $enc)
	If $f = -1 Then Return
	Local $s = FileRead($f)
	FileClose($f)
	If Not StringRegExp($s, "(?m)^MainWindowTitle=\[folder\]\r?$") Then Return
	$s = StringRegExpReplace($s, "(?m)^MainWindowTitle=\[folder\](\r?)$", "MainWindowTitle=[path]$1")
	$f = FileOpen($ini, 2 + $enc)
	If $f = -1 Then Return
	FileWrite($f, $s)
	FileClose($f)
	Protokoll("FreeCommander: Fenstertitel auf den ganzen Pfad umgestellt (MainWindowTitle=[path])")
EndFunc

; 6.12.26: "Fremd:..." (Taste im FreeCommander/Explorer, s. FremdTaste): Patient zum Ordner frisch feststellen, in der
; Ablage der Downloads aus der ersten markierten Datei "Nachname, Vorname, TT.MM.JJJJ, ..." (so benennt MOReiter die
; Berichte), Name und Geburtsdatum zur Pat_id aus Medical Office; dann FremdAusfuehren
; 10.12.26: "Datei:..." (Strg+M/Strg+P im Explorer): zuerst die markierte Datei mit ", PID <Pat_id>,", sonst wie oben
; 31.12.26: Fehlschlaege kommen auch ins Protokoll ([Aufrufe] Protokoll=1)
Func FremdAufruf($was)
	Local $erg = FremdAufrufen($was)
	If Not $erg And $gAufrufProtokoll Then Protokoll("Fremd:" & $was & " (" & $gFremdOrt & ") nicht ausgefuehrt: " & (($gMeldung = "") ? "ohne Meldung" : $gMeldung))
	Return $erg
EndFunc

; Aufruf in: FremdAufruf
Func FremdAufrufen($was)
	Local $h = _WinAPI_GetForegroundWindow(), $datei = (StringLeft($was, 6) = "Datei:")
	If $datei Then $was = StringTrimLeft($was, 6)
	If Not ModifierLos() Then Return Meldung(($datei ? "Strg und Alt" : "Alt") & " bitte loslassen")
	If $h <> $gFremdHwnd Or $gFremdOrt = "" Then Return False
	Local $ort = $gFremdOrt
	FremdErmitteln($h, $ort)
	Local $pid = $gFremdPid, $nach = "", $vor = "", $geb = "", $name = $gFremdName, $auswahl = $gFremdAuswahl
	; 10.12.26: Patient der markierten Datei nur fuer diesen Aufruf, nicht in $gFremdPid (sonst fingen die
	; Alt-Tasten in diesem Ordner bis zum naechsten Titelwechsel ab)
	If $datei Then
		; im FreeCommander nur ohne Patientenordner: die Auswahl geht dort ueber die Zwischenablage und dauert laenger
		Local $dpid = 0, $dfehler = 0
		If $ort <> "FC" Or ($pid = 0 And $name = "") Then
			$dpid = AuswahlPid($ort)
			$dfehler = @error
		EndIf
		If $dfehler Then Return Meldung("Die markierten Dateien geh" & ChrW(246) & "ren zu verschiedenen Patienten (PID)")
		If $dpid Then
			$pid = $dpid
			$name = ""
			$auswahl = False
		ElseIf $pid = 0 And $name = "" And Not $auswahl Then
			Return Meldung("Keine Datei mit "", PID <Nummer>,"" im Namen markiert")
		EndIf
	EndIf
	If $pid Then
		If Not MOPatDatenNr($pid, $nach, $vor, $geb) Then Return Meldung("Patient " & $pid & " nicht in Medical Office gefunden (Datenbank erreichbar?)")
	Else
		If $auswahl Then
			Local $dateien = ($ort = "FC") ? BmpFCAuswahl() : BmpExplorerAuswahl()
			If Not @error Then
				For $d In $dateien
					Local $dn = StringRegExpReplace($d, "^.*\\", "")
					If StringRegExp($dn, "^[^,\\]+, [^,\\]+, \d\d\.\d\d\.\d{4}") Then
						$name = $dn
						ExitLoop
					EndIf
				Next
			EndIf
		EndIf
		Local $m = StringRegExp($name, "^([^,]+), ([^,]+), (\d\d\.\d\d\.\d{4})", 1)
		If @error Then Return Meldung("Kein Patient erkannt: Ordner p:\dok\<Pat_id> oder markierte Datei ""Nachname, Vorname, TT.MM.JJJJ, ...""")
		$nach = StringStripWS($m[0], 3)
		$vor = StringStripWS($m[1], 3)
		$geb = $m[2]
		$pid = MOPatNr($nach, $vor, $geb)
		If @error Then $pid = 0
	EndIf
	If $was = "Menue" Then Return SprungMenue("Fremd", Int($pid), $nach, $vor, $geb)
	Return FremdAusfuehren($was, Int($pid), $nach, $vor, $geb)
EndFunc

; 6.12.26: fuehrt $was fuer einen bekannten Patienten aus (aus FreeCommander/Explorer und aus dem Sprungmenue ausserhalb
; von Medical Office): "MO" Patient in Medical Office oeffnen, "Explorer" dessen Dokumentenordner, sonst die Nummer in
; $gAufrufe wie ein Link vom Laufzettel (in einer Link-Instanz gilt deren Patient schon)
Func FremdAusfuehren($was, $pid, $nach, $vor, $geb)
	If $was = "MO" Then Return MOOeffnen($pid)
	If $was = "Explorer" Then Return ExplorerOeffnen($pid)
	Local $i = Int($was)
	If $i < 0 Or $i >= UBound($gAufrufe) Then Return False
	Local $warLink = $gLink
	If Not $warLink Then
		$gFremd = True
		$gLinkNach = $nach
		$gLinkVor = $vor
		$gLinkGeb = $geb
		$gLinkPid = ($pid > 0) ? String($pid) : ""
	EndIf
	Local $r = ($gAufrufe[$i][3] = "Zucker") ? Zucker() : AufrufBefehl($gAufrufe[$i][0], $gAufrufe[$i][3])
	If Not $warLink Then
		$gFremd = False
		$gLinkNach = ""
		$gLinkVor = ""
		$gLinkGeb = ""
		$gLinkPid = ""
	EndIf
	Return $r
EndFunc

; 6.12.26: Patient in Medical Office oeffnen ueber den Link "oeffnemo:<Pat_id>" (Dateilese, wie Alt+M im Laufzettel)
Func MOOeffnen($pid)
	If Int($pid) <= 0 Then Return Meldung("Patientennummer unbekannt, Medical Office kann den Patienten nicht oeffnen")
	ShellExecute("oeffnemo:" & Int($pid))
	If @error Then Return Meldung("Link oeffnemo: nicht eingerichtet (Dateilese)")
	Return True
EndFunc

; 13.12.26: ist das Fenster vorn eine Tabelle mit Beispielen (Titel enthaelt [Beispiele] Titel=, Vorgabe
; "Rechtschreibung"; LibreOffice Calc oder Excel)? Im Hook, daher nur Titel und Klasse
Func BeispielFenster()
	Static $titel = ""
	If $titel = "" Then $titel = Einst("Beispiele", "Titel", "Rechtschreibung")
	Local $h = _WinAPI_GetForegroundWindow()
	Local $kl = _WinAPI_GetClassName($h)
	If $kl <> "SALFRAME" And $kl <> "XLMAIN" Then Return False
	Return StringInStr(WinGetTitle($h), $titel) > 0
EndFunc

; 13.12.26: Alt+1 ... Alt+0 in der Rechtschreibtabelle: kopiert die Zeile mit dem Zellcursor (Umsch+Leertaste, Strg+C),
; nimmt die $n-te Zelle der Form "<Pat_id> TT.MM.JJJJ", oeffnet den Patienten in Medical Office (oeffnemo:), wartet,
; bis er offen ist, waehlt die Kartei und blaettert zum Datum (wie Strg+Umsch+G). Die Zwischenablage bleibt erhalten.
Func BeispielSprung($n)
	; 13.12.26: Alt allein losgelassen sprange sonst in die Menueleiste von Calc/Excel, Umsch+Leertaste und Strg+C kaemen
	; dort an ("Zeile der Tabelle nicht kopiert")
	AltMaskieren()
	If Not ModifierLos() Then Return Meldung("Alt bitte loslassen")
	Local $hTab = _WinAPI_GetForegroundWindow()
	If Not BeispielFenster() Then Return Meldung("Tabelle ist nicht mehr vorn")
	Local $alt = ClipGet(), $merk = "<MOReiter " & Random(100000, 999999, 1) & ">", $zeile = "", $t
	ClipPut($merk)
	Send("{ESC}") ; falls Alt doch schon losgelassen war und die Menueleiste den Fokus hat
	Sleep(100)
	Send("+{SPACE}")
	Sleep(200)
	For $v = 1 To 3
		WinActivate($hTab)
		Send("^c")
		$t = TimerInit()
		Do
			Sleep(50)
			$zeile = ClipGet()
			If Not @error And $zeile <> $merk Then ExitLoop 2
		Until TimerDiff($t) > 1000 * $v
	Next
	Send("{ESC}") ; Laufrahmen der Kopie weg
	ClipPut($alt)
	If $zeile = "" Or $zeile == $merk Then Return Meldung("Zeile der Tabelle nicht kopiert")
	Local $zellen = StringSplit(StringRegExpReplace($zeile, "[\r\n]+$", ""), @TAB, 2), $k = 0, $pid = 0, $datum = ""
	For $z In $zellen
		Local $m = StringRegExp(StringStripWS($z, 3), "^(\d{1,9}) (\d{1,2}\.\d{1,2}\.\d{4})$", 1)
		If @error Then ContinueLoop
		$k += 1
		If $k = $n Then
			$pid = Int($m[0])
			$datum = $m[1]
			ExitLoop
		EndIf
	Next
	If $pid = 0 Then Return Meldung("Diese Zeile hat kein " & $n & ". Beispiel (" & $k & " vorhanden)")
	Local $ziel = DatumEingabe($datum)
	If $ziel = "" Then Return Meldung("Datum nicht verstanden: " & $datum)
	Local $hWnd = MOZentrale()
	If @error Then Return MOStarten()
	If MOOffenePatId($hWnd) <> $pid Then
		HinweisStehend("Beispiel " & $n & ": Patient " & $pid & " wird in Medical Office ge" & ChrW(246) & "ffnet ...")
		If Not MOOeffnen($pid) Then Return False
		; offen, wenn das Erinnerungsfenster die Nummer zeigt oder die Personalien zu der Nummer passen
		Local $nach, $vor, $geb, $n2, $v2, $g2, $ok = False
		If Not MOPatDatenNr($pid, $nach, $vor, $geb) Then $nach = ""
		$t = TimerInit()
		While TimerDiff($t) < 20000
			Sleep(400)
			If MOOffenePatId($hWnd) = $pid Then
				$ok = True
				ExitLoop
			EndIf
			If $nach <> "" And PersonalienLesen($hWnd, $n2, $v2, $g2) And $n2 = $nach And $v2 = $vor And $g2 = $geb Then
				$ok = True
				ExitLoop
			EndIf
		WEnd
		ToolTip("")
		If Not $ok Then Return Meldung("Patient " & $pid & " ist in Medical Office nicht ge" & ChrW(246) & "ffnet")
		Sleep(500)
	EndIf
	WinActivate($hWnd)
	WinWaitActive($hWnd, "", 2)
	If Not Reiter("Kartei") Then Return False
	Local $hGrid = 0
	$t = TimerInit()
	While TimerDiff($t) < 5000
		$hGrid = KarteiListe($hWnd)
		If $hGrid Then ExitLoop
		Sleep(200)
	WEnd
	If Not $hGrid Then Return Meldung("Keine Karteikarte sichtbar")
	$gKarteiDatum = $datum
	; 13.12.26: nach dem falsch geschriebenen Wort (erste Spalte) filtern, darin die Zeile vom Beispieltag
	Local $wort = StringStripWS($zellen[0], 3)
	If StringLen($wort) < 3 Then $wort = ""
	Return KarteiDatumZu($hWnd, $hGrid, $ziel, $wort)
EndFunc

; 6.12.26: Strg+Alt+J: Menue an der Maus mit allen Zielen fuer den Patienten, jedes mit seinem Buchstaben (Tippen oder
; Klick waehlt, Esc schliesst). $quelle: "MO" (Zentrale), "Tages" (Tagesuebersicht, Patient der markierten Zeile),
; "Fremd" (FreeCommander/Explorer) bzw. "Link" (Laufzettel, Listen von Dateilese) mit $pid, $nach, $vor, $geb.
; Zuckerportale einmal (zeigen) und ohne Buchstaben "herunterladen"; Explorer mit X (D ist Dexcom)
Func SprungMenue($quelle, $pid = 0, $nach = "", $vor = "", $geb = "")
	Local $hVorher = _WinAPI_GetForegroundWindow()
	If Not ModifierLos() Then Return Meldung("Strg und Alt bitte loslassen")
	Local $mo = ($quelle = "MO" Or $quelle = "Tages")
	; je Eintrag: Text, Aufgabe ("MO", "Explorer", Nummer in $gAufrufe, mit ":2" herunterladen)
	Local $e[0][2], $belegt = "|"
	If $quelle <> "MO" Then SprungDazu($e, $belegt, "M", "Medical Office (Patient " & ChrW(246) & "ffnen)", ($quelle = "Tages") ? "v" : "Alt+M", "MO")
	For $i = 0 To UBound($gAufrufe) - 1
		Local $b = $gAufrufe[$i][3]
		If AufrufArt($b) = "" Or Not AufrufAnwendbar($b) Then ContinueLoop
		Local $bu = $gAufrufe[$i][2] ? "" : StringRegExpReplace($gAufrufe[$i][0], "^.*\+", "")
		Local $taste = $mo ? $gAufrufe[$i][0] : FremdTasteName($i), $text = AufrufKurz($b)
		If DoppelBar("Aufruf:" & $i) Then
			SprungDazu($e, $belegt, $bu, $text & ": Kurven zeigen", $taste, $i)
			SprungDazu($e, $belegt, "", $text & ": herunterladen", "2x " & $taste, $i & ":2")
		Else
			SprungDazu($e, $belegt, $bu, $text, $taste, $i)
		EndIf
		If StringRegExp($b, "(?i)fcaufruf\.exe") And FileExists(Einst("Dokumente", "Dok", "p:\dok")) Then _
				SprungDazu($e, $belegt, "X", "Explorer mit dem Patientenordner", "Strg+Alt+D", "Explorer")
	Next
	If Not StringInStr($belegt, "|X|") And FileExists(Einst("Dokumente", "Dok", "p:\dok")) Then _
			SprungDazu($e, $belegt, "X", "Explorer mit dem Patientenordner", "Strg+Alt+D", "Explorer")
	If UBound($e) = 0 Then Return Meldung("Keine Ziele eingerichtet ([Aufrufe])")
	Local $mp = MouseGetPos()
	Local $g = GUICreate("MOReiter-Sprung", 1, 1, $mp[0], $mp[1], $WS_POPUP, BitOR($WS_EX_TOOLWINDOW, $WS_EX_TOPMOST))
	GUISetState(@SW_SHOW, $g)
	WinActivate($g)
	Local $hM = _GUICtrlMenu_CreatePopup()
	If $quelle = "Fremd" Or $quelle = "Link" Then
		_GUICtrlMenu_AddMenuItem($hM, $vor & " " & $nach & ", *" & $geb & (($pid > 0) ? " (" & $pid & ")" : ""), 9999)
		_GUICtrlMenu_SetItemDisabled($hM, 0)
		_GUICtrlMenu_AddMenuItem($hM, "", 0)
	EndIf
	For $j = 0 To UBound($e) - 1
		_GUICtrlMenu_AddMenuItem($hM, $e[$j][0], $j + 1)
	Next
	Local $wahl = _GUICtrlMenu_TrackPopupMenu($hM, $g, -1, -1, 1, 1, 2)
	_GUICtrlMenu_DestroyMenu($hM)
	GUIDelete($g)
	If $hVorher Then
		WinActivate($hVorher)
		WinWaitActive($hVorher, "", 2)
	EndIf
	If $wahl < 1 Or $wahl > UBound($e) Then Return True
	Local $a = $e[$wahl - 1][1]
	If StringRight($a, 2) = ":2" Then
		$gSpeichern = True
		$a = StringTrimRight($a, 2)
	EndIf
	If Not $mo Then Return FremdAusfuehren($a, $pid, $nach, $vor, $geb)
	If $a = "Explorer" Then Return Explorer()
	; Tagesuebersicht: v wie in Medical Office selbst (Patient der markierten Zeile in der Zentrale)
	If $a = "MO" Then
		Send("v")
		Return True
	EndIf
	Return Aufruf(Int($a))
EndFunc

; Eintrag fuers Sprungmenue: "&B   Text<Tab>Taste"; der Buchstabe nur, wenn er noch frei ist (sonst eingerueckt, nur
; mit Pfeiltasten oder Maus zu waehlen)
Func SprungDazu(ByRef $e, ByRef $belegt, $bu, $text, $taste, $aufgabe)
	If $bu <> "" And StringInStr($belegt, "|" & $bu & "|") Then $bu = ""
	If $bu <> "" Then $belegt &= $bu & "|"
	Local $n = UBound($e)
	ReDim $e[$n + 1][2]
	$e[$n][0] = (($bu = "") ? "      " : "&" & $bu & "    ") & $text & @TAB & $taste
	$e[$n][1] = String($aufgabe)
EndFunc

; 6.12.26: Schildchen am rechten Rand des FreeCommander-/Explorer-Fensters mit erkanntem Patienten (Strg+Alt halten)
; 31.12.26: ohne Patientenordner die Tasten, die mit dem Patienten der markierten Datei wirken
Func FremdPositionen($hWnd, ByRef $pos)
	Local $f = WinGetPos($hWnd)
	If @error Then Return
	Local $rechts = $f[0] + $f[2] - 18, $y = $f[1] + 120, $unten = $f[1] + $f[3] - 18
	If $gFremdPid = 0 And $gFremdName = "" And Not $gFremdAuswahl Then
		RandSchild($pos, $rechts, $y, "Patient aus der markierten Datei ("", PID <Nummer>,"")", "")
		RandSchild($pos, $rechts, $y, (FremdStrgFrei(0x4D) ? "Strg+M" : "Strg+Alt+M") & " Medical Office", "Fremd:Datei:MO")
		For $i = 0 To UBound($gAufrufe) - 1
			If $y > $unten Then ExitLoop
			If Not FremdStrgFrei($gAufrufe[$i][1]) Or FremdStrgAufrufNr($gAufrufe[$i][1]) <> $i Then ContinueLoop
			If Not AufrufAnwendbar($gAufrufe[$i][3]) Then ContinueLoop
			RandSchild($pos, $rechts, $y, $gAufrufe[$i][0] & " " & AufrufKurz($gAufrufe[$i][3]), "Fremd:Datei:" & $i)
		Next
		If $gFremdOrt = "FC" And FileExists(Einst("Dokumente", "Dok", "p:\dok")) Then _
				RandSchild($pos, $rechts, $y, "Strg+Alt+D Explorer", "Fremd:Datei:Explorer")
		Return
	EndIf
	If $gFremdAuswahl Then RandSchild($pos, $rechts, $y, "Patient aus der markierten Datei", "")
	RandSchild($pos, $rechts, $y, (FremdStrgFrei(0x4D) ? "Strg+M, " : "Strg+Alt+M, ") & "Alt+M Medical Office", "Fremd:MO")
	For $i = 0 To UBound($gAufrufe) - 1
		If $y > $unten Then ExitLoop
		Local $b = $gAufrufe[$i][3]
		If AufrufArt($b) = "" Or Not AufrufAnwendbar($b) Then ContinueLoop
		; nur Tasten, die hier auch wirken (FremdAufrufNr findet zu ihnen diesen Eintrag)
		Local $umsch = (AufrufArt($b) = "Portal" Or $gAufrufe[$i][2])
		If FremdAufrufNr($gAufrufe[$i][1], $umsch) <> $i Then ContinueLoop
		Local $strg = (FremdStrgFrei($gAufrufe[$i][1]) And FremdStrgAufrufNr($gAufrufe[$i][1]) = $i) ? $gAufrufe[$i][0] & ", " : ""
		RandSchild($pos, $rechts, $y, $strg & FremdTasteName($i) & " " & AufrufKurz($b) & (DoppelBar("Aufruf:" & $i) ? " (2x: herunterladen)" : ""), "Fremd:" & $i)
	Next
	$y += 18
	If FileExists(Einst("Dokumente", "Dok", "p:\dok")) Then RandSchild($pos, $rechts, $y, "Strg+Alt+D Explorer", "Fremd:Explorer")
	RandSchild($pos, $rechts, $y, "Strg+Alt+J Sprungmen" & ChrW(252), "Fremd:Menue")
EndFunc

Func Portal($s)
	; Zusatzfunktion fuer ein bestimmtes Portal, nur mit Eintrag in der INI
	Local $portal = Einst($s, "Url", "")
	If $portal = "" Then Return Meldung($s & " nicht eingerichtet ([" & $s & "] Url= in der INI, siehe Hilfe)")
	$gPortalPid = $gLinkPid
	Local $hMO = MOZentrale()
	If @error And Not ($gLink Or $gFremd) Then Return MOStarten()
	If Not ModifierLos() Then Return Meldung("Strg und Alt bitte loslassen")
	Local $nach, $vor, $geb
	If Not ($gLink Or $gFremd) And TagesAktiv() Then
		; aus der Tagesuebersicht: Patient der markierten Zeile
		Local $tfehler = TagesPatient($nach, $vor, $geb)
		If $tfehler <> "" Then Return Meldung($tfehler)
	ElseIf Not PatientDaten($hMO, $nach, $vor, $geb) Then
		Return Meldung("Name und Geburtsdatum des Patienten nicht gefunden (Seite Personalien)")
	EndIf
	; beim ersten Mal auf dem PC: Tampermonkey und das Benutzerskript gleich einrichten, ohne erst
	; vergeblich auf eine Antwort zu warten; danach geht es mit dem Auftrag weiter
	If Not TampermonkeyDa() Then
		If Not AddOnEinrichten() Then Return False
		If Not SkriptEinrichten($s) Then Return False
	EndIf
	Local $r = PortalAuftrag($s, $portal, $nach, $vor, $geb)
	If Not @extended Then Return $r
	; keine Antwort: fehlt Tampermonkey, gleich einrichten; ist es da, liegt es meist an einem ausgelasteten
	; Firefox oder einer langsamen Seite, nicht am Skript: erst fragen statt sofort die Installationsseite
	; zu oeffnen (1.12.26: ein festgefahrener Firefox-Tab fuehrte sonst jedes Mal zur Installationsseite)
	If Not TampermonkeyDa() Then
		If Not AddOnEinrichten() Then Return False
		If Not SkriptEinrichten($s) Then Return False
	Else
		Local $wahl = KeineAntwortWahl($s)
		If $wahl = 2 Then Return False
		If $wahl = 7 And Not SkriptEinrichten($s) Then Return False
	EndIf
	$r = PortalAuftrag($s, $portal, $nach, $vor, $geb)
	If @extended Then Return Meldung("Keine Antwort vom Benutzerskript ""MOReiter " & $s & """: in Tampermonkey eingeschaltet? " & _
			"Ist Firefox ausgelastet (about:processes)?")
	Return $r
EndFunc

; Rueckfrage, wenn das Benutzerskript innerhalb von [Portal] Antwortzeit= nicht geantwortet hat, obwohl
; Tampermonkey eingeschaltet ist; liefert 6 = nochmal versuchen, 7 = Skript neu installieren, 2 = abbrechen
; Aufruf in: Portal
Func KeineAntwortWahl($s)
	ToolTip("")
	Protokoll($s & ": keine Antwort vom Benutzerskript innerhalb von " & PortalAntwortzeit($s) & " ms")
	; ohne Fenster (Kommandozeilenaufruf mit Konsole): nicht installieren, einmal nochmal versuchen
	If $CmdLine[0] > 0 And $CmdLine[1] <> "Neustart" And Not $gLink Then Return 6
	Return MsgBox(3 + 48 + 262144, "MOReiter - " & $s, "Das Benutzerskript ""MOReiter " & $s & """ hat sich nicht gemeldet." & @CRLF & @CRLF & _
			"Meist ist Firefox ausgelastet oder die Seite l" & ChrW(228) & "dt noch (Firefox: about:processes zeigt einen " & _
			"h" & ChrW(228) & "ngenden Tab; ggf. Firefox neu starten)." & @CRLF & @CRLF & _
			"Ja: nochmal versuchen" & @CRLF & _
			"Nein: Skript in Tampermonkey neu installieren" & @CRLF & _
			"Abbrechen: nichts tun")
EndFunc

; ms, die auf die erste Meldung des Benutzerskripts gewartet wird: [Portal] Antwortzeit=, sonst 15000
Func PortalAntwortzeit($s)
	Local $ms = Int(Einst($s, "Antwortzeit", "15000"))
	Return ($ms > 0) ? $ms : 15000
EndFunc

; Download-Ordner des Benutzers (Shell-Ordner "Downloads", sonst %USERPROFILE%\Downloads)
Func DownloadOrdner()
	Local $d = RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders", _
			"{374DE290-123F-4565-9164-39C4925E467B}")
	If $d <> "" Then
		Local $e = DllCall("kernel32.dll", "dword", "ExpandEnvironmentStringsW", "wstr", $d, "wstr", "", "dword", 32767)
		If Not @error And $e[0] Then $d = $e[2]
	EndIf
	If $d = "" Or Not FileExists($d) Then $d = @UserProfileDir & "\Downloads"
	Return StringRegExpReplace($d, "\\$", "")
EndFunc

; Namen der PDFs im Download-Ordner als "|a.pdf|b.pdf|"
Func DownloadPdfs()
	Local $erg = "|", $such = FileFindFirstFile(DownloadOrdner() & "\*.pdf")
	If $such = -1 Then Return $erg
	While 1
		Local $f = FileFindNextFile($such)
		If @error Then ExitLoop
		If Not @extended Then $erg &= $f & "|"
	WEnd
	FileClose($such)
	Return $erg
EndFunc

; nach "fertig": ein danach im Download-Ordner neu erscheinendes PDF des Patienten nach [Portal] Ablage=
; verschieben; nur Dateien, deren Name zu [Portal] Datei= passt (regulaerer Ausdruck, ganzer Name, gross/klein
; egal; {vor} und {nach} stehen fuer Vor- und Nachname, s. NameMuster, {TT}, {MM}, {JJJJ} fuer das heutige
; Datum); ohne Datei= wird nichts verschoben
Func AblageMerken($s, $nach, $vor, $geb, $zeitraum = "")
	Local $ziel = Einst($s, "Ablage", ""), $muster = Einst($s, "Datei", "")
	If $ziel = "" Or $muster = "" Then Return Protokoll($s & ": ohne Ablage= und Datei= wird kein PDF verschoben")
	Local $erster = StringRegExpReplace(StringStripWS($vor, 3), "\s.*$", "")
	$muster = StringReplace($muster, "{vor}", "(?:" & NameMuster($vor) & "|" & NameMuster($erster) & ")")
	$muster = StringReplace($muster, "{nach}", "(?:" & NameMuster($nach) & ")")
	; Herunterladedatum (heute)
	$muster = StringReplace(StringReplace(StringReplace($muster, "{TT}", @MDAY), "{MM}", @MON), "{JJJJ}", @YEAR)
	; liegt der Name schon im Download-Ordner (etwa von einem frueheren Abruf), haengt Firefox "-2" bzw. " (1)" an
	$muster = StringRegExpReplace($muster, "(?i)\\\.pdf$", "(?:-\\d+| ?\\(\\d+\\))?\\.pdf")
	Local $n = UBound($gAblagen)
	ReDim $gAblagen[$n + 1][10]
	$gAblagen[$n][0] = $s
	$gAblagen[$n][1] = StringRegExpReplace($ziel, "\\$", "")
	$gAblagen[$n][2] = TimerInit()
	$gAblagen[$n][3] = DownloadPdfs()
	$gAblagen[$n][4] = ""
	$gAblagen[$n][5] = "(?i)^" & $muster & "$"
	$gAblagen[$n][6] = AblageNeuerName($s, $nach, $vor, $geb)
	$gAblagen[$n][7] = $zeitraum
	$gAblagen[$n][8] = $nach & @LF & $vor & @LF & $geb
	$gAblagen[$n][9] = $gPortalPid
	Protokoll($s & ": warte 30 min auf " & ((Einst($s, "Mehrere", "0") = "1") ? "PDFs" : "ein PDF") & " nach " _
			& $gAblagen[$n][1] & ", Muster " & $gAblagen[$n][5])
EndFunc

; Name= : beim Verschieben so umbenennen, z.B. "{nach}, {vor}, {geb}, Glooko {TT}.{MM}.{JJJJ}.pdf";
; {geb} = Geburtsdatum TT.MM.JJJJ; Zeichen, die in Dateinamen nicht erlaubt sind, fallen weg; {von}, {bis}
; (Zeitraum des Berichts) bleiben stehen, s. NameMitZeitraum
Func AblageNeuerName($s, $nach, $vor, $geb)
	Local $name = Einst($s, "Name", "")
	If $name = "" Then Return ""
	Local $weg = "[\\/:*?""<>|]+"
	$name = StringReplace($name, "{vor}", StringStripWS(StringRegExpReplace($vor, $weg, ""), 7))
	$name = StringReplace($name, "{nach}", StringStripWS(StringRegExpReplace($nach, $weg, ""), 7))
	$name = StringReplace($name, "{geb}", $geb)
	Return StringReplace(StringReplace(StringReplace($name, "{TT}", @MDAY), "{MM}", @MON), "{JJJJ}", @YEAR)
EndFunc

; setzt den Zeitraum "TT.MM.JJJJ-TT.MM.JJJJ" fuer {von}, {bis} ein; ohne ihn entfaellt "{von}-{bis}"
Func NameMitZeitraum($name, $zeitraum)
	Local $zr = StringRegExp($zeitraum, "^(\d\d\.\d\d\.\d{4})-(\d\d\.\d\d\.\d{4})$", 1)
	If @error Then
		$name = StringRegExpReplace($name, "\s*\{von\}\s*-\s*\{bis\}", "")
		Return StringReplace(StringReplace($name, "{von}", ""), "{bis}", "")
	EndIf
	Return StringReplace(StringReplace($name, "{von}", $zr[0]), "{bis}", $zr[1])
EndFunc

; Zeitraum des Berichts von der ersten Seite des PDFs als "TT.MM.JJJJ-TT.MM.JJJJ", "" wenn nicht zu finden;
; braucht pdftotext.exe (Xpdf-Werkzeuge) unter [Allgemein] PdfText=. Erkannt werden z.B.
; "Do. 10. Sep. 2026 - Fr. 9. Okt. 2026" (Dexcom), "10 Jan 2024 - 6 Feb 2024" (Libre),
; "Fr, 19. Sep. 2025 - Do, 02. Okt. 2025" (Glooko) und "19.09.2025 - 02.10.2025"
Func PdfZeitraum($datei)
	Local $exe = PdfTextDatei(Einst("Allgemein", "PdfText", ""))
	If $exe = "" Or Not FileExists($exe) Then Return ""
	; 2 = $STDOUT_CHILD
	Local $pid = Run('"' & $exe & '" -l 1 -enc UTF-8 "' & $datei & '" -', "", @SW_HIDE, 2)
	If Not $pid Then Return ""
	Local $bin = Binary(""), $t = TimerInit()
	While TimerDiff($t) < 15000
		$bin &= StdoutRead($pid, False, True)
		If @error Then ExitLoop
		Sleep(50)
	WEnd
	If ProcessExists($pid) Then ProcessClose($pid)
	Local $txt = BinaryToString($bin, 4)
	; beide Daten in derselben Zeile (sonst naehme es z.B. bei Glooko das Geburtsdatum davor)
	Local $m = StringRegExp($txt, "(\d{1,2})\.(\d{1,2})\.(\d{4})[ \t]*[^\d\r\n]{1,3}[ \t]*(\d{1,2})\.(\d{1,2})\.(\d{4})", 1)
	If Not @error Then Return StringFormat("%02d.%02d.%04d-%02d.%02d.%04d", $m[0], $m[1], $m[2], $m[3], $m[4], $m[5])
	$m = StringRegExp($txt, "(\d{1,2})\.?\s+([^\s\d.,]{3,})\.?\s+(\d{4})[^\d\r\n]{1,15}?(\d{1,2})\.?\s+([^\s\d.,]{3,})\.?\s+(\d{4})", 3)
	For $i = 0 To UBound($m) - 6 Step 6
		Local $m1 = MonatNr($m[$i + 1]), $m2 = MonatNr($m[$i + 4])
		If $m1 And $m2 Then Return StringFormat("%02d.%02d.%04d-%02d.%02d.%04d", $m[$i], $m1, $m[$i + 2], $m[$i + 3], $m2, $m[$i + 5])
	Next
	Return ""
EndFunc

; Monat 1-12 aus einem deutschen oder englischen Namen bzw. seiner Abkuerzung, 0 = keiner
Func MonatNr($w)
	$w = StringLower(StringReplace($w, ChrW(228), "ae"))
	Local $l = StringSplit("jan|feb|mae|apr|mai|jun|jul|aug|sep|okt|nov|dez", "|", 2)
	Local $e = StringSplit("jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec", "|", 2)
	For $i = 0 To 11
		If StringLeft($w, 3) = $l[$i] Or StringLeft($w, 3) = $e[$i] Then Return $i + 1
	Next
	Return 0
EndFunc

; regulaerer Ausdruck fuer einen Namen, wie ihn ein Portal in Dateinamen schreiben kann: ae/oe/ue/ss oder
; a/o/u statt Umlaut bzw. sz, Leerzeichen und Bindestrich auch weggelassen oder als Unterstrich
Func NameMuster($name)
	Local $erg = "", $z = StringSplit(StringStripWS($name, 3), "", 2)
	For $c In $z
		Switch $c
			Case ChrW(228), ChrW(196)
				$erg &= "(?:" & ChrW(228) & "|ae|a)"
			Case ChrW(246), ChrW(214)
				$erg &= "(?:" & ChrW(246) & "|oe|o)"
			Case ChrW(252), ChrW(220)
				$erg &= "(?:" & ChrW(252) & "|ue|u)"
			Case ChrW(223)
				$erg &= "(?:" & ChrW(223) & "|ss)"
			Case " ", "-"
				$erg &= "[ _-]?"
			Case Else
				$erg &= StringRegExp($c, "[A-Za-z0-9]") ? $c : "\" & $c
		EndSwitch
	Next
	Return $erg
EndFunc

; in der Hauptschleife alle 2 s: neues, fertig geschriebenes PDF (keine .part-Datei mehr, Groesse 3 s
; unveraendert) verschieben; je Auftrag eines (mit [Portal] Mehrere=1 alle, je 30 min nach dem letzten),
; hoechstens 30 min lang
Func AblagenPruefen()
	$gAblagenGeprueft = TimerInit()
	Local $dl = DownloadOrdner(), $kandidat = False
	For $i = UBound($gAblagen) - 1 To 0 Step -1
		If TimerDiff($gAblagen[$i][2]) > 30 * 60000 Then
			AblageWeg($i)
		ElseIf $gAblagen[$i][4] <> "" Then
			$kandidat = True
		EndIf
	Next
	; ohne Kandidaten, dessen Groesse noch beobachtet wird, nur lesen, wenn Windows eine Aenderung meldet
	If Not DownloadGeaendert($dl) And Not $kandidat Then Return
	Local $t = TimerInit(), $jetzt = DownloadPdfs()
	If TimerDiff($t) > 300 Then Protokoll("Download-Ordner " & $dl & " lesen: " & Round(TimerDiff($t)) & " ms")
	For $i = UBound($gAblagen) - 1 To 0 Step -1
		For $f In StringSplit(StringTrimLeft(StringTrimRight($jetzt, 1), 1), "|", 2)
			If $f = "" Or StringInStr($gAblagen[$i][3], "|" & $f & "|") Then ContinueLoop
			If Not StringRegExp($f, $gAblagen[$i][5]) Then
				; einmal melden und dann wie vorher vorhanden behandeln
				Protokoll($gAblagen[$i][0] & ": neues PDF " & $f & " passt nicht zum Muster")
				$gAblagen[$i][3] &= $f & "|"
				ContinueLoop
			EndIf
			If FileExists($dl & "\" & $f & ".part") Then ContinueLoop
			Local $gr = FileGetSize($dl & "\" & $f), $alt = StringSplit($gAblagen[$i][4], ";", 2)
			If UBound($alt) < 3 Or $alt[0] <> $f Or Number($alt[1]) <> $gr Then
				$gAblagen[$i][4] = $f & ";" & $gr & ";" & TimerInit()
				ContinueLoop
			EndIf
			If $gr = 0 Or TimerDiff(Number($alt[2])) < 3000 Then ContinueLoop
			Local $neu = $gAblagen[$i][6], $zeit = $gAblagen[$i][7]
			; [Portal] Datum=: Datum des Dokuments aus den Klammern von Datei= (Laborbefund: Befunddatum), gilt beim
			; Einordnen wie ein Berichtszeitraum von einem Tag (Quelldatum, Jahr der Sicherheitskopie)
			Local $datum = DateiKlammern(Einst($gAblagen[$i][0], "Datum", ""), $f, $gAblagen[$i][5])
			If $zeit = "" And StringRegExp($datum, "^\d\d\.\d\d\.\d{4}$") Then $zeit = $datum & "-" & $datum
			If $neu <> "" Then
				$neu = DateiKlammern($neu, $f, $gAblagen[$i][5])
				Local $zr = StringInStr($neu, "{von}") ? PdfZeitraum($dl & "\" & $f) : ""
				If $zr <> "" Then $zeit = $zr
				$neu = NameMitZeitraum($neu, $zeit)
			EndIf
			Local $ziel = AblageName($gAblagen[$i][1], ($neu = "") ? $f : $neu)
			Local $verschoben = FileMove($dl & "\" & $f, $ziel)
			Protokoll($gAblagen[$i][0] & ": " & $f & ($verschoben ? " verschoben nach " : " nicht verschiebbar nach ") & $ziel)
			If $verschoben Then
				Local $pat = StringSplit($gAblagen[$i][8], @LF, 2)
				If UBound($pat) = 3 Then $ziel = DokEinordnen($gAblagen[$i][0], $ziel, $pat[0], $pat[1], $pat[2], $zeit, $gAblagen[$i][9])
				Hinweis($gAblagen[$i][0] & ": " & $f & " als " & $ziel & " abgelegt")
				; fuer andere Auftraege nicht mehr neu
				For $j = 0 To UBound($gAblagen) - 1
					$gAblagen[$j][3] &= $f & "|"
				Next
				; 17.12.26: [Portal] Mehrere=1 (Labor: oft mehrere Befunde je Abruf): Auftrag bleibt, weitere 30 min
				; ab diesem Download; sonst ist er mit dem einen PDF erledigt
				If Einst($gAblagen[$i][0], "Mehrere", "0") = "1" Then
					$gAblagen[$i][2] = TimerInit()
					$gAblagen[$i][4] = ""
				Else
					AblageWeg($i)
				EndIf
			EndIf
			ExitLoop
		Next
	Next
EndFunc

; hat sich im Download-Ordner seit dem letzten Aufruf etwas getan (neue, umbenannte, geloeschte Datei, andere
; Groesse)? Beim ersten Mal und wenn Windows den Ordner nicht ueberwachen kann: immer True
Func DownloadGeaendert($dl)
	If $gDlWache And $gDlWacheOrdner <> $dl Then
		DllCall("kernel32.dll", "bool", "FindCloseChangeNotification", "handle", $gDlWache)
		$gDlWache = 0
	EndIf
	If Not $gDlWache Then
		; 0x1 = FILE_NOTIFY_CHANGE_FILE_NAME, 0x8 = FILE_NOTIFY_CHANGE_SIZE, nur der Ordner selbst
		Local $r = DllCall("kernel32.dll", "handle", "FindFirstChangeNotificationW", "wstr", $dl, "bool", False, "dword", 0x9)
		If @error Or $r[0] = Ptr(-1) Or Not $r[0] Then Return True
		$gDlWache = $r[0]
		$gDlWacheOrdner = $dl
		Return True
	EndIf
	; 0 = WAIT_OBJECT_0: Aenderung gemeldet; dann fuer die naechste wieder scharf machen
	Local $w = DllCall("kernel32.dll", "dword", "WaitForSingleObject", "handle", $gDlWache, "dword", 0)
	If @error Then Return True
	If $w[0] <> 0 Then Return False
	DllCall("kernel32.dll", "bool", "FindNextChangeNotification", "handle", $gDlWache)
	Return True
EndFunc

; {1} ... {9} in $text: Klammern des regulaeren Ausdrucks $muster (aus Datei=) im Dateinamen $f, ohne Zeichen, die
; in Dateinamen nicht erlaubt sind; {k:Text} wird zu Text, wenn die Klammer k etwas enthaelt, sonst zu nichts
; (z.B. "Labor{1: kumulativ}" mit einer Klammer, die nur bei Kumulativbefunden "Kumulativ" faengt)
Func DateiKlammern($text, $f, $muster)
	If Not StringInStr($text, "{") Then Return $text
	Local $gr = StringRegExp($f, $muster, 1)
	If @error Then Return $text
	For $k = 1 To 9
		; nicht beteiligte Klammern am Ende fehlen im Ergebnis: dann leer
		Local $w = ($k <= UBound($gr)) ? StringRegExpReplace($gr[$k - 1], "[\\/:*?""<>|]+", "") : ""
		$text = StringRegExpReplace($text, "\{" & $k & ":([^}]*)\}", ($w = "") ? "" : "\1")
		$text = StringReplace($text, "{" & $k & "}", $w)
	Next
	Return $text
EndFunc

; Zielname, bei schon vorhandener Datei mit " (2)", " (3)" ...
Func AblageName($verz, $f)
	Local $ziel = $verz & "\" & $f, $stamm = StringRegExpReplace($f, "(?i)\.pdf$", ""), $k = 2
	While FileExists($ziel)
		$ziel = $verz & "\" & $stamm & " (" & $k & ").pdf"
		$k += 1
	WEnd
	Return $ziel
EndFunc

Func AblageWeg($i)
	Local $n = UBound($gAblagen)
	For $j = $i To $n - 2
		For $k = 0 To UBound($gAblagen, 2) - 1
			$gAblagen[$j][$k] = $gAblagen[$j + 1][$k]
		Next
	Next
	ReDim $gAblagen[$n - 1][10]
EndFunc

; steht dieser PC in der Komma-Liste $liste (gross/klein egal)?
Func PCInListe($liste)
	For $pc In StringSplit($liste, ",", 2)
		If StringStripWS($pc, 3) <> "" And StringStripWS($pc, 3) = @ComputerName Then Return True
	Next
	Return False
EndFunc

; Voreinstellungen je Portal: Seitentitel, Adresse des Benutzerskripts
Func PortalTitel($s)
	Return Einst($s, "Titel", ($s = "Labor") ? $defLaborTitel : $s)
EndFunc

Func PortalSkript($s)
	Return Einst($s, "Skript", ($s = "Labor") ? $defLaborSkript : $defSkriptBasis & $s & ".user.js")
EndFunc

; schickt den Auftrag ans Portal und verfolgt ihn; @extended = 1: keine Antwort vom Benutzerskript
Func PortalAuftrag($s, $portal, $nach, $vor, $geb)
	Local $nr = Random(1000, 9999, 1)
	; 6.12.26: Art "zeigen" (einmal getippt: nur bis zu den Kurven) bzw. "speichern" (zweimal getippt: auch herunterladen);
	; Dexcom: ist SpeichernAuf= gesetzt, auf den anderen PCs statt dessen "interaktiv" (interaktive Berichte, von dort
	; herunterladen, wie bis 5.12.26 auf diesen PCs); das Benutzerskript des Labors kennt keine Art
	Local $sp = Einst($s, "SpeichernAuf", ""), $art = "zeigen"
	If $gSpeichern Then $art = ($sp = "" Or PCInListe($sp)) ? "speichern" : "interaktiv"
	Local $url = $portal & "#mor=" & UrlKodiert($nach) & ";" & UrlKodiert($vor) & ";" & UrlKodiert($geb) & ";" _
			& UrlKodiert(Einst($s, "Kennung", "")) & ";" & $nr & ";" & UrlKodiert(@ComputerName) & ";" _
			& UrlKodiert($art) & ";" & UrlKodiert(Einst($s, "Tage", ""))
	Local $hFF = FirefoxOeffnen($url, PortalTitel($s), $s)
	If Not $hFF Then Return False
	Local $t = TimerInit(), $max = Int(Einst($s, "Zeit", $defLaborZeit)), $z = "", $pw = False, $code = False
	; Zwischenstaende abwarten; bleibt jede Meldung aus, laeuft das Benutzerskript nicht
	; $gemeldet: das Skript hat sich mindestens einmal gemeldet; laeuft danach die Zeit ab, fehlt es nicht
	Local $tippen = 0, $gemeldet = False, $enter = 0, $liste = 0, $selbst = False, $zeitraum = ""
	While TimerDiff($t) < $max
		Local $warte = ($z = "") ? PortalAntwortzeit($s) : $max - TimerDiff($t)
		; "passworttippen" bleibt stehen, wenn das Zeichen nicht im Feld ankam: nach 3 s noch einmal
		If $z = "passworttippen" Then $warte = 3000
		If $z = "enter" Then $warte = 6000
		If $z = "passwort" Then $warte = 3000
		Local $neu = FFZustand($hFF, $nr, $z, $warte)
		; andere Taste gedrueckt: nicht weiter warten (das Benutzerskript arbeitet im Firefox von selbst weiter),
		; ein noch kommendes PDF aber ablegen
		If @error Then
			If $code Or $selbst Then ToolTip("")
			Protokoll($s & ": Warten abgebrochen (andere Taste), zuletzt """ & $z & """")
			If $gemeldet Then AblageMerken($s, $nach, $vor, $geb, $zeitraum)
			Return True
		EndIf
		; "fertig|TT.MM.JJJJ-TT.MM.JJJJ": Zeitraum des Berichts fuer den Dateinamen (Name= {von}, {bis})
		Local $strich = StringInStr($neu, "|")
		If $strich Then
			$zeitraum = StringMid($neu, $strich + 1)
			$neu = StringLeft($neu, $strich - 1)
		EndIf
		If $neu = "" And ($z = "passworttippen" Or $z = "enter" Or $z = "passwort") Then $neu = $z
		; Anmeldung geht weiter: Hinweis zum Selbst-Anmelden weg
		If $selbst And $neu <> "passwort" And $neu <> "passworttippen" Then
			$selbst = False
			ToolTip("")
		EndIf
		If $neu <> "" Then $gemeldet = True
		; Fortschritt: nach jedem neuen Zustand noch mindestens 60 s, damit langsame Seiten (Glooko: Suche,
		; Auswahl, PDF) nicht kurz vor dem letzten Schritt an Zeit= scheitern
		If $neu <> "" And $neu <> $z And $max < TimerDiff($t) + 60000 Then $max = TimerDiff($t) + 60000
		$z = $neu
		Switch $z
			Case ""
				ExitLoop
			Case "passwort"
				; Firefox-Liste der gespeicherten Anmeldungen im Kennungsfeld aufklappen und die erste
				; waehlen; das Skript schickt die Anmeldung ab, sobald das Passwort drinsteht. Die Liste
				; erscheint nicht immer gleich: alle 3 s, hoechstens dreimal; dann den Menschen bitten
				If $liste < 3 Then
					If WinActive($hFF) Then
						$liste += 1
						Send("{DOWN}")
						Sleep(300)
						Send("{ENTER}")
					EndIf
				ElseIf Not $selbst Then
					$selbst = True
					$max = TimerDiff($t) + 180000
					HinweisStehend($s & ": bitte im Firefox anmelden (gespeicherte Anmeldung aus der Liste unter ""Username"" waehlen); " & _
							"danach geht es von selbst weiter")
				EndIf
				$pw = True
			Case "passworttippen"
				; wie "passwort", aber Firefox oeffnet seine Liste erst bei echtem Tippen: das letzte Zeichen
				; der Kennung nachtippen, dann den ersten (darauf gefilterten) Eintrag waehlen
				Local $kennung = Einst($s, "Kennung", "")
				If $tippen < 3 And WinActive($hFF) And $kennung <> "" Then
					$tippen += 1
					; das Skript setzt den Fokus ins Feld
					Sleep(300)
					Send("{END}")
					Send(StringRight($kennung, 1), 1)
					Sleep(700)
					Send("{DOWN}")
					Sleep(300)
					Send("{ENTER}")
				EndIf
				$pw = True
			Case "code"
				; Zwei-Faktor-Anmeldung: der Mensch tippt den Code aus der Mail ein und bestaetigt
				If Not $code Then
					$code = True
					$max = TimerDiff($t) + 300000
					HinweisStehend($s & ": bitte den Code aus der Mail eingeben und bestaetigen (""Bestaetigen und Anmelden"" bzw. ""Fortfahren"")")
				EndIf
			Case "enter"
				; das Skript hat einem Knopf den Fokus gegeben, der nur auf eine echte Benutzeraktion reagiert
				; (Glooko "PDF erstellen"); alle 6 s, hoechstens fuenfmal. Hat ein Popup (z.B. Kontextmenue)
				; den Fokus, ist Firefox nicht aktiv: dann erst wieder aktivieren
				If $enter < 5 Then
					If Not WinActive($hFF) Then
						WinActivate($hFF)
						WinWaitActive($hFF, "", 1)
					EndIf
					If WinActive($hFF) Then
						$enter += 1
						Send("{ENTER}")
					EndIf
				EndIf
			Case "anmelden", "suche", "land", "zweifaktor", "patient"
				If $code Then ToolTip("")
			; Bericht ueber den Druckdialog von Firefox als PDF (EasyView): Druckvorschau und "Speichern unter"
			Case "drucken"
				Return PortalDrucken($s, $hFF, $nach, $vor, $geb, $zeitraum)
			; "gedruckt" kann "fertig" so schnell folgen, dass dieses nie im Titel zu sehen war
			Case "fertig", "gedruckt"
				AblageMerken($s, $nach, $vor, $geb, $zeitraum)
				Return True
			; 6.12.26: nur gezeigt; ein danach von Hand heruntergeladener Bericht wird trotzdem abgelegt
			Case "gezeigt"
				AblageMerken($s, $nach, $vor, $geb, $zeitraum)
				Return True
			Case "liste"
				Return Meldung("Kein " & $nach & ", " & $vor & " mit Geburtsdatum " & $geb & ", Suchliste angezeigt")
			Case "nichts"
				Return Meldung($s & ": kein Patient " & $nach & " " & $vor)
			Case "keinedaten"
				Return Meldung($s & ": fuer " & $nach & ", " & $vor & " keine Daten")
			Case "ohnekennung"
				Return Meldung($s & ": keine Kennung ([" & $s & "] Kennung= in der INI), bitte selbst anmelden")
			Case "anmeldefehler"
				Return Meldung($s & ": Anmeldung abgelehnt; bitte selbst anmelden (nicht wiederholt probieren, sonst Sperre)")
			Case Else
				Return Meldung($s & ": " & $z)
		EndSwitch
	WEnd
	If $code Or $selbst Then ToolTip("")
	If $pw Then Return Meldung("Bitte im Firefox anmelden (kein gespeichertes Passwort?)")
	If Not $gemeldet Then Return SetExtended(1, False)
	; PDF evtl. doch erstellt (Fertigmeldung verpasst): ein noch erscheinendes trotzdem ablegen
	If $z = "enter" Or $z = "patient" Then AblageMerken($s, $nach, $vor, $geb, $zeitraum)
	Return Meldung($s & ": Zeitueberschreitung" & (($z = "") ? "" : " (zuletzt: " & $z & ")"))
EndFunc

; "drucken": das Benutzerskript hat den Druck der Seite ausgeloest. In der Druckvorschau von Firefox wird
; "Speichern" ([Portal] Speichern= als x,y im Fensterinneren, negativ = vom rechten bzw. unteren Rand) nur
; angeklickt, wenn Firefox zuletzt "Als PDF speichern" benutzt hat (sonst ginge es auf Papier), sonst klickt der
; Mensch; im Fenster "Speichern unter" traegt MOReiter dann Ablage= und Name= (mit {von}, {bis}) ein
Func PortalDrucken($s, $hFF, $nach, $vor, $geb, $zeitraum)
	Local $verz = StringRegExpReplace(Einst($s, "Ablage", ""), "\\$", ""), $name = AblageNeuerName($s, $nach, $vor, $geb)
	If $verz = "" Or $name = "" Then Return Meldung($s & ": [" & $s & "] Ablage= und Name= fehlen")
	Local $ziel = AblageName($verz, NameMitZeitraum($name, $zeitraum))
	Local $dlg = "[REGEXPTITLE:^(Speichern unter|Save As)$; CLASS:#32770]", $h = 0
	Sleep(Int(Einst($s, "DruckWarten", "4000")))
	Local $selbst = Not FirefoxDruckerPdf()
	If Not $selbst Then
		; "Speichern" geht erst, wenn die Vorschau fertig ist: bis zu sechsmal alle 4 s
		Local $p = SmartPixPunkt($hFF, Einst($s, "Speichern", "-272,-121")), $ok = Not @error, $alt = MouseGetPos()
		Opt("MouseCoordMode", 1)
		For $k = 1 To 6
			If Not $ok Or Not WinActive($hFF) Then ExitLoop
			MouseClick("left", $p[0], $p[1], 1, 0)
			MouseMove($alt[0], $alt[1], 0)
			$h = WinWait($dlg, "", 4)
			If $h Then ExitLoop
		Next
		$selbst = Not $h
	EndIf
	If $selbst Then
		HinweisStehend($s & ": bitte in der Druckvorschau Ziel ""Als PDF speichern"" waehlen und ""Speichern"" klicken; " & _
				"Name und Ordner traegt MOReiter dann ein")
		$h = WinWait($dlg, "", 180)
	EndIf
	If Not $h Then
		ToolTip("")
		Return Meldung($s & ": Fenster ""Speichern unter"" nicht erschienen")
	EndIf
	ToolTip("")
	WinActivate($h)
	WinWaitActive($h, "", 3)
	; der Cursor steht beim Oeffnen im Feld "Dateiname" (mit markiertem Vorschlag): wie von Hand alles markieren
	; und den ganzen Pfad einfuegen (ein per ControlSetText gesetzter Text kommt beim Dialog nicht an)
	If Not WinActive($h) Then Return Meldung($s & ": ""Speichern unter"" nicht aktiv, bitte selbst speichern als " & $ziel)
	Sleep(500)
	Send("^a")
	Einfuegen($ziel)
	; zuruecklesen laesst sich das Feld nicht verlaesslich; ob es geklappt hat, zeigt die Datei in der Ablage
	Sleep(500)
	If Not WinActive($h) Then Return Meldung($s & ": ""Speichern unter"" nicht aktiv, bitte selbst speichern als " & $ziel)
	Send("{ENTER}")
	If Not WinWaitClose($h, "", 10) Then Return Meldung($s & ": ""Speichern unter"" blieb offen, bitte selbst speichern als " & $ziel)
	Local $t = TimerInit()
	While Not FileExists($ziel) And TimerDiff($t) < 30000
		Sleep(500)
	WEnd
	If Not FileExists($ziel) Then Return Meldung($s & ": " & $ziel & " nicht angekommen (evtl. unter anderem Namen gespeichert)")
	; fertig geschrieben abwarten (Groesse 2 s unveraendert), dann wie DokimpKurz einordnen
	Local $gr = -1
	$t = TimerInit()
	While TimerDiff($t) < 30000
		Sleep(2000)
		If FileGetSize($ziel) = $gr And $gr > 0 Then ExitLoop
		$gr = FileGetSize($ziel)
	WEnd
	$ziel = DokEinordnen($s, $ziel, $nach, $vor, $geb, $zeitraum, $gPortalPid)
	Hinweis($s & ": als " & $ziel & " abgelegt")
	Return True
EndFunc

; [Portal] Einordnen=1 (sonst [Dokumente] Einordnen=): ein abgelegtes PDF weitergehend einordnen, in drei Stufen, die
; [Dokumente] einzeln ein- und ausschaltet (fehlt der Schluessel, gilt 1):
;   Sicherung=1         Sicherheitskopie nach Eingelesen=\Jahr (Jahr des Berichtsendes)
;   Datenbank=1         Eintrag in quelle wie DokimpKurz (tmbrie, dokprotlist, dokprotinh, dokprotvz; Mitarbeiter und
;                       Autor = PC-Name); nur mit Sicherung, der Eintrag verweist auf die Kopie
;   Patientenordner=1   nach Dok=\Pat_id verschieben; ohne Patientennummer (keine Datenbank von Medical Office) nach
;                       Dok=\Nachname, Vorname, TT.MM.JJJJ
; Die Patientennummer kommt vom Laufzettel-Link oder aus Medical Office (Name und Geburtsdatum eindeutig). Klappt
; etwas nicht, bleibt die Datei in der Ablage (Hinweis, eine schon angelegte Sicherheitskopie wird bei einem
; Datenbankfehler wieder geloescht); liefert den Pfad, unter dem die Datei jetzt liegt
Func DokEinordnen($s, $datei, $nach, $vor, $geb, $zeitraum, $pid = "")
	If Einst($s, "Einordnen", Einst("Dokumente", "Einordnen", "0")) <> "1" Then Return $datei
	Local $sich = (Einst("Dokumente", "Sicherung", "1") = "1"), $ord = (Einst("Dokumente", "Patientenordner", "1") = "1")
	Local $db = $sich And (Einst("Dokumente", "Datenbank", "1") = "1")
	If $pid = "" Then $pid = $gLinkPid
	If $pid = "" And ($db Or $ord) Then
		Local $nr = MOPatNr($nach, $vor, $geb)
		If Not @error Then
			$pid = $nr
		ElseIf $db Then
			Return DokNicht($s, $datei, "Patientennummer nicht eindeutig (" & $nr & ")")
		EndIf
	EndIf
	Local $name = StringRegExpReplace($datei, "^.*\\", ""), $von = "", $bis = ""
	; Zeitraum des Berichts: sein Ende ist das Quelldatum und bestimmt das Jahr der Sicherheitskopie
	Local $zr = StringRegExp($zeitraum, "^(\d\d)\.(\d\d)\.(\d{4})-(\d\d)\.(\d\d)\.(\d{4})$", 1)
	If Not @error Then
		$von = $zr[2] & "-" & $zr[1] & "-" & $zr[0]
		$bis = $zr[5] & "-" & $zr[4] & "-" & $zr[3]
	EndIf
	Local $kopie = ""
	If $sich Then
		Local $svz = StringRegExpReplace(Einst("Dokumente", "Eingelesen", "p:\eingelesen"), "\\$", "") & "\" & (($bis = "") ? @YEAR : StringLeft($bis, 4))
		If Not FileExists($svz) Then DirCreate($svz)
		$kopie = AblageName($svz, $name)
		If Not FileCopy($datei, $kopie) Then Return DokNicht($s, $datei, "Sicherheitskopie nach " & $svz & " fehlgeschlagen")
		If $db Then
			Local $fehler = DokEintragen($s, $pid, $datei, $kopie, $svz, $nach, $vor, $geb, $von, $bis)
			If $fehler <> "" Then
				FileDelete($kopie)
				Return DokNicht($s, $datei, $fehler)
			EndIf
		EndIf
	EndIf
	If Not $ord Then Return $datei
	; ohne Patientennummer ein Ordner je Patient nach Name und Geburtsdatum
	Local $unter = ($pid <> "") ? $pid : StringStripWS(StringRegExpReplace($nach & ", " & $vor & ", " & $geb, '[\\/:*?"<>|]+', ""), 7)
	Local $dvz = StringRegExpReplace(Einst("Dokumente", "Dok", "p:\dok"), "\\$", "") & "\" & $unter
	If Not FileExists($dvz) Then DirCreate($dvz)
	Local $ziel = AblageName($dvz, $name)
	If Not FileMove($datei, $ziel) Then Return DokNicht($s, $datei, "Verschieben nach " & $dvz & " fehlgeschlagen" & _
			($sich ? " (gesichert" & ($db ? " und eingetragen" : "") & " ist sie)" : ""))
	Return $ziel
EndFunc

Func DokNicht($s, $datei, $grund)
	MsgBox(48, "MOReiter", $s & ": " & $datei & @CRLF & "nicht eingeordnet: " & $grund, 60)
	Return $datei
EndFunc

; die Eintraege, die DokimpKurz beim Einordnen in quelle macht, alle oder keiner (Transaktion); "" oder der Fehler
Func DokEintragen($s, $pid, $datei, $kopie, $svz, $nach, $vor, $geb, $von, $bis)
	Local $cn = DBVerbinden("quelle")
	If @error Then Return $cn
	$gComFehler = ""
	$cn.BeginTrans
	If $gComFehler <> "" Then Return DokZu($cn, "Datenbankfehler: " & $gComFehler)
	Local $name = StringRegExpReplace($kopie, "^.*\\", ""), $pc = StringLeft(@ComputerName, 15), $t = FileGetTime($datei, 0, 1)
	Local $laend = StringMid($t, 1, 4) & "-" & StringMid($t, 5, 2) & "-" & StringMid($t, 7, 2) & " " & StringMid($t, 9, 2) & ":" & StringMid($t, 11, 2) & ":" & StringMid($t, 13, 2)
	Local $d = StringSplit($geb, ".", 2), $gr = FileGetSize($datei), $jetzt = @YEAR & @MON & @MDAY & @HOUR & @MIN & @SEC
	Local $p = Int($pid), $l = "'" & $laend & "'"
	; Verzeichnis der Sicherheitskopie
	Local $f = ""
	Local $vz = DokWert($cn, "SELECT id FROM dokprotvz WHERE Verzeichnis='" & SqlText($svz) & "'")
	If @error Then Return DokZu($cn, $vz)
	If $vz = "" Then
		$f = DokSql($cn, "INSERT INTO dokprotvz(Verzeichnis) VALUES('" & SqlText($svz) & "')")
		If $f <> "" Then Return DokZu($cn, $f)
		$vz = DokWert($cn, "SELECT LAST_INSERT_ID()")
		If @error Then Return DokZu($cn, $vz)
	EndIf
	; Behandlungsfall wie DokimpKurz: der zur Aenderungszeit laufende, sonst der letzte davor, sonst der letzte
	$f = DokSql($cn, "INSERT INTO tmbrie(fid,pat_id,tm_pat_id,zeitpunkt,quelldatum,Pfad,Art,NAME,Autor,AktZeit,DokGroe,DokAenD,StByte,qs,qt) VALUES(" & _
			"COALESCE((SELECT MAX(fid) FROM faelle WHERE pat_id=" & $p & " AND " & $l & " BETWEEN bhfb AND bhfe1)," & _
			"(SELECT MAX(fid) FROM faelle WHERE pat_id=" & $p & " AND " & $l & ">bhfb),(SELECT MAX(fid) FROM faelle WHERE pat_id=" & $p & "))," & _
			$p & ",pidtm(" & $p & "),'" & $jetzt & "'," & (($bis = "") ? "NOW()" : "'" & $bis & "'") & ",'" & SqlText($kopie) & "','pdf','" & _
			SqlText($name) & "','" & SqlText($pc) & "',NOW()," & $gr & "," & $l & ",-11,zqsort(" & $l & "),zquart(" & $l & "))")
	If $f <> "" Then Return DokZu($cn, $f)
	$f = DokSql($cn, "INSERT INTO dokprotlist(kPatN,ntum,nImp,urspnm,Patientenname,Gebdat,Ort,Pat_ID,urspName,datName,lAend,groesse,Typ," & _
			"Mitarbeiter,PC,Benutzer,eingetragen,ZielVZID) VALUES(0,1,0,0,'" & SqlText(StringLeft($nach & ", " & $vor, 50)) & "','" & _
			$d[2] & "-" & $d[1] & "-" & $d[0] & "','',"  & $p & ",'" & SqlText($name) & "','" & SqlText($name) & "'," & $l & "," & $gr & _
			",'pdf','" & SqlText($pc) & "','" & SqlText($pc) & "','" & SqlText(StringLeft(@UserName, 15)) & "','" & $jetzt & "'," & $vz & ")")
	If $f <> "" Then Return DokZu($cn, $f)
	Local $id = DokWert($cn, "SELECT LAST_INSERT_ID()")
	If @error Then Return DokZu($cn, $id)
	$f = DokSql($cn, "INSERT INTO dokprotinh(dplbez,nr,Inhalt" & (($bis = "") ? "" : ",von,bis") & ") VALUES(" & $id & ",0,'" & SqlText($s) & "'" & _
			(($bis = "") ? "" : ",'" & $von & "','" & $bis & "'") & ")")
	Return DokZu($cn, $f)
EndFunc

; fuehrt $sql aus; "" oder der Fehler
Func DokSql($cn, $sql)
	$gComFehler = ""
	$cn.Execute($sql)
	Return ($gComFehler = "") ? "" : "Datenbankfehler: " & $gComFehler
EndFunc

; erster Wert der ersten Zeile, "" ohne Zeile; bei Fehler @error und der Fehler
Func DokWert($cn, $sql)
	$gComFehler = ""
	Local $rs = $cn.Execute($sql), $w = ""
	If $gComFehler <> "" Or Not IsObj($rs) Then Return SetError(1, 0, "Datenbankfehler: " & $gComFehler)
	If Not $rs.EOF Then $w = String($rs.Fields(0).Value)
	$rs.Close
	Return $w
EndFunc

; Transaktion abschliessen (ohne Fehler) bzw. zuruecknehmen, Verbindung schliessen
Func DokZu($cn, $fehler)
	$gComFehler = ""
	If $fehler = "" Then
		$cn.CommitTrans
		If $gComFehler <> "" Then $fehler = "Datenbankfehler: " & $gComFehler
	Else
		$cn.RollbackTrans
	EndIf
	$cn.Close
	Return $fehler
EndFunc

; True, wenn Firefox (prefs.js des zuletzt benutzten Profils) zuletzt auf "Als PDF speichern" gedruckt hat
Func FirefoxDruckerPdf()
	Local $basis = @AppDataDir & "\Mozilla\Firefox\Profiles", $such = FileFindFirstFile($basis & "\*"), $neu = "", $zeit = ""
	If $such = -1 Then Return False
	While 1
		Local $d = FileFindNextFile($such)
		If @error Then ExitLoop
		Local $f = $basis & "\" & $d & "\prefs.js"
		If Not FileExists($f) Then ContinueLoop
		If FileGetTime($f, 0, 1) > $zeit Then
			$zeit = FileGetTime($f, 0, 1)
			$neu = $f
		EndIf
	WEnd
	FileClose($such)
	If $neu = "" Then Return False
	Return StringRegExp(FileRead($neu), 'user_pref\("print_printer",\s*"Mozilla Save to PDF"\);')
EndFunc

; bietet Tampermonkey in einem neuen Firefox-Tab an und wartet, bis es eingeschaltet ist
Func AddOnEinrichten()
	Local $pol = TampermonkeyRichtlinie()
	If $pol <> "" Then Return Meldung("Bitte erst als Administrator " & $pol & " loeschen (oder das neue NVerb laufen " & _
			"lassen), Firefox neu starten und den Abruf wiederholen")
	If Not FirefoxTab(AddOnQuelle()) Then Return False
	HinweisStehend("Einmalig: im Firefox bei ""Tampermonkey hinzufuegen"" auf ""Hinzufuegen"" klicken")
	Local $t = TimerInit()
	While Not TampermonkeyDa()
		If TimerDiff($t) > 180000 Then Return Meldung("Tampermonkey wurde nicht hinzugefuegt")
		Sleep(500)
	WEnd
	BegruessungSchliessen()
	Return True
EndFunc

; nach dem Hinzufuegen oeffnet Tampermonkey seine Begruessungsseite auf tampermonkey.net, die erst um
; Einwilligung in Werbung bittet: diesen Tab (und den von addons.mozilla.org) gleich wieder schliessen.
; Erkannt am Titel des aktiven Tabs; bis 10 s warten, nach dem letzten Schliessen noch 3 s
Func BegruessungSchliessen()
	Local $muster = "[REGEXPTITLE:Mozilla Firefox$; CLASS:MozillaWindowClass]"
	Local $t = TimerInit(), $zu = 0, $letzt = 0
	While TimerDiff($t) < 10000 And $zu < 3
		If $zu > 0 And TimerDiff($letzt) > 3000 Then ExitLoop
		Local $h = WinGetHandle($muster)
		If Not @error And WinActive($h) And StringInStr(FFTitel($h), "Tampermonkey") Then
			Send("^w")
			$zu += 1
			$letzt = TimerInit()
			Sleep(500)
		EndIf
		Sleep(200)
	WEnd
	Sleep(500)
EndFunc

; oeffnet das Benutzerskript in einem neuen Tab (Tampermonkey zeigt dann seine Installationsseite) und
; wartet, bis diese verschwindet ("Installieren": Tampermonkey schliesst den Tab)
; [Aufrufe] Strg+Umsch+T=Skripte: Tampermonkey (falls noch nicht da) und die Benutzerskripte aller Portale mit
; Url= in der INI zum Installieren bzw. Aktualisieren anbieten, je Skript ein Tab; MOReiter wartet nicht auf den
; Klick (frueher nacheinander mit Warten auf den Titelwechsel: bei einem schon aktuellen Skript oder offen
; bleibendem Tab ging es oft erst nach dem Schliessen von Tabs weiter)
Func SkripteEinrichten()
	If Not ModifierLos() Then Return Meldung("Strg und Umschalt bitte loslassen")
	Local $portale = "", $quelle[3] = [$Ini, $IniPraxis, $IniVorgaben], $l
	For $datei In $quelle
		$l = IniReadSectionNames($datei)
		If @error Then ContinueLoop
		For $i = 1 To $l[0]
			If Einst($l[$i], "Url", "") = "" Or StringInStr("|" & $portale & "|", "|" & $l[$i] & "|") Then ContinueLoop
			$portale &= ($portale = "" ? "" : "|") & $l[$i]
		Next
	Next
	If $portale = "" Then Return Meldung("Keine Portale mit Url= in der INI")
	If Not TampermonkeyDa() And Not AddOnEinrichten() Then Return False
	Local $p = StringSplit($portale, "|", 2)
	For $k = 0 To UBound($p) - 1
		HinweisStehend("Benutzerskript " & ($k + 1) & "/" & UBound($p) & ": MOReiter " & $p[$k])
		Local $h = FirefoxTab(PortalSkript($p[$k]))
		If Not $h Then Return False
		LeerenTabSchliessen($h)
	Next
	HinweisStehend("Benutzerskripte geoeffnet (" & StringReplace($portale, "|", ", ") & "): in jedem Tab ""Installieren"" " & _
			"bzw. ""Aktualisieren"" klicken; ist ein Skript schon aktuell, den Tab einfach schliessen")
	AdlibRegister("HinweisWeg", 20000)
	Return True
EndFunc

; Tampermonkey zeigt seine Installationsseite in einem eigenen neuen Tab, der mit der Skriptadresse geoeffnete
; bleibt leer zurueck: sobald die Installationsseite vorn ist (bis 6 s), den Tab links davon schliessen, wenn er
; leer ist bzw. nur die Skriptadresse zeigt
Func LeerenTabSchliessen($h)
	Local $leer = "(?i)^(|Mozilla Firefox|Neuer Tab|New Tab|.*\.user\.js.*)$", $t = TimerInit()
	While StringRegExp(FFTitel($h), $leer)
		If TimerDiff($t) > 6000 Then Return
		Sleep(200)
	WEnd
	If Not WinActive($h) Then Return
	Send("^{PGUP}")
	Sleep(300)
	If StringRegExp(FFTitel($h), $leer) Then
		Send("^w")
	Else
		Send("^{PGDN}")
	EndIf
	Sleep(300)
EndFunc

Func SkriptEinrichten($s)
	Local $h = FirefoxTab(PortalSkript($s))
	If Not $h Then Return False
	HinweisStehend("Einmalig: im Firefox bei Tampermonkey auf ""Installieren"" klicken")
	; Installationsseite: der erste Titel, der 2 s stehen bleibt und nicht mehr die rohe Skriptadresse ist
	Local $t = TimerInit(), $seite = "", $seit = TimerInit(), $tt
	While TimerDiff($t) < 20000
		$tt = WinGetTitle($h)
		If $tt <> $seite Then
			$seite = $tt
			$seit = TimerInit()
		ElseIf TimerDiff($seit) > 2000 And Not StringInStr($tt, ".user.js") Then
			ExitLoop
		EndIf
		Sleep(200)
	WEnd
	While WinGetTitle($h) = $seite
		If TimerDiff($t) > 180000 Then Return Meldung("Benutzerskript ""MOReiter " & $s & """ wurde nicht installiert")
		Sleep(300)
	WEnd
	Sleep(1000)
	ToolTip("")
	Return True
EndFunc

; oeffnet $adr in einem neuen Firefox-Tab (bzw. startet Firefox damit), liefert das Fenster
; True, wenn zu Firefox ein Dialogfenster (z.B. "Speichern unter") offen ist: Tasten fuer Firefox kaemen dort an
Func FirefoxDialog($h)
	Local $pid = WinGetProcess($h), $l = WinList("[CLASS:#32770]")
	For $i = 1 To $l[0][0]
		If BitAND(WinGetState($l[$i][1]), 2) And WinGetProcess($l[$i][1]) = $pid Then Return True
	Next
	Return False
EndFunc

Func FirefoxTab($adr)
	Local $muster = "[REGEXPTITLE:Mozilla Firefox$; CLASS:MozillaWindowClass]"
	Local $h = WinGetHandle($muster)
	If @error Then
		ShellExecute("firefox.exe", '"' & $adr & '"')
		$h = WinWait($muster, "", 20)
		If Not $h Then Return Meldung("Firefox nicht gefunden")
		Return $h
	EndIf
	WinActivate($h)
	If Not WinWaitActive($h, "", 2) Then Return Meldung("Firefox laesst sich nicht aktivieren")
	If FirefoxDialog($h) Then Return Meldung("Firefox hat noch ein Fenster offen (z.B. ""Speichern unter""), bitte erst schliessen")
	Send("^t")
	Sleep(300)
	Einfuegen($adr)
	Send("{ENTER}")
	Return $h
EndFunc

; ist das Add-on Tampermonkey in einem der Firefox-Profile des Benutzers eingeschaltet? Massgeblich ist
; extensions.json ("active"), die .xpi kann auch von einem abgeschalteten oder entfernten Add-on stammen.
; Profile: alle Ordner unter Profiles\ und alle in profiles.ini genannten (auch ausserhalb, IsRelative=0)
Func TampermonkeyDa()
	Local $basis = @AppDataDir & "\Mozilla\Firefox\", $verz = ""
	Local $such = FileFindFirstFile($basis & "Profiles\*")
	If $such <> -1 Then
		While 1
			Local $d = FileFindNextFile($such)
			If @error Then ExitLoop
			If @extended Then $verz &= "|" & $basis & "Profiles\" & $d
		WEnd
		FileClose($such)
	EndIf
	Local $abschn = IniReadSectionNames($basis & "profiles.ini")
	If Not @error Then
		For $i = 1 To $abschn[0]
			Local $pfad = IniRead($basis & "profiles.ini", $abschn[$i], "Path", "")
			If $pfad = "" Then ContinueLoop
			$pfad = StringReplace($pfad, "/", "\")
			If IniRead($basis & "profiles.ini", $abschn[$i], "IsRelative", "1") = "1" Then $pfad = $basis & $pfad
			$verz &= "|" & $pfad
		Next
	EndIf
	For $v In StringSplit(StringTrimLeft($verz, 1), "|", 2)
		If $v <> "" And TampermonkeyAktiv($v & "\extensions.json") Then Return True
	Next
	Return False
EndFunc

; steht Tampermonkey in dieser extensions.json mit "active":true? Gesucht wird im ganzen Eintrag, bis zum
; naechsten Add-on ({"id":...), da defaultLocale mit langen Mitwirkendenlisten davor stehen kann
Func TampermonkeyAktiv($datei)
	Local $j = FileRead($datei)
	If @error Then Return False
	Local $p = StringInStr($j, '"id":"firefox@tampermonkey.net"')
	If $p = 0 Then Return False
	Local $ende = StringInStr($j, '{"id":"', 0, 1, $p + 10)
	Local $eintrag = ($ende > 0) ? StringMid($j, $p, $ende - $p) : StringMid($j, $p)
	Return StringInStr($eintrag, '"active":true') > 0
EndFunc

; eine Firefox-Unternehmensrichtlinie zu Tampermonkey (distribution\policies.json, frueher von NVerb angelegt)
; kann ein vom Benutzer installiertes Tampermonkey wieder entfernen; liefert ihren Pfad oder ""
Func TampermonkeyRichtlinie()
	Local $vz[3] = [EnvGet("ProgramW6432"), EnvGet("ProgramFiles(x86)"), @ProgramFilesDir]
	For $v In $vz
		If $v = "" Then ContinueLoop
		Local $pol = $v & "\Mozilla Firefox\distribution\policies.json"
		If StringInStr(FileRead($pol), "tampermonkey") Then Return $pol
	Next
	Return ""
EndFunc

; Adresse zum Installieren von Tampermonkey: [Labor] AddOn= (Pfad zu einer .xpi oder Adresse), sonst die
; Seite bei addons.mozilla.org; eine Datei wird als file:-Adresse geoeffnet, Firefox fragt dann nach
Func AddOnQuelle()
	Local $q = XpiDatei(Einst("Labor", "AddOn", ""))
	; keine Angabe, oder ein Ordner ohne .xpi darin
	If $q = "" Or (Not StringRegExp($q, "(?i)^https?://") And Not FileExists($q)) Then $q = "https://addons.mozilla.org/de/firefox/addon/tampermonkey/"
	If StringRegExp($q, "^[A-Za-z]:\\") Then Return "file:///" & StringReplace($q, "\", "/")
	If StringLeft($q, 2) = "\\" Then Return "file:" & StringReplace($q, "\", "/")
	Return $q
EndFunc

; [Allgemein] PdfText= darf auch ein Ordner sein (endet auf \ oder ist einer): dann pdftotext.exe darin
Func PdfTextDatei($p)
	If $p = "" Or (StringRight($p, 1) <> "\" And Not StringInStr(FileGetAttrib($p), "D")) Then Return $p
	Return StringRegExpReplace($p, "\\+$", "") & "\pdftotext.exe"
EndFunc

; [Labor] AddOn= darf auch ein Ordner sein (endet auf \ oder ist einer): dann die neueste tampermonkey*.xpi darin,
; sonst dort tampermonkey.xpi (Ziel fuer das Herunterladen in der Praxis-Abfrage); eine Datei oder Adresse bleibt
Func XpiDatei($p)
	If $p = "" Or StringRegExp($p, "(?i)^https?://") Then Return $p
	If StringRight($p, 1) <> "\" And Not StringInStr(FileGetAttrib($p), "D") Then Return $p
	Local $verz = StringRegExpReplace($p, "\\+$", ""), $neu = "", $zeit = ""
	Local $such = FileFindFirstFile($verz & "\tampermonkey*.xpi")
	If $such <> -1 Then
		While 1
			Local $f = FileFindNextFile($such)
			If @error Then ExitLoop
			If FileGetTime($verz & "\" & $f, 0, 1) > $zeit Then
				$zeit = FileGetTime($verz & "\" & $f, 0, 1)
				$neu = $verz & "\" & $f
			EndIf
		WEnd
		FileClose($such)
	EndIf
	Return ($neu <> "") ? $neu : $verz & "\tampermonkey.xpi"
EndFunc

; %-Kodierung (UTF-8) fuer den Teil hinter "#", ausser Buchstaben, Ziffern und . - _
Func UrlKodiert($s)
	Local $b = StringToBinary($s, 4), $r = ""
	For $i = 1 To BinaryLen($b)
		Local $c = Int(BinaryMid($b, $i, 1))
		If ($c >= 0x30 And $c <= 0x39) Or ($c >= 0x41 And $c <= 0x5A) Or ($c >= 0x61 And $c <= 0x7A) _
				Or $c = 0x2E Or $c = 0x2D Or $c = 0x5F Then
			$r &= Chr($c)
		Else
			$r &= "%" & Hex($c, 2)
		EndIf
	Next
	Return $r
EndFunc

; Link "moreiter:Zucker[:Pat_id];Nachname;Vorname;TT.MM.JJJJ;Markierung|Markierung..." vom Patientenlaufzettel (Klick
; auf eine Zucker-Markierung bzw. Alt+Z fuer alle): wie Strg+Z, aber mit dem Patienten und den Markierungen aus
; dem Link, also ohne Medical Office; die Teile sind percent-codiert (Windows-1252 wie die Seite). Danach wartet
; diese Instanz, bis die abgerufenen PDFs abgelegt sind, und laesst die letzte Meldung noch lesen.
; "moreiter:Taste:Strg+O[:Pat_id];Nachname;Vorname;TT.MM.JJJJ" (Alt+O, Alt+A, Alt+P, Alt+Umsch+L ... im Laufzettel):
; wie diese Taste in Medical Office, also der Befehl aus [Aufrufe], mit dem Patienten aus dem Link
Func LinkAufruf($url)
	$gLink = True
	AufrufeLaden()
	Local $r = LinkAusfuehren($url)
	ProtokollSchreiben()
	While UBound($gAblagen) > 0
		Sleep(2000)
		AblagenPruefen()
		If $gProtokoll <> "" Then ProtokollSchreiben()
	WEnd
	Sleep(4000)
	Return $r
EndFunc

Func LinkAusfuehren($url)
	; Firefox haengt manchmal einen Schraegstrich an
	Local $t = StringSplit(StringRegExpReplace(StringRegExpReplace($url, "(?i)^moreiter:/*", ""), "/+$", ""), ";", 2)
	If UBound($t) < 4 Then Return Meldung("MOReiter-Link unvollstaendig: " & $url)
	; nur diese Befehle: eine fremde Seite soll ueber den Link keine beliebigen Befehlszeilen starten koennen, bei
	; "Taste:" nur die in [Aufrufe] eingetragenen
	; "Zucker:Pat_id" (neuere Laufzettel), sonst sucht DokEinordnen die Patientennummer in Medical Office
	; 6.12.26: "Zucker2", "Taste2" = zweimal getippt (Zuckerportale auch herunterladen); Strg+Ue usw. fuer Umlaute;
	; "Menue" = Sprungmenue mit dem Patienten des Links
	Local $bef = StringRegExp(UrlDekodiert($t[0]), "(?i)^(Zucker(2?)|Taste(2?):(Strg\+(?:Umsch\+)?(?:Ae|Oe|Ue|[A-Z]))|Menue)(?::(\d+))?$", 1)
	If @error Then Return Meldung("MOReiter-Link: unbekannter Befehl " & UrlDekodiert($t[0]))
	If UBound($bef) > 4 Then $gLinkPid = String($bef[4])
	$gSpeichern = $gEinmalSpeichern Or (UBound($bef) > 1 And $bef[1] = "2") Or (UBound($bef) > 2 And $bef[2] = "2")
	$gLinkNach = StringStripWS(UrlDekodiert($t[1]), 3)
	$gLinkVor = StringStripWS(UrlDekodiert($t[2]), 3)
	$gLinkGeb = UrlDekodiert($t[3])
	If $gLinkNach = "" Or Not StringRegExp($gLinkGeb, "^\d\d\.\d\d\.\d{4}$") Then Return Meldung("MOReiter-Link: Name oder Geburtsdatum fehlt: " & $url)
	If $bef[0] = "Menue" Then Return SprungMenue("Link", Int($gLinkPid), $gLinkNach, $gLinkVor, $gLinkGeb)
	If StringLeft($bef[0], 6) <> "Zucker" Then
		Local $vk, $umsch, $tname
		If Not AufrufTaste($bef[3], $vk, $umsch, $tname) Then Return Meldung("MOReiter-Link: unbekannte Taste " & $bef[3])
		For $i = 0 To UBound($gAufrufe) - 1
			; Strg+Z (Zucker) braucht die Markierungen, die bringt nur der Zucker-Link mit
			If $gAufrufe[$i][0] = $tname And $gAufrufe[$i][3] <> "Zucker" Then Return AufrufBefehl($gAufrufe[$i][0], $gAufrufe[$i][3])
		Next
		Return Meldung("MOReiter-Link: " & $tname & " ist in [Aufrufe] nicht eingetragen")
	EndIf
	If UBound($t) < 5 Then Return Meldung("MOReiter-Link unvollstaendig: " & $url)
	For $m In StringSplit($t[4], "|", 2)
		Local $w = StringStripWS(UrlDekodiert($m), 3)
		If $w = "" Then ContinueLoop
		ReDim $gLinkMark[UBound($gLinkMark) + 1]
		$gLinkMark[UBound($gLinkMark) - 1] = $w
	Next
	Return Zucker()
EndFunc

; den Autostart richtet Einrichten.bat ein (Verknuepfung im Autostart-Ordner, [Allgemein] Autostart=0 in der
; Praxis-INI: keine). Eine Fassung vom 26.10.26 trug sich selbst unter HKCU ...\Run ein; ein Programm, das die
; Tastatur ueberwacht und sich selbst in den Autostart schreibt, haelt der Virenschutz (Avira) fuer einen Keylogger
; und entfernt es. Den Eintrag von damals wieder loeschen
Func AutostartAufraeumen()
	Local $k = "HKCU\Software\Microsoft\Windows\CurrentVersion\Run"
	If RegRead($k, "MOReiter") <> "" Then RegDelete($k, "MOReiter")
EndFunc

; Linkschema "moreiter:" fuer diesen Benutzer auf diese exe (bzw. dieses Skript) eintragen, ohne Adminrechte
Func LinkSchemaEintragen()
	Local $k = "HKCU\Software\Classes\moreiter"
	Local $befehl = '"' & @AutoItExe & '"' & (@Compiled ? "" : ' "' & @ScriptFullPath & '"') & ' "%1"'
	If RegRead($k & "\shell\open\command", "") = $befehl Then Return
	RegWrite($k, "", "REG_SZ", "URL:MOReiter")
	RegWrite($k, "URL Protocol", "REG_SZ", "")
	RegWrite($k & "\shell\open\command", "", "REG_SZ", $befehl)
EndFunc

; %XX-Folgen zurueck in Text, Bytes als Windows-1252
Func UrlDekodiert($s)
	Local $b = Binary(""), $i = 1
	While $i <= StringLen($s)
		Local $h = StringMid($s, $i + 1, 2)
		If StringMid($s, $i, 1) = "%" And StringRegExp($h, "^[0-9A-Fa-f]{2}$") Then
			$b &= BinaryMid(Binary(Int(Dec($h))), 1, 1)
			$i += 3
		Else
			$b &= StringToBinary(StringMid($s, $i, 1), 1)
			$i += 1
		EndIf
	WEnd
	Return BinaryToString($b, 1)
EndFunc

; Nachname, Vorname und Geburtsdatum aus der Seite "Personalien" des geoeffneten Patienten; sie liegt
; auch ohne F6 (unsichtbar unterhalb) im Fenster, sonst wird sie mit F6 kurz geholt
Func PatientDaten($hWnd, ByRef $nach, ByRef $vor, ByRef $geb)
	If $gLink Or $gFremd Then
		$nach = $gLinkNach
		$vor = $gLinkVor
		$geb = $gLinkGeb
		Return True
	EndIf
	If PersonalienLesen($hWnd, $nach, $vor, $geb) Then Return True
	; 9.11.26: sonst ueber die Pat_id aus dem versteckten Erinnerung-Fenster und die Datenbank, ohne F6 in MO
	Local $nr = MOOffenePatId($hWnd)
	If $nr > 0 And MOPatDatenNr($nr, $nach, $vor, $geb) Then Return True
	WinActivate($hWnd)
	If Not WinWaitActive($hWnd, "", 2) Then Return False
	TasteEinspeisen(0x75, False) ; F6
	Sleep(500)
	Local $ok = PersonalienLesen($hWnd, $nach, $vor, $geb)
	TasteEinspeisen(0x75, False)
	Return $ok
EndFunc

Func PersonalienLesen($hWnd, ByRef $nach, ByRef $vor, ByRef $geb)
	Local $liste = _WinAPI_EnumChildWindows($hWnd, False)
	If @error Then Return False
	$nach = FeldNeben($hWnd, $liste, "&Nachname")
	$vor = FeldNeben($hWnd, $liste, "&Vorname")
	$geb = FeldNeben($hWnd, $liste, "Geb&urtsdatum")
	If $nach = "" Or Not StringRegExp($geb, "^\d{1,2}\.\d{1,2}\.\d{4}$") Then Return False
	; wie im Portal: TT.MM.JJJJ
	Local $d = StringSplit($geb, ".", 2)
	$geb = StringFormat("%02d.%02d.%04d", Int($d[0]), Int($d[1]), Int($d[2]))
	Return True
EndFunc

; Text des Eingabefelds rechts neben der Beschriftung $text (Static) auf gleicher Hoehe
Func FeldNeben($hWnd, $liste, $text)
	For $i = 1 To $liste[0][0]
		If $liste[$i][1] <> "Static" Or _WinAPI_GetWindowText($liste[$i][0]) <> $text Then ContinueLoop
		Local $s = WinGetPos($liste[$i][0])
		If @error Then ContinueLoop
		Local $hEltern = _WinAPI_GetParent($liste[$i][0]), $best = 0, $bestX = 0
		For $j = 1 To $liste[0][0]
			If $liste[$j][1] <> "Edit" Or _WinAPI_GetParent($liste[$j][0]) <> $hEltern Then ContinueLoop
			Local $e = WinGetPos($liste[$j][0])
			If @error Or $e[0] <= $s[0] Or Abs(($e[1] + $e[3] / 2) - ($s[1] + $s[3] / 2)) > 12 Then ContinueLoop
			If $best = 0 Or $e[0] < $bestX Then
				$best = $liste[$j][0]
				$bestX = $e[0]
			EndIf
		Next
		; WM_GETTEXT, das liefert bei Eingabefeldern fremder Programme den Inhalt
		If $best Then Return StringStripWS(ControlGetText($hWnd, "", $best), 3)
	Next
	Return ""
EndFunc

; oeffnet $url im Firefox: im Tab mit dem Portal, falls der aktive oder einer der [Labor] Tabs letzten
; Tabs des vordersten Fensters es zeigt (von rechts her: Strg+9, dann Strg+Bild hoch), sonst in einem
; neuen Tab; laeuft Firefox nicht, wird er damit gestartet
Func FirefoxOeffnen($url, $titel, $s)
	Local $muster = "[REGEXPTITLE:Mozilla Firefox$; CLASS:MozillaWindowClass]"
	; Portalseite (Titel beginnt mit $titel oder lautet "Seite | $titel", z.B. "Patienten | YourLoops") oder eine
	; mit dem Fortschritt des Benutzerskripts
	Local $LaborTitel = "^((?:.* \| )?\Q" & $titel & "\E|MOR:)"
	; dort wartet das Benutzerskript noch (z.B. auf "PDF drucken/speichern") bzw. laeuft der Download: nicht
	; stoeren, statt dessen einen neuen Tab
	Local $belegt = "^MOR:\d+:(fertig|gedruckt)\b"
	Local $h = WinGetHandle($muster)
	If @error Then
		ShellExecute("firefox.exe", '"' & $url & '"')
		$h = WinWait($muster, "", 20)
		If Not $h Then Return Meldung("Firefox nicht gefunden")
		Return $h
	EndIf
	WinActivate($h)
	If Not WinWaitActive($h, "", 2) Then Return Meldung("Firefox laesst sich nicht aktivieren")
	If FirefoxDialog($h) Then Return Meldung("Firefox hat noch ein Fenster offen (z.B. ""Speichern unter""), bitte erst schliessen")
	Local $gefunden = StringRegExp(WinGetTitle($h), $LaborTitel) And Not StringRegExp(WinGetTitle($h), $belegt)
	If Not $gefunden Then
		Local $n = Int(Einst($s, "Tabs", $defLaborTabs)), $vorher = ""
		For $i = 1 To $n
			Send(($i = 1) ? "^9" : "^{PGUP}")
			Sleep(80)
			Local $tt = WinGetTitle($h)
			$gefunden = StringRegExp($tt, $LaborTitel) And Not StringRegExp($tt, $belegt)
			; gefunden, oder Titel unveraendert: ganz links angekommen (bzw. zwei gleiche Tabs, selten)
			If $gefunden Or $tt = $vorher Then ExitLoop
			$vorher = $tt
		Next
	EndIf
	If Not $gefunden Then
		Send("^t")
		Sleep(300)
	EndIf
	; Adresszeile: Strg+L, Adresse, Enter
	Send("^l")
	Sleep(150)
	Einfuegen($url)
	Send("{ENTER}")
	Return $h
EndFunc

; fuegt $txt auf einmal per Zwischenablage ein und stellt deren Text danach wieder her; enthaelt die
; Zwischenablage etwas anderes als Text (z.B. ein Bild), das sonst verloren ginge, wird statt dessen
; schnell getippt
Func Einfuegen($txt)
	Local $alt = ClipGet(), $fehler = @error
	; @error 1 = leer, 2 = kein Text, 3/4 = nicht lesbar
	If $fehler >= 2 Then
		; anderes als Text (Bild, Dateien ...): alle Formate sichern und danach wiederherstellen
		Local $sich = AblageSichern()
		If Not @error Then
			ClipPut($txt)
			Send("^v")
			Sleep(200)
			AblageZurueck($sich)
			Return
		EndIf
		Local $verz = Opt("SendKeyDelay", 0)
		Send($txt, 1)
		Opt("SendKeyDelay", $verz)
		Return
	EndIf
	ClipPut($txt)
	Send("^v")
	; erst wiederherstellen, wenn Firefox eingefuegt hat
	Sleep(200)
	If $fehler = 0 Then ClipPut($alt)
	If $fehler = 1 Then ClipPut("")
EndFunc

; Inhalt der Zwischenablage in allen Formaten mit Speicherblock (Text, Bilder als DIB, Dateilisten, HTML ...)
; als Array [Format, Daten]; GDI-Formate (Bitmap, Metafile, Palette) erzeugt Windows beim Zurueckschreiben aus
; den uebrigen. @error, wenn die Zwischenablage nicht zu oeffnen war
Func AblageSichern()
	Local $erg[0][2]
	Local $r = DllCall("user32.dll", "bool", "OpenClipboard", "hwnd", 0)
	If @error Or Not $r[0] Then Return SetError(1, 0, $erg)
	Local $fmt = 0, $n = 0
	While 1
		$r = DllCall("user32.dll", "uint", "EnumClipboardFormats", "uint", $fmt)
		If @error Or $r[0] = 0 Then ExitLoop
		$fmt = $r[0]
		; CF_BITMAP, CF_METAFILEPICT, CF_PALETTE, CF_ENHMETAFILE, CF_OWNERDISPLAY, CF_DSP...
		If $fmt = 2 Or $fmt = 3 Or $fmt = 9 Or $fmt = 14 Or ($fmt >= 0x80 And $fmt <= 0x8E) Then ContinueLoop
		Local $h = DllCall("user32.dll", "handle", "GetClipboardData", "uint", $fmt)
		If @error Or Not $h[0] Then ContinueLoop
		Local $gr = DllCall("kernel32.dll", "ulong_ptr", "GlobalSize", "handle", $h[0])
		If @error Or $gr[0] = 0 Then ContinueLoop
		Local $p = DllCall("kernel32.dll", "ptr", "GlobalLock", "handle", $h[0])
		If @error Or Not $p[0] Then ContinueLoop
		Local $daten = DllStructGetData(DllStructCreate("byte[" & $gr[0] & "]", $p[0]), 1)
		DllCall("kernel32.dll", "bool", "GlobalUnlock", "handle", $h[0])
		ReDim $erg[$n + 1][2]
		$erg[$n][0] = $fmt
		$erg[$n][1] = $daten
		$n += 1
	WEnd
	DllCall("user32.dll", "bool", "CloseClipboard")
	If $n = 0 Then Return SetError(2, 0, $erg)
	Return $erg
EndFunc

; 11.12.26: Inhalt einer RTF-Datei als "Rich Text Format" in die Zwischenablage (wie beim Kopieren aus LibreOffice)
; Aufruf in: MOReiter.BriefEinfuegenAblauf
Func AblageRtf($datei)
	Local $h = FileOpen($datei, 16)
	If $h = -1 Then Return False
	Local $b = FileRead($h)
	FileClose($h)
	If BinaryLen($b) < 10 Or BinaryToString(BinaryMid($b, 1, 5)) <> "{\rtf" Then Return False
	Local $fmt = DllCall("user32.dll", "uint", "RegisterClipboardFormatW", "wstr", "Rich Text Format")
	If @error Or Not $fmt[0] Then Return False
	Local $a[1][2] = [[$fmt[0], $b & Binary("0x00")]]
	Return AblageZurueck($a)
EndFunc

Func AblageZurueck($a)
	Local $r = DllCall("user32.dll", "bool", "OpenClipboard", "hwnd", 0)
	If @error Or Not $r[0] Then Return False
	DllCall("user32.dll", "bool", "EmptyClipboard")
	For $i = 0 To UBound($a) - 1
		Local $n = BinaryLen($a[$i][1])
		; 2 = GMEM_MOVEABLE
		Local $h = DllCall("kernel32.dll", "handle", "GlobalAlloc", "uint", 2, "ulong_ptr", $n)
		If @error Or Not $h[0] Then ContinueLoop
		Local $p = DllCall("kernel32.dll", "ptr", "GlobalLock", "handle", $h[0])
		If @error Or Not $p[0] Then ContinueLoop
		DllStructSetData(DllStructCreate("byte[" & $n & "]", $p[0]), 1, $a[$i][1])
		DllCall("kernel32.dll", "bool", "GlobalUnlock", "handle", $h[0])
		; gehoert danach der Zwischenablage
		DllCall("user32.dll", "handle", "SetClipboardData", "uint", $a[$i][0], "handle", $h[0])
	Next
	DllCall("user32.dll", "bool", "CloseClipboard")
	Return True
EndFunc

; Seitentitel ohne " - Mozilla Firefox"
Func FFTitel($h)
	Return StringRegExpReplace(WinGetTitle($h), "\s+\S\s+Mozilla Firefox$", "")
EndFunc

; wartet bis zu $ms auf den Titel "MOR:Nr:Zustand" mit einem anderen Zustand als $ausser, liefert ihn
; oder "" bei Zeitablauf; @error = 1: inzwischen kam eine andere Taste (die soll nicht warten muessen)
Func FFZustand($h, $nr, $ausser, $ms)
	Local $t = TimerInit(), $vor = "MOR:" & $nr & ":"
	While TimerDiff($t) < $ms
		If $gAufgabe <> "" Then Return SetError(1, 0, "")
		Local $tt = FFTitel($h)
		If StringLeft($tt, StringLen($vor)) = $vor Then
			Local $z = StringTrimLeft($tt, StringLen($vor))
			If $z <> $ausser Then Return $z
		EndIf
		Sleep(50)
	WEnd
	Return ""
EndFunc

; Strg+Alt+F1: Fenster mit der Hilfe (maximiert, aber ein normales Fenster: mit Alt+Tab kann man daneben etwas
; ausprobieren); ist es schon offen, holt Strg+Alt+F1 es nach vorn bzw. schliesst es, wenn es schon vorn ist.
; Der Text steht in MOReiter-Hilfe.txt (UTF-8), die beim Kompilieren in die exe eingebettet wird; was zwischen
; {FARBE} und {FARBE ENDE} steht (die Zusatzfunktionen), ist farbig hinterlegt.
; Das Fenster blockiert die Hauptschleife nicht, die Tasten fragt HilfePruefen ab.
Func Hilfe()
	If $gHilfe Then
		If WinActive($gHilfe) Then Return HilfeWeg()
		If BitAND(WinGetState($gHilfe), 16) Then WinSetState($gHilfe, "", @SW_RESTORE)
		HilfeNachVorn()
		Return True
	EndIf
	Local $datei = @TempDir & "\MOReiter-Hilfe.txt"
	FileInstall("MOReiter-Hilfe.txt", $datei, 1)
	; 256 = UTF-8
	Local $fh = FileOpen($datei, 256)
	If $fh = -1 Then Return Meldung("Hilfetext nicht gefunden")
	Local $txt = FileRead($fh)
	FileClose($fh)
	$gHilfe = GUICreate("MOReiter - Hilfe", 1000, 700, -1, -1, BitOR($WS_CAPTION, $WS_SYSMENU, $WS_MINIMIZEBOX))
	GUISetBkColor(0xFFFFFF, $gHilfe)
	GUISetState(@SW_MAXIMIZE, $gHilfe)
	Local $groesse = WinGetClientSize($gHilfe), $b = $groesse[0], $h = $groesse[1]
	$txt = HilfeBedingt($txt)
	$txt = StringRegExpReplace($txt, "\r?\n", @CRLF)
	$txt = StringReplace($txt, "{AUFRUFE}", AufrufeText())
	$txt = StringReplace($txt, "{TASTENTABELLE}", TastenTabelle())
	; Absaetze auf die Fensterbreite umbrechen (Rand, Bildlaufleiste und etwas Luft abgezogen)
	$txt = HilfeUmbrechen($txt, Int(($b - 40) / HilfeZeichenbreite()))
	; Stand und Pfad der exe unter der Ueberschrift (Titel und Unterstreichung bleiben oben)
	Local $z2 = StringInStr($txt, @CRLF, 0, 2)
	$txt = StringLeft($txt, $z2 + 1) & "Stand " & Stand() & " (" & @AutoItExe & ")" & @CRLF & StringMid($txt, $z2 + 2)
	; das RichEdit zaehlt einen Zeilenwechsel als ein Zeichen: Text mit @CR, darin die farbigen Bereiche merken
	$txt = StringReplace($txt, @CRLF, @CR)
	Local $farbe[0][2]
	While 1
		Local $a = StringInStr($txt, "{FARBE}" & @CR)
		If Not $a Then ExitLoop
		$txt = StringLeft($txt, $a - 1) & StringMid($txt, $a + 8)
		Local $e = StringInStr($txt, "{FARBE ENDE}" & @CR, 0, 1, $a)
		If Not $e Then $e = StringLen($txt) + 1
		$txt = StringLeft($txt, $e - 1) & StringMid($txt, $e + 13)
		ReDim $farbe[UBound($farbe) + 1][2]
		$farbe[UBound($farbe) - 1][0] = $a - 1
		$farbe[UBound($farbe) - 1][1] = $e - 1
	WEnd
	$gHilfeInhalt = $txt
	; Suchzeile oben: Strg+F setzt den Cursor hinein und faengt wieder oben an, Enter bzw. F3 suchen weiter
	GUICtrlCreateLabel("Suchen:", 8, 11, 60, 20)
	GUICtrlSetFont(-1, 10, 400, 0, "Consolas")
	$gHilfeSuch = GUICtrlCreateInput("", 72, 8, 280, 22)
	GUICtrlSetFont(-1, 10, 400, 0, "Consolas")
	GUICtrlCreateLabel("Strg+F suchen, Enter/F3 weiter   Bild auf/ab, Strg+Pos1/Ende   Strg+A alles   Alt+Tab daneben ausprobieren   " & _
			"Esc schlie" & ChrW(223) & "en", 362, 11, $b - 370, 20)
	GUICtrlSetFont(-1, 9, 400, 0, "Consolas")
	; schmale Raender, damit moeglichst viel auf einmal zu sehen ist
	$gHilfeText = _GUICtrlRichEdit_Create($gHilfe, "", 4, 36, $b - 6, $h - 38, _
			BitOR($ES_MULTILINE, $ES_READONLY, $ES_AUTOVSCROLL, $ES_NOHIDESEL, $WS_VSCROLL))
	_GUICtrlRichEdit_SetBkColor($gHilfeText, 0xFFFFFF)
	_GUICtrlRichEdit_SetText($gHilfeText, $txt)
	_GUICtrlRichEdit_SetSel($gHilfeText, 0, -1, True)
	_GUICtrlRichEdit_SetFont($gHilfeText, 10, "Consolas")
	; Zusatzfunktionen hell lila hinterlegt (Farbe als 0xBBGGRR)
	For $i = 0 To UBound($farbe) - 1
		_GUICtrlRichEdit_SetSel($gHilfeText, $farbe[$i][0], $farbe[$i][1], True)
		_GUICtrlRichEdit_SetCharBkColor($gHilfeText, 0xF7E8F0)
	Next
	; SetSel(..., True) hat die Markierung mit EM_HIDESELECTION dauerhaft versteckt (dann ging weder Strg+A noch
	; Umschalt+Pfeil sichtbar): wieder einschalten
	_SendMessage($gHilfeText, 0x043F, False) ; EM_HIDESELECTION
	_GUICtrlRichEdit_SetSel($gHilfeText, 0, 0)
	_GUICtrlRichEdit_ScrollToCaret($gHilfeText)
	$gHilfePos = 0
	$gHilfeAlles = GUICtrlCreateDummy()
	$gHilfeSuchen = GUICtrlCreateDummy()
	$gHilfeWeiter = GUICtrlCreateDummy()
	$gHilfeHoch = GUICtrlCreateDummy()
	$gHilfeRunter = GUICtrlCreateDummy()
	$gHilfeAnfang = GUICtrlCreateDummy()
	$gHilfeEnde = GUICtrlCreateDummy()
	$gHilfeZu = GUICtrlCreateDummy()
	Local $tasten[10][2] = [["^a", $gHilfeAlles], ["^f", $gHilfeSuchen], ["{F3}", $gHilfeWeiter], ["{ENTER}", $gHilfeWeiter], _
			["{PGUP}", $gHilfeHoch], ["{PGDN}", $gHilfeRunter], ["^{HOME}", $gHilfeAnfang], ["^{END}", $gHilfeEnde], _
			["{ESC}", $gHilfeZu], ["!{F4}", $gHilfeZu]]
	GUISetAccelerators($tasten, $gHilfe)
	HilfeNachVorn()
	_WinAPI_SetFocus($gHilfeText)
	Return True
EndFunc

; ein Programm im Hintergrund darf sein Fenster nicht ohne Weiteres nach vorn holen (es ginge hinter dem aktiven
; Fenster auf): kurz zuoberst, aktivieren, dann wieder normal, so dass Alt+Tab und andere Fenster wie gewohnt gehen
Func HilfeNachVorn()
	WinSetOnTop($gHilfe, "", 1)
	WinActivate($gHilfe)
	WinSetOnTop($gHilfe, "", 0)
EndFunc

; Breite eines Zeichens in Consolas 10 Punkt (wie im Hilfetext) in Pixeln
Func HilfeZeichenbreite()
	Local $dc = _WinAPI_GetDC(0)
	Local $font = _WinAPI_CreateFont(-Round(10 * _WinAPI_GetDeviceCaps($dc, 90) / 72), 0, 0, 0, 400, False, False, False, 1, 0, 0, 0, 0, "Consolas")
	Local $alt = _WinAPI_SelectObject($dc, $font)
	Local $groesse = _WinAPI_GetTextExtentPoint32($dc, "MMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMM")
	_WinAPI_SelectObject($dc, $alt)
	_WinAPI_DeleteObject($font)
	_WinAPI_ReleaseDC(0, $dc)
	Local $w = DllStructGetData($groesse, "X") / 100
	Return ($w > 3) ? $w : 8
EndFunc

; bricht die Absaetze des Hilfetexts auf $n Zeichen je Zeile neu um, damit breite Bildschirme genutzt werden:
; Fliesstext (Zeilen ohne Einzug und ohne doppelte Leerzeichen) und Tasten-Eintraege (Taste in den ersten 20
; Zeichen, Beschreibung ab Spalte 21, Fortsetzungszeilen mit 20 Leerzeichen eingerueckt; diese behalten den Einzug);
; Ueberschriften (vor ---- bzw. ====), Trennlinien, Tabellen (doppelte Leerzeichen im Text), anders eingerueckte
; Zeilen und Steuerzeilen ({...}) bleiben, wie sie sind; eine Zeile mit ~ am Anfang beginnt einen neuen Absatz
; (ohne Leerzeile davor), das ~ faellt weg; ebenso ~ nach dem Einzug in einem Tasten-Eintrag (neue eingerueckte Zeile)
Func HilfeUmbrechen($txt, $n)
	If $n < 60 Then Return StringRegExpReplace($txt, "(?m)^( {20})?~", "$1")
	Local $z = StringSplit($txt, @CRLF, 1 + 2), $erg = "", $i = 0, $anz = UBound($z)
	Local $einzug = "                    "
	While $i < $anz
		Local $l = $z[$i], $naechste = ($i + 1 < $anz) ? $z[$i + 1] : ""
		Local $art = HilfeZeilenart($l, $naechste)
		If $art = "fliess" Or $art = "taste" Or $art = "fort" Then
			; Absatz sammeln: Fliesstext mit weiteren Fliesstextzeilen, Tasten-Eintrag bzw. Fortsetzung mit Fortsetzungen
			Local $kopf = "", $text = StringRegExpReplace($l, "^~", "")
			If $art = "taste" Then
				$kopf = StringLeft($l, 20)
				$text = StringMid($l, 21)
			ElseIf $art = "fort" Then
				$kopf = $einzug
				$text = StringRegExpReplace(StringMid($l, 21), "^~", "")
			EndIf
			$i += 1
			While $i < $anz
				; mitten im Fliesstext ist keine Zeile eine Ueberschrift (die folgen auf eine Leerzeile), auch nicht die
				; letzte vor ---- (Erlaeuterung zwischen Ueberschrift und Linie)
				Local $k = HilfeZeilenart($z[$i], ($i + 1 < $anz And $art <> "fliess") ? $z[$i + 1] : "")
				If $art = "fliess" And $k = "fliess" And StringLeft($z[$i], 1) <> "~" Then
					$text &= " " & $z[$i]
				ElseIf $art <> "fliess" And $k = "fort" And StringMid($z[$i], 21, 1) <> "~" Then
					$text &= " " & StringMid($z[$i], 21)
				Else
					ExitLoop
				EndIf
				$i += 1
			WEnd
			$erg &= HilfeZeilen($kopf, ($art = "fliess") ? "" : $einzug, $text, $n)
		ElseIf StringRegExp($l, "^(-{10,}|={10,})$") Then
			; Trennlinien ueber die ganze Breite
			$erg &= StringReplace(StringFormat("%" & $n & "s", ""), " ", StringLeft($l, 1)) & @CRLF
			$i += 1
		Else
			$erg &= $l & @CRLF
			$i += 1
		EndIf
	WEnd
	Return StringTrimRight($erg, 2)
EndFunc

; "fliess", "taste", "fort" (Fortsetzung mit 20 Leerzeichen Einzug) oder "fest"
Func HilfeZeilenart($l, $naechste)
	If $l = "" Or StringLeft($l, 1) = "{" Or StringRegExp($l, "^(-{10}|={10})") Then Return "fest"
	; Ueberschrift: Zeile vor ---- bzw. ====, ausser sie beginnt mit ~ (Absatz)
	If StringRegExp($naechste, "^(-{10}|={10})") And StringLeft($l, 1) <> "~" Then Return "fest"
	If StringRegExp($l, "^ {20}\S") Then Return StringInStr(StringMid($l, 21), "  ") ? "fest" : "fort"
	If StringLeft($l, 1) = " " Then Return "fest"
	If StringLen($l) > 21 And StringMid($l, 20, 1) = " " And StringMid($l, 21, 1) <> " " And StringInStr(StringLeft($l, 20), "  ") _
			And Not StringInStr(StringMid($l, 21), "  ") Then Return "taste"
	If StringInStr($l, "  ") Then Return "fest"
	Return "fliess"
EndFunc

; $text in Zeilen zu hoechstens $n Zeichen, die erste mit $kopf, die weiteren mit $weiter davor
Func HilfeZeilen($kopf, $weiter, $text, $n)
	; $leer: in der Zeile steht noch kein Wort (ein zu langes Wort bekommt eine Zeile fuer sich)
	Local $erg = "", $zeile = $kopf, $leer = True
	For $w In StringSplit(StringStripWS($text, 7), " ", 2)
		If Not $leer And StringLen($zeile) + 1 + StringLen($w) > $n Then
			$erg &= $zeile & @CRLF
			$zeile = $weiter
			$leer = True
		EndIf
		$zeile &= ($leer ? "" : " ") & $w
		$leer = False
	Next
	Return $erg & $zeile & @CRLF
EndFunc

; Schliessen-Ereignis und die Tasten des Hilfefensters abfragen
Func HilfePruefen()
	Local $msg = GUIGetMsg(1)
	If $msg[1] <> $gHilfe Then Return
	If $msg[0] = $GUI_EVENT_CLOSE Then Return HilfeWeg()
	If $msg[0] <= 0 Then Return
	Local $imSuchfeld = (_WinAPI_GetFocus() = GUICtrlGetHandle($gHilfeSuch))
	Switch $msg[0]
		Case $gHilfeZu
			HilfeWeg()
		Case $gHilfeAlles
			If $imSuchfeld Then
				GUICtrlSendMsg($gHilfeSuch, $EM_SETSEL, 0, -1)
			Else
				_GUICtrlRichEdit_SetSel($gHilfeText, 0, -1)
			EndIf
		Case $gHilfeSuchen
			; Strg+F: ins Suchfeld, dessen Text markiert (ueberschreiben oder aendern), die naechste Suche beginnt oben
			$gHilfePos = 0
			GUICtrlSetState($gHilfeSuch, $GUI_FOCUS)
			GUICtrlSendMsg($gHilfeSuch, $EM_SETSEL, 0, -1)
		Case $gHilfeWeiter
			HilfeSuchen()
		Case $gHilfeHoch
			_GUICtrlRichEdit_ScrollLineOrPage($gHilfeText, "pu")
		Case $gHilfeRunter
			_GUICtrlRichEdit_ScrollLineOrPage($gHilfeText, "pd")
		Case $gHilfeAnfang, $gHilfeEnde
			Local $p = ($msg[0] = $gHilfeAnfang) ? 0 : StringLen($gHilfeInhalt)
			_GUICtrlRichEdit_SetSel($gHilfeText, $p, $p)
			_GUICtrlRichEdit_ScrollToCaret($gHilfeText)
	EndSwitch
EndFunc

; naechste Stelle des Suchworts hinter dem letzten Treffer (gross/klein egal), am Ende wieder von vorn;
; markiert und in den sichtbaren Bereich gerollt
Func HilfeSuchen()
	Local $wort = GUICtrlRead($gHilfeSuch)
	If $wort = "" Then
		GUICtrlSetState($gHilfeSuch, $GUI_FOCUS)
		Return
	EndIf
	Local $p = StringInStr($gHilfeInhalt, $wort, 0, 1, $gHilfePos + 1)
	If Not $p Then $p = StringInStr($gHilfeInhalt, $wort)
	If Not $p Then
		Hinweis("""" & $wort & """ nicht gefunden")
		Return
	EndIf
	$gHilfePos = $p
	_GUICtrlRichEdit_SetSel($gHilfeText, $p - 1, $p - 1 + StringLen($wort))
	_GUICtrlRichEdit_ScrollToCaret($gHilfeText)
EndFunc

Func HilfeWeg()
	If $gHilfeText Then _GUICtrlRichEdit_Destroy($gHilfeText)
	$gHilfeText = 0
	If $gHilfe Then GUIDelete($gHilfe)
	$gHilfe = 0
	Return True
EndFunc

; Strg+Alt+T: Medical Office nach vorn, F6 und Alt+T, bis T oder Strg/Alt losgelassen wird; dann F6
; und zurueck ins vorige Fenster. Die Tasten werden mit $Kennung eingespeist, nachdem Strg und Alt als
; losgelassen gemeldet sind, damit nicht Strg+Alt+F6 ankommt.
; 31.12.26: $klick = Mausklick auf das Schildchen (keine gehaltene Taste): zeigen, bis eine Taste oder Maustaste gedrueckt wird,
; hoechstens [Termine] KlickDauer= ms
Func Termine($klick = False)
	Local $hVorher = _WinAPI_GetForegroundWindow()
	Local $hWnd = MOZentrale()
	If @error Then Return MOStarten()
	ModifierAus()
	If $hVorher <> $hWnd Then
		WinActivate($hWnd)
		If Not WinWaitActive($hWnd, "", 2) Then Return Meldung("Medical Office laesst sich nicht aktivieren")
	EndIf
	Local $ms = Int(Einst("Termine", "Warten", $defTermineWarten))
	TasteEinspeisen(0x75, False) ; F6
	Sleep($ms)
	TasteEinspeisen(0x54, True) ; Alt+T
	If $klick Then
		; erst die eigenen eingespeisten Tasten durch den Hook lassen
		Sleep(100)
		Local $t0 = TimerInit(), $dauer = Int(Einst("Termine", "KlickDauer", "5000"))
		While TimerDiff($t0) < $dauer And TimerDiff($gTasteZeit) > TimerDiff($t0) And Not (Gedrueckt(1) Or Gedrueckt(2))
			Sleep(20)
		WEnd
		While Gedrueckt(1) Or Gedrueckt(2)
			Sleep(20)
		WEnd
	EndIf
	; T gilt als gehalten, solange der Hook kein Loslassen gesehen hat; die automatische Wiederholung
	; frischt $gGehaltenZeit auf, ohne sie (verschluckte Loslassen bei Fernsteuerung) nach 1 s Schluss
	While StrgAlt() And $gGehalten = 0x54 And TimerDiff($gGehaltenZeit) < 1000
		Sleep(20)
	WEnd
	TasteEinspeisen(0x75, False) ; F6
	; kam die Wiederholung erst nach mehr als 1 s, hat der Hook sie als neuen Druck vorgemerkt
	If $gAufgabe = "Termine" Then $gAufgabe = ""
	If $hVorher <> $hWnd And WinExists($hVorher) Then
		Sleep($ms)
		WinActivate($hVorher)
	EndIf
	Return True
EndFunc

; schickt die Taste $vk (mit Alt) als eigene, vom Hook durchgelassene Eingabe
Func TasteEinspeisen($vk, $mitAlt, $mitStrg = False)
	; 2 = KEYEVENTF_KEYUP
	If $mitStrg Then DllCall("user32.dll", "none", "keybd_event", "byte", 0xA2, "byte", 0, "dword", 0, "ulong_ptr", $Kennung)
	If $mitAlt Then DllCall("user32.dll", "none", "keybd_event", "byte", 0xA4, "byte", 0, "dword", 0, "ulong_ptr", $Kennung)
	DllCall("user32.dll", "none", "keybd_event", "byte", $vk, "byte", 0, "dword", 0, "ulong_ptr", $Kennung)
	DllCall("user32.dll", "none", "keybd_event", "byte", $vk, "byte", 0, "dword", 2, "ulong_ptr", $Kennung)
	If $mitAlt Then DllCall("user32.dll", "none", "keybd_event", "byte", 0xA4, "byte", 0, "dword", 2, "ulong_ptr", $Kennung)
	If $mitStrg Then DllCall("user32.dll", "none", "keybd_event", "byte", 0xA2, "byte", 0, "dword", 2, "ulong_ptr", $Kennung)
EndFunc

; Strg+Alt+U: die Liste im Container Karteikarte aktivieren, damit Pfeiltasten usw. dort wirken;
; ist keine sichtbar (z.B. auf dem Reiter ePAAbr), erst zum Krankenblatt wechseln
Func Unten()
	Local $hWnd, $hCtrl
	If Not HolLeiste($hWnd, $hCtrl) Then Return False
	WinActivate($hWnd)
	WinWaitActive($hWnd, "", 2)
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then
		If Not Reiter("Krankenblatt") Then Return False
		Sleep(Int(Einst("Filter", "Warten", $defFilterWarten)))
		$hGrid = KarteiListe($hWnd)
		If Not $hGrid Then Return Meldung("Keine Karteikarte gefunden")
	EndIf
	If Einst("Karteikarte", "Art", "Fokus") <> "Klick" Then
		ControlFocus($hWnd, "", $hGrid)
		If ControlGetHandle($hWnd, "", ControlGetFocus($hWnd)) = $hGrid Then Return True
	EndIf
	; Fokus hat nicht gegriffen oder Klick gewuenscht: in die markierte Zeile klicken, sonst in die
	; oberste, jeweils ganz links in die Datumsspalte (dort liegen keine Symbole)
	Local $g = WinGetPos($hGrid)
	If @error Then Return Meldung("Karteikarte nicht sichtbar")
	Opt("PixelCoordMode", 1)
	Local $y = $g[1] + $KbKopfHoehe + 8
	Local $m = PixelSearch($g[0] + 4, $g[1] + $KbKopfHoehe, $g[0] + 4, $g[1] + $g[3] - 3, $KbMarkiertFarbe, 6)
	If Not @error Then $y = $m[1] + 4
	Return KlickPunkt($hWnd, $g[0] + 20, $y, "Karteikarte verdeckt")
EndFunc

; die Liste im Krankenblatt-Container: die groesste sichtbare, die mit dem Fokus nur, wenn sie
; mindestens halb so gross ist (die Filterliste links ist ebenfalls ein TmoStringGrid in der
; Karteikarte und darf nicht gewinnen, nur weil sie den Fokus hat); MO haelt mehrere TKarteikarteForm
; vor, die sichtbare ist nicht immer die erste, z.B. nach einem Wechsel in ein anderes Programm und zurueck
Func KarteiListe($hWnd)
	Local $hFokus = ControlGetHandle($hWnd, "", ControlGetFocus($hWnd))
	If @error Or Not KarteiGrid($hFokus) Then $hFokus = 0
	; nur sichtbare Fenster, auch die Eltern muessen sichtbar sein
	Local $liste = _WinAPI_EnumChildWindows($hWnd, True)
	If @error Then Return 0
	Local $best = 0, $bestFlaeche = 0
	For $i = 1 To $liste[0][0]
		If $liste[$i][1] <> "TmoStringGrid" Or Not KarteiGrid($liste[$i][0]) Then ContinueLoop
		Local $p = WinGetPos($liste[$i][0])
		If @error Then ContinueLoop
		If $p[2] * $p[3] > $bestFlaeche Then
			$best = $liste[$i][0]
			$bestFlaeche = $p[2] * $p[3]
		EndIf
	Next
	If $hFokus And $hFokus <> $best Then
		Local $f = WinGetPos($hFokus)
		If Not @error And $f[2] * $f[3] * 2 >= $bestFlaeche Then Return $hFokus
	EndIf
	Return $best
EndFunc

; sichtbare Liste einer Karteikarte?
Func KarteiGrid($h)
	Return _WinAPI_GetClassName($h) = "TmoStringGrid" And _WinAPI_IsWindowVisible($h) _
			And _WinAPI_GetClassName(_WinAPI_GetParent($h)) = "TfrmKarteikarteControl"
EndFunc

; Strg+Umsch+G ([Aufrufe] Strg+Umsch+G=Datum): fragt ein Datum ab und blaettert die Liste der Karteikarte
; (neueste unten, das Datum steht nur in der ersten Zeile eines Tages) zur ersten Zeile ab diesem Datum und
; klickt sie an. Die Liste hat keine ansprechbaren Zeilen, daher: Datumsspalte per Texterkennung lesen
; (KarteiSeite), mit Bild auf/ab blaettern, erst mit wachsenden Spruengen, nach dem Ueberschiessen mit
; halbierten zurueck, bis das Datum im Bild ist oder zwischen zwei benachbarten Seiten liegt.
; [Karteikarte] ZeitAb, TypAb, TypBis = Spaltengrenzen in Pixeln vom linken Rand der Liste (s. KarteiZeilen)
Func KarteiDatum()
	Local $hWnd = MOZentrale()
	If @error Then Return MOStarten()
	If Not ModifierLos() Then Return Meldung("Strg und Umschalt bitte loslassen")
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return Meldung("Keine Karteikarte sichtbar")
	Local $ein = Rueckfrage("Zu welchem Datum bl" & ChrW(228) & "ttern?" & @CRLF & _
			"z.B. 3.5.24, 3.5.2024, 5.24 (Monatsanfang) oder 2024 (Jahresanfang)", $gKarteiDatum)
	If @error Then Return False
	Local $ziel = DatumEingabe($ein)
	If $ziel = "" Then Return Meldung("Datum nicht verstanden: " & $ein)
	$gKarteiDatum = $ein
	Return KarteiDatumZu($hWnd, $hGrid, $ziel)
EndFunc

; 13.12.26: Suchfeld ("Suchtext", TmoSearchEdit) der Karteikarte $hGrid: das sichtbare, das ueber der Liste liegt und sie
; waagrecht ueberlappt (jede Anwenderansicht hat ihr eigenes); 0 ohne
Func KarteiSuchfeld($hWnd, $hGrid)
	Local $liste = _WinAPI_EnumChildWindows($hWnd, True)
	If Not IsArray($liste) Then Return 0
	Local $g = WinGetPos($hGrid)
	If @error Then Return 0
	Local $best = 0, $bestAbst = 1000000
	For $i = 1 To $liste[0][0]
		If $liste[$i][1] <> "TmoSearchEdit" Or Not _WinAPI_IsWindowVisible($liste[$i][0]) Then ContinueLoop
		Local $p = WinGetPos($liste[$i][0])
		If @error Or $p[0] + $p[2] < $g[0] Or $p[0] > $g[0] + $g[2] Then ContinueLoop
		Local $abst = Abs($g[1] - ($p[1] + $p[3]))
		If $abst < $bestAbst Then
			$best = $liste[$i][0]
			$bestAbst = $abst
		EndIf
	Next
	Return $best
EndFunc

; 13.12.26: Kreuz rechts im Suchfeld $hSuch anklicken (leert den Filter), wenn ein Text darin steht
Func KarteiSuchfeldLeeren($hWnd, $hSuch)
	Local $hEdit = _WinAPI_GetWindow($hSuch, 5) ; GW_CHILD
	If Not $hEdit Or ControlGetText($hWnd, "", $hEdit) = "" Then Return
	Local $p = WinGetPos($hSuch), $q = WinGetPos($hEdit)
	If Not IsArray($p) Or Not IsArray($q) Or $p[2] - $q[2] < 8 Then Return
	ControlClick($hWnd, "", $hSuch, "left", 1, $p[2] - Int(($p[2] - $q[2]) / 2), Int($p[3] / 2))
EndFunc

; 13.12.26: schneller Weg zum Datum $ziel: Karteikarte nach $filter filtern (Suchfeld; Datum "TT.MM.JJ" oder ein Wort),
; in der kurzen Liste die Zeile vom $ziel suchen und anklicken, Filter mit dem Kreuz wieder leeren (Medical Office
; behaelt die markierte Zeile). Rueckgabe "" = erledigt, sonst Grund (dann blaettert der Aufrufer wie bisher)
Func KarteiFilterSuchen($hWnd, $hGrid, $filter, $ziel, $zielText)
	Local $hSuch = KarteiSuchfeld($hWnd, $hGrid)
	If Not $hSuch Then Return "kein Suchfeld"
	Local $hEdit = _WinAPI_GetWindow($hSuch, 5)
	If Not $hEdit Then Return "kein Suchfeld"
	Local $vorher = KarteiRuhig($hGrid)
	ControlFocus($hWnd, "", $hEdit)
	Send("^a")
	Send($filter, 1)
	Sleep(Int(Einst("Karteikarte", "FilterWarten", "400")))
	KarteiRuhig($hGrid)
	Local $seite, $erg = "nicht gefunden"
	KarteiSeite($hGrid, $seite)
	If Not @error And UBound($seite) > 0 Then
		$gZeileDatum = ""
		$erg = KarteiDatumSuchen($hWnd, $hGrid, $ziel, $zielText)
		If $erg = "" And $gZeileDatum <> $ziel Then $erg = "nicht gefunden"
	EndIf
	KarteiSuchfeldLeeren($hWnd, $hSuch)
	KarteiRuhig($hGrid)
	ControlFocus($hWnd, "", $hGrid)
	If $gAufrufProtokoll Then Protokoll("Filter """ & $filter & """: " & (($erg = "") ? "gefunden" : $erg))
	Return $erg
EndFunc

; 13.12.26: blaettert die Karteikarte $hGrid zum Datum $ziel (JJJJMMTT) und klickt die Zeile an (Rest von KarteiDatum,
; auch fuer BeispielSprung). Zuerst ueber das Suchfeld: gefiltert nach $filter (Vorgabe das Datum als TT.MM.JJ;
; [Karteikarte] Filter=0 schaltet das ab), erst wenn das nichts findet, Blaettern mit Texterkennung
Func KarteiDatumZu($hWnd, $hGrid, $ziel, $filter = "")
	Local $zielText = DatumText($ziel)
	$gTypPatNr = 0
	WinActivate($hWnd)
	WinWaitActive($hWnd, "", 2)
	ControlFocus($hWnd, "", $hGrid)
	HinweisStehend("Bl" & ChrW(228) & "ttere zum " & $zielText & " ...")
	Local $fehler = OcrBereit()
	If $fehler <> "" Then
		ToolTip("")
		Return Meldung("Texterkennung nicht gestartet: " & $fehler)
	EndIf
	$gSucheAbbruch = False
	$gSucheLaeuft = True
	Local $erg = "aus"
	If Einst("Karteikarte", "Filter", "1") = "1" Then
		If $filter = "" Then $filter = StringMid($ziel, 7, 2) & "." & StringMid($ziel, 5, 2) & "." & StringMid($ziel, 3, 2)
		$erg = KarteiFilterSuchen($hWnd, $hGrid, $filter, $ziel, $zielText)
	EndIf
	If $erg <> "" Then $erg = KarteiDatumSuchen($hWnd, $hGrid, $ziel, $zielText)
	$gSucheLaeuft = False
	OcrSpaeterBeenden()
	ToolTip("")
	If $erg <> "" Then Return Meldung($erg)
	Return True
EndFunc

; eigentliche Suche; Rueckgabe "" (gefunden und angeklickt, ggf. mit Hinweis) oder Fehlertext
Func KarteiDatumSuchen($hWnd, $hGrid, $ziel, $zielText)
	Local $seite, $richtung = 0, $schritt = 1, $gewechselt = False, $vorher = 0, $nachOben = 0
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Karteikarte nicht sichtbar"
	; Medical Office schreibt das Datum auch in die oberste sichtbare Zeile, wenn der Tag weiter oben beginnt
	Local $obersteZeile = $g[1] + $KbKopfHoehe + 25
	For $runde = 1 To 60
		If $gSucheAbbruch Then Return "Suche abgebrochen"
		Local $summe = KarteiSeite($hGrid, $seite)
		If @error Then Return $seite
		Local $n = UBound($seite)
		If $gAufrufProtokoll Then Protokoll("Strg+Umsch+G Runde " & $runde & ": " & $n & " Daten" & _
				(($n > 0) ? " " & $seite[0][0] & " - " & $seite[$n - 1][0] : "") & ", Schritt " & $schritt & " " & $richtung)
		; ganz oben bzw. unten angekommen: Seite hat sich nicht geaendert
		Local $amEnde = ($runde > 1 And $summe = $vorher)
		$vorher = $summe
		Local $neu = 0
		If $n = 0 Then
			; nur Zeilen eines einzigen (laengeren) Tages im Bild: weiter in der bisherigen Richtung, sonst abwaerts
			$neu = ($richtung = 0) ? 1 : $richtung
			If $amEnde Then $neu = -$neu
		ElseIf $ziel < $seite[0][0] Then
			$neu = -1
		ElseIf $ziel > $seite[$n - 1][0] Then
			$neu = 1
		Else
			; im Bild: erste Zeile mit Datum >= Ziel; ist es die oberste Zeile, kann der Tag (bzw. das Ziel) auch
			; darueber liegen: eine Seite hoeher nachsehen (ausser ganz oben in der Karteikarte)
			For $i = 0 To $n - 1
				If $seite[$i][0] < $ziel Then ContinueLoop
				If $seite[$i][1] < $obersteZeile And $nachOben < 5 Then
					$nachOben += 1
					KarteiBlaettern($hGrid, -1, 1)
					Local $neuSumme = KarteiSeite($hGrid, $seite)
					If @error Then Return $seite
					If $neuSumme <> $summe Then
						$vorher = 0
						$richtung = -1
						$schritt = 1
						$gewechselt = True
						ContinueLoop 2
					EndIf
				EndIf
				Return KarteiZeileKlicken($hWnd, $hGrid, $seite[$i][1], $seite[$i][0], $ziel, $zielText)
			Next
		EndIf
		If $n > 0 And $amEnde And $neu = $richtung Then
			; Anfang bzw. Ende der Karteikarte erreicht
			If $neu < 0 Then Return KarteiZeileKlicken($hWnd, $hGrid, $seite[0][1], $seite[0][0], $ziel, $zielText)
			Return KarteiZeileKlicken($hWnd, $hGrid, $seite[$n - 1][1], $seite[$n - 1][0], $ziel, $zielText, True)
		EndIf
		If $richtung <> 0 And $neu <> $richtung Then
			; ueberschossen: zurueck mit halbem Schritt; war es schon ein einzelner, liegt das Ziel zwischen
			; dieser und der benachbarten Seite: auf die untere und deren erstes Datum (das naechste nach dem Ziel)
			If $schritt = 1 Then
				If $neu = 1 Then
					KarteiBlaettern($hGrid, 1, 1)
					$summe = KarteiSeite($hGrid, $seite)
					If @error Then Return $seite
				EndIf
				If UBound($seite) = 0 Then Return "Kein Datum im Bild, bitte noch einmal versuchen"
				Return KarteiZeileKlicken($hWnd, $hGrid, $seite[0][1], $seite[0][0], $ziel, $zielText)
			EndIf
			$schritt = Int($schritt / 2)
			$gewechselt = True
		ElseIf $richtung <> 0 And Not $gewechselt Then
			$schritt = ($schritt < 64) ? $schritt * 2 : 64
		EndIf
		; erster Sprung: Zahl der Eintraege zwischen sichtbarer Seite und Ziel aus der Datenbank (wenn Strg+Umsch+F den
		; Patienten schon kennt), durch die Zeilen je Seite; danach wie gehabt verdoppeln bzw. halbieren
		If $runde = 1 And $gTypPatNr > 0 And $n > 0 And $neu <> 0 Then
			Local $sch = KarteiSchaetzung($hGrid, ($neu < 0) ? $seite[0][0] : $seite[$n - 1][0], $ziel)
			If $sch > 1 Then $schritt = $sch
		EndIf
		$richtung = $neu
		KarteiBlaettern($hGrid, $richtung, $schritt)
	Next
	Return "Datum " & $zielText & " nach 60 Versuchen nicht gefunden"
EndFunc

; klickt die Zeile in Hoehe $y (Bildschirm) in der Datumsspalte an; Hinweis, wenn es nicht genau das Ziel ist
Func KarteiZeileKlicken($hWnd, $hGrid, $y, $datum, $ziel, $zielText, $davor = False)
	; Strg+Umsch+F: nur die Stelle merken
	If $gNurSuchen Then
		$gTrefferY = $y
		$gTrefferDatum = $datum
		Return ""
	EndIf
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Karteikarte nicht sichtbar"
	If Not KarteiKlick($hWnd, $g[0] + 20, $y) Then Return $gMeldung
	$gZeileDatum = $datum ; 13.12.26: fuer KarteiFilterSuchen
	If $datum = $ziel Then
		Hinweis($zielText)
	ElseIf $davor Then
		Hinweis("Nach dem " & $zielText & " keine Eintr" & ChrW(228) & "ge mehr; letzter Tag " & DatumText($datum))
	ElseIf $datum > $ziel Then
		Hinweis("Am " & $zielText & " kein Eintrag; n" & ChrW(228) & "chster am " & DatumText($datum))
	Else
		Hinweis("Karteikarte beginnt am " & DatumText($datum))
	EndIf
	Return ""
EndFunc

; $anzahl Seiten auf ($richtung -1) bzw. ab (1) blaettern und warten, bis die Liste ruhig ist: zuerst ueber die
; Bildlaufleiste (WM_VSCROLL, bewegt nur die Ansicht, die Markierung bleibt, wo sie war); tut sich damit nichts,
; mit Bild auf/ab (das schiebt die Markierung mit)
Func KarteiBlaettern($hGrid, $richtung, $anzahl)
	Local $g = WinGetPos($hGrid)
	If @error Then Return
	Local $vorher = PixelChecksum($g[0], $g[1] + $KbKopfHoehe, $g[0] + $g[2] - 1, $g[1] + $g[3] - 1)
	If $gVScroll <> 0 Then
		For $i = 1 To $anzahl
			_WinAPI_PostMessage($hGrid, 0x115, ($richtung < 0) ? 2 : 3, 0) ; WM_VSCROLL, SB_PAGEUP / SB_PAGEDOWN
		Next
		If KarteiRuhig($hGrid) <> $vorher Then
			$gVScroll = 1
			Return
		EndIf
		; die Bildlaufleiste hat schon einmal gewirkt: dann ist hier nur Anfang bzw. Ende erreicht (Bild auf/ab
		; schoebe sonst die Markierung weiter und die Ansicht spraenge zu ihr zurueck)
		If $gVScroll = 1 Then Return
	EndIf
	Local $vk = ($richtung < 0) ? 0x21 : 0x22 ; VK_PRIOR, VK_NEXT
	For $i = 1 To $anzahl
		_WinAPI_PostMessage($hGrid, 0x100, $vk, 0) ; WM_KEYDOWN
		_WinAPI_PostMessage($hGrid, 0x101, $vk, 0xC0000001) ; WM_KEYUP
	Next
	If KarteiRuhig($hGrid) <> $vorher Then $gVScroll = 0
EndFunc

; wartet, bis sich die Liste nicht mehr aendert (hoechstens 3 s); Rueckgabe ihre Pruefsumme
Func KarteiRuhig($hGrid)
	Local $g = WinGetPos($hGrid)
	If @error Then Return 0
	Local $t = TimerInit(), $alt = 0, $gleich = 0
	Sleep(60)
	While TimerDiff($t) < 3000
		Local $s = PixelChecksum($g[0], $g[1] + $KbKopfHoehe, $g[0] + $g[2] - 1, $g[1] + $g[3] - 1)
		If $s = $alt Then
			$gleich += 1
			If $gleich >= 2 Then ExitLoop
		Else
			$gleich = 0
			$alt = $s
		EndIf
		Sleep(60)
	WEnd
	Return $alt
EndFunc

; Datumsspalte der sichtbaren Liste: $seite[n][2] = JJJJMMTT, Bildschirm-y (von oben nach unten), nur Zeilen mit
; Datum; Rueckgabe Pruefsumme (zum Erkennen von Anfang/Ende), bei Fehler @error und $seite = Text
Func KarteiSeite($hGrid, ByRef $seite)
	Local $z = 0
	Local $summe = KarteiZeilen($hGrid, $z)
	If @error Then
		$seite = $z
		Return SetError(1, 0, 0)
	EndIf
	Local $erg[0][2]
	For $i = 0 To UBound($z) - 1
		If $z[$i][0] = "" Then ContinueLoop
		Local $n = UBound($erg)
		ReDim $erg[$n + 1][2]
		$erg[$n][0] = $z[$i][0]
		$erg[$n][1] = $z[$i][3]
	Next
	$seite = $erg
	Return $summe
EndFunc

; Strg+Umsch+F ([Aufrufe] Strg+Umsch+F=Typ): fragt ein Typ-Kuerzel ab (Spalte "Typ", z.B. bd, rr, tb) und springt
; ab der markierten Zeile zum naechstaelteren Eintrag dieses Typs (ohne Markierung vom unteren Rand aus); gibt es
; keinen aelteren (z.B. weil man ganz oben anfaengt), sucht es nach unten und bleibt beim naechsten Druck mit
; demselben Typ dabei; "+" bzw. "-" vor dem Kuerzel erzwingt die Richtung. Zuerst sieht es im Bild nach; nur wenn
; dort nichts ist, fragt es die Datenbank (TypEintraege): gibt es keinen Eintrag des Typs, wird gar nicht
; geblaettert, sonst kennt es Tag und Uhrzeit und springt mit der Datumssuche (Strg+Umsch+G) direkt dorthin.
; Ohne Datenbank (oder bei einem dort unbekannten Kuerzel) blaettert es seitenweise (Esc bricht ab).
; [Karteikarte] TypBis = rechter Rand der Spalte "Typ" in Pixeln vom linken Rand der Liste,
; TypSeiten = hoechstens so viele Seiten ohne Datenbank
Func KarteiTyp()
	Local $hWnd = MOZentrale()
	If @error Then Return MOStarten()
	If Not ModifierLos() Then Return Meldung("Strg und Umschalt bitte loslassen")
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return Meldung("Keine Karteikarte sichtbar")
	Local $ein = Rueckfrage("Welcher Typ (Spalte ""Typ"")? z.B. bd, rr, tb; a:edm = beginnt mit edm, t:dmp = enth" & ChrW(228) & "lt dmp" & @CRLF & _
			"Gesucht wird ab der markierten Zeile nach oben, gibt es dort keinen mehr nach unten;" & @CRLF & _
			"+ davor: nach unten, - davor: nach oben (z.B. +a:edm)", $gKarteiTyp)
	If @error Then Return False
	; "+" / "-" = Richtung, "a:" = Anfang, "t:" = Teil des Typs (in beliebiger Reihenfolge)
	Local $typ = StringLower(StringStripWS($ein, 8)), $richtung = 0, $fest = False, $art = ""
	For $durchlauf = 1 To 2
		If StringLeft($typ, 1) = "+" Or StringLeft($typ, 1) = "-" Then
			$richtung = (StringLeft($typ, 1) = "+") ? 1 : -1
			$fest = True
			$typ = StringTrimLeft($typ, 1)
		EndIf
		If StringRegExp($typ, "^[at]:") Then
			$art = StringLeft($typ, 1)
			$typ = StringTrimLeft($typ, 2)
		EndIf
	Next
	If $typ = "" Then Return False
	$gTypArt = $art
	$gTypPatNr = 0
	Local $merk = (($art = "") ? "" : $art & ":") & $typ
	; derselbe Typ wie eben, da ging es (automatisch) nach unten, und die Markierung steht noch auf dem damals
	; gefundenen Eintrag: weiter nach unten, sonst wieder nach oben
	If $richtung = 0 Then
		$richtung = -1
		If $merk = $gKarteiTyp And $gTypRichtung = 1 And TimerDiff($gTypZeit) < 600000 Then
			Local $markiert, $ym = KarteiMarkiertY($hGrid, $markiert)
			If $markiert And Abs($ym - $gTypLetztY) < 6 Then $richtung = 1
		EndIf
	EndIf
	$gKarteiTyp = $merk
	$gTypRichtung = $richtung
	$gTypZeit = TimerInit()
	WinActivate($hWnd)
	WinWaitActive($hWnd, "", 2)
	ControlFocus($hWnd, "", $hGrid)
	HinweisStehend("Typ " & $typ & " wird gesucht ...")
	Local $fehler = OcrBereit()
	If $fehler <> "" Then
		ToolTip("")
		Return Meldung("Texterkennung nicht gestartet: " & $fehler)
	EndIf
	$gSucheAbbruch = False
	$gSucheLaeuft = True
	Local $erg = KarteiTypSuchen($hWnd, $hGrid, $typ, $richtung, $fest)
	$gSucheLaeuft = False
	OcrSpaeterBeenden()
	ToolTip("")
	If $erg <> "" Then
		; nichts angeklickt: die Ansicht wieder zur Markierung (Pfeil hin und zurueck; zuerst weg vom Rand, an dem
		; die Suche begann: unten -> erst hoch, oben -> erst runter)
		Local $vk1 = ($richtung < 0) ? 0x26 : 0x28, $vk2 = ($richtung < 0) ? 0x28 : 0x26
		_WinAPI_PostMessage($hGrid, 0x100, $vk1, 0)
		_WinAPI_PostMessage($hGrid, 0x101, $vk1, 0xC0000001)
		_WinAPI_PostMessage($hGrid, 0x100, $vk2, 0)
		_WinAPI_PostMessage($hGrid, 0x101, $vk2, 0xC0000001)
		Return Meldung($erg)
	EndIf
	Return True
EndFunc

Func KarteiTypSuchen($hWnd, $hGrid, $typ, $richtung, $fest)
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Karteikarte nicht sichtbar"
	Local $oben = $g[1] + $KbKopfHoehe, $unten = $g[1] + $g[3]
	Local $markiert, $ys = KarteiMarkiertY($hGrid, $markiert)
	If Not $markiert Then $ys = ($richtung < 0) ? $unten : $oben - 20
	Local $ys0 = $ys
	Local $vorher = 0, $liste = 0, $db = -1, $max = Int(Einst("Karteikarte", "TypSeiten", "300"))
	For $runde = 1 To $max
		Local $z = 0
		Local $summe = KarteiZeilen($hGrid, $z)
		If @error Then Return $z
		Local $n = UBound($z)
		If $gAufrufProtokoll Then Protokoll("Strg+Umsch+F Runde " & $runde & " " & (($richtung < 0) ? "aufw" : "abw") & _
				ChrW(228) & "rts ab y=" & $ys & ": " & KarteiZeilenText($z))
		; im Bild: der naechste ueber bzw. unter der Markierung
		Local $im = KarteiTypImBild($z, $ys, $richtung, $typ, $db = 0)
		If $im >= 0 Then Return KarteiTypKlicken($hWnd, $hGrid, $z[$im][3], $typ, KarteiZeilenTag($z, $im), $z[$im][1])
		; Datenbank, einmal
		If $db = -1 Then
			HinweisStehend("Typ " & $typ & ": Datenbank wird gefragt ...")
			$liste = TypEintraege($hWnd, $typ)
			$db = @error ? 0 : 1
			If $db = 0 And $gAufrufProtokoll Then Protokoll("Strg+Umsch+F ohne Datenbank: " & $liste)
			; ohne Datenbank genuegt ein gelesener Anfang: diese Seite noch einmal so ansehen
			If $db = 0 Then
				$im = KarteiTypImBild($z, $ys, $richtung, $typ, True)
				If $im >= 0 Then Return KarteiTypKlicken($hWnd, $hGrid, $z[$im][3], $typ, KarteiZeilenTag($z, $im), $z[$im][1])
			EndIf
			If $db = 1 Then
				If UBound($liste) = 0 Then Return "Keine Eintr" & ChrW(228) & "ge vom Typ " & $typ & " bei diesem Patienten (laut Datenbank)"
				If $gAufrufProtokoll Then
					; hoechstens die ersten und letzten 5
					Local $lt = "", $nl = UBound($liste)
					For $i = 0 To $nl - 1
						If $nl > 10 And $i = 5 Then $lt &= "...; "
						If $nl > 10 And $i >= 5 And $i < $nl - 5 Then ContinueLoop
						$lt &= $liste[$i][0] & " " & $liste[$i][1] & (($liste[$i][2] = "") ? "" : " (angeordnet " & $liste[$i][2] & " " & $liste[$i][3] & ")") & "; "
					Next
					Protokoll("Strg+Umsch+F: " & UBound($liste) & " Eintr" & ChrW(228) & "ge vom Typ " & $typ & ": " & $lt)
				EndIf
			EndIf
		EndIf
		If $db = 1 Then
			; Typ im Bild nicht gelesen (z.B. "xx"), aber laut Datenbank ein Eintrag zu Tag und Uhrzeit der Zeile
			$im = KarteiTypLeerImBild($z, $ys, $richtung, $liste)
			If $im >= 0 Then
				If $gAufrufProtokoll Then Protokoll("Strg+Umsch+F: Zeile " & $z[$im][1] & " mit nicht gelesenem Typ, laut Datenbank " & $typ)
				Return KarteiTypKlicken($hWnd, $hGrid, $z[$im][3], $typ, KarteiZeilenTag($z, $im), $z[$im][1])
			EndIf
			Local $j = -1
			If $richtung < 0 Then
				; Tag der markierten Stelle: letztes Datum im Bild auf deren Hoehe oder darueber; Eintraege dieses
				; Tages oberhalb der Markierung stehen im Bild und waren nicht dabei: der letzte davor
				Local $ds = "", $dsY = 0
				For $i = 0 To $n - 1
					If $z[$i][0] <> "" And $z[$i][3] <= $ys + 14 Then
						$ds = $z[$i][0]
						$dsY = $z[$i][3]
					EndIf
				Next
				; steht dieses Datum in der obersten Zeile, beginnt der Tag evtl. weiter oben (Medical Office wiederholt
				; das Datum dort): dann zaehlen auch dessen Eintraege bis zur Uhrzeit der obersten Zeile
				Local $tTop = ($dsY < $oben + 25) ? $z[0][1] : ""
				If $ds <> "" Then
					; angezeigt wird das Eintragsdatum (FDatum; das Anordnungsdatum kann davor liegen, z.B. b8 eingetragen am
					; 27.7., angeordnet am 14.7.; es dient nur als Ausweichdatum); davon das spaeteste vor dem Tag
					Local $bestD = "", $a = 0
					For $i = 0 To UBound($liste) - 1
						Local $k = 0, $dk = $liste[$i][0], $tk = $liste[$i][1]
						If ($dk < $ds Or ($tTop <> "" And $dk = $ds And $tk <= $tTop)) And $dk & $tk >= $bestD Then
							$bestD = $dk & $tk
							$j = $i
							$a = $k
						EndIf
					Next
					If $j >= 0 Then Return KarteiTypAnspringen($hWnd, $hGrid, $typ, $liste[$j][$a], $liste[$j][$a + 1], $liste[$j][2 - $a], $liste[$j][3 - $a], $liste, "letzter")
					If $fest Then Return "Kein " & ChrW(228) & "lterer Eintrag vom Typ " & $typ & " (laut Datenbank)"
					; keiner aelter: ab derselben Stelle nach unten
					$richtung = 1
					$gTypRichtung = 1
					If Not $markiert Then $ys = $oben - 20
					ContinueLoop
				EndIf
			Else
				; alles bis zur letzten Zeile im Bild ist geprueft: der erste Eintrag nach deren Tag und Uhrzeit
				Local $dl = "", $tl = ""
				For $i = 0 To $n - 1
					If $z[$i][0] <> "" Then $dl = $z[$i][0]
					If $z[$i][1] <> "" Then $tl = $z[$i][1]
				Next
				; ohne gelesene Uhrzeit: erst ab dem naechsten Tag (Eintraege desselben Tages weiter unten fehlen dann)
				If $tl = "" Then $tl = "99:99"
				If $dl <> "" Then
					; angezeigtes Datum (Eintragsdatum) und Uhrzeit nach der letzten Zeile im Bild; davon das frueheste
					Local $best = "", $b = 0
					For $i = 0 To UBound($liste) - 1
						Local $k = 0, $dk = $liste[$i][0], $tk = $liste[$i][1]
						If ($dk > $dl Or ($dk = $dl And $tk > $tl)) And ($j < 0 Or $dk & $tk < $best) Then
							$best = $dk & $tk
							$j = $i
							$b = $k
						EndIf
					Next
					If $j >= 0 Then Return KarteiTypAnspringen($hWnd, $hGrid, $typ, $liste[$j][$b], $liste[$j][$b + 1], $liste[$j][2 - $b], $liste[$j][3 - $b], $liste, "erster")
					Return "Kein neuerer Eintrag vom Typ " & $typ & " (laut Datenbank)"
				EndIf
			EndIf
		EndIf
		; gleich beim ersten Hochblaettern oben angekommen (Datum der obersten Zeile nicht gelesen): wie "kein aelterer",
		; also nach unten
		If $runde = 2 And $summe = $vorher And $richtung < 0 And Not $fest Then
			$richtung = 1
			$gTypRichtung = 1
			$ys = $markiert ? $ys0 : $oben - 20
			ContinueLoop
		EndIf
		If $runde > 1 And $summe = $vorher Then Return "Kein " & (($richtung < 0) ? ChrW(228) & "lterer" : "neuerer") & _
				" Eintrag vom Typ " & $typ & (($richtung < 0) ? " (Anfang" : " (Ende") & " der Karteikarte)"
		$vorher = $summe
		If $gSucheAbbruch Then Return "Suche abgebrochen"
		HinweisStehend("Typ " & $typ & ": Seite " & $runde & " (Esc bricht ab)")
		KarteiBlaettern($hGrid, $richtung, 1)
		$ys = ($richtung < 0) ? $unten : $oben - 20
	Next
	Return "Typ " & $typ & " auf " & $max & " Seiten nicht gefunden"
EndFunc

; im Bild der naechste Eintrag des Typs ueber ($richtung < 0) bzw. unter der Stelle $ys; $weich: auch ein gelesener
; Anfang von mindestens 5 Zeichen (TypAnfang; nur ohne Datenbank, die sonst bestaetigt); Rueckgabe Index oder -1
Func KarteiTypImBild($z, $ys, $richtung, $typ, $weich)
	Local $n = UBound($z)
	For $k = 0 To $n - 1
		Local $i = ($richtung < 0) ? $n - 1 - $k : $k
		If $richtung < 0 And $z[$i][3] >= $ys Then ContinueLoop
		If $richtung > 0 And $z[$i][3] <= $ys + 14 Then ContinueLoop
		If TypPasst($z[$i][2], $typ) Or ($weich And TypAnfang($z[$i][2], $typ)) Then Return $i
	Next
	Return -1
EndFunc

; wie KarteiTypImBild, aber fuer Zeilen ohne gelesenen Typ: die naechste ueber bzw. unter $ys, deren Tag und Uhrzeit
; ein Eintrag der Datenbankliste $liste (TypEintraege) hat; Rueckgabe Index oder -1
Func KarteiTypLeerImBild($z, $ys, $richtung, $liste)
	Local $n = UBound($z)
	For $k = 0 To $n - 1
		Local $i = ($richtung < 0) ? $n - 1 - $k : $k
		If $richtung < 0 And $z[$i][3] >= $ys Then ContinueLoop
		If $richtung > 0 And $z[$i][3] <= $ys + 14 Then ContinueLoop
		If $z[$i][2] <> "" Or $z[$i][1] = "" Then ContinueLoop
		Local $tag = KarteiZeilenTag($z, $i)
		If $tag = "" Then ContinueLoop
		For $m = 0 To UBound($liste) - 1
			If $liste[$m][0] = $tag And $liste[$m][1] = $z[$i][1] Then Return $i
		Next
	Next
	Return -1
EndFunc

; Tag der Zeile $i: ihr eigenes Datum oder das letzte darueber im Bild, sonst ""
Func KarteiZeilenTag($z, $i)
	For $k = $i To 0 Step -1
		If $z[$k][0] <> "" Then Return $z[$k][0]
	Next
	Return ""
EndFunc

; gelesene Zeilen fuers Protokoll: "y Datum Zeit Typ | ..."
Func KarteiZeilenText($z)
	Local $t = ""
	For $i = 0 To UBound($z) - 1
		$t &= $z[$i][3] & " " & $z[$i][0] & " " & $z[$i][1] & " " & $z[$i][2] & " | "
	Next
	Return $t
EndFunc

; zum Eintrag springen, den die Datenbank mit Tag $d um $t (HH:MM) kennt; zeigt die Karteikarte diesen Tag nicht
; oder dort keinen passenden Eintrag, mit dem anderen Datum ($d2, $t2: Anordnungs- bzw. Eintragsdatum) versuchen
Func KarteiTypAnspringen($hWnd, $hGrid, $typ, $d, $t, $d2, $t2, $liste, $wahl)
	Local $versuche[2][2] = [[$d, $t], [$d2, $t2]], $erg = ""
	For $v = 0 To 1
		If $versuche[$v][0] = "" Then ContinueLoop
		; angezeigtes Datum des naechstfrueheren Eintrags dieses Typs (s. KarteiTypTag)
		Local $dVor = ""
		For $i = 0 To UBound($liste) - 1
			Local $k = 0
			If $liste[$i][$k] < $versuche[$v][0] And $liste[$i][$k] > $dVor Then $dVor = $liste[$i][$k]
		Next
		$erg = KarteiTypTag($hWnd, $hGrid, $typ, $versuche[$v][0], $versuche[$v][1], $dVor, $wahl)
		If $erg = "" Then Return ""
		If $gAufrufProtokoll Then Protokoll("Strg+Umsch+F: " & $erg)
	Next
	Return $erg
EndFunc

; zum Tag $d blaettern (Datumssuche ohne Klick) und dort die Zeile des Typs um $t suchen und anklicken; $wahl:
; "erster" (Suche nach unten) bzw. "letzter" (nach oben) solcher Eintrag des Tages (Sammelimporte haben viele
; gleiche, z.B. zehn pdf um 22:37); $dVor: angezeigtes Datum des naechstfrueheren Eintrags dieses Typs laut
; Datenbank (Absicherung, s.u.). Jede Zeile gehoert zum letzten Datum darueber im Bild (Medical Office zeigt das
; Datum nicht nur in der ersten Zeile eines Tages, sondern auch in der obersten sichtbaren und mitunter
; mittendrin). Ablauf: zuerst zum Ende des Tages blaettern, an dem der gesuchte liegt (Anfang bzw. Ende), dann von
; dort aus durch den Tag; der erste Treffer mit Typ und Uhrzeit gilt. Gibt es keinen: der Typ mit der
; naechstliegenden Uhrzeit, dann ein Eintrag mit Typ und Uhrzeit an einem Tag zwischen $dVor und $d (laut Datenbank
; gibt es dort keinen, also fehlte nur das Datum seiner ersten Zeile, z.B. Magenta-Zeile), zuletzt nur die
; Uhrzeit, wenn sie eindeutig ist. Rueckgabe "" (angeklickt) oder Grund
Func KarteiTypTag($hWnd, $hGrid, $typ, $d, $t, $dVor = "", $wahl = "erster")
	$gNurSuchen = True
	Local $e = KarteiDatumSuchen($hWnd, $hGrid, $d, DatumText($d))
	$gNurSuchen = False
	If $e <> "" Then Return $e
	If $gTrefferDatum <> $d Then
		; das Datum des Tages wurde nicht gelesen (z.B. nur in einer Magenta-Zeile), die Datumssuche steht aber an
		; seiner Stelle (vor dem naechsten erkannten Tag): Typ und Uhrzeit an einem Tag zwischen dem vorigen Eintrag
		; dieses Typs ($dVor) und $d bzw. ueber dem ersten Datum gibt es laut Datenbank sonst nicht
		Local $z0 = 0
		KarteiZeilen($hGrid, $z0)
		If @error Then Return $z0
		If $gAufrufProtokoll Then Protokoll("Strg+Umsch+F am " & DatumText($d) & " " & $t & " (Tag nicht gelesen): " & KarteiZeilenText($z0))
		; Zeilen ueber dem ersten Datum zaehlen nur, wenn dieses nach $dVor liegt
		Local $erstes0 = ""
		For $i = 0 To UBound($z0) - 1
			If $z0[$i][0] <> "" Then
				$erstes0 = $z0[$i][0]
				ExitLoop
			EndIf
		Next
		Local $tag0 = ($erstes0 <> "" And $erstes0 <= $dVor) ? $erstes0 : "", $wahlI = -1
		For $i = 0 To UBound($z0) - 1
			If $z0[$i][0] <> "" Then $tag0 = $z0[$i][0]
			If $tag0 <> "" And ($tag0 <= $dVor Or $tag0 >= $d) Then ContinueLoop
			If Not (TypPasst($z0[$i][2], $typ) Or TypAnfang($z0[$i][2], $typ)) Or $z0[$i][1] <> $t Then ContinueLoop
			$wahlI = $i
			If $wahl = "erster" Then ExitLoop
		Next
		If $wahlI >= 0 Then Return KarteiTypKlicken($hWnd, $hGrid, $z0[$wahlI][3], $typ, $d, $t)
		Return "Laut Datenbank Typ " & $typ & " am " & DatumText($d) & ", der Tag steht aber nicht in der Karteikarte"
	EndIf
	Local $ende = ($wahl = "erster") ? -1 : 1, $modus = "", $erbe = False, $vorher = 0
	Local $z = 0, $oben = False, $unten = False, $gehoert = 0
	; 1. zum Ende des Tages, an dem der gesuchte liegt
	For $s = 1 To 15
		Local $summe = KarteiTagSeite($hGrid, $d, $t, $modus, $erbe, $z, $gehoert, $oben, $unten)
		If @error Then Return $z
		Local $amRand = ($s > 1 And $summe = $vorher)
		$vorher = $summe
		If $amRand Or ($ende < 0 And Not $oben) Or ($ende > 0 And Not $unten) Then ExitLoop
		$modus = ($ende < 0) ? "hoch" : "runter"
		$erbe = $unten
		KarteiBlaettern($hGrid, $ende, 1)
	Next
	; 2. von dort aus durch den Tag
	Local $weg = -$ende
	For $s = 1 To 20
		If $s > 1 Then
			Local $summe2 = KarteiTagSeite($hGrid, $d, $t, $modus, $erbe, $z, $gehoert, $oben, $unten)
			If @error Then Return $z
			If $summe2 = $vorher Then ExitLoop
			$vorher = $summe2
		EndIf
		Local $n = UBound($z)
		For $k = 0 To $n - 1
			Local $i = ($weg > 0) ? $k : $n - 1 - $k
			If $gehoert[$i] And (TypPasst($z[$i][2], $typ) Or TypAnfang($z[$i][2], $typ)) And $z[$i][1] = $t Then Return KarteiTypKlicken($hWnd, $hGrid, $z[$i][3], $typ, $d, $t)
		Next
		If ($weg > 0 And Not $unten) Or ($weg < 0 And Not $oben) Then ExitLoop
		$modus = ($weg < 0) ? "hoch" : "runter"
		$erbe = $unten
		KarteiBlaettern($hGrid, $weg, 1)
	Next
	; kein Treffer mit Typ und Uhrzeit: Ausweichregeln auf der zuletzt gelesenen Seite
	Local $n = UBound($z), $minT = TypMinuten($t), $besterTyp = -1, $abstand = 99999, $nurZeit = -1, $zeitZahl = 0, $ersatz = -1, $tag = ""
	Local $leer = -1
	For $i = 0 To $n - 1
		If $z[$i][0] <> "" Then $tag = $z[$i][0]
		If $gehoert[$i] Then
			If TypPasst($z[$i][2], $typ) Then
				Local $ab = Abs(TypMinuten($z[$i][1]) - $minT)
				If $ab < $abstand Then
					$abstand = $ab
					$besterTyp = $i
				EndIf
			ElseIf $z[$i][1] = $t Then
				If $nurZeit < 0 Then $nurZeit = $i
				$zeitZahl += 1
				; Typ nicht gelesen (z.B. "xx" liest die Texterkennung gar nicht): erste bzw. letzte solche Zeile
				If $z[$i][2] = "" And ($leer < 0 Or $wahl <> "erster") Then $leer = $i
			EndIf
		EndIf
		If $tag <> "" And $tag > $dVor And $tag < $d And TypPasst($z[$i][2], $typ) And $z[$i][1] = $t Then $ersatz = $i
	Next
	If $besterTyp >= 0 Then Return KarteiTypKlicken($hWnd, $hGrid, $z[$besterTyp][3], $typ, $d, $z[$besterTyp][1])
	If $ersatz >= 0 Then Return KarteiTypKlicken($hWnd, $hGrid, $z[$ersatz][3], $typ, $d, $t)
	If $nurZeit >= 0 And $zeitZahl = 1 Then Return KarteiTypKlicken($hWnd, $hGrid, $z[$nurZeit][3], $typ, $d, $t)
	If $leer >= 0 Then
		If $gAufrufProtokoll Then Protokoll("Strg+Umsch+F: Zeile mit " & $t & " und nicht gelesenem Typ genommen")
		Return KarteiTypKlicken($hWnd, $hGrid, $z[$leer][3], $typ, $d, $t)
	EndIf
	Return "Typ " & $typ & " am " & DatumText($d) & " um " & $t & " (laut Datenbank) nicht im Bild gefunden"
EndFunc

; liest die sichtbare Seite ($z wie KarteiZeilen) und bestimmt je Zeile, ob sie zum Tag $d gehoert ($gehoert[]),
; sowie ob die oberste bzw. unterste dazugehoert. Zeilen ueber dem ersten Datum der Seite: nach dem Abwaertsblaettern
; ($modus "runter") wie die letzte Zeile der vorigen Seite ($erbe), sonst dazugehoerig, wenn das erste Datum nicht
; frueher als $d ist (das Datum steht auch mitten im Tag). Rueckgabe die Pruefsumme, bei Fehler @error, $z = Grund
Func KarteiTagSeite($hGrid, $d, $t, $modus, $erbe, ByRef $z, ByRef $gehoert, ByRef $oben, ByRef $unten)
	If $gSucheAbbruch Then
		$z = "Suche abgebrochen"
		Return SetError(1, 0, 0)
	EndIf
	Local $summe = KarteiZeilen($hGrid, $z)
	If @error Then Return SetError(1, 0, 0)
	If $gAufrufProtokoll Then Protokoll("Strg+Umsch+F am " & DatumText($d) & " " & $t & " (" & $modus & "): " & KarteiZeilenText($z))
	Local $n = UBound($z), $erstesDatum = ""
	For $i = 0 To $n - 1
		If $z[$i][0] <> "" Then
			$erstesDatum = $z[$i][0]
			ExitLoop
		EndIf
	Next
	Local $start = ($erstesDatum = "") Or ($erstesDatum >= $d)
	If $modus = "runter" Then $start = $erbe
	Local $groesse = $n
	If $groesse < 1 Then $groesse = 1
	Local $g[$groesse], $tag = ""
	$oben = False
	$unten = False
	For $i = 0 To $n - 1
		If $z[$i][0] <> "" Then $tag = $z[$i][0]
		$g[$i] = ($tag = $d) Or ($tag = "" And $start)
		If $g[$i] And $i = 0 Then $oben = True
		If $g[$i] And $i = $n - 1 Then $unten = True
	Next
	$gehoert = $g
	Return $summe
EndFunc

; "HH:MM" -> Minuten, sonst ein grosser Wert
Func TypMinuten($t)
	Local $m = StringRegExp($t, "^(\d\d):(\d\d)$", 1)
	If @error Then Return 99999
	Return Int($m[0]) * 60 + Int($m[1])
EndFunc

Func KarteiTypKlicken($hWnd, $hGrid, $y, $typ, $d, $t)
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Karteikarte nicht sichtbar"
	If Not KarteiKlick($hWnd, $g[0] + 20, $y) Then Return $gMeldung
	; fuer "weiter in derselben Richtung": wo die Markierung jetzt steht
	Sleep(150)
	Local $markiert
	$gTypLetztY = KarteiMarkiertY($hGrid, $markiert)
	If Not $markiert Then $gTypLetztY = -999
	Hinweis($typ & (($d = "") ? "" : " am " & DatumText($d)) & (($t = "") ? "" : " " & $t))
	Return ""
EndFunc

; Klick in die Karteikarte mit der echten Maus (der Zeiger springt danach zurueck): ein bloss geschickter Klick
; (ControlClick) laesst Medical Office ein Ziehen des Eintrags beginnen, das erst der naechste echte Klick beendet
; (Halteverbots-Zeiger, Bild auf/ab wirkungslos)
Func KarteiKlick($hWnd, $x, $y)
	WinActivate($hWnd)
	WinWaitActive($hWnd, "", 2)
	Local $pt = DllStructCreate("int X;int Y")
	$pt.X = $x
	$pt.Y = $y
	Local $hZiel = _WinAPI_WindowFromPoint($pt)
	; 2 = GA_ROOT: an der Stelle muss Medical Office liegen
	If $hZiel = 0 Or _WinAPI_GetAncestor($hZiel, 2) <> $hWnd Then Return Meldung("Karteikarte verdeckt")
	Local $alt = MouseGetPos()
	Opt("MouseCoordMode", 1)
	MouseClick("left", $x, $y, 1, 0)
	MouseMove($alt[0], $alt[1], 0)
	Return True
EndFunc

; Hoehe (Bildschirm) des oberen Randes der markierten Zeile; ohne Markierung $ok = False und der untere Rand
Func KarteiMarkiertY($hGrid, ByRef $ok)
	$ok = False
	Local $g = WinGetPos($hGrid)
	If @error Then Return 0
	Opt("PixelCoordMode", 1)
	Local $m = PixelSearch($g[0] + 4, $g[1] + $KbKopfHoehe, $g[0] + 4, $g[1] + $g[3] - 3, $KbMarkiertFarbe, 6)
	If @error Then Return $g[1] + $g[3]
	$ok = True
	Return $m[1]
EndFunc

; Abfragefenster wie InputBox, aber immer im Vordergrund (InputBox landete manchmal hinter Medical Office);
; Rueckgabe der Text, bei Abbruch @error
Func Rueckfrage($text, $vorgabe)
	; Hoehe nach der Zahl der Zeilen (je 16 Pixel, sehr lange Zeilen bei 600 Pixel Breite zweimal)
	Local $zeilen = 0
	For $zl In StringSplit(StringReplace($text, @CRLF, @LF), @LF, 2)
		$zeilen += 1 + Int(StringLen($zl) / 115)
	Next
	Local $lh = $zeilen * 16 + 2, $b = 600
	Local $g = GUICreate("MOReiter", $b, $lh + 100, -1, -1, BitOR($WS_CAPTION, $WS_SYSMENU), $WS_EX_TOPMOST)
	GUICtrlCreateLabel($text, 12, 10, $b - 24, $lh)
	Local $ed = GUICtrlCreateInput($vorgabe, 12, $lh + 18, $b - 24, 22)
	Local $ok = GUICtrlCreateButton("OK", $b - 196, $lh + 56, 80, 28, $BS_DEFPUSHBUTTON)
	Local $ab = GUICtrlCreateButton("Abbrechen", $b - 104, $lh + 56, 80, 28)
	GUISetState(@SW_SHOW, $g)
	WinActivate($g)
	GUICtrlSetState($ed, $GUI_FOCUS)
	Local $erg = "", $fehler = 1, $t = TimerInit()
	While 1
		Local $msg = GUIGetMsg(1)
		If $msg[1] = $g Then
			If $msg[0] = $GUI_EVENT_CLOSE Or $msg[0] = $ab Then ExitLoop
			If $msg[0] = $ok Then
				$erg = GUICtrlRead($ed)
				$fehler = 0
				ExitLoop
			EndIf
		EndIf
		; Windows gibt den Vordergrund nicht immer gleich her: in der ersten Sekunden nachhelfen
		If TimerDiff($t) < 3000 And Not WinActive($g) Then WinActivate($g)
	WEnd
	GUIDelete($g)
	Return SetError($fehler, 0, $erg)
EndFunc

; Texterkennung bereitstellen: laeuft sie noch (vom letzten Strg+Umsch+F/G), weiterverwenden, sonst starten
Func OcrBereit()
	AdlibUnRegister("OcrBeendenAdlib")
	If $gOcrPid And ProcessExists($gOcrPid) Then Return ""
	Return OcrStarten()
EndFunc

; Texterkennung noch zehn Minuten laufen lassen (der naechste Druck spart den Start), dann beenden
Func OcrSpaeterBeenden()
	AdlibRegister("OcrBeendenAdlib", 600000)
EndFunc

Func OcrBeendenAdlib()
	AdlibUnRegister("OcrBeendenAdlib")
	OcrBeenden()
EndFunc

; Spalten Datum, Zeit und Typ der sichtbaren Liste lesen: $z[n][4] = JJJJMMTT oder "", HH:MM oder "", Typ (klein)
; oder "", Bildschirm-y der ersten Textzeile (von oben nach unten); Rueckgabe Pruefsumme (Anfang/Ende erkennen),
; bei Fehler @error und $z = Text
Func KarteiZeilen($hGrid, ByRef $z)
	Local $g = WinGetPos($hGrid)
	If @error Then
		$z = "Karteikarte nicht sichtbar"
		Return SetError(1, 0, 0)
	EndIf
	Local $bd = Int(Einst("Karteikarte", "ZeitAb", "54")), $bz = Int(Einst("Karteikarte", "TypAb", "98"))
	Local $bt = Int(Einst("Karteikarte", "TypBis", "144"))
	Local $x1 = $g[0] + 1, $y1 = $g[1] + $KbKopfHoehe, $x2 = $g[0] + $bt, $y2 = $g[1] + $g[3] - 2
	Local $summe = PixelChecksum($x1, $y1, $x2, $y2)
	Local $bild = @AppDataDir & "\MOReiter\Karteispalten.png"
	DirCreate(@AppDataDir & "\MOReiter")
	_ScreenCapture_Capture($bild, $x1, $y1, $x2, $y2, False)
	; Spalten getrennt (sonst las die Texterkennung z.B. "22:37 169" als "z37169" und verlor ganze Typen)
	Local $woerter = OcrLesen($bild, "|" & ($bd - 1) & "|" & ($bz - 1))
	If @error Then
		$z = "Texterkennung: " & $woerter
		Return SetError(1, 0, 0)
	EndIf
	Local $erg[0][4], $jj = Int(StringRight(@YEAR, 2))
	For $w In StringSplit(StringStripCR($woerter), @LF, 2)
		Local $f = StringSplit($w, ";", 2)
		If UBound($f) < 4 Then ContinueLoop
		Local $x = Int($f[0]) + 1, $y = $y1 + Int($f[1]) + Int(Int($f[2]) / 2), $txt = StringStripWS($f[3], 8)
		If $txt = "" Then ContinueLoop
		; Zeile suchen bzw. anlegen (Woerter einer Tabellenzeile liegen auf gleicher Hoehe)
		Local $r = -1
		For $i = 0 To UBound($erg) - 1
			If Abs($erg[$i][3] - $y) <= 6 Then
				$r = $i
				ExitLoop
			EndIf
		Next
		If $r < 0 Then
			$r = UBound($erg)
			ReDim $erg[$r + 1][4]
			$erg[$r][3] = $y
		EndIf
		If $x < $bd Then
			; (?!\d): aus einer abgeschnittenen Jahreszahl ("29.10.202") wurde sonst "20" = 2020; dann lieber kein Datum
			Local $m = StringRegExp($txt, "^\D?(\d{1,2})[.,](\d{1,2})[.,](\d{4}|\d{2})(?!\d)", 1)
			If @error Then ContinueLoop
			Local $t = Int($m[0]), $mo = Int($m[1]), $j = Int($m[2])
			If $t < 1 Or $t > 31 Or $mo < 1 Or $mo > 12 Then ContinueLoop
			If $j < 100 Then $j += ($j <= $jj + 1) ? 2000 : 1900
			$erg[$r][0] = StringFormat("%04d%02d%02d", $j, $mo, $t)
		ElseIf $x < $bz Then
			; "22:37", "9:05", auch ohne Doppelpunkt "2237" (aber nicht "237")
			Local $u = StringRegExp($txt, "^\D?(\d{1,2})[:.;,](\d{2})$", 1)
			If @error Then $u = StringRegExp($txt, "^\D?(\d{2})(\d{2})$", 1)
			If Not @error Then $erg[$r][1] = StringFormat("%02d:%02d", Int($u[0]), Int($u[1]))
		Else
			; Reste von Spaltenlinien ("|") u.ae. weg
			$erg[$r][2] &= StringRegExpReplace(StringLower($txt), "[^\w]", "")
		EndIf
	Next
	; nach y sortieren
	For $i = 1 To UBound($erg) - 1
		Local $a0 = $erg[$i][0], $a1 = $erg[$i][1], $a2 = $erg[$i][2], $a3 = $erg[$i][3], $k = $i - 1
		While $k >= 0
			If $erg[$k][3] <= $a3 Then ExitLoop
			For $c = 0 To 3
				$erg[$k + 1][$c] = $erg[$k][$c]
			Next
			$k -= 1
		WEnd
		$erg[$k + 1][0] = $a0
		$erg[$k + 1][1] = $a1
		$erg[$k + 1][2] = $a2
		$erg[$k + 1][3] = $a3
	Next
	; umbrochene Typen ("EDMPD" / "M2", "UEBLA" / "BOR"): Zeile nur mit Typ, kurz unter einer Zeile mit Typ, gehoert
	; zu dieser
	Local $m2[UBound($erg) + 1][4], $nm = 0
	For $i = 0 To UBound($erg) - 1
		If $nm > 0 Then
			If $erg[$i][0] = "" And $erg[$i][1] = "" And $erg[$i][2] <> "" And $m2[$nm - 1][2] <> "" _
					And $erg[$i][3] - $m2[$nm - 1][3] <= 16 Then
				$m2[$nm - 1][2] &= $erg[$i][2]
				ContinueLoop
			EndIf
		EndIf
		For $c = 0 To 3
			$m2[$nm][$c] = $erg[$i][$c]
		Next
		$nm += 1
	Next
	If $nm = 0 Then $nm = 1
	ReDim $m2[$nm][4]
	If UBound($erg) = 0 Then
		$z = $erg
		Return $summe
	EndIf
	$erg = $m2
	; Typ-Spalte noch einmal: die Zellen der erkannten Zeilen nebeneinander in eine Zeile gelegt (untereinander las die
	; Texterkennung kurze Typen wie "au", "tf" nur etwa zur Haelfte)
	Local $ysT = "", $idx[0]
	For $i = 0 To UBound($erg) - 1
		If $erg[$i][0] = "" And $erg[$i][1] = "" Then ContinueLoop
		ReDim $idx[UBound($idx) + 1]
		$idx[UBound($idx) - 1] = $i
		$ysT &= (($ysT = "") ? "" : ",") & ($erg[$i][3] - $y1)
	Next
	If UBound($idx) > 0 And UBound($idx) <= 45 Then
		Local $zw = OcrZellen($bild, $bz - 1, $bt - 1, $ysT)
		If Not @error Then
			Local $neu[UBound($idx)]
			For $w In StringSplit(StringStripCR($zw), @LF, 2)
				Local $f2 = StringSplit($w, ";", 2)
				If UBound($f2) < 3 Then ContinueLoop
				If $f2[0] <> "Z" Then ContinueLoop
				Local $zi = Int($f2[1])
				If $zi >= 0 And $zi < UBound($idx) Then $neu[$zi] &= StringRegExpReplace(StringLower($f2[2]), "[^\w]", "")
			Next
			For $k = 0 To UBound($idx) - 1
				If $neu[$k] = "" Then ContinueLoop
				; umbrochener Typ schon vollstaendig ("edmpdm2", die Zelle zeigt nur die erste Zeile "edmpd"): behalten
				Local $bisher = $erg[$idx[$k]][2]
				If $bisher <> "" And StringLeft($bisher, StringLen($neu[$k])) = $neu[$k] Then ContinueLoop
				$erg[$idx[$k]][2] = $neu[$k]
			Next
		EndIf
	EndIf
	$z = $erg
	Return $summe
EndFunc

; Tag und Uhrzeit aller Eintraege des geoeffneten Patienten vom Typ $typ aus der Datenbank (ltag), aufsteigend:
; $l[n][4] = JJJJMMTT, HH:MM (FDatum, FZeit), Anordnungsdatum und -zeit (nur wenn anders, sonst ""). Das Kuerzel steht wie bei Dateilese (doPatvonMO) in FText ("bd#bd: ...") bzw.
; FICdcode ("rr#rr"), sonst gilt das der Eintragsart aus mosystem (TypArten). @error mit Grund, wenn die Datenbank
; nicht erreichbar oder das Kuerzel dort ganz unbekannt ist (dann sucht Strg+Umsch+F nur am Bildschirm). Das
; Ergebnis gilt zwei Minuten (wiederholtes Strg+Umsch+F beim selben Patienten)
Func TypEintraege($hWnd, $typ)
	; 9.11.26: Pat_id zuerst aus dem Erinnerung-Fenster von MO, sonst wie bisher ueber Name und Geburtsdatum
	Local $nach, $vor, $geb, $schluessel, $nr = MOOffenePatId($hWnd)
	If $nr > 0 Then
		$schluessel = "Nr" & $nr & ";" & $gTypArt & ":" & $typ
	Else
		If Not PatientDaten($hWnd, $nach, $vor, $geb) Then Return SetError(1, 0, "Patient nicht gefunden")
		$schluessel = $nach & ";" & $vor & ";" & $geb & ";" & $gTypArt & ":" & $typ
	EndIf
	If $schluessel = $gTypCacheSchluessel And TimerDiff($gTypCacheZeit) < 120000 Then
		$gTypPatNr = $gTypCacheNr
		Return $gTypCache
	EndIf
	If $nr = 0 Then
		$nr = MOPatNr($nach, $vor, $geb)
		If @error Then Return SetError(1, 0, "Patientennummer: " & $nr)
	EndIf
	$gTypPatNr = Int($nr)
	Local $arten = TypArtenFuer($typ), $bekannt = ($arten <> "")
	Local $liste = ($arten = "") ? "0" : StringReplace(StringTrimLeft(StringTrimRight($arten, 1), 1), "|", ",")
	Local $cn = DBVerbinden("medoff")
	If @error Then Return SetError(1, 0, $cn)
	$gComFehler = ""
	; nur Zeilen, die das Kuerzel tragen koennen
	Local $rs = $cn.Execute("SELECT DATE_FORMAT(DATE('1890-01-01') + INTERVAL FDatum DAY, '%Y%m%d'), FZeit, FEintragsart, " & _
			"CAST(LEFT(COALESCE(FText, ''), 40) AS CHAR), CAST(LEFT(COALESCE(FICdcode, ''), 40) AS CHAR), " & _
			"IF(FAnorddatum > 0, DATE_FORMAT(DATE('1890-01-01') + INTERVAL FAnorddatum DAY, '%Y%m%d'), ''), COALESCE(FAnordzeit, 0), " & _
			"CAST(IF (FText RLIKE '^(\w+)#\1:', REGEXP_REPLACE(FText,'(\w+)#\1:.*','\1'),REGEXP_REPLACE(FICdcode,'(\w+)#\1','\1')) AS CHAR) " & _
			"FROM ltag WHERE FPatnr=" & Int($nr) & _
			" AND (FText LIKE '%#%' OR FICdcode LIKE '%#%' OR FICdcode RLIKE '^[A-Za-z][A-Za-z0-9]*$' OR FEintragsart IN (" & $liste & ")) ORDER BY FDatum, FZeit")
	If $gComFehler <> "" Or Not IsObj($rs) Then
		Local $fe = $gComFehler
		$cn.Close
		Return SetError(1, 0, "Abfrage fehlgeschlagen: " & $fe)
	EndIf
	Local $l[0][4]
	While Not $rs.EOF
		Local $art = "", $ft = StringStripWS(String($rs.Fields(3).Value), 3), $ic = StringStripWS(String($rs.Fields(4).Value), 3)
		; Kuerzel wie Dateilese (MODmpreihe) auf dem Server bestimmt ("Art"); ist es nur FICdcode unveraendert (eine
		; Diagnose wie "Z13.1 G"), ist es keins
		; FICdcode ist entweder eine Diagnose (ICD: Buchstabe, zwei Ziffern, z.B. "Z13.1 G") oder selbst das Kuerzel
		; (z.B. "eDMPDM2"; Dateileses Ausdruck gibt es dann unveraendert zurueck)
		Local $icKuerzel = StringRegExp($ic, "^[A-Za-z][A-Za-z0-9]*$") And Not StringRegExp($ic, "^[A-Z]\d\d")
		Local $sqlArt = StringStripWS(String($rs.Fields(7).Value), 3)
		If $sqlArt <> "" And Not StringInStr($sqlArt, "#") And ($sqlArt <> $ic Or $icKuerzel) Then $art = $sqlArt
		; sonst wie bisher hier
		If $art = "" Then
			Local $m = StringRegExp($ft, "^(\w+)#\1:", 1)
			If Not @error Then
				$art = $m[0]
			Else
				$m = StringRegExp($ic, "^(\w+)#\1$", 1)
				If Not @error Then
					$art = $m[0]
				ElseIf $icKuerzel Then
					$art = $ic
				EndIf
			EndIf
		EndIf
		Local $passt = False
		If $art <> "" Then
			$passt = TypPasst(StringLower($art), $typ)
			If $passt Then $bekannt = True
		Else
			; Kuerzel der Eintragsart; FICdcode kann dabei eine Diagnose tragen (z.B. UEBLABOR: Z13.1 G)
			$passt = StringInStr($arten, "|" & Int($rs.Fields(2).Value) & "|") > 0
		EndIf
		If $passt Then
			Local $n = UBound($l), $sek = Int($rs.Fields(1).Value), $sek2 = Int($rs.Fields(6).Value)
			ReDim $l[$n + 1][4]
			$l[$n][0] = String($rs.Fields(0).Value)
			$l[$n][1] = StringFormat("%02d:%02d", Int($sek / 3600), Mod(Int($sek / 60), 60))
			; Anordnungsdatum, falls anders (nur Ausweichdatum, angezeigt wird das Eintragsdatum)
			$l[$n][2] = String($rs.Fields(5).Value)
			$l[$n][3] = StringFormat("%02d:%02d", Int($sek2 / 3600), Mod(Int($sek2 / 60), 60))
			If $l[$n][2] = $l[$n][0] And $l[$n][3] = $l[$n][1] Then $l[$n][2] = ""
		EndIf
		$rs.MoveNext
	WEnd
	$rs.Close
	$cn.Close
	If Not $bekannt Then Return SetError(1, 0, "Kuerzel " & $typ & " in der Datenbank unbekannt")
	$gTypCache = $l
	$gTypCacheNr = Int($nr)
	$gTypCacheSchluessel = $schluessel
	$gTypCacheZeit = TimerInit()
	Return $l
EndFunc

; Eintragsarten (ltag.FEintragsart) zum Kuerzel $typ als "|n|m|", "" wenn unbekannt. Die Liste steht in mosystem:
; FMemo (Feld .2 = Nummer, .3 internes, .5 externes Kuerzel) und Ftextkategorieliste (.6 Kuerzel, .7 Nummer),
; zerlegt wie in Dateilese (MOKatLaden, ParseMemoFast). Das Zerlegen dauert; das Ergebnis kommt deshalb nach
; %APPDATA%\MOReiter\Typen.ini und wird nur neu ermittelt, wenn sich die Memos geaendert haben (MD5)
Func TypArten($typ)
	If Not IsObj($gTypArten) Then
		$gTypArten = ObjCreate("Scripting.Dictionary")
		Local $cn = DBVerbinden("medoff")
		If @error Then Return ""
		Local $datei = @AppDataDir & "\MOReiter\Typen.ini", $kennung = ""
		$gComFehler = ""
		Local $rs = $cn.Execute("SELECT MD5(FMemo), MD5(Ftextkategorieliste) FROM mosystem LIMIT 1")
		If $gComFehler = "" And IsObj($rs) Then
			; "2:" = Fassung des Zwischenspeichers (Kuerzel ohne Leerzeichen)
			If Not $rs.EOF Then $kennung = "2:" & String($rs.Fields(0).Value) & String($rs.Fields(1).Value)
			$rs.Close
		EndIf
		If $kennung <> "" And IniRead($datei, "Typen", "Kennung", "") = $kennung Then
			Local $a = IniReadSection($datei, "Typen")
			If Not @error Then
				For $i = 1 To $a[0][0]
					If $a[$i][0] <> "Kennung" Then $gTypArten.Item(StringLower($a[$i][0])) = $a[$i][1]
				Next
			EndIf
		Else
			HinweisStehend("Typ-K" & ChrW(252) & "rzel werden aus Medical Office gelesen (nur beim ersten Mal, dauert etwas) ...")
			$gComFehler = ""
			$rs = $cn.Execute("SELECT HEX(FMemo), HEX(Ftextkategorieliste) FROM mosystem LIMIT 1")
			If $gComFehler = "" And IsObj($rs) Then
				If Not $rs.EOF Then
					Local $e = MemoZerlegen(String($rs.Fields(0).Value)), $nr = -1
					For $i = 0 To UBound($e) - 1
						If $e[$i][0] = "1.2" Or $e[$i][0] = "1.3" Or $e[$i][0] = "1.5" Then ContinueLoop
						If StringRight($e[$i][0], 2) = ".2" Then
							$nr = AscW(StringLeft($e[$i][1], 1)) + ((StringLen($e[$i][1]) > 1) ? 256 * AscW(StringMid($e[$i][1], 2, 1)) : 0)
						ElseIf (StringRight($e[$i][0], 2) = ".3" Or StringRight($e[$i][0], 2) = ".5") And $nr >= 0 Then
							TypArtMerken($e[$i][1], $nr)
						EndIf
					Next
					$e = MemoZerlegen(String($rs.Fields(1).Value))
					Local $kz = ""
					For $i = 0 To UBound($e) - 1
						If StringRight($e[$i][0], 2) = ".2" Then
							$kz = ""
						ElseIf StringRight($e[$i][0], 2) = ".6" Then
							$kz = $e[$i][1]
						ElseIf StringRight($e[$i][0], 2) = ".7" And $kz <> "" Then
							TypArtMerken($kz, AscW(StringLeft($e[$i][1], 1)) + ((StringLen($e[$i][1]) > 1) ? 256 * AscW(StringMid($e[$i][1], 2, 1)) : 0))
						EndIf
					Next
				EndIf
				$rs.Close
			EndIf
			; merken (nur Kuerzel, die als INI-Schluessel taugen)
			If $kennung <> "" And $gTypArten.Count > 0 Then
				Local $txt = "Kennung=" & $kennung
				For $k In $gTypArten.Keys
					If StringRegExp($k, "^[^=\[\];]+$") Then $txt &= @LF & $k & "=" & $gTypArten.Item($k)
				Next
				DirCreate(@AppDataDir & "\MOReiter")
				IniDelete($datei, "Typen")
				IniWriteSection($datei, "Typen", $txt)
			EndIf
		EndIf
		$cn.Close
		If $gAufrufProtokoll Then Protokoll("mosystem: " & $gTypArten.Count & " Typ-K" & ChrW(252) & "rzel")
	EndIf
	If $gTypArten.Exists($typ) Then Return $gTypArten.Item($typ)
	Return ""
EndFunc

; wie TypArten, bei Teilsuche ($gTypArt "a" bzw. "t") alle Eintragsarten der passenden Kuerzel
Func TypArtenFuer($typ)
	Local $erg = TypArten($typ)
	If $gTypArt = "" Or Not IsObj($gTypArten) Then Return $erg
	$erg = "|"
	For $k In $gTypArten.Keys
		If Not TypPasst($k, $typ) Then ContinueLoop
		For $nr In StringSplit(StringTrimLeft(StringTrimRight($gTypArten.Item($k), 1), 1), "|", 2)
			If $nr <> "" And Not StringInStr($erg, "|" & $nr & "|") Then $erg &= $nr & "|"
		Next
	Next
	Return ($erg = "|") ? "" : $erg
EndFunc

; bei genauer Suche: ist der gelesene Typ $s der Anfang des gesuchten, weil dieser in der schmalen Spalte umbrochen
; ist und die Texterkennung die zweite Zeile nicht las ("edmpd" fuer "edmpdm2")? Nur, wo Tag und Uhrzeit laut
; Datenbank schon stimmen
Func TypAnfang($s, $typ)
	If $gTypArt <> "" Or StringLen($s) < 5 Or StringLen($typ) <= StringLen($s) Then Return False
	Return StringLeft($typ, StringLen($s)) = $s
EndFunc

; passt der gelesene bzw. gespeicherte Typ $s zum gesuchten? $gTypArt: "" genau, "a" Anfang, "t" Teil
Func TypPasst($s, $typ)
	If $s = "" Then Return False
	If $gTypArt = "a" Then Return StringLeft($s, StringLen($typ)) = $typ
	If $gTypArt = "t" Then Return StringInStr($s, $typ) > 0
	Return $s = $typ
EndFunc

Func TypArtMerken($kz, $nr)
	; ohne Leerzeichen, wie die Eingabe und die gelesene Spalte verglichen werden
	$kz = StringLower(StringStripWS($kz, 8))
	If $kz = "" Then Return
	Local $alt = $gTypArten.Exists($kz) ? $gTypArten.Item($kz) : "|"
	If Not StringInStr($alt, "|" & $nr & "|") Then $gTypArten.Item($kz) = $alt & $nr & "|"
EndFunc

; zerlegt ein Memofeld von Medical Office (binaer, verschachtelte Laengenangaben; als Hex-Text) in die Eintraege
; $e[n][2] = Hierarchienummer (z.B. "3.2"), Text (je Byte ein Zeichen); woertliche Uebertragung von ParseMemoFast
; aus Dateilese (vonMO.bas), einschliesslich des Entfernens uebergeordneter Eintraege
Func MemoZerlegen($hex)
	Local $leer[0][2]
	Local $lBLen = Int(StringLen($hex) / 2)
	If $lBLen < 2 Then Return $leer
	Local $sb = DllStructCreate("byte[" & $lBLen & "]")
	DllStructSetData($sb, 1, Binary("0x" & $hex))
	; ab(i) (0-basiert) = DllStructGetData($sb, 1, i + 1)
	Local $cap = 256, $nMe = 0
	Local $mZnr[$cap], $mMx[$cap], $mEbn[$cap], $mENr[$cap], $mTxt[$cap]
	Local $ebNr[33], $ebWert[33], $nEb = 0
	Local $pos = 1, $ie = 0, $tlen, $gl, $MAX, $aktmax, $altie, $k, $n
	$tlen = DllStructGetData($sb, 1, 1) + DllStructGetData($sb, 1, 2) * 256
	If $tlen = 65535 Then $tlen = $lBLen
	$gl = $tlen
	$MAX = $gl
	While 1
		Local $obDruck = False
		If $pos + 1 >= $lBLen Then ExitLoop
		$tlen = DllStructGetData($sb, 1, $pos) + DllStructGetData($sb, 1, $pos + 1) * 256
		If $pos = 1 Then
			$gl = $tlen
			$MAX = $gl
		EndIf
		$aktmax = $tlen + $pos + 1
		Local $obnaechst = False
		If $aktmax >= 0 And $aktmax <= $gl + 2 Then
			If $pos > $MAX Then
				$obnaechst = True
			ElseIf $aktmax <= $MAX Then
				If $aktmax < $lBLen Then
					If DllStructGetData($sb, 1, $aktmax) = 0 Then $obnaechst = True
				EndIf
			EndIf
		EndIf
		If $obnaechst Then
			$altie = $ie
			If $aktmax <= $MAX Then
				$ie += 1
			Else
				Local $hoechsteZnr = -1
				$ie = 0
				For $k = 0 To $nMe - 1
					If $mMx[$k] >= $aktmax And $mZnr[$k] > $hoechsteZnr Then $hoechsteZnr = $mZnr[$k]
				Next
				For $k = 0 To $nMe - 1
					If $mMx[$k] >= $aktmax And $mZnr[$k] = $hoechsteZnr And $mEbn[$k] > $ie Then $ie = $mEbn[$k]
				Next
				$ie += 1
			EndIf
			If $ie <= $altie Then
				If $ie < $altie Then
					For $n = $nEb To 1 Step -1
						If $ebNr[$n] > $ie Then $nEb = $n - 1
					Next
				EndIf
				For $n = 1 To $nEb
					If $ebNr[$n] = $ie Then
						$ebWert[$n] += 1
						ExitLoop
					EndIf
				Next
			Else
				If $nEb < 32 Then
					$nEb += 1
					$ebNr[$nEb] = $ie
					$ebWert[$nEb] = 1
				EndIf
			EndIf
			$MAX = $aktmax
			$obDruck = True
		EndIf
		If $obDruck Then
			Local $lPS = $pos + 1
			If $lPS + $tlen - 1 < $lBLen Then
				Local $bNull = True
				For $k = 0 To $tlen - 1
					If DllStructGetData($sb, 1, $lPS + $k + 1) <> 0 Then
						$bNull = False
						ExitLoop
					EndIf
				Next
				If $bNull Then
					$pos += $tlen
				Else
					Local $ebS = ""
					For $n = 1 To $nEb
						If $ebS <> "" Then $ebS &= "."
						$ebS &= $ebWert[$n]
					Next
					Local $txt = ""
					For $k = 0 To $tlen - 1
						$txt &= ChrW(DllStructGetData($sb, 1, $lPS + $k + 1))
					Next
					If StringRight($txt, 1) = ChrW(0) Then $txt = StringTrimRight($txt, 1)
					If $nMe >= $cap Then
						$cap *= 2
						ReDim $mZnr[$cap]
						ReDim $mMx[$cap]
						ReDim $mEbn[$cap]
						ReDim $mENr[$cap]
						ReDim $mTxt[$cap]
					EndIf
					$mZnr[$nMe] = $pos
					$mMx[$nMe] = $MAX
					$mEbn[$nMe] = $ie
					$mENr[$nMe] = $ebS
					$mTxt[$nMe] = $txt
					$nMe += 1
				EndIf
			EndIf
		EndIf
		$pos += 1
		If $pos >= $gl Then ExitLoop
	WEnd
	If $nMe = 0 Then Return $leer
	; uebergeordnete Eintraege entfernen (wenn der naechste mit "ENr." beginnt)
	Local $e[$nMe][2], $nOut = 0
	For $i = 0 To $nMe - 1
		If $i < $nMe - 1 Then
			If StringLeft($mENr[$i + 1], StringLen($mENr[$i]) + 1) = $mENr[$i] & "." Then ContinueLoop
		EndIf
		$e[$nOut][0] = $mENr[$i]
		$e[$nOut][1] = $mTxt[$i]
		$nOut += 1
	Next
	If $nOut = 0 Then Return $leer
	ReDim $e[$nOut][2]
	Return $e
EndFunc

; ungefaehre Zahl der Seiten zwischen den Tagen $von und $ziel (JJJJMMTT): Eintraege des Patienten ($gTypPatNr) in
; ltag dazwischen geteilt durch die Zeilen je Seite (etwa 22 Pixel, wegen mehrzeiliger Eintraege knapp gerechnet);
; eher zu wenig als zu viel, 1 bis 64
Func KarteiSchaetzung($hGrid, $von, $ziel)
	Local $g = WinGetPos($hGrid)
	If @error Then Return 1
	Local $a = ($von < $ziel) ? $von : $ziel, $b = ($von < $ziel) ? $ziel : $von
	Local $cn = DBVerbinden("medoff")
	If @error Then Return 1
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT COUNT(*) FROM ltag WHERE FPatnr=" & $gTypPatNr & " AND FDatum > DATEDIFF('" & _
			StringLeft($a, 4) & "-" & StringMid($a, 5, 2) & "-" & StringRight($a, 2) & "', '1890-01-01') AND FDatum < DATEDIFF('" & _
			StringLeft($b, 4) & "-" & StringMid($b, 5, 2) & "-" & StringRight($b, 2) & "', '1890-01-01')"), $zahl = 0
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then $zahl = Int($rs.Fields(0).Value)
		$rs.Close
	EndIf
	$cn.Close
	Local $jeSeite = Int(($g[3] - $KbKopfHoehe) / 22)
	If $jeSeite < 5 Then $jeSeite = 5
	Local $sch = Int($zahl / $jeSeite * 0.7)
	If $gAufrufProtokoll Then Protokoll("Strg+Umsch+G: " & $zahl & " Eintr" & ChrW(228) & "ge zwischen " & $a & " und " & $b & ", erster Sprung " & $sch & " Seiten")
	If $sch < 1 Then $sch = 1
	If $sch > 64 Then $sch = 64
	Return $sch
EndFunc

; "3.5.24", "3.5.2024", "5.24", "5.2024", "2024" -> JJJJMMTT (Monats- bzw. Jahresanfang), sonst ""
Func DatumEingabe($s)
	$s = StringRegExpReplace(StringStripWS($s, 3), "[,/-]", ".")
	Local $jj = Int(StringRight(@YEAR, 2)), $t = 1, $mo = 1, $j
	Local $m = StringRegExp($s, "^(\d{1,2})\.(\d{1,2})\.(\d{2}|\d{4})$", 1)
	If Not @error Then
		$t = Int($m[0])
		$mo = Int($m[1])
		$j = Int($m[2])
	Else
		$m = StringRegExp($s, "^(\d{1,2})\.(\d{2}|\d{4})$", 1)
		If Not @error Then
			$mo = Int($m[0])
			$j = Int($m[1])
		Else
			$m = StringRegExp($s, "^(\d{4})$", 1)
			If @error Then Return ""
			$j = Int($m[0])
		EndIf
	EndIf
	If $j < 100 Then $j += ($j <= $jj + 1) ? 2000 : 1900
	If $t < 1 Or $t > 31 Or $mo < 1 Or $mo > 12 Then Return ""
	Return StringFormat("%04d%02d%02d", $j, $mo, $t)
EndFunc

; JJJJMMTT -> TT.MM.JJJJ
Func DatumText($d)
	Return StringMid($d, 7, 2) & "." & StringMid($d, 5, 2) & "." & StringLeft($d, 4)
EndFunc

; Texterkennung als dauernd laufender PowerShell-Prozess (der Start kostet 1-2 s, jede Seite danach nur einen
; Bruchteil): liest je Zeile einen Bildpfad von der Standardeingabe, vergroessert das Bild dreifach und gibt
; je erkanntem Wort "x;y;Hoehe;Text" (Pixel im Originalbild) aus, danach "ENDE"; Rueckgabe "" oder Fehlertext
Func OcrStarten()
	OcrBeenden()
	Local $ps = @TempDir & "\MOReiter-Texterkennung2.ps1"
	; MorBild.Aufbereiten (C#, einmal je Start uebersetzt; [Karteikarte] Aufbereiten=0 schaltet es ab): Zeilen mit
	; kraeftigem Hintergrund (Magenta: Abrechnungsziffern, oft die erste Zeile eines Tages, mit dunklem Datum auf
	; Magenta (215,0,217); Markierungsblau) werden zu dunkler Schrift auf Weiss, sonst liest die Texterkennung sie nicht
	Local $s = 'param([string]$mitAufb = ''0'')' & @CRLF & _
			'$ErrorActionPreference = "Stop"' & @CRLF & _
			'[Console]::OutputEncoding = [Text.Encoding]::UTF8' & @CRLF & _
			'[Console]::InputEncoding = [Text.Encoding]::UTF8' & @CRLF & _
			'Add-Type -AssemblyName System.Drawing' & @CRLF & _
			'Add-Type -AssemblyName System.Runtime.WindowsRuntime' & @CRLF & _
			'$aufb = ($mitAufb -eq ''1''); $dll = Join-Path $env:TEMP ''MOReiter-Bild4.dll''' & @CRLF & _
			'if ($aufb -and (Test-Path $dll)) { try { Add-Type -Path $dll } catch { Remove-Item $dll -ErrorAction SilentlyContinue } }' & @CRLF & _
			'if ($aufb -and -not (''MorBild'' -as [type])) { try { Add-Type -ReferencedAssemblies System.Drawing -OutputAssembly $dll -OutputType Library -TypeDefinition @"' & @CRLF & _
			'using System; using System.Drawing; using System.Drawing.Imaging; using System.Runtime.InteropServices;' & @CRLF & _
			'public static class MorBild {' & @CRLF & _
			'  // nur Pixelzeilen mit kraeftigem Hintergrund (wenig Gruen: Magenta, Markierungsblau) werden umgewandelt: Farbabstand' & @CRLF & _
			'  // vom Hintergrund (alle drei Kanaele; die Schrift ist dort dunkel), auf den groessten Abstand der Zeile gestreckt,' & @CRLF & _
			'  // dunkel auf Weiss; Bildspalten, die in fast allen Magenta-Zeilen fast weiss sind (Spaltenlinien), werden weiss' & @CRLF & _
			'  public static Bitmap Aufbereiten(Bitmap src) {' & @CRLF & _
			'    int w = src.Width, h = src.Height;' & @CRLF & _
			'    Bitmap b = new Bitmap(w, h, PixelFormat.Format32bppArgb);' & @CRLF & _
			'    using (Graphics g = Graphics.FromImage(b)) g.DrawImage(src, 0, 0, w, h);' & @CRLF & _
			'    BitmapData d = b.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);' & @CRLF & _
			'    int n = d.Stride * h; byte[] p = new byte[n]; Marshal.Copy(d.Scan0, p, 0, n);' & @CRLF & _
			'    int[] hist = new int[32768]; int[] bgR = new int[h]; int[] bgG = new int[h]; int[] bgB = new int[h]; bool[] tun = new bool[h]; bool[] mag = new bool[h];' & @CRLF & _
			'    for (int y = 0; y < h; y++) {' & @CRLF & _
			'      Array.Clear(hist, 0, hist.Length); int best = 0, bestZ = -1;' & @CRLF & _
			'      for (int x = 0; x < w; x++) { int i = y * d.Stride + x * 4; int k = ((p[i + 2] >> 3) << 10) | ((p[i + 1] >> 3) << 5) | (p[i] >> 3); hist[k]++; if (hist[k] > bestZ) { bestZ = hist[k]; best = k; } }' & @CRLF & _
			'      bgR[y] = ((best >> 10) & 31) * 8 + 4; bgB[y] = (best & 31) * 8 + 4; bgG[y] = ((best >> 5) & 31) * 8 + 4;' & @CRLF & _
			'      tun[y] = bgG[y] < 160; mag[y] = tun[y] && bgR[y] > 150 && bgB[y] > 150;' & @CRLF & _
			'    }' & @CRLF & _
			'    int magZ = 0; int[] weiss = new int[w];' & @CRLF & _
			'    for (int y = 0; y < h; y++) { if (!mag[y]) continue; magZ++; for (int x = 0; x < w; x++) { int i = y * d.Stride + x * 4; if (p[i] > 220 && p[i + 1] > 220 && p[i + 2] > 220) weiss[x]++; } }' & @CRLF & _
			'    bool[] linie = new bool[w];' & @CRLF & _
			'    for (int x = 0; x < w; x++) linie[x] = magZ >= 3 && weiss[x] * 10 >= magZ * 8;' & @CRLF & _
			'    for (int y = 0; y < h; y++) {' & @CRLF & _
			'      if (!tun[y]) continue;' & @CRLF & _
			'      int max = 60;' & @CRLF & _
			'      for (int x = 0; x < w; x++) { if (linie[x]) continue; int i = y * d.Stride + x * 4; int a = Math.Abs(p[i + 2] - bgR[y]) + Math.Abs(p[i + 1] - bgG[y]) + Math.Abs(p[i] - bgB[y]); if (a > max) max = a; }' & @CRLF & _
			'      for (int x = 0; x < w; x++) {' & @CRLF & _
			'        int i = y * d.Stride + x * 4; int c = 255;' & @CRLF & _
			'        if (!linie[x]) { int a = (Math.Abs(p[i + 2] - bgR[y]) + Math.Abs(p[i + 1] - bgG[y]) + Math.Abs(p[i] - bgB[y])) * 255 / max; if (a > 255) a = 255; c = 255 - a; }' & @CRLF & _
			'        p[i] = (byte)c; p[i + 1] = (byte)c; p[i + 2] = (byte)c; p[i + 3] = 255;' & @CRLF & _
			'      }' & @CRLF & _
			'    }' & @CRLF & _
			'    Marshal.Copy(p, 0, d.Scan0, n); b.UnlockBits(d); return b;' & @CRLF & _
			'  }' & @CRLF & _
			'  // Trennstreifen zwischen zwei Spalten: die breiteste Folge (fast) leerer Bildspalten im Umkreis r um x0 (in der' & @CRLF & _
			'  // Datumsspalte stand der Streifen sonst z.B. auf der letzten Ziffer der Jahreszahl), Rueckgabe ihre Mitte, sonst x0' & @CRLF & _
			'  public static int Luecke(Bitmap src, int x0, int r) {' & @CRLF & _
			'    int w = src.Width, h = src.Height, a = Math.Max(1, x0 - r), e = Math.Min(w - 2, x0 + r); if (e <= a) return x0;' & @CRLF & _
			'    Bitmap b = new Bitmap(w, h, PixelFormat.Format32bppArgb);' & @CRLF & _
			'    using (Graphics g = Graphics.FromImage(b)) g.DrawImage(src, 0, 0, w, h);' & @CRLF & _
			'    BitmapData d = b.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);' & @CRLF & _
			'    int n = d.Stride * h; byte[] p = new byte[n]; Marshal.Copy(d.Scan0, p, 0, n); b.UnlockBits(d); b.Dispose();' & @CRLF & _
			'    int grenze = Math.Max(3, h / 100), best = x0, bestL = 0, start = -1;' & @CRLF & _
			'    for (int x = a; x <= e + 1; x++) {' & @CRLF & _
			'      bool leer = false;' & @CRLF & _
			'      if (x <= e) { int z = 0; for (int y = 0; y < h; y++) { int i = y * d.Stride + x * 4; if (p[i] + p[i + 1] + p[i + 2] < 300) z++; } leer = z <= grenze; }' & @CRLF & _
			'      if (leer) { if (start < 0) start = x; }' & @CRLF & _
			'      else if (start >= 0) { int l = x - start; if (l > bestL) { bestL = l; best = (start + x - 1) / 2; } start = -1; }' & @CRLF & _
			'    }' & @CRLF & _
			'    return bestL >= 2 ? best : x0;' & @CRLF & _
			'  }' & @CRLF & _
			'}' & @CRLF & _
			'"@; Add-Type -Path $dll } catch { $aufb = $false } }' & @CRLF & _
			'$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq ''AsTask'' -and ' & _
			'$_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq ''IAsyncOperation`1'' })[0]' & @CRLF & _
			'function Warte($op, [Type]$t) { $task = $asTask.MakeGenericMethod($t).Invoke($null, @($op)); $null = $task.Wait(-1); $task.Result }' & @CRLF & _
			'$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]' & @CRLF & _
			'$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]' & @CRLF & _
			'$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]' & @CRLF & _
			'$e = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()' & @CRLF & _
			'if ($e -eq $null) { [Console]::Out.WriteLine(''FEHLER: keine Sprache fuer die Texterkennung installiert''); [Console]::Out.Flush(); exit 1 }' & @CRLF & _
			'[Console]::Out.WriteLine(''BEREIT''); [Console]::Out.Flush()' & @CRLF & _
			'while ($null -ne ($ein = [Console]::In.ReadLine())) {' & @CRLF & _
			'  if ($ein -eq '''') { continue }' & @CRLF & _
			'  try {' & @CRLF & _
			'    $teile = $ein.Split(''|''); $ein = $teile[0]; $g1 = 0; $g2 = 0; $lu = 30; $zellen = $false' & @CRLF & _
			'    if ($teile.Count -ge 5 -and $teile[1] -eq ''Z'') { $zellen = $true; $zx0 = [int]$teile[2]; $zx1 = [int]$teile[3]; $zys = $teile[4].Split('','') }' & @CRLF & _
			'    elseif ($teile.Count -ge 3) { $g1 = [int]$teile[1]; $g2 = [int]$teile[2] }' & @CRLF & _
			'    $aus = $ein + ''.3.png''' & @CRLF & _
			'    $b0 = [Drawing.Bitmap]::FromFile($ein)' & @CRLF & _
			'    if ($aufb) { $b1 = [MorBild]::Aufbereiten($b0); $b0.Dispose() } else { $b1 = $b0 }' & @CRLF & _
			'    $w0 = $b1.Width; $h0 = $b1.Height' & @CRLF & _
			'    if ($zellen) {' & @CRLF & _
			'      $cw = $zx1 - $zx0; $ch = 18; $zl = 24; $zn = $zys.Count' & @CRLF & _
			'      $b = New-Object Drawing.Bitmap -ArgumentList ($zl + $zn * ($cw + $zl)), ($ch + 2 * $zl)' & @CRLF & _
			'      $gs = [Drawing.Graphics]::FromImage($b); $gs.Clear([Drawing.Color]::White); $px = [Drawing.GraphicsUnit]::Pixel' & @CRLF & _
			'      for ($i = 0; $i -lt $zn; $i++) { $zy = [int]$zys[$i] - 9; if ($zy + $ch -gt $h0) { $zy = $h0 - $ch }; if ($zy -lt 0) { $zy = 0 }' & @CRLF & _
			'        $gs.DrawImage($b1, (New-Object Drawing.Rectangle ($zl + $i * ($cw + $zl)), $zl, $cw, $ch), (New-Object Drawing.Rectangle $zx0, $zy, $cw, $ch), $px) }' & @CRLF & _
			'      $gs.Dispose(); $b1.Dispose()' & @CRLF & _
			'    } elseif ($g1 -gt 0 -and $g2 -gt $g1 -and $g2 -lt $w0) {' & @CRLF & _
			'      if (''MorBild'' -as [type]) { $l1 = [MorBild]::Luecke($b1, $g1, 12); $l2 = [MorBild]::Luecke($b1, $g2, 12); if ($l1 -gt 0 -and $l2 -gt $l1 -and $l2 -lt $w0) { $g1 = $l1; $g2 = $l2 } }' & @CRLF & _
			'      $b = New-Object Drawing.Bitmap -ArgumentList ($w0 + 2 * $lu), $h0' & @CRLF & _
			'      $gs = [Drawing.Graphics]::FromImage($b); $gs.Clear([Drawing.Color]::White)' & @CRLF & _
			'      $px = [Drawing.GraphicsUnit]::Pixel' & @CRLF & _
			'      $gs.DrawImage($b1, (New-Object Drawing.Rectangle 0, 0, $g1, $h0), (New-Object Drawing.Rectangle 0, 0, $g1, $h0), $px)' & @CRLF & _
			'      $gs.DrawImage($b1, (New-Object Drawing.Rectangle ($g1 + $lu), 0, ($g2 - $g1), $h0), (New-Object Drawing.Rectangle $g1, 0, ($g2 - $g1), $h0), $px)' & @CRLF & _
			'      $gs.DrawImage($b1, (New-Object Drawing.Rectangle ($g2 + 2 * $lu), 0, ($w0 - $g2), $h0), (New-Object Drawing.Rectangle $g2, 0, ($w0 - $g2), $h0), $px)' & @CRLF & _
			'      $gs.Dispose(); $b1.Dispose()' & @CRLF & _
			'    } else { $b = $b1; $g1 = 0 }' & @CRLF & _
			'    $g = New-Object Drawing.Bitmap -ArgumentList ($b.Width * 3), ($b.Height * 3)' & @CRLF & _
			'    $gr = [Drawing.Graphics]::FromImage($g)' & @CRLF & _
			'    $gr.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic' & @CRLF & _
			'    $gr.DrawImage($b, 0, 0, $g.Width, $g.Height)' & @CRLF & _
			'    $gr.Dispose(); $b.Dispose()' & @CRLF & _
			'    $g.Save($aus, [Drawing.Imaging.ImageFormat]::Png); $g.Dispose()' & @CRLF & _
			'    $f = Warte ([Windows.Storage.StorageFile]::GetFileFromPathAsync($aus)) ([Windows.Storage.StorageFile])' & @CRLF & _
			'    $st = Warte ($f.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])' & @CRLF & _
			'    $d = Warte ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($st)) ([Windows.Graphics.Imaging.BitmapDecoder])' & @CRLF & _
			'    $bm = Warte ($d.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])' & @CRLF & _
			'    $r = Warte ($e.RecognizeAsync($bm)) ([Windows.Media.Ocr.OcrResult])' & @CRLF & _
			'    if ($zellen) { foreach ($l in $r.Lines) { foreach ($w in $l.Words) { $q = $w.BoundingRect' & @CRLF & _
			'      $zi = [int][Math]::Floor((($q.X + $q.Width / 2) / 3 - $zl) / ($cw + $zl)); [Console]::Out.WriteLine(''Z;'' + $zi.ToString() + '';'' + $w.Text) } } }' & @CRLF & _
			'    else { foreach ($l in $r.Lines) { foreach ($w in $l.Words) { $q = $w.BoundingRect; $x = [int]($q.X / 3)' & @CRLF & _
			'      if ($g1 -gt 0) { if ($x -ge $g2 + 2 * $lu) { $x -= 2 * $lu } elseif ($x -ge $g1 + $lu) { $x -= $lu } }' & @CRLF & _
			'      [Console]::Out.WriteLine($x.ToString() + '';'' + ([int]($q.Y / 3)).ToString() + '';'' + ([int]($q.Height / 3)).ToString() + '';'' + $w.Text) } } }' & @CRLF & _
			'    $bm.Dispose(); $st.Dispose()' & @CRLF & _
			'  } catch { [Console]::Out.WriteLine(''FEHLER: '' + $_.Exception.Message) }' & @CRLF & _
			'  [Console]::Out.WriteLine(''ENDE''); [Console]::Out.Flush()' & @CRLF & _
			'}' & @CRLF
	Local $fh = FileOpen($ps, 2 + 128)
	If $fh = -1 Then Return "kann " & $ps & " nicht schreiben"
	FileWrite($fh, $s)
	FileClose($fh)
	; 1 + 2 + 4 = $STDIN_CHILD + $STDOUT_CHILD + $STDERR_CHILD
	$gOcrPid = Run('powershell.exe -NoProfile -ExecutionPolicy Bypass -File "' & $ps & '" ' & _
			((Einst("Karteikarte", "Aufbereiten", "1") = "1") ? "1" : "0"), "", @SW_HIDE, 1 + 2 + 4)
	If Not $gOcrPid Then Return "PowerShell nicht gestartet"
	$gOcrPuffer = ""
	Local $antwort = OcrAntwort("BEREIT", 20000)
	If @error Then
		OcrBeenden()
		Return $antwort
	EndIf
	Return ""
EndFunc

; ein Bild erkennen lassen: Zeilen "x;y;Hoehe;Text", bei Fehler @error und der Grund; $streifen = "|x1|x2": an
; diesen Stellen (Pixel im Bild) vorher je einen breiten weissen Streifen einsetzen, damit Woerter benachbarter
; Spalten nicht zusammenwachsen (die x der Woerter sind danach wieder die im Originalbild)
Func OcrLesen($bild, $streifen = "")
	If Not $gOcrPid Or Not ProcessExists($gOcrPid) Then Return SetError(1, 0, "PowerShell l" & ChrW(228) & "uft nicht mehr")
	StdinWrite($gOcrPid, StringToBinary($bild & $streifen & @CRLF, 4))
	Local $txt = OcrAntwort("ENDE", 15000)
	If @error Then Return SetError(1, 0, $txt)
	If StringLeft($txt, 7) = "FEHLER:" Then Return SetError(1, 0, StringTrimLeft($txt, 8))
	Return $txt
EndFunc

; Zellen erkennen lassen: aus $bild die Rechtecke x $x0 bis $x1 um die Hoehen $ys ("y1,y2,...", Zeilenmitten) nebeneinander
; in eine Zeile gelegt; Rueckgabe Zeilen "Z;Nummer der Zelle;Wort", bei Fehler @error
Func OcrZellen($bild, $x0, $x1, $ys)
	If Not $gOcrPid Or Not ProcessExists($gOcrPid) Then Return SetError(1, 0, "PowerShell l" & ChrW(228) & "uft nicht mehr")
	StdinWrite($gOcrPid, StringToBinary($bild & "|Z|" & $x0 & "|" & $x1 & "|" & $ys & @CRLF, 4))
	Local $txt = OcrAntwort("ENDE", 15000)
	If @error Then Return SetError(1, 0, $txt)
	If StringLeft($txt, 7) = "FEHLER:" Then Return SetError(1, 0, StringTrimLeft($txt, 8))
	Return $txt
EndFunc

; liest die Ausgabe der Texterkennung bis zur Zeile $marke; Rueckgabe der Text davor, bei Fehler @error
Func OcrAntwort($marke, $ms)
	Local $t = TimerInit()
	While TimerDiff($t) < $ms
		$gOcrPuffer &= BinaryToString(StdoutRead($gOcrPid, False, True), 4)
		Local $muster = "(?s)^(.*?)(?:^|\r?\n)" & $marke & "\r?\n", $p = StringRegExp($gOcrPuffer, $muster, 1)
		If Not @error Then
			$gOcrPuffer = StringRegExpReplace($gOcrPuffer, $muster, "", 1)
			Local $txt = StringStripWS($p[0], 3)
			If StringLeft($txt, 7) = "FEHLER:" And $marke = "BEREIT" Then Return SetError(1, 0, StringTrimLeft($txt, 8))
			Return $txt
		EndIf
		If StringInStr($gOcrPuffer, "FEHLER:") And $marke = "BEREIT" Then Return SetError(1, 0, StringStripWS($gOcrPuffer, 3))
		If Not ProcessExists($gOcrPid) Then
			Local $err = StringStripWS(BinaryToString(StderrRead($gOcrPid, False, True), 4) & " " & $gOcrPuffer, 3)
			Return SetError(1, 0, "PowerShell beendet" & (($err = "") ? "" : ": " & StringLeft($err, 300)))
		EndIf
		Sleep(20)
	WEnd
	Return SetError(1, 0, "Texterkennung antwortet nicht")
EndFunc

Func OcrBeenden()
	If $gOcrPid And ProcessExists($gOcrPid) Then
		StdinWrite($gOcrPid)
		ProcessWaitClose($gOcrPid, 2)
		If ProcessExists($gOcrPid) Then ProcessClose($gOcrPid)
	EndIf
	$gOcrPid = 0
EndFunc

; liest das Bildschirmrechteck $x1,$y1 - $x2,$y2 in den Speicher ($gBild, 32 Bit je Pixel, zeilenweise
; von oben); danach liefert BildFarbe() Pixel daraus
Func BildLesen($x1, $y1, $x2, $y2)
	Local $hBmp = _ScreenCapture_Capture("", $x1, $y1, $x2, $y2, False)
	If @error Or Not $hBmp Then Return False
	$gBildX = $x1
	$gBildY = $y1
	$gBildB = $x2 - $x1 + 1
	Local $h = $y2 - $y1 + 1
	$gBild = DllStructCreate("dword[" & $gBildB * $h & "]")
	Local $bmi = DllStructCreate("dword biSize;long biWidth;long biHeight;word biPlanes;word biBitCount;dword biCompression;dword biSizeImage;long biXPelsPerMeter;long biYPelsPerMeter;dword biClrUsed;dword biClrImportant")
	$bmi.biSize = DllStructGetSize($bmi)
	$bmi.biWidth = $gBildB
	$bmi.biHeight = -$h ; negativ: oberste Zeile zuerst
	$bmi.biPlanes = 1
	$bmi.biBitCount = 32
	Local $hDC = _WinAPI_GetDC(0)
	Local $r = DllCall("gdi32.dll", "int", "GetDIBits", "handle", $hDC, "handle", $hBmp, "uint", 0, "uint", $h, _
			"struct*", $gBild, "struct*", $bmi, "uint", 0)
	_WinAPI_ReleaseDC(0, $hDC)
	_WinAPI_DeleteObject($hBmp)
	If @error Or $r[0] <> $h Then
		$gBild = 0
		Return False
	EndIf
	Return True
EndFunc

; Farbe 0xRRGGBB am Bildschirmpunkt $x,$y aus dem eingelesenen Bild, -1 ausserhalb
Func BildFarbe($x, $y)
	Local $i = ($y - $gBildY) * $gBildB + ($x - $gBildX)
	If Not IsDllStruct($gBild) Or $x < $gBildX Or $x >= $gBildX + $gBildB Or $i < 0 Or $i >= DllStructGetSize($gBild) / 4 Then Return -1
	Return BitAND(DllStructGetData($gBild, 1, $i + 1), 0xFFFFFF)
EndFunc

; Bildschirm-X des ersten senkrechten Pfeilschafts der Farbe $farbe auf Hoehe $y zwischen $x1 und $x2,
; mit $arme zusaetzlich gepruefte Pfeilspitze; -1 wenn keiner da ist (liest aus BildLesen)
Func PfeilSchaft($x1, $x2, $y, $farbe, $arme)
	For $x = $x1 To $x2
		If Not FarbeNah($x, $y, $farbe, 10) Then ContinueLoop
		; senkrechter Schaft: von den 4 Nachbarn darueber und darunter darf einer abweichen
		; (der Schaft hat ein etwas dunkleres Pixel)
		If FarbeNah($x, $y - 2, $farbe, 12) + FarbeNah($x, $y - 1, $farbe, 12) _
				+ FarbeNah($x, $y + 1, $farbe, 12) + FarbeNah($x, $y + 2, $farbe, 12) >= 3 Then
			If Not $arme Then Return $x
			; oberes Ende des Schafts suchen, eine Zeile darunter liegen links und rechts die Arme
			Local $o = $y
			While $o > $y - 20 And (FarbeNah($x, $o - 1, $farbe, 12) Or FarbeNah($x, $o - 2, $farbe, 12))
				$o -= 1
			WEnd
			If FarbeNah($x - 2, $o + 1, $KbPfeilArm, 25) And FarbeNah($x + 2, $o + 1, $KbPfeilArm, 25) Then Return $x
		EndIf
	Next
	Return -1
EndFunc

Func FarbeNah($x, $y, $farbe, $tol)
	Return FarbeGleich(BildFarbe($x, $y), $farbe, $tol)
EndFunc

; weicht die Farbe $c je Farbanteil hoechstens $tol von $farbe ab? ($c = -1: nein)
Func FarbeGleich($c, $farbe, $tol)
	If $c < 0 Then Return False
	Return Abs(BitAND(BitShift($c, 16), 255) - BitAND(BitShift($farbe, 16), 255)) <= $tol _
			And Abs(BitAND(BitShift($c, 8), 255) - BitAND(BitShift($farbe, 8), 255)) <= $tol _
			And Abs(BitAND($c, 255) - BitAND($farbe, 255)) <= $tol
EndFunc

; ist die MO-Tagesuebersicht das aktive Fenster? (wird im Tastatur-Hook aufgerufen, muss schnell sein)
Func TagesAktiv()
	Return _WinAPI_GetClassName(_WinAPI_GetForegroundWindow()) = $TagesKlasse
EndFunc

; Tagesuebersicht: Patient der markierten Zeile aus der Statuszeile unten links ("70090, Kunz, Nicole,
; 18.11.1984"). Die Statuszeile (TAdvOfficeStatusBar) malt ihren Text nur, daher: Bild davon, Texterkennung
; von Windows (Windows.Media.Ocr, ueber OcrBereit/OcrLesen), daraus Patientennummer und Geburtsdatum; Name und Vorname
; dann aus der Datenbank, und nur wenn das Geburtsdatum dort zur Nummer passt (sonst waere eine falsch
; erkannte Ziffer ein anderer Patient). Rueckgabe "" oder Fehlertext
Func TagesPatient(ByRef $nach, ByRef $vor, ByRef $geb)
	Local $hWnd = _WinAPI_GetForegroundWindow()
	Local $hSB = ControlGetHandle($hWnd, "", "[CLASS:TAdvOfficeStatusBar; INSTANCE:1]")
	If @error Or Not $hSB Then Return "Tagesuebersicht: Statuszeile nicht gefunden"
	Local $p = WinGetPos($hSB)
	If @error Or $p[2] < 10 Or $p[3] < 5 Then Return "Tagesuebersicht: Statuszeile nicht sichtbar"
	HinweisStehend("Patient der markierten Zeile wird gelesen ...")
	DirCreate(@AppDataDir & "\MOReiter")
	Local $bild = @AppDataDir & "\MOReiter\Tagesstatus.png"
	_ScreenCapture_Capture($bild, $p[0], $p[1], $p[0] + $p[2] - 1, $p[1] + $p[3] - 1, False)
	; dieselbe dauernd laufende Texterkennung wie Strg+Umsch+F/G (der Start entfaellt beim naechsten Mal)
	Local $fehler = OcrBereit()
	If $fehler <> "" Then
		ToolTip("")
		Return "Tagesuebersicht: Texterkennung nicht gestartet: " & $fehler
	EndIf
	Local $woerter = OcrLesen($bild), $ocrFehler = @error
	OcrSpaeterBeenden()
	If $ocrFehler Then
		ToolTip("")
		Return "Tagesuebersicht: Texterkennung fehlgeschlagen: " & $woerter
	EndIf
	; Woerter ("x;y;Hoehe;Text") von links nach rechts zu einem Text (die Statuszeile ist eine Zeile)
	Local $wl[0][2]
	For $w In StringSplit(StringStripCR($woerter), @LF, 2)
		Local $f = StringSplit($w, ";", 2)
		If UBound($f) < 4 Then ContinueLoop
		Local $n = UBound($wl)
		ReDim $wl[$n + 1][2]
		$wl[$n][0] = Int($f[0])
		$wl[$n][1] = $f[3]
	Next
	For $i = 1 To UBound($wl) - 1
		Local $x = $wl[$i][0], $t = $wl[$i][1], $k = $i - 1
		While $k >= 0
			If $wl[$k][0] <= $x Then ExitLoop
			$wl[$k + 1][0] = $wl[$k][0]
			$wl[$k + 1][1] = $wl[$k][1]
			$k -= 1
		WEnd
		$wl[$k + 1][0] = $x
		$wl[$k + 1][1] = $t
	Next
	Local $txt = ""
	For $i = 0 To UBound($wl) - 1
		$txt &= (($i = 0) ? "" : " ") & $wl[$i][1]
	Next
	If $gAufrufProtokoll Then Protokoll("Tagesuebersicht, Statuszeile erkannt: " & StringReplace($txt, @CRLF, " | "))
	; erste Zahl, dann (ohne weitere Ziffern dazwischen, also ueber den Namen hinweg) das erste Datum
	Local $m = StringRegExp($txt, "^\D{0,3}?(\d{1,8})\D*?(\d{1,2})\s*\.\s*(\d{1,2})\s*\.\s*(\d{4})", 1)
	If @error Then
		ToolTip("")
		Return 'Tagesuebersicht: kein Patient in der markierten Zeile (Statuszeile unten links erkannt als "' & _
				StringLeft(StringReplace($txt, @CRLF, " "), 80) & '")'
	EndIf
	Local $nr = $m[0], $gebErk = StringFormat("%02d.%02d.%04d", Int($m[1]), Int($m[2]), Int($m[3]))
	Local $cn = DBVerbinden("medoff")
	If @error Then
		ToolTip("")
		Return $cn
	EndIf
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT FNachname, FVorname, DATE_FORMAT(FGeburtsdatum, '%d.%m.%Y') FROM patstamm WHERE FSurogat=" & Int($nr))
	If $gComFehler <> "" Or Not IsObj($rs) Then
		Local $t = $gComFehler
		$cn.Close
		ToolTip("")
		Return "Tagesuebersicht: Abfrage des Patienten " & $nr & " fehlgeschlagen: " & $t
	EndIf
	Local $gefunden = Not $rs.EOF
	If $gefunden Then
		$nach = StringStripWS($rs.Fields(0).Value, 3)
		$vor = StringStripWS($rs.Fields(1).Value, 3)
		$geb = String($rs.Fields(2).Value)
	EndIf
	$rs.Close
	$cn.Close
	ToolTip("")
	If Not $gefunden Then Return "Tagesuebersicht: Patient Nr. " & $nr & " (so erkannt) gibt es nicht"
	If $geb <> $gebErk Then Return "Tagesuebersicht: Nr. " & $nr & " ist " & $vor & " " & $nach & " (" & $geb & _
			"), erkannt wurde aber Geburtsdatum " & $gebErk & "; zur Sicherheit nichts gestartet"
	$gTagesPatNr = Int($nr)
	Return ""
EndFunc

; Tagesuebersicht: in der Bereichsauswahl links den Eintrag ueber ($richtung = -1) bzw. unter (1) dem
; gelb umrandeten anklicken, am Ende wieder am anderen Ende beginnen; danach, sobald sich die Liste
; rechts neu aufgebaut hat, deren oberste Zeile anklicken.
; Die Auswahl wird am Bildschirm gesucht: gelber Rahmen links (senkrecht) und rechts in derselben Zeile;
; von dort aus werden im Raster der Eintraege nach oben und unten die weiteren gezaehlt, bis an der
; grauen Randspalte keiner mehr ist.
; Geklickt wird mit der echten Maus, Alt vorher als losgelassen gemeldet (ModifierAus): auf einen per Nachricht
; geschickten Klick (ControlClick) beginnt die Bereichsauswahl ein Ziehen (Halteverbots-Mauszeiger),
; statt den Eintrag zu waehlen, und die Liste rechts bekaeme den Tastaturfokus nicht.
Func BereichWechsel($richtung)
	Local $hWnd = WinGetHandle("[ACTIVE]")
	If _WinAPI_GetClassName($hWnd) <> $TagesKlasse Then Return False
	Local $hGrid = ControlGetHandle($hWnd, "", "[CLASS:TNewStringGrid; INSTANCE:1]")
	If @error Then Return Meldung("Liste der Tagesuebersicht nicht gefunden")
	; Alt als losgelassen melden, damit die Klicks ohne Alt ankommen; so kann Alt fuer mehrere
	; Schritte gehalten bleiben
	ModifierAus()
	Local $eintr, $akt, $mx, $h
	Local $fehler = BereichSuchen($hWnd, $hGrid, $eintr, $akt, $mx, $h)
	If $fehler <> "" Then Return Meldung($fehler)
	Local $g = WinGetPos($hGrid)
	If @error Then Return False
	Local $n = UBound($eintr), $ziel = Mod($akt + $richtung + $n, $n)
	; oberste Zeile rechts merken, um zu sehen, wann die Liste neu aufgebaut ist
	Local $zy = $g[1] + $KopfHoehe
	Local $vorher = PixelChecksum($g[0] + 2, $zy, $g[0] + $g[2] - 20, $zy + $ZeilenHoehe - 1)
	Opt("MouseCoordMode", 1)
	Local $alt = MouseGetPos()
	MouseClick("left", $mx, $eintr[$ziel] + Int($h / 2), 1, 0)
	Local $t0 = TimerInit(), $max = Int(Einst("Tagesuebersicht", "BereichWarten", $defBereichWarten))
	While TimerDiff($t0) < $max
		Sleep(50)
		If PixelChecksum($g[0] + 2, $zy, $g[0] + $g[2] - 20, $zy + $ZeilenHoehe - 1) <> $vorher Then ExitLoop
	WEnd
	; bis die Zeile fertig gezeichnet ist
	Sleep(100)
	Local $nameX = $g[0] + Int(Einst("Tagesuebersicht", "NameX", $defNameX)), $zm = $zy + Int($ZeilenHoehe / 2)
	; leere Liste: dort ist nur weisse Flaeche
	If PixelGetColor($nameX, $zm) <> 0xFFFFFF Then MouseClick("left", $nameX, $zm, 1, 0)
	MouseMove($alt[0], $alt[1], 0)
	Return True
EndFunc

; sucht in der Bereichsauswahl links neben der Liste $hGrid den gelb umrandeten Eintrag und zaehlt die
; uebrigen: $eintr = Oberkanten aller Eintraege, $akt = Stelle des gewaehlten, $mx = Mitte x, $h = Hoehe
; eines Eintrags; Rueckgabe "" bei Erfolg, sonst der Grund
Func BereichSuchen($hWnd, $hGrid, ByRef $eintr, ByRef $akt, ByRef $mx, ByRef $h)
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Liste der Tagesuebersicht nicht sichtbar"
	Local $pt = DllStructCreate("int X;int Y")
	_WinAPI_ClientToScreen($hWnd, $pt)
	; Bereich links neben der Liste
	Local $x1 = $pt.X, $x2 = $g[0] - 1, $y1 = $g[1], $y2 = $g[1] + $g[3] - 1
	If $x2 - $x1 < 40 Then Return "Bereichsauswahl links nicht sichtbar"
	Local $farbe = Int(Einst("Tagesuebersicht", "BereichRahmen", $defBereichRahmen))
	Opt("PixelCoordMode", 1)
	If Not BildLesen($x1, $y1, $x2, $y2) Then Return "Bildschirm nicht lesbar"
	; linke obere Ecke des Rahmens; ein Treffer zaehlt nur mit senkrechtem Rahmen darunter und
	; demselben Rahmen am rechten Rand
	Local $fx = -1, $fy = -1, $rx = -1, $ys = $y1
	While $ys <= $y2 And $fx < 0
		Local $p = PixelSearch($x1, $ys, $x2, $y2, $farbe, 10)
		If @error Then ExitLoop
		If FarbeNah($p[0], $p[1] + 5, $farbe, 10) And FarbeNah($p[0], $p[1] + 10, $farbe, 10) Then
			For $x = $x2 To $p[0] + 20 Step -1
				If FarbeNah($x, $p[1] + 5, $farbe, 10) Then
					$fx = $p[0]
					$fy = $p[1]
					$rx = $x
					ExitLoop
				EndIf
			Next
		EndIf
		$ys = $p[1] + 1
	WEnd
	If $fx < 0 Then
		$gBild = 0
		Return "Kein gelb umrandeter Eintrag links gefunden"
	EndIf
	; Rahmenhoehe; der Eintrag ist 2 Pixel groesser nach jeder Seite, dazu 1 Pixel Abstand
	Local $fu = $fy
	While $fu < $fy + 60 And FarbeNah($fx, $fu + 1, $farbe, 10)
		$fu += 1
	WEnd
	$h = $fu - $fy + 5
	$mx = Int(($fx + $rx) / 2)
	Local $raster = $h + 1, $oben = $fy - 2, $bx = $fx - 1
	; Oberkanten aller Eintraege, der gewaehlte an Stelle $akt
	Local $e[1] = [$oben]
	$eintr = $e
	$akt = 0
	For $r = -1 To 1 Step 2
		Local $t = $oben + $r * $raster, $typ = BereichTyp($bx, $t, $h)
		While $typ <> ""
			If $typ = "E" Then
				If $r < 0 Then
					VorneEinfuegen($eintr, $t)
					$akt += 1
				Else
					ReDim $eintr[UBound($eintr) + 1]
					$eintr[UBound($eintr) - 1] = $t
				EndIf
			EndIf
			$t += $r * $raster
			$typ = BereichTyp($bx, $t, $h)
		WEnd
	Next
	$gBild = 0
	Return ""
EndFunc

; Art des Platzes mit Oberkante $t in der Bereichsauswahl, geprueft an der grauen Randspalte $x:
; "E" Eintrag, "T" Trennstrich (innen weiss), "" kein Eintrag mehr (liest aus BildLesen)
Func BereichTyp($x, $t, $h)
	If Not FarbeNah($x, $t, $BereichRand, 12) Or Not FarbeNah($x, $t + $h - 1, $BereichRand, 12) Then Return ""
	Return FarbeNah($x, $t + Int($h / 2), 0xFFFFFF, 8) ? "T" : "E"
EndFunc

; fuegt $wert vorne in das Feld $a ein
Func VorneEinfuegen(ByRef $a, $wert)
	ReDim $a[UBound($a) + 1]
	For $i = UBound($a) - 1 To 1 Step -1
		$a[$i] = $a[$i - 1]
	Next
	$a[0] = $wert
EndFunc

; nach einer geschluckten Alt+Taste eine unbelegte Taste (vkE8) nachschicken, damit Windows das
; Loslassen von Alt nicht als "Alt allein" nimmt und in die Menueleiste bzw. das Systemmenue springt
Func AltMaskieren()
	If Not Gedrueckt(0x12) Then Return
	DllCall("user32.dll", "none", "keybd_event", "byte", 0xE8, "byte", 0, "dword", 0, "ulong_ptr", 0)
	DllCall("user32.dll", "none", "keybd_event", "byte", 0xE8, "byte", 0, "dword", 2, "ulong_ptr", 0)
EndFunc

; Tagesuebersicht, offene To-Dos: in der markierten Zeile "Bereich" anklicken, "e" (erledigt) waehlen
; und danach die nachrueckende Zeile markieren. Die Liste (TNewStringGrid) hat keine ansprechbaren
; Zeilen, daher wird die markierte Zeile am schwarzen Rahmen in der farbigen Randspalte erkannt.
; Geklickt wird mit der echten Maus, weil das Menue an der Mausposition aufgeht.
Func Abhaken()
	Local $hWnd = WinGetHandle("[ACTIVE]")
	If _WinAPI_GetClassName($hWnd) <> $TagesKlasse Then Return False
	Local $hGrid = ControlGetHandle($hWnd, "", "[CLASS:TNewStringGrid; INSTANCE:1]")
	If @error Then Return Meldung("Liste der Tagesuebersicht nicht gefunden")
	; erst loslassen lassen, sonst kaemen Klick und "e" mit gedrueckter Strg+Alt an
	If Not ModifierLos() Then Return Meldung("Strg und Alt bitte loslassen")
	; bei eingeklappter Symbolleiste nur kurz zum Nachsehen aufklappen: aufgeklappt waere die Liste kuerzer
	; und anders gerollt
	Local $aufgeklappt = False
	Local $fehler = Symbolleiste($hWnd, $hGrid, True, $aufgeklappt)
	If $fehler <> "" Then Return Meldung($fehler)
	Local $offen = OffeneToDos($hWnd)
	If $aufgeklappt Then
		$fehler = Symbolleiste($hWnd, $hGrid, False, $aufgeklappt)
		If $fehler <> "" Then Return Meldung($fehler)
	EndIf
	If Not $offen Then Return Meldung("Nur bei ""Offene To-Dos"" moeglich (" & $gOffenGrund & ")")
	Local $g = WinGetPos($hGrid)
	If @error Then Return False
	Opt("PixelCoordMode", 1)
	Opt("MouseCoordMode", 1)
	Local $mitte = MarkierteZeile($g)
	If $mitte < 0 Then Return Meldung("Keine markierte Zeile sichtbar")
	; MO baut die Liste nach "erledigt" neu auf und zeigt dann wieder die erste Seite: Bild der
	; nachrueckenden Zeile (der darunter, am Listenende der darueber) merken, um danach dorthin
	; zurueckzublaettern und sie wiederzufinden
	Local $nameX = $g[0] + Int(Einst("Tagesuebersicht", "NameX", $defNameX))
	Local $folge = "", $fy = -1
	If ZeileSichtbar($g, $mitte + $ZeilenHoehe) Then
		If PixelGetColor($nameX, $mitte + $ZeilenHoehe) <> 0xFFFFFF Then
			$fy = $mitte + $ZeilenHoehe
		ElseIf ZeileSichtbar($g, $mitte - $ZeilenHoehe) Then
			$fy = $mitte - $ZeilenHoehe
		EndIf
	EndIf
	If $fy >= 0 Then $folge = ZeilenBild($g, $fy)
	; oberste sichtbare Zeile: hat sie sich nach dem Neuaufbau geaendert, steht die Liste wieder oben
	Local $y0 = $mitte
	While ZeileSichtbar($g, $y0 - $ZeilenHoehe)
		$y0 -= $ZeilenHoehe
	WEnd
	Local $obenBild = ZeilenBild($g, $y0)
	; Fehlersuche: [Tagesuebersicht] Bilder=1 speichert die Liste vor dem Abhaken, nach dem Neuaufbau,
	; nach dem Zurueckblaettern und am Ende; protokolliert wird dann auch ohne [Aufrufe] Protokoll=1
	Local $bilder = (Einst("Tagesuebersicht", "Bilder", "0") = "1"), $prot = $gAufrufProtokoll Or $bilder
	If $prot Then Protokoll("Abhaken: vorher " & ScrollText($hGrid) & ", markierte Zeile y=" & $mitte - $g[1] & _
			", nachrueckende gemerkt: " & ($fy < 0 ? "nein" : ($fy > $mitte ? "darunter" : "darueber")))
	If $bilder Then ListeBild($g, 1)
	Local $alt = MouseGetPos(), $tAbhaken = TimerInit()
	; Kontextmenue (Offen / In Arbeit / erledigt) abwarten; hatte die Liste den Fokus noch nicht, holt
	; der erste Klick ihn nur, dann ein zweites Mal
	Local $bx = $g[0] + Int(Einst("Tagesuebersicht", "BereichX", $defBereichX)), $menue = False
	For $i = 1 To 2
		MouseClick("left", $bx, $mitte, 1, 0)
		$menue = MenueWarten(True, ($i = 1) ? 1000 : 2000)
		If $menue Then ExitLoop
		If $prot Then Protokoll("Abhaken: Menue nach dem " & $i & ". Klick auf Bereich nicht erschienen")
	Next
	If Not $menue Then
		MouseMove($alt[0], $alt[1], 0)
		Return Meldung("Menue Offen/In Arbeit/erledigt ist nicht erschienen")
	EndIf
	Send("e")
	MenueWarten(False)
	Sleep(Int(Einst("Tagesuebersicht", "Warten", $defAbhakenWarten)))
	; MO baut die Liste nach "erledigt" teils mehrmals neu auf und steht danach jedesmal wieder oben:
	; erst warten, bis sie ruhig ist
	Local $ruhe = Int(Einst("Tagesuebersicht", "Ruhe", $defAbhakenRuhe))
	Local $nachkontrolle = Int(Einst("Tagesuebersicht", "Nachkontrolle", $defAbhakenNachkontrolle))
	Local $tr = TimerInit(), $ruhig = ListeRuhig($g, $ruhe)
	If $prot Then Protokoll("Abhaken: nach Neuaufbau " & ($ruhig ? "nach " & Round(TimerDiff($tr)) & " ms ruhig" : "nach 5 s noch unruhig"))
	If $bilder Then ListeBild($g, 2)
	Local $ziel = -1, $seiten = 0
	For $versuch = 1 To 3
		$ziel = Nachrueckende($g, $mitte, $folge, $nameX, $y0, $obenBild, $seiten, $prot)
		If $ziel < 0 And $seiten > 0 Then
			If $versuch = 3 Then
				MouseMove($alt[0], $alt[1], 0)
				Return Meldung("Abgehakt, die nachrueckende Zeile aber nicht wiedergefunden")
			EndIf
			; MO baut die Liste teils in zwei Schueben mit einer Pause dazwischen neu auf, der zweite kann
			; das Blaettern zunichte machen: nochmal auf Ruhe warten und von vorn suchen
			$tr = TimerInit()
			$ruhig = ListeRuhig($g, $ruhe)
			If $prot Then Protokoll("Abhaken: " & $versuch & ". Versuch erfolglos, Liste " & ($ruhig ? "nach " & _
					Round(TimerDiff($tr)) & " ms wieder ruhig" : "nach 5 s noch unruhig") & ", suche erneut")
			ContinueLoop
		EndIf
		; schon einmal markiert und danach nicht wiedergefunden: nicht blind klicken
		If $ziel < 0 And $versuch > 1 Then ExitLoop
		If $ziel < 0 Then
			If $prot Then Protokoll("Abhaken: nachrueckende Zeile " & ($folge = "" ? "nicht gemerkt" : "nicht wiedergefunden") & _
					", Klick an der alten Stelle")
			; wie bisher: die Zeile an derselben Stelle; war es die letzte Zeile, ist dort jetzt leere
			; (weisse) Flaeche, dann die daruber
			If PixelGetColor($nameX, $mitte) = 0xFFFFFF And $mitte - $ZeilenHoehe > $g[1] + $KopfHoehe Then $mitte -= $ZeilenHoehe
			If PixelGetColor($nameX, $mitte) <> 0xFFFFFF Then MouseClick("left", $nameX, $mitte, 1, 0)
			ExitLoop
		EndIf
		If $bilder And $seiten > 0 Then ListeBild($g, 3)
		MouseClick("left", $nameX, $ziel, 1, 0)
		; springt die Liste danach nochmal nach oben, von vorn suchen; beobachtet wird die oberste Zeile (bzw.
		; die zweite, wenn die markierte oben steht), die markierte selbst zeichnet MO nach dem Klick noch um
		Local $ref = ($ziel = $y0) ? $y0 + $ZeilenHoehe : $y0
		Sleep(150)
		Local $bild = ZeilenBild($g, $ref), $t = TimerInit(), $gesprungen = False
		While TimerDiff($t) < $nachkontrolle
			Sleep(100)
			If ZeilenBild($g, $ref) <> $bild Then
				$gesprungen = True
				ExitLoop
			EndIf
		WEnd
		If Not $gesprungen Then ExitLoop
		If $prot Then Protokoll("Abhaken: Liste " & Round(TimerDiff($t)) & " ms nach dem Markieren nochmal neu aufgebaut (" & _
				$versuch & ". Versuch)")
		ListeRuhig($g, $ruhe)
	Next
	MouseMove($alt[0], $alt[1], 0)
	If $prot Then Protokoll("Abhaken: fertig nach " & Round(TimerDiff($tAbhaken)) & " ms")
	If $bilder Then
		Sleep(300)
		ListeBild($g, 4)
		If $prot Then Protokoll("Abhaken: am Ende " & ScrollText($hGrid) & ", Bilder in " & @AppDataDir & "\MOReiter\Abhaken1-4.png")
	EndIf
	Return True
EndFunc

; Bildlaufleiste der Liste fuer das Protokoll: "Pos x von min-max, Seite n"
Func ScrollText($hGrid)
	Local $si = DllStructCreate("uint cbSize;uint fMask;int nMin;int nMax;uint nPage;int nPos;int nTrackPos")
	$si.cbSize = DllStructGetSize($si)
	$si.fMask = 0x17 ; SIF_ALL
	Local $r = DllCall("user32.dll", "bool", "GetScrollInfo", "hwnd", $hGrid, "int", 1, "struct*", $si)
	If @error Or Not $r[0] Then Return "Bildlauf nicht lesbar"
	Return "Bildlauf " & $si.nPos & " von " & $si.nMin & "-" & $si.nMax & ", Seite " & $si.nPage
EndFunc

; speichert die Liste als Abhaken<$nr>.png
Func ListeBild($g, $nr)
	DirCreate(@AppDataDir & "\MOReiter")
	_ScreenCapture_Capture(@AppDataDir & "\MOReiter\Abhaken" & $nr & ".png", $g[0], $g[1], $g[0] + $g[2] - 1, $g[1] + $g[3] - 1, False)
EndFunc

; liegt die Zeile mit Mitte $y ganz im sichtbaren Teil der Liste $g?
Func ZeileSichtbar($g, $y)
	Return $y - Int($ZeilenHoehe / 2) >= $g[1] + $KopfHoehe And $y + Int($ZeilenHoehe / 2) <= $g[1] + $g[3] - 3
EndFunc

; Pruefsummen der Zeile mit Mitte $y ohne Randspalte, Rahmen der Markierung und Bildlaufleiste, auch ohne
; die Spalte "Wart" ([Tagesuebersicht] WartVon bis WartBis, vom linken Rand der Liste): die zaehlt minuetlich
; weiter, sonst waere die Zeile nach einem Minutenwechsel nicht wiederzuerkennen
Func ZeilenBild($g, $y)
	If Not BildLesen($g[0], $y - 6, $g[0] + $g[2] - 1, $y + 6) Then Return ""
	Local $sp = ZeilenSpalten($g), $r = ZeilenSumme($y, $sp)
	$gBild = 0
	Return $r
EndFunc

; Bildschirm-x der verglichenen Abschnitte einer Zeile: [0]..[1] und [2]..[3]; [2] = -1, wenn die Spalte
; "Wart" nicht ausgelassen werden kann
Func ZeilenSpalten($g)
	Local $sp[4] = [$g[0] + $RandSpalteX + 6, $g[0] + $g[2] - 40, -1, -1]
	Local $w1 = $g[0] + Int(Einst("Tagesuebersicht", "WartVon", $defWartVon))
	Local $w2 = $g[0] + Int(Einst("Tagesuebersicht", "WartBis", $defWartBis))
	If $w1 <= $sp[0] Or $w2 >= $sp[1] Or $w2 <= $w1 Then Return $sp
	$sp[2] = $w2 + 1
	$sp[3] = $sp[1]
	$sp[1] = $w1 - 1
	Return $sp
EndFunc

; CRC32 der Zeile mit Mitte $y (13 Bildzeilen, Abschnitte $sp) aus dem eingelesenen Bild (BildLesen)
Func ZeilenSumme($y, $sp)
	Local $p = DllStructGetPtr($gBild), $crc = 0, $r
	For $yy = $y - 6 To $y + 6
		For $a = 0 To 2 Step 2
			If $sp[$a] < 0 Then ContinueLoop
			$r = DllCall("ntdll.dll", "dword", "RtlComputeCrc32", "dword", $crc, _
					"ptr", $p + (($yy - $gBildY) * $gBildB + $sp[$a] - $gBildX) * 4, "int", ($sp[$a + 1] - $sp[$a] + 1) * 4)
			If @error Then Return ""
			$crc = $r[0]
		Next
	Next
	Return Hex($crc, 8)
EndFunc

; sucht die nachrueckende Zeile (Bild $folge) unter den sichtbaren; nicht zu sehen und steht die Liste wieder
; oben (oberste Zeile $y0 hat nicht mehr das Bild $obenBild), dann seitenweise hinunterblaettern, bis sie
; auftaucht oder sich die Liste nicht mehr bewegt. Rueckgabe Bildschirm-Y ihrer Mitte oder -1,
; $seiten = Zahl der geblaetterten Seiten
Func Nachrueckende($g, $mitte, $folge, $nameX, $y0, $obenBild, ByRef $seiten, $prot)
	Local $ziel = -1, $k
	$seiten = 0
	If $folge = "" Then Return -1
	While True
		$ziel = ZeileFinden($g, $mitte, $folge, $k)
		If $ziel >= 0 Then
			If $prot Then Protokoll("Abhaken: nachrueckende Zeile nach " & $seiten & " Seiten hinunter " & $k & _
					" Zeilen neben der Stelle der abgehakten wiedergefunden")
			Return $ziel
		EndIf
		If $seiten >= 100 Or ZeilenBild($g, $y0) = $obenBild Or Not SeiteHinunter($g, $nameX, $y0, $seiten = 0) Then ExitLoop
		$seiten += 1
	WEnd
	If $prot Then Protokoll("Abhaken: nach " & $seiten & " Seiten hinunter nicht gefunden")
	Return -1
EndFunc

; wartet, bis sich die Liste $ruhig ms lang nicht mehr veraendert hat, hoechstens 5 s; False, wenn nicht
Func ListeRuhig($g, $ruhig = 700)
	Local $x2 = $g[0] + $g[2] - 40, $y1 = $g[1] + $KopfHoehe, $y2 = $g[1] + $g[3] - 4
	Local $bild = PixelChecksum($g[0] + $RandSpalteX + 6, $y1, $x2, $y2), $t = TimerInit(), $ruhe = TimerInit()
	While TimerDiff($t) < 5000
		Sleep(50)
		Local $neu = PixelChecksum($g[0] + $RandSpalteX + 6, $y1, $x2, $y2)
		If $neu <> $bild Then
			$bild = $neu
			$ruhe = TimerInit()
		ElseIf TimerDiff($ruhe) >= $ruhig Then
			Return True
		EndIf
	WEnd
	Return False
EndFunc

; sichtbare Zeile im Raster von $mitte mit dem Bild $bild: Bildschirm-Y ihrer Mitte, $k = Abstand zu
; $mitte in Zeilen; -1 wenn keine
Func ZeileFinden($g, $mitte, $bild, ByRef $k)
	; die Liste einmal einlesen und die Zeilen im Speicher vergleichen
	If $bild = "" Or Not BildLesen($g[0], $g[1], $g[0] + $g[2] - 1, $g[1] + $g[3] - 1) Then Return -1
	Local $sp = ZeilenSpalten($g)
	For $k = -60 To 60
		Local $y = $mitte + $k * $ZeilenHoehe
		If ZeileSichtbar($g, $y) And ZeilenSumme($y, $sp) = $bild Then
			$gBild = 0
			Return $y
		EndIf
	Next
	$gBild = 0
	Return -1
EndFunc

; blaettert die Liste mit "Bild runter" eine Seite hinunter; False, wenn sich dabei nichts mehr bewegt
; (Listenende). Ihre eigene Bildlaufleiste nimmt WM_VSCROLL nicht an, und die Tasten wirken erst mit dem
; Tastaturfokus in der Liste: beim ersten Mal ($zuerst) daher die oberste sichtbare Zeile (Mitte $y0) anklicken
Func SeiteHinunter($g, $nameX, $y0, $zuerst)
	Local $x2 = $g[0] + $g[2] - 40, $y1 = $g[1] + $KopfHoehe, $y2 = $g[1] + $g[3] - 4
	If $zuerst Then
		MouseClick("left", $nameX, $y0, 1, 0)
		Sleep(150)
	EndIf
	Local $vorher = PixelChecksum($g[0] + $RandSpalteX + 6, $y1, $x2, $y2)
	Send("{PGDN}")
	Local $t = TimerInit()
	While TimerDiff($t) < 1000
		Sleep(50)
		If PixelChecksum($g[0] + $RandSpalteX + 6, $y1, $x2, $y2) <> $vorher Then
			Sleep(100)
			Return True
		EndIf
	WEnd
	Return False
EndFunc

; wartet bis zu $ms ms, bis ein Kontextmenue sichtbar ($offen = True) bzw. keins mehr sichtbar ist;
; unsichtbare Menuefenster haelt Windows oft vorraetig, die zaehlen nicht
Func MenueWarten($offen, $ms = 2000)
	Local $t = TimerInit()
	While TimerDiff($t) < $ms
		Local $sichtbar = False, $liste = WinList("[CLASS:#32768]")
		For $i = 1 To $liste[0][0]
			If BitAND(WinGetState($liste[$i][1]), 2) Then $sichtbar = True
		Next
		If $sichtbar = $offen Then Return True
		Sleep(20)
	WEnd
	Return False
EndFunc

; Bildschirm-Y der Mitte der markierten Zeile, -1 wenn keine zu sehen ist
Func MarkierteZeile($g)
	Local $x = $g[0] + $RandSpalteX
	Local $p = PixelSearch($x, $g[1] + $KopfHoehe, $x, $g[1] + $g[3] - 3, 0x000000, 16)
	If @error Then Return -1
	; Treffer ist die obere Rahmenlinie, die Zeile ist 20 Pixel hoch
	Return $p[1] + Int($ZeilenHoehe / 2)
EndFunc

; 26.11.26: Alt+O in der Tagesuebersicht: Knopf "Offene To-Dos" druecken; bei eingeklappter Symbolleiste diese dafuer
; aufklappen (sie bleibt dann offen, man sieht den gewaehlten Knopf)
Func OffeneToDosKlick()
	Local $hWnd = _WinAPI_GetForegroundWindow()
	If _WinAPI_GetClassName($hWnd) <> $TagesKlasse Then Return False
	; Alt allein losgelassen sprange sonst in die Menueleiste
	AltMaskieren()
	Local $hKnopf = ControlGetHandle($hWnd, "", "[CLASS:TAdvGlowButton; TEXT:Offene To-Dos]")
	If @error Then Return Meldung("Knopf ""Offene To-Dos"" nicht gefunden")
	Local $p = WinGetPos($hKnopf)
	If @error Or Not KnopfZuSehen($hKnopf, $p) Then
		Local $hGrid = ControlGetHandle($hWnd, "", "[CLASS:TNewStringGrid; INSTANCE:1]")
		If @error Then Return Meldung("Liste der Tagesuebersicht nicht gefunden")
		; Symbolleiste klickt mit der echten Maus: erst Alt los
		If Not ModifierLos() Then Return Meldung("Alt bitte loslassen")
		Local $geklickt, $fehler = Symbolleiste($hWnd, $hGrid, True, $geklickt)
		If $fehler <> "" Then Return Meldung($fehler)
		$p = WinGetPos($hKnopf)
		If @error Then Return Meldung("Knopf ""Offene To-Dos"" nicht sichtbar")
	EndIf
	ControlClick($hWnd, "", $hKnopf, "left", 1, Int($p[2] / 2), Int($p[3] / 2))
	Return True
EndFunc

; der Knopf "Offene To-Dos" ist eingedrueckt hellblau hinterlegt; sonst steht in $gOffenGrund, warum nicht.
; Bei eingeklappter Symbolleiste ist der Knopf nicht zu sehen, dann gilt, was zuletzt zu sehen war
Func OffeneToDos($hWnd)
	Local $hKnopf = ControlGetHandle($hWnd, "", "[CLASS:TAdvGlowButton; TEXT:Offene To-Dos]")
	If @error Then
		$gOffenGrund = "Knopf ""Offene To-Dos"" nicht gefunden"
		Return False
	EndIf
	Local $p = WinGetPos($hKnopf)
	If @error Then
		$gOffenGrund = "Knopf ""Offene To-Dos"" nicht sichtbar"
		Return False
	EndIf
	If Not KnopfZuSehen($hKnopf, $p) Then
		If $gOffenZuletzt <> 0 Then Return True
		$gOffenGrund = "Symbolleiste eingeklappt, zuletzt war ""Offene To-Dos"" nicht gewaehlt"
		Return False
	EndIf
	Opt("PixelCoordMode", 1)
	PixelSearch($p[0] + 3, $p[1] + 3, $p[0] + 5, $p[1] + 5, $OffenFarbe, 30)
	$gOffenZuletzt = @error ? 0 : 1
	If $gOffenZuletzt Then Return True
	$gOffenGrund = "Knopf bei " & $p[0] & "," & $p[1] & " hat Farbe 0x" & Hex(PixelGetColor($p[0] + 4, $p[1] + 4), 6) & _
			" statt 0x" & Hex($OffenFarbe, 6)
	Return False
EndFunc

; Tagesuebersicht: Symbolleiste auf- ($auf = True) bzw. zuklappen, wenn noetig, mit einem Klick (echte Maus)
; auf den Pfeil rechts ueber der Liste, und warten, bis der Knopf "Offene To-Dos" erscheint bzw. verschwindet
; und die Liste an ihrem neuen Platz ruhig ist. Der Pfeil liegt [Tagesuebersicht] PfeilX (vom rechten Rand
; der Liste) und PfeilY (ueber ihrer Oberkante) entfernt und muss dort als dunkles Zeichen auf hellem Grund
; zu sehen sein. $geklickt = ob geklickt wurde; Rueckgabe "" oder der Grund des Fehlschlags
Func Symbolleiste($hWnd, $hGrid, $auf, ByRef $geklickt)
	$geklickt = False
	Local $was = $auf ? "aufklappen" : "wieder einklappen"
	Local $hKnopf = ControlGetHandle($hWnd, "", "[CLASS:TAdvGlowButton; TEXT:Offene To-Dos]")
	If @error Then Return ""
	Local $p = WinGetPos($hKnopf)
	If @error Or KnopfZuSehen($hKnopf, $p) = $auf Then Return ""
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Liste der Tagesuebersicht nicht sichtbar"
	Local $x = $g[0] + $g[2] - Int(Einst("Tagesuebersicht", "PfeilX", $defPfeilX))
	Local $y = $g[1] - Int(Einst("Tagesuebersicht", "PfeilY", $defPfeilY))
	Opt("PixelCoordMode", 1)
	Opt("MouseCoordMode", 1)
	PixelSearch($x - 6, $y - 6, $x + 6, $y + 6, 0x000000, 0x60)
	If @error Then Return "Symbolleiste " & $was & ": Pfeil bei " & $x & "," & $y & " nicht gefunden"
	Local $alt = MouseGetPos()
	MouseClick("left", $x, $y, 1, 0)
	MouseMove($alt[0], $alt[1], 0)
	$geklickt = True
	Local $t = TimerInit()
	While TimerDiff($t) < 2000
		Sleep(50)
		$p = WinGetPos($hKnopf)
		If Not @error And KnopfZuSehen($hKnopf, $p) = $auf Then
			; bis die Liste an ihrem neuen Platz gezeichnet ist
			Sleep(100)
			$g = WinGetPos($hGrid)
			If Not @error Then ListeRuhig($g, 300)
			Return ""
		EndIf
	WEnd
	Return "Symbolleiste " & $was & ": Klick auf den Pfeil bei " & $x & "," & $y & " hat nicht gewirkt"
EndFunc

; liegt an der Stelle $p (WinGetPos) des Knopfs wirklich der Knopf oben? Nicht bei eingeklappter Symbolleiste
Func KnopfZuSehen($hKnopf, $p)
	If Not _WinAPI_IsWindowVisible($hKnopf) Or $p[2] < 8 Or $p[3] < 8 Then Return False
	Local $pt = DllStructCreate("int X;int Y")
	$pt.X = $p[0] + 4
	$pt.Y = $p[1] + 4
	Local $h = _WinAPI_WindowFromPoint($pt)
	If $h = $hKnopf Then Return True
	Local $r = DllCall("user32.dll", "bool", "IsChild", "hwnd", $hKnopf, "hwnd", $h)
	Return Not @error And $r[0]
EndFunc

; wartet bis zu 3 s, bis Strg, Alt, AltGr und Umschalt losgelassen sind
Func ModifierLos()
	Local $t = TimerInit()
	While TimerDiff($t) < 3000
		If Not (Gedrueckt(0x10) Or Gedrueckt(0x11) Or Gedrueckt(0x12)) Then Return True
		Sleep(20)
	WEnd
	Return False
EndFunc

; Strg+Alt+Umsch+A in der Tagesuebersicht: Maus auf die Spalte "Bereich" halten
Func KalibBereich()
	Local $hGrid = ControlGetHandle(WinGetHandle("[ACTIVE]"), "", "[CLASS:TNewStringGrid; INSTANCE:1]")
	If @error Then Return Meldung("Liste der Tagesuebersicht nicht gefunden")
	Opt("MouseCoordMode", 1)
	Local $m = MouseGetPos(), $g = WinGetPos($hGrid)
	Local $x = $m[0] - $g[0]
	If $x < 0 Or $x >= $g[2] Then Return Meldung("Maus steht nicht auf der Liste")
	DirCreate(@AppDataDir & "\MOReiter")
	IniWrite($Ini, "Tagesuebersicht", "BereichX", $x)
	Hinweis("Spalte Bereich kalibriert: " & $x)
	Return True
EndFunc

; Pfeil rechts neben der Patientensuche: der Knopf ganz rechts im Panel des Suchfelds
; (die Knoepfe sind TAdvSmoothButton ohne Text, daher Auswahl ueber die Lage)
Func LetztePatienten()
	Local $hWnd = MOZentrale()
	If @error Then Return MOStarten()
	Local $hKnopf = LetztePatKnopf($hWnd)
	If Not $hKnopf Then Return Meldung("Pfeil neben der Patientensuche nicht gefunden")
	Return KnopfKlick($hWnd, $hKnopf)
EndFunc

Func LetztePatKnopf($hWnd)
	Local $hSuche = ControlGetHandle($hWnd, "", "[CLASS:TAlnumEdit; INSTANCE:1]")
	If @error Then Return 0
	Return RandKnopf(_WinAPI_GetParent($hSuche), "rechts")
EndFunc

; drei Striche links oben: der oberste, linkeste Knopf im Kopfbereich
Func Menue()
	Local $hWnd = MOZentrale()
	If @error Then Return MOStarten()
	Local $hKnopf = MenueKnopf($hWnd)
	If Not $hKnopf Then Return Meldung("Menueknopf nicht gefunden")
	Return KnopfKlick($hWnd, $hKnopf)
EndFunc

Func MenueKnopf($hWnd)
	Local $hKopf = ControlGetHandle($hWnd, "", "[CLASS:THeaderForm; INSTANCE:1]")
	If @error Then Return 0
	Return RandKnopf($hKopf, "linksoben")
EndFunc

; sichtbarer TAdvSmoothButton unterhalb von $hEltern, der am weitesten rechts bzw. links oben liegt
Func RandKnopf($hEltern, $wo)
	Local $liste = _WinAPI_EnumChildWindows($hEltern)
	If @error Then Return 0
	Local $best = 0, $bestWert = 0
	For $i = 1 To $liste[0][0]
		If $liste[$i][1] <> "TAdvSmoothButton" Then ContinueLoop
		Local $p = WinGetPos($liste[$i][0])
		If @error Then ContinueLoop
		Local $wert = ($wo = "rechts") ? $p[0] : -($p[1] * 100000 + $p[0])
		If $best = 0 Or $wert > $bestWert Then
			$best = $liste[$i][0]
			$bestWert = $wert
		EndIf
	Next
	Return $best
EndFunc

; klickt in die Mitte des Knopfs $hKnopf
Func KnopfKlick($hWnd, $hKnopf)
	Local $p = WinGetPos($hKnopf)
	If @error Then Return Meldung("Knopf nicht gefunden")
	WinActivate($hWnd)
	WinWaitActive($hWnd, "", 2)
	If Einst("Allgemein", "EchteMaus", "0") = "1" Then
		Local $alt = MouseGetPos()
		Opt("MouseCoordMode", 1)
		MouseClick("left", $p[0] + Int($p[2] / 2), $p[1] + Int($p[3] / 2), 1, 0)
		MouseMove($alt[0], $alt[1], 0)
		Return True
	EndIf
	If Not ControlClick($hWnd, "", $hKnopf, "left", 1, Int($p[2] / 2), Int($p[3] / 2)) Then Return Meldung("Klick fehlgeschlagen")
	Return True
EndFunc

; wechselt bei Bedarf zur Kartei und klickt dort auf den Filter Nr. $i (0-basiert)
Func FilterWahl($i)
	If $i < 0 Then Return Meldung("Unbekannter Filter")
	EinblendungWeg()
	Local $hWnd, $hCtrl
	If Not HolLeiste($hWnd, $hCtrl) Then Return False
	; zeigt die offene Anwenderansicht schon Filter, bleibt es bei ihr, sonst zur gemerkten bzw. eingestellten wechseln
	Local $hier = FilterHier($hWnd, $hCtrl)
	If $hier = "" Then
		Local $ax, $ay
		If Not FilterAnsicht($hWnd, $hCtrl, $ax, $ay) Then Return Meldung("Anwenderansicht der Filter nicht gefunden")
		FilterProtokoll($hWnd, $hCtrl, $ax)
		If Not PunktAktiv($hWnd, $hCtrl, $ax, $ay) Then
			Local $p = WinGetPos($hCtrl)
			If @error Then Return Meldung("Reiterleiste nicht gefunden")
			If Not KlickPunkt($hWnd, $p[0] + $ax, $p[1] + $ay, "Reiterleiste verdeckt oder nicht sichtbar") Then Return False
			Sleep(Int(Einst("Filter", "Warten", $defFilterWarten)))
		EndIf
	EndIf
	; ein Suchtext der Anwenderansicht ("Suchtext" der Karteikarte) filterte auch die Liste des neuen Filters
	If Einst("Allgemein", "SucheLeeren", "1") = "1" Then SucheLeeren($hWnd)
	Local $unten = ($hier = "") ? FilterUnten($hWnd) : ($hier = "unten")
	If $unten Then
		Local $uy = 0
		Local $mitten = FilterUntenReiter($hWnd, $uy)
		If Not IsArray($mitten) Then Return Meldung("Keine Filter-Reiter unter der Karteikarte gefunden")
		If $i >= UBound($mitten) Then Return Meldung("Filter " & $i + 1 & " nicht sichtbar (nur " & UBound($mitten) & " Reiter zu sehen)")
		Return KlickPunkt($hWnd, $mitten[$i], $uy, "Filter-Reiter verdeckt oder nicht sichtbar")
	EndIf
	Local $x = Int(Einst("Filter", "X", $defFilterX))
	Local $y = Int(Einst("Filter", "Y", $defFilterY)) + $i * Number(Einst("Filter", "Abstand", $defFilterAbstand))
	Return KlickBei($hWnd, $hCtrl, $x, Round($y))
EndFunc

; klickt an die Stelle $x,$y relativ zur Reiterleiste, und zwar auf das Control, das dort liegt
; (die Filterliste ist ein anderes Control als die Reiterleiste)
Func KlickBei($hWnd, $hCtrl, $x, $y)
	Local $p = WinGetPos($hCtrl)
	If @error Then Return Meldung("Reiterleiste nicht gefunden")
	Return KlickPunkt($hWnd, $p[0] + $x, $p[1] + $y, "Filterliste verdeckt oder nicht sichtbar")
EndFunc

; liegen die Filter-Registrierkarten-Reiter unten (statt links)? [Filter] Lage=links bzw. unten, sonst (auto) beim
; ersten Mal in der Anwenderansicht der Filter am Bildschirm erkannt und gemerkt (bis zum Neustart oder Kalibrieren)
Func FilterUnten($hWnd)
	Local $lage = Einst("Filter", "Lage", $defFilterLage)
	If $lage = "links" Or $lage = "unten" Then Return $lage = "unten"
	If $gFilterLage = "" Then $gFilterLage = FilterLageErkennen($hWnd)
	Return $gFilterLage = "unten"
EndFunc

; "links", wenn links neben der Karteikarte eine weitere Liste steht (die Filterliste) bzw. an der Stelle des ersten
; Filters links ([Filter] X, Y) ein Element links neben der Karteikarte liegt, "unten", wenn unter ihr mehrere Reiter
; zu sehen sind, sonst "" (z.B. andere Anwenderansicht aktiv: dann beim naechsten Mal wieder)
Func FilterLageErkennen($hWnd)
	$gFilterInfo = "keine Karteikarte"
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return ""
	Local $g = WinGetPos($hGrid)
	If @error Then Return ""
	$gFilterInfo = "Karteikarte " & $g[0] & "," & $g[1] & " " & $g[2] & "x" & $g[3] & ", weitere Listen:"
	Local $liste = _WinAPI_EnumChildWindows($hWnd, True)
	If Not @error Then
		For $i = 1 To $liste[0][0]
			If $liste[$i][1] <> "TmoStringGrid" Or $liste[$i][0] = $hGrid Then ContinueLoop
			Local $p = WinGetPos($liste[$i][0])
			If @error Then ContinueLoop
			$gFilterInfo &= " " & $p[0] & "," & $p[1] & " " & $p[2] & "x" & $p[3] & (_WinAPI_IsWindowVisible($liste[$i][0]) ? "" : "(unsichtbar)")
			; links daneben und in der Hoehe ueberlappend
			If $p[0] + $p[2] <= $g[0] + 5 And $p[1] < $g[1] + $g[3] And $p[1] + $p[3] > $g[1] Then Return "links"
		Next
	EndIf
	; die Filterliste ist nicht immer ein TmoStringGrid: was liegt an der Stelle des ersten Filters links?
	Local $hCtrl = ControlGetHandle($hWnd, "", Einst("Allgemein", "Control", $defCtrl))
	Local $r = $hCtrl ? WinGetPos($hCtrl) : 0
	If IsArray($r) Then
		Local $px = $r[0] + Int(Einst("Filter", "X", $defFilterX)), $py = $r[1] + Int(Einst("Filter", "Y", $defFilterY))
		Local $pt = DllStructCreate("int X;int Y")
		DllStructSetData($pt, "X", $px)
		DllStructSetData($pt, "Y", $py)
		Local $h = _WinAPI_WindowFromPoint($pt)
		Local $q = ($h And $h <> $hGrid And _WinAPI_GetAncestor($h, 2) = $hWnd) ? WinGetPos($h) : 0
		$gFilterInfo &= "; beim 1. Filter links (" & $px & "," & $py & ") " & (IsArray($q) ? _WinAPI_GetClassName($h) & " " & _
				$q[0] & "," & $q[1] & " " & $q[2] & "x" & $q[3] : "nichts")
		If IsArray($q) Then
			If $q[0] + $q[2] <= $g[0] + 5 And $px < $g[0] Then Return "links"
			; oder der Container der Karteikarte zeichnet die Filter selbst (TmoOfficePager): dann steht links neben der
			; Karteikarte ein Streifen von mindestens 60 Pixeln, und an der Stelle des ersten Filters steht Schrift
			If $q[0] < $g[0] And $q[0] + $q[2] > $g[0] And $g[0] - $q[0] >= 60 And $px > $q[0] And $px < $g[0] Then
				Local $schrift = ReiterSuchen($q[0] + 2, $py - 4, $g[0] - 2, $py + 4, 0)
				$gFilterInfo &= ", Schrift dort: " & (IsArray($schrift) ? "ja" : "nein")
				If IsArray($schrift) Then Return "links"
			EndIf
		EndIf
	EndIf
	Local $y = 0
	Local $mitten = FilterUntenReiter($hWnd, $y)
	$gFilterInfo &= "; unten bei y=" & $y & " " & (IsArray($mitten) ? UBound($mitten) : 0) & " Reiter"
	If IsArray($mitten) And UBound($mitten) >= 2 Then Return "unten"
	Return ""
EndFunc

; Filter-Reiter unten: Bildschirm-X der Mitten aller sichtbaren Reiter, $y (Bildschirm) ihre Zeile (9 Zeilen um $y
; werden abgesucht); rechts bleiben 30 Pixel fuer die Blaetterpfeile frei; 0 ohne sichtbare Karteikarte
Func FilterUntenReiter($hWnd, ByRef $y)
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return 0
	Local $g = WinGetPos($hGrid)
	If @error Then Return 0
	$y = $g[1] + $g[3] + Int(Einst("Filter", "UntenY", $defFilterUntenY))
	Return ReiterSuchen($g[0], $y - 4, $g[0] + $g[2] - 30, $y + 4, 0)
EndFunc

; Reiter am Bildschirm: Bildschirm-X der Mitten aller Beschriftungen im Rechteck $x1,$y1 - $x2,$y2 (dunkle Pixel);
; Luecken ab 7 Pixeln trennen die Reiter (Wortabstaende sind kleiner), eine Luecke ueber $schluss Pixel beendet die
; Reihe (dahinter liegen z.B. Symbole, 0: nie); 0, wenn keine da sind
Func ReiterSuchen($x1, $y1, $x2, $y2, $schluss)
	If Not BildLesen($x1, $y1, $x2, $y2) Then Return 0
	Local $mitten[0], $anfang = -1, $ende = -1
	For $x = $x1 To $x2
		Local $dunkel = False
		For $yy = $y1 To $y2
			Local $f = BildFarbe($x, $yy)
			If $f >= 0 And BitAND($f, 0xFF) + BitAND(BitShift($f, 8), 0xFF) + BitAND(BitShift($f, 16), 0xFF) < 360 Then
				$dunkel = True
				ExitLoop
			EndIf
		Next
		If Not $dunkel Then ContinueLoop
		If $anfang >= 0 And $schluss > 0 And $x - $ende > $schluss Then ExitLoop
		If $anfang >= 0 And $x - $ende >= 7 Then
			ReDim $mitten[UBound($mitten) + 1]
			$mitten[UBound($mitten) - 1] = Int(($anfang + $ende) / 2)
			$anfang = -1
		EndIf
		If $anfang < 0 Then $anfang = $x
		$ende = $x
	Next
	If $anfang >= 0 Then
		ReDim $mitten[UBound($mitten) + 1]
		$mitten[UBound($mitten) - 1] = Int(($anfang + $ende) / 2)
	EndIf
	If UBound($mitten) = 0 Then Return 0
	Return $mitten
EndFunc

; Stelle (relativ zur Reiterleiste) der Anwenderansicht mit den Krankenblattfiltern ([Filter] Ansicht=, gibt es
; weniger Ansichten, die letzte); die Reiter werden einmal am Bildschirm gesucht und gemerkt, solange die Reiterleiste
; gleich bleibt; sind keine zu erkennen, gilt der Reiter [Filter] Reiter= mit seiner kalibrierten Lage
Func FilterAnsicht($hWnd, $hCtrl, ByRef $x, ByRef $y)
	Local $p = AnsichtenSuchen($hWnd, $hCtrl)
	If Not IsArray($p) Then Return False
	If Not IsArray($gAnsichten) Then Return HolPos(Einst("Filter", "Reiter", $defFilterReiter), $x, $y)
	Local $n, $ansicht = Einst("Filter", "Ansicht", $defFilterAnsicht)
	If StringIsDigit($ansicht) And Int($ansicht) > 0 Then
		$n = Int($ansicht)
	Else
		$n = Int(IniRead($Ini, "Filter", "AnsichtGemerkt", $defFilterAnsichtZahl))
	EndIf
	If $n < 1 Then $n = 1
	If $n > UBound($gAnsichten) Then $n = UBound($gAnsichten)
	$x = $gAnsichten[$n - 1] - $p[0]
	$y = Int($p[3] / 2)
	Return True
EndFunc

; sucht die Reiter der Anwenderansichten nach $gAnsichten (Bildschirm-X ihrer Mitten, 0 wenn keine zu erkennen),
; falls sich die Reiterleiste seit dem letzten Mal veraendert hat; liefert deren WinGetPos (0 ohne Leiste)
Func AnsichtenSuchen($hWnd, $hCtrl)
	Local $p = WinGetPos($hCtrl)
	If @error Then Return 0
	Local $fuer = $hCtrl & "|" & $p[0] & "|" & $p[1] & "|" & $p[2] & "|" & $p[3]
	If $gAnsichtenFuer <> $fuer Then
		If Not WinActive($hWnd) Then
			WinActivate($hWnd)
			WinWaitActive($hWnd, "", 2)
			Sleep(100) ; bis das Fenster neu gezeichnet ist
		EndIf
		; mittlere Zeilen der Leiste (oben und unten liegen Randlinien), nach 50 Pixeln Luecke kommen keine Reiter mehr
		$gAnsichten = ReiterSuchen($p[0], $p[1] + Int($p[3] * 0.3), $p[0] + $p[2] - 1, $p[1] + Int($p[3] * 0.7), 50)
		If IsArray($gAnsichten) Then $gAnsichtenFuer = $fuer
	EndIf
	Return $p
EndFunc

; Protokoll (Aufrufe.log), wenn ein Filterkuerzel die Anwenderansicht wechselt: was in der offenen gesehen wurde,
; welche Reiter oben erkannt und welcher davon aktiv ist, wohin gewechselt wird ($ax relativ zur Reiterleiste)
Func FilterProtokoll($hWnd, $hCtrl, $ax)
	Local $p = WinGetPos($hCtrl), $txt = ""
	If IsArray($p) And IsArray($gAnsichten) Then
		For $i = 0 To UBound($gAnsichten) - 1
			$txt &= " " & ($gAnsichten[$i] - $p[0]) & (PunktAktiv($hWnd, $hCtrl, $gAnsichten[$i] - $p[0], Int($p[3] / 2)) ? "(aktiv)" : "")
		Next
	EndIf
	Protokoll("Filter: offene Ansicht ohne Filter erkannt (" & $gFilterInfo & "); Reiterleiste " & (IsArray($p) ? $p[0] & "," & $p[1] & " " & _
			$p[2] & "x" & $p[3] : "?") & ", Ansichten bei" & ($txt = "" ? " (keine erkannt)" : $txt) & "; AnsichtGemerkt " & _
			IniRead($Ini, "Filter", "AnsichtGemerkt", "-") & ", Ansicht=" & Einst("Filter", "Ansicht", $defFilterAnsicht) & "; Wechsel nach x=" & $ax)
EndFunc

; zeigt die gerade offene Anwenderansicht Krankenblattfilter? Dann "links" bzw. "unten" (bei fest eingestellter Lage
; diese), sonst ""; bei Ansicht=auto wird ihre Nummer gemerkt (AnsichtGemerkt in der eigenen INI), damit Filterkuerzel
; aus anderen Ansichten dorthin wechseln
Func FilterHier($hWnd, $hCtrl)
	If Not WinActive($hWnd) Then
		WinActivate($hWnd)
		If Not WinWaitActive($hWnd, "", 2) Then Return ""
		Sleep(100) ; bis das Fenster neu gezeichnet ist
	EndIf
	Local $hier = FilterLageErkennen($hWnd)
	If $hier = "" Then Return ""
	Local $lage = Einst("Filter", "Lage", $defFilterLage)
	If $lage = "links" Or $lage = "unten" Then $hier = $lage
	$gFilterLage = $hier
	Local $ansicht = Einst("Filter", "Ansicht", $defFilterAnsicht)
	If StringIsDigit($ansicht) And Int($ansicht) > 0 Then Return $hier
	Local $p = AnsichtenSuchen($hWnd, $hCtrl)
	If Not IsArray($p) Or Not IsArray($gAnsichten) Then Return $hier
	For $i = 0 To UBound($gAnsichten) - 1
		If Not PunktAktiv($hWnd, $hCtrl, $gAnsichten[$i] - $p[0], Int($p[3] / 2)) Then ContinueLoop
		If Int(IniRead($Ini, "Filter", "AnsichtGemerkt", 0)) <> $i + 1 Then
			DirCreate(@AppDataDir & "\MOReiter")
			IniWrite($Ini, "Filter", "AnsichtGemerkt", $i + 1)
			Hinweis("Krankenblattfilter: Anwenderansicht " & $i + 1 & " gemerkt")
		EndIf
		ExitLoop
	Next
	Return $hier
EndFunc

; klickt an den Bildschirmpunkt $x,$y auf das Control, das dort liegt; $verdeckt ist die Meldung,
; wenn dort kein Control von $hWnd liegt
Func KlickPunkt($hWnd, $x, $y, $verdeckt)
	WinActivate($hWnd)
	WinWaitActive($hWnd, "", 2)
	If Einst("Allgemein", "EchteMaus", "0") = "1" Then
		Local $alt = MouseGetPos()
		Opt("MouseCoordMode", 1)
		MouseClick("left", $x, $y, 1, 0)
		MouseMove($alt[0], $alt[1], 0)
		Return True
	EndIf
	Local $pt = DllStructCreate("int X;int Y")
	$pt.X = $x
	$pt.Y = $y
	Local $hZiel = _WinAPI_WindowFromPoint($pt)
	; 2 = GA_ROOT: das Control muss zum Medical-Office-Fenster gehoeren
	If $hZiel = 0 Or _WinAPI_GetAncestor($hZiel, 2) <> $hWnd Then Return Meldung($verdeckt)
	_WinAPI_ScreenToClient($hZiel, $pt)
	If Not ControlClick($hWnd, "", $hZiel, "left", 1, $pt.X, $pt.Y) Then Return Meldung("Klick fehlgeschlagen")
	Return True
EndFunc

; merkt sich beim 1. Filter die Position, bei jedem anderen den Zeilenabstand zum 1.
Func KalibrierFilter($i)
	If $i < 0 Then Return Meldung("Unbekannter Filter")
	Local $hWnd, $hCtrl
	If Not HolLeiste($hWnd, $hCtrl) Then Return False
	Opt("MouseCoordMode", 1)
	Local $m = MouseGetPos(), $p = WinGetPos($hCtrl)
	Local $x = $m[0] - $p[0], $y = $m[1] - $p[1]
	DirCreate(@AppDataDir & "\MOReiter")
	$gFilterLage = ""
	If FilterUnten($hWnd) Then
		; Reiter unten: nur die Hoehe der Reiterzeile unter der Karteikarte, die Reiter selbst werden gesucht
		If $i > 0 Then
			Hinweis("Filter-Reiter unten: nur Strg+Alt+Umsch+^ auf dem ersten n" & ChrW(246) & "tig, die Reiter sucht MOReiter selbst")
			Return True
		EndIf
		Local $hGrid = KarteiListe($hWnd)
		If Not $hGrid Then Return Meldung("Keine Karteikarte sichtbar")
		Local $g = WinGetPos($hGrid)
		If @error Then Return Meldung("Karteikarte nicht sichtbar")
		IniWrite($Ini, "Filter", "UntenY", $m[1] - $g[1] - $g[3])
		Local $uy = 0
		Local $mitten = FilterUntenReiter($hWnd, $uy)
		Hinweis("Filter-Reiter unten kalibriert: " & $m[1] - $g[1] - $g[3] & " Pixel unter der Karteikarte, " & _
				(IsArray($mitten) ? UBound($mitten) : 0) & " Reiter gefunden")
		Return True
	EndIf
	If $i = 0 Then
		IniWrite($Ini, "Filter", "X", $x)
		IniWrite($Ini, "Filter", "Y", $y)
		Hinweis("Filter 1 kalibriert: " & $x & ", " & $y)
	Else
		Local $abst = Round(($y - Int(Einst("Filter", "Y", $defFilterY))) / $i, 2)
		If $abst < 5 Then Return Meldung("Erst mit Strg+Alt+Umsch+^ den 1. Filter kalibrieren")
		IniWrite($Ini, "Filter", "Abstand", $abst)
		Hinweis("Filter-Zeilenabstand kalibriert: " & $abst)
	EndIf
	Return True
EndFunc

; sucht Medical Office und die sichtbare Reiterleiste
Func HolLeiste(ByRef $hWnd, ByRef $hCtrl)
	$hWnd = MOZentrale()
	If @error Then Return MOStarten()
	$hCtrl = ControlGetHandle($hWnd, "", Einst("Allgemein", "Control", $defCtrl))
	If @error Or Not BitAND(WinGetState($hCtrl), 2) Then Return Meldung("Reiterleiste nicht sichtbar (Patient geoeffnet?)")
	Return True
EndFunc

; liefert True bei Erfolg
Func Reiter($name)
	Local $x, $y
	Local $wechsel = ($name = "Wechsel" Or $name = "ePAWechsel")
	Local $hWnd, $hCtrl
	If Not HolLeiste($hWnd, $hCtrl) Then Return False
	If $name = "Wechsel" Then
		$name = ReiterAktiv("Kartei", $hWnd, $hCtrl) ? "Krankenblatt" : "Kartei"
	ElseIf $name = "ePAWechsel" Then
		$name = ReiterAktiv("ePA", $hWnd, $hCtrl) ? "ePAAbr" : "ePA"
	EndIf
	If Not HolPos($name, $x, $y) Then Return Meldung("Reiter """ & $name & """ nicht gefunden (so viele Anwenderansichten gibt es nicht)")
	If Einst("Allgemein", "SucheLeeren", "1") = "1" Then SucheLeeren($hWnd)

	If Einst("Allgemein", "EchteMaus", "0") = "1" Then
		; Ausweichweg, falls das Control auf gepostete Mausnachrichten nicht reagiert
		Local $p = WinGetPos($hCtrl), $alt = MouseGetPos()
		WinActivate($hWnd)
		WinWaitActive($hWnd, "", 2)
		Opt("MouseCoordMode", 1)
		MouseClick("left", $p[0] + $x, $p[1] + $y, 1, 0)
		MouseMove($alt[0], $alt[1], 0)
	Else
		WinActivate($hWnd)
		If Not ControlClick($hWnd, "", $hCtrl, "left", 1, $x, $y) Then Return Meldung("Klick fehlgeschlagen")
	EndIf
	Return True
EndFunc

; vor dem Reiterwechsel: steht im sichtbaren Suchfeld (z.B. "Suchtext" der Karteikarte) noch ein Suchtext, auf das
; Kreuz rechts daneben klicken (per Nachricht, ~10 ms). Jede Anwenderansicht hat ihr eigenes Suchfeld
; (TmoSearchEdit mit einem TAdvEdit darin, das Kreuz in den Pixeln rechts vom TAdvEdit); so ist jede beim
; Verlassen leer und beim Zurueckkehren ungefiltert
Func SucheLeeren($hWnd)
	Local $liste = _WinAPI_EnumChildWindows($hWnd, True)
	If Not IsArray($liste) Then Return
	For $i = 1 To $liste[0][0]
		If $liste[$i][1] <> "TmoSearchEdit" Then ContinueLoop
		Local $hSuch = $liste[$i][0], $hEdit = _WinAPI_GetWindow($hSuch, 5) ; GW_CHILD
		; ControlGetText fragt per WM_GETTEXT; _WinAPI_GetWindowText liefert bei Fenstern fremder Prozesse nur leer
		If Not $hEdit Or ControlGetText($hWnd, "", $hEdit) = "" Then ContinueLoop
		Local $p = WinGetPos($hSuch), $q = WinGetPos($hEdit)
		If Not IsArray($p) Or Not IsArray($q) Or $p[2] - $q[2] < 8 Then ContinueLoop
		ControlClick($hWnd, "", $hSuch, "left", 1, $p[2] - Int(($p[2] - $q[2]) / 2), Int($p[3] / 2))
	Next
EndFunc

; Stelle des Reiters $name relativ zur Reiterleiste: selbst kalibriert ([name] X, Y), sonst der wievielte Reiter
; am Bildschirm ([name] Nr=, Vorgabe Krankenblatt 1, Kartei 2, ePA 3, ePAAbr 4; False, wenn es so viele nicht gibt),
; sind dort keine Reiter zu erkennen, die eingebauten Werte
Func HolPos($name, ByRef $x, ByRef $y)
	Local $defX, $defY, $nr
	Switch $name
		Case "Krankenblatt"
			$defX = $defKrbX
			$defY = $defKrbY
			$nr = 1
		Case "Kartei"
			$defX = $defKarteiX
			$defY = $defKarteiY
			$nr = 2
		Case "ePA"
			$defX = $defEpaX
			$defY = $defEpaY
			$nr = 3
		Case "ePAAbr"
			$defX = $defEpaAbrX
			$defY = $defEpaAbrY
			$nr = 4
		Case Else
			Return False
	EndSwitch
	If Einst($name, "X", "") = "" Then
		Local $hWnd = WinGetHandle($MOFenster)
		Local $hCtrl = @error ? 0 : ControlGetHandle($hWnd, "", Einst("Allgemein", "Control", $defCtrl))
		Local $p = $hCtrl ? AnsichtenSuchen($hWnd, $hCtrl) : 0
		If IsArray($p) And IsArray($gAnsichten) Then
			Local $n = Int(Einst($name, "Nr", $nr))
			If $n < 1 Or $n > UBound($gAnsichten) Then Return False
			$x = $gAnsichten[$n - 1] - $p[0]
			$y = Int($p[3] / 2)
			Return True
		EndIf
	EndIf
	$x = Int(Einst($name, "X", $defX))
	$y = Int(Einst($name, "Y", $defY))
	Return True
EndFunc

; prueft am Bildschirm, ob der Reiter $name hellblau hinterlegt, also aktiv ist
; (eine PixelSearch ueber ein kleines Rechteck dauert nur wenige Millisekunden)
Func ReiterAktiv($name, $hWnd, $hCtrl)
	Local $x, $y
	If Not HolPos($name, $x, $y) Then Return False
	Return PunktAktiv($hWnd, $hCtrl, $x, $y)
EndFunc

; ist der Reiter an der Stelle $x,$y (relativ zur Reiterleiste) hellblau hinterlegt, also aktiv?
Func PunktAktiv($hWnd, $hCtrl, $x, $y)
	If Not WinActive($hWnd) Then
		WinActivate($hWnd)
		If Not WinWaitActive($hWnd, "", 2) Then Return False
		Sleep(100) ; bis das Fenster neu gezeichnet ist
	EndIf
	Local $p = WinGetPos($hCtrl)
	If @error Then Return False
	Local $farbe = Int(Einst("Allgemein", "AktivFarbe", $defAktivFarbe))
	Local $tol = Int(Einst("Allgemein", "Toleranz", $defToleranz))
	Opt("PixelCoordMode", 1)
	PixelSearch($p[0] + $x - 12, $p[1] + $y - 5, $p[0] + $x + 12, $p[1] + $y + 5, $farbe, $tol)
	Return Not @error
EndFunc

; merkt sich die aktuelle Mausposition relativ zur Reiterleiste
Func Kalibrieren($name)
	Local $hWnd = MOZentrale()
	If @error Then Return MOStarten()
	Local $hCtrl = ControlGetHandle($hWnd, "", Einst("Allgemein", "Control", $defCtrl))
	If @error Then Return Meldung("Reiterleiste nicht gefunden")
	Opt("MouseCoordMode", 1)
	Local $m = MouseGetPos(), $p = WinGetPos($hCtrl)
	Local $x = $m[0] - $p[0], $y = $m[1] - $p[1]
	If $x < 0 Or $y < 0 Or $x >= $p[2] Or $y >= $p[3] Then Return Meldung("Maus steht nicht auf der Reiterleiste")
	DirCreate(@AppDataDir & "\MOReiter")
	IniWrite($Ini, $name, "X", $x)
	IniWrite($Ini, $name, "Y", $y)
	Hinweis($name & " kalibriert: " & $x & ", " & $y)
	Return True
EndFunc

; startet die Zentrale, falls medoff.exe noch gar nicht laeuft (sonst ist z.B. nur der Login offen)
; liefert immer False, weil der Reiter erst nach dem Anmelden gewaehlt werden kann
; 15.12.26: Hauptfenster von Medical Office wie WinGetHandle($MOFenster), aber @error, solange das Anmeldefenster
; (TfrmMOLogin) offen ist: das Hauptfenster heisst dann schon "Medical Office" und wuerde sonst gefunden (die Aufrufer
; gehen dann ueber MOStarten, das mit hinterlegtem Kennwort anmeldet)
Func MOZentrale()
	Local $l = WinList("[CLASS:TfrmMOLogin]")
	For $i = 1 To $l[0][0]
		If BitAND(WinGetState($l[$i][1]), 2) Then Return SetError(1, 0, 0)
	Next
	Local $h = WinGetHandle($MOFenster)
	If @error Then Return SetError(1, 0, 0)
	Return $h
EndFunc

; 15.12.26: ueber "MOReiter.exe MOBereit warten" in einem eigenen Prozess (dauert, der residente MOReiter bliebe sonst
; stehen): mit hinterlegtem Kennwort (MOReiter.exe Kennwort) anmelden, sonst das Anmeldefenster nach vorn holen und auf
; den Anwender warten; die Taste danach noch einmal druecken
Func MOStarten()
	; nicht mehrfach, solange ein Start noch laeuft (MOBereit wartet bis zu [MOStart] StartSek= 240 s)
	Static $tLetzt = 0
	If $tLetzt And TimerDiff($tLetzt) < 240000 Then Return Meldung("Medical Office wird schon gestartet bzw. wartet auf die Anmeldung")
	; 15.12.26: auch ohne Kennwort ueber "MOBereit warten": startet MO bei Bedarf und holt das Anmeldefenster nach vorn
	Local $mitKw = (KennwortLesen() <> "")
	Local $pid = Run('"' & @AutoItExe & '"' & (@Compiled ? "" : ' "' & @ScriptFullPath & '"') & " MOBereit warten")
	If @error Or Not $pid Then Return Meldung("MOReiter MOBereit nicht gestartet")
	$tLetzt = TimerInit()
	; im residenten MOReiter: die laufende Aufgabe nach der Anmeldung von selbst wiederholen (NachAnmeldungPruefen)
	If $gLaeuft <> "" Then
		$gNachAnmeldung = $gLaeuft
		$gNachAnmeldungPid = $pid
		$gNachAnmeldungZeit = TimerInit()
		Return Meldung($mitKw ? "Medical Office wird gestartet und angemeldet, danach geht es von selbst weiter" : _
				"Bitte in Medical Office anmelden, danach geht es von selbst weiter")
	EndIf
	Return Meldung($mitKw ? "Medical Office wird gestartet und angemeldet, danach bitte noch einmal" : _
			"Bitte in Medical Office anmelden, danach die Taste noch einmal")
EndFunc

; 15.12.26: aus der Hauptschleife: ist das MOBereit von MOStarten fertig und MO angemeldet, die gemerkte Aufgabe
; wiederholen; endet es ohne Anmeldung oder dauert es laenger als 7 Minuten, die Aufgabe vergessen
Func NachAnmeldungPruefen()
	If ProcessExists($gNachAnmeldungPid) Then
		If TimerDiff($gNachAnmeldungZeit) > 420000 Then $gNachAnmeldung = ""
		Return
	EndIf
	Local $hMO = MOZentrale()
	If Not @error And $hMO Then
		Protokoll("nach der Anmeldung in MO: " & $gNachAnmeldung)
		$gAufgabe = $gNachAnmeldung
	EndIf
	$gNachAnmeldung = ""
EndFunc

; virtueller Tastencode des Ue nach dem Tastaturlayout (deutsch VK_OEM_1 = 0xBA)
Func UeTaste()
	Local $r = DllCall("user32.dll", "short", "VkKeyScanW", "word", 0xFC)
	If @error Or $r[0] = -1 Then Return 0xBA
	Return BitAND($r[0], 0xFF)
EndFunc

; 22.11.26: Strg+Alt+Ue: Medikationsplan (bundeseinheitlicher Medikationsplan, BMP) aus einem Dokument als XML-Datei nach
; P:\BMP, benannt wie vom BMP-Scanner, so dass Medical Office die Medikamente von dort uebernehmen kann. Das Lesen macht
; BmpLesen.exe ([BMP] Programm=, neben MOReiter.exe; C++, s. BmpLesen.cpp): es sucht auf jeder Seite des PDFs bzw. Bildes
; den Data-Matrix-Code des Plans und entpackt dazu auch die .moc-Dateien aus dem Dateispeicher von Medical Office.
;   $wo = "MO": Dokument(e) der markierten Zeile der Karteikarte: Datum und Uhrzeit der Zeile per Texterkennung
;         (KarteiZeilen, das Datum steht nur in der ersten Zeile eines Tages, sonst gilt das letzte darueber im Bild), dazu
;         die Dateien (PDF, Bilder) der Eintraege des Patienten mit diesem Tag und dieser Minute aus medoff (ltag, datafile);
;         ist die Uhrzeit nicht lesbar, alle des Tages, ist der Tag nicht lesbar, die des juengsten Tages mit dieser Uhrzeit.
;         Mehrere Eintraege derselben Minute (z.B. mehrere auf einmal aus der ePA uebernommene Dokumente) gehen alle an
;         BmpLesen, das nur aus denen mit einem Plan-Code etwas speichert
;   $wo = "FC": die im FreeCommander markierten Dateien (Alt+Einfg kopiert dort Pfad und Namen in die Zwischenablage)
;   $wo = "Explorer": die im Windows-Explorer markierten Dateien
; Gehoert der Plan laut seinen Patientendaten nicht zum Patienten (in Medical Office geoeffnet bzw. Ordner p:\dok\<Pat_id>),
; wird er trotzdem gespeichert, die Meldung sagt es aber deutlich
Func BmpErzeugen($wo)
	If Not ModifierLos() Then Return Meldung("Strg und Alt bitte loslassen")
	Local $pid = 0, $dateien, $herkunft = ""
	If $wo = "FC" Or $wo = "Explorer" Then
		$dateien = ($wo = "FC") ? BmpFCAuswahl() : BmpExplorerAuswahl()
		If @error Then Return Meldung("Medikationsplan: keine Datei markiert (" & (($wo = "FC") ? "FreeCommander" : "Explorer") & ")")
		; Patientennummer aus dem Dokumentenordner ([Dokumente] Dok=, Vorgabe p:\dok): <Dok>\<Pat_id>\...
		Local $dok = StringRegExpReplace(Einst("Dokumente", "Dok", "p:\dok"), "\\+$", "") & "\"
		If $dok <> "\" And StringLeft($dateien[0], StringLen($dok)) = $dok Then
			Local $m = StringRegExp(StringTrimLeft($dateien[0], StringLen($dok)), "^(\d{1,9})\\", 1)
			If Not @error Then $pid = Int($m[0])
		EndIf
	Else
		$dateien = BmpKarteiDateien($pid, $herkunft)
		If @error Then
			ToolTip("")
			Return Meldung("Medikationsplan: " & $dateien)
		EndIf
	EndIf
	Return BmpLesenAufrufen($dateien, $pid, $herkunft)
EndFunc

; Dateien der markierten Karteikarten-Zeile (s. BmpErzeugen); $pid = Pat_id, $herkunft = "vom TT.MM.JJJJ hh:mm" fuer die
; Meldung; bei Fehler @error und der Grund
Func BmpKarteiDateien(ByRef $pid, ByRef $herkunft)
	Local $hWnd = WinGetHandle($MOFenster)
	If @error Then Return SetError(1, 0, "Medical Office nicht gefunden")
	Local $hGrid = KarteiListe($hWnd)
	If Not $hGrid Then Return SetError(1, 0, "keine Karteikarte sichtbar")
	$pid = MOOffenePatId($hWnd)
	If $pid = 0 Then
		Local $nach, $vor, $geb
		If Not PatientDaten($hWnd, $nach, $vor, $geb) Then Return SetError(1, 0, "Patient nicht gefunden")
		$pid = MOPatNr($nach, $vor, $geb)
		If @error Then Return SetError(1, 0, "Patientennummer nicht eindeutig (" & $pid & ")")
		$pid = Int($pid)
	EndIf
	Local $markiert, $ym = KarteiMarkiertY($hGrid, $markiert)
	If Not $markiert Then Return SetError(1, 0, "keine markierte Zeile in der Karteikarte")
	HinweisStehend("Medikationsplan: markierte Zeile wird gelesen ...")
	Local $fehler = OcrBereit()
	If $fehler <> "" Then Return SetError(1, 0, "Texterkennung nicht gestartet: " & $fehler)
	Local $z
	KarteiZeilen($hGrid, $z)
	Local $ocrFehler = @error
	OcrSpaeterBeenden()
	If $ocrFehler Then Return SetError(1, 0, $z)
	; erkannte Zeile der Markierung: y (Mitte der ersten Textzeile) etwa 8 Pixel unter deren Oberkante
	Local $i = -1, $best = 99
	For $k = 0 To UBound($z) - 1
		Local $dy = $z[$k][3] - $ym
		If $dy < -3 Or $dy > 24 Then ContinueLoop
		If Abs($dy - 8) < $best Then
			$best = Abs($dy - 8)
			$i = $k
		EndIf
	Next
	If $i < 0 Then Return SetError(1, 0, "markierte Zeile nicht lesbar")
	; Tag der Zeile: ihr eigenes Datum, sonst das der naechsten Datumszeile darueber (das Datum steht nur in der ersten Zeile
	; eines Tages); dazu das naechste darunter und die Richtung der Liste (1 = neueste unten, -1 = neueste oben, 0 = unbekannt)
	Local $tag = KarteiZeilenTag($z, $i), $zeit = $z[$i][1], $unten = "", $richtung = 0, $vorig = ""
	For $k = $i + 1 To UBound($z) - 1
		If $z[$k][0] <> "" Then
			$unten = $z[$k][0]
			ExitLoop
		EndIf
	Next
	For $k = 0 To UBound($z) - 1
		If $z[$k][0] = "" Then ContinueLoop
		If $vorig <> "" And $z[$k][0] <> $vorig Then
			$richtung = (Number($z[$k][0]) > Number($vorig)) ? 1 : -1
			ExitLoop
		EndIf
		$vorig = $z[$k][0]
	Next
	BmpLog("Karteikarte: markiert y=" & $ym & ", Zeile " & $i & ", eigenes Datum " & ($z[$i][0] <> "") & ", Tag " & $tag & _
			", Zeit " & $zeit & ", darunter " & $unten & ", Richtung " & $richtung & "; gelesen: " & KarteiZeilenText($z))
	If $tag = "" And $zeit = "" Then Return SetError(1, 0, "Datum und Uhrzeit der markierten Zeile nicht lesbar")
	Local $cn = DBVerbinden("medoff")
	If @error Then Return SetError(1, 0, $cn)
	Local $basis = "l.FPatnr=" & Int($pid), $minute = ""
	If $zeit <> "" Then $minute = " AND FLOOR(l.FZeit/60)=" & (Int(StringLeft($zeit, 2)) * 60 + Int(StringRight($zeit, 2)))
	; 1. Tag und Minute (bzw. nur eins davon); 2. findet das nichts und ist die Uhrzeit bekannt: nur die Minute, zwischen den
	; Datumszeilen darueber und darunter (z.B. das eigene Datum der markierten Zeile auf dem Markierungsblau nicht gelesen,
	; dann gilt sonst der Tag darueber), der naechste Tag in Leserichtung; ohne bekannte Richtung der juengste
	Local $erg, $fehlt = 0, $ersterTag = -1
	$erg = BmpKarteiAbfrage($cn, $basis & (($tag = "") ? "" : " AND l.FDatum=" & BmpTagNr($tag)) & $minute, "DESC", $zeit <> "", $herkunft, $fehlt, $ersterTag)
	If @error Then Return SetError(1, 0, $erg)
	; 2. eigenes Datum der Zeile, aber nichts gefunden: die Jahreszahl ist unsicher (die Texterkennung las z.B. "2026" als
	; "202" -> 2020), also Tag und Monat in jedem Jahr, bei mehreren das zur gelesenen Jahreszahl naechste
	If $ersterTag < 0 And $zeit <> "" And $z[$i][0] <> "" Then
		Local $tm = " AND DATE_FORMAT(DATE('1890-01-01') + INTERVAL l.FDatum DAY, '%m%d')='" & StringRight($tag, 4) & "'"
		Local $jahrNah = "ABS(YEAR(DATE('1890-01-01') + INTERVAL l.FDatum DAY)-" & Int(StringLeft($tag, 4)) & ")"
		BmpLog("nichts am " & $tag & ", weiter mit Tag/Monat in jedem Jahr:" & $tm & $minute)
		$erg = BmpKarteiAbfrage($cn, $basis & $tm & $minute, "DESC", True, $herkunft, $fehlt, $ersterTag, $jahrNah)
		If @error Then Return SetError(1, 0, $erg)
	EndIf
	If $ersterTag < 0 And $zeit <> "" And $tag <> "" Then
		Local $bereich = "", $ord = "DESC"
		If $richtung = 1 Then
			$bereich = " AND l.FDatum>" & BmpTagNr($tag) & (($unten = "") ? "" : " AND l.FDatum<" & BmpTagNr($unten))
			$ord = "ASC"
		ElseIf $richtung = -1 Then
			$bereich = " AND l.FDatum<" & BmpTagNr($tag) & (($unten = "") ? "" : " AND l.FDatum>" & BmpTagNr($unten))
		EndIf
		BmpLog("nichts am " & $tag & ", weiter mit:" & $bereich & $minute & " " & $ord)
		$erg = BmpKarteiAbfrage($cn, $basis & $bereich & $minute, $ord, True, $herkunft, $fehlt, $ersterTag)
		If @error Then Return SetError(1, 0, $erg)
	EndIf
	$cn.Close
	Local $zeile = (($tag = "") ? "" : StringRight($tag, 2) & "." & StringMid($tag, 5, 2) & "." & StringLeft($tag, 4)) & (($zeit = "") ? "" : " " & $zeit)
	BmpLog("Ergebnis: " & UBound($erg) & " Datei(en) " & $herkunft & ", " & $fehlt & " fehlen")
	If $ersterTag < 0 Then Return SetError(1, 0, "zur markierten Zeile (gelesen: " & StringStripWS($zeile, 3) & ") kein PDF und kein Bild in Medical Office")
	If UBound($erg) = 0 Then Return SetError(1, 0, $fehlt & " Datei(en) zur markierten Zeile im Dateispeicher von Medical Office nicht gefunden (" & BmpMOWurzel() & ")")
	Return $erg
EndFunc

; PDFs und Bilder der ltag-Eintraege mit der Bedingung $wo, nur die des ersten Tages in der Reihenfolge $ord (ASC/DESC);
; $herkunft = "vom TT.MM.JJJJ[ hh:mm]", $fehlt = nicht im Dateispeicher gefunden, $ersterTag = FDatum (-1 = keiner);
; bei Fehler @error und der Grund
Func BmpKarteiAbfrage($cn, $wo, $ord, $mitZeit, ByRef $herkunft, ByRef $fehlt, ByRef $ersterTag, $zuerst = "")
	Local $erg[0]
	$ersterTag = -1
	$fehlt = 0
	$gComFehler = ""
	; [.] statt \. : medoff laeuft mit NO_BACKSLASH_ESCAPES
	Local $rs = $cn.Execute("SELECT d.FSurogat, YEAR(d.FCreationtime), l.FDatum, DATE_FORMAT(DATE('1890-01-01') + INTERVAL l.FDatum DAY, '%d.%m.%Y'), " & _
			"l.FZeit FROM ltag l JOIN datafile d ON d.FReferenznr=l.FSurogat AND d.FReferenztable=1 WHERE " & $wo & _
			" AND LOWER(d.FFilename) REGEXP '[.](pdf|tiff?|png|jpe?g|bmp|gif)([.]moc)?$' ORDER BY " & (($zuerst = "") ? "" : $zuerst & ", ") & "l.FDatum " & $ord & ", l.FZeit DESC, d.FSurogat LIMIT 40")
	If $gComFehler <> "" Or Not IsObj($rs) Then
		Local $fe = $gComFehler
		$cn.Close
		Return SetError(1, 0, "Abfrage fehlgeschlagen: " & $fe)
	EndIf
	While Not $rs.EOF
		If $ersterTag < 0 Then
			$ersterTag = Int($rs.Fields(2).Value)
			Local $sek = Int($rs.Fields(4).Value)
			$herkunft = "vom " & String($rs.Fields(3).Value) & ($mitZeit ? StringFormat(" %02d:%02d", Int($sek / 3600), Mod(Int($sek / 60), 60)) : "")
		EndIf
		If Int($rs.Fields(2).Value) <> $ersterTag Then ExitLoop
		Local $p = BmpMODatei($rs.Fields(0).Value, Int($rs.Fields(1).Value))
		If $p = "" Then
			$fehlt += 1
		Else
			ReDim $erg[UBound($erg) + 1]
			$erg[UBound($erg) - 1] = $p
		EndIf
		$rs.MoveNext
	WEnd
	$rs.Close
	Return $erg
EndFunc

; JJJJMMTT -> ltag.FDatum (Tage seit 1.1.1890)
Func BmpTagNr($t)
	Return Int(_DateDiff("D", "1890/01/01", StringLeft($t, 4) & "/" & StringMid($t, 5, 2) & "/" & StringRight($t, 2)))
EndFunc

; Protokoll von Strg+Alt+Ue nach %APPDATA%\MOReiter\Bmp.log (nur Datum, Uhrzeit, Typ, Nummern, keine Namen); waechst
; ueber 200 KB, beginnt es neu
Func BmpLog($txt)
	Local $datei = @AppDataDir & "\MOReiter\Bmp.log"
	If FileGetSize($datei) > 200000 Then FileDelete($datei)
	FileWriteLine($datei, @YEAR & "-" & @MON & "-" & @MDAY & " " & @HOUR & ":" & @MIN & ":" & @SEC & "  " & $txt)
EndFunc

; Dateispeicher von Medical Office ([BMP] MODateien=, sonst \\<Server von Dateilese>\indamed\dat\files)
Func BmpMOWurzel()
	Return StringRegExpReplace(Einst("BMP", "MODateien", "\\" & RegWertDL("MOServer", "wser") & "\indamed\dat\files"), "\\$", "")
EndFunc

; Pfad einer Datei aus medoff.datafile im Dateispeicher (wie mo_dok_lesen.py in Dateilesen):
; <Wurzel>\<Ablage>\<Jahr>\<b0>\...\<b6>\<Jahr>_<FSurogat als 16-stellige Hexzahl>.<ext>[.moc], Ablage act zuerst, dann
; die uebrigen (Uebernahme aus Turbomed u.a.); "" wenn nicht gefunden
Func BmpMODatei($fs, $jahr)
	Local $wurzel = BmpMOWurzel()
	If Not IsArray($gBmpAblagen) Or $gBmpAblagenWurzel <> $wurzel Then
		Local $l[1] = ["act"], $s = FileFindFirstFile($wurzel & "\*")
		If $s <> -1 Then
			While 1
				Local $n = FileFindNextFile($s)
				If @error Then ExitLoop
				If @extended And $n <> "act" Then
					ReDim $l[UBound($l) + 1]
					$l[UBound($l) - 1] = $n
				EndIf
			WEnd
			FileClose($s)
		EndIf
		$gBmpAblagen = $l
		$gBmpAblagenWurzel = $wurzel
	EndIf
	Local $h = Hex(Int($fs, 2), 16), $teile = ""
	For $k = 1 To 13 Step 2
		$teile &= "\" & StringMid($h, $k, 2)
	Next
	For $a In $gBmpAblagen
		Local $vz = $wurzel & "\" & $a & "\" & $jahr & $teile
		Local $f = FileFindFirstFile($vz & "\" & $jahr & "_" & $h & ".*")
		If $f = -1 Then ContinueLoop
		Local $name = FileFindNextFile($f)
		FileClose($f)
		If $name <> "" Then Return $vz & "\" & $name
	Next
	Return ""
EndFunc

; im FreeCommander markierte Dateien; die Zwischenablage kommt danach zurueck; @error, wenn keine
; 31.12.26: zuerst mit Strg+C (Dateiliste in der Zwischenablage, ClipGet liefert deren Pfade), kommt damit keine Datei, mit
; Alt+Einfg (Pfad und Name als Text, je Zeile eine). Gemessen je 10mal: Strg+C immer, im Mittel 170 ms, Alt+Einfg rechts
; 8mal, links 5mal, sonst nichts, im Mittel 134 bzw. 143 ms. Was herauskam, steht ohne Dateinamen im Protokoll
; ([Aufrufe] Protokoll=1)
Func BmpFCAuswahl()
	Local $erg[0], $alt = AblageSichern(), $altOk = Not @error, $prot = ""
	For $versuch = 1 To 2
		ClipPut("")
		If $versuch = 2 Then
			; Alt+Einfg als eigene Eingabe (am Hook vorbei), Einfg mit KEYEVENTF_EXTENDEDKEY (sonst Ziffernblock-0)
			DllCall("user32.dll", "none", "keybd_event", "byte", 0xA4, "byte", 0x38, "dword", 0, "ulong_ptr", $Kennung)
			DllCall("user32.dll", "none", "keybd_event", "byte", 0x2D, "byte", 0x52, "dword", 1, "ulong_ptr", $Kennung)
			DllCall("user32.dll", "none", "keybd_event", "byte", 0x2D, "byte", 0x52, "dword", 3, "ulong_ptr", $Kennung)
			DllCall("user32.dll", "none", "keybd_event", "byte", 0xA4, "byte", 0x38, "dword", 2, "ulong_ptr", $Kennung)
		Else
			TasteEinspeisen(0x43, False, True) ; Strg+C
		EndIf
		Local $t = TimerInit(), $s = "", $zeilen = 0
		While TimerDiff($t) < 1000
			Sleep(20)
			$s = ClipGet()
			If $s <> "" Then ExitLoop
		WEnd
		For $zl In StringSplit(StringStripCR($s), @LF, 2)
			Local $d = StringStripWS($zl, 3)
			If $d = "" Then ContinueLoop
			$zeilen += 1
			If Not FileExists($d) Or StringInStr(FileGetAttrib($d), "D") Then ContinueLoop
			ReDim $erg[UBound($erg) + 1]
			$erg[UBound($erg) - 1] = $d
		Next
		$prot &= (($versuch = 1) ? "Strg+C" : "; Alt+Einfg") & " " & $zeilen & " Zeilen, " & UBound($erg) & " Dateien nach " & Round(TimerDiff($t)) & " ms"
		If UBound($erg) Then ExitLoop
	Next
	If $altOk Then AblageZurueck($alt)
	If $gAufrufProtokoll Then
		TextFokus()
		Protokoll("FreeCommander, Markierung: " & $prot & "; " & $gFokusInfo)
	EndIf
	If UBound($erg) = 0 Then Return SetError(1, 0, $erg)
	Return $erg
EndFunc

; im aktiven Explorer-Fenster markierte Dateien (Shell.Application); @error, wenn keine
Func BmpExplorerAuswahl()
	Local $erg[0], $h = _WinAPI_GetForegroundWindow()
	$gComFehler = ""
	Local $sh = ObjCreate("Shell.Application")
	If Not IsObj($sh) Then Return SetError(1, 0, $erg)
	For $w In $sh.Windows()
		If Int($w.HWND) <> Int($h) Then ContinueLoop
		For $it In $w.Document.SelectedItems()
			Local $d = $it.Path
			If $d = "" Or Not FileExists($d) Or StringInStr(FileGetAttrib($d), "D") Then ContinueLoop
			ReDim $erg[UBound($erg) + 1]
			$erg[UBound($erg) - 1] = $d
		Next
		; Windows 11: mehrere Reiter teilen sich ein Fenster, der erste mit Auswahl gilt
		If UBound($erg) Then ExitLoop
	Next
	If UBound($erg) = 0 Then Return SetError(1, 0, $erg)
	Return $erg
EndFunc

; BmpLesen.exe mit den Dateien aufrufen (s. BmpErzeugen) und das Ergebnis melden
Func BmpLesenAufrufen($dateien, $pid, $herkunft)
	Local $exe = Einst("BMP", "Programm", "")
	If $exe = "" Then $exe = @ScriptDir & "\BmpLesen.exe"
	If Not FileExists($exe) Then Return Meldung("Medikationsplan: " & $exe & " fehlt")
	Local $befehl = '"' & $exe & '"', $ziel = Einst("BMP", "Ordner", "")
	If $ziel <> "" Then $befehl &= ' -o "' & StringRegExpReplace($ziel, "\\$", "") & '"'
	Local $nach = "", $vor = "", $geb = ""
	If $pid And MOPatDatenNr($pid, $nach, $vor, $geb) Then $befehl &= ' -p "' & $nach & ";" & $vor & ";" & $geb & '"'
	For $d In $dateien
		$befehl &= ' "' & $d & '"'
	Next
	HinweisStehend("Medikationsplan wird gelesen (" & UBound($dateien) & " Datei" & ((UBound($dateien) = 1) ? "" : "en") & ") ...")
	; 2 = $STDOUT_CHILD
	Local $pr = Run($befehl, @TempDir, @SW_HIDE, 2)
	If Not $pr Then Return Meldung("Medikationsplan: " & $exe & " nicht startbar")
	Local $bin = Binary(""), $t = TimerInit(), $max = Int(Einst("BMP", "Warten", "120")) * 1000
	While TimerDiff($t) < $max
		$bin &= StdoutRead($pr, False, True)
		If @error Then ExitLoop
		Sleep(50)
	WEnd
	If ProcessExists($pr) Then
		ProcessClose($pr)
		Return Meldung("Medikationsplan: BmpLesen.exe nach " & Round($max / 1000) & " s abgebrochen")
	EndIf
	Local $n = 0, $anders = "", $ordner = "", $kein = 0, $seiten = "", $fehler = "", $blaetter = "", $quellen = "", $nQuellen = 0
	For $zl In StringSplit(StringStripCR(BinaryToString($bin, 4)), @LF, 2)
		Local $f = StringSplit($zl, @TAB, 2)
		Switch $f[0]
			Case "XML"
				If UBound($f) < 8 Then ContinueLoop
				$n += 1
				$ordner = StringLeft($f[1], StringInStr($f[1], "\", 0, -1) - 1)
				If $f[5] <> "" Then $blaetter &= (($blaetter = "") ? "" : ", ") & $f[5] & "/" & $f[6]
				If Not StringInStr(@LF & $quellen, @LF & $f[7] & @LF) Then
					$quellen &= $f[7] & @LF
					$nQuellen += 1
				EndIf
				If UBound($f) > 8 And $f[8] = "anderer Patient" Then $anders = $f[3] & " " & $f[2] & " (" & $f[4] & ")"
			Case "KEIN"
				$kein += 1
				If UBound($f) > 2 Then $seiten = $f[2]
			Case "FEHLER"
				If UBound($f) > 2 Then $fehler &= @CRLF & $f[2] & ": " & $f[1]
		EndSwitch
	Next
	BmpLog("BmpLesen: " & UBound($dateien) & " Datei(en), " & $n & " Blatt/Blaetter aus " & $nQuellen & " Dokument(en), " & $kein & _
			" ohne Plan, Fehler: " & (($fehler = "") ? "keine" : "ja") & ", anderer Patient: " & (($anders = "") ? "nein" : "ja"))
	If $n = 0 Then
		If $fehler <> "" Then Return Meldung("Medikationsplan: Fehler beim Lesen" & $fehler)
		If UBound($dateien) = 1 And $seiten <> "" Then Return Meldung("Medikationsplan: " & $seiten & " des Dokuments " & $herkunft)
		Return Meldung("Medikationsplan: kein Medikationsplan-Code in " & (($kein = 1) ? "dem Dokument" : "den " & $kein & " Dokumenten") & " " & $herkunft)
	EndIf
	Local $txt = (($n = 1) ? "Medikationsplan" : $n & " Bl" & ChrW(228) & "tter des Medikationsplans") & " " & $herkunft & _
			(($blaetter <> "" And $n > 1) ? " (Blatt " & $blaetter & ")" : "") & " gespeichert in " & $ordner & @CRLF & _
			"jetzt in Medical Office im Dosierplan mit Strg+L " & ChrW(252) & "bernehmen"
	; z.B. mehrere auf einmal aus der ePA uebernommene Dokumente derselben Minute, in mehr als einem ein Plan
	If $nQuellen > 1 Then $txt = "ACHTUNG: Pl" & ChrW(228) & "ne aus " & $nQuellen & " verschiedenen Dokumenten " & $herkunft & _
			" gespeichert, bitte nur den richtigen " & ChrW(252) & "bernehmen" & @CRLF & $txt
	If $anders <> "" Then $txt = "ACHTUNG: der Plan geh" & ChrW(246) & "rt zu " & $anders & ", nicht zum ge" & ChrW(246) & "ffneten Patienten!" & @CRLF & $txt
	If $fehler <> "" Then $txt &= @CRLF & "Fehler:" & $fehler
	$gMeldung = $txt
	Hinweis($txt, ($anders <> "" Or $nQuellen > 1) ? 20000 : 8000)
	Return True
EndFunc

Func Meldung($txt)
	$gMeldung = $txt
	SmartPixLog("Meldung: " & $txt)
	; "Neustart" ist das residente MOReiter nach Strg+Alt+Esc, kein Aufruf von aussen: es hat keine Konsole
	If $CmdLine[0] > 0 And $CmdLine[1] <> "Neustart" And Not $gLink Then
		ConsoleWriteError($txt & @CRLF)
	Else
		Hinweis($txt)
	EndIf
	Return False
EndFunc

; ToolTip an der Maus, weil TrayTip unter Windows 10/11 eine Benachrichtigung ist,
; die bei abgeschalteten Benachrichtigungen oder "Nicht stoeren" gar nicht erscheint
Func Hinweis($txt, $ms = 3000)
	$gHinweisZahl += 1
	ToolTip($txt, Default, Default, "MOReiter")
	AdlibRegister("HinweisWeg", $ms)
EndFunc

; wie Hinweis, bleibt aber stehen, bis ToolTip("") oder der naechste Hinweis ihn ersetzt
Func HinweisStehend($txt)
	$gHinweisZahl += 1
	AdlibUnRegister("HinweisWeg")
	ToolTip($txt, Default, Default, "MOReiter")
EndFunc

Func NeustartTaste()
	If $gNeustartWeg = "" Then $gNeustartWeg = "Hotkey"
	$gNeustart = True
EndFunc

; Strg+Alt+Esc: eine neue Instanz starten (wartet, bis diese beendet ist) und diese beenden. Ausserdem den
; Hook auch waehrend einer laufenden Aufgabe alle 5 s neu einhaengen (sonst nur in der Hauptschleife)
Func NeustartPruefen()
	If TimerDiff($gHookAdlib) > 5000 Then
		HookErneuern()
		$gHookAdlib = TimerInit()
	EndIf
	; Taste waehrend einer laufenden Aufgabe: sagen, worauf sie wartet (ist die Aufgabe inzwischen fertig, etwa weil
	; das Warten auf ein Portal von selbst abbricht, kommt die Taste ohnehin gleich dran)
	If $gBesetzt <> "" And $gLaeuft = "" Then $gBesetzt = ""
	If $gBesetzt <> "" Then
		Local $txt = "noch beschaeftigt mit " & $gLaeuft & " (seit " & Round(TimerDiff($gLaeuftZeit) / 1000) & " s), " & _
				$gBesetzt & " folgt danach; Strg+Alt+Esc bricht ab"
		$gBesetzt = ""
		Hinweis($txt)
		Protokoll($txt)
		ProtokollSchreiben()
	EndIf
	If Not $gNeustart Then Return
	$gNeustart = False
	; Momentaufnahme fuers Protokoll (Aufrufe.log): kam Strg+Alt+Esc nur ueber den Hotkey, war der Hook taub
	Protokoll("Neustart ueber " & $gNeustartWeg & "; Hook zuletzt aufgerufen vor " & Round(TimerDiff($gHookZeit) / 1000, 1) & _
			" s, zuletzt eingehaengt vor " & Round(TimerDiff($gErneuertZeit) / 1000, 1) & " s (" & ($gErneuertOk ? "ok" : "fehlgeschlagen") & _
			"); laufende Aufgabe """ & $gLaeuft & """" & (($gLaeuft = "") ? "" : " seit " & Round(TimerDiff($gLaeuftZeit) / 1000) & " s") & _
			", wartend """ & $gAufgabe & """; zuletzt " & $gHookLetzte & "; Vordergrund " & _
			_WinAPI_GetClassName(_WinAPI_GetForegroundWindow()) & " """ & _WinAPI_GetWindowText(_WinAPI_GetForegroundWindow()) & """")
	ProtokollSchreiben()
	ToolTip("MOReiter startet neu", Default, Default, "MOReiter")
	Local $befehl = '"' & @AutoItExe & '"' & (@Compiled ? "" : ' "' & @ScriptFullPath & '"') & " Neustart"
	If Not Run($befehl, @ScriptDir) Then Return Meldung("Neustart fehlgeschlagen")
	Exit
EndFunc

Func HinweisWeg()
	AdlibUnRegister("HinweisWeg")
	ToolTip("")
EndFunc

; ==================================================================================================================
; 8.12.26: automatischer Briefversand (Aufruf von aussen, z.B. aus einer geplanten Aufgabe der Praxis):
;   MOReiter.exe Briefversand <Pat_id> [probe] [ablegen] [ergebnis=<Datei>]
; Voraussetzung: Medical Office laeuft angemeldet (s. MOBereit) und der Arztbrief des Patienten ist in Word bzw.
; LibreOffice offen (Fenstertitel "..., PID <Pat_id>, Arztbrief vom TT.MM.JJ hhmmss ...", genau ein solches Fenster).
; Ablauf: Patient ueber das Suchfeld oeffnen, Anwenderansicht Kartei, Brief einfuegen wie b, e (BriefEinfuegen),
; die neue Zeile (bleibt markiert) mit Enter oeffnen: Briefversand; dort mehrfach angehakte gleiche Empfaenger bis auf
; den ersten abhaken, "Empfangsbestaetigung anfordern" an-, "eArztbrief signieren mit eHBA" ausschalten, Versenden/
; Drucken; danach wie Strg+Alt+H in die ePA hochladen (scheitert das, gilt der Versand trotzdem als erfolgreich).
; Der Patient wird mehrfach geprueft: nach dem Oeffnen, vor dem Einfuegen, vor Enter, im Briefversand und vor dem
; Versenden (MOOffenePatId = Pat_id), dazu muss in medoff (nur lesend) genau ein neuer Brief-Eintrag (ltag,
; FEintragsart [Briefversand] Eintragsart=848) dieser Pat_id entstanden sein, dessen Text die Betreff-Zeile ist.
; "probe": alles bis vor Versenden/Drucken, dann Abbrechen (der Brief bleibt in der Kartei).
; Verschickt wird nur per KIM: Empfaenger mit einem anderen Versandweg als [Briefversand] KIMWeg= (Regex, Vorgabe
; eArztbrief|KIM) werden abgehakt und in OhneKIM gemeldet; faxen kann das aufrufende Skript (z.B. ueber autofax).
; Rueckgabe (Exitcode): 0 versandt, 10 nichts in MO angelegt (darf wiederholt werden), 20 Brief in MO angelegt,
; aber nicht versandt (nicht automatisch wiederholen, sonst entsteht er doppelt; fortsetzen mit ltag=), 21 Fortsetzen
; (ltag=) nicht moeglich oder Briefzeile passt nicht (von Hand), 30 Probe bis vor dem Versenden gelungen,
; 40 Brief in MO angelegt, aber kein KIM-Empfaenger: Briefversand abgebrochen, ePA versucht (ausser bei probe).
; 12.12.26: "ablegen": Brief nur in die Kartei, Briefversand abbrechen, nicht versenden, ePA versuchen; Code 50.
; 15.12.26: "ohneepa": den eArztbrief nicht in die ePA hochladen (ab etwa 12 Seiten haengt der Upload; Briefversand.ps1
; laedt dann die docx ueber "MOReiter.exe DateiImport ... hochladen" als externe Datei hoch); ePA=ausgelassen.
; 22.12.26: ohne=<Vorname Nachname>|<Vorname Nachname>...: diese Aerzte nicht anschreiben (vom Arzt bei der Brieferstellung
; abgewaehlt): im Briefversand abhaken, auch wenn MO sie vorschlaegt; bleibt niemand uebrig, Code 40. In Abgewaehlt gemeldet.
; 30.12.26: anhang=<Datei>|<Datei>...: diese Dateien (Laborbefunde des Patienten) im Briefversand ueber "Ordner" anhaengen;
; laesst sich eine nicht anhaengen, wird nicht versandt (Code 20). Zahl der Anhaenge in Anhaenge gemeldet.
; 11.12.26: rtf=<Datei>: Brieftext aus dieser RTF-Datei (z.B. von soffice --headless --convert-to rtf) in die Zwischenablage,
; dann muss der Brief nicht in Word bzw. LibreOffice offen sein (ein haengendes LibreOffice blockierte sonst alles).
; ergebnis=<Datei>: Zeilen Schluessel=Wert (Code, Grund, Ltag, Empfaenger, Abgehakt, Abgewaehlt, OhneKIM, ePA), fuer das aufrufende Skript.
; 16.12.26: ltag=<n>: den Brief nicht einfuegen, sondern die Briefzeile <n> fortsetzen, die ein frueherer, abgebrochener
; Lauf schon eingefuegt hat (Code 20, z.B. Fremddialog beim Versenden). Nur, wenn sie laut medoff zu Pat_id gehoert, die
; Eintragsart 848 hat, keinen KIM-Versand (d2dmail) hat und noch der neueste Karteieintrag des Patienten ist; sonst Code 21
; (von Hand pruefen). Die Zeile wird wie nach dem Neustart von MO markiert (Strg+Ende, einmal hoch), der Betreff im
; Briefversand muss ihr Text sein (BVBriefversandFertig).
; 16.12.26: vor jedem Brief wird ein offen gebliebenes Briefversand-Fenster abgebrochen, nach jedem nicht erfolgreichen
; ebenfalls (BVBriefversandSchliessen); Fenster ueber dem MO-Suchfeld werden weggeraeumt (MOVerdeckerWeg).
; Protokoll: %APPDATA%\MOReiter\Briefversand.log (Pat_id und Empfaenger, keine Patientennamen).

Func BriefversandAuto()
	Local $pid = 0, $probe = False, $datei = ""
	For $i = 2 To $CmdLine[0]
		If StringRegExp($CmdLine[$i], "^\d{1,9}$") Then $pid = Int($CmdLine[$i])
		If $CmdLine[$i] = "probe" Then $probe = True
		If StringLeft($CmdLine[$i], 9) = "ergebnis=" Then $datei = StringTrimLeft($CmdLine[$i], 9)
		If StringLeft($CmdLine[$i], 4) = "rtf=" Then $gBVRtf = StringTrimLeft($CmdLine[$i], 4)
		If $CmdLine[$i] = "ablegen" Then $gBVAblegen = True
		If $CmdLine[$i] = "ohneepa" Then $gBVOhneEPA = True
		If StringLeft($CmdLine[$i], 7) = "anhang=" Then $gBVAnhang = StringTrimLeft($CmdLine[$i], 7)
		If StringLeft($CmdLine[$i], 5) = "ohne=" Then $gBVOhne = StringTrimLeft($CmdLine[$i], 5)
		If StringLeft($CmdLine[$i], 5) = "ltag=" Then $gBVLtag = Number(StringTrimLeft($CmdLine[$i], 5))
	Next
	$gBVErgebnis.RemoveAll()
	Local $code = BriefversandAblauf($pid, $probe)
	; 16.12.26: kein offenes Briefversand-Fenster zuruecklassen (es liegt ueber der Zentrale und verdeckt das Suchfeld)
	If $code <> 0 And WinExists($BriefTitel) Then BVBriefversandSchliessen("nach Code " & $code)
	$gBVErgebnis.Item("Code") = $code
	BriefLog("Auto Pat. " & $pid & ": Code " & $code & " " & $gBVErgebnis.Item("Grund"))
	If $datei <> "" Then
		Local $h = FileOpen($datei, 2 + 8 + 128) ; ueberschreiben, Ordner anlegen, UTF-8 mit BOM
		For $k In $gBVErgebnis.Keys
			FileWriteLine($h, $k & "=" & StringReplace(StringReplace($gBVErgebnis.Item($k), @CR, " "), @LF, " "))
		Next
		FileClose($h)
	EndIf
	Return $code
EndFunc

; setzt den Grund und liefert $code (fuer Return BVFehler(...))
Func BVFehler($code, $grund)
	$gBVErgebnis.Item("Grund") = $grund
	BriefLog("Auto: " & $grund)
	Return $code
EndFunc

Func BriefversandAblauf($pid, $probe)
	If $pid <= 0 Then Return BVFehler(10, "keine Pat_id angegeben")
	Local $hMO = WinGetHandle($MOFenster)
	If @error Then Return BVFehler(10, "Medical Office nicht gefunden")
	; 16.12.26: offen gebliebenes Briefversand-Fenster eines frueheren Laufs abbrechen
	BVBriefversandSchliessen("vor Pat. " & $pid)
	Local $fehler = "", $neu, $t, $dbf = False, $hBV = 0
	If $gBVLtag > 0 Then
		; 16.12.26: schon eingefuegte, nicht verschickte Briefzeile fortsetzen (s. Beschreibung vor BriefversandAuto)
		$fehler = BVFortsetzenPruefen($pid, $gBVLtag, $neu)
		If $fehler <> "" Then Return BVFehler(21, "Fortsetzen nicht moeglich: " & $fehler)
		$gBVErgebnis.Item("Ltag") = $gBVLtag
		$fehler = BVPatientKartei($hMO, $pid)
		If $fehler <> "" Then Return BVFehler(10, $fehler)
		If Not MetVorn($hMO) Then Return BVFehler(10, "Zentrale laesst sich nicht nach vorn holen")
		$fehler = BVNeuesteZeileMarkieren($hMO, $pid)
		If $fehler <> "" Then Return BVFehler(10, "Fortsetzen: " & $fehler)
		BriefLog("Auto: Fortsetzen, Briefzeile " & $gBVLtag & " (neuester Eintrag) markiert, Enter")
		$hBV = BVEnterBriefversand($hMO, $pid, $dbf)
		If $hBV = -1 Then Return BVFehler(10, "Fortsetzen: " & $gMeldung)
		; MO hat die Datenbankverbindung verloren: nichts geschehen, der naechste Lauf (MOBereit) startet MO neu
		If Not $hBV And $dbf Then Return BVFehler(10, "Fortsetzen: 'Datenbank Fehler' statt Briefversand")
	Else
	; genau ein offener Brief dieses Patienten (sonst nimmt BriefEinfuegen womoeglich den falschen)
	If $gBVRtf <> "" Then
		If Not FileExists($gBVRtf) Then Return BVFehler(10, "RTF-Datei fehlt: " & $gBVRtf)
	ElseIf BriefFensterZahl($pid) <> 1 Then
		Return BVFehler(10, BriefFensterZahl($pid) & " offene Arztbrief-Fenster zu Pat. " & $pid & " (erwartet 1)")
	EndIf
	$fehler = BVPatientKartei($hMO, $pid)
	If $fehler <> "" Then Return BVFehler(10, $fehler)
	Local $eintragsart = Int(Einst("Briefversand", "Eintragsart", "848"))
	Local $vor = BVLtagBriefe($pid, 0, $eintragsart)
	If @error Then Return BVFehler(10, "medoff: " & $vor)
	Local $vorNr = (UBound($vor) > 0) ? $vor[0][0] : 0
	MOHinweiseSchliessen("bei Pat. " & $pid)
	If MOOffenePatId($hMO) <> $pid Then Return BVFehler(10, "vor dem Einfuegen ist nicht mehr Pat. " & $pid & " offen")
	Local $ok = BriefEinfuegen($gBVRtf)
	; der neue Eintrag: genau einer, juenger als alle bisherigen
	$t = TimerInit()
	Do
		Sleep(500)
		$neu = BVLtagBriefe($pid, $vorNr, $eintragsart)
		If @error Then Return BVFehler(20, "medoff nach dem Einfuegen: " & $neu)
	Until UBound($neu) > 0 Or TimerDiff($t) > Int(Einst("Briefversand", "LtagWarten", "15000"))
	If UBound($neu) = 0 Then Return BVFehler($ok ? 20 : 10, "kein neuer Brief-Eintrag in medoff" & ($ok ? "" : " (Einfuegen gescheitert: " & $gMeldung & ")"))
	$gBVErgebnis.Item("Ltag") = $neu[0][0]
	If UBound($neu) > 1 Then Return BVFehler(20, UBound($neu) & " neue Brief-Eintraege statt einem")
	If Not $ok Then Return BVFehler(20, "Einfuegen meldete einen Fehler: " & $gMeldung)
	; Editor zu, Zentrale vorn
	$t = TimerInit()
	While WinExists("[CLASS:" & $EditorKlasse & "]") And TimerDiff($t) < 10000
		Sleep(200)
	WEnd
	If Not MetVorn($hMO) Then Return BVFehler(20, "Zentrale laesst sich nicht nach vorn holen")
	Sleep(Int(Einst("Briefversand", "NachEinfuegen", "1000")))
	$dbf = False
	; [Briefversand] TestDBFehler=1: nur zum Testen (mit "probe"), tut beim ersten Enter so, als kaeme "Datenbank Fehler"
	If Int(Einst("Briefversand", "TestDBFehler", "0")) = 1 And $probe Then
		BriefLog("Auto: TestDBFehler: statt Enter wie nach 'Datenbank Fehler' weiter")
		$hBV = 0
		$dbf = True
	Else
		$hBV = BVEnterBriefversand($hMO, $pid, $dbf)
		If $hBV = -1 Then Return BVFehler(20, $gMeldung)
	EndIf
	; 9.12.26: MO hat die Datenbankverbindung verloren (Leerlauf, MariaDB neu gestartet): Meldung ist zu; MO neu starten,
	; Patient und Kartei wieder oeffnen, zur schon eingefuegten Briefzeile gehen und noch einmal Enter
	If Not $hBV And $dbf Then
		BriefLog("Auto: 'Datenbank Fehler' statt Briefversand, starte MO neu und nehme die eingefuegte Briefzeile")
		MOBeenden()
		If Not MOBereit() Then Return BVFehler(20, "nach 'Datenbank Fehler' MO nicht wieder bereit; Brief steht in der Kartei")
		$hMO = WinGetHandle($MOFenster)
		$fehler = BVPatientKartei($hMO, $pid)
		If $fehler <> "" Then Return BVFehler(20, "nach Neustart von MO: " & $fehler & "; Brief steht in der Kartei")
		Local $hGrid = KarteiListe($hMO)
		If Not $hGrid Then Return BVFehler(20, "nach Neustart von MO: Karteikarte nicht gefunden; Brief steht in der Kartei")
		; nur, wenn der Brief laut medoff noch der neueste Eintrag ist: dann markiert Strg+Ende, einmal hoch genau ihn
		; (Strg+Ende landet in der leeren Eingabezeile darunter). Der ePA-Pfeil taugt nicht zur Pruefung (ohne ePA rot
		; durchgestrichen). Sonst lieber von Hand, damit nie ein anderer Brief verschickt wird
		Local $k = BVLtagDanach($pid, $gBVErgebnis.Item("Ltag"))
		If @error Then Return BVFehler(20, "nach Neustart von MO medoff nicht lesbar; Brief steht in der Kartei")
		If $k <> 0 Then Return BVFehler(20, "nach Neustart von MO: " & $k & " neuere Eintraege nach dem Brief, nicht wiederholt; Brief steht in der Kartei")
		ControlFocus($hMO, "", $hGrid)
		Sleep(200)
		If ControlGetHandle($hMO, "", ControlGetFocus($hMO)) <> $hGrid Then Return BVFehler(20, "nach Neustart von MO: Karteikarte hat keinen Fokus; Brief steht in der Kartei")
		TasteEinspeisen(0x23, False, True)
		Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
		TasteEinspeisen(0x26, False)
		Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
		BriefLog("Auto: nach Neustart von MO Briefzeile (neuester Eintrag) markiert, Enter")
		$dbf = False
		$hBV = BVEnterBriefversand($hMO, $pid, $dbf)
		If $hBV = -1 Then Return BVFehler(20, "nach Neustart von MO: " & $gMeldung & "; Brief steht in der Kartei")
		If Not $hBV And $dbf Then
			MOBeenden()
			Return BVFehler(20, "Briefversand ging nicht auf: MO meldet auch nach Neustart Datenbank Fehler, MO beendet; " & _
					"Brief steht in der Kartei")
		EndIf
	EndIf
	EndIf ; Ende Einfuegen (ohne ltag=)
	If Not $hBV Then
		BVFoto("keinbriefversand")
		Return BVFehler(20, "Briefversand ging nicht auf")
	EndIf
	Sleep(Int(Einst("Briefversand", "FensterRuhe", "1500")))
	; 9.12.26: ohne Empfaenger zeigt MO womoeglich eine Meldung mit gleichem Titel statt des Briefversands: nur ein
	; TClientWindowForm mit Betreff-Feld gilt, sonst Fenster protokollieren, schliessen und melden
	Local $tB = TimerInit()
	$hBV = BVBriefversandFenster()
	While Not $hBV And TimerDiff($tB) < 5000
		Sleep(500)
		$hBV = BVBriefversandFenster()
	WEnd
	If Not $hBV Then
		Local $fremd = BVFremdeFensterSchliessen()
		Return BVFehler(20, "statt des Briefversands zeigte MO ein anderes Fenster (" & $fremd & "), geschlossen; Brief steht in der Kartei")
	EndIf
	; 9.12.26: maximiert und vorn, sonst liegen Kaestchen oder Knoepfe womoeglich unter einem anderen Fenster (z.B. dem Brief)
	If Not BitAND(WinGetState($hBV), 32) Then
		WinSetState($hBV, "", @SW_MAXIMIZE)
		Sleep(800)
	EndIf
	MetVorn($hBV)
	; 12.12.26: "ablegen" (Brief mit v statt f): Brief steht in der Kartei, Briefversand abbrechen, nicht versenden, nur ePA
	If $gBVAblegen Then
		ControlClick($hBV, "", "[CLASS:TmoButtonFlat; TEXT:Abbrechen]")
		WinWaitClose($hBV, "", 5)
		If $probe Then Return BVFehler(30, "Probe: Brief nur abgelegt, ePA nicht versucht")
		BVFehler(50, "nur abgelegt (v), nicht versandt")
		BVePA($hMO, $pid)
		Return 50
	EndIf
	Local $grund = BVBriefversandFertig($hMO, $hBV, $pid, $neu[0][1], $probe)
	If $grund <> "" Then
		; nicht versandt: Briefversand schliessen, der Brief bleibt in der Kartei
		If WinExists($hBV) Then
			ControlClick($hBV, "", "[CLASS:TmoButtonFlat; TEXT:Abbrechen]")
			WinWaitClose($hBV, "", 5)
		EndIf
		If $probe And $grund = "probe" Then Return BVFehler(30, "Probe: bis vor Versenden/Drucken gelungen, abgebrochen")
		If $grund <> "keinKIM" Then Return BVFehler(20, $grund)
		; kein Empfaenger per KIM: Brief steht in der Kartei, nicht ueber MO versandt; ePA trotzdem
		BVFehler(40, "kein KIM-Empfaenger angehakt, nicht ueber MO versandt")
		If Not $probe Then BVePA($hMO, $pid)
		Return 40
	EndIf
	; Versenden/Drucken
	If MOOffenePatId($hMO) <> $pid Then Return BVFehler(20, "vor dem Versenden ist nicht mehr Pat. " & $pid & " offen")
	If Not MetVorn($hBV) Then Return BVFehler(20, "Briefversand nicht vorn")
	Local $x, $y
	If Not BriefZiel($hBV, "Versenden", $x, $y) Then Return BVFehler(20, "Knopf Versenden/Drucken nicht gefunden")
	BVKlick($x, $y)
	Sleep(Int(Einst("Briefversand", "ZweitKlick", "800")))
	If WinExists($hBV) And _WinAPI_GetForegroundWindow() = $hBV And BitAND(WinGetState($hBV), 4) Then
		BriefLog("Auto: Versenden, zweiter Klick")
		BVKlick($x, $y)
	EndIf
	; 22.12.26: ohne offenen Kassenfall (z.B. Privatpatienten) meldet MO nach dem Verschicken, auch mehrmals, "Versandziffer
	; kann nicht abgerechnet werden": mit OK schliessen, sonst bleibt der Briefversand offen (Code 20, Zentrale gesperrt)
	Local $tV = TimerInit(), $maxV = Int(Einst("Briefversand", "VersandWarten", "120")) * 1000
	Do
		MOVersandzifferOK("nach dem Versenden, Pat. " & $pid)
		If WinWaitClose($hBV, "", 1) Then ExitLoop
	Until TimerDiff($tV) > $maxV
	If WinExists($hBV) Then
		BVFoto("versand")
		Return BVFehler(20, "Briefversand nach dem Versenden noch offen (Rueckfrage? Bildschirmfoto im Protokollordner)")
	EndIf
	$gBVErgebnis.Item("Grund") = "versandt"
	; nach dem Versand: was MO noch vorn zeigt (z.B. Fax-/Druckdialog), nur protokollieren
	Sleep(Int(Einst("Briefversand", "NachVersand", "3000")))
	MOVersandzifferOK("nach dem Versenden, Pat. " & $pid)
	Local $vorn = _WinAPI_GetForegroundWindow()
	If $vorn <> $hMO Then BriefLog("Auto: nach dem Versand vorn: " & _WinAPI_GetClassName($vorn))
	BVePA($hMO, $pid)
	Return 0
EndFunc

; 10.12.26: "MOReiter.exe ePAAnsicht <pid> [Datei ohne Endung]": Patient oeffnen, Anwenderansicht ePA waehlen und nach
; [Briefversand] ePAAnsichtWarten= (5000 ms) ein Bildschirmfoto von MO (<Datei>.png) und die Klassen und Texte aller
; Steuerelemente (<Datei>.txt) ablegen; zur Fehlersuche beim Hochladen. Exitcode 0 oder 1
Func EPAAnsichtAufruf($pid, $datei)
	Local $hMO = WinGetHandle($MOFenster)
	If @error Or $pid <= 0 Then Return 1
	If Not MetVorn($hMO) Then Return 1
	If MOPatientOeffnen($hMO, $pid) <> "" Then Return 1
	If Not BVPatientWarten($hMO, $pid, 15000) Then Return 1
	MOHinweiseSchliessen("bei Pat. " & $pid, 2000)
	If Not Reiter("ePA") Then Return 1
	Sleep(Int(Einst("Briefversand", "ePAAnsichtWarten", "5000")))
	_ScreenCapture_CaptureWnd($datei & ".png", $hMO)
	Local $f = FileOpen($datei & ".txt", 2 + 128)
	Local $l = _WinAPI_EnumChildWindows($hMO, False)
	If IsArray($l) Then
		For $i = 1 To $l[0][0]
			If Not BitAND(WinGetState($l[$i][0]), 2) Then ContinueLoop
			Local $t = StringStripWS(ControlGetText($hMO, "", $l[$i][0]), 7)
			FileWriteLine($f, $l[$i][1] & @TAB & $t)
		Next
	EndIf
	FileWriteLine($f, "--- WinGetText:")
	FileWriteLine($f, WinGetText($hMO))
	FileClose($f)
	Return 0
EndFunc

; 10.12.26: Fehlersuche: "MOReiter.exe KarteiTastenTest <pid> <Buchstaben> [Datei]": Patient oeffnen, Kartei, in der
; Karteikarte die Buchstaben tippen, nach 1,5 s Bildschirmfoto (<Datei>_1.png) und Klasse/Titel/Steuerelemente des vorderen
; Fensters (<Datei>.txt), dann Esc (ein zweites nur, wenn nicht das Hauptfenster vorn ist) und noch ein Foto (<Datei>_2.png); nichts speichern
Func KarteiTastenTest($pid, $tasten, $datei)
	Local $hMO = WinGetHandle($MOFenster)
	If @error Or $pid <= 0 Then Return 1
	If BVPatientKartei($hMO, $pid) <> "" Then Return 1
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return 1
	ControlFocus($hMO, "", $hGrid)
	Sleep(200)
	For $c In StringSplit(StringUpper($tasten), "", 2)
		If Not StringRegExp($c, "^[A-Z0-9]$") Then ContinueLoop
		TasteEinspeisen(Asc($c), False)
		Sleep(150)
	Next
	Sleep(1500)
	Local $v = _WinAPI_GetForegroundWindow()
	_ScreenCapture_Capture($datei & "_1.png")
	Local $f = FileOpen($datei & ".txt", 2 + 128)
	FileWriteLine($f, "vorn: " & _WinAPI_GetClassName($v) & " | " & WinGetTitle($v) & " | MO vorn: " & ($v = $hMO))
	FileWriteLine($f, "Fokus: " & ControlGetFocus($v))
	Local $l = _WinAPI_EnumChildWindows($v, False)
	If IsArray($l) Then
		For $i = 1 To $l[0][0]
			If BitAND(WinGetState($l[$i][0]), 2) Then FileWriteLine($f, $l[$i][1] & @TAB & StringLeft(StringStripWS(ControlGetText($v, "", $l[$i][0]), 7), 80))
		Next
	EndIf
	FileClose($f)
	TasteEinspeisen(0x1B, False)
	Sleep(500)
	; Esc im Hauptfenster meldet MO ab: das zweite nur, wenn noch ein anderes Fenster vorn ist
	If _WinAPI_GetForegroundWindow() <> $hMO Then TasteEinspeisen(0x1B, False)
	Sleep(1000)
	_ScreenCapture_Capture($datei & "_2.png")
	Return 0
EndFunc

; wie Strg+Alt+H: die (noch markierte) Briefzeile in die ePA hochladen; Ergebnis nach $gBVErgebnis("ePA")
; 10.12.26: das Ergebnis wird geprueft: [Briefversand] ePAPruefen= (15 s) warten, ob der Pfeil schwarz wird; sonst die
; Anwenderansicht ePA lesen (BVePALesen): meldet MO dort, dass kein Zugriff besteht ([Briefversand] ePAMeldungen=), wird
; ein Karteieintrag "info" angelegt (BVInfoEintrag), steht der eArztbrief von heute in der Liste, gilt er als
; hochgeladen, sonst Briefzeile neu suchen und noch einmal hochladen (insgesamt [Briefversand] ePAVersuche=2)
; 11.12.26: nach jedem erfolglosen Versuch Bildschirmfoto und Lage der markierten Zeilen (BVFehlerBild); der erkannte Text
; der ePA-Ansicht kommt nicht mehr ins Protokoll (Patientendaten), nur Meldung und ob der eArztbrief dasteht
Func BVePA($hMO, $pid)
	If Einst("Briefversand", "ePA", "1") <> "1" Then Return
	If $gBVOhneEPA Then
		$gBVErgebnis.Item("ePA") = "ausgelassen (Brief zu lang fuer den Upload als eArztbrief)"
		Return
	EndIf
	If Not (MetVorn($hMO) And MOOffenePatId($hMO) = $pid) Then
		$gBVErgebnis.Item("ePA") = "nicht versucht (Zentrale nicht vorn oder anderer Patient)"
		Return
	EndIf
	Local $versuche = Int(Einst("Briefversand", "ePAVersuche", "2")), $grund = "", $datum = BVBriefDatum($pid)
	For $v = 1 To $versuche
		; 11.12.26: Fenster wie "Patienteninfo" verdecken sonst den Pfeil der Briefzeile
		Local $nVerkl = BVVerdeckendeVerkleinern($hMO)
		If $nVerkl Then
			BriefLog("Auto: " & $nVerkl & " verdeckende(s) Fenster verkleinert")
			Sleep(500)
			MetVorn($hMO)
		EndIf
		; Briefzeile: beim ersten Mal von der Markierung nach dem Versand aus, danach vom Ende der Kartei
		Local $zurueck = ($v = 1) ? BVBriefzeileWaehlen($hMO, $pid) : BVBriefzeileNeu($hMO, $pid)
		If $zurueck = "" Then
			$gMeldung = ""
			Local $ok = Hochladen()
			If BVPfeilSchwarzWarten($hMO, Int(Einst("Briefversand", "ePAPruefen", "15")) * 1000) Then
				$gBVErgebnis.Item("ePA") = "hochgeladen" & (($v > 1) ? " (" & $v & ". Versuch)" : "")
				Return
			EndIf
			$grund = $ok ? "Pfeil nach " & Einst("Briefversand", "ePAPruefen", "15") & " s nicht schwarz" : $gMeldung
		Else
			$grund = $zurueck
		EndIf
		BriefLog("Auto: ePA-Versuch " & $v & " ohne Erfolg: " & $grund & "; " & BVFehlerBild($hMO, $pid, $v) & "; pruefe die Anwenderansicht ePA")
		; 11.12.26: Fehlermeldung von MO zum Upload (z.B. Internal Server Error der ePA) schliessen, sonst sperrt sie MO
		Local $nMeld = 0, $tm = TimerInit()
		While TimerDiff($tm) < 2000
			$nMeld += MOMeldungenOK("nach ePA-Versuch " & $v)
			Sleep(250)
		WEnd
		If $nMeld Then
			BriefLog("Auto: " & $nMeld & " Meldung(en) von MO nach dem ePA-Versuch mit OK geschlossen")
			$grund &= "; MO meldete einen Fehler beim Upload"
		EndIf
		; Anwenderansicht ePA lesen, danach zurueck in die Kartei
		Local $text = BVePALesen($hMO)
		Local $fehlerLesen = @error
		If Not Reiter("Kartei") Then
			$gBVErgebnis.Item("ePA") = "nicht hochgeladen: " & $grund & "; Anwenderansicht Kartei danach nicht gewaehlt"
			Return
		EndIf
		Sleep(Int(Einst("Briefversand", "KarteiWarten", "1500")))
		If $fehlerLesen Then
			BriefLog("Auto: ePA-Ansicht nicht lesbar: " & $text)
		Else
			; 11.12.26: den erkannten Text nicht ins Protokoll (enthaelt Name und Geburtsdatum), nur das Ergebnis
			Local $kurz = BVePAMeldung($text)
			BriefLog("Auto: ePA-Ansicht gelesen (" & StringLen($text) & " Zeichen): Meldung " & (($kurz = "") ? "keine" : $kurz) & _
					", eArztbrief von heute " & (BVePABriefDa($text) ? "da" : "nicht da"))
			If $kurz <> "" Then
				Local $info = $kurz & ": Arztbrief vom " & $datum & " nicht hochgeladen"
				Local $f = BVInfoEintrag($hMO, $pid, $info)
				$gBVErgebnis.Item("ePA") = "nicht hochgeladen: " & $kurz & (($f = "") ? " (Karteieintrag info angelegt)" : " (Karteieintrag info fehlgeschlagen: " & $f & ")")
				Return
			EndIf
			; 11.12.26: ging heute schon ein frueherer eArztbrief an den Patienten, kann der in der Liste stehen: dann
			; nicht als hochgeladen werten (Anlass: zweiter Brief des Tages faelschlich als hochgeladen gemeldet)
			If BVePABriefDa($text) Then
				Local $frueher = BVFruehereEArztbriefeHeute($pid)
				If $frueher = 0 Then
					$gBVErgebnis.Item("ePA") = "hochgeladen (eArztbrief von heute steht in der ePA-Liste)"
					Return
				EndIf
				BriefLog("Auto: eArztbrief von heute in der ePA-Liste, aber " & (($frueher < 0) ? "medoff nicht lesbar" : _
						$frueher & " frueherer eArztbrief heute") & ": nicht als hochgeladen gewertet")
				$grund &= "; eArztbrief von heute in der ePA-Liste, kann ein frueherer sein"
			EndIf
		EndIf
	Next
	$gBVErgebnis.Item("ePA") = "nicht hochgeladen nach " & $versuche & " Versuchen: " & $grund
EndFunc

; 11.12.26: sichtbare, nicht verkleinerte Fenster von medoff.exe, deren Titel mit einem der Titel aus [Briefversand]
; VerdeckTitel= (mehrere mit |, Vorgabe "Patienteninfo") beginnt, verkleinern wie mit dem Knopf "-" (WM_SYSCOMMAND
; SC_MINIMIZE); sie liegen sonst ueber der Karteikarte und verdecken den Pfeil zum Hochladen. Gesucht werden eigene
; Fenster und Fenster innerhalb des MO-Hauptfensters. Anzahl der verkleinerten (Titel nicht ins Protokoll: nennt den Patienten)
Func BVVerdeckendeVerkleinern($hMO)
	Local $titel = StringSplit(Einst("Briefversand", "VerdeckTitel", "Patienteninfo"), "|"), $n = 0
	Local $l = WinList()
	For $i = 1 To $l[0][0]
		If $l[$i][1] <> $hMO Then $n += BVVerdeckendesVerkleinern($l[$i][1], $titel)
	Next
	Local $k = _WinAPI_EnumChildWindows($hMO, False)
	If IsArray($k) Then
		For $i = 1 To $k[0][0]
			$n += BVVerdeckendesVerkleinern($k[$i][0], $titel)
		Next
	EndIf
	Return $n
EndFunc

; 11.12.26: Fenster $h verkleinern, wenn es zu BVVerdeckendeVerkleinern passt; 1 wenn verkleinert, sonst 0
Func BVVerdeckendesVerkleinern($h, ByRef $titel)
	Local $t = _WinAPI_GetWindowText($h), $passt = False
	If $t = "" Then Return 0
	For $j = 1 To $titel[0]
		Local $m = StringStripWS($titel[$j], 3)
		If $m <> "" And StringLeft($t, StringLen($m)) = $m Then $passt = True
	Next
	If Not $passt Then Return 0
	Local $st = WinGetState($h)
	If Not BitAND($st, 2) Or BitAND($st, 16) Then Return 0
	If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then Return 0
	_SendMessage($h, 0x112, 0xF020, 0) ; WM_SYSCOMMAND, SC_MINIMIZE (wie der Knopf "-" oder Alt+Leertaste, n)
	Sleep(200)
	; reagiert es darauf nicht, unmittelbar per ShowWindow verkleinern
	$st = WinGetState($h)
	If BitAND($st, 2) And Not BitAND($st, 16) Then WinSetState($h, "", @SW_MINIMIZE)
	Return 1
EndFunc

; 14.12.26: "MOReiter.exe ePANachholen [ab] [max] [pid]": verschickte eArztbriefe ohne Upload in die ePA nachtraeglich
; hochladen. Auswahl in medoff: Karteizeile ltag 848 "eArztbrief..." ab dem Tag $ab (TT.MM.JJJJ; leer oder "-" = Beginn
; des Quartals) mit KIM-Mail (d2dmail FTyp 232, FStatus 1-3), ohne Upload (kein epaaktenprot Ftyp 2 zur Karteizeile), und
; der Patient hat eine aktive Akte (epaakteninfo Fstate 1) und eine gueltige Befugnis (epaentitlements Fvalidto > jetzt).
; 15.12.26: Briefe mit mehr als [ePANachholen] MaxSeiten= (10) Seiten (docx ueber quelle.dokprotlist, s. NachholDocx)
; werden nicht als eArztbrief hochgeladen, sondern die docx als externe Datei (NachholErsatz, wie im Briefversand).
; 15.12.26: ohne Briefe, fuer die bis 14 Tage danach eine Ersatzdatei ("...Arztbrief vom...", externe Datei, Eintragsart
; 50/52/151, z.B. vom Briefversand bei langen Briefen) hochgeladen wurde.
; Je Patient: oeffnen, Kartei, verdeckende Fenster verkleinern, Karteikarte ueber das Suchfeld nach "eArztbrief" filtern
; ([ePANachholen] Suchtext=); je Brief die Zeile mit Datum und Uhrzeit per Texterkennung suchen (von unten, hoechstens
; [ePANachholen] Seiten=10 Seiten), anklicken, Hochladen (wie Strg+Alt+H), Erfolg in epaaktenprot pruefen (bis
; [ePANachholen] PruefSek=60 s); danach Suchfeld leeren. $max = hoechstens so viele Briefe (0 = nur auflisten), $pid > 0 =
; nur dieser Patient. Haelt die Sperre "Global\Briefversand" (der Briefversand wartet so lange). Protokoll
; %APPDATA%\MOReiter\ePANachholen.log (nur Nummern). Exitcode = Zahl der nicht hochgeladenen Briefe, 255 = nicht gestartet
Func EPANachholenAufruf($ab, $max, $pid)
	Local $abDatum = NachholAb($ab)
	If $abDatum = "" Then Return NachholLog("Datum '" & $ab & "' nicht lesbar (TT.MM.JJJJ)", 255)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return NachholLog("medoff: " & $cn, 255)
	Local $sperr = Int(Einst("ePANachholen", "SperrTage", "14"))
	; 5. Spalte: frueherer verschickter eArztbrief an den Patienten in den $sperr Tagen davor (Karteizeile und Tag) oder NULL
	Local $sql = "SELECT l.FPatnr, l.FSurogat, DATE_FORMAT(DATE_ADD('1890-01-01', INTERVAL l.FDatum DAY), '%Y%m%d'), l.FZeit, " & _
			(($sperr > 0) ? "(SELECT CONCAT(e.FSurogat, ' vom ', DATE_FORMAT(DATE_ADD('1890-01-01', INTERVAL e.FDatum DAY), '%d.%m.%Y'))" & _
			" FROM ltag e WHERE e.FPatnr=l.FPatnr AND e.FEintragsart=848 AND e.FText LIKE 'eArztbrief%'" & _
			" AND e.FDatum BETWEEN l.FDatum-" & $sperr & " AND l.FDatum AND (e.FDatum<l.FDatum OR e.FZeit<l.FZeit OR" & _
			" (e.FZeit=l.FZeit AND e.FSurogat<l.FSurogat)) AND EXISTS (SELECT 1 FROM d2dmail d WHERE d.FReferenznr=e.FSurogat" & _
			" AND d.FTyp=232 AND d.FStatus IN (1,2,3)) ORDER BY e.FDatum DESC, e.FZeit DESC LIMIT 1)" : "NULL") & _
			" FROM ltag l JOIN patstamm p ON p.FSurogat=l.FPatnr WHERE l.FEintragsart=848 AND l.FText LIKE 'eArztbrief%'" & _
			" AND l.FDatum>=DATEDIFF('" & $abDatum & "','1890-01-01')" & (($pid > 0) ? " AND l.FPatnr=" & Int($pid) : "") & _
			" AND EXISTS (SELECT 1 FROM d2dmail d WHERE d.FReferenznr=l.FSurogat AND d.FTyp=232 AND d.FStatus IN (1,2,3))" & _
			" AND NOT EXISTS (SELECT 1 FROM epaaktenprot a WHERE a.Fltagsuro=l.FSurogat AND a.Ftyp=2)" & _
			" AND NOT EXISTS (SELECT 1 FROM ltag x JOIN epaaktenprot a ON a.Fltagsuro=x.FSurogat AND a.Ftyp=2" & _
			" WHERE x.FPatnr=l.FPatnr AND x.FEintragsart IN (50,52,151) AND x.FSurogat>l.FSurogat AND x.FText LIKE '%Arztbrief vom%'" & _
			" AND (x.FDatum<=l.FDatum+14 OR (x.FText LIKE '%(ePA)' AND x.FSurogat<(SELECT COALESCE(MIN(y.FSurogat), 9e18) FROM ltag y" & _
			" WHERE y.FPatnr=l.FPatnr AND y.FEintragsart=848 AND y.FSurogat>l.FSurogat))))" & _
			" AND EXISTS (SELECT 1 FROM epaakteninfo i WHERE i.Fversichertennr=p.FAktversichertennr AND i.Fstate=1)" & _
			" AND EXISTS (SELECT 1 FROM epaentitlements e WHERE e.Fversichertennr=p.FAktversichertennr AND e.Fvalidto>NOW()" & _
			" AND e.Frevoketime IS NULL) ORDER BY l.FPatnr, l.FSurogat"
	$gComFehler = ""
	Local $rs = $cn.Execute($sql), $b[0][5]
	If $gComFehler <> "" Or Not IsObj($rs) Then
		$cn.Close
		Return NachholLog("medoff-Abfrage: " & $gComFehler, 255)
	EndIf
	While Not $rs.EOF
		Local $n = UBound($b)
		ReDim $b[$n + 1][5]
		For $c = 0 To 4
			$b[$n][$c] = $rs.Fields($c).Value
		Next
		If IsKeyword($b[$n][4]) Then $b[$n][4] = ""
		$rs.MoveNext
	WEnd
	$rs.Close
	$cn.Close
	NachholLog("Start: ab " & $abDatum & (($pid > 0) ? ", Pat. " & $pid : "") & ", " & UBound($b) & _
			" Brief(e) ohne Upload mit aktiver Akte und Befugnis, hoechstens " & $max)
	If $max <= 0 Then
		For $i = 0 To UBound($b) - 1
			NachholLog("  Pat. " & $b[$i][0] & ", Karteizeile " & $b[$i][1] & " vom " & DatumText($b[$i][2]) & " " & NachholZeit($b[$i][3]) & _
					(($b[$i][4] <> "") ? ": uebergangen, frueherer eArztbrief " & $b[$i][4] : _
					((NachholDocx($b[$i][0], $b[$i][2], $b[$i][3]) <> "") ? " (docx gefunden)" : " (keine docx)")))
		Next
		Return 0
	EndIf
	Local $hMO = WinGetHandle($MOFenster)
	If @error Or Not $hMO Then Return NachholLog("Medical Office nicht gefunden", 255)
	If _Singleton("Global\Briefversand", 1) = 0 Then Return NachholLog("Briefversand laeuft gerade, nicht gestartet", 255)
	Local $fehler = OcrBereit()
	If $fehler <> "" Then Return NachholLog("Texterkennung: " & $fehler, 255)
	Local $ok = 0, $fehl = 0, $erledigt = ObjCreate("Scripting.Dictionary"), $altPid = 0, $patFehler = "", $folge = 0
	Local $abbruch = Int(Einst("ePANachholen", "AbbruchNach", "2"))
	For $i = 0 To UBound($b) - 1
		If $ok + $fehl >= $max Then ExitLoop
		Local $p = Int($b[$i][0]), $lt = String($b[$i][1])
		If $erledigt.Exists($lt) Then ContinueLoop
		; 14.12.26: zweiter Brief kurz nach einem schon verschickten (sollte die Sperre im Briefversand verhindern): nicht in die ePA
		If $b[$i][4] <> "" Then
			NachholLog("Pat. " & $p & ", Karteizeile " & $lt & ": uebergangen, frueherer eArztbrief " & $b[$i][4] & _
					" (innerhalb [ePANachholen] SperrTage=" & $sperr & ")")
			ContinueLoop
		EndIf
		; 15.12.26: lange Briefe (mehr als [ePANachholen] MaxSeiten=10 Seiten) lassen sich als eArztbrief nicht hochladen:
		; stattdessen die docx als externe Datei (NachholErsatz)
		Local $docx = NachholDocx($p, $b[$i][2], $b[$i][3]), $seiten = -1, $f = "", $ersatz = False
		If $docx <> "" Then $seiten = DocxSeiten($docx)
		If $seiten > Int(Einst("ePANachholen", "MaxSeiten", "10")) Then
			$ersatz = True
			If $altPid Then NachholSucheLeeren($hMO)
			; der naechste Brief desselben Patienten braucht wieder Kartei und Suchfeld
			$altPid = 0
			$f = NachholErsatz($hMO, $p, $lt, $docx, $b[$i][2])
		Else
			If $p <> $altPid Then
				If $altPid Then NachholSucheLeeren($hMO)
				$altPid = $p
				$patFehler = NachholPatient($hMO, $p)
				; 15.12.26: nach einem Fehler blieb einmal das Suchfeld von MO ohne Fokus (8 Patienten hintereinander):
				; Meldungen schliessen, Esc, ein zweiter Versuch
				If StringInStr($patFehler, "Suchfeld") Then
					MOMeldungenOK("ePANachholen vor 2. Versuch")
					MetVorn($hMO)
					Send("{ESC}")
					Sleep(1000)
					MOPatAuswahlSchliessen("ePANachholen vor 2. Versuch")
					$patFehler = NachholPatient($hMO, $p)
					If $patFehler <> "" Then $patFehler &= " (2. Versuch)"
				EndIf
			EndIf
			$f = $patFehler
			If $f = "" Then $f = NachholBrief($hMO, $p, $lt, $b[$i][2], $b[$i][3], $b, $erledigt)
		EndIf
		If $f = "" Then
			$ok += 1
			$folge = 0
			NachholLog("Pat. " & $p & ", Karteizeile " & $lt & ": " & ($ersatz ? (($gBVErgebnis.Item("Schon") = 1) ? "Ersatz schon hochgeladen" : _
					"hochgeladen als Ersatz") & " (docx, " & $seiten & " Seiten, Karteizeile " & $gBVErgebnis.Item("Ltag") & ")" : "hochgeladen"))
		Else
			$fehl += 1
			NachholLog("Pat. " & $p & ", Karteizeile " & $lt & ": NICHT hochgeladen" & ($ersatz ? " (Ersatz, docx " & $seiten & " Seiten)" : "") & ": " & $f)
			If $ersatz And StringInStr($f, "Upload") Then $folge += 1
			; 15.12.26: angeklickt, aber kein Upload: haengt die ePA-Anbindung von MO, nicht weiter probieren
			If StringLeft($f, 20) = "kein Upload-Eintrag " Or StringInStr($f, "Anwenderansicht Kartei nicht aktiv") Then $folge += 1
			If $abbruch > 0 And $folge >= $abbruch Then
				NachholLog("Abbruch: " & $folge & "x hintereinander kein Upload (ePA in MO gestoert?), [ePANachholen] AbbruchNach=" & $abbruch)
				ExitLoop
			EndIf
		EndIf
		; Fehlermeldungen von MO zum Upload schliessen, sonst sperren sie MO
		Local $tm = TimerInit(), $nMeld = 0
		While TimerDiff($tm) < 2000
			$nMeld += MOMeldungenOK("bei ePANachholen Pat. " & $p)
			Sleep(250)
		WEnd
		If $nMeld Then NachholLog("  " & $nMeld & " Meldung(en) von MO mit OK geschlossen")
	Next
	If $altPid Then NachholSucheLeeren($hMO)
	OcrBeenden()
	NachholLog("Ende: " & $ok & " hochgeladen, " & $fehl & " nicht hochgeladen")
	Return $fehl
EndFunc

; 14.12.26: fuer EPANachholenAufruf: Patient $p oeffnen, Kartei, verdeckende Fenster verkleinern, Karteikarte ueber ihr
; Suchfeld nach [ePANachholen] Suchtext= (eArztbrief) filtern; "" oder der Grund
Func NachholPatient($hMO, $p)
	If Not MetVorn($hMO) Then Return "Medical Office nicht vorn"
	Local $f = BVPatientKartei($hMO, $p)
	If $f <> "" Then Return $f
	; 15.12.26: Reiter() klickt nur; haengt MO (z.B. "Dokumentenliste wird geladen" in der ePA-Ansicht), bliebe sonst die
	; Ansicht ePA mit ihrem Krankenblatt offen und es wuerde dort gesucht
	Local $hW, $hC, $t = TimerInit()
	If Not HolLeiste($hW, $hC) Then Return "Reiterleiste nicht gefunden"
	While Not ReiterAktiv("Kartei", $hW, $hC)
		If TimerDiff($t) > 6000 Then Return "Anwenderansicht Kartei nicht aktiv (MO reagiert nicht?)"
		If TimerDiff($t) > 3000 Then Reiter("Kartei")
		Sleep(500)
	WEnd
	If BVVerdeckendeVerkleinern($hMO) Then
		Sleep(500)
		MetVorn($hMO)
	EndIf
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	Local $hSuch = KarteiSuchfeld($hMO, $hGrid)
	Local $hEdit = $hSuch ? _WinAPI_GetWindow($hSuch, 5) : 0
	If Not $hEdit Then Return "kein Suchfeld der Karteikarte"
	ControlFocus($hMO, "", $hEdit)
	Send("^a")
	Send(Einst("ePANachholen", "Suchtext", "eArztbrief"), 1)
	Sleep(Int(Einst("Karteikarte", "FilterWarten", "400")))
	KarteiRuhig($hGrid)
	Return ""
EndFunc

; 15.12.26: fuer EPANachholenAufruf: die docx zum eArztbrief vom $datum (JJJJMMTT) um $zeit (Sekunden): in quelle.dokprotlist
; der Brief des Patienten ("...Arztbrief vom....docx"), der 1 Stunde vor bis 3 Tage nach dem eArztbrief einsortiert wurde
; (Briefversand bzw. DokimpKurz), der frueheste davon; Datei in [ePANachholen] DokOrdner=p:\dok\<PID>, sonst im Ordner
; von dokprotlist (P:\eingelesen\<Jahr>). "" wenn keine
Func NachholDocx($p, $datum, $zeit)
	Local $cn = DBVerbinden("quelle")
	If @error Then Return ""
	Local $ts = StringLeft($datum, 4) & "-" & StringMid($datum, 5, 2) & "-" & StringMid($datum, 7, 2) & " " & NachholZeit($zeit) & ":00"
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT d.datName, v.Verzeichnis FROM dokprotlist d LEFT JOIN dokprotvz v ON v.id=d.ZielVzID WHERE d.Pat_ID=" & Int($p) & _
			" AND d.datName LIKE '%Arztbrief vom%.docx' AND d.eingetragen BETWEEN '" & $ts & "' - INTERVAL 1 HOUR AND '" & $ts & _
			"' + INTERVAL 3 DAY ORDER BY d.eingetragen LIMIT 1")
	Local $name = "", $vz = ""
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then
			$name = String($rs.Fields(0).Value)
			$vz = String($rs.Fields(1).Value)
		EndIf
		$rs.Close
	EndIf
	$cn.Close
	If $name = "" Then Return ""
	Local $pfad = Einst("ePANachholen", "DokOrdner", "p:\dok") & "\" & Int($p) & "\" & $name
	If FileExists($pfad) Then Return $pfad
	If $vz <> "" And FileExists($vz & "\" & $name) Then Return $vz & "\" & $name
	Return ""
EndFunc

; 15.12.26: Seitenzahl einer docx (soffice --headless nach PDF, /Type /Page zaehlen); -1 wenn das nicht geht
Func DocxSeiten($docx)
	Local $so = Einst("Allgemein", "Soffice", "C:\Program Files\LibreOffice\program\soffice.exe")
	If Not FileExists($so) Then Return -1
	Local $dir = @TempDir & "\MOReiter-seiten"
	DirRemove($dir, 1)
	DirCreate($dir)
	If Not FileCopy($docx, $dir & "\brief.docx", 1) Then Return -1
	Local $profil = "file:///" & StringReplace(@LocalAppDataDir & "\MOReiter\soffice-profil", "\", "/")
	Local $pid = Run('"' & $so & '" "-env:UserInstallation=' & $profil & '" --headless --norestore --nologo --nodefault --nolockcheck ' & _
			'--convert-to pdf --outdir "' & $dir & '" "' & $dir & '\brief.docx"', $dir, @SW_HIDE)
	If Not $pid Then Return -1
	If Not ProcessWaitClose($pid, 120) Then
		ProcessClose($pid)
		Return -1
	EndIf
	Local $h = FileOpen($dir & "\brief.pdf", 16)
	If $h = -1 Then Return -1
	Local $t = BinaryToString(FileRead($h), 1)
	FileClose($h)
	DirRemove($dir, 1)
	Local $s = StringRegExp($t, "/Type\s*/Page[^s]", 3)
	If @error Then Return 0
	Return UBound($s)
EndFunc

; 15.12.26: fuer EPANachholenAufruf: langen Brief (Karteizeile $lt vom $datum) als Ersatz hochladen: die docx wie der
; Briefversand ueber DateiImportAblauf als externe Datei (Kategorie eArztbrief, "Arztbrief vom ... (ePA)") in die Kartei
; legen und hochladen. Steht schon eine Ersatzdatei (nicht hochgeladen) in der Kartei, keine zweite. "" oder der Grund
Func NachholErsatz($hMO, $p, $lt, $docx, $datum)
	Local $text = "Arztbrief"
	Local $m = StringRegExp($docx, "Arztbrief vom (\d{1,2}\.\d{1,2}\.\d{2})(?: \d{6})?(.*?)(?: an Fax .*)?\.docx$", 1)
	If Not @error Then $text = StringStripWS("Arztbrief vom " & $m[0] & " " & StringStripWS($m[1], 3), 3)
	$text = StringStripWS(StringLeft($text, 74), 3) & " (ePA)"
	; 15.12.26: schon eine Ersatzdatei? an der Beschreibung erkannt (unabhaengig vom Alter des Briefs), oder eine Datei
	; "...Arztbrief vom..." bis 14 Tage nach dem Brief (z.B. von Hand importiert)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return "medoff nicht lesbar"
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT x.FSurogat, EXISTS (SELECT 1 FROM epaaktenprot a WHERE a.Fltagsuro=x.FSurogat AND a.Ftyp=2)" & _
			" FROM ltag x JOIN ltag l ON l.FSurogat=" & Number($lt) & " WHERE x.FPatnr=l.FPatnr AND x.FEintragsart IN (50,52,151)" & _
			" AND x.FSurogat>l.FSurogat AND (CONVERT(x.FText USING utf8mb4)='" & StringReplace($text, "'", "''") & "'" & _
			" OR (x.FDatum<=l.FDatum+14 AND x.FText LIKE '%Arztbrief vom%')) ORDER BY 2 DESC LIMIT 1")
	Local $da = 0, $hoch = 0
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then
			$da = Number($rs.Fields(0).Value)
			$hoch = Number($rs.Fields(1).Value)
		EndIf
		$rs.Close
	EndIf
	$cn.Close
	If $da And $hoch Then
		$gBVErgebnis.RemoveAll()
		$gBVErgebnis.Item("Ltag") = $da
		$gBVErgebnis.Item("Schon") = 1
		Return ""
	EndIf
	If $da Then Return "Ersatzdatei steht schon in der Kartei (Karteizeile " & $da & "), aber nicht in der ePA: bitte von Hand hochladen"
	If Not MetVorn($hMO) Then Return "Medical Office nicht vorn"
	$gBVErgebnis.RemoveAll()
	Local $code = DateiImportAblauf($p, $docx, $text, "eArztbrief", True)
	If $code = 0 Then Return ""
	Return $gBVErgebnis.Item("Ergebnis")
EndFunc

; 14.12.26: fuer EPANachholenAufruf: Suchfeld der Karteikarte wieder leeren
Func NachholSucheLeeren($hMO)
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return
	Local $hSuch = KarteiSuchfeld($hMO, $hGrid)
	If $hSuch Then KarteiSuchfeldLeeren($hMO, $hSuch)
	KarteiRuhig($hGrid)
EndFunc

; 14.12.26: fuer EPANachholenAufruf: in der gefilterten Karteikarte die Zeile vom $datum (JJJJMMTT) um $zeit (Sekunden)
; suchen, anklicken und hochladen; Erfolg nur, wenn epaaktenprot danach den Upload genau dieser Karteizeile $lt zeigt.
; Wurde stattdessen ein anderer Brief der Liste $b hochgeladen, kommt er nach $erledigt. "" oder der Grund
Func NachholBrief($hMO, $p, $lt, $datum, $zeit, ByRef $b, ByRef $erledigt)
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	Local $hhmm = NachholZeit($zeit), $y = -1, $z, $gelesen = "", $pos = 0, $anz = 0
	; 14.12.26: Position des Briefs unter den Zeilen seines Tages, die das Suchfeld zeigt (die Texterkennung liest die
	; Uhrzeit oft nicht, z.B. "21:00" als "21:m"); Zahl der Zeilen am Tag als Gegenprobe
	If Not NachholTagPos($lt, $pos, $anz) Then Return "medoff nicht lesbar (Position am Tag)"
	WinActivate($hMO)
	ControlFocus($hMO, "", $hGrid)
	TasteEinspeisen(0x23, False, True) ; Strg+Ende: juengste Eintraege
	KarteiRuhig($hGrid)
	For $s = 1 To Int(Einst("ePANachholen", "Seiten", "10"))
		KarteiZeilen($hGrid, $z)
		If @error Then Return "Karteikarte nicht lesbar: " & $z
		$gelesen = KarteiZeilenText($z)
		Local $erste = -1, $n = 0
		For $k = 0 To UBound($z) - 1
			If KarteiZeilenTag($z, $k) <> $datum Then ContinueLoop
			If $erste < 0 Then $erste = $k
			$n += 1
		Next
		; der Tag steht ganz im Bild: Zeilen nicht am oberen oder unteren Rand abgeschnitten und so viele wie in medoff
		If $erste >= 0 And $z[$erste][0] = $datum Then
			If $n <> $anz Then Return "am " & DatumText($datum) & " " & $n & " Zeile(n) im Bild, in medoff " & $anz & " (gelesen: " & $gelesen & ")"
			Local $r = $erste + $pos - 1
			; liest die Texterkennung die Uhrzeit doch, muss sie passen
			If $z[$r][1] <> "" And $z[$r][1] <> $hhmm Then Return "Zeile " & $pos & " am " & DatumText($datum) & " hat " & $z[$r][1] & " statt " & $hhmm
			$y = $z[$r][3]
			ExitLoop
		EndIf
		Local $vor = KarteiRuhig($hGrid)
		KarteiBlaettern($hGrid, -1, 1)
		If KarteiRuhig($hGrid) = $vor Then ExitLoop
	Next
	If $y < 0 Then Return "Zeile " & DatumText($datum) & " " & $hhmm & " nicht gefunden (zuletzt gelesen: " & $gelesen & ")"
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Karteikarte nicht sichtbar"
	If Not KarteiKlick($hMO, $g[0] + 20, $y) Then Return "Zeile nicht angeklickt: " & $gMeldung
	Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
	Local $x, $yy, $grund = "", $st = HochladenStelle($hGrid, $x, $yy)
	If $st = "" Then
		$gMeldung = ""
		If Not Hochladen() Then $grund = $gMeldung
	ElseIf $st <> "Schon in der ePA (Pfeil ist schwarz)" Then
		Return $st & "; " & BVFehlerBild($hMO, $p, 1)
	EndIf
	; Erfolg in medoff: Upload-Eintrag zu einer der Karteizeilen dieses Patienten
	Local $liste = ""
	For $i = 0 To UBound($b) - 1
		If Int($b[$i][0]) = $p Then $liste &= "," & $b[$i][1]
	Next
	Local $t = TimerInit(), $max = Int(Einst("ePANachholen", "PruefSek", "60")) * 1000, $da = ""
	Do
		Sleep(2000)
		$da = NachholHochgeladen(StringMid($liste, 2))
		If StringInStr("," & $da & ",", "," & $lt & ",") Then ExitLoop
	Until TimerDiff($t) >= $max
	Local $andere = ""
	For $w In StringSplit($da, ",", 2)
		If $w = "" Then ContinueLoop
		If Not $erledigt.Exists($w) Then $erledigt.Add($w, 1)
		If $w <> $lt Then $andere &= " " & $w
	Next
	If $andere <> "" Then NachholLog("  Pat. " & $p & ": hochgeladen auch Karteizeile(n)" & $andere)
	If $erledigt.Exists($lt) Then Return ""
	Return (($grund <> "") ? $grund : "kein Upload-Eintrag nach " & Int($max / 1000) & " s") & "; " & BVFehlerBild($hMO, $p, 1)
EndFunc

; 14.12.26: Position $pos (ab 1) der Karteizeile $lt unter den Zeilen ihres Tages beim selben Patienten, deren Text
; [ePANachholen] Suchtext= (eArztbrief) enthaelt, nach Uhrzeit, und deren Zahl $anz; False, wenn medoff nicht lesbar
Func NachholTagPos($lt, ByRef $pos, ByRef $anz)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return False
	$gComFehler = ""
	Local $such = StringReplace(Einst("ePANachholen", "Suchtext", "eArztbrief"), "'", "")
	Local $rs = $cn.Execute("SELECT COUNT(*), SUM(o.FZeit<l.FZeit OR (o.FZeit=l.FZeit AND o.FSurogat<=l.FSurogat)) FROM ltag l" & _
			" JOIN ltag o ON o.FPatnr=l.FPatnr AND o.FDatum=l.FDatum AND o.FText LIKE '%" & $such & "%' WHERE l.FSurogat=" & Number($lt))
	Local $ok = False
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then
			$anz = Int($rs.Fields(0).Value)
			$pos = Int($rs.Fields(1).Value)
			$ok = ($anz > 0 And $pos > 0)
		EndIf
		$rs.Close
	EndIf
	$cn.Close
	Return $ok
EndFunc

; 14.12.26: welche der Karteizeilen $liste ("a,b,c") haben einen Upload-Eintrag in epaaktenprot? "x,y" oder ""
Func NachholHochgeladen($liste)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return ""
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT DISTINCT Fltagsuro FROM epaaktenprot WHERE Ftyp=2 AND Fltagsuro IN (" & $liste & ")"), $erg = ""
	If $gComFehler = "" And IsObj($rs) Then
		While Not $rs.EOF
			$erg &= "," & $rs.Fields(0).Value
			$rs.MoveNext
		WEnd
		$rs.Close
	EndIf
	$cn.Close
	Return StringMid($erg, 2)
EndFunc

; 14.12.26: Sekunden seit Mitternacht als HH:MM
Func NachholZeit($s)
	Return StringFormat("%02d:%02d", Int($s / 3600), Mod(Int($s / 60), 60))
EndFunc

; 14.12.26: Tag "TT.MM.JJJJ" als "JJJJ-MM-TT"; leer oder "-": Beginn des laufenden Quartals; "" bei Unlesbarem
Func NachholAb($ab)
	If $ab = "" Or $ab = "-" Then Return @YEAR & "-" & StringFormat("%02d", Int((@MON - 1) / 3) * 3 + 1) & "-01"
	Local $m = StringRegExp($ab, "^(\d{1,2})\.(\d{1,2})\.(\d{4})$", 1)
	If @error Then Return ""
	Return $m[2] & "-" & StringFormat("%02d-%02d", Int($m[1]), Int($m[0]))
EndFunc

; 14.12.26: Zeile ins Protokoll %APPDATA%\MOReiter\ePANachholen.log (und auf die Konsole); gibt $rc zurueck
Func NachholLog($txt, $rc = 0)
	DirCreate(@AppDataDir & "\MOReiter")
	FileWriteLine(@AppDataDir & "\MOReiter\ePANachholen.log", @YEAR & "-" & @MON & "-" & @MDAY & " " & @HOUR & ":" & @MIN & ":" & @SEC & "  " & $txt)
	ConsoleWrite($txt & @CRLF)
	Return $rc
EndFunc

; 11.12.26: zur Fehlersuche, wenn die Briefzeile nicht hochgeladen wurde: Bildschirmfoto von MO nach
; %APPDATA%\MOReiter\ePAFehler\<pid>_<JJJJMMTT_hhmmss>_<Versuch>.png (enthaelt Patientendaten, bleibt auf dem Rechner;
; Fotos aelter als [Briefversand] ePAFehlerTage= (30) werden dabei geloescht) und Lage der Karteikarte und der Zeilen in
; Markierungsfarbe (BVMarkierteZeilen); Rueckgabe der Text fuers Protokoll (ohne Patientendaten)
Func BVFehlerBild($hMO, $pid, $v)
	Local $ordner = @AppDataDir & "\MOReiter\ePAFehler", $tage = Int(Einst("Briefversand", "ePAFehlerTage", "30"))
	DirCreate($ordner)
	Local $grenze = StringRegExpReplace(_DateAdd("D", -$tage, _NowCalc()), "\D", "")
	Local $s = FileFindFirstFile($ordner & "\*.png")
	If $s <> -1 Then
		While 1
			Local $f = FileFindNextFile($s)
			If @error Then ExitLoop
			If FileGetTime($ordner & "\" & $f, 0, 1) < $grenze Then FileDelete($ordner & "\" & $f)
		WEnd
		FileClose($s)
	EndIf
	Local $datei = $ordner & "\" & $pid & "_" & @YEAR & @MON & @MDAY & "_" & @HOUR & @MIN & @SEC & "_" & $v & ".png"
	Local $foto = _ScreenCapture_CaptureWnd($datei, $hMO) ? "Foto " & $datei : "kein Foto"
	Return $foto & "; MO " & (BitAND(WinGetState($hMO), 32) ? "maximiert" : "nicht maximiert") & ", vorn: " & _
			_WinAPI_GetClassName(_WinAPI_GetForegroundWindow()) & "; " & BVMarkierteZeilen($hMO)
EndFunc

; 11.12.26: Lage der Karteikarte und der senkrechten Abschnitte in Markierungsfarbe ($KbMarkiertFarbe, Toleranz 6) an der
; Stelle, an der HochladenStelle die markierte Zeile sucht (y relativ zur Karteikarte); mehr als ein Abschnitt heisst, dass
; HochladenStelle die oberste, womoeglich falsche Zeile nimmt. Rueckgabe Text fuers Protokoll
Func BVMarkierteZeilen($hMO)
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	Local $g = WinGetPos($hGrid)
	If @error Then Return "Karteikarte nicht sichtbar"
	Opt("PixelCoordMode", 1)
	Local $x = $g[0] + 4, $y = $g[1] + $KbKopfHoehe, $ende = $g[1] + $g[3] - 3
	Local $abschnitte = "", $n = 0, $von = -1, $bis = -2, $i = 0
	While $y <= $ende And $i < 600
		$i += 1
		Local $p = PixelSearch($x, $y, $x, $ende, $KbMarkiertFarbe, 6)
		If @error Then ExitLoop
		If $p[1] <> $bis + 1 Then
			If $von >= 0 Then $abschnitte &= " " & ($von - $g[1]) & "-" & ($bis - $g[1])
			$von = $p[1]
			$n += 1
		EndIf
		$bis = $p[1]
		$y = $p[1] + 1
	WEnd
	If $von >= 0 Then $abschnitte &= " " & ($von - $g[1]) & "-" & ($bis - $g[1])
	Return "Karteikarte " & $g[2] & "x" & $g[3] & " bei " & $g[0] & "," & $g[1] & ", " & $n & _
			" Abschnitt(e) in Markierungsfarbe" & (($n > 0) ? " (y:" & $abschnitte & ")" : "")
EndFunc

; 10.12.26: Pruefaufruf "MOReiter.exe ePATest <pid> [info]": Patient und Kartei oeffnen, Anwenderansicht ePA lesen
; (BVePALesen), Meldung und Kurztext nach %TEMP%\epa_test.txt; mit "info" danach den Karteieintrag info anlegen, wenn
; eine Meldung erkannt wurde (nur am Testpatienten). Exitcode 0 oder 1
Func EPATestAufruf($pid, $mit)
	Local $hMO = WinGetHandle($MOFenster), $aus = @TempDir & "\epa_test.txt"
	If @error Or $pid <= 0 Then Return 1
	FileDelete($aus)
	Local $f = BVPatientKartei($hMO, $pid)
	If $f <> "" Then
		FileWriteLine($aus, "Kartei: " & $f)
		Return 1
	EndIf
	; Bezug fuer die Pruefung des neuen Eintrags: juengster ltag-Eintrag jetzt
	Local $cn = DBVerbinden("medoff")
	If Not @error Then
		Local $rs = $cn.Execute("SELECT COALESCE(MAX(FSurogat),0) FROM ltag WHERE FPatnr=" & Int($pid))
		If IsObj($rs) Then
			If Not $rs.EOF Then $gBVErgebnis.Item("Ltag") = $rs.Fields(0).Value
			$rs.Close
		EndIf
		$cn.Close
	EndIf
	Local $text = BVePALesen($hMO), $err = @error
	Reiter("Kartei")
	Sleep(1500)
	FileWriteLine($aus, ($err ? "Fehler: " : "Text: ") & $text)
	Local $kurz = $err ? "" : BVePAMeldung($text)
	FileWriteLine($aus, "Meldung: " & $kurz & " | Brief da: " & ($err ? False : BVePABriefDa($text)))
	If $mit = "info" And $kurz <> "" Then FileWriteLine($aus, "Info: " & BVInfoEintrag($hMO, $pid, $kurz & ": Arztbrief vom " & BVBriefDatum($pid) & " nicht hochgeladen (Test)"))
	Return 0
EndFunc

; 15.12.26: Fehlersuche, wenn ein eArztbrief sich nicht in die ePA hochladen laesst (Anlass: ein 17-seitiger Brief, XDSRepositoryError
; bzw. VAU 504, derselbe Text als docx/pdf geht): den Brief in Teile zerlegen und jeden so pruefen:
;   MOReiter.exe ePAStueck <Pat_id> rtf=<Datei> [ergebnis=<Datei>]
; legt wie der Briefversand (b, e mit dem RTF, [BriefEinfuegen] Kuerzel=) einen eArztbrief in der Kartei an, aber ohne
; Briefversand-Fenster und ohne KIM, markiert die neue Zeile, laedt sie hoch und wartet bis [ePAStueck] WartenSek= (420)
; auf das Ergebnis: Upload in medoff.epaaktenprot (Ftyp 2, Fltagsuro = neuer Eintrag) = hochgeladen; neue Meldung im
; ePA-Fehlerprotokoll von MO ([ePAStueck] FehlerLog=, Vorgabe D:\INDAMED\temp\SYSTEM\epa\epa_errors.log; Meldungen
; "keine Zugriffsberechtigung" anderer Arbeitsplaetze zaehlen nicht) = Fehler. Meldungen von MO mit OK werden geschlossen.
; ergebnis=: Code, Ergebnis, Ltag, Sekunden. Exitcode 0 hochgeladen, 1 Fehler beim Upload, 2 Zeit abgelaufen,
; 10 nichts angelegt bzw. Briefzeile nicht gefunden. Der Eintrag bleibt in der Kartei (von Hand loeschen).
Func EPAStueckAufruf()
	Local $pid = 0, $datei = ""
	For $i = 2 To $CmdLine[0]
		If StringRegExp($CmdLine[$i], "^\d{1,9}$") Then $pid = Int($CmdLine[$i])
		If StringLeft($CmdLine[$i], 9) = "ergebnis=" Then $datei = StringTrimLeft($CmdLine[$i], 9)
		If StringLeft($CmdLine[$i], 4) = "rtf=" Then $gBVRtf = StringTrimLeft($CmdLine[$i], 4)
	Next
	$gBVErgebnis.RemoveAll()
	Local $code = EPAStueckAblauf($pid)
	$gBVErgebnis.Item("Code") = $code
	BriefLog("ePAStueck Pat. " & $pid & ": Code " & $code & " " & $gBVErgebnis.Item("Ergebnis"))
	If $datei <> "" Then
		Local $h = FileOpen($datei, 2 + 8 + 128)
		For $k In $gBVErgebnis.Keys
			FileWriteLine($h, $k & "=" & StringReplace(StringReplace($gBVErgebnis.Item($k), @CR, " "), @LF, " "))
		Next
		FileClose($h)
	EndIf
	Return $code
EndFunc

Func EPAStueckErg($code, $text, $t = 0)
	$gBVErgebnis.Item("Ergebnis") = $text
	If $t Then $gBVErgebnis.Item("Sekunden") = Round(TimerDiff($t) / 1000)
	Return $code
EndFunc

Func EPAStueckAblauf($pid)
	If $pid <= 0 Or $gBVRtf = "" Or Not FileExists($gBVRtf) Then Return EPAStueckErg(10, "Pat_id oder rtf= fehlt")
	Local $hMO = WinGetHandle($MOFenster)
	If @error Then Return EPAStueckErg(10, "Medical Office nicht gefunden")
	MOMeldungenOK("vor ePAStueck")
	Local $fehler = BVPatientKartei($hMO, $pid)
	If $fehler <> "" Then Return EPAStueckErg(10, $fehler)
	Local $art = Int(Einst("Briefversand", "Eintragsart", "848"))
	Local $vor = BVLtagBriefe($pid, 0, $art)
	If @error Then Return EPAStueckErg(10, "medoff: " & $vor)
	Local $vorNr = (UBound($vor) > 0) ? $vor[0][0] : 0
	MOHinweiseSchliessen("bei Pat. " & $pid)
	If MOOffenePatId($hMO) <> $pid Then Return EPAStueckErg(10, "vor dem Einfuegen ist nicht mehr Pat. " & $pid & " offen")
	Local $ok = BriefEinfuegen($gBVRtf)
	Local $neu, $t = TimerInit()
	Do
		Sleep(500)
		$neu = BVLtagBriefe($pid, $vorNr, $art)
		If @error Then Return EPAStueckErg(10, "medoff nach dem Einfuegen: " & $neu)
	Until UBound($neu) > 0 Or TimerDiff($t) > Int(Einst("Briefversand", "LtagWarten", "15000"))
	If UBound($neu) <> 1 Then Return EPAStueckErg(10, UBound($neu) & " neue Brief-Eintraege" & ($ok ? "" : " (Einfuegen: " & $gMeldung & ")"))
	$gBVErgebnis.Item("Ltag") = $neu[0][0]
	$t = TimerInit()
	While WinExists("[CLASS:" & $EditorKlasse & "]") And TimerDiff($t) < 10000
		Sleep(200)
	WEnd
	If Not MetVorn($hMO) Then Return EPAStueckErg(10, "Zentrale laesst sich nicht nach vorn holen")
	Sleep(Int(Einst("Briefversand", "NachEinfuegen", "1000")) + 1000)
	Local $nVerkl = BVVerdeckendeVerkleinern($hMO)
	If $nVerkl Then MetVorn($hMO)
	Local $log = Einst("ePAStueck", "FehlerLog", "D:\INDAMED\temp\SYSTEM\epa\epa_errors.log")
	Local $pos = FileGetSize($log)
	Local $z = BVBriefzeileNeu($hMO, $pid)
	If $z <> "" Then Return EPAStueckErg(10, "Briefzeile: " & $z)
	$gMeldung = ""
	Hochladen()
	$t = TimerInit()
	Local $max = Int(Einst("ePAStueck", "WartenSek", "420")) * 1000
	While TimerDiff($t) < $max
		Sleep(3000)
		MOMeldungenOK("ePAStueck")
		If EPAStueckHochgeladen($gBVErgebnis.Item("Ltag")) Then Return EPAStueckErg(0, "hochgeladen", $t)
		Local $m = EPAStueckLogNeu($log, $pos)
		If $m <> "" Then
			; MO zeigt die Meldung womoeglich erst kurz danach
			Sleep(3000)
			MOMeldungenOK("ePAStueck")
			If EPAStueckHochgeladen($gBVErgebnis.Item("Ltag")) Then Return EPAStueckErg(0, "hochgeladen (Fehlermeldung eines anderen Arbeitsplatzes: " & $m & ")", $t)
			Return EPAStueckErg(1, "Fehler: " & $m, $t)
		EndIf
	WEnd
	Return EPAStueckErg(2, "weder hochgeladen noch Fehlermeldung", $t)
EndFunc

; True, wenn medoff einen Upload (epaaktenprot Ftyp 2) des Karteieintrags $ltag verzeichnet
Func EPAStueckHochgeladen($ltag)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return False
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT COUNT(*) FROM epaaktenprot WHERE Ftyp=2 AND Fltagsuro=" & Number($ltag))
	Local $n = 0
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then $n = Number($rs.Fields(0).Value)
		$rs.Close
	EndIf
	$cn.Close
	Return $n > 0
EndFunc

; neue Meldungen im ePA-Fehlerprotokoll von MO ab Byte $pos (ohne "keine Zugriffsberechtigung", Versichertennummern
; entfernt), in einer Zeile; "" wenn keine
Func EPAStueckLogNeu($log, $pos)
	Local $groesse = FileGetSize($log)
	If @error Or $groesse <= $pos Then Return ""
	Local $h = FileOpen($log, 0)
	If $h = -1 Then Return ""
	FileSetPos($h, $pos, 0)
	Local $txt = FileRead($h)
	FileClose($h)
	Local $erg = "", $teile = StringSplit($txt, "________", 1)
	For $i = 1 To $teile[0]
		Local $s = StringStripWS(StringRegExpReplace($teile[$i], "_+", ""), 3)
		If $s = "" Or StringInStr($s, "keine Zugriffsberechtigung") Then ContinueLoop
		$s = StringRegExpReplace($s, "[A-Z]\d{9}", "<KVNR>")
		$erg &= (($erg = "") ? "" : " | ") & StringStripWS(StringRegExpReplace($s, "\s+", " "), 3)
	Next
	Return $erg
EndFunc

; 15.12.26: "MOReiter.exe DateiImport <Pat_id> datei=<Pfad> [text=<Beschreibung>] [kategorie=<Kategorie>] [hochladen]
; [ergebnis=<Datei>]": Patient und Kartei oeffnen, die Datei wie beim Ziehen aus dem Explorer in die Kartei legen
; (MODateiImport), im Fenster "Externe Datei" Kategorie (Vorgabe eArztbrief) und Beschreibung (hoechstens 80 Zeichen)
; setzen, OK; mit "hochladen" den neuen Eintrag in die ePA hochladen und das Ergebnis abwarten wie ePAStueck.
; Anlass: eArztbriefe ab etwa 12 Seiten lassen sich nicht hochladen, die docx als externe Datei schon.
; Exitcode 0 importiert (und ggf. hochgeladen), 1 Upload-Fehler, 2 Upload-Zeit abgelaufen, 10 nicht importiert
Func DateiImportAufruf()
	Local $pid = 0, $datei = "", $text = "", $kat = "eArztbrief", $hoch = False, $erg = ""
	; 15.12.26: drop=nachricht: WM_DROPFILES statt Ziehen mit der Maus (Test); probe: im Fenster "Externe Datei" abbrechen
	$gDropNachricht = False
	$gImportProbe = False
	For $i = 2 To $CmdLine[0]
		If StringRegExp($CmdLine[$i], "^\d{1,9}$") Then $pid = Int($CmdLine[$i])
		If StringLeft($CmdLine[$i], 6) = "datei=" Then $datei = StringTrimLeft($CmdLine[$i], 6)
		If StringLeft($CmdLine[$i], 5) = "text=" Then $text = StringTrimLeft($CmdLine[$i], 5)
		If StringLeft($CmdLine[$i], 10) = "kategorie=" Then $kat = StringTrimLeft($CmdLine[$i], 10)
		If StringLeft($CmdLine[$i], 9) = "ergebnis=" Then $erg = StringTrimLeft($CmdLine[$i], 9)
		If $CmdLine[$i] = "hochladen" Then $hoch = True
		If $CmdLine[$i] = "drop=nachricht" Then $gDropNachricht = True
		If $CmdLine[$i] = "probe" Then $gImportProbe = True
	Next
	$gBVErgebnis.RemoveAll()
	Local $code = DateiImportAblauf($pid, $datei, $text, $kat, $hoch)
	$gBVErgebnis.Item("Code") = $code
	BriefLog("DateiImport Pat. " & $pid & ": Code " & $code & " " & $gBVErgebnis.Item("Ergebnis"))
	If $erg <> "" Then
		Local $h = FileOpen($erg, 2 + 8 + 128)
		For $k In $gBVErgebnis.Keys
			FileWriteLine($h, $k & "=" & StringReplace(StringReplace($gBVErgebnis.Item($k), @CR, " "), @LF, " "))
		Next
		FileClose($h)
	EndIf
	Return $code
EndFunc

Func DateiImportAblauf($pid, $datei, $text, $kat, $hoch)
	If $pid <= 0 Or Not FileExists($datei) Then Return EPAStueckErg(10, "Pat_id fehlt oder Datei nicht gefunden")
	Local $hMO = WinGetHandle($MOFenster)
	If @error Then Return EPAStueckErg(10, "Medical Office nicht gefunden")
	MOMeldungenOK("vor DateiImport")
	Local $fehler = BVPatientKartei($hMO, $pid)
	If $fehler <> "" Then Return EPAStueckErg(10, $fehler)
	Local $vor = DateiImportLtagMax($pid)
	If @error Then Return EPAStueckErg(10, "medoff nicht lesbar")
	MOHinweiseSchliessen("bei Pat. " & $pid)
	If MOOffenePatId($hMO) <> $pid Then Return EPAStueckErg(10, "vor dem Import ist nicht mehr Pat. " & $pid & " offen")
	$fehler = MODateiImport($hMO, $datei, $text, $kat)
	If $fehler <> "" Then Return EPAStueckErg(10, $fehler)
	If $gImportProbe Then Return EPAStueckErg(0, "Probe: Fenster ""Externe Datei"" erschienen, abgebrochen" & ($gDropNachricht ? " (WM_DROPFILES)" : ""))
	; der neue Eintrag
	Local $neu = 0, $t = TimerInit()
	Do
		Sleep(500)
		$neu = DateiImportLtagMax($pid)
	Until $neu > $vor Or TimerDiff($t) > 20000
	If $neu <= $vor Then Return EPAStueckErg(10, "kein neuer Karteieintrag nach dem Import")
	$gBVErgebnis.Item("Ltag") = $neu
	If Not $hoch Then Return EPAStueckErg(0, "importiert")
	If Not MetVorn($hMO) Then Return EPAStueckErg(10, "Zentrale laesst sich nicht nach vorn holen")
	Sleep(1500)
	Local $nVerkl = BVVerdeckendeVerkleinern($hMO)
	If $nVerkl Then MetVorn($hMO)
	Local $z = BVBriefzeileNeu($hMO, $pid)
	If $z <> "" Then Return EPAStueckErg(10, "importiert, Zeile zum Hochladen: " & $z)
	Local $log = Einst("ePAStueck", "FehlerLog", "D:\INDAMED\temp\SYSTEM\epa\epa_errors.log")
	Local $pos = FileGetSize($log)
	Hochladen()
	$t = TimerInit()
	Local $max = Int(Einst("ePAStueck", "WartenSek", "420")) * 1000
	While TimerDiff($t) < $max
		Sleep(3000)
		MOMeldungenOK("DateiImport")
		If EPAStueckHochgeladen($neu) Then Return EPAStueckErg(0, "importiert und hochgeladen", $t)
		Local $m = EPAStueckLogNeu($log, $pos)
		If $m <> "" Then
			Sleep(3000)
			MOMeldungenOK("DateiImport")
			If EPAStueckHochgeladen($neu) Then Return EPAStueckErg(0, "importiert und hochgeladen", $t)
			Return EPAStueckErg(1, "importiert, Upload-Fehler: " & $m, $t)
		EndIf
	WEnd
	Return EPAStueckErg(2, "importiert, Upload weder fertig noch Fehlermeldung", $t)
EndFunc

; juengster Karteieintrag des Patienten (ltag.FSurogat), @error wenn medoff nicht lesbar
Func DateiImportLtagMax($pid)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return SetError(1, 0, 0)
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT COALESCE(MAX(FSurogat),0) FROM ltag WHERE FPatnr=" & Int($pid))
	Local $n = -1
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then $n = Number($rs.Fields(0).Value)
		$rs.Close
	EndIf
	$cn.Close
	If $n < 0 Then Return SetError(1, 0, 0)
	Return $n
EndFunc

; 15.12.26: Datei in die Kartei des offenen Patienten legen wie beim Ziehen aus dem Explorer. WM_DROPFILES (nur Test,
; drop=nachricht, s. MODateiImportNachricht) gefaehrdet MO, Strg+V nimmt MO nicht an; daher echtes Ziehen: ein kleines
; Fenster (PowerShell/WinForms, %TEMP%\MOReiter-Ziehquelle.ps1) bietet die Datei per DoDragDrop an, die Maus zieht
; sie von dort in die Mitte der Karteikarte. Dann im Fenster "Externe Datei" Kategorie und Beschreibung setzen, OK.
; "" bei Erfolg, sonst der Grund
Func MODateiImport($hMO, $datei, $text, $kat)
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	Local $ps = @TempDir & "\MOReiter-Ziehquelle.ps1"
	Local $hF = FileOpen($ps, 2 + 128)
	FileWrite($hF, "param([string]$Datei, [int]$X = 10, [int]$Y = 10)" & @CRLF & _
			"Add-Type -AssemblyName System.Windows.Forms" & @CRLF & _
			"$f = New-Object Windows.Forms.Form" & @CRLF & _
			"$f.Text = 'MOReiter Ziehquelle'; $f.FormBorderStyle = 'None'; $f.TopMost = $true; $f.ShowInTaskbar = $false" & @CRLF & _
			"$f.StartPosition = 'Manual'; $f.Location = New-Object Drawing.Point($X, $Y); $f.Size = New-Object Drawing.Size(120, 50)" & @CRLF & _
			"$f.BackColor = [Drawing.Color]::LightYellow" & @CRLF & _
			"$f.Add_MouseDown({ $d = New-Object Windows.Forms.DataObject; $c = New-Object Collections.Specialized.StringCollection; " & _
			"[void]$c.Add($Datei); $d.SetFileDropList($c); [void]$f.DoDragDrop($d, [Windows.Forms.DragDropEffects]::Copy); $f.Close() })" & @CRLF & _
			"$t = New-Object Windows.Forms.Timer; $t.Interval = 60000; $t.Add_Tick({ $f.Close() }); $t.Start()" & @CRLF & _
			"[void]$f.ShowDialog()" & @CRLF)
	FileClose($hF)
	Local $vorher = WinList("[CLASS:#32770; TITLE:Externe Datei]")
	; 15.12.26: WM_DROPFILES nur als Test (drop=nachricht): danach war MO auf szn4 beendet (MO gibt die Dateiliste mit
	; GlobalFree frei, sie stammt aber aus VirtualAllocEx); Vorgabe bleibt Ziehen mit der Maus
	If $gDropNachricht Then Return MODateiImportNachricht($hMO, $hGrid, $datei, $text, $kat, $vorher)
	Local $qx = 10, $qy = 10
	Run('powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File "' & $ps & '" -Datei "' & $datei & '" -X ' & $qx & ' -Y ' & $qy, "", @SW_HIDE)
	Local $hQ = WinWait("MOReiter Ziehquelle", "", 20)
	If Not $hQ Then Return "Ziehquelle (PowerShell) erschien nicht"
	Sleep(500)
	If Not MetVorn($hMO) Then
		WinClose($hQ)
		Return "Zentrale laesst sich nicht nach vorn holen"
	EndIf
	Sleep(300)
	Local $g = WinGetPos($hGrid)
	Opt("MouseCoordMode", 1)
	Local $alt = MouseGetPos()
	Local $sx = $qx + 60, $sy = $qy + 25, $zx = $g[0] + Int($g[2] / 2), $zy = $g[1] + Int($g[3] / 2)
	MouseMove($sx, $sy, 0)
	MouseDown("left")
	Sleep(200)
	For $i = 1 To 20
		MouseMove($sx + ($zx - $sx) * $i / 20, $sy + ($zy - $sy) * $i / 20, 0)
		Sleep(40)
	Next
	Sleep(400)
	MouseUp("left")
	Local $hD = 0, $t = TimerInit()
	While TimerDiff($t) < 15000 And Not $hD
		Sleep(250)
		Local $l = WinList("[CLASS:#32770; TITLE:Externe Datei]")
		For $i = 1 To $l[0][0]
			If BitAND(WinGetState($l[$i][1]), 2) And Not DateiImportInListe($vorher, $l[$i][1]) Then $hD = $l[$i][1]
		Next
	WEnd
	MouseMove($alt[0], $alt[1], 0)
	If WinExists($hQ) Then WinClose($hQ)
	If Not $hD Then Return "Fenster ""Externe Datei"" erschien nicht"
	Return MODateiImportDialog($hD, $text, $kat)
EndFunc

; 15.12.26: Fenster "Externe Datei" ausfuellen: Kategorie, Beschreibung (hoechstens 80 Zeichen), OK (bei probe Abbrechen)
Func MODateiImportDialog($hD, $text, $kat)
	Sleep(500)
	If $kat <> "" Then
		ControlCommand($hD, "", "[ID:1221]", "SelectString", $kat)
		If ControlCommand($hD, "", "[ID:1221]", "GetCurrentSelection", "") <> $kat Then
			ControlClick($hD, "", "[ID:2]")
			Return "Kategorie " & $kat & " nicht waehlbar, abgebrochen"
		EndIf
	EndIf
	If $text <> "" Then ControlSetText($hD, "", "[ID:1222]", StringLeft($text, 80))
	Sleep(300)
	If $gImportProbe Then
		ControlClick($hD, "", "[ID:2]")
		WinWaitClose($hD, "", 5)
		Return ""
	EndIf
	ControlClick($hD, "", "[ID:1]")
	If Not WinWaitClose($hD, "", 15) Then Return "Fenster ""Externe Datei"" ging nach OK nicht zu"
	Return ""
EndFunc

; 15.12.26: Datei per WM_DROPFILES an das Fenster von MO, das Dateien annimmt (WS_EX_ACCEPTFILES, das groesste
; sichtbare), DROPFILES-Struktur im Speicher von medoff.exe (VirtualAllocEx), Ablegestelle Mitte der Karteikarte.
; Nur mit SendMessage(Timeout) erscheint "Externe Datei" (PostMessage wirkt nicht); MO zeigt das Fenster im Handler,
; daher Zeitgrenze 3 s, und der Speicher wird erst freigegeben, wenn das Fenster zu ist. Achtung: nach einem Test
; (abgebrochen) war MO beendet, vermutlich weil MO den Speicher mit GlobalFree freigibt; nicht im Betrieb verwenden.
; "" oder der Grund
Func MODateiImportNachricht($hMO, $hGrid, $datei, $text, $kat, $vorher)
	Local $k = _WinAPI_EnumChildWindows($hMO, False), $ziel = 0, $flaeche = 0
	If @error Then Return "keine Unterfenster von MO"
	For $j = 1 To $k[0][0]
		If Not BitAND(_WinAPI_GetWindowLong($k[$j][0], -20), 0x10) Then ContinueLoop
		If Not _WinAPI_IsWindowVisible($k[$j][0]) Then ContinueLoop
		Local $p = WinGetPos($k[$j][0])
		If @error Then ContinueLoop
		If $p[2] * $p[3] > $flaeche Then
			$flaeche = $p[2] * $p[3]
			$ziel = $k[$j][0]
		EndIf
	Next
	If Not $ziel Then Return "kein Fenster von MO nimmt Dateien an"
	Local $n = StringLen($datei) + 2, $groesse = 20 + $n * 2
	Local $s = DllStructCreate("dword;long;long;int;int;wchar[" & $n & "]")
	DllStructSetData($s, 1, 20)
	Local $gp = WinGetPos($hGrid), $pt = DllStructCreate("long;long")
	DllStructSetData($pt, 1, $gp[0] + Int($gp[2] / 2))
	DllStructSetData($pt, 2, $gp[1] + Int($gp[3] / 2))
	DllCall("user32.dll", "bool", "ScreenToClient", "hwnd", $ziel, "struct*", $pt)
	DllStructSetData($s, 2, DllStructGetData($pt, 1))
	DllStructSetData($s, 3, DllStructGetData($pt, 2))
	DllStructSetData($s, 4, 0)
	DllStructSetData($s, 5, 1)
	DllStructSetData($s, 6, $datei)
	Local $hP = DllCall("kernel32.dll", "handle", "OpenProcess", "dword", 0x0438, "bool", False, "dword", WinGetProcess($ziel))
	If @error Or Not $hP[0] Then Return "medoff.exe nicht zu oeffnen"
	$hP = $hP[0]
	Local $mem = DllCall("kernel32.dll", "ptr", "VirtualAllocEx", "handle", $hP, "ptr", 0, "ulong_ptr", $groesse, "dword", 0x3000, "dword", 0x04)
	If @error Or Not $mem[0] Then
		DllCall("kernel32.dll", "bool", "CloseHandle", "handle", $hP)
		Return "kein Speicher in medoff.exe"
	EndIf
	$mem = $mem[0]
	DllCall("kernel32.dll", "bool", "WriteProcessMemory", "handle", $hP, "ptr", $mem, "struct*", $s, "ulong_ptr", $groesse, "ulong_ptr*", 0)
	MetVorn($hMO)
	DllCall("user32.dll", "lresult", "SendMessageTimeoutW", "hwnd", $ziel, "uint", 0x0233, "wparam", $mem, "lparam", 0, _
			"uint", 2, "uint", 3000, "dword_ptr*", 0)
	Local $hD = 0, $t = TimerInit()
	While TimerDiff($t) < 15000 And Not $hD
		Sleep(250)
		Local $l = WinList("[CLASS:#32770; TITLE:Externe Datei]")
		For $i = 1 To $l[0][0]
			If BitAND(WinGetState($l[$i][1]), 2) And Not DateiImportInListe($vorher, $l[$i][1]) Then $hD = $l[$i][1]
		Next
	WEnd
	Local $erg = "Fenster ""Externe Datei"" erschien nicht (WM_DROPFILES an " & _WinAPI_GetClassName($ziel) & ")"
	If $hD Then
		$erg = MODateiImportDialog($hD, $text, $kat)
		; MO liest die Datei vor dem Fenster, gibt den Handler aber erst danach frei
		WinWaitClose($hD, "", 10)
		Sleep(2000)
	EndIf
	DllCall("kernel32.dll", "bool", "VirtualFreeEx", "handle", $hP, "ptr", $mem, "ulong_ptr", 0, "dword", 0x8000)
	DllCall("kernel32.dll", "bool", "CloseHandle", "handle", $hP)
	Return $erg
EndFunc

Func DateiImportInListe($liste, $h)
	For $i = 1 To $liste[0][0]
		If $liste[$i][1] = $h Then Return True
	Next
	Return False
EndFunc

; 10.12.26: Datum des Briefs "TT.MM.JJ" aus dem Titel des offenen Brieffensters (Word/LibreOffice), sonst heute
Func BVBriefDatum($pid)
	Local $h = BriefWordFenster($pid)
	If $h Then
		Local $m = StringRegExp(WinGetTitle($h), "Arztbrief vom (\d{1,2}\.\d{1,2}\.\d{2})", 1)
		If Not @error Then Return $m[0]
	EndIf
	Return @MDAY & "." & @MON & "." & StringRight(@YEAR, 2)
EndFunc

; 10.12.26: Briefzeile vom Ende der Kartei aus markieren (Strg+Ende = leere Eingabezeile, dann 1 + Zahl der juengeren
; Eintraege hoch, s. BVBriefzeileWaehlen); "" oder der Grund
Func BVBriefzeileNeu($hMO, $pid)
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	Local $k = BVLtagDanach($pid, $gBVErgebnis.Item("Ltag"))
	If @error Then Return "medoff nicht lesbar"
	If $k > 5 Then Return $k & " Eintraege nach dem Brief, Briefzeile nicht gesucht"
	ControlFocus($hMO, "", $hGrid)
	Sleep(200)
	If ControlGetHandle($hMO, "", ControlGetFocus($hMO)) <> $hGrid Then Return "Karteikarte hat keinen Fokus"
	TasteEinspeisen(0x23, False, True) ; Strg+Ende
	Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
	For $i = 0 To $k
		If MOOffenePatId($hMO) <> $pid Then Return "nicht mehr Pat. " & $pid & " offen"
		TasteEinspeisen(0x26, False)
		Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
	Next
	Local $x, $y
	Local $f = HochladenStelle($hGrid, $x, $y)
	If $f <> "" Then Return "in der Briefzeile (Ende, " & ($k + 1) & " hoch): " & $f
	Return ""
EndFunc

; 10.12.26: bis $ms warten, bis der Pfeil der markierten Zeile schwarz ist (Eintrag in der ePA)
Func BVPfeilSchwarzWarten($hMO, $ms)
	Local $hGrid = KarteiListe($hMO), $t = TimerInit(), $x, $y
	If Not $hGrid Then Return False
	Do
		If HochladenStelle($hGrid, $x, $y) = "Schon in der ePA (Pfeil ist schwarz)" Then Return True
		Sleep(1000)
	Until TimerDiff($t) >= $ms
	Return False
EndFunc

; 10.12.26: Anwenderansicht ePA waehlen und den oberen Teil der Dokumentliste (Tfrm_epa_main, TmoStringGrid) mit der
; Texterkennung lesen; wiederholt bis [Briefversand] ePAListeWarten= (20000 ms), solange MO noch laedt ("kein Patient
; aktiv" kommt auch waehrend des Ladens). Rueckgabe der Text (Woerter mit Leerzeichen), bei Fehler @error und der Grund
Func BVePALesen($hMO)
	If Not Reiter("ePA") Then Return SetError(1, 0, "Anwenderansicht ePA nicht gewaehlt")
	Local $fehler = OcrBereit()
	If $fehler <> "" Then Return SetError(1, 0, "Texterkennung: " & $fehler)
	Local $bild = @TempDir & "\MOReiter-ePAListe.png", $t = TimerInit(), $text = ""
	Local $max = Int(Einst("Briefversand", "ePAListeWarten", "20000"))
	Sleep(2000)
	Do
		Local $hGrid = BVePAGrid($hMO)
		If $hGrid Then
			Local $g = WinGetPos($hGrid)
			If Not @error Then
				_ScreenCapture_Capture($bild, $g[0], $g[1], $g[0] + $g[2] - 1, $g[1] + (($g[3] < 160) ? $g[3] : 160) - 1, False)
				Local $roh = OcrLesen($bild)
				If Not @error Then
					$text = ""
					For $z In StringSplit(StringStripCR($roh), @LF, 2)
						Local $teile = StringSplit($z, ";", 2)
						If UBound($teile) >= 4 Then $text &= " " & $teile[3]
					Next
					$text = StringStripWS($text, 7)
					; fertig, wenn eine Meldung (ausser "kein Patient aktiv") oder die Spaltenkoepfe mit Eintraegen da sind
					If BVePAMeldung($text) <> "" And Not StringInStr($text, "kein Patient aktiv") Then ExitLoop
					If BVePABriefDa($text) Then ExitLoop
				EndIf
			EndIf
		EndIf
		Sleep(2000)
	Until TimerDiff($t) >= $max
	OcrBeenden()
	FileDelete($bild)
	If $text = "" Then Return SetError(1, 0, "nichts erkannt")
	Return $text
EndFunc

; 10.12.26: die Dokumentliste der Anwenderansicht ePA (erstes sichtbares TmoStringGrid in Tfrm_epa_main) oder 0
Func BVePAGrid($hMO)
	Local $l = _WinAPI_EnumChildWindows($hMO, False), $epa = 0
	If Not IsArray($l) Then Return 0
	For $i = 1 To $l[0][0]
		If $l[$i][1] = "Tfrm_epa_main" And BitAND(WinGetState($l[$i][0]), 2) Then $epa = $l[$i][0]
	Next
	If Not $epa Then Return 0
	Local $u = _WinAPI_EnumChildWindows($epa, False)
	If Not IsArray($u) Then Return 0
	For $i = 1 To $u[0][0]
		If $u[$i][1] = "TmoStringGrid" And BitAND(WinGetState($u[$i][0]), 2) Then Return $u[$i][0]
	Next
	Return 0
EndFunc

; 10.12.26: Kurztext zur Meldung von MO in der ePA-Ansicht nach [Briefversand] ePAMeldungen= ("Muster=Kurztext|...",
; Muster als Teil des erkannten Texts, gross/klein egal), "" wenn keine passt
Func BVePAMeldung($text)
	Local $liste = StringSplit(Einst("Briefversand", "ePAMeldungen", "nicht aktiv=ePA nicht aktiv|keine Berechtigung=kein Zugriff auf ePA|" & _
			"Versichertennummer=keine eGK-Vers'nr|kein Patient aktiv=kein Patient aktiv"), "|")
	For $i = 1 To $liste[0]
		Local $p = StringInStr($liste[$i], "=")
		If $p < 2 Then ContinueLoop
		If StringInStr($text, StringStripWS(StringLeft($liste[$i], $p - 1), 3)) Then Return StringStripWS(StringMid($liste[$i], $p + 1), 3)
	Next
	Return ""
EndFunc

; 11.12.26: Zahl der eArztbrief-Eintraege (Eintragsart 848) des Patienten vom selben Tag wie der juengste Eintrag, die
; vor dem jetzigen Brief ($gBVErgebnis("Ltag") = sein FSurogat) entstanden sind; -1, wenn medoff nicht lesbar
Func BVFruehereEArztbriefeHeute($pid)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return -1
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT COUNT(*) FROM ltag WHERE FPatnr=" & Int($pid) & " AND FEintragsart=848 AND FText LIKE 'eArztbrief%'" & _
			" AND FSurogat<" & Number($gBVErgebnis.Item("Ltag")) & " AND FDatum=(SELECT MAX(FDatum) FROM ltag WHERE FPatnr=" & Int($pid) & ")")
	Local $n = -1
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then $n = Number($rs.Fields(0).Value)
		$rs.Close
	EndIf
	$cn.Close
	Return $n
EndFunc

; 10.12.26: steht ein eArztbrief mit dem heutigen ePA-Datum in der erkannten Liste?
Func BVePABriefDa($text)
	Return StringInStr($text, "eArztbrief") > 0 And StringInStr($text, @MDAY & "." & @MON & "." & @YEAR) > 0
EndFunc

; 10.12.26: Karteieintrag "info" mit $text: in der Karteikarte [Briefversand] InfoTasten= (t, i) tippen, im Fenster
; "Info - ..." ([Briefversand] InfoTitel=) den Text einfuegen (ueber die Zwischenablage, danach wiederhergestellt) und mit
; F2 speichern und schliessen; geprueft wird in medoff, dass danach ein Eintrag mehr nach dem Brief steht. "" oder der Fehler
Func BVInfoEintrag($hMO, $pid, $text)
	If Not MetVorn($hMO) Or MOOffenePatId($hMO) <> $pid Then Return "MO nicht vorn oder anderer Patient"
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	Local $vor = BVLtagDanach($pid, $gBVErgebnis.Item("Ltag"))
	ControlFocus($hMO, "", $hGrid)
	Sleep(200)
	If ControlGetHandle($hMO, "", ControlGetFocus($hMO)) <> $hGrid Then Return "Karteikarte hat keinen Fokus"
	For $c In StringSplit(StringUpper(Einst("Briefversand", "InfoTasten", "ti")), "", 2)
		If Not StringRegExp($c, "^[A-Z0-9]$") Then ContinueLoop
		TasteEinspeisen(Asc($c), False)
		Sleep(150)
	Next
	Local $hEd = BriefEditorWarten($hMO, 0, 10000)
	If Not $hEd Then Return "Fenster Info ging nicht auf"
	Local $titel = Einst("Briefversand", "InfoTitel", "Info")
	If StringLeft(WinGetTitle($hEd), StringLen($titel)) <> $titel Then Return "statt Info ging ein anderes Fenster auf (" & _WinAPI_GetClassName($hEd) & ")"
	If Not MetVorn($hEd) Then Return "Fenster Info laesst sich nicht aktivieren"
	Local $hText = ControlGetHandle($hEd, "", "[CLASS:TWPRichText; INSTANCE:1]")
	If Not @error Then ControlFocus($hEd, "", $hText)
	Local $alt = ClipGet()
	ClipPut($text)
	Sleep(100)
	TasteEinspeisen(0x56, False, True) ; Strg+V
	Sleep(500)
	TasteEinspeisen(0x71, False) ; F2: speichern und schliessen
	; MO versteckt das Fenster beim Schliessen nur (es bleibt bestehen): auf "nicht mehr sichtbar" warten
	Local $tz = TimerInit(), $zu = False
	While TimerDiff($tz) < 10000
		If Not WinExists($hEd) Or Not BitAND(WinGetState($hEd), 2) Then
			$zu = True
			ExitLoop
		EndIf
		Sleep(200)
	WEnd
	ClipPut($alt)
	If Not $zu Then
		BVFoto("info")
		Return "Fenster Info nach F2 noch offen (Bildschirmfoto im Protokollordner)"
	EndIf
	Local $t = TimerInit(), $nach = $vor
	While TimerDiff($t) < 5000
		$nach = BVLtagDanach($pid, $gBVErgebnis.Item("Ltag"))
		If $nach > $vor Then ExitLoop
		Sleep(500)
	WEnd
	If $nach <= $vor Then Return "nach F2 kein neuer Eintrag in medoff"
	BriefLog("Auto: Karteieintrag info angelegt: " & $text)
	Return ""
EndFunc

; 8.12.26: vor dem Hochladen den Cursor wieder auf die Briefzeile setzen: MO legt beim Versand Eintraege an (z.B.
; Leistungsziffer, Eintragsart 12) und markiert sie; sie stehen in der Kartei unter dem Brief (neueste unten). Ihre Zahl
; $k steht in medoff (juenger als der Brief-Eintrag): $k Zeilen hoch; dort muss der hellblaue ePA-Pfeil stehen.
; "" = Briefzeile markiert, sonst der Grund
; 9.12.26: Patient oeffnen, Anwenderansicht Kartei, Filter "Alle Eintraege" ([Briefversand] Filter=, Nummer wie
; Strg+Alt+1 ...; 0 = keinen waehlen; unter einem anderen Filter, z.B. Medplan, waere die Briefzeile nicht zu sehen);
; "" oder der Fehler
Func BVPatientKartei($hMO, $pid)
	Local $fehler = MOPatientOeffnen($hMO, $pid)
	If $fehler <> "" Then Return "Patient nicht geoeffnet: " & $fehler
	If Not BVPatientWarten($hMO, $pid, 15000) Then
		; 12.12.26: eine offen gebliebene Patientenauswahl verdeckte sonst das Suchfeld fuer alle folgenden Briefe
		MOPatAuswahlSchliessen("nach Pat. " & $pid)
		Return "in MO ist nicht Pat. " & $pid & " offen, sondern " & MOOffenePatId($hMO)
	EndIf
	; 9.12.26: z.B. "Geburtstag !!!" kommt kurz nach dem Oeffnen und sperrt MO (Brief aus der Vorlage ging sonst nicht auf)
	MOHinweiseSchliessen("bei Pat. " & $pid, Int(Einst("Briefversand", "HinweisWarten", "2000")))
	If Not Reiter("Kartei") Then Return "Anwenderansicht Kartei nicht gewaehlt"
	Sleep(Int(Einst("Briefversand", "KarteiWarten", "1500")))
	Local $filter = Int(Einst("Briefversand", "Filter", "1"))
	If $filter > 0 Then
		If Not FilterWahl($filter - 1) Then Return "Filter " & $filter & " der Kartei nicht gewaehlt: " & $gMeldung
		Sleep(Int(Einst("Filter", "Warten", $defFilterWarten)) + 500)
	EndIf
	MOHinweiseSchliessen("bei Pat. " & $pid)
	Return ""
EndFunc

; 9.12.26: Enter in der Karteikarte (markierte Briefzeile) und auf den Briefversand warten ([Briefversand]
; FensterWarten=, 60 s); kommt stattdessen "Datenbank Fehler", wird die Meldung geschlossen und $dbf = True.
; Liefert das Fenster, 0 (nicht aufgegangen) oder -1 (Enter nicht moeglich, Grund in $gMeldung)
Func BVEnterBriefversand($hMO, $pid, ByRef $dbf)
	$dbf = False
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return BVMeldung("Karteikarte nicht gefunden")
	ControlFocus($hMO, "", $hGrid)
	Sleep(200)
	If MOOffenePatId($hMO) <> $pid Then Return BVMeldung("vor Enter ist nicht mehr Pat. " & $pid & " offen")
	If ControlGetHandle($hMO, "", ControlGetFocus($hMO)) <> $hGrid Then Return BVMeldung("Karteikarte hat keinen Fokus")
	TasteEinspeisen(0x0D, False)
	Local $t = TimerInit(), $max = Int(Einst("Briefversand", "FensterWarten", "60")) * 1000
	While TimerDiff($t) < $max
		If WinExists($BriefTitel) Then Return WinGetHandle($BriefTitel)
		If MODBFehlerSchliessen("statt Briefversand") Then
			$dbf = True
			Return 0
		EndIf
		Sleep(500)
	WEnd
	Return 0
EndFunc

Func BVMeldung($txt)
	$gMeldung = $txt
	Return -1
EndFunc

Func BVBriefzeileWaehlen($hMO, $pid)
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	Local $k = BVLtagDanach($pid, $gBVErgebnis.Item("Ltag"))
	If @error Then Return "medoff nicht lesbar"
	If $k > 5 Then Return $k & " Eintraege nach dem Brief, Briefzeile nicht gesucht"
	If $k > 0 Then
		ControlFocus($hMO, "", $hGrid)
		Sleep(200)
		For $i = 1 To $k
			If MOOffenePatId($hMO) <> $pid Then Return "nicht mehr Pat. " & $pid & " offen"
			If ControlGetHandle($hMO, "", ControlGetFocus($hMO)) <> $hGrid Then Return "Karteikarte hat keinen Fokus"
			TasteEinspeisen(0x26, False)
			Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
		Next
		BriefLog("Auto: " & $k & " Zeile(n) hoch zur Briefzeile")
	EndIf
	Local $x, $y
	Local $f = HochladenStelle($hGrid, $x, $y)
	If $f <> "" Then
		BVFoto("briefzeile")
		Return "in der Briefzeile (" & $k & " hoch): " & $f
	EndIf
	Return ""
EndFunc

; 16.12.26: fuer "Briefversand ... ltag=<n>": darf die Briefzeile $lt fortgesetzt werden? Laut medoff (nur lesend): sie
; gehoert zu $pid, hat die Eintragsart [Briefversand] Eintragsart= (848), keinen KIM-Versand (gar kein d2dmail-Eintrag,
; auch kein gescheiterter oder wartender) und ist noch der neueste Karteieintrag des Patienten (nur dann markieren
; Strg+Ende und einmal hoch genau sie, wie nach dem Neustart von MO). $neu bekommt [1][2] = Zeile, Text (fuer den
; Betreff-Vergleich in BVBriefversandFertig). "" oder der Grund
Func BVFortsetzenPruefen($pid, $lt, ByRef $neu)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return "medoff nicht erreichbar"
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT l.FPatnr, l.FEintragsart, CONVERT(l.FText USING utf8mb4)," & _
			" (SELECT COUNT(*) FROM d2dmail d WHERE d.FReferenznr=l.FSurogat)," & _
			" (SELECT COUNT(*) FROM ltag o WHERE o.FPatnr=l.FPatnr AND o.FSurogat>l.FSurogat)" & _
			" FROM ltag l WHERE l.FSurogat=" & Number($lt))
	If $gComFehler <> "" Or Not IsObj($rs) Then
		$cn.Close
		Return "medoff-Abfrage fehlgeschlagen"
	EndIf
	If $rs.EOF Then
		$rs.Close
		$cn.Close
		Return "Karteizeile " & $lt & " gibt es nicht (geloescht?)"
	EndIf
	Local $p = Int($rs.Fields(0).Value), $art = Int($rs.Fields(1).Value), $txt = String($rs.Fields(2).Value)
	Local $mail = Int($rs.Fields(3).Value), $spaeter = Int($rs.Fields(4).Value)
	$rs.Close
	$cn.Close
	If $p <> Int($pid) Then Return "Karteizeile " & $lt & " gehoert nicht zu Pat. " & $pid
	If $art <> Int(Einst("Briefversand", "Eintragsart", "848")) Then Return "Karteizeile " & $lt & " ist kein Brief (Eintragsart " & $art & ")"
	If $mail > 0 Then Return "zur Karteizeile " & $lt & " gibt es schon einen KIM-Versand (d2dmail), nicht noch einmal"
	If $spaeter > 0 Then Return $spaeter & " neuere Karteieintraege nach der Briefzeile " & $lt
	Local $erg[1][2] = [[Number($lt), $txt]]
	$neu = $erg
	Return ""
EndFunc

; 16.12.26: in der Karteikarte den neuesten Eintrag markieren (Strg+Ende landet in der leeren Eingabezeile, dann einmal
; hoch), wie nach dem Neustart von MO in BriefversandAblauf; "" oder der Grund
Func BVNeuesteZeileMarkieren($hMO, $pid)
	Local $hGrid = KarteiListe($hMO)
	If Not $hGrid Then Return "Karteikarte nicht gefunden"
	ControlFocus($hMO, "", $hGrid)
	Sleep(200)
	If MOOffenePatId($hMO) <> $pid Then Return "nicht mehr Pat. " & $pid & " offen"
	If ControlGetHandle($hMO, "", ControlGetFocus($hMO)) <> $hGrid Then Return "Karteikarte hat keinen Fokus"
	TasteEinspeisen(0x23, False, True)
	Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
	TasteEinspeisen(0x26, False)
	Sleep(Int(Einst("Briefversand", "ZeileWarten", "400")))
	Return ""
EndFunc

; 16.12.26: offene Briefversand-Fenster von MO (TClientWindowForm "MEDICAL OFFICE - Briefversand") mit "Abbrechen"
; schliessen; es wird nichts verschickt, der Brief bleibt in der Kartei. Anlass 16.12.26: nach Code 20 ("nach dem
; Versenden noch offen", ein Fremddialog war dazwischengekommen) blieb das Fenster stehen; es gehoert der Zentrale,
; liegt deshalb immer ueber ihr und verdeckte das Suchfeld: alle folgenden Briefe scheiterten mit Code 10.
; Steht davor noch eine bekannte MO-Meldung, wird sie zuerst geschlossen. Anzahl der geschlossenen
Func BVBriefversandSchliessen($wo)
	Local $l = WinList($BriefTitel), $n = 0
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If _WinAPI_GetClassName($h) <> "TClientWindowForm" Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
		MOHinweiseSchliessen($wo)
		ControlClick($h, "", "[CLASS:TmoButtonFlat; TEXT:Abbrechen]")
		If WinWaitClose($h, "", 5) Then
			BriefLog("Auto: offenes Briefversand-Fenster " & $wo & " abgebrochen (nichts verschickt)")
			$n += 1
		Else
			BVFoto("briefversandoffen")
			BriefLog("Auto: offenes Briefversand-Fenster " & $wo & " laesst sich nicht abbrechen (Bildschirmfoto)")
		EndIf
	Next
	Return $n
EndFunc

; 16.12.26: das Fenster, das am Punkt $x, $y (Mitte des MO-Suchfelds) liegt: "Prozess/Klasse" (ohne Titel, der kann
; einen Patienten nennen); mit $weg wird es weggeraeumt: Briefversand-Fenster abbrechen, Patientenauswahl schliessen,
; sonst verkleinern (WM_SYSCOMMAND SC_MINIMIZE, dann ShowWindow) und, wenn es dann noch da liegt (Menues wie das
; Startmenue), Esc. Die Zentrale selbst wird nie angefasst. Anlass 16.12.26: stundenlang Code 10, weil der maximierte
; Terminplaner (motermin.exe) eines nicht mehr laufenden MO, danach ein offenes Briefversand-Fenster ueber dem Suchfeld
; lagen; ausserdem stand das Startmenue (Open-Shell) offen. Aufruf in: MOSuchfeldFokus (nur mit $gAuto)
Func MOVerdeckerWeg($hMO, $x, $y, $weg)
	Local $tP = DllStructCreate($tagPOINT)
	DllStructSetData($tP, "X", $x)
	DllStructSetData($tP, "Y", $y)
	Local $h = _WinAPI_WindowFromPoint($tP)
	If Not $h Then Return "kein Fenster"
	Local $root = _WinAPI_GetAncestor($h, 2) ; GA_ROOT
	Local $wer = _WinAPI_GetProcessName(WinGetProcess($root)) & "/" & _WinAPI_GetClassName($root)
	; 20.12.26: ist die Zentrale gesperrt (modaler Dialog, z.B. Quartalsinfo), liefert WindowFromPoint die Zentrale statt
	; des Suchfelds; dann den sperrenden Dialog nennen und mit $weg bekannte schliessen (MOSperrDialogeSchliessen)
	If $root = $hMO And Not MOFensterFrei($hMO) Then
		If $weg And MOSperrDialogeSchliessen("ueber der Zentrale") Then Return "Zentrale gesperrt, Dialog geschlossen"
		Return "Zentrale gesperrt durch " & MOSperrer($hMO)
	EndIf
	If Not $weg Or $root = $hMO Then Return $wer
	If $wer = "medoff.exe/TClientWindowForm" And StringLeft(WinGetTitle($root), StringLen($BriefTitel)) = $BriefTitel Then
		BVBriefversandSchliessen("ueber dem Suchfeld")
	ElseIf StringInStr($wer, "/TPatauswahlForm") Then
		MOPatAuswahlSchliessen("ueber dem Suchfeld")
	Else
		_WinAPI_PostMessage($root, 0x112, 0xF020, 0) ; WM_SYSCOMMAND, SC_MINIMIZE
		Sleep(500)
		If _WinAPI_GetAncestor(_WinAPI_WindowFromPoint($tP), 2) = $root Then
			WinSetState($root, "", @SW_MINIMIZE)
			Sleep(300)
		EndIf
		If _WinAPI_GetAncestor(_WinAPI_WindowFromPoint($tP), 2) = $root Then
			_WinAPI_PostMessage($root, 0x100, 0x1B, 0) ; WM_KEYDOWN Esc
			_WinAPI_PostMessage($root, 0x101, 0x1B, 0xC0000001) ; WM_KEYUP
			Sleep(300)
		EndIf
	EndIf
	BriefLog("Auto: ueber dem MO-Suchfeld lag " & $wer & ", weggeraeumt")
	Return $wer
EndFunc

; 20.12.26: Dialoge von medoff.exe, die die Zentrale sperren, ohne ueber dem Suchfeld zu liegen, schliessen (WM_CLOSE,
; sonst Esc). Fensterklassen aus [MOStart] SperrDialoge= (mehrere mit |, Vorgabe "TfrmQuartalsinfo"). Anlass 19./20.12.26:
; nach einem Neustart von MO stand die "Quartalsinfo" offen, die Zentrale war gesperrt und alle Briefe scheiterten mit
; Code 10; MOVerdeckerWeg fasst die Zentrale nicht an. Fuer Automatik und Bedienung von Hand (nur Info-Dialoge eintragen).
; Aufruf in: MOHinweiseSchliessen, MOSuchfeldFokus, MOVerdeckerWeg, MOBereit. Anzahl der geschlossenen
Func MOSperrDialogeSchliessen($wo)
	Local $kl = StringSplit(Einst("MOStart", "SperrDialoge", "TfrmQuartalsinfo"), "|"), $n = 0
	For $j = 1 To $kl[0]
		Local $k = StringStripWS($kl[$j], 3)
		If $k = "" Then ContinueLoop
		Local $l = WinList("[CLASS:" & $k & "]")
		For $i = 1 To $l[0][0]
			Local $h = $l[$i][1]
			If Not BitAND(WinGetState($h), 2) Then ContinueLoop
			If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
			WinClose($h)
			If Not WinWaitClose($h, "", 3) Then
				ControlSend($h, "", "", "{ESC}")
				WinWaitClose($h, "", 2)
			EndIf
			If WinExists($h) And BitAND(WinGetState($h), 2) Then
				MOStartLog("MO-Dialog " & $k & " " & $wo & " liess sich nicht schliessen")
			Else
				MOStartLog("MO-Dialog " & $k & " " & $wo & " geschlossen")
				$n += 1
			EndIf
		Next
	Next
	Return $n
EndFunc

; 20.12.26: False, wenn das Fenster gesperrt ist (EnableWindow False, z.B. hinter einem modalen Dialog)
Func MOFensterFrei($h)
	Local $r = DllCall("user32.dll", "bool", "IsWindowEnabled", "hwnd", $h)
	Return @error Or $r[0] <> 0
EndFunc

; 20.12.26: sichtbare, nicht gesperrte Fenster von medoff.exe, deren Besitzer die Zentrale ist, als "Klasse, Klasse"
; (ohne Titel, der kann einen Patienten nennen); fuer die Meldung bei Code 10
Func MOSperrer($hMO)
	Local $l = WinList(), $s = ""
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If $h = $hMO Or Not BitAND(WinGetState($h), 2) Or Not MOFensterFrei($h) Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
		Local $r = DllCall("user32.dll", "hwnd", "GetWindow", "hwnd", $h, "uint", 4) ; GW_OWNER
		If @error Or $r[0] <> $hMO Then ContinueLoop
		$s &= ($s = "" ? "" : ", ") & _WinAPI_GetClassName($h)
	Next
	Return $s = "" ? "unbekannt" : $s
EndFunc

; 16.12.26: Terminplaner (motermin.exe "show <PID von medoff.exe>") beenden, deren MO nicht mehr laeuft: er bleibt nach
; einem Neustart von MO maximiert stehen und lag am 16.12.26 ueber dem Suchfeld der Zentrale. Anzahl der beendeten
Func MOTerminplanerWaisen()
	Local $wmi = ObjGet("winmgmts:\\.\root\cimv2")
	If Not IsObj($wmi) Then Return 0
	Local $n = 0, $l = $wmi.ExecQuery("SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name='motermin.exe'")
	For $p In $l
		Local $m = StringRegExp(String($p.CommandLine), "(?i)\bshow\s+(\d+)", 1)
		If @error Then ContinueLoop
		If _WinAPI_GetProcessName(Int($m[0])) = "medoff.exe" Then ContinueLoop
		ProcessClose($p.ProcessId)
		MOStartLog("verwaisten Terminplaner beendet (motermin.exe " & $p.ProcessId & ", sein MO " & $m[0] & " laeuft nicht mehr)")
		$n += 1
	Next
	Return $n
EndFunc

; 9.12.26: sichtbares Briefversand-Fenster (TClientWindowForm mit Betreff-Feld) oder 0
Func BVBriefversandFenster()
	Local $l = WinList($BriefTitel)
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If Not BitAND(WinGetState($h), 2) Or _WinAPI_GetClassName($h) <> "TClientWindowForm" Then ContinueLoop
		; ohne Empfaenger fehlt das Betreff-Feld, daher am Formular und am Knopf erkennen
		If ControlGetHandle($h, "", "[CLASS:TFrmBriefVersand]") = "" Then ContinueLoop
		If ControlGetHandle($h, "", "[CLASS:TmoButtonFlat; TEXT:Versenden/Drucken]") <> "" Then Return $h
	Next
	Return 0
EndFunc

; 9.12.26: sichtbare Fenster von medoff.exe ausser der Zentrale protokollieren (Klasse, Knopfbeschriftungen; nur ins
; lokale Protokoll), fotografieren und schliessen (WinClose, sonst Esc); liefert die Klassen fuer die Meldung
Func BVFremdeFensterSchliessen()
	Local $hMO = WinGetHandle($MOFenster), $l = WinList(), $klassen = ""
	BVFoto("fremdesfenster")
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If $h = $hMO Or Not BitAND(WinGetState($h), 2) Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
		If _WinAPI_GetClassName($h) = "OWL_Window" Then ContinueLoop
		Local $kl = _WinAPI_GetClassName($h), $knoepfe = ""
		Local $k = _WinAPI_EnumChildWindows($h, True)
		If Not @error Then
			For $j = 1 To $k[0][0]
				If StringRegExp($k[$j][1], "(?i)button|btn") Then $knoepfe &= "[" & _WinAPI_GetWindowText($k[$j][0]) & "]"
			Next
		EndIf
		BriefLog("Auto: fremdes Fenster " & $kl & " '" & WinGetTitle($h) & "' Knoepfe " & $knoepfe)
		$klassen &= ($klassen = "" ? "" : ", ") & $kl
		WinClose($h)
		If Not WinWaitClose($h, "", 3) Then
			If MetVorn($h) Then TasteEinspeisen(0x1B, False)
			WinWaitClose($h, "", 3)
		EndIf
		If WinExists($h) And BitAND(WinGetState($h), 2) Then $klassen &= " (noch offen)"
	Next
	Return $klassen
EndFunc

; Zahl der ltag-Eintraege des Patienten, die juenger als $ltag sind (alle Eintragsarten); @error bei Fehler
Func BVLtagDanach($pid, $ltag)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return SetError(1, 0, 0)
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT COUNT(*) FROM ltag WHERE FPatnr=" & Int($pid) & " AND FSurogat>" & Number($ltag))
	Local $n = -1
	If $gComFehler = "" And IsObj($rs) Then
		If Not $rs.EOF Then $n = Number($rs.Fields(0).Value)
		$rs.Close
	EndIf
	$cn.Close
	If $n < 0 Then Return SetError(1, 0, 0)
	Return $n
EndFunc

; im offenen Briefversand $hBV: Patient und Betreff pruefen, doppelte Empfaenger abhaken, Kaestchen setzen;
; "" = bereit zum Versenden, "probe" = Probe fertig, sonst der Grund, warum nicht versandt wird
Func BVBriefversandFertig($hMO, $hBV, $pid, $ltagText, $probe)
	If MOOffenePatId($hMO) <> $pid Then Return "im Briefversand ist nicht mehr Pat. " & $pid & " offen"
	Local $lv = ControlGetHandle($hBV, "", Einst("Briefversand", "Empfaengerliste", "[CLASS:TListView; INSTANCE:1]"))
	If @error Then Return "Empfaengerliste nicht gefunden"
	; 9.12.26: ohne Empfaenger zeigt MO kein Betreff-Feld (und die Liste ist leer): wie ohne KIM-Empfaenger
	Local $hBetreff = BriefControl($hBV, "Betreff")
	If Not $hBetreff Then
		If _GUICtrlListView_GetItemCount($lv) = 0 Then
			$gBVErgebnis.Item("Empfaenger") = ""
			Return "keinKIM"
		EndIf
		Return "Betreff-Feld nicht gefunden"
	EndIf
	Local $betreff = ControlGetText($hBV, "", $hBetreff)
	If StringStripWS($betreff, 3) <> StringStripWS($ltagText, 3) Then Return "Betreff '" & $betreff & "' passt nicht zum neuen Brief-Eintrag '" & $ltagText & "'"
	MetVorn($hBV)
	Local $n = _GUICtrlListView_GetItemCount($lv), $gesehen = ObjCreate("Scripting.Dictionary"), $liste = "", $ab = "", $ohne = "", $abgew = ""
	For $i = 0 To $n - 1
		Local $name = StringStripWS(_GUICtrlListView_GetItemText($lv, $i, 0), 7)
		Local $weg = _GUICtrlListView_GetItemText($lv, $i, 1)
		If Not _GUICtrlListView_GetItemChecked($lv, $i) Then ContinueLoop
		; 22.12.26: bei der Brieferstellung abgewaehlt (ohne=)
		If BVAbgewaehlt($name) Then
			If Not BVHakenUm($lv, $i) Then Return "Empfaenger " & ($i + 1) & " (abgewaehlt) laesst sich nicht abhaken"
			$abgew &= (($abgew = "") ? "" : "; ") & $name & " (" & $weg & ")"
			ContinueLoop
		EndIf
		Local $schl = StringLower($name)
		If $gesehen.Exists($schl) Then
			If Not BVHakenUm($lv, $i) Then Return "Empfaenger " & ($i + 1) & " (doppelt) laesst sich nicht abhaken"
			$ab &= (($ab = "") ? "" : "; ") & $name & " (" & $weg & ")"
			ContinueLoop
		EndIf
		; 8.12.26: nur per KIM (Versandweg eArztbrief); Fax/Druck uebernimmt das aufrufende Skript (z.B. ueber autofax)
		If Not StringRegExp($weg, "(?i)" & Einst("Briefversand", "KIMWeg", "eArztbrief|KIM")) Then
			If Not BVHakenUm($lv, $i) Then Return "Empfaenger " & ($i + 1) & " (ohne KIM) laesst sich nicht abhaken"
			$ohne &= (($ohne = "") ? "" : "; ") & $name & " (" & $weg & ")"
			ContinueLoop
		EndIf
		$gesehen.Item($schl) = 1
		$liste &= (($liste = "") ? "" : "; ") & $name & " (" & $weg & ")"
	Next
	$gBVErgebnis.Item("Empfaenger") = $liste
	$gBVErgebnis.Item("Abgehakt") = $ab
	$gBVErgebnis.Item("Abgewaehlt") = $abgew
	$gBVErgebnis.Item("OhneKIM") = $ohne
	If $gesehen.Count = 0 Then Return "keinKIM"
	; Kaestchen: Empfangsbestaetigung an, Signieren aus
	If Not BVKaestchen($hBV, "Empfangsbest" & ChrW(228) & "tigung anfordern", True) Then Return "Empfangsbestaetigung laesst sich nicht anhaken"
	If Not BVKaestchen($hBV, "eArztbrief signieren mit eHBA", False) Then Return "Signieren laesst sich nicht abschalten"
	; 30.12.26: Laborbefunde anhaengen
	If $gBVAnhang <> "" Then
		Local $anh = BVAnhaengen($hBV)
		If $anh <> "" Then Return $anh
	EndIf
	If MOOffenePatId($hMO) <> $pid Then Return "im Briefversand ist nicht mehr Pat. " & $pid & " offen"
	If $probe Then
		BVFoto("probe")
		Return "probe"
	EndIf
	Return ""
EndFunc

; 30.12.26: die Dateien aus anhang= (gBVAnhang) einzeln anhaengen: Klick auf "Ordner", im Windows-Dialog von medoff.exe
; (#32770 mit Dateinamenfeld) den ganzen Pfad eintragen, Enter-Knopf; "" oder der Grund, warum es nicht ging
Func BVAnhaengen($hBV)
	Local $n = 0, $vorher = BVAnhangZahl($hBV)
	For $datei In StringSplit($gBVAnhang, "|", 2)
		If $datei = "" Then ContinueLoop
		$n += 1
		If Not FileExists($datei) Then Return "Anhang " & $n & " nicht gefunden"
		If Not MetVorn($hBV) Then Return "Anhang " & $n & ": Briefversand nicht vorn"
		Local $x, $y
		If Not BriefZiel($hBV, "Ordner", $x, $y) Then Return "Knopf Ordner nicht gefunden"
		BVKlick($x, $y)
		Local $hD = BVDateiDialog($hBV, 10000)
		If Not $hD Then
			BVFoto("anhang")
			Return "Anhang " & $n & ": Dateiauswahl ging nicht auf"
		EndIf
		ControlSetText($hD, "", "[CLASS:Edit; INSTANCE:1]", $datei)
		Sleep(300)
		If ControlGetText($hD, "", "[CLASS:Edit; INSTANCE:1]") <> $datei Then
			WinClose($hD)
			Return "Anhang " & $n & ": Pfad liess sich nicht eintragen"
		EndIf
		; Knopf mit der Nummer 1 (IDOK) = "Oeffnen"
		ControlClick($hD, "", "[CLASS:Button; ID:1]")
		If Not WinWaitClose($hD, "", 15) Then
			BVFoto("anhang")
			; womoeglich eine Rueckfrage des Dialogs ("Datei nicht gefunden"): beide schliessen
			Local $hM = _WinAPI_GetLastActivePopup($hD)
			If $hM And $hM <> $hD Then WinClose($hM)
			WinClose($hD)
			Return "Anhang " & $n & ": Dateiauswahl blieb offen"
		EndIf
		Sleep(Int(Einst("Briefversand", "NachAnhang", "1500")))
		If Not WinExists($hBV) Then Return "nach Anhang " & $n & " ist der Briefversand zu"
	Next
	MetVorn($hBV)
	; steht wirklich jede Datei in der Anhangliste (und sonst nichts Neues)?
	Local $nachher = BVAnhangZahl($hBV)
	BriefLog("Auto: " & $n & " Anhaenge gewaehlt, Anhangliste vorher " & $vorher & ", nachher " & $nachher)
	If $vorher < 0 Or $nachher <> $vorher + $n Then
		BVFoto("anhang")
		Return "Anhangliste zeigt " & $nachher & " statt " & ($vorher + $n) & " Anhaenge"
	EndIf
	$gBVErgebnis.Item("Anhaenge") = $n
	Return ""
EndFunc

; Dateiauswahl von medoff.exe (#32770 mit Dateinamenfeld, nicht irgendeine Meldung) oder 0 nach $ms
Func BVDateiDialog($hBV, $ms)
	Local $t = TimerInit(), $pid = WinGetProcess($hBV)
	Do
		Local $l = WinList("[CLASS:#32770]")
		For $i = 1 To $l[0][0]
			If Not BitAND(WinGetState($l[$i][1]), 2) Or WinGetProcess($l[$i][1]) <> $pid Then ContinueLoop
			If ControlGetHandle($l[$i][1], "", "[CLASS:Edit; INSTANCE:1]") = "" Then ContinueLoop
			If ControlGetHandle($l[$i][1], "", "[CLASS:Button; ID:1]") <> "" Then Return $l[$i][1]
		Next
		Sleep(200)
	Until TimerDiff($t) > $ms
	Return 0
EndFunc

; Zahl der Eintraege in der Anhangliste (ListView rechts unter dem Knopf "Ordner", nicht die Empfaengerliste links); -1 = nicht gefunden
Func BVAnhangZahl($hBV)
	Local $h = TextControl($hBV, "Ordner"), $l = _WinAPI_EnumChildWindows($hBV)
	If Not $h Or Not IsArray($l) Then Return -1
	Local $po = WinGetPos($h)
	For $i = 1 To $l[0][0]
		If Not StringInStr($l[$i][1], "ListView") Then ContinueLoop
		Local $p = WinGetPos($l[$i][0])
		If @error Or $p[1] < $po[1] Or $p[0] + $p[2] < $po[0] + $po[2] Then ContinueLoop
		Return _GUICtrlListView_GetItemCount($l[$i][0])
	Next
	Return -1
EndFunc

; 22.12.26: gehoert die Empfaengerzeile $name ("[Praxis ]Dr. med. Vorname Nachname, Strasse, PLZ Ort") zu einem der Aerzte aus
; ohne= (gBVOhne)? Der Name muss unmittelbar vor der Anschrift stehen: im Praxisnamen davor kann auch ein Kollege genannt sein
Func BVAbgewaehlt($name)
	If $gBVOhne = "" Then Return False
	For $arzt In StringSplit($gBVOhne, "|", 2)
		$arzt = StringStripWS($arzt, 7)
		If $arzt = "" Then ContinueLoop
		If StringRegExp($name, "(?i)(?:^|[\s.,])\Q" & $arzt & "\E\s*,\s*(?:[^,]*,\s*)?\d{5}\b") Then Return True
	Next
	Return False
EndFunc

; schaltet das Haekchen der Zeile $i per Mausklick auf das Kaestchen um (wie ein Mensch, damit MO es mitbekommt)
; und prueft das Ergebnis
Func BVHakenUm($lv, $i)
	Local $vorher = _GUICtrlListView_GetItemChecked($lv, $i)
	_GUICtrlListView_EnsureVisible($lv, $i)
	Local $r = _GUICtrlListView_GetItemRect($lv, $i, 0)
	Local $y = Int(($r[1] + $r[3]) / 2), $x = -1
	For $dx = 0 To 40
		Local $ht = _GUICtrlListView_HitTest($lv, $r[0] + $dx, $y)
		If $ht[0] = $i And $ht[4] Then
			$x = $r[0] + $dx + 4
			ExitLoop
		EndIf
	Next
	If $x < 0 Then Return False
	Local $p = DllStructCreate("long x;long y")
	DllStructSetData($p, "x", $x)
	DllStructSetData($p, "y", $y)
	_WinAPI_ClientToScreen($lv, $p)
	BVKlick(DllStructGetData($p, "x"), DllStructGetData($p, "y"))
	Sleep(400)
	Return _GUICtrlListView_GetItemChecked($lv, $i) <> $vorher
EndFunc

; Kaestchen (TmoCheckBox, meldet seinen Zustand nicht) nach Farbe: angehakt ist es blau gefuellt, sonst hellgrau
; (je nach Darstellung auch weiss mit dunklem Haken; geprueft wird nur das Innere, nicht der dunkle Rand)
Func BVKaestchen($hBV, $text, $soll)
	Local $h = TextControl($hBV, $text)
	If Not $h Then Return False
	For $versuch = 1 To 2
		If Not BVKaestchenSichtbar($hBV, $h) Then Return False
		If BVKaestchenAn($h) = $soll Then Return True
		Local $p = WinGetPos($h)
		BVKlick($p[0] + 7, $p[1] + Int($p[3] / 2))
		Sleep(400)
	Next
	Return BVKaestchenAn($h) = $soll
EndFunc

; 9.12.26: liegt an der Klickstelle des Kaestchens $h wirklich das Kaestchen (nicht ein anderes Fenster darueber)?
; sonst Briefversand $hBV nach vorn holen und nochmal sehen
Func BVKaestchenSichtbar($hBV, $h)
	Local $p = WinGetPos($h)
	If @error Then Return False
	Local $pt = DllStructCreate("int X;int Y")
	$pt.X = $p[0] + 7
	$pt.Y = $p[1] + Int($p[3] / 2)
	For $i = 1 To 2
		If _WinAPI_WindowFromPoint($pt) = $h Then Return True
		MetVorn($hBV)
		Sleep(500)
	Next
	BriefLog("Auto: Kaestchen verdeckt von " & _WinAPI_GetClassName(_WinAPI_WindowFromPoint($pt)))
	Return False
EndFunc

Func BVKaestchenAn($h)
	Local $p = WinGetPos($h)
	If @error Then Return False
	Opt("PixelCoordMode", 1)
	Local $blau = 0
	; 9.12.26: jeden Punkt des Inneren (9x9), der duenne Haken der klassischen Darstellung traf im 2er-Raster nur 3 Punkte
	For $dx = 3 To 11
		For $dy = -4 To 4
			Local $c = PixelGetColor($p[0] + $dx, $p[1] + Int($p[3] / 2) + $dy)
			Local $r = BitShift($c, 16), $g = BitAND(BitShift($c, 8), 0xFF), $b = BitAND($c, 0xFF)
			; 9.12.26: blau gefuellt (szn4) oder dunkler Haken im weissen Kaestchen (wser, klassische Darstellung)
			If $b - $r > 40 Or ($r < 130 And $g < 130 And $b < 130) Then $blau += 1
		Next
	Next
	; 9.12.26: Bildpunkte der Kaestchen nur noch auf Wunsch protokollieren ([Briefversand] KaestchenProtokoll=1)
	If Einst("Briefversand", "KaestchenProtokoll", "0") = "1" Then
		Local $s = ""
		For $dx = 0 To 14 Step 2
			$s &= Hex(PixelGetColor($p[0] + $dx, $p[1] + Int($p[3] / 2)), 6) & " "
		Next
		BriefLog("Auto: Kaestchen " & $p[0] & "," & $p[1] & " Treffer " & $blau & " Mitte: " & $s)
	EndIf
	Return $blau >= 8
EndFunc

; Mausklick an Bildschirmpunkt, die Maus kommt zurueck
Func BVKlick($x, $y)
	Opt("MouseCoordMode", 1)
	Local $alt = MouseGetPos()
	MouseClick("left", $x, $y, 1, 0)
	MouseMove($alt[0], $alt[1], 0)
EndFunc

; Bildschirmfoto des vorderen Fensters nach [Briefversand] Fotos= (Vorgabe %APPDATA%\MOReiter\Briefversand), zur Fehlersuche
Func BVFoto($was)
	Local $ordner = Einst("Briefversand", "Fotos", @AppDataDir & "\MOReiter\Briefversand")
	If $ordner = "" Then Return
	DirCreate($ordner)
	Local $h = _WinAPI_GetForegroundWindow(), $p = WinGetPos($h)
	If @error Then Return
	Local $d = $ordner & "\" & @YEAR & @MON & @MDAY & "_" & @HOUR & @MIN & @SEC & "_" & $was & ".png"
	_ScreenCapture_Capture($d, $p[0], $p[1], $p[0] + $p[2] - 1, $p[1] + $p[3] - 1, False)
	$gBVErgebnis.Item("Foto") = $d
EndFunc

; wartet, bis in MO $pid offen ist
Func BVPatientWarten($hMO, $pid, $ms)
	Local $t = TimerInit()
	While TimerDiff($t) < $ms
		If MOOffenePatId($hMO) = $pid Then Return True
		Sleep(250)
	WEnd
	Return False
EndFunc

; Anzahl offener Word-/LibreOffice-Fenster mit einem Arztbrief zu $pid im Titel
Func BriefFensterZahl($pid)
	Local $l = WinList("[REGEXPCLASS:^(OpusApp|SALFRAME)$]"), $n = 0
	For $i = 1 To $l[0][0]
		If BitAND(WinGetState($l[$i][1]), 2) And StringRegExp($l[$i][0], "PID " & $pid & ", Arztbrief vom \d") Then $n += 1
	Next
	Return $n
EndFunc

; Brief-Eintraege (ltag, FEintragsart $art) von $pid mit FSurogat > $ab, neueste zuerst: [n][2] = FSurogat, FText;
; bei Fehler @error und der Fehlertext
Func BVLtagBriefe($pid, $ab, $art)
	Local $cn = DBVerbinden("medoff")
	If @error Then Return SetError(1, 0, $cn)
	$gComFehler = ""
	Local $rs = $cn.Execute("SELECT FSurogat, CONVERT(FText USING utf8mb4) FROM ltag WHERE FPatnr=" & Int($pid) & _
			" AND FEintragsart=" & Int($art) & " AND FSurogat>" & Number($ab) & " ORDER BY FSurogat DESC LIMIT " & (($ab = 0) ? 1 : 20))
	If $gComFehler <> "" Or Not IsObj($rs) Then
		Local $f = $gComFehler
		$cn.Close
		Return SetError(1, 0, "Abfrage fehlgeschlagen: " & $f)
	EndIf
	Local $erg[0][2]
	While Not $rs.EOF
		Local $n = UBound($erg)
		ReDim $erg[$n + 1][2]
		$erg[$n][0] = Number($rs.Fields(0).Value)
		$erg[$n][1] = String($rs.Fields(1).Value)
		$rs.MoveNext
	WEnd
	$rs.Close
	$cn.Close
	Return $erg
EndFunc

; 8.12.26 (aus Dateilesen\DokimpKurz.au3, 9.11.26): ruft in Medical Office den Patienten $pid ueber das Suchfeld oben in
; der Kopfleiste auf ("Suche nach Patientenname, Geburtsdatum oder ID", Klasse TAlnumEdit); ist er schon offen, wird MO
; nur nach vorn geholt; geklickt wird nur, wenn unter der Feldmitte wirklich das Suchfeld liegt, der alte Inhalt per
; EM_SETSEL markiert (Strg+A oeffnet in MO die Auftragserfassung), die Nummer getippt und nur dann zweimal Return
; gedrueckt, wenn das Feld genau die Nummer enthaelt. Rueckgabe "" bei Erfolg, sonst der Grund
; 12.12.26: Anlass: MO suchte nach "`<Nummer>" (Backtick vermutlich von einer haengenden Totaste, deutsches Layout
; Umschalt+Akut), die leere Patientenauswahl (TPatauswahlForm) blieb offen, verdeckte das Suchfeld und alle folgenden
; Briefe scheiterten mit Code 10. MO merkt sich den Suchbegriff aus den Tastenanschlaegen, nicht aus dem Feldtext: per
; WM_SETTEXT gesetzte Nummern sucht es nicht (getestet), es oeffnete wieder die Auswahl mit dem alten "`<Nummer>". Deshalb
; weiter tippen, vorher eine Leertaste (verbraucht eine wartende Totaste); nach dem ersten Enter muss im Feld der
; Patientenauswahl genau die Nummer stehen, sonst wird sie geschlossen und kein zweites Enter gedrueckt. Eine offene
; Patientenauswahl wird auch vorher und, wenn sie nach dem zweiten Enter stehen bleibt, danach geschlossen.
; 13.12.26: Ursache war der Suchverlauf von MO (siehe MOAuswahlPatWaehlen); erscheint die Patientenauswahl, wird dort
; die Nummer bei Bedarf neu getippt und genau die Zeile mit Nr. $pid gewaehlt statt geschlossen bzw. blind Enter.
Func MOPatientOeffnen($hMO, $pid)
	$pid = String(Int($pid))
	If Not WinExists($hMO) Then Return "MO-Hauptfenster nicht gefunden"
	MOPatAuswahlSchliessen("vor Pat. " & $pid)
	If MOOffenePatId($hMO) = Int($pid) Then
		MetVorn($hMO)
		Return ""
	EndIf
	Local $hFeld = 0
	Local $fehler = MOSuchfeldFokus($hMO, $hFeld)
	If $fehler <> "" Then Return $fehler
	; Leertaste: eine haengende Totaste kommt damit (ggf. mit dem Leerzeichen) ins Feld statt vor die Nummer oder das Enter
	Send("{SPACE}")
	Sleep(50)
	DllCall("user32.dll", "lresult", "SendMessageW", "hwnd", $hFeld, "uint", 0xB1, "wparam", 0, "lparam", -1) ; EM_SETSEL: alles
	Sleep(50)
	Send($pid, 1)
	Local $ok = False
	For $i = 1 To 100
		Sleep(20)
		If ControlGetText($hMO, "", $hFeld) == $pid Then
			$ok = True
			ExitLoop
		EndIf
	Next
	If Not $ok Then Return "im MO-Suchfeld steht nicht genau '" & $pid & "', daher kein Return"
	Send("{ENTER}")
	; die Patientenauswahl muss genau nach $pid suchen, sonst wuerde das zweite Enter ggf. einen anderen Patienten waehlen
	Local $t = TimerInit(), $hAusw = 0
	While TimerDiff($t) < 1500
		If MOOffenePatId($hMO) = Int($pid) Then Return ""
		$hAusw = WinGetHandle("[CLASS:TPatauswahlForm]")
		If $hAusw Then ExitLoop
		Sleep(100)
	WEnd
	If $hAusw Then
		Sleep(200)
		; 13.12.26: nicht mehr blind Enter (waehlte die erste Zeile), sondern genau die Zeile mit Nr. $pid
		Local $fehlerA = MOAuswahlPatWaehlen($hAusw, $pid)
		If $fehlerA <> "" Then
			MOPatAuswahlSchliessen("bei Pat. " & $pid)
			Return "Patientenauswahl: " & $fehlerA & ", geschlossen"
		EndIf
	Else
		Sleep(200)
		Send("{ENTER}")
	EndIf
	; bleibt die Patientenauswahl offen (keine oder mehrere Treffer), ist der Patient nicht geoeffnet: schliessen
	$t = TimerInit()
	While TimerDiff($t) < 3000
		If MOOffenePatId($hMO) = Int($pid) Then Return ""
		If Not WinExists("[CLASS:TPatauswahlForm]") Then Return ""
		Sleep(250)
	WEnd
	Local $inhalt = MOPatAuswahlSchliessen("nach Enter bei Pat. " & $pid)
	If @extended > 0 Then Return "Patientenauswahl mit '" & $inhalt & "' blieb offen, geschlossen"
	Return ""
EndFunc

; 13.12.26: waehlt in der offenen Patientenauswahl von Medical Office ($h, Klasse TPatauswahlForm) genau den Patienten
; $pid. Anlass: MO ergaenzte die im Kopf-Suchfeld getippte Nummer aus seinem Suchverlauf (dort stand "`<Nummer>"; betroffen
; waren diese Nummer und eine, mit der sie beginnt, also Nummern, mit denen der Verlaufseintrag nach dem Akzentzeichen
; beginnt), oeffnete die Auswahl mit
; diesem Begriff und 0 Treffern, und jeder stuendliche Briefversand scheiterte mit Code 10. Daher: steht im Suchfeld der
; Auswahl nicht genau $pid, wird die Nummer dort neu getippt (MO sucht beim Tippen); dann wird die Zeile gesucht, deren
; Spalte "Nr." genau $pid ist, markiert und mit Enter in der Liste uebernommen (Enter im Suchfeld der Auswahl uebernimmt
; nicht). Ohne eine solche Zeile wird nichts gewaehlt. Ob danach wirklich $pid offen ist, prueft der Aufrufer.
; Rueckgabe "" oder der Grund. Aufruf in: MOPatientOeffnen
Func MOAuswahlPatWaehlen($h, $pid)
	Local $hE = ControlGetHandle($h, "", "[CLASS:TAlnumEdit; INSTANCE:1]")
	Local $hL = ControlGetHandle($h, "", "[CLASS:TMOListView; INSTANCE:1]")
	If Not $hE Or Not $hL Then Return "Suchfeld oder Liste nicht gefunden"
	Local $alt = ControlGetText($h, "", $hE)
	If $alt <> $pid Then
		If Not StringRegExp($alt, "^[0-9`" & ChrW(180) & "^ ]*$") Then $alt = "<" & StringLen($alt) & " Zeichen>"
		BriefLog("Auto: Patientenauswahl sucht nach '" & $alt & "' statt '" & $pid & "', Nummer wird dort neu getippt")
		WinActivate($h)
		If Not WinWaitActive($h, "", 2) Then Return "Patientenauswahl laesst sich nicht aktivieren"
		ControlFocus($h, "", $hE)
		Sleep(100)
		; wie im Kopf-Suchfeld: Leertaste verbraucht eine wartende Totaste, dann alles markieren und ueberschreiben
		Send("{SPACE}")
		Sleep(50)
		DllCall("user32.dll", "lresult", "SendMessageW", "hwnd", $hE, "uint", 0xB1, "wparam", 0, "lparam", -1) ; EM_SETSEL: alles
		Sleep(50)
		Send($pid, 1)
	EndIf
	; Spalte "Nr." ueber die Spaltenkoepfe (bisher Spalte 1)
	Local $hH = _GUICtrlListView_GetHeader($hL), $sp = 1
	For $c = 0 To _GUICtrlHeader_GetItemCount($hH) - 1
		If _GUICtrlHeader_GetItemText($hH, $c) = "Nr." Then
			$sp = $c
			ExitLoop
		EndIf
	Next
	Local $zeile = -1, $t = TimerInit()
	While TimerDiff($t) < 4000
		Sleep(100)
		If ControlGetText($h, "", $hE) <> $pid Then ContinueLoop
		$zeile = -1
		For $r = 0 To _GUICtrlListView_GetItemCount($hL) - 1
			If _GUICtrlListView_GetItemText($hL, $r, $sp) == $pid Then
				$zeile = $r
				ExitLoop
			EndIf
		Next
		; die Liste muss stehen: dieselbe Zeile auch nach einer Pause noch mit $pid
		If $zeile >= 0 Then
			Sleep(300)
			If _GUICtrlListView_GetItemText($hL, $zeile, $sp) == $pid Then ExitLoop
			$zeile = -1
		EndIf
	WEnd
	If ControlGetText($h, "", $hE) <> $pid Then Return "im Suchfeld der Auswahl steht nicht genau '" & $pid & "'"
	If $zeile < 0 Then Return "keine Zeile mit Nr. " & $pid & " (" & _GUICtrlListView_GetItemCount($hL) & " Treffer)"
	_GUICtrlListView_SetItemSelected($hL, $zeile, True, True)
	ControlFocus($h, "", $hL)
	Sleep(200)
	If _GUICtrlListView_GetSelectedIndices($hL) <> String($zeile) Or Not WinActive($h) Then Return "Zeile mit Nr. " & $pid & " nicht markiert"
	Send("{ENTER}")
	Return ""
EndFunc

; 12.12.26: schliesst sichtbare Patientenauswahl-Fenster von medoff.exe (Klasse TPatauswahlForm, "Patient auswaehlen"),
; die ein Automatik-Versuch offen gelassen hat; sie verdeckten das Suchfeld der Kopfleiste. Protokolliert den Inhalt des
; Suchfelds nur, wenn er aus Ziffern und Akzentzeichen besteht (sonst nur die Laenge: dort koennte ein Name stehen).
; Rueckgabe: protokollierter Feldinhalt des zuletzt geschlossenen Fensters; @extended = Zahl der geschlossenen Fenster.
; Nur fuer die Automatik (Briefversand, ePAAnsicht). Aufruf in: MOPatientOeffnen, BVPatientKartei
Func MOPatAuswahlSchliessen($wo)
	Local $l = WinList("[CLASS:TPatauswahlForm]"), $n = 0, $inhalt = ""
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If Not BitAND(WinGetState($h), 2) Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
		Local $txt = ControlGetText($h, "", "[CLASS:TAlnumEdit; INSTANCE:1]")
		$inhalt = StringRegExp($txt, "^[0-9`" & ChrW(180) & "^ ]*$") ? $txt : "<" & StringLen($txt) & " Zeichen>"
		BriefLog("Auto: Patientenauswahl " & $wo & " offen, Suchfeld '" & $inhalt & "', wird geschlossen")
		WinClose($h)
		If Not WinWaitClose($h, "", 3) Then
			ControlClick($h, "", "[CLASS:TNewBitBtn; TEXT:Abbrechen]")
			If Not WinWaitClose($h, "", 3) Then BriefLog("Auto: Patientenauswahl " & $wo & " liess sich nicht schliessen")
		EndIf
		$n += 1
	Next
	Return SetExtended($n, $inhalt)
EndFunc

; 9.12.26: Suchfeld oben in der Kopfleiste von Medical Office ("Suche nach Patientenname, Geburtsdatum oder ID", Klasse
; TAlnumEdit, in den obersten 120 Bildpunkten des Hauptfensters); 0, wenn nicht da oder unsichtbar
; Aufruf in: MOSuchfeldFokus, MOPositionen
Func MOSuchfeld($hMO)
	Local $pMO = WinGetPos($hMO)
	If @error Then Return 0
	Local $kinder = _WinAPI_EnumChildWindows($hMO, True)
	If @error Then Return 0
	For $i = 1 To $kinder[0][0]
		If $kinder[$i][1] <> "TAlnumEdit" Then ContinueLoop
		Local $p = WinGetPos($kinder[$i][0])
		If @error Then ContinueLoop
		If $p[1] <= $pMO[1] + 120 And $p[2] > 0 Then Return $kinder[$i][0]
	Next
	Return 0
EndFunc

; 9.12.26 (aus MOPatientOeffnen): MO nach vorn, in das Suchfeld der Kopfleiste klicken (nur, wenn unter der Feldmitte
; wirklich das Suchfeld liegt; die Maus kommt zurueck) und warten, bis es den Eingabefokus hat; $hFeld = das Suchfeld.
; Rueckgabe "" bei Erfolg, sonst der Grund
; Aufruf in: MOPatientOeffnen, GeheZu
Func MOSuchfeldFokus($hMO, ByRef $hFeld)
	$hFeld = MOSuchfeld($hMO)
	If Not $hFeld Then Return "Suchfeld (TAlnumEdit) in der MO-Kopfleiste nicht gefunden"
	; 20.12.26: bekannte Dialoge, die die Zentrale sperren (Quartalsinfo), auch bei der Bedienung von Hand schliessen
	MOSperrDialogeSchliessen("vor dem Suchfeld")
	Local $ok = False, $x = 0, $y = 0, $tPunkt = DllStructCreate($tagPOINT)
	For $i = 1 To 5
		WinActivate($hMO)
		WinWaitActive($hMO, "", 1)
		Local $f = WinGetPos($hFeld)
		If @error Then Return "MO-Suchfeld ist verschwunden"
		$x = $f[0] + Int($f[2] / 2)
		$y = $f[1] + Int($f[3] / 2)
		DllStructSetData($tPunkt, "X", $x)
		DllStructSetData($tPunkt, "Y", $y)
		Local $hPunkt = _WinAPI_WindowFromPoint($tPunkt)
		If $hPunkt = $hFeld Or _WinAPI_IsChild($hPunkt, $hFeld) Then
			$ok = True
			ExitLoop
		EndIf
		; 16.12.26: in der Automatik ab dem 2. Versuch das verdeckende Fenster wegraeumen (MOVerdeckerWeg)
		If $gAuto And $i >= 2 And $i <= 4 Then MOVerdeckerWeg($hMO, $x, $y, True)
		Sleep(200)
	Next
	If Not $ok Then
		; 16.12.26: welches Fenster (Prozess/Klasse) und ein Bildschirmfoto, sonst ist die Ursache spaeter nicht zu finden
		Local $wer = MOVerdeckerWeg($hMO, $x, $y, False)
		If $gAuto Then BVFoto("verdeckt")
		Return "MO-Suchfeld ist von einem anderen Fenster verdeckt (" & $wer & "), daher kein Klick"
	EndIf
	BVKlick($x, $y)
	Local $pidMO = 0, $tidMO = _WinAPI_GetWindowThreadProcessId($hMO, $pidMO)
	Local $tGui = DllStructCreate("dword cbSize;dword flags;hwnd hwndActive;hwnd hwndFocus;hwnd hwndCapture;hwnd hwndMenuOwner;hwnd hwndMoveSize;hwnd hwndCaret;long rcCaret[4]")
	DllStructSetData($tGui, "cbSize", DllStructGetSize($tGui))
	$ok = False
	For $i = 1 To 50
		Sleep(20)
		Local $r = DllCall("user32.dll", "bool", "GetGUIThreadInfo", "dword", $tidMO, "struct*", $tGui)
		If Not @error And IsArray($r) And $r[0] Then
			Local $hFok = DllStructGetData($tGui, "hwndFocus")
			If $hFok And ($hFok = $hFeld Or _WinAPI_IsChild($hFok, $hFeld)) Then
				$ok = True
				ExitLoop
			EndIf
		EndIf
	Next
	If Not $ok Then Return "MO-Suchfeld hat nach dem Klick keinen Eingabefokus"
	Return ""
EndFunc

; 9.12.26: Alt+G ("gehe zu") im Hauptfenster von Medical Office: Cursor in das Suchfeld der Kopfleiste, alter Inhalt
; markiert; dort Patientennummer, Geburtsdatum oder Name tippen und Enter (schneller als F4 "Patient auswaehlen")
; 9.12.26: nicht auf das Loslassen von Alt warten, sondern Alt per ModifierAus als losgelassen melden (ueber RemotePC
; hielt man Alt sonst bis zu 3 s, ohne dass etwas geschah, und tippte G erneut)
; Aufruf in: Ausfuehren
Func GeheZu()
	Local $hMO = _WinAPI_GetForegroundWindow()
	If Not MOAktiv() Then Return False
	; Alt maskieren (sonst Menueleiste) und Windows gegenueber loslassen, damit der Klick ohne Alt ankommt
	ModifierAus()
	Local $hFeld = 0, $fehler = MOSuchfeldFokus($hMO, $hFeld)
	If $fehler <> "" Then Return Meldung($fehler)
	DllCall("user32.dll", "lresult", "SendMessageW", "hwnd", $hFeld, "uint", 0xB1, "wparam", 0, "lparam", -1) ; EM_SETSEL: alles
	Return True
EndFunc

; ==================================================================================================================
; 8.12.26: MOReiter.exe MOBereit  (Aufruf von aussen, vor einem automatischen Ablauf)
; Laeuft Medical Office und antwortet die Zentrale, ist alles gut (Exitcode 0). Antwortet sie [MOStart] HaengtSek= (90)
; Sekunden lang nicht, wird medoff.exe beendet. Laeuft MO (dann) nicht, wird es gestartet und angemeldet: in das
; Kennwortfeld des Anmeldefensters (Edit mit Kennwortzeichen bzw. [MOStart] Kennwortfeld=) kommt das mit
; "MOReiter.exe Kennwort" hinterlegte Kennwort, dann Enter. Exitcode 1, wenn MO danach nicht bereit ist.
; 15.12.26: $warten (Aufruf "MOBereit warten", fuer Dateilese und die Tastenkuerzel, nicht fuer Briefversand/Nachtlaeufe):
; ist kein Kennwort hinterlegt, das Anmeldefenster nach vorn holen, Cursor ins Kennwortfeld und bis [MOStart]
; AnmeldenSek= (300) warten, bis der Anwender sich angemeldet hat
Func MOBereit($warten = False)
	Local $hMO = WinGetHandle($MOFenster), $hAnm, $hFeld
	; 9.12.26: nach langem Leerlauf verliert MO die Datenbankverbindung ("Datenbank Fehler ... Server has gone away");
	; dann Meldung bestaetigen und MO neu starten
	If MODBFehlerSchliessen("vor dem Start") Then
		MOStartLog("MO hat die Datenbankverbindung verloren, starte MO neu")
		MOBeenden()
	EndIf
	; 9.12.26: von einem frueheren Lauf stehen gebliebener Hinweis (z.B. "Geburtstag !!!") sperrt MO
	MOHinweiseSchliessen("vor dem Start")
	; 16.12.26: Terminplaner eines nicht mehr laufenden MO beenden
	MOTerminplanerWaisen()
	; vorbeugend: laeuft MO laenger als [MOStart] NeustartStunden= (Vorgabe 0 = nie), neu starten, bevor die
	; Verbindung im Leerlauf verloren geht und die Meldung erst mitten im Ablauf kommt
	Local $std = Int(Einst("MOStart", "NeustartStunden", "0")), $alter = ($std > 0) ? MOLaufzeitStunden() : -1
	If $std > 0 And $alter >= $std Then
		MOStartLog("MO laeuft seit " & $alter & " h (NeustartStunden=" & $std & "), starte MO neu")
		MOBeenden()
	EndIf
	$hMO = WinGetHandle($MOFenster)
	If Not @error And ProcessExists("medoff.exe") Then
		Local $t = TimerInit(), $max = Int(Einst("MOStart", "HaengtSek", "90")) * 1000
		While TimerDiff($t) < $max
			; 8.12.26: das Hauptfenster steht schon vor der Anmeldung da und antwortet
			If FensterAntwortet($hMO) Then
				If Not MOAnmeldefenster($hAnm, $hFeld) Then Return MOStartLog("MO antwortet") Or True
				MOStartLog("MO wartet auf die Anmeldung")
				$max = -1
				ExitLoop
			EndIf
			Sleep(5000)
		WEnd
		If $max >= 0 Then
			MOStartLog("MO antwortet seit " & Round($max / 1000) & " s nicht, beende medoff.exe")
			MOBeenden()
		EndIf
	ElseIf ProcessExists("medoff.exe") Then
		; kein Hauptfenster: startet gerade oder wartet auf die Anmeldung
		MOStartLog("medoff.exe laeuft ohne Zentrale, warte auf Anmeldefenster oder Zentrale")
	EndIf
	If Not ProcessExists("medoff.exe") Then
		Local $pfad = MOPfad()
		If $pfad = "" Then Return MOStartLog("medoff.exe nicht gefunden") And False
		MOStartLog("starte " & $pfad)
		Run($pfad, StringLeft($pfad, StringInStr($pfad, "\", 0, -1) - 1))
	EndIf
	; auf Anmeldefenster oder Zentrale warten
	Local $t2 = TimerInit(), $maxStart = Int(Einst("MOStart", "StartSek", "240")) * 1000, $angemeldet = 0, $tAnm = 0, $mensch = False
	While TimerDiff($t2) < $maxStart
		If Not ProcessExists("medoff.exe") Then Return MOStartLog("medoff.exe hat sich beendet") And False
		; 8.12.26: zuerst das Anmeldefenster (TfrmMOLogin); die Zentrale ist schon vorher sichtbar
		If MOAnmeldefenster($hAnm, $hFeld) Then
			If $mensch Then
				; 15.12.26: der Anwender meldet sich selbst an; Fenster wieder nach vorn, falls es nach hinten geraten ist
				If Not WinActive($hAnm) And TimerDiff($tAnm) > 5000 Then
					MOAnmeldungVorn($hAnm, $hFeld)
					$tAnm = TimerInit()
				EndIf
			ElseIf $angemeldet Then
				; Anmeldung noch nicht durch oder abgelehnt: nach 30 s nochmal versuchen, hoechstens 2 mal
				If TimerDiff($tAnm) > 30000 Then
					If $angemeldet >= 2 Then
						BVFoto("anmeldung")
						Return MOStartLog("Anmeldung nach 2 Versuchen nicht gelungen (Kennwort falsch?)") And False
					EndIf
					$angemeldet = MOKennwortEingeben($hAnm, $hFeld) ? $angemeldet + 1 : $angemeldet
					$tAnm = TimerInit()
				EndIf
			Else
				Local $kw = KennwortLesen()
				If $kw = "" And Not $warten Then Return MOStartLog("kein Kennwort hinterlegt (MOReiter.exe Kennwort)") And False
				If $kw = "" Then
					MOStartLog("kein Kennwort hinterlegt, warte auf die Anmeldung durch den Anwender")
					$mensch = True
					$maxStart = TimerDiff($t2) + Int(Einst("MOStart", "AnmeldenSek", "300")) * 1000
					MOAnmeldungVorn($hAnm, $hFeld)
					$tAnm = TimerInit()
					ContinueLoop
				EndIf
				$kw = ""
				Sleep(1000)
				If MOKennwortEingeben($hAnm, $hFeld) Then $angemeldet = 1
				$tAnm = TimerInit()
			EndIf
		Else
			$hMO = WinGetHandle($MOFenster)
			If Not @error And BitAND(WinGetState($hMO), 2) And FensterAntwortet($hMO) Then
				Sleep(Int(Einst("MOStart", "Ruhe", "5000")))
				If Not MOAnmeldefenster($hAnm, $hFeld) Then
					; 20.12.26: nach dem Start erscheint z.B. die Quartalsinfo und sperrt die Zentrale
					MOSperrDialogeSchliessen("nach dem Start")
					Return MOStartLog("MO bereit") Or True
				EndIf
			EndIf
		EndIf
		Sleep(1000)
	WEnd
	BVFoto("mostart")
	Return MOStartLog("MO nach " & Round($maxStart / 1000) & " s nicht bereit") And False
EndFunc

; 8.12.26: Kennwort ins Feld des Anmeldefensters schreiben, pruefen, dass es dort steht, dann "Anmelden" druecken
; 15.12.26: Anmeldefenster von MO nach vorn, Cursor ins Kennwortfeld, Hinweis fuer 8 s
Func MOAnmeldungVorn($hAnm, $hFeld)
	WinActivate($hAnm)
	WinWaitActive($hAnm, "", 2)
	ControlFocus($hAnm, "", $hFeld)
	ToolTip("Bitte in Medical Office anmelden", Default, Default, "MOReiter", 1)
	AdlibRegister("MOAnmeldungTipWeg", 8000)
EndFunc

Func MOAnmeldungTipWeg()
	AdlibUnRegister("MOAnmeldungTipWeg")
	ToolTip("")
EndFunc

Func MOKennwortEingeben($hAnm, $hFeld)
	Local $kw = KennwortLesen(), $n = StringLen($kw)
	If $n = 0 Then Return MOStartLog("kein Kennwort hinterlegt (MOReiter.exe Kennwort)") And False
	MetVorn($hAnm)
	ControlFocus($hAnm, "", $hFeld)
	ControlSetText($hAnm, "", $hFeld, $kw)
	$kw = ""
	Sleep(300)
	If StringLen(ControlGetText($hAnm, "", $hFeld)) <> $n Then
		; manche Felder nehmen WM_SETTEXT nicht an: tippen
		ControlSetText($hAnm, "", $hFeld, "")
		ControlFocus($hAnm, "", $hFeld)
		$kw = KennwortLesen()
		ControlSend($hAnm, "", $hFeld, $kw, 1)
		$kw = ""
		Sleep(300)
	EndIf
	If StringLen(ControlGetText($hAnm, "", $hFeld)) <> $n Then Return MOStartLog("Kennwort liess sich nicht ins Anmeldefeld schreiben") And False
	Local $knopf = ControlGetHandle($hAnm, "", "[CLASS:TNewBitBtn; TEXT:Anmelden]")
	If $knopf <> "" Then
		ControlClick($hAnm, "", $knopf)
	Else
		ControlFocus($hAnm, "", $hFeld)
		TasteEinspeisen(0x0D, False)
	EndIf
	MOStartLog("Kennwort eingegeben")
	Return True
EndFunc

Func MOStartLog($txt)
	BriefLog("MOBereit: " & $txt)
	Return True
EndFunc

; antwortet das Fenster binnen 5 s auf eine leere Nachricht?
Func FensterAntwortet($h)
	Local $r = DllCall("user32.dll", "lresult", "SendMessageTimeoutW", "hwnd", $h, "uint", 0, "wparam", 0, "lparam", 0, _
			"uint", 2, "uint", 5000, "ulong_ptr*", 0) ; WM_NULL, SMTO_ABORTIFHUNG
	Return Not @error And $r[0] <> 0
EndFunc

; 9.12.26: sichtbare Meldung "Datenbank Fehler" von medoff.exe ([MOStart] DBFehlerTitel=) mit OK schliessen und
; protokollieren (mit dem Fehlertext); True, wenn eine da war
Func MODBFehlerSchliessen($wo)
	Local $titel = Einst("MOStart", "DBFehlerTitel", "Datenbank Fehler"), $l = WinList("[CLASS:#32770]"), $gefunden = False
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If $l[$i][0] <> $titel Or Not BitAND(WinGetState($h), 2) Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
		$gefunden = True
		MOStartLog("Meldung '" & $titel & "' " & $wo & ": " & StringLeft(StringStripWS(StringRegExpReplace(ControlGetText($h, "", _
				"[CLASS:Static; INSTANCE:2]") & " " & ControlGetText($h, "", "[CLASS:Static; INSTANCE:1]"), "\s+", " "), 3), 200))
		ControlClick($h, "", "[CLASS:Button; INSTANCE:1]")
		If Not WinWaitClose($h, "", 3) Then WinClose($h)
	Next
	Return $gefunden
EndFunc

; 9.12.26: Hinweise von medoff.exe, die beim Oeffnen eines Patienten kommen und MO sperren (z.B. "Geburtstag !!!"),
; mit OK schliessen: Titel aus [Briefversand] HinweisTitel= (mehrere mit |). Nur fuer die Automatik (Briefversand,
; MOBereit), nicht fuer die Bedienung von Hand. Ins Protokoll nur der Titel (der Text nennt den Patienten).
; Wartet bis $ms Millisekunden auf einen solchen Hinweis; Anzahl der geschlossenen
Func MOHinweiseSchliessen($wo, $ms = 0)
	Local $titel = StringSplit(Einst("Briefversand", "HinweisTitel", "Geburtstag !!!"), "|"), $n = 0, $t = TimerInit()
	Do
		Local $l = WinList("[CLASS:#32770]")
		For $i = 1 To $l[0][0]
			Local $h = $l[$i][1], $passt = False
			For $j = 1 To $titel[0]
				If StringStripWS($titel[$j], 3) <> "" And $l[$i][0] = StringStripWS($titel[$j], 3) Then $passt = True
			Next
			If Not $passt Or Not BitAND(WinGetState($h), 2) Then ContinueLoop
			If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
			MOStartLog("Hinweis '" & $l[$i][0] & "' " & $wo & " mit OK geschlossen")
			ControlClick($h, "", "[CLASS:Button; INSTANCE:1]")
			If Not WinWaitClose($h, "", 3) Then WinClose($h)
			$n += 1
		Next
		$n += MOMeldungenOK($wo)
		$n += MOVersandzifferOK($wo) ; 22.12.26
		$n += MOSperrDialogeSchliessen($wo) ; 20.12.26
		If $n > 0 Or TimerDiff($t) >= $ms Then ExitLoop
		Sleep(250)
	Until False
	Return $n
EndFunc

; 11.12.26: Meldungen von medoff.exe im eigenen Stil (Klasse TfrmDialogStyle21, Text nur gemalt) mit genau einem
; sichtbaren Knopf "OK" schliessen, z.B. "Bei der Funktion 'Upload eines ePA-Dokumentes' ist ein Fehler aufgetreten"
; und "Zu diesem Eintrag ist bereits ein Upload aktiv" nach erfolglosem ePA-Versuch: sie verdeckten das Suchfeld, alle
; folgenden Briefe scheiterten mit Code 10. Andere Dialoge (mehrere Knoepfe) bleiben. Nur fuer die Automatik.
; Aufruf in: MOReiter.MOHinweiseSchliessen, MOReiter.BVePA. Anzahl der geschlossenen
Func MOMeldungenOK($wo)
	Local $l = WinList("[CLASS:TfrmDialogStyle21]"), $n = 0
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If Not BitAND(WinGetState($h), 2) Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
		Local $hOK = 0, $zahl = 0
		For $k = 1 To 10
			Local $hb = ControlGetHandle($h, "", "[CLASS:TmoButtonFlat; INSTANCE:" & $k & "]")
			If @error Then ExitLoop
			If Not _WinAPI_IsWindowVisible($hb) Then ContinueLoop
			$zahl += 1
			If StringStripWS(ControlGetText($h, "", $hb), 3) = "OK" Then $hOK = $hb
		Next
		If $zahl <> 1 Or Not $hOK Then ContinueLoop
		ControlClick($h, "", $hOK)
		If Not WinWaitClose($h, "", 3) Then WinClose($h)
		MOStartLog("MO-Meldung (" & $l[$i][0] & ") " & $wo & " mit OK geschlossen")
		$n += 1
	Next
	Return $n
EndFunc

; 22.12.26: Meldung von medoff.exe "Versandziffer kann nicht abgerechnet werden. Es existiert kein offener KV-Abrechnungsfall."
; (Windows-Dialog mit einem Knopf) mit OK schliessen; der Brief ist dann schon verschickt. Andere Dialoge bleiben. Nur fuer die
; Automatik. Aufruf in: MOReiter.BriefversandAblauf, MOReiter.MOHinweiseSchliessen. Anzahl der geschlossenen
Func MOVersandzifferOK($wo)
	Local $l = WinList("[CLASS:#32770]"), $n = 0
	For $i = 1 To $l[0][0]
		Local $h = $l[$i][1]
		If Not BitAND(WinGetState($h), 2) Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($h)) <> "medoff.exe" Then ContinueLoop
		If Not StringInStr(ControlGetText($h, "", "[CLASS:Static; INSTANCE:1]") & "|" & ControlGetText($h, "", "[CLASS:Static; INSTANCE:2]"), _
				"Versandziffer kann nicht abgerechnet werden") Then ContinueLoop
		ControlGetHandle($h, "", "[CLASS:Button; INSTANCE:2]")
		If Not @error Then ContinueLoop ; mehr als ein Knopf: nicht anfassen
		ControlClick($h, "", "[CLASS:Button; INSTANCE:1]")
		If Not WinWaitClose($h, "", 3) Then WinClose($h)
		BriefLog("MO-Meldung 'Versandziffer kann nicht abgerechnet werden' " & $wo & " mit OK geschlossen")
		$n += 1
	Next
	Return $n
EndFunc

; 9.12.26: wie viele volle Stunden medoff.exe schon laeuft (-1 = laeuft nicht oder unbekannt)
Func MOLaufzeitStunden()
	Local $wmi = ObjGet("winmgmts:\\.\root\cimv2")
	If Not IsObj($wmi) Then Return -1
	Local $erg = -1, $c = $wmi.ExecQuery("SELECT CreationDate FROM Win32_Process WHERE Name='medoff.exe'")
	For $o In $c
		Local $d = $o.CreationDate
		Local $h = _DateDiff("h", StringMid($d, 1, 4) & "/" & StringMid($d, 5, 2) & "/" & StringMid($d, 7, 2) & " " & _
				StringMid($d, 9, 2) & ":" & StringMid($d, 11, 2) & ":" & StringMid($d, 13, 2), _NowCalc())
		If $h > $erg Then $erg = $h
	Next
	Return $erg
EndFunc

Func MOBeenden()
	Local $t = TimerInit()
	While ProcessExists("medoff.exe") And TimerDiff($t) < 30000
		ProcessClose("medoff.exe")
		Sleep(1000)
	WEnd
	Sleep(3000)
EndFunc

Func MOPfad()
	Local $p = Einst("MOStart", "Programm", "")
	If $p <> "" And FileExists($p) Then Return $p
	Local $pfade[4] = ["C:\medoff\medoff.exe", "C:\INDAMED\medoff.exe", "D:\medoff\medoff.exe", "D:\INDAMED\medoff.exe"]
	For $p In $pfade
		If FileExists($p) Then Return $p
	Next
	Return ""
EndFunc

; sichtbares Fenster von medoff.exe mit einem Kennwortfeld ([MOStart] Kennwortfeld=, sonst ein Edit mit Kennwortzeichen)
Func MOAnmeldefenster(ByRef $hAnm, ByRef $hFeld)
	Local $l = WinList()
	For $i = 1 To $l[0][0]
		If Not BitAND(WinGetState($l[$i][1]), 2) Then ContinueLoop
		If _WinAPI_GetProcessName(WinGetProcess($l[$i][1])) <> "medoff.exe" Then ContinueLoop
		Local $ctl = Einst("MOStart", "Kennwortfeld", "")
		If $ctl <> "" Then
			Local $h = ControlGetHandle($l[$i][1], "", $ctl)
			If Not @error Then
				$hAnm = $l[$i][1]
				$hFeld = $h
				Return True
			EndIf
			ContinueLoop
		EndIf
		Local $k = _WinAPI_EnumChildWindows($l[$i][1], True)
		If @error Then ContinueLoop
		For $j = 1 To $k[0][0]
			; EM_GETPASSWORDCHAR: <> 0 bei einem Kennwortfeld
			Local $r = DllCall("user32.dll", "lresult", "SendMessageW", "hwnd", $k[$j][0], "uint", 0xD2, "wparam", 0, "lparam", 0)
			If Not @error And $r[0] <> 0 And BitAND(WinGetState($k[$j][0]), 2) Then
				$hAnm = $l[$i][1]
				$hFeld = $k[$j][0]
				Return True
			EndIf
		Next
	Next
	Return False
EndFunc

; ==================================================================================================================
; 8.12.26: MOReiter.exe Kennwort: fragt das Anmeldekennwort fuer Medical Office ab und legt es mit DPAPI verschluesselt
; (nur dieser Windows-Benutzer auf diesem PC kann es lesen) in der Datei [MOStart] KennwortDatei= ab (nur in
; MOReiter-Praxis.ini, ohne Pfad im Ordner von MOReiter unter %APPDATA%); leer = loeschen
Func KennwortHinterlegen()
	Local $kw = InputBox("MOReiter", "Kennwort f" & ChrW(252) & "r die Anmeldung in Medical Office (wird verschl" & ChrW(252) & "sselt nur f" & _
			ChrW(252) & "r diesen Windows-Benutzer auf diesem PC gespeichert; leer lassen zum L" & ChrW(246) & "schen):", "", "*", 420, 160)
	If @error Then Return False
	Local $datei = KennwortDatei()
	If $datei = "" Then Return MsgBox(16, "MOReiter", "In MOReiter-Praxis.ini fehlt [MOStart] KennwortDatei=") And False
	If $kw = "" Then
		FileDelete($datei)
		MsgBox(64, "MOReiter", "Hinterlegtes Kennwort gel" & ChrW(246) & "scht.")
		Return True
	EndIf
	Local $b = DpapiSchuetzen($kw)
	$kw = ""
	If @error Then Return MsgBox(16, "MOReiter", "Verschl" & ChrW(252) & "sseln fehlgeschlagen") And False
	DirCreate(@AppDataDir & "\MOReiter")
	Local $h = FileOpen($datei, 2)
	FileWrite($h, StringTrimLeft(String($b), 2))
	FileClose($h)
	If KennwortLesen() = "" Then Return MsgBox(16, "MOReiter", "Kennwort lie" & ChrW(223) & " sich nicht wieder lesen") And False
	MsgBox(64, "MOReiter", "Kennwort hinterlegt.")
	Return True
EndFunc

; 9.12.26: Datei des hinterlegten Kennworts aus [MOStart] KennwortDatei= (ohne Pfad: im Ordner von MOReiter unter %APPDATA%)
Func KennwortDatei()
	Local $n = Einst("MOStart", "KennwortDatei", "")
	If $n = "" Then Return ""
	If Not StringInStr($n, "\") Then $n = @AppDataDir & "\MOReiter\" & $n
	Return $n
EndFunc

Func KennwortLesen()
	If KennwortDatei() = "" Then Return ""
	Local $hex = StringStripWS(FileRead(KennwortDatei()), 8)
	If $hex = "" Then Return ""
	Local $t = DpapiOeffnen(Binary("0x" & $hex))
	If @error Then Return ""
	Return $t
EndFunc

Func DpapiSchuetzen($text)
	Local $b = StringToBinary($text, 4)
	Local $daten = DllStructCreate("byte[" & BinaryLen($b) & "]")
	DllStructSetData($daten, 1, $b)
	Local $ein = DllStructCreate("dword cb;ptr pb"), $aus = DllStructCreate("dword cb;ptr pb")
	DllStructSetData($ein, "cb", BinaryLen($b))
	DllStructSetData($ein, "pb", DllStructGetPtr($daten))
	Local $r = DllCall("crypt32.dll", "bool", "CryptProtectData", "struct*", $ein, "wstr", "MOReiter", "ptr", 0, "ptr", 0, "ptr", 0, "dword", 1, "struct*", $aus)
	If @error Or Not $r[0] Then Return SetError(1, 0, Binary(""))
	Local $erg = DllStructGetData(DllStructCreate("byte[" & DllStructGetData($aus, "cb") & "]", DllStructGetData($aus, "pb")), 1)
	DllCall("kernel32.dll", "handle", "LocalFree", "handle", DllStructGetData($aus, "pb"))
	Return $erg
EndFunc

Func DpapiOeffnen($bin)
	Local $daten = DllStructCreate("byte[" & BinaryLen($bin) & "]")
	DllStructSetData($daten, 1, $bin)
	Local $ein = DllStructCreate("dword cb;ptr pb"), $aus = DllStructCreate("dword cb;ptr pb")
	DllStructSetData($ein, "cb", BinaryLen($bin))
	DllStructSetData($ein, "pb", DllStructGetPtr($daten))
	Local $r = DllCall("crypt32.dll", "bool", "CryptUnprotectData", "struct*", $ein, "ptr", 0, "ptr", 0, "ptr", 0, "ptr", 0, "dword", 1, "struct*", $aus)
	If @error Or Not $r[0] Then Return SetError(1, 0, "")
	Local $erg = BinaryToString(DllStructGetData(DllStructCreate("byte[" & DllStructGetData($aus, "cb") & "]", DllStructGetData($aus, "pb")), 1), 4)
	DllCall("kernel32.dll", "handle", "LocalFree", "handle", DllStructGetData($aus, "pb"))
	Return $erg
EndFunc

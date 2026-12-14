# BeGe · Berichtsheftgenerator

<img src="docs/BeGe.png" alt="BeGe" width="100">

BeGe erstellt wöchentliche Ausbildungsnachweise. Nummer, Kalenderwoche, Zeitraum und Ausbildungsjahr folgen dem eingetragenen Ausbildungsbeginn. Die erste Nummer gilt für die Woche des Ausbildungsbeginns.

## Webversion für iOS und Linux einschließlich Arch

Den Ordner docs als statische Website über HTTPS bereitstellen, etwa über GitHub Pages aus main und /docs. Auf dem iPhone die veröffentlichte URL in Safari öffnen und bei Bedarf über Teilen zum Home-Bildschirm hinzufügen. Unter Linux lässt sich docs/index.html auch direkt öffnen. Für verlässliche Speicherung empfiehlt sich ein fester Webserver, etwa lokal mit python3 -m http.server 8080 --directory docs und http://localhost:8080.

Die PDF-Ausgabe verwendet ein eigenes A4-Layout nach der Vorlage. Für den Word-Export die leere berichtsheft-woechentlich-1--data.docx auswählen. Nur die vorgesehene Reihenfolge der 13 Formularfelder wird unterstützt. Die Vorlage ist nicht im Repository enthalten. Vor dem Teilen die Dokumenteigenschaften der eigenen Vorlage prüfen.

## Windows

build.cmd auf Windows x64 mit .NET Framework 4.8 ausführen. Die leere Originalvorlage als form.docx neben BeGe.exe ablegen. Für PDF wird LibreOffice oder die Desktopversion von Word benötigt. Lange Texte vor dem Drucken auf abgeschnittene Zeilen prüfen.

## Daten

Vor dem ersten Export Name, Beruf, tatsächlichen Ausbildungsbeginn und Nummer eintragen. Das Datum in der Woche auswählen und Tätigkeiten und Stunden eingeben. Beispiel für den Export ist Berichtsheft_20_KW51.pdf.

Berichte werden lokal verarbeitet. Die Website speichert unverschlüsselte Entwürfe im jeweiligen Browser. Beim Löschen der Websitedaten gehen sie verloren. Die Windows-App speichert in %LOCALAPPDATA%\FiSiBerichtsheft. Es gibt keine Synchronisierung. Regelmäßig exportieren.

## Entwicklung

App.cs enthält die Windows-App, docs/app.js die Browserlogik. Änderungen mit fiktiven Daten testen. Keine persönlichen Berichte hochladen. JSZip und pdf-lib liegen lokal bei. Siehe docs/LICENSE.markdown und docs/LICENSE.md.

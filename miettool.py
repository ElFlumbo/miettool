import sys
import os
import json
import re
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QComboBox, QLabel, QFileDialog, QLineEdit, QMessageBox, QInputDialog,
    QListWidget, QListWidgetItem, QSplitter
)
from PyQt5.QtGui import QTextDocument
from PyQt5.QtPrintSupport import QPrinter
from PyQt5.QtCore import Qt

try:
    from docx import Document
    from docx.shared import Pt, RGBColor

    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("WARNUNG: python-docx nicht installiert. Word-Dateien können nicht gelesen werden.")

DATA_FILE = "daten_mietobjekte_v2.json"
TEXTBAUSTEINE_ORDNER = "textbausteine"
VERSION = "2.0 (Fixed)"


class MietTool(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"Mietvertrag-Tool v{VERSION} - Textbausteine")
        self.resize(1200, 800)

        # Textbausteine-Ordner erstellen falls nicht vorhanden
        self.textbausteine_pfad = os.path.join(
            os.path.dirname(os.path.abspath(sys.argv[0])),
            TEXTBAUSTEINE_ORDNER
        )
        if not os.path.exists(self.textbausteine_pfad):
            os.makedirs(self.textbausteine_pfad)

        self.data = self.load_data()
        self.current_gruppe = ""
        self.current_haus = ""
        self.current_whg = ""

        self.verfuegbare_bausteine = []
        self.lade_verfuegbare_bausteine()

        # GUI-Elemente
        self.gruppenwahl = QComboBox()
        self.gruppenwahl.setMinimumWidth(250)
        self.hauswahl = QComboBox()
        self.hauswahl.setMinimumWidth(250)
        self.whgwahl = QComboBox()
        self.whgwahl.setMinimumWidth(250)

        self.neue_gruppe_feld = QLineEdit()
        self.neues_haus_feld = QLineEdit()
        self.neue_whg_feld = QLineEdit()

        self.verfuegbare_liste = QListWidget()
        self.zugeordnete_liste = QListWidget()

        self.init_ui()

    def init_ui(self):
        main_layout = QHBoxLayout()

        # Linke Seite - Hierarchie
        left_widget = QWidget()
        left_layout = QVBoxLayout()

        left_layout.addWidget(QLabel("<b>Verwaltung</b>"))

        # Gruppenauswahl
        gruppen_layout = QVBoxLayout()
        gruppen_layout.addWidget(QLabel("Gruppe:"))
        gruppen_layout.addWidget(self.gruppenwahl)
        gruppe_btn_layout = QHBoxLayout()
        self.neue_gruppe_feld.setPlaceholderText("Neue Gruppe")
        gruppe_btn_layout.addWidget(self.neue_gruppe_feld)
        gruppe_add = QPushButton("+")
        gruppe_add.clicked.connect(self.gruppe_hinzufuegen)
        gruppe_btn_layout.addWidget(gruppe_add)
        gruppe_delete = QPushButton("Löschen")
        gruppe_delete.clicked.connect(self.gruppe_loeschen)
        gruppe_btn_layout.addWidget(gruppe_delete)
        gruppen_layout.addLayout(gruppe_btn_layout)
        left_layout.addLayout(gruppen_layout)

        # Hausauswahl
        haus_layout = QVBoxLayout()
        haus_layout.addWidget(QLabel("Haus:"))
        haus_layout.addWidget(self.hauswahl)
        haus_btn_layout = QHBoxLayout()
        self.neues_haus_feld.setPlaceholderText("Neues Haus")
        haus_btn_layout.addWidget(self.neues_haus_feld)
        haus_add = QPushButton("+")
        haus_add.clicked.connect(self.haus_hinzufuegen)
        haus_btn_layout.addWidget(haus_add)
        haus_delete = QPushButton("Löschen")
        haus_delete.clicked.connect(self.haus_loeschen)
        haus_btn_layout.addWidget(haus_delete)
        haus_move = QPushButton("Verschieben")
        haus_move.clicked.connect(self.haus_verschieben)
        haus_btn_layout.addWidget(haus_move)
        haus_layout.addLayout(haus_btn_layout)
        left_layout.addLayout(haus_layout)

        # Wohnungswahl
        whg_layout = QVBoxLayout()
        whg_layout.addWidget(QLabel("Wohnung:"))
        whg_layout.addWidget(self.whgwahl)
        whg_btn_layout = QHBoxLayout()
        self.neue_whg_feld.setPlaceholderText("Neue Wohnung")
        whg_btn_layout.addWidget(self.neue_whg_feld)
        whg_add = QPushButton("+")
        whg_add.clicked.connect(self.whg_hinzufuegen)
        whg_btn_layout.addWidget(whg_add)
        whg_delete = QPushButton("Löschen")
        whg_delete.clicked.connect(self.whg_loeschen)
        whg_btn_layout.addWidget(whg_delete)
        whg_layout.addLayout(whg_btn_layout)
        left_layout.addLayout(whg_layout)

        left_layout.addStretch()

        # Export-Buttons
        export_layout = QVBoxLayout()
        export_layout.addWidget(QLabel("<b>PDF Export</b>"))

        pdf_btn = QPushButton("Einzelnes PDF")
        pdf_btn.clicked.connect(self.export_pdf)
        export_layout.addWidget(pdf_btn)

        pdf_haus_btn = QPushButton("Alle Wohnungen")
        pdf_haus_btn.clicked.connect(self.export_alle_wohnungen)
        export_layout.addWidget(pdf_haus_btn)

        pdf_gruppe_btn = QPushButton("Ganze Gruppe")
        pdf_gruppe_btn.clicked.connect(self.export_ganze_gruppe)
        export_layout.addWidget(pdf_gruppe_btn)

        left_layout.addLayout(export_layout)

        left_widget.setLayout(left_layout)
        left_widget.setMaximumWidth(350)

        # Rechte Seite - Textbausteine
        right_widget = QWidget()
        right_layout = QVBoxLayout()

        right_layout.addWidget(QLabel("<b>Textbausteine</b>"))

        # Info-Label
        info_label = QLabel(f"Word-Dateien im Ordner: {TEXTBAUSTEINE_ORDNER}/")
        info_label.setStyleSheet("color: gray; font-size: 10px;")
        right_layout.addWidget(info_label)

        # Verfügbare Bausteine
        right_layout.addWidget(QLabel("Verfügbare Bausteine:"))
        self.verfuegbare_liste.setSelectionMode(QListWidget.ExtendedSelection)
        right_layout.addWidget(self.verfuegbare_liste)

        hinzufuegen_btn = QPushButton("→ Hinzufügen →")
        hinzufuegen_btn.clicked.connect(self.bausteine_hinzufuegen)
        right_layout.addWidget(hinzufuegen_btn)

        # Zugeordnete Bausteine
        right_layout.addWidget(QLabel("Zugeordnete Bausteine (für aktuell gewähltes Objekt):"))
        self.zugeordnete_liste.setSelectionMode(QListWidget.SingleSelection)
        right_layout.addWidget(self.zugeordnete_liste)

        # Sortier-Buttons
        sortier_layout = QHBoxLayout()
        auf_btn = QPushButton("↑ Nach oben")
        auf_btn.clicked.connect(self.baustein_nach_oben)
        sortier_layout.addWidget(auf_btn)

        ab_btn = QPushButton("↓ Nach unten")
        ab_btn.clicked.connect(self.baustein_nach_unten)
        sortier_layout.addWidget(ab_btn)

        entfernen_btn = QPushButton("✖ Entfernen")
        entfernen_btn.clicked.connect(self.baustein_entfernen)
        sortier_layout.addWidget(entfernen_btn)

        right_layout.addLayout(sortier_layout)

        # Aktualisieren-Button
        aktualisieren_btn = QPushButton("🔄 Bausteine neu laden")
        aktualisieren_btn.clicked.connect(self.bausteine_aktualisieren)
        right_layout.addWidget(aktualisieren_btn)

        right_widget.setLayout(right_layout)

        # Splitter für flexible Größen
        splitter = QSplitter(Qt.Horizontal)
        splitter.addWidget(left_widget)
        splitter.addWidget(right_widget)
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 2)

        main_layout.addWidget(splitter)
        self.setLayout(main_layout)

        # ========== KRITISCHE ÄNDERUNG: Signals NACH initialem Laden verbinden ==========
        # Initial laden OHNE Signal-Verbindung
        self.update_gruppenliste()
        self.update_verfuegbare_bausteine()

        # JETZT erst Event-Handler verbinden (verhindert Rekursion beim initialen Laden)
        self.gruppenwahl.currentTextChanged.connect(self.auswahl_geaendert)
        self.hauswahl.currentTextChanged.connect(self.auswahl_geaendert)
        self.whgwahl.currentTextChanged.connect(self.auswahl_geaendert)

    def lade_verfuegbare_bausteine(self):
        """Lädt alle Word-Dateien aus dem Textbausteine-Ordner"""
        self.verfuegbare_bausteine = []

        if not os.path.exists(self.textbausteine_pfad):
            return

        for datei in os.listdir(self.textbausteine_pfad):
            if datei.endswith('.docx') or datei.endswith('.doc'):
                # Dateiname ohne Extension
                name = os.path.splitext(datei)[0]
                self.verfuegbare_bausteine.append(name)

        self.verfuegbare_bausteine.sort()

    def update_verfuegbare_bausteine(self):
        """Aktualisiert die Liste der verfügbaren Bausteine in der GUI"""
        self.verfuegbare_liste.clear()
        for baustein in self.verfuegbare_bausteine:
            self.verfuegbare_liste.addItem(baustein)

    def bausteine_aktualisieren(self):
        """Lädt Bausteine neu aus dem Ordner"""
        self.lade_verfuegbare_bausteine()
        self.update_verfuegbare_bausteine()
        QMessageBox.information(self, "Aktualisiert", f"{len(self.verfuegbare_bausteine)} Textbausteine gefunden.")

    def get_geschoss_sort_key(self, wohnung):
        """Extrahiert Geschoss aus Wohnungsname für Sortierung"""
        wohnung_lower = wohnung.lower()

        if any(x in wohnung_lower for x in ['kg', 'keller', 'kellergeschoss']):
            return (0, wohnung)
        if any(x in wohnung_lower for x in ['eg', 'erdgeschoss']):
            return (1, wohnung)
        if any(x in wohnung_lower for x in ['dg', 'dachgeschoss']):
            return (999, wohnung)

        match = re.search(r'(\d+)\.?\s*og', wohnung_lower)
        if match:
            geschoss_nr = int(match.group(1))
            return (geschoss_nr + 1, wohnung)

        return (500, wohnung)

    def gruppe_hinzufuegen(self):
        name = self.neue_gruppe_feld.text().strip()
        if not name:
            QMessageBox.warning(self, "Fehler", "Bitte geben Sie einen Gruppennamen ein.")
            return

        if "_gruppen" not in self.data:
            self.data["_gruppen"] = {}

        if name in self.data["_gruppen"]:
            QMessageBox.warning(self, "Fehler", "Gruppe existiert bereits.")
            return

        self.data["_gruppen"][name] = {
            "_bausteine": [],
            "_haeuser": {}
        }

        self.update_gruppenliste()
        self.gruppenwahl.setCurrentText(name)
        self.auswahl_geaendert()

        self.neue_gruppe_feld.clear()
        self.save_data()
        QMessageBox.information(self, "Erfolg", f"Gruppe '{name}' wurde hinzugefügt.")

    def gruppe_loeschen(self):
        gruppe = self.gruppenwahl.currentText()
        if not gruppe or gruppe == "(Keine Gruppe)":
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie eine Gruppe zum Löschen aus.")
            return

        reply = QMessageBox.question(
            self,
            "Gruppe löschen",
            f"Möchten Sie die Gruppe '{gruppe}' wirklich löschen?\nAlle Häuser gehen verloren!",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if reply == QMessageBox.Yes:
            if "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
                del self.data["_gruppen"][gruppe]

            self.update_gruppenliste()
            self.auswahl_geaendert()

            self.save_data()
            QMessageBox.information(self, "Gelöscht", f"Gruppe '{gruppe}' wurde gelöscht.")

    def haus_hinzufuegen(self):
        gruppe = self.gruppenwahl.currentText()
        name = self.neues_haus_feld.text().strip()

        if not name:
            QMessageBox.warning(self, "Fehler", "Bitte geben Sie einen Hausnamen ein.")
            return

        # Haus ohne Gruppe
        if not gruppe or gruppe == "(Keine Gruppe)":
            if name in self.data and not name.startswith("_"):
                QMessageBox.warning(self, "Fehler", "Haus existiert bereits.")
                return

            self.data[name] = {
                "_bausteine": [],
                "_wohnungen": {}
            }
            success_msg = f"Haus '{name}' wurde ohne Gruppe hinzugefügt."
        else:
            if name in self.data["_gruppen"][gruppe]["_haeuser"]:
                QMessageBox.warning(self, "Fehler", "Haus existiert bereits in dieser Gruppe.")
                return

            self.data["_gruppen"][gruppe]["_haeuser"][name] = {
                "_bausteine": [],
                "_wohnungen": {}
            }
            success_msg = f"Haus '{name}' wurde zur Gruppe '{gruppe}' hinzugefügt."

        self.update_hausliste()
        self.hauswahl.setCurrentText(name)
        self.auswahl_geaendert()

        self.neues_haus_feld.clear()
        self.save_data()
        QMessageBox.information(self, "Erfolg", success_msg)

    def haus_loeschen(self):
        gruppe = self.gruppenwahl.currentText()
        haus = self.hauswahl.currentText()

        if not haus:
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie ein Haus zum Löschen aus.")
            return

        reply = QMessageBox.question(
            self,
            "Haus löschen",
            f"Möchten Sie das Haus '{haus}' wirklich löschen?\nAlle Wohnungen gehen verloren!",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if reply == QMessageBox.Yes:
            if not gruppe or gruppe == "(Keine Gruppe)":
                if haus in self.data and not haus.startswith("_"):
                    del self.data[haus]
            else:
                if "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
                    if haus in self.data["_gruppen"][gruppe]["_haeuser"]:
                        del self.data["_gruppen"][gruppe]["_haeuser"][haus]

            self.update_hausliste()
            self.auswahl_geaendert()

            self.save_data()
            QMessageBox.information(self, "Gelöscht", f"Haus '{haus}' wurde gelöscht.")

    def haus_verschieben(self):
        aktuelle_gruppe = self.gruppenwahl.currentText()
        haus = self.hauswahl.currentText()

        if not haus:
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie ein Haus zum Verschieben aus.")
            return

        gruppen_liste = []
        if aktuelle_gruppe and aktuelle_gruppe != "(Keine Gruppe)":
            gruppen_liste.append("(Keine Gruppe)")

        if "_gruppen" in self.data:
            for gruppe in sorted(self.data["_gruppen"].keys()):
                if gruppe != aktuelle_gruppe:
                    gruppen_liste.append(gruppe)

        if not gruppen_liste:
            QMessageBox.information(self, "Info", "Keine anderen Gruppen verfügbar.")
            return

        ziel_gruppe, ok = QInputDialog.getItem(
            self,
            "Haus verschieben",
            f"Haus '{haus}' verschieben nach:",
            gruppen_liste,
            0,
            False
        )

        if not ok:
            return

        try:
            if not aktuelle_gruppe or aktuelle_gruppe == "(Keine Gruppe)":
                haus_daten = self.data[haus].copy()
                del self.data[haus]
            else:
                haus_daten = self.data["_gruppen"][aktuelle_gruppe]["_haeuser"][haus].copy()
                del self.data["_gruppen"][aktuelle_gruppe]["_haeuser"][haus]

            if ziel_gruppe == "(Keine Gruppe)":
                self.data[haus] = haus_daten
                self.gruppenwahl.setCurrentText("(Keine Gruppe)")
            else:
                self.data["_gruppen"][ziel_gruppe]["_haeuser"][haus] = haus_daten
                self.gruppenwahl.setCurrentText(ziel_gruppe)

            self.save_data()
            QMessageBox.information(self, "Erfolg", f"Haus '{haus}' wurde nach '{ziel_gruppe}' verschoben.")

        except Exception as e:
            QMessageBox.critical(self, "Fehler", f"Fehler beim Verschieben:\n{str(e)}")

    def whg_hinzufuegen(self):
        gruppe = self.gruppenwahl.currentText()
        haus = self.hauswahl.currentText()
        whg = self.neue_whg_feld.text().strip()

        if not haus:
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie zuerst ein Haus aus.")
            return

        if not whg:
            QMessageBox.warning(self, "Fehler", "Bitte geben Sie eine Wohnungsbezeichnung ein.")
            return

        if not gruppe or gruppe == "(Keine Gruppe)":
            if haus in self.data and not haus.startswith("_"):
                if whg in self.data[haus]["_wohnungen"]:
                    QMessageBox.warning(self, "Fehler", "Wohnung existiert bereits.")
                    return
                self.data[haus]["_wohnungen"][whg] = {"_bausteine": []}
        else:
            if whg in self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"]:
                QMessageBox.warning(self, "Fehler", "Wohnung existiert bereits.")
                return
            self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"][whg] = {"_bausteine": []}

        self.update_whgliste()
        self.whgwahl.setCurrentText(whg)
        self.auswahl_geaendert()

        self.neue_whg_feld.clear()
        self.save_data()
        QMessageBox.information(self, "Erfolg", f"Wohnung '{whg}' wurde hinzugefügt.")

    def whg_loeschen(self):
        gruppe = self.gruppenwahl.currentText()
        haus = self.hauswahl.currentText()
        whg = self.whgwahl.currentText()

        if not haus or not whg:
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie Haus und Wohnung zum Löschen aus.")
            return

        reply = QMessageBox.question(
            self,
            "Wohnung löschen",
            f"Möchten Sie die Wohnung '{whg}' wirklich löschen?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if reply == QMessageBox.Yes:
            if not gruppe or gruppe == "(Keine Gruppe)":
                if haus in self.data and not haus.startswith("_"):
                    if whg in self.data[haus]["_wohnungen"]:
                        del self.data[haus]["_wohnungen"][whg]
            else:
                if ("_gruppen" in self.data and gruppe in self.data["_gruppen"] and
                        haus in self.data["_gruppen"][gruppe]["_haeuser"]):
                    if whg in self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"]:
                        del self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"][whg]

            self.update_whgliste()
            self.auswahl_geaendert()

            self.save_data()
            QMessageBox.information(self, "Gelöscht", f"Wohnung '{whg}' wurde gelöscht.")

    def auswahl_geaendert(self, text=None):
        """Wird aufgerufen wenn Gruppe/Haus/Wohnung sich ändert

        Args:
            text: Optional - wird von PyQt Signal übergeben, aber nicht verwendet
        """
        self.current_gruppe = self.gruppenwahl.currentText()
        if self.current_gruppe == "(Keine Gruppe)":
            self.current_gruppe = ""

        self.current_haus = self.hauswahl.currentText()
        if self.current_haus == "(Alle Häuser)":
            self.current_haus = ""

        self.current_whg = self.whgwahl.currentText()
        if self.current_whg == "(Alle Wohnungen)":
            self.current_whg = ""

        # Listen aktualisieren
        if self.gruppenwahl.currentText():
            self.update_hausliste()
        if self.hauswahl.currentText() and self.hauswahl.currentText() != "(Alle Häuser)":
            self.update_whgliste()

        self.update_zugeordnete_bausteine()

    def update_gruppenliste(self):
        """Aktualisiert die Gruppenliste"""
        self.gruppenwahl.blockSignals(True)  # Verhindert Rekursion
        current = self.gruppenwahl.currentText()
        self.gruppenwahl.clear()

        self.gruppenwahl.addItem("(Keine Gruppe)")

        if "_gruppen" in self.data:
            for gruppe in sorted(self.data["_gruppen"].keys()):
                self.gruppenwahl.addItem(gruppe)

        if current:
            index = self.gruppenwahl.findText(current)
            if index >= 0:
                self.gruppenwahl.setCurrentIndex(index)

        self.gruppenwahl.blockSignals(False)

    def update_hausliste(self):
        """Aktualisiert die Hausliste"""
        self.hauswahl.blockSignals(True)  # Verhindert Rekursion
        current = self.hauswahl.currentText()
        self.hauswahl.clear()

        gruppe = self.gruppenwahl.currentText()

        # Füge "(Alle Häuser)" als ersten Eintrag hinzu
        self.hauswahl.addItem("(Alle Häuser)")

        if not gruppe or gruppe == "(Keine Gruppe)":
            haeuser = [key for key in self.data.keys() if not key.startswith("_")]
            self.hauswahl.addItems(sorted(haeuser))
        else:
            if "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
                haeuser = sorted(self.data["_gruppen"][gruppe]["_haeuser"].keys())
                self.hauswahl.addItems(haeuser)

        if current:
            index = self.hauswahl.findText(current)
            if index >= 0:
                self.hauswahl.setCurrentIndex(index)

        self.hauswahl.blockSignals(False)

    def update_whgliste(self):
        """Aktualisiert die Wohnungsliste"""
        self.whgwahl.blockSignals(True)  # Verhindert Rekursion
        current = self.whgwahl.currentText()
        self.whgwahl.clear()

        gruppe = self.gruppenwahl.currentText()
        haus = self.hauswahl.currentText()

        # Füge "(Alle Wohnungen)" als ersten Eintrag hinzu
        self.whgwahl.addItem("(Alle Wohnungen)")

        if (not gruppe or gruppe == "(Keine Gruppe)") and haus and haus in self.data and not haus.startswith("_"):
            wohnungen = list(self.data[haus]["_wohnungen"].keys())
            wohnungen_sorted = sorted(wohnungen, key=self.get_geschoss_sort_key)
            self.whgwahl.addItems(wohnungen_sorted)
        elif (gruppe and gruppe != "(Keine Gruppe)" and haus and "_gruppen" in self.data and
              gruppe in self.data["_gruppen"] and
              haus in self.data["_gruppen"][gruppe]["_haeuser"]):
            wohnungen = list(self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"].keys())
            wohnungen_sorted = sorted(wohnungen, key=self.get_geschoss_sort_key)
            self.whgwahl.addItems(wohnungen_sorted)

        if current:
            index = self.whgwahl.findText(current)
            if index >= 0:
                self.whgwahl.setCurrentIndex(index)

        self.whgwahl.blockSignals(False)

    def get_aktuelle_bausteine(self):
        """Gibt die Bausteine des aktuell gewählten Objekts zurück"""
        gruppe = self.current_gruppe
        haus = self.current_haus
        whg = self.current_whg

        # Wohnung ausgewählt
        if whg and haus:
            if not gruppe and haus in self.data and not haus.startswith("_"):
                if whg in self.data[haus]["_wohnungen"]:
                    return self.data[haus]["_wohnungen"][whg].get("_bausteine", [])
            elif gruppe and "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
                if haus in self.data["_gruppen"][gruppe]["_haeuser"]:
                    if whg in self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"]:
                        return self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"][whg].get("_bausteine", [])

        # Nur Haus ausgewählt
        elif haus:
            if not gruppe and haus in self.data and not haus.startswith("_"):
                return self.data[haus].get("_bausteine", [])
            elif gruppe and "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
                if haus in self.data["_gruppen"][gruppe]["_haeuser"]:
                    return self.data["_gruppen"][gruppe]["_haeuser"][haus].get("_bausteine", [])

        # Nur Gruppe ausgewählt
        elif gruppe and "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
            return self.data["_gruppen"][gruppe].get("_bausteine", [])

        return []

    def set_aktuelle_bausteine(self, bausteine):
        """Setzt die Bausteine des aktuell gewählten Objekts"""
        gruppe = self.current_gruppe
        haus = self.current_haus
        whg = self.current_whg

        # Wohnung ausgewählt
        if whg and haus:
            if not gruppe and haus in self.data and not haus.startswith("_"):
                if whg in self.data[haus]["_wohnungen"]:
                    self.data[haus]["_wohnungen"][whg]["_bausteine"] = bausteine
            elif gruppe and "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
                if haus in self.data["_gruppen"][gruppe]["_haeuser"]:
                    if whg in self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"]:
                        self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"][whg]["_bausteine"] = bausteine

        # Nur Haus ausgewählt
        elif haus:
            if not gruppe and haus in self.data and not haus.startswith("_"):
                self.data[haus]["_bausteine"] = bausteine
            elif gruppe and "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
                if haus in self.data["_gruppen"][gruppe]["_haeuser"]:
                    self.data["_gruppen"][gruppe]["_haeuser"][haus]["_bausteine"] = bausteine

        # Nur Gruppe ausgewählt
        elif gruppe and "_gruppen" in self.data and gruppe in self.data["_gruppen"]:
            self.data["_gruppen"][gruppe]["_bausteine"] = bausteine

    def update_zugeordnete_bausteine(self):
        """Aktualisiert die Liste der zugeordneten Bausteine"""
        self.zugeordnete_liste.clear()
        bausteine = self.get_aktuelle_bausteine()

        for i, baustein in enumerate(bausteine, 1):
            self.zugeordnete_liste.addItem(f"{i}. {baustein}")

    def bausteine_hinzufuegen(self):
        """Fügt ausgewählte Bausteine hinzu"""
        ausgewaehlte = self.verfuegbare_liste.selectedItems()
        if not ausgewaehlte:
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie mindestens einen Baustein aus.")
            return

        if not self.current_gruppe and not self.current_haus:
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie zuerst ein Objekt (Gruppe/Haus/Wohnung) aus.")
            return

        aktuelle_bausteine = self.get_aktuelle_bausteine()

        for item in ausgewaehlte:
            baustein_name = item.text()
            if baustein_name not in aktuelle_bausteine:
                aktuelle_bausteine.append(baustein_name)

        self.set_aktuelle_bausteine(aktuelle_bausteine)
        self.update_zugeordnete_bausteine()
        self.save_data()

    def baustein_nach_oben(self):
        """Verschiebt ausgewählten Baustein nach oben"""
        current_row = self.zugeordnete_liste.currentRow()
        if current_row <= 0:
            return

        bausteine = self.get_aktuelle_bausteine()
        bausteine[current_row], bausteine[current_row - 1] = bausteine[current_row - 1], bausteine[current_row]

        self.set_aktuelle_bausteine(bausteine)
        self.update_zugeordnete_bausteine()
        self.zugeordnete_liste.setCurrentRow(current_row - 1)
        self.save_data()

    def baustein_nach_unten(self):
        """Verschiebt ausgewählten Baustein nach unten"""
        bausteine = self.get_aktuelle_bausteine()
        current_row = self.zugeordnete_liste.currentRow()

        if current_row < 0 or current_row >= len(bausteine) - 1:
            return

        bausteine[current_row], bausteine[current_row + 1] = bausteine[current_row + 1], bausteine[current_row]

        self.set_aktuelle_bausteine(bausteine)
        self.update_zugeordnete_bausteine()
        self.zugeordnete_liste.setCurrentRow(current_row + 1)
        self.save_data()

    def baustein_entfernen(self):
        """Entfernt ausgewählten Baustein"""
        current_row = self.zugeordnete_liste.currentRow()
        if current_row < 0:
            return

        bausteine = self.get_aktuelle_bausteine()
        del bausteine[current_row]

        self.set_aktuelle_bausteine(bausteine)
        self.update_zugeordnete_bausteine()
        self.save_data()

    def lade_word_datei_als_html(self, baustein_name):
        """Lädt eine Word-Datei und konvertiert sie zu HTML"""
        if not DOCX_AVAILABLE:
            return f"<p><b>{baustein_name}</b></p><p>python-docx nicht installiert</p>"

        # Suche nach .docx und .doc
        for ext in ['.docx', '.doc']:
            pfad = os.path.join(self.textbausteine_pfad, baustein_name + ext)
            if os.path.exists(pfad):
                try:
                    doc = Document(pfad)
                    html_parts = []

                    for para in doc.paragraphs:
                        if not para.text.strip():
                            continue

                        # Einfache HTML-Konvertierung
                        text = para.text
                        style = ""

                        # Formatierung (vereinfacht)
                        if para.runs:
                            first_run = para.runs[0]
                            if first_run.bold:
                                text = f"<b>{text}</b>"
                            if first_run.italic:
                                text = f"<i>{text}</i>"
                            if first_run.underline:
                                text = f"<u>{text}</u>"

                        html_parts.append(f"<p>{text}</p>")

                    return "\n".join(html_parts)

                except Exception as e:
                    return f"<p><b>{baustein_name}</b></p><p>Fehler beim Laden: {str(e)}</p>"

        return f"<p><b>{baustein_name}</b></p><p>Datei nicht gefunden</p>"

    def get_alle_bausteine_fuer_objekt(self, gruppe_name, haus_name, whg_name):
        """Sammelt alle Bausteine (Vererbung: Gruppe → Haus → Wohnung)"""
        alle_bausteine = []

        # Gruppen-Bausteine
        if gruppe_name and gruppe_name != "(Keine Gruppe)" and "_gruppen" in self.data:
            if gruppe_name in self.data["_gruppen"]:
                alle_bausteine.extend(self.data["_gruppen"][gruppe_name].get("_bausteine", []))

        # Haus-Bausteine
        if haus_name:
            if not gruppe_name or gruppe_name == "(Keine Gruppe)":
                if haus_name in self.data and not haus_name.startswith("_"):
                    alle_bausteine.extend(self.data[haus_name].get("_bausteine", []))
            else:
                if "_gruppen" in self.data and gruppe_name in self.data["_gruppen"]:
                    if haus_name in self.data["_gruppen"][gruppe_name]["_haeuser"]:
                        alle_bausteine.extend(
                            self.data["_gruppen"][gruppe_name]["_haeuser"][haus_name].get("_bausteine", []))

        # Wohnungs-Bausteine
        if whg_name and haus_name:
            if not gruppe_name or gruppe_name == "(Keine Gruppe)":
                if haus_name in self.data and not haus_name.startswith("_"):
                    if whg_name in self.data[haus_name]["_wohnungen"]:
                        alle_bausteine.extend(self.data[haus_name]["_wohnungen"][whg_name].get("_bausteine", []))
            else:
                if "_gruppen" in self.data and gruppe_name in self.data["_gruppen"]:
                    if haus_name in self.data["_gruppen"][gruppe_name]["_haeuser"]:
                        if whg_name in self.data["_gruppen"][gruppe_name]["_haeuser"][haus_name]["_wohnungen"]:
                            alle_bausteine.extend(
                                self.data["_gruppen"][gruppe_name]["_haeuser"][haus_name]["_wohnungen"][whg_name].get(
                                    "_bausteine", []))

        return alle_bausteine

    def erstelle_pdf(self, gruppe_name, haus_name, whg_name, dateiname):
        """Erstellt ein PDF mit Textbausteinen"""
        try:
            # Überschrift
            if whg_name:
                titel = f"Zusatzvereinbarung für das Objekt<br>{whg_name}, {haus_name}"
            else:
                titel = f"Zusatzvereinbarung für das Objekt<br>{haus_name}"

            ueberschrift = f"""
<table width="100%" cellpadding="0" cellspacing="0">
    <tr>
        <td align="center">
            <h1 style="font-size: 18pt; font-weight: bold; margin: 0; line-height: 1.4;">
                {titel}
            </h1>
        </td>
    </tr>
</table>
<br><br><br>
"""

            # Bausteine sammeln und laden
            bausteine = self.get_alle_bausteine_fuer_objekt(gruppe_name, haus_name, whg_name)

            if not bausteine:
                gesamt_html = ueberschrift + "<p>Keine Textbausteine zugeordnet.</p>"
            else:
                baustein_htmls = []
                for i, baustein_name in enumerate(bausteine, 1):
                    baustein_html = self.lade_word_datei_als_html(baustein_name)
                    # Nummerierung hinzufügen
                    baustein_htmls.append(f"<h3>{i}.</h3>{baustein_html}")

                gesamt_html = ueberschrift + "<br>".join(baustein_htmls)

            # PDF erstellen
            doc = QTextDocument()
            doc.setHtml(gesamt_html)

            printer = QPrinter()
            printer.setOutputFormat(QPrinter.PdfFormat)
            printer.setOutputFileName(dateiname)
            printer.setPageSize(QPrinter.A4)

            doc.print_(printer)
            return True

        except Exception as e:
            print(f"Fehler beim Erstellen von PDF {dateiname}: {e}")
            return False

    def export_pdf(self):
        gruppe = self.gruppenwahl.currentText()
        haus = self.hauswahl.currentText()
        whg = self.whgwahl.currentText()

        # Behandle "(Alle Häuser)" als "kein Haus ausgewählt"
        if not haus or haus == "(Alle Häuser)":
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie ein spezifisches Haus aus.")
            return

        # Behandle "(Alle Wohnungen)" als "keine Wohnung ausgewählt"
        if whg == "(Alle Wohnungen)":
            whg = ""

        if not whg:
            reply = QMessageBox.question(
                self,
                "Ohne Wohnung",
                f"Möchten Sie ein PDF nur für das Haus '{haus}' erstellen?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes
            )
            if reply != QMessageBox.Yes:
                return

        exe_path = os.path.dirname(os.path.abspath(sys.argv[0]))
        if whg:
            default_name = os.path.join(exe_path, f"Zusatzseite_{haus}_{whg}.pdf")
        else:
            default_name = os.path.join(exe_path, f"Zusatzseite_{haus}.pdf")

        dateiname, _ = QFileDialog.getSaveFileName(
            self,
            "PDF speichern unter",
            default_name,
            "PDF-Dateien (*.pdf)"
        )

        if not dateiname:
            return

        if self.erstelle_pdf(gruppe, haus, whg, dateiname):
            QMessageBox.information(self, "Erfolg", f"PDF wurde erfolgreich gespeichert:\n{dateiname}")
        else:
            QMessageBox.critical(self, "Fehler", "Fehler beim Erstellen der PDF!")

    def export_alle_wohnungen(self):
        gruppe = self.gruppenwahl.currentText()
        haus = self.hauswahl.currentText()

        # Behandle "(Alle Häuser)" als "kein Haus ausgewählt"
        if not haus or haus == "(Alle Häuser)":
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie ein spezifisches Haus aus.")
            return

        # Wohnungen ermitteln
        wohnungen = []
        if not gruppe or gruppe == "(Keine Gruppe)":
            if haus in self.data and not haus.startswith("_"):
                wohnungen = list(self.data[haus]["_wohnungen"].keys())
        else:
            if ("_gruppen" in self.data and gruppe in self.data["_gruppen"] and
                    haus in self.data["_gruppen"][gruppe]["_haeuser"]):
                wohnungen = list(self.data["_gruppen"][gruppe]["_haeuser"][haus]["_wohnungen"].keys())

        if not wohnungen:
            QMessageBox.information(self, "Info", f"Haus '{haus}' hat keine Wohnungen.")
            return

        exe_path = os.path.dirname(os.path.abspath(sys.argv[0]))
        ordner = QFileDialog.getExistingDirectory(self, "Ordner für PDFs wählen", exe_path)

        if not ordner:
            return

        erfolge = 0
        fehler = 0
        for whg in sorted(wohnungen, key=self.get_geschoss_sort_key):
            dateiname = os.path.join(ordner, f"Zusatzseite_{haus}_{whg}.pdf")
            if self.erstelle_pdf(gruppe, haus, whg, dateiname):
                erfolge += 1
            else:
                fehler += 1

        QMessageBox.information(self, "Fertig", f"PDFs erstellt:\n{erfolge} erfolgreich, {fehler} Fehler")

    def export_ganze_gruppe(self):
        gruppe = self.gruppenwahl.currentText()

        if not gruppe or gruppe == "(Keine Gruppe)":
            QMessageBox.warning(self, "Fehler", "Bitte wählen Sie eine Gruppe aus.")
            return

        if "_gruppen" not in self.data or gruppe not in self.data["_gruppen"]:
            QMessageBox.warning(self, "Fehler", "Gruppe existiert nicht.")
            return

        haeuser = self.data["_gruppen"][gruppe]["_haeuser"]
        if not haeuser:
            QMessageBox.information(self, "Info", f"Gruppe '{gruppe}' hat keine Häuser.")
            return

        exe_path = os.path.dirname(os.path.abspath(sys.argv[0]))
        ordner = QFileDialog.getExistingDirectory(self, "Ordner für PDFs wählen", exe_path)

        if not ordner:
            return

        erfolge = 0
        fehler = 0

        for haus_name in sorted(haeuser.keys()):
            wohnungen = haeuser[haus_name]["_wohnungen"]

            if wohnungen:
                for whg_name in sorted(wohnungen.keys(), key=self.get_geschoss_sort_key):
                    dateiname = os.path.join(ordner, f"Zusatzseite_{haus_name}_{whg_name}.pdf")
                    if self.erstelle_pdf(gruppe, haus_name, whg_name, dateiname):
                        erfolge += 1
                    else:
                        fehler += 1
            else:
                dateiname = os.path.join(ordner, f"Zusatzseite_{haus_name}.pdf")
                if self.erstelle_pdf(gruppe, haus_name, None, dateiname):
                    erfolge += 1
                else:
                    fehler += 1

        QMessageBox.information(self, "Fertig", f"PDFs erstellt:\n{erfolge} erfolgreich, {fehler} Fehler")

    def load_data(self):
        try:
            if os.path.exists(DATA_FILE):
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
        except Exception as e:
            QMessageBox.warning(self, "Warnung", f"Fehler beim Laden der Daten:\n{str(e)}")
        return {}

    def save_data(self):
        try:
            with open(DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(self.data, f, indent=2, ensure_ascii=False)
        except Exception as e:
            QMessageBox.critical(self, "Fehler", f"Fehler beim Speichern:\n{str(e)}")

    def closeEvent(self, event):
        self.save_data()
        event.accept()


if __name__ == "__main__":
    app = QApplication(sys.argv)

    if not DOCX_AVAILABLE:
        msg = QMessageBox()
        msg.setIcon(QMessageBox.Warning)
        msg.setWindowTitle("Bibliothek fehlt")
        msg.setText("python-docx ist nicht installiert!")
        msg.setInformativeText("Bitte installieren Sie python-docx:\npip install python-docx")
        msg.exec_()

    win = MietTool()
    win.show()
    sys.exit(app.exec_())
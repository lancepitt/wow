"""Makro-Teil (vbaProject.bin) der Excel-Berichte, komplett in Python erzeugt (ohne Excel).

Der Bericht enthält zwei Makros:
  - `FilterZuruecksetzen` hängt an den Knöpfen „Filter zurücksetzen“ im Dashboard KST und in Trends KST und setzt auf dem
    Blatt, auf dem der Knopf geklickt wurde, alle Häkchen der Filterleiste auf FALSCH (Name `FilterHaken`, gilt nur für dieses
    Blatt) und die Felder Zeitraum von/bis auf leer (Name `FilterZeit`).
  - `Workbook_SheetSelectionChange` (Modul ThisWorkbook) läuft, wenn eine Zelle gewählt wird. Ist es der Text einer Kachel
    (Name `FilterKacheln`), schaltet es das Häkchen links daneben um (die Häkchen selbst gehen auch ohne Makro); ist es die
    Überschrift einer Gruppe (Name `FilterKoepfe`), setzt es die Häkchen in den Zeilen der Gruppe auf FALSCH (Zeilen stehen
    in der Zelle ZUSTAND Spalten rechts der Überschrift, z. B. "20:23"). Danach wählt es die Randzelle links in derselben
    Zeile (Name `FilterRand`), damit ein zweiter Klick auf dieselbe Kachel wieder auslöst.
  - `HinweisAktualisieren` (Modul QuickChecks) läuft beim Öffnen und nach jeder Neuberechnung (Workbook_Open,
    Workbook_SheetCalculate). Steht im Rechenblatt ein Hinweistext (Name `HinweisText`, nur solange die Auswahl im
    Dashboard KST weniger als Mind Befragte hat), legt es mitten auf das Dashboard (Name `HinweisFlaeche`) ein dunkelblaues
    Feld mit runden Ecken, leicht schräg, weißer Schrift und einem großen Ausrufezeichen links; ist der Text leer, entfernt
    es das Feld wieder. Ohne die beiden Namen (Bankbericht) tut es nichts.
Sonst ändern die Makros nichts. Sie greifen auf keine Dateien, kein Netz und keine anderen Blätter zu.

Aufbau nach den offenen Microsoft-Spezifikationen MS-CFB (Verbunddatei) und MS-OVBA (VBA-Projekt). Das Projekt enthält
nur den Quelltext, keinen kompilierten Teil (Version 0xFFFF in _VBA_PROJECT): Excel übersetzt das Makro beim ersten Öffnen
selbst. Für jedes Tabellenblatt steht ein leeres Dokumentmodul mit dem Codenamen des Blatts (Sheet1, Sheet2, ...).
"""
import struct
import uuid

MAKRO = "FilterZuruecksetzen"
MODUL = "QuickChecks"

QUELLTEXT = (
    "Option Explicit\r\n"
    "\r\n"
    "Private Const HINWEIS As String = \"Hinweis Mindestanzahl\"\r\n"
    "\r\n"
    "' Filter zuruecksetzen: alle Haekchen der Filterleiste auf diesem Blatt aus, Zeitraum leer.\r\n"
    "' Aendert nur die Zellen der Namen FilterHaken und FilterZeit auf dem aktiven Blatt.\r\n"
    "' Die Zeitraumfelder sind verbundene Zellen: daher MergeArea.ClearContents (sonst Laufzeitfehler 1004).\r\n"
    "Public Sub " + MAKRO + "()\r\n"
    "    Dim ws As Worksheet\r\n"
    "    Dim bereich As Range\r\n"
    "    Dim teil As Range\r\n"
    "    Set ws = ActiveSheet\r\n"
    "    Set bereich = Nothing\r\n"
    "    On Error Resume Next\r\n"
    "    Set bereich = ws.Range(\"FilterHaken\")\r\n"
    "    On Error GoTo 0\r\n"
    "    If Not bereich Is Nothing Then\r\n"
    "        For Each teil In bereich.Areas\r\n"
    "            teil.Value = False\r\n"
    "        Next teil\r\n"
    "    End If\r\n"
    "    Set bereich = Nothing\r\n"
    "    On Error Resume Next\r\n"
    "    Set bereich = ws.Range(\"FilterZeit\")\r\n"
    "    On Error GoTo 0\r\n"
    "    If Not bereich Is Nothing Then\r\n"
    "        For Each teil In bereich.Areas\r\n"
    "            teil.MergeArea.ClearContents\r\n"
    "        Next teil\r\n"
    "    End If\r\n"
    "End Sub\r\n"
    "\r\n"
    "' Hinweis Mindestanzahl (Dashboard KST): solange der Text im Namen HinweisText nicht leer ist (Auswahl im Filter unter\r\n"
    "' Mind Befragten), liegt ein dunkelblaues Feld mitten auf dem Bericht, sonst nicht. Laeuft beim Oeffnen und nach jeder\r\n"
    "' Neuberechnung; legt das Feld nur an oder entfernt es, wenn sich der Zustand aendert.\r\n"
    "Public Sub HinweisAktualisieren()\r\n"
    "    Dim f As Range\r\n"
    "    Dim ws As Worksheet\r\n"
    "    Dim g As Shape\r\n"
    "    Dim v As Variant\r\n"
    "    Dim txt As String\r\n"
    "    On Error GoTo Ende\r\n"
    "    Set f = ThisWorkbook.Names(\"HinweisFlaeche\").RefersToRange\r\n"
    "    Set ws = f.Worksheet\r\n"
    "    v = ThisWorkbook.Names(\"HinweisText\").RefersToRange.Value\r\n"
    "    If Not IsError(v) Then txt = CStr(v)\r\n"
    "    Set g = Nothing\r\n"
    "    On Error Resume Next\r\n"
    "    Set g = ws.Shapes(HINWEIS)\r\n"
    "    On Error GoTo Ende\r\n"
    "    If Len(txt) = 0 Then\r\n"
    "        If Not g Is Nothing Then g.Delete\r\n"
    "    ElseIf g Is Nothing Then\r\n"
    "        HinweisZeigen ws, f, txt\r\n"
    "    End If\r\n"
    "Ende:\r\n"
    "End Sub\r\n"
    "\r\n"
    "' Feld anlegen: abgerundetes Rechteck mit dem Text, links ein Textfeld mit dem Ausrufezeichen, beide gruppiert und\r\n"
    "' um 3 Grad gedreht. Waagrecht mittig ueber der Flaeche, senkrecht mittig im sichtbaren Teil (sonst oben).\r\n"
    "Private Sub HinweisZeigen(ByVal ws As Worksheet, ByVal f As Range, ByVal txt As String)\r\n"
    "    Const B As Single = 720\r\n"
    "    Const H As Single = 170\r\n"
    "    Dim links As Single\r\n"
    "    Dim oben As Single\r\n"
    "    Dim r As Range\r\n"
    "    Dim k As Shape\r\n"
    "    Dim a As Shape\r\n"
    "    Dim g As Shape\r\n"
    "    links = f.Left + (f.Width - B) / 2\r\n"
    "    oben = f.Top + 120\r\n"
    "    Set r = Nothing\r\n"
    "    On Error Resume Next\r\n"
    "    If ThisWorkbook.ActiveSheet Is ws Then\r\n"
    "        With ThisWorkbook.Windows(1)\r\n"
    "            Set r = Application.Intersect(.Panes(.Panes.Count).VisibleRange, f)\r\n"
    "        End With\r\n"
    "    End If\r\n"
    "    On Error GoTo 0\r\n"
    "    If Not r Is Nothing Then oben = r.Top + (r.Height - H) / 2\r\n"
    "    If oben < f.Top Then oben = f.Top\r\n"
    "    Set k = ws.Shapes.AddShape(5, links, oben, B, H)\r\n"
    "    k.Adjustments.Item(1) = 0.16\r\n"
    "    k.Fill.ForeColor.RGB = RGB(33, 82, 122)\r\n"
    "    k.Line.Visible = 0\r\n"
    "    With k.TextFrame2\r\n"
    "        .MarginLeft = 125\r\n"
    "        .MarginRight = 25\r\n"
    "        .MarginTop = 10\r\n"
    "        .MarginBottom = 10\r\n"
    "        .VerticalAnchor = 3\r\n"
    "        .WordWrap = -1\r\n"
    "        .TextRange.Text = Replace(txt, Chr(10), Chr(13))\r\n"
    "        .TextRange.ParagraphFormat.Alignment = 1\r\n"
    "        .TextRange.Font.Name = \"Arial\"\r\n"
    "        .TextRange.Font.Size = 20\r\n"
    "        .TextRange.Font.Bold = 0\r\n"
    "        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)\r\n"
    "        .TextRange.Paragraphs(1).Font.Size = 28\r\n"
    "        .TextRange.Paragraphs(1).Font.Bold = -1\r\n"
    "    End With\r\n"
    "    Set a = ws.Shapes.AddTextbox(1, links + 25, oben, 90, H)\r\n"
    "    a.Fill.Visible = 0\r\n"
    "    a.Line.Visible = 0\r\n"
    "    With a.TextFrame2\r\n"
    "        .MarginLeft = 0\r\n"
    "        .MarginRight = 0\r\n"
    "        .MarginTop = 0\r\n"
    "        .MarginBottom = 0\r\n"
    "        .VerticalAnchor = 3\r\n"
    "        .WordWrap = 0\r\n"
    "        .TextRange.Text = \"!\"\r\n"
    "        .TextRange.ParagraphFormat.Alignment = 2\r\n"
    "        .TextRange.Font.Name = \"Arial\"\r\n"
    "        .TextRange.Font.Size = 120\r\n"
    "        .TextRange.Font.Bold = -1\r\n"
    "        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)\r\n"
    "    End With\r\n"
    "    On Error Resume Next\r\n"
    "    With k.Shadow\r\n"
    "        .Visible = -1\r\n"
    "        .ForeColor.RGB = RGB(0, 0, 0)\r\n"
    "        .Transparency = 0.6\r\n"
    "        .OffsetX = 4\r\n"
    "        .OffsetY = 6\r\n"
    "        .Blur = 12\r\n"
    "    End With\r\n"
    "    On Error GoTo 0\r\n"
    "    Set g = ws.Shapes.Range(Array(k.Name, a.Name)).Group\r\n"
    "    g.Name = HINWEIS\r\n"
    "    g.Placement = 3\r\n"
    "    g.Rotation = 357\r\n"
    "End Sub\r\n"
)

from .excel_filter import ZEIT_KLICK, ZUSTAND

ARBEITSMAPPE_CODE = (
    "Option Explicit\r\n"
    "\r\n"
    "' Kacheln der Filterleiste: Klick auf den Text schaltet das Haekchen links daneben um, Klick auf die Ueberschrift hebt\r\n"
    "' die Gruppe auf (beim Zeitraum: beide Felder leeren).\r\n"
    "' Haekchen ueber Sh.Cells statt Offset: Offset von einer verbundenen Zelle zaehlt ab dem Ende des Verbunds.\r\n"
    "Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)\r\n"
    "    Dim z As Range\r\n"
    "    Dim s As Range\r\n"
    "    Dim t As Range\r\n"
    "    Dim a As String\r\n"
    "    ' Fehlerfang zuerst; CountLarge statt Count: bei Strg+A (ganzes Blatt) laeuft Count ueber (Laufzeitfehler 6)\r\n"
    "    On Error GoTo Ende\r\n"
    "    If Target.Areas.Count > 1 Then Exit Sub\r\n"
    "    If Target.CountLarge > 1000 Then Exit Sub\r\n"
    "    Set z = Target.Cells(1, 1).MergeArea.Cells(1, 1)\r\n"
    "    If Target.CountLarge > z.MergeArea.CountLarge Then Exit Sub\r\n"
    "    If Treffer(Sh, \"FilterKacheln\", z) Then\r\n"
    "        Application.EnableEvents = False\r\n"
    "        Set s = Sh.Cells(z.Row, z.Column - 1)\r\n"
    "        s.Value = Not (s.Value = True)\r\n"
    "        Zurueck Sh, z\r\n"
    "    ElseIf Treffer(Sh, \"FilterKoepfe\", z) Then\r\n"
    "        Application.EnableEvents = False\r\n"
    f"        a = CStr(Sh.Cells(z.Row, z.Column + {ZUSTAND}).Value)\r\n"
    f"        If Left(a, {len(ZEIT_KLICK)}) = \"{ZEIT_KLICK}\" Then\r\n"
    f"            For Each t In Sh.Range(Mid(a, {len(ZEIT_KLICK) + 1})).Areas\r\n"
    "                t.MergeArea.ClearContents\r\n"
    "            Next t\r\n"
    "        Else\r\n"
    "            For Each t In Sh.Range(\"FilterHaken\").Areas\r\n"
    "                If Not Application.Intersect(t, Sh.Range(a)) Is Nothing Then t.Value = False\r\n"
    "            Next t\r\n"
    "        End If\r\n"
    "        Zurueck Sh, z\r\n"
    "    End If\r\n"
    "Ende:\r\n"
    "    Application.EnableEvents = True\r\n"
    "End Sub\r\n"
    "\r\n"
    "Private Function Treffer(ByVal Sh As Object, ByVal name As String, ByVal z As Range) As Boolean\r\n"
    "    Dim b As Range\r\n"
    "    Set b = Nothing\r\n"
    "    On Error Resume Next\r\n"
    "    Set b = Sh.Range(name)\r\n"
    "    On Error GoTo 0\r\n"
    "    If b Is Nothing Then Exit Function\r\n"
    "    Treffer = Not (Application.Intersect(z, b) Is Nothing)\r\n"
    "End Function\r\n"
    "\r\n"
    "Private Sub Workbook_Open()\r\n"
    "    HinweisAktualisieren\r\n"
    "End Sub\r\n"
    "\r\n"
    "Private Sub Workbook_SheetCalculate(ByVal Sh As Object)\r\n"
    "    HinweisAktualisieren\r\n"
    "End Sub\r\n"
    "\r\n"
    "Private Sub Zurueck(ByVal Sh As Object, ByVal z As Range)\r\n"
    "    On Error Resume Next\r\n"
    "    Sh.Cells(z.Row, Sh.Range(\"FilterRand\").Column).Select\r\n"
    "End Sub\r\n"
)

_BASIS_ARBEITSMAPPE = "0{00020819-0000-0000-C000-000000000046}"
_BASIS_BLATT = "0{00020820-0000-0000-C000-000000000046}"


# ---- MS-OVBA 2.4.1: Komprimierung ------------------------------------------------------------------
def komprimiere(daten: bytes) -> bytes:
    """CompressedContainer nach MS-OVBA 2.4.1 (LZ77 mit Kopier-Token)."""
    out = bytearray(b"\x01")
    pos = 0
    while pos < len(daten):
        ende = min(pos + 4096, len(daten))
        out += _chunk(daten, pos, ende)
        pos = ende
    return bytes(out)


def _kopie_bits(abstand_start):
    """Bitbreiten (Länge, Offset) eines Kopier-Tokens an Position `abstand_start` im Chunk (MS-OVBA 2.4.1.3.19.1)."""
    bits = max((abstand_start - 1).bit_length(), 4)
    return 16 - bits, bits


def _chunk(daten, start, ende):
    token = bytearray()
    pos = start
    while pos < ende:
        flag, gruppe = 0, bytearray()
        for i in range(8):
            if pos >= ende:
                break
            laenge_bits, offset_bits = _kopie_bits(pos - start)
            max_laenge = (1 << laenge_bits) + 2
            beste_l, bester_o = 0, 0
            if pos > start:
                for kandidat in range(pos - 1, max(start, pos - (1 << offset_bits)) - 1, -1):
                    l = 0
                    while pos + l < ende and l < max_laenge and daten[kandidat + l] == daten[pos + l]:
                        l += 1
                    if l > beste_l:
                        beste_l, bester_o = l, pos - kandidat
                        if l == max_laenge:
                            break
            if beste_l >= 3:
                wert = ((bester_o - 1) << laenge_bits) | (beste_l - 3)
                gruppe += struct.pack("<H", wert)
                flag |= 1 << i
                pos += beste_l
            else:
                gruppe.append(daten[pos])
                pos += 1
        token.append(flag)
        token += gruppe
    if len(token) + 2 <= 4098:
        kopf = ((len(token) + 2 - 3) & 0x0FFF) | (0b011 << 12) | (1 << 15)
        return struct.pack("<H", kopf) + bytes(token)
    # komprimiert größer als roh: unkomprimierter Chunk, immer 4096 Byte (MS-OVBA 2.4.1.3.10, Rest mit 0x00 aufgefüllt)
    roh = bytes(daten[start:ende])
    return struct.pack("<H", 0x0FFF | (0b011 << 12)) + roh + b"\x00" * (4096 - len(roh))


def dekomprimiere(daten: bytes) -> bytes:
    """Gegenstück zu komprimiere() (zur Prüfung)."""
    if not daten or daten[0] != 1:
        raise ValueError("kein CompressedContainer")
    out = bytearray()
    pos = 1
    while pos < len(daten):
        kopf = struct.unpack_from("<H", daten, pos)[0]
        groesse = (kopf & 0x0FFF) + 3
        komprimiert = kopf >> 15
        chunk_ende = pos + groesse
        pos += 2
        start = len(out)
        if not komprimiert:
            out += daten[pos:pos + 4096]
            pos += 4096
            continue
        while pos < chunk_ende:
            flag = daten[pos]
            pos += 1
            for i in range(8):
                if pos >= chunk_ende:
                    break
                if flag & (1 << i):
                    wert = struct.unpack_from("<H", daten, pos)[0]
                    pos += 2
                    laenge_bits, _ = _kopie_bits(len(out) - start)
                    laenge = (wert & ((1 << laenge_bits) - 1)) + 3
                    offset = (wert >> laenge_bits) + 1
                    for _ in range(laenge):
                        out.append(out[-offset])
                else:
                    out.append(daten[pos])
                    pos += 1
    return bytes(out)


# ---- MS-OVBA 2.4.3: Verschlüsselung der Projektfelder CMG, DPB, GC ---------------------------------
def _verschluesselt(daten: bytes, projekt_id: str, seed=0x07) -> str:
    """Data Encryption nach MS-OVBA 2.4.3.2 (Seed, Version 2, ProjKey aus der Projekt-ID)."""
    version = 2
    proj_key = sum(projekt_id.encode("cp1252")) & 0xFF
    out = bytearray([seed, seed ^ version, seed ^ proj_key])
    unverschl1, verschl1, verschl2 = proj_key, seed ^ proj_key, seed ^ version
    ignoriert = (seed & 6) // 2
    for b in bytes(ignoriert) + struct.pack("<I", len(daten)) + daten:
        neu = b ^ ((verschl2 + unverschl1) & 0xFF)
        out.append(neu)
        verschl2, verschl1, unverschl1 = verschl1, neu, b
    return out.hex().upper()


# ---- Streams des VBA-Projekts ----------------------------------------------------------------------
def _rec(rid, daten=b""):
    return struct.pack("<HI", rid, len(daten)) + daten


def _modul_quelle(name, basis=None, code=""):
    if basis is None:
        return f'Attribute VB_Name = "{name}"\r\n' + code
    return (f'Attribute VB_Name = "{name}"\r\n'
            f'Attribute VB_Base = "{basis}"\r\n'
            "Attribute VB_GlobalNameSpace = False\r\n"
            "Attribute VB_Creatable = False\r\n"
            "Attribute VB_PredeclaredId = True\r\n"
            "Attribute VB_Exposed = True\r\n"
            "Attribute VB_TemplateDerived = False\r\n"
            "Attribute VB_Customizable = True\r\n")


def _module(blatt_codenamen):
    """[(Name, ist_dokument, Quelltext)]"""
    out = [("ThisWorkbook", True, _modul_quelle("ThisWorkbook", _BASIS_ARBEITSMAPPE) + ARBEITSMAPPE_CODE)]
    out += [(n, True, _modul_quelle(n, _BASIS_BLATT)) for n in blatt_codenamen]
    out.append((MODUL, False, _modul_quelle(MODUL, None, QUELLTEXT)))
    return out


def _dir_stream(module):
    a = lambda s: s.encode("cp1252")
    u = lambda s: s.encode("utf-16-le")
    d = bytearray()
    d += _rec(0x0001, struct.pack("<I", 1))            # PROJECTSYSKIND: Win32
    d += _rec(0x0002, struct.pack("<I", 0x0409))       # PROJECTLCID
    d += _rec(0x0014, struct.pack("<I", 0x0409))       # PROJECTLCIDINVOKE
    d += _rec(0x0003, struct.pack("<H", 1252))         # PROJECTCODEPAGE
    d += _rec(0x0004, a("VBAProject"))                 # PROJECTNAME
    d += _rec(0x0005, b"") + _rec(0x0040, b"")         # PROJECTDOCSTRING (+ Unicode)
    d += _rec(0x0006, b"") + _rec(0x003D, b"")         # PROJECTHELPFILEPATH (+ zweiter Pfad)
    d += _rec(0x0007, struct.pack("<I", 0))            # PROJECTHELPCONTEXT
    d += _rec(0x0008, struct.pack("<I", 0))            # PROJECTLIBFLAGS
    d += struct.pack("<HIIH", 0x0009, 4, 1, 0)         # PROJECTVERSION (Reserved=4, Major, Minor)
    d += _rec(0x000C, b"") + _rec(0x003C, b"")         # PROJECTCONSTANTS (+ Unicode)
    d += _rec(0x000F, struct.pack("<H", len(module)))  # PROJECTMODULES
    d += _rec(0x0013, struct.pack("<H", 0xFFFF))       # PROJECTCOOKIE
    for name, dokument, _ in module:
        d += _rec(0x0019, a(name))                     # MODULENAME
        d += _rec(0x0047, u(name))                     # MODULENAMEUNICODE
        d += _rec(0x001A, a(name)) + _rec(0x0032, u(name))  # MODULESTREAMNAME
        d += _rec(0x001C, b"") + _rec(0x0048, b"")     # MODULEDOCSTRING
        d += _rec(0x0031, struct.pack("<I", 0))        # MODULEOFFSET: Quelltext beginnt sofort
        d += _rec(0x001E, struct.pack("<I", 0))        # MODULEHELPCONTEXT
        d += _rec(0x002C, struct.pack("<H", 0xFFFF))   # MODULECOOKIE
        d += _rec(0x0022 if dokument else 0x0021)      # MODULETYPE
        d += _rec(0x002B)                              # Ende des Moduls
    d += _rec(0x0010)                                  # Ende von dir
    return bytes(d)


def _project_stream(module):
    pid = "{" + str(uuid.UUID(int=0x51C3C0A7_0000_4000_8000_0000_0000_0001)).upper() + "}"
    zeilen = [f'ID="{pid}"']
    for name, dokument, _ in module:
        zeilen.append(f"Document={name}/&H00000000" if dokument else f"Module={name}")
    zeilen += ['Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
               f'CMG="{_verschluesselt(struct.pack("<I", 0), pid)}"',
               f'DPB="{_verschluesselt(bytes([0]), pid)}"',
               f'GC="{_verschluesselt(bytes([0xFF]), pid)}"',
               "", "[Host Extender Info]", "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
               "", "[Workspace]"]
    zeilen += [f"{name}=0, 0, 0, 0, C" for name, _, _ in module]
    return ("\r\n".join(zeilen) + "\r\n").encode("cp1252")


def _projectwm_stream(module):
    out = bytearray()
    for name, _, _ in module:
        out += name.encode("cp1252") + b"\x00" + name.encode("utf-16-le") + b"\x00\x00"
    return bytes(out + b"\x00\x00")


def vba_projekt(blatt_codenamen) -> bytes:
    """vbaProject.bin für eine Arbeitsmappe mit diesen Blatt-Codenamen (in Blattreihenfolge)."""
    module = _module(list(blatt_codenamen))
    vba = {"_VBA_PROJECT": bytes([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00]),
           "dir": komprimiere(_dir_stream(module))}
    for name, _, quelle in module:
        vba[name] = komprimiere(quelle.encode("cp1252"))
    baum = {"PROJECT": _project_stream(module), "PROJECTwm": _projectwm_stream(module), "VBA": vba}
    return verbunddatei(baum)


# ---- MS-CFB: Verbunddatei (Version 3, 512-Byte-Sektoren) --------------------------------------------
FREI, ENDE, FATSEKTOR, KEIN = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


def _vergleich(name):
    return (len(name), name.upper())


def verbunddatei(baum) -> bytes:
    """Schreibt {Name: bytes | {…}} als Compound File. Streams unter 4096 Byte liegen im Mini-Stream."""
    eintraege = [{"name": "Root Entry", "typ": 5, "kinder": []}]

    def anlegen(knoten, eltern):
        for name, inhalt in knoten.items():
            e = {"name": name, "typ": 1 if isinstance(inhalt, dict) else 2, "kinder": []}
            eintraege.append(e)
            eltern["kinder"].append(len(eintraege) - 1)
            if isinstance(inhalt, dict):
                anlegen(inhalt, e)
            else:
                e["daten"] = inhalt

    anlegen(baum, eintraege[0])

    # Mini-Stream (64-Byte-Sektoren) für kleine Streams, große Streams in normalen Sektoren
    mini = bytearray()
    minifat = []
    gross = []
    for e in eintraege:
        if e["typ"] != 2:
            continue
        d = e["daten"]
        e["groesse"] = len(d)
        if len(d) == 0:
            e["start"] = ENDE
        elif len(d) < 4096:
            erster = len(mini) // 64
            n = (len(d) + 63) // 64
            mini += d + b"\x00" * (n * 64 - len(d))
            minifat += [erster + i + 1 for i in range(n - 1)] + [ENDE]
            e["start"] = erster
        else:
            gross.append(e)

    sek = lambda n: (n + 511) // 512
    n_dir = sek(len(eintraege) * 128)
    n_minifat = sek(len(minifat) * 4)
    n_mini = sek(len(mini))
    n_gross = sum(sek(len(e["daten"])) for e in gross)
    n_fat = 1
    while True:
        gesamt = n_fat + n_dir + n_minifat + n_mini + n_gross
        if sek(gesamt * 4) <= n_fat:
            break
        n_fat += 1
    if n_fat > 109:
        raise ValueError("Verbunddatei zu groß")

    fat = []
    fat += [FATSEKTOR] * n_fat

    def kette(anzahl):
        start = len(fat)
        if anzahl == 0:
            return ENDE
        fat.extend(start + i + 1 for i in range(anzahl - 1))
        fat.append(ENDE)
        return start

    dir_start = kette(n_dir)
    minifat_start = kette(n_minifat) if n_minifat else ENDE
    mini_start = kette(n_mini) if n_mini else ENDE
    for e in gross:
        e["start"] = kette(sek(len(e["daten"])))
    fat += [FREI] * (n_fat * 128 - len(fat))

    wurzel = eintraege[0]
    wurzel["start"], wurzel["groesse"] = mini_start, len(mini)

    # Kinder je Speicher als ausgeglichener Binärbaum, Farben nach Rot-Schwarz-Regel (unterste unvollständige Ebene rot)
    for e in eintraege:
        e.setdefault("links", KEIN)
        e.setdefault("rechts", KEIN)
        e.setdefault("kind", KEIN)
        e.setdefault("farbe", 1)
    for e in eintraege:
        if not e["kinder"]:
            continue
        sortiert = sorted(e["kinder"], key=lambda i: _vergleich(eintraege[i]["name"]))
        tiefe_max = len(sortiert).bit_length() - 1
        voll = (1 << (tiefe_max + 1)) - 1 == len(sortiert)

        def bauen(teil, tiefe):
            if not teil:
                return KEIN
            m = len(teil) // 2
            i = teil[m]
            eintraege[i]["links"] = bauen(teil[:m], tiefe + 1)
            eintraege[i]["rechts"] = bauen(teil[m + 1:], tiefe + 1)
            eintraege[i]["farbe"] = 0 if (tiefe == tiefe_max and not voll and tiefe > 0) else 1
            return i

        e["kind"] = bauen(sortiert, 0)

    verz = bytearray()
    for e in eintraege:
        name = e["name"].encode("utf-16-le")
        verz += name + b"\x00" * (64 - len(name))
        verz += struct.pack("<HBB", len(name) + 2, e["typ"], e["farbe"])
        verz += struct.pack("<III", e["links"], e["rechts"], e["kind"])
        verz += b"\x00" * 16 + struct.pack("<I", 0) + b"\x00" * 16
        verz += struct.pack("<II", e.get("start", 0) if e["typ"] != 1 else 0, e.get("groesse", 0) if e["typ"] != 1 else 0)
        verz += struct.pack("<I", 0)
    leer = b"\x00" * 64 + struct.pack("<HBB", 0, 0, 0) + struct.pack("<III", KEIN, KEIN, KEIN) + b"\x00" * 48  # 128 Byte
    while len(verz) % 512:
        verz += leer

    kopf = bytearray()
    kopf += bytes.fromhex("D0CF11E0A1B11AE1") + b"\x00" * 16
    kopf += struct.pack("<HHHHH", 0x003E, 0x0003, 0xFFFE, 9, 6) + b"\x00" * 6
    kopf += struct.pack("<IIIIIIIII", 0, n_fat, dir_start, 0, 4096, minifat_start, n_minifat, ENDE, 0)
    difat = list(range(n_fat)) + [FREI] * (109 - n_fat)
    kopf += struct.pack("<109I", *difat)

    def auffuellen(b):
        return bytes(b) + b"\x00" * ((-len(b)) % 512)

    teile = [bytes(kopf), struct.pack(f"<{len(fat)}I", *fat), bytes(verz)]
    if n_minifat:
        mf = minifat + [FREI] * (n_minifat * 128 - len(minifat))
        teile.append(struct.pack(f"<{len(mf)}I", *mf))
    if n_mini:
        teile.append(auffuellen(mini))
    for e in gross:
        teile.append(auffuellen(e["daten"]))
    return b"".join(teile)

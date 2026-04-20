Attribute VB_Name = "Bedrijfsgegevens"
Option Explicit

' ============================================================
' Macro: MaakBedrijfsgegevensTabblad
' Doel : Voegt een tabblad "Bedrijfsgegevens" toe aan de
'        huidige werkmap met invoervelden voor bedrijfsdata.
' ============================================================
Public Sub MaakBedrijfsgegevensTabblad()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim velden As Variant
    Dim i As Long
    Dim startRij As Long

    Set wb = ThisWorkbook

    ' Verwijder bestaand tabblad indien aanwezig
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Bedrijfsgegevens").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    ' Nieuw tabblad toevoegen als eerste blad
    Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    ws.Name = "Bedrijfsgegevens"

    ' ---- Titel ----
    With ws.Range("B2")
        .Value = "Bedrijfsgegevens"
        .Font.Size = 18
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
    End With
    ws.Range("B2:C2").Merge
    ws.Rows(2).RowHeight = 32

    ' ---- Kolomkoppen ----
    With ws.Range("B4")
        .Value = "Veld"
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With
    With ws.Range("C4")
        .Value = "Waarde"
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With

    ' ---- Velden ----
    velden = Array( _
        "Bedrijfsnaam", _
        "Handelsnaam", _
        "Rechtsvorm", _
        "Adres", _
        "Postcode", _
        "Plaats", _
        "Land", _
        "Telefoonnummer", _
        "E-mailadres", _
        "Website", _
        "KvK-nummer", _
        "BTW-nummer", _
        "IBAN", _
        "BIC", _
        "Contactpersoon", _
        "Functie contactpersoon", _
        "Oprichtingsdatum", _
        "Aantal medewerkers", _
        "Sector / branche", _
        "Opmerkingen")

    startRij = 5
    For i = LBound(velden) To UBound(velden)
        With ws.Cells(startRij + i, 2)
            .Value = velden(i)
            .Font.Bold = True
            .Interior.Color = RGB(242, 242, 242)
            .Borders.LineStyle = xlContinuous
        End With
        With ws.Cells(startRij + i, 3)
            .Value = ""
            .Borders.LineStyle = xlContinuous
            .Interior.Color = RGB(255, 255, 255)
        End With
    Next i

    ' ---- Kolombreedtes ----
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 28
    ws.Columns("C").ColumnWidth = 45

    ' ---- Opmaak specifieke velden ----
    ws.Range("C" & (startRij + 4)).NumberFormat = "@"          ' Postcode als tekst
    ws.Range("C" & (startRij + 7)).NumberFormat = "@"          ' Telefoon als tekst
    ws.Range("C" & (startRij + 10)).NumberFormat = "@"         ' KvK als tekst
    ws.Range("C" & (startRij + 16)).NumberFormat = "dd-mm-yyyy" ' Oprichtingsdatum
    ws.Range("C" & (startRij + 17)).NumberFormat = "0"         ' Aantal medewerkers

    ' ---- Validatie e-mailadres ----
    With ws.Range("C" & (startRij + 8)).Validation
        .Delete
        .Add Type:=xlValidateCustom, _
             AlertStyle:=xlValidAlertStop, _
             Formula1:="=ISNUMBER(SEARCH(""@"",C" & (startRij + 8) & "))"
        .ErrorTitle = "Ongeldig e-mailadres"
        .ErrorMessage = "Voer een geldig e-mailadres in (moet een @ bevatten)."
    End With

    ' ---- Raster uitzetten voor strakke look ----
    ActiveWindow.DisplayGridlines = False

    ' ---- Cursor op eerste invoerveld ----
    ws.Range("C" & startRij).Select

    MsgBox "Tabblad 'Bedrijfsgegevens' is aangemaakt.", vbInformation

End Sub

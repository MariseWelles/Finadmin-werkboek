Attribute VB_Name = "modVernieuw"
Option Explicit

Private sMat As Double, sUren As Double, sAct12 As Double, sTeam12 As Double

Public Sub VernieuwAlles()
    Dim root As String
    root = ThisWorkbook.Path
    If Right$(root, 1) <> "\" Then root = root & "\"
    If Dir(root & "FinAdmin", vbDirectory) = "" Then
        MsgBox "Map 'FinAdmin' niet gevonden naast dit werkboek." & vbCrLf & _
               "Plaats dit bestand naast de map FinAdmin\JJJJ-MM\<projectcode>\.", vbExclamation, "FinAdmin"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim loReal As ListObject, loAct As ListObject, loTeam As ListObject
    Dim loBud As ListObject, loKS As ListObject
    Set loReal = ThisWorkbook.Worksheets("Realisatie").ListObjects("TblRealisatie")
    Set loAct = ThisWorkbook.Worksheets("ActiviteitenBedragen").ListObjects("TblActBedrag")
    Set loTeam = ThisWorkbook.Worksheets("ActiviteitenUrenTeam").ListObjects("TblUrenTeam")
    Set loBud = ThisWorkbook.Worksheets("ProjectBudget").ListObjects("TblProjBudget")
    Set loKS = ThisWorkbook.Worksheets("ProjectBudgetKostensoort").ListObjects("TblProjBudgetKS")

    Dim realR As Collection, actR As Collection, teamR As Collection
    Dim budR As Collection, ksR As Collection
    Set realR = New Collection: Set actR = New Collection: Set teamR = New Collection
    Set budR = New Collection: Set ksR = New Collection
    sMat = 0: sUren = 0: sAct12 = 0: sTeam12 = 0

    Dim hebReal As Boolean, hebHours As Boolean, hebWR As Boolean

    Dim perioden As Collection, projecten As Collection, bestanden As Collection
    Dim p As Variant, q As Variant, f As Variant
    Set perioden = ListDirs(root & "FinAdmin\")
    For Each p In perioden
        Set projecten = ListDirs(root & "FinAdmin\" & p & "\")
        For Each q In projecten
            Set bestanden = ListFiles(root & "FinAdmin\" & p & "\" & q & "\")
            For Each f In bestanden
                Dim naam As String, vol As String, txt As String
                naam = CStr(f)
                vol = root & "FinAdmin\" & p & "\" & q & "\" & naam
                txt = ReadTextUtf8(vol)
                If txt <> "" Then
                    If InStr(naam, "Realization Details") > 0 Then
                        ParseReal txt, CStr(p), CStr(q), realR
                        hebReal = True
                    ElseIf InStr(naam, "Subproject Hours") > 0 Then
                        ParseHours txt, CStr(p), CStr(q), actR, teamR
                        hebHours = True
                    ElseIf InStr(naam, "Project Summary (WR)") > 0 Then
                        ParseWR txt, CStr(p), CStr(q), budR, ksR
                        hebWR = True
                    End If
                End If
            Next
        Next
    Next

    FillTable loReal, realR, 16, LookupReal()
    FillTable loAct, actR, 10, LookupAct()
    FillTable loTeam, teamR, 11, LookupTeam()
    FillTable loBud, budR, 8, LookupBud()
    FillTable loKS, ksR, 8, LookupKS()

    SetNumFmt loReal, "HoursRealized", "#,##0"
    SetNumFmt loReal, "AmountHours x Rate", "#,##0.00"
    SetNumFmt loReal, "AmountBooking", "#,##0.00"
    SetNumFmt loAct, "HoursPlanned per functioncategory", "#,##0"
    SetNumFmt loAct, "HoursRealized per functioncategory", "#,##0"
    SetNumFmt loAct, "Balance per functioncategory", "#,##0"
    SetNumFmt loAct, "AmountPlanned per functioncategory", "#,##0.00"
    SetNumFmt loAct, "AmountRealized per functioncategory", "#,##0.00"
    SetNumFmt loAct, "AmountBalance per functioncategory", "#,##0.00"
    SetNumFmt loTeam, "UrenGepland", "#,##0"
    SetNumFmt loTeam, "UrenGerealiseerd", "#,##0"
    SetNumFmt loTeam, "UrenSaldo", "#,##0"
    SetNumFmt loTeam, "PctGerealiseerd", "0%"
    SetNumFmt loBud, "Budget", "#,##0.00"
    SetNumFmt loBud, "Gerealiseerd", "#,##0.00"
    SetNumFmt loBud, "Restant", "#,##0.00"
    SetNumFmt loBud, "Gerealiseerd %", "0%"
    SetNumFmt loBud, "Open verplichtingen", "#,##0.00"
    SetNumFmt loKS, "Budget", "#,##0.00"
    SetNumFmt loKS, "Gerealiseerd", "#,##0.00"
    SetNumFmt loKS, "Restant", "#,##0.00"
    SetNumFmt loKS, "Gerealiseerd %", "0%"

    Application.Calculation = xlAutomatic
    Application.ScreenUpdating = True

    Dim waarschuw As String
    If Not hebReal Then waarschuw = waarschuw & vbCrLf & "- Realization Details (Excel Expo"
    If Not hebHours Then waarschuw = waarschuw & vbCrLf & "- Subproject Hours"
    If Not hebWR Then waarschuw = waarschuw & vbCrLf & "- Project Summary (WR)"

    Dim msg As String
    msg = "Vernieuwen klaar." & vbCrLf & vbCrLf & _
          "Controlegetallen:" & vbCrLf & _
          "Materieel geboekt: " & Format$(sMat, "#,##0.00") & "  (2026-12: 14.836,92)" & vbCrLf & _
          "Urenbedrag H x R: " & Format$(sUren, "#,##0.00") & "  (2026-12: 538.368,50)" & vbCrLf & _
          "Act. 1.2 gerealiseerd EUR: " & Format$(sAct12, "#,##0") & "  (2026-12: 254.735)" & vbCrLf & _
          "Act. 1.2 gerealiseerd uren: " & Format$(sTeam12, "#,##0") & "  (2026-12: 2.030)"
    If waarschuw <> "" Then msg = msg & vbCrLf & vbCrLf & "NIET gevonden:" & waarschuw
    MsgBox msg, vbInformation, "FinAdmin"
End Sub

Private Function ListDirs(ByVal pad As String) As Collection
    Dim c As Collection: Set c = New Collection
    Dim s As String
    s = Dir(pad & "*", vbDirectory)
    Do While s <> ""
        If s <> "." And s <> ".." Then
            If (GetAttr(pad & s) And vbDirectory) = vbDirectory Then c.Add s
        End If
        s = Dir
    Loop
    Set ListDirs = c
End Function

Private Function ListFiles(ByVal pad As String) As Collection
    Dim c As Collection: Set c = New Collection
    Dim s As String
    s = Dir(pad & "*.csv")
    Do While s <> ""
        c.Add s
        s = Dir
    Loop
    Set ListFiles = c
End Function

Private Function ReadTextUtf8(ByVal pad As String) As String
    On Error GoTo faal
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile pad
    st.Type = 2
    st.Charset = "utf-8"
    st.Position = 0
    ReadTextUtf8 = st.ReadText
    st.Close
    Exit Function
faal:
    ReadTextUtf8 = ""
End Function

Private Function Cell(c As Variant, i As Long) As String
    If UBound(c) >= i Then Cell = c(i) Else Cell = ""
End Function

Private Function PNum(ByVal s As String) As Variant
    s = Trim$(s)
    If s = "" Or s = "-" Then PNum = Empty: Exit Function
    Dim pct As Boolean
    If Right$(s, 1) = "%" Then
        pct = True
        s = Left$(s, Len(s) - 1)
    End If
    s = Replace(s, ",", "")
    s = Replace(s, " ", "")
    If IsNumeric(s) Then
        PNum = CDbl(s)
        If pct Then PNum = PNum / 100#
    Else
        PNum = Empty
    End If
End Function

Private Sub ParseReal(ByVal txt As String, ByVal periode As String, ByVal project As String, outR As Collection)
    Dim regels() As String, i As Long, j As Long
    regels = Split(txt, vbCrLf)
    Dim hdr() As String
    hdr = Split(regels(0), ";")
    Dim ix(13) As Long
    Dim want As Variant
    want = Array("Project Code", "Acronym", "Cost Category", "Detailed Cost Type", "Period", _
                 "Voucher/Timesheet Date", "Transaction Nr", "Transaction Description", "Employee", _
                 "Gl Account", "GL Account Description", "Hours Realized (MyProjects)", _
                 "Amount (Hours MyProjects * Rate UBW)", "Amount Booking (UBW)")
    For j = 0 To 13
        ix(j) = -1
        For i = 0 To UBound(hdr)
            If hdr(i) = CStr(want(j)) Then ix(j) = i: Exit For
        Next
    Next
    For j = 0 To 13
        If ix(j) < 0 Then Exit Sub
    Next
    For i = 1 To UBound(regels)
        If Trim$(regels(i)) <> "" And ix(0) >= 0 Then
            Dim c As Variant
            Dim rw(15) As Variant
            c = Split(regels(i), ";")
            rw(0) = periode
            rw(1) = project
            For j = 0 To 10
                rw(2 + j) = Cell(c, ix(j))
            Next
            rw(13) = PNum(Cell(c, ix(11)))
            rw(14) = PNum(Cell(c, ix(12)))
            rw(15) = PNum(Cell(c, ix(13)))
            outR.Add rw
            If Cell(c, ix(2)) = "Materieel" Then sMat = sMat + Nz(rw(15))
            sUren = sUren + Nz(rw(14))
        End If
    Next
End Sub

Private Sub ParseHours(ByVal txt As String, ByVal periode As String, ByVal project As String, actR As Collection, teamR As Collection)
    Dim regels() As String, i As Long
    regels = Split(txt, vbCrLf)
    Dim teamStart As Long
    teamStart = -1
    For i = 0 To UBound(regels)
        If Left$(regels(i), Len("HOURS PER SUBPROJECT PER EMPLOYEE / TEAM")) = "HOURS PER SUBPROJECT PER EMPLOYEE / TEAM" Then teamStart = i
    Next
    For i = 0 To UBound(regels)
        Dim c As Variant
        c = Split(regels(i), ";")
        If UBound(c) >= 13 Then
            If Left$(Trim$(c(0)), 10) = "Activiteit" Then
                Dim fc As String
                fc = Trim$(c(2))
                If Trim$(c(1)) = "" And (fc = "AIO" Or fc = "II" Or fc = "III" Or fc = "IV") Then
                    Dim ra(9) As Variant
                    ra(0) = periode: ra(1) = project
                    ra(2) = Trim$(c(0)): ra(3) = fc
                    ra(4) = PNum(c(4)): ra(5) = PNum(c(6)): ra(6) = PNum(c(8))
                    ra(7) = PNum(c(10)): ra(8) = PNum(c(12)): ra(9) = PNum(c(13))
                    actR.Add ra
                    If InStr(c(0), "1.2") > 0 Then sAct12 = sAct12 + Nz(ra(8))
                ElseIf i > teamStart And InStr(c(1), "(") > 0 Then
                    Dim rt(10) As Variant
                    rt(0) = periode: rt(1) = project
                    rt(2) = Trim$(c(0)): rt(3) = Trim$(c(1)): rt(4) = fc
                    rt(5) = Trim$(c(3)): rt(6) = Trim$(c(5))
                    rt(7) = PNum(c(7)): rt(8) = PNum(c(9)): rt(9) = PNum(c(11)): rt(10) = PNum(c(13))
                    teamR.Add rt
                    If InStr(c(0), "1.2") > 0 Then sTeam12 = sTeam12 + Nz(rt(8))
                End If
            End If
        End If
    Next
End Sub

Private Sub ParseWR(ByVal txt As String, ByVal periode As String, ByVal project As String, budR As Collection, ksR As Collection)
    Dim regels() As String, i As Long
    regels = Split(txt, vbCrLf)
    For i = 0 To UBound(regels)
        If Trim$(regels(i)) <> "" Then
            Dim c As Variant
            c = Split(regels(i), ";")
            Dim k0 As String, k3 As String
            k0 = Trim$(Cell(c, 0))
            k3 = Trim$(Cell(c, 3))
            Select Case k3
                Case "Investering", "Materiaal", "Overige kosten", "Reiskosten", "Personeel"
                    If k0 = "Materieel" Or k0 = "Personeel" Then
                        Dim rk(7) As Variant
                        rk(0) = periode: rk(1) = project: rk(2) = k0: rk(3) = k3
                        rk(4) = PNum(Cell(c, 14)): rk(5) = PNum(Cell(c, 18))
                        rk(6) = PNum(Cell(c, 31)): rk(7) = PNum(Cell(c, 36))
                        ksR.Add rk
                    End If
                Case ""
                    Select Case k0
                        Case "Materieel", "Uren (Hours * Rate)", "Costs Total", "Revenues", "Project Result"
                            Dim rb(7) As Variant
                            rb(0) = periode: rb(1) = project: rb(2) = k0
                            rb(3) = PNum(Cell(c, 6)): rb(4) = PNum(Cell(c, 12))
                            rb(5) = PNum(Cell(c, 17)): rb(6) = PNum(Cell(c, 25)): rb(7) = PNum(Cell(c, 32))
                            budR.Add rb
                    End Select
            End Select
        End If
    Next
End Sub

Private Function Nz(v As Variant) As Double
    If IsEmpty(v) Then Nz = 0 Else Nz = CDbl(v)
End Function

Private Sub FillTable(lo As ListObject, inR As Collection, rawCols As Long, lookups As Collection)
    Dim n As Long: n = inR.Count
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete
    If n = 0 Then Exit Sub
    Dim ncols As Long: ncols = lo.ListColumns.Count
    Dim arr() As Variant
    ReDim arr(1 To n, 1 To ncols)
    Dim i As Long, j As Long, rw As Variant
    For i = 1 To n
        rw = inR(i)
        For j = 1 To rawCols
            arr(i, j) = rw(j - 1)
        Next
    Next
    Dim lk As Variant, r As Long
    For Each lk In lookups
        For i = 1 To n
            r = i + 1
            arr(i, lk(0)) = Replace(CStr(lk(1)), "{r}", CStr(r))
        Next
    Next
    lo.Resize lo.HeaderRowRange.Resize(n + 1, ncols)
    lo.DataBodyRange.Value = arr
End Sub

Private Function LookupReal() As Collection
    Dim c As Collection: Set c = New Collection
    c.Add Array(17, "=IFERROR(VLOOKUP($C{r},TblMappingProject[[Projectcode]:[Werkstroom]],3,FALSE),"""")")
    c.Add Array(18, "=IFERROR(VLOOKUP($C{r},TblMappingProject[[Projectcode]:[Landschapsteam]],4,FALSE),"""")")
    Set LookupReal = c
End Function

Private Function LookupAct() As Collection
    Dim c As Collection: Set c = New Collection
    c.Add Array(11, "=IFERROR(VLOOKUP(LEFT($B{r},FIND("" "",$B{r})-1),TblMappingProject[[Projectcode]:[Werkstroom]],3,FALSE),"""")")
    c.Add Array(12, "=IFERROR(VLOOKUP(LEFT($B{r},FIND("" "",$B{r})-1)&""|""&$C{r},TblMappingActiviteit[[Sleutel]:[Landschapsteam]],2,FALSE),"""")")
    Set LookupAct = c
End Function

Private Function LookupTeam() As Collection
    Dim c As Collection: Set c = New Collection
    c.Add Array(12, "=IFERROR(VLOOKUP(LEFT($B{r},FIND("" "",$B{r})-1),TblMappingProject[[Projectcode]:[Werkstroom]],3,FALSE),"""")")
    c.Add Array(13, "=IFERROR(VLOOKUP(LEFT($B{r},FIND("" "",$B{r})-1)&""|""&$C{r},TblMappingActiviteit[[Sleutel]:[Landschapsteam]],2,FALSE),"""")")
    Set LookupTeam = c
End Function

Private Function LookupBud() As Collection
    Dim c As Collection: Set c = New Collection
    c.Add Array(9, "=IFERROR(VLOOKUP(LEFT($B{r},FIND("" "",$B{r})-1),TblMappingProject[[Projectcode]:[Werkstroom]],3,FALSE),"""")")
    c.Add Array(10, "=IFERROR(VLOOKUP(LEFT($B{r},FIND("" "",$B{r})-1),TblMappingProject[[Projectcode]:[Landschapsteam]],4,FALSE),"""")")
    Set LookupBud = c
End Function

Private Function LookupKS() As Collection
    Set LookupKS = New Collection
End Function

Private Sub SetNumFmt(lo As ListObject, colnaam As String, fmt As String)
    On Error Resume Next
    lo.ListColumns(colnaam).DataBodyRange.NumberFormat = fmt
    On Error GoTo 0
End Sub

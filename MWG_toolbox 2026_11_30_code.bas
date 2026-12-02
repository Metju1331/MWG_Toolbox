Attribute VB_Name = "Module1"
'Callback for Button4 onAction
Sub NEW_BC_web(control As IRibbonControl)
Call Rejestr_BC_KSeF
End Sub

'Callback for Button3 onAction
Sub Import_kursów_NBP(control As IRibbonControl)
Call Kursy_NBP
End Sub

'Callback for Button1 onAction
Sub GenerujSpisTresciRibbon(control As IRibbonControl)
Call GenerujSpisTresci
End Sub

'Callback for Button2 onAction
Sub Red_Green(control As IRibbonControl)
Call Red_Green_check
End Sub

'Callback for Button5 onAction
Sub Show_MWG_Toolbox(control As IRibbonControl)
Call Show_MWG_Toolbox_help
End Sub

'Callback for Button6 onAction
Sub Open_PL_Instructions(control As IRibbonControl)
Call PL_Instructions
End Sub

'Callback for Button7 onAction
Sub Open_GitHub_Repo(control As IRibbonControl)
Call GitHub_Repo
End Sub

Sub Kursy_NBP()

Application.ScreenUpdating = False
Application.DisplayAlerts = False

Dim w As Worksheet
Dim Rok As Integer

On Error GoTo B³¹d2
Rok = InputBox("WprowadŸ rok dla którego chcesz zaimportowaæ kursy walut NBP", "Rok tabela NBP")

If Rok > Year(Date) Then GoTo B³¹d
If Rok = 0 Then GoTo B³¹d
If Rok = Empty Then GoTo B³¹d2
If Rok < 2014 Then GoTo B³¹d
If IsNumeric(Rok) = False Then GoTo B³¹d

For Each w In ActiveWorkbook.Sheets
If w.Name = "Kursy NBP" Then
w.Delete
End If
Next

On Error Resume Next
    ActiveWorkbook.Queries.Add Name:="kursy_walut_NBP", Formula:= _
        "let" & Chr(13) & "" & Chr(10) & "    Source = Csv.Document(Web.Contents(""https://static.nbp.pl/dane/kursy/archiwum/archiwum_tab_a_" & Rok & ".csv""),[Delimiter="";"", Columns=39, Encoding=1250, QuoteStyle=QuoteStyle.None])," & Chr(13) & "" & Chr(10) & "    #""Promoted Headers"" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])," & Chr(13) & "" & Chr(10) & "    #""Changed Type"" = Table.TransformColumnTypes(#""Promoted Headers"",{{""data"", type date}, {""" & _
        "1THB"", type text}, {""1USD"", type text}, {""1AUD"", type text}, {""1HKD"", type text}, {""1CAD"", type text}, {""1NZD"", type text}, {""1SGD"", type text}, {""1EUR"", type text}, {""100HUF"", type text}, {""1CHF"", type text}, {""1GBP"", type text}, {""1UAH"", type text}, {""100JPY"", type text}, {""1CZK"", type text}, {""1DKK"", type text}, {""100ISK"", type text" & _
        "}, {""1NOK"", type text}, {""1SEK"", type text}, {""1RON"", type text}, {""1TRY"", type text}, {""1ILS"", type text}, {""100CLP"", type text}, {""1PHP"", type text}, {""1MXN"", type text}, {""1ZAR"", type text}, {""1BRL"", type text}, {""1MYR"", type text}, {""10000IDR"", type text}, {""100INR"", t" & _
        "ype text}, {""100KRW"", type text}, {""1CNY"", type text}, {""1XDR"", type text}, {""nr tabeli"", Int64.Type}, {""pe³ny numer tabeli"", type text}})" & Chr(13) & "" & Chr(10) & "in" & Chr(13) & "" & Chr(10) & "    #""Changed Type"""
    Sheets.Add After:=ActiveSheet
    ActiveSheet.Name = "Kursy NBP"
    
    With ActiveSheet.ListObjects.Add(SourceType:=0, Source:= _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=kursy_walut_NBP;Extended Properties=""""" _
        , Destination:=Range("$A$1")).QueryTable
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [kursy_walut_NBP]")
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .BackgroundQuery = True
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = True
        .RefreshPeriod = 0
        .PreserveColumnInfo = True
        .ListObject.DisplayName = "kursy_walut_NBP"
        .Refresh BackgroundQuery:=False
    End With
    Selection.ListObject.QueryTable.Refresh BackgroundQuery:=False
    
kolumna = 2
    Do While Left(Cells(1, kolumna).Value, 1) = 1
    
    x = Columns(kolumna).Select
    Selection.Replace What:=".", Replacement:=",", LookAt:=xlPart, SearchOrder _
    :=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    Selection.TextToColumns Destination:=Range(ActiveCell, Range(ActiveCell, Cells("10484", ActiveCell.Column))), DataType:=xlFixedWidth, _
        FieldInfo:=Array(0, 1), TrailingMinusNumbers:=True
            Selection.NumberFormat = "#,##0.0000"
    kolumna = Selection.Column + 1
    
Loop
    Range("kursy_walut_NBP[[#Headers],[data]]").Select
    
    ActiveWorkbook.Queries.Item("kursy_walut_NBP").Delete
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
Exit Sub

B³¹d:
A = MsgBox("Nieprawid³owy rok!" & vbCrLf & "WprowadŸ inny rok", vbCritical, "B³¹d")
Application.DisplayAlerts = True
Application.ScreenUpdating = True
Exit Sub

B³¹d2:
B = MsgBox("Niewprowadzono roku!", vbExclamation)
Application.DisplayAlerts = True
Application.ScreenUpdating = True
Exit Sub
End Sub

Sub Rejestr_BC_KSeF()

Application.DisplayAlerts = False
Application.ScreenUpdating = False

'Obs³uga b³êdów


    Dim allowedHeaders As Variant
    Dim cellValue As String
    Dim i As Long
    Dim isValid As Boolean

    ' Lista dozwolonych nag³ówków – ³atwa do rozbudowy
    allowedHeaders = Array( _
        "Rejestr VAT sprzeda¿y", _
        "Rejestr VAT zakupu", _
        "Sales VAT Register", _
        "Purchase VAT Register" _
    )

    cellValue = Trim(CStr(Range("A1").Value))
    isValid = False

    ' Sprawdzenie zgodnoœci (Case-insensitive)
    For i = LBound(allowedHeaders) To UBound(allowedHeaders)
        If StrComp(cellValue, allowedHeaders(i), vbTextCompare) = 0 Then
            isValid = True
            Exit For
        End If
    Next i

    ' Jeœli b³¹d – poka¿ komunikat i wyjdŸ z makra
    If Not isValid Then
        MsgBox "B³¹d generowania rejestru! / Error in register generation!", _
               vbCritical, _
               "B³¹d! / Error!"
        Exit Sub
    End If

ActiveSheet.Name = "Rejestr_NAV_nowy"

'Sprawdzenie czy s¹ w rejestrze atrybuty

Atrybut = Sheets("Rejestr_NAV_nowy").Cells(9, 12).Value

'Stworzenie nag³ówka rejestru

Sheets.Add
ActiveSheet.Name = "roboczy_rejestr"
    Range("A:A").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -0.149998474074526
        .PatternTintAndShade = 0
    End With
    
    Range("B1:XFD4").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -0.149998474074526
        .PatternTintAndShade = 0
    End With
    

Columns("B:XFD").ColumnWidth = 10.56

    'If Atrybut <> "" Then
    'GoTo Rejestr_atrybut
   ' Else: End If

Set Nag³ówek = Sheets("Rejestr_NAV_nowy").Range("A1")
Set Firma = Sheets("Rejestr_NAV_nowy").Range("B5")
Set Okres = Sheets("Rejestr_NAV_nowy").Range("A9")
Set Pozycje = Sheets("Rejestr_NAV_nowy").Range("A16:AG16")

Nag³ówek.Copy
    With Sheets("roboczy_rejestr").Cells(1, 1)
        .Select
        .PasteSpecial (xlPasteValues)
    End With

Firma.Copy
    With Sheets("roboczy_rejestr").Cells(3, 1)
        .Select
        .PasteSpecial (xlPasteValues)
    End With

Okres.Copy
With Sheets("roboczy_rejestr").Cells(4, 1)
    .Select
    .PasteSpecial (xlPasteValues)
End With

'Definicje pól

Pozycje.Copy
Range("B5").PasteSpecial (xlPasteValues)
Selection.SpecialCells(xlCellTypeBlanks).Select
    Selection.Delete Shift:=xlToLeft


Set Ostatnia_kolumna = Range(Cells(5, 2), Cells(5, 2).End(xlToRight))

'Checki
Sheets("roboczy_rejestr").Cells(2, 14).Value = "Check:"
Sheets("roboczy_rejestr").Cells(3, 14).Value = "Register generated sum:"
Sheets("roboczy_rejestr").Cells(4, 14).Value = "Register sum:"

Range(Cells(2, 15), Cells(2, 18)).Select
With Selection.Font
        .Color = -16776961
        .TintAndShade = 0
        .Italic = True
End With

'Tworzenie rejestru
Sheets("Rejestr_NAV_nowy").Activate

 Range("AG16").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Offset(0, 1).Select
    Range(Selection, Range("A16", Cells(Selection.End(xlDown).Row, 1))).Select
    With Selection
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
Selection.UnMerge
    Selection.Copy
    Sheets("roboczy_rejestr").Select
    Range("B6").Select
    ActiveSheet.Paste
    Application.CutCopyMode = False

'W³aœciwy rejestr
Set Pozycje_rejestru = Sheets("roboczy_rejestr").Range("C6:AH6")
Set Pozycje_filtr = Sheets("roboczy_rejestr").Range(Cells(6, 2), Cells(6, 7))
Set lp = Sheets("roboczy_rejestr").Range("C6", Cells(6, 3).End(xlDown))
Set Koniec_rejestru = Range(Ostatnia_kolumna.Offset(1, 0), Ostatnia_kolumna.Offset(1, 0).End(xlDown))
Nazwa2_ostatni = Cells(6, 3).End(xlDown).Row
Ostatnia_kolumna = Cells(6, 34).Column

Pozycje_rejestru.Select

Set rng = Range(Cells(6, 3), Cells(Nazwa2_ostatni, Ostatnia_kolumna))
    For col = Ostatnia_kolumna To 1 Step -1
        If Application.WorksheetFunction.CountA(rng.Columns(col)) = 0 Then
            rng.Columns(col).Delete
        End If
    Next col

Range("C6", Range("C6").End(xlDown)).Offset(0, -1).Select
Selection.Delete Shift:=xlToLeft
    
'Cells(5, 8).End(xlDown).Offset(0, 1).Select

Set Sumy_z_rejestru = Range(Cells(6, 15).End(xlDown), Cells(6, 15).End(xlDown).Offset(0, 3))
    Sumy_z_rejestru.Copy
    Range("O3").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Application.CutCopyMode = False
    Selection.NumberFormat = "#,##0.00"
    
    Sumy_z_rejestru.Delete

    
Range(Pozycje_rejestru.Offset(-1, 0), Pozycje_rejestru.Offset(-1, 1)).Select
    Selection.AutoFilter Field:=1, Criteria1:="="
        Pozycje_filtr.Select
        Range(Selection, "K6").Select
    Range(Selection, Selection.End(xlDown)).Select
        Selection.ClearContents
    Selection.AutoFilter
    
    Range(Pozycje_rejestru.Offset(-1, 0), Pozycje_rejestru.Offset(-1, 1)).Select
    Selection.AutoFilter Field:=11, Criteria1:="="
    Range("L6:R6").Select
    Range(Selection, Selection.End(xlDown)).Select
        Selection.ClearContents
        
        Range(Pozycje_rejestru.Offset(-1, 0), Pozycje_rejestru.Offset(-1, 1)).Select
    Selection.AutoFilter

'Eliminacja nazwy2 oraz zbêdnych adresów

For Nazwa2 = 7 To Nazwa2_ostatni
    If Cells(Nazwa2, 12).Value <> "" And Cells(Nazwa2, 11) <> "" Then
    Range(Cells(Nazwa2, 12), Cells(Nazwa2, 12).Offset(0, 4)).Clear
    End If
Next

'Wiêcej stawek VAT na jednym dokumencie

For Nazwa2 = 7 To Nazwa2_ostatni - 2
    If Cells(Nazwa2, 11).Value = "" And Cells(Nazwa2, 2).Offset(1, 0) = "" Then
    Range(Cells(Nazwa2, 2).Offset(-1, 0), Cells(Nazwa2, 11).Offset(-1, 0)).Copy
    Cells(Nazwa2, 2).PasteSpecial (xlPasteAll)
    Application.CutCopyMode = False
    End If
        If Cells(Nazwa2, 11).Value = "" And Cells(Nazwa2, 2).Offset(1, 0) <> "" Then
        End If
            If Cells(Nazwa2, 11) <> "" Then
            End If
Next

'Eliminacja pustych wierszy

Set Eliminuj_puste = Range(lp, lp.Offset(0, 16))
Eliminuj_puste.SpecialCells(xlCellTypeBlanks).Select
Selection.Delete

    Koniec_rejestru.Select
   ' Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
            
    'Przesuniêcie pustych wierszy
            
    Koniec_rejestru.Select
    Range(Selection, Selection.Offset(0, 1)).Select
    
    Selection.SpecialCells(xlCellTypeBlanks).Select
    Selection.Delete Shift:=xlUp
    Rows("6:6").Select
    Selection.Delete Shift:=xlUp
    Application.CutCopyMode = False
    
'Formatowanie rejestru
    Range("P4").Value = Application.WorksheetFunction.Sum(Range(Cells(6, 16), Cells(6, 16).End(xlDown)))
    Range("Q4").Value = Application.WorksheetFunction.Sum(Range(Cells(6, 17), Cells(6, 17).End(xlDown)))
    Range("R4").Value = Application.WorksheetFunction.Sum(Range(Cells(6, 18), Cells(6, 18).End(xlDown)))
    Range("P2").Value = Application.WorksheetFunction.Sum(-Cells(3, 16), Cells(4, 16))
    Range("Q2").Value = Application.WorksheetFunction.Sum(-Cells(3, 17), Cells(4, 17))
    Range("R2").Value = Application.WorksheetFunction.Sum(-Cells(3, 18), Cells(4, 18))
    
    Columns("P:R").Select
    Selection.NumberFormat = "#,##0.00"
    
    Columns("C:C").Select
    Selection.NumberFormat = "m/d/yyyy"
    Columns("E:E").Select
    Selection.NumberFormat = "m/d/yyyy"
    Columns("L:L").Select
    Selection.NumberFormat = "m/d/yyyy"
    Range("B5").Select
    
    Cells.EntireColumn.AutoFit
    Columns("A:A").ColumnWidth = 0.56
    
        Range("B6").FormulaR1C1 = "1"
        Range("B7").FormulaR1C1 = "2"
        Range("B6:B7").Select
        Selection.AutoFill Destination:=Range("B6", Range("B6").End(xlDown)), Type:=xlFillValues
    
    
    ActiveSheet.Name = Cells(1, 1).Value
    
    'Range("B5:O5").Select


'Podsumowanie

Sk¹d_pivot = Cells(6, 12).End(xlDown).Row

If Sk¹d_pivot > 1000000 Then
Set Pivot = Cells(6, 15).Offset(6, 0)
Else
Set Pivot = Cells(6, 15).End(xlDown).Offset(6, 0)
End If

If Sk¹d_pivot > 1000000 Then
Set Podsumowanie = ActiveSheet.Range("B5", Cells(6, 18))
Else:
Set Podsumowanie = ActiveSheet.Range("B5", Cells(6, 18).End(xlDown))
End If

'Definicja pól

Kod_VAT = Cells(5, 14).Value
Netto = Cells(5, 16).Value
Kwota_VAT = Cells(5, 17).Value
Brutto = Cells(5, 18).Value

    ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:= _
        Podsumowanie, Version:=6).CreatePivotTable _
        TableDestination:=Pivot, TableName:="PivotTable1", _
        DefaultVersion:=6
    ActiveSheet.Select
    Pivot.Select
    
    
    With ActiveSheet.PivotTables("PivotTable1").PivotFields( _
        Kod_VAT)
        .Orientation = xlRowField
        .Position = 1
    End With
    ActiveSheet.PivotTables("PivotTable1").AddDataField ActiveSheet.PivotTables( _
        "PivotTable1").PivotFields(Netto), "Sum of VAT Base", xlSum
    ActiveSheet.PivotTables("PivotTable1").AddDataField ActiveSheet.PivotTables( _
        "PivotTable1").PivotFields(Kwota_VAT), "Sum of VAT Amount", xlSum
    ActiveSheet.PivotTables("PivotTable1").AddDataField ActiveSheet.PivotTables( _
        "PivotTable1").PivotFields(Brutto), "Sum of Amount Incl. VAT", xlSum
    
    
Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    Selection.Borders(xlEdgeLeft).LineStyle = xlNone
    Selection.Borders(xlEdgeTop).LineStyle = xlNone
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    Selection.Borders(xlEdgeRight).LineStyle = xlNone
    Selection.Borders(xlInsideVertical).LineStyle = xlNone
    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
    Range("B6").Select
    
'Format rejestru
    Range("B5:R5").Select
    Selection.Copy
    Eliminuj_puste.Select
    Selection.PasteSpecial Paste:=xlPasteFormats, Operation:=xlNone, _
        SkipBlanks:=False, Transpose:=False
    Application.CutCopyMode = False
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    Selection.Borders(xlEdgeLeft).LineStyle = xlNone
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

'Usuwanie arkusza pierwotnego

Sheets("Rejestr_NAV_nowy").Delete

Application.DisplayAlerts = True
Application.ScreenUpdating = True
Exit Sub

End Sub

Sub GenerujSpisTresci()
    Dim wb As Workbook
    Dim wsIndex As Worksheet
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lp As Long
    Dim sheetName As String
    
    Set wb = ActiveWorkbook
    
    ' Wy³¹czenie odœwie¿ania ekranu dla przyspieszenia dzia³ania
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' 1. Usuñ istniej¹cy arkusz "Tab_list", jeœli ju¿ istnieje
    On Error Resume Next
    Set wsIndex = wb.Worksheets("Tab_list")
    On Error GoTo 0
    
    If Not wsIndex Is Nothing Then
        wsIndex.Delete
    End If
    
    ' 2. Utwórz nowy arkusz na pierwszej pozycji
    Set wsIndex = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    wsIndex.Name = "Tab_list"
    
    ' 3. Nag³ówki tabeli
    With wsIndex
        .Cells(1, 1).Value = "Lp."
        .Cells(1, 2).Value = "Tab Name"
        .Range("A1:B1").Font.Bold = True
        .Range("A1:B1").Interior.Color = RGB(220, 230, 241) ' Jasnoniebieskie t³o
    End With
    
    rowNum = 2
    lp = 1
    
    ' 4. Pêtla po wszystkich arkuszach w skoroszycie
    For Each ws In wb.Worksheets
        ' Pomijamy sam arkusz Spisu Treœci
        If ws.Name <> wsIndex.Name Then
            wsIndex.Cells(rowNum, 1).Value = lp
            sheetName = ws.Name
            
            ' Dodanie hiper³¹cza wewnêtrznego (obs³uguje nazwy arkuszy ze spacjami)
            wsIndex.Hyperlinks.Add _
                Anchor:=wsIndex.Cells(rowNum, 2), _
                Address:="", _
                SubAddress:="'" & Replace(sheetName, "'", "''") & "'!A1", _
                TextToDisplay:=sheetName
                
            rowNum = rowNum + 1
            lp = lp + 1
        End If
    Next ws
    
    ' 5. Formatowanie
    wsIndex.Columns("A:B").AutoFit
    wsIndex.Cells(2, 2).Select
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    
End Sub


Sub Red_Green_check()

    Dim rng As Range
    Dim frm As frmConditionalFormat
    Dim fcBetween As FormatCondition
    Dim fcNotBetween As FormatCondition
    Dim f1 As String
    Dim f2 As String
    
    If TypeName(ActiveCell) <> "Range" Then Exit Sub
    Set rng = ActiveCell
    
    Set frm = New frmConditionalFormat
    frm.Show vbModal
    
    If Not frm.Confirmed Then
        Unload frm
        Exit Sub
    End If
    
    f1 = Replace(CStr(frm.MinValue), ",", ".")
    f2 = Replace(CStr(frm.MaxValue), ",", ".")
    
    rng.FormatConditions.Delete
    
    ' Rule 1: Cell value between MinValue and MaxValue -> green + italic (+ optional bold)
    Set fcBetween = rng.FormatConditions.Add( _
        Type:=xlCellValue, _
        Operator:=xlBetween, _
        Formula1:=f1, _
        Formula2:=f2)
    
    With fcBetween.Font
        .Color = RGB(0, 176, 80)
        .Italic = True
        .Bold = frm.UseBold
    End With
    
    ' Rule 2: Cell value not between MinValue and MaxValue -> red + italic (+ optional bold)
    Set fcNotBetween = rng.FormatConditions.Add( _
        Type:=xlCellValue, _
        Operator:=xlNotBetween, _
        Formula1:=f1, _
        Formula2:=f2)
    
    With fcNotBetween.Font
        .Color = RGB(255, 0, 0)
        .Italic = True
        .Bold = frm.UseBold
    End With
    
    Unload frm
End Sub

Sub Show_MWG_Toolbox_help()
    Dim msg As String
    
    msg = "MWG Toolbox - Functions Overview:" & vbCrLf & vbCrLf & _
          "1. VAT register_BC" & vbCrLf & _
          "Processes VAT register data from Business Central with KSeF support. " & _
          "Helps streamline tax reconciliation and reporting in Excel." & vbCrLf & vbCrLf & _
          "2. Kursy walut NBP" & vbCrLf & _
          "Fetches official NBP exchange rates into the workbook. " & _
          "Saves manual lookups and keeps currency conversions consistent. Polish version only." & vbCrLf & vbCrLf & _
          "3. Sheets list" & vbCrLf & _
          "Generates a table of contents or list of worksheets in the workbook. " & _
          "Makes navigating multi-sheet files faster and clearer." & vbCrLf & vbCrLf & _
          "4. Formatting Check Numbers" & vbCrLf & _
          "Checks numeric formatting and flags items using red and green indicators. " & _
          "Helps catch inconsistent number formats before finalizing reports."
          
    MsgBox msg, vbInformation, "MWG Toolbox - Help"
End Sub

Public Sub PL_Instructions()
    ThisWorkbook.FollowHyperlink "https://1drv.ms/b/c/fe001e48d575c458/IQBAyx3cYxU6SJ8oDr59JGkfAcsCqfD2LNtDfiBPKh3V_XM?e=yYumHw"
End Sub

Public Sub GitHub_Repo()
    ThisWorkbook.FollowHyperlink "https://github.com/Metju1331/MWG_Toolbox"
End Sub

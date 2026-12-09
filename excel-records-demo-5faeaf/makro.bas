Attribute VB_Name = "RecordDemo"
Option Explicit

Public Sub BuildRecordDemo()
    Dim source As Worksheet, records As Worksheet, summary As Worksheet
    Dim result As Workbook, inventory As ListObject
    Dim headers As Variant, quantity As Variant
    Dim lastRow As Long, rowIndex As Long, columnIndex As Long

    On Error GoTo Failed
    Set source = ActiveSheet
    headers = Split("SKU,Item_EN,Item_DE,Opening,Received,Shipped,OpenOrders,ReorderPoint", ",")
    For columnIndex = 1 To 8
        If CStr(source.Cells(1, columnIndex).Value2) <> headers(columnIndex - 1) Then GoTo InvalidInput
    Next columnIndex
    lastRow = source.Cells(source.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then GoTo InvalidInput
    For rowIndex = 2 To lastRow
        For columnIndex = 1 To 3
            If Len(Trim$(CStr(source.Cells(rowIndex, columnIndex).Value2))) = 0 Then GoTo InvalidInput
        Next columnIndex
        For columnIndex = 4 To 8
            quantity = source.Cells(rowIndex, columnIndex).Value2
            If VarType(quantity) <> vbDouble Then GoTo InvalidInput
            If quantity < 0 Or quantity > 9999 Or quantity <> Fix(quantity) Then GoTo InvalidInput
        Next columnIndex
        If source.Cells(rowIndex, 6).Value2 > source.Cells(rowIndex, 4).Value2 + source.Cells(rowIndex, 5).Value2 Then GoTo InvalidInput
    Next rowIndex

    Set result = Workbooks.Add(xlWBATWorksheet)
    Set records = result.Worksheets(1)
    records.Name = "Records"
    records.Columns("A:C").NumberFormat = "@"
    records.Range("A1:H" & lastRow).Value2 = source.Range("A1:H" & lastRow).Value2
    records.Range("I1").Value = "On hand"
    records.Range("J1").Value = "Available"
    records.Range("K1").Value = "Status"
    Set inventory = records.ListObjects.Add(xlSrcRange, records.Range("A1:K" & lastRow), , xlYes)
    inventory.Name = "Inventory"
    inventory.TableStyle = "TableStyleMedium4"
    inventory.ListColumns(9).DataBodyRange.FormulaR1C1 = "=RC[-5]+RC[-4]-RC[-3]"
    inventory.ListColumns(10).DataBodyRange.FormulaR1C1 = "=RC[-1]-RC[-3]"
    inventory.ListColumns(11).DataBodyRange.FormulaR1C1 = "=IF(RC[-1]<=RC[-3],""Reorder"",""OK"")"

    With records.Range("D2:F" & lastRow).Validation
        .Add Type:=xlValidateCustom, AlertStyle:=xlValidAlertStop, _
            Formula1:="=ISNUMBER(D2)*(D2=INT(D2))*(D2>=0)*(D2<=9999)*($F2<=$D2+$E2)"
        .IgnoreBlank = False
        .ErrorMessage = "Enter a whole number from 0 to 9999. Shipped units cannot exceed opening stock plus receipts."
        .ShowError = True
    End With
    With records.Range("G2:H" & lastRow).Validation
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
            Operator:=xlBetween, Formula1:="0", Formula2:="9999"
        .IgnoreBlank = False
        .ErrorMessage = "Enter a whole number from 0 to 9999."
        .ShowError = True
    End With
    records.Columns("A:K").AutoFit

    Set summary = result.Worksheets.Add(Before:=records)
    summary.Name = "Summary"
    summary.Range("A1").Value = "Stock and orders"
    summary.Range("A3").Value = "On hand"
    summary.Range("A4").Value = "Open orders"
    summary.Range("A5").Value = "Items to reorder"
    summary.Range("B3").Formula = "=SUM(Inventory[On hand])"
    summary.Range("B4").Formula = "=SUM(Inventory[OpenOrders])"
    summary.Range("B5").Formula = "=COUNTIF(Inventory[Status],""Reorder"")"
    summary.Range("A1:B1").Font.Bold = True
    summary.Range("A1:B1").Interior.Color = RGB(218, 237, 225)
    summary.Range("B3:B5").Font.Bold = True
    summary.Columns("A:B").AutoFit
    summary.Activate
    Exit Sub

InvalidInput:
    MsgBox "Select the imported sample sheet with eight expected columns and valid quantities.", vbExclamation
    Exit Sub
Failed:
    MsgBox "The sample workbook could not be completed. " & Err.Description, vbExclamation
End Sub

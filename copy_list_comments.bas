Attribute VB_Name = "Module1"
'
Sub copy_list_comments()
'
Dim i As Long
Dim j As Long
Dim iflag As Long
Dim s1 As String
Dim s2 As String
Dim target As Range
Dim buf As String

Const SOURCE = vbLf & "<br>" & vbLf
Const SEARCH = "<br>" & vbLf & vbLf
'
    '
    '    ウィンドウを最小化する
    '
    With ActiveWindow
        .WindowState = xlMinimized
    End With
'
Worksheets("入力シート").Activate

    Application.DisplayAlerts = False
    Worksheets("中間シート").Delete
    Worksheets("【削除禁止】中間シート雛形").Copy after:=Worksheets("入力シート")
    Worksheets("【削除禁止】中間シート雛形 (2)").Name = "中間シート"
Worksheets("入力シート").Activate

ID = 0

For i = 3 To 2000
If Cells(i, 1) <> "" Then
 Cells(i, 19) = Cells(i, 11)
 Cells(i, 20) = Cells(i, 12)
Else
 Exit For
End If
Next i

    For Each target In Columns("S").SpecialCells(xlCellTypeConstants)
        
        buf = Replace(target, vbLf, "<br>")
        
        Do While InStr(buf, SOURCE)
            buf = Replace(buf, SOURCE, SEARCH, , 1)
        Loop
        
        target = buf
        buf = Empty
    Next
    For Each target In Columns("T").SpecialCells(xlCellTypeConstants)
        
        buf = Replace(target, vbLf, "<br>")
        
        Do While InStr(buf, SOURCE)
            buf = Replace(buf, SOURCE, SEARCH, , 1)
        Loop
        
        target = buf
        buf = Empty
    Next
    

For i = 3 To 2000
If Cells(i, 1) <> "" Then
    If Cells(i, 1) <> Cells(i - 1, 1) Then
        ID = ID + 1
        j = 0
        Worksheets("中間シート").Cells(2 + ID, 1) = Cells(i, 1)
        Worksheets("中間シート").Cells(2 + ID, 2) = Cells(i, 2)
        Worksheets("中間シート").Cells(2 + ID, 3) = Cells(i, 3)
        Worksheets("中間シート").Cells(2 + ID, 4) = Cells(i, 4)
        Worksheets("中間シート").Cells(2 + ID, 5) = Cells(i, 5)
        Worksheets("中間シート").Cells(2 + ID, 6) = Cells(i, 6)
        Worksheets("中間シート").Cells(2 + ID, 7) = Cells(i, 7)
        Worksheets("中間シート").Cells(2 + ID, 8) = Cells(i, 8)
        Worksheets("中間シート").Cells(2 + ID, 9) = Cells(i, 9)
        Worksheets("中間シート").Cells(2 + ID, 10) = Cells(i, 10)
        Worksheets("中間シート").Cells(2 + ID, 11) = "・" & Cells(i, 19)
        Worksheets("中間シート").Cells(2 + ID, 12) = "・" & Cells(i, 20)
        Worksheets("中間シート").Cells(2 + ID, 13) = Cells(i, 13)
        Worksheets("中間シート").Cells(2 + ID, 14) = Cells(i, 14)
        Worksheets("中間シート").Cells(2 + ID, 15) = Cells(i, 15)
        Worksheets("中間シート").Cells(2 + ID, 16) = Cells(i, 16)
    Else
        j = j + 1
        Worksheets("中間シート").Cells(2 + ID, 11) = Worksheets("中間シート").Cells(2 + ID, 11) & "<BR>・" & Cells(i, 19)
        Worksheets("中間シート").Cells(2 + ID, 12) = Worksheets("中間シート").Cells(2 + ID, 12) & "<BR>・" & Cells(i, 20)
End If
Else
 Exit For
End If
Next i

    ' ウィンドウ最大化
    With ActiveWindow
        .WindowState = xlMaximized
    End With

End Sub

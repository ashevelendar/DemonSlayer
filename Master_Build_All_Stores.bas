Attribute VB_Name = "Master_Build_All_Stores"
Option Explicit

Sub Master_Build_All_Stores()
    Dim wsCodes As Worksheet, wsRaw As Worksheet, wsRawMFG As Worksheet, wsOut As Worksheet
    Dim codeCell As Range, foundRow As Range
    Dim outRow As Long
    Dim rawCode As String, todayStr As String, first3 As String
    Dim poBoxFlag As Boolean
    Dim lookupWS As Worksheet, lookupRng As Range, foundCell As Range
    Dim BJval As String, valI As String, valM As String
    Dim i As Long, cleanVal As String, combinedCodes As String

    ' --- 1. SHEET SETUP ---
    Set wsCodes = ThisWorkbook.Worksheets("CodesGoHere")
    Set wsRaw = ThisWorkbook.Worksheets("Raw")
    Set wsRawMFG = ThisWorkbook.Worksheets("RawMFG")
    Set wsOut = ThisWorkbook.Worksheets("Stores S04 XZY XXXXYYZZ")
    Set lookupWS = ThisWorkbook.Worksheets("Sale Offices")

    ' --- 2. CONCATENATE CODES (A2:A26 -> Single B2 String) ---
    combinedCodes = ""
    For i = 2 To 26
        cleanVal = Trim(CStr(wsCodes.Cells(i, "A").value))
        If cleanVal <> "" Then
            ' Clean individual code using the function below
            cleanVal = CleanText(cleanVal)

            ' Keep only the code before the first space.
            ' This allows entries such as "MFG926 Ardwick" to become "MFG926".
            If InStr(cleanVal, " ") > 0 Then
                cleanVal = Left(cleanVal, InStr(cleanVal, " ") - 1)
            End If

            ' Build the string with a space (TEXTJOIN logic)
            If combinedCodes = "" Then
                combinedCodes = cleanVal
            Else
                combinedCodes = combinedCodes & " " & cleanVal
            End If
        End If
    Next i
    
    ' Put the final joined string into B2
    wsCodes.Range("B2").value = combinedCodes

    ' --- 3. CLEAR OLD OUTPUT DATA ---
    wsOut.Rows("2:" & wsOut.Rows.Count).ClearContents
    wsOut.Rows("2:" & wsOut.Rows.Count).NumberFormat = "General"

    outRow = 2
    todayStr = Format(Date, "yymmdd")

    ' --- 4. MAIN LOOP (Pulling from individual codes in A2:A26) ---
    ' Note: We still loop through individual codes to find them in Raw sheets
    For Each codeCell In wsCodes.Range("A2:A26")
        rawCode = CleanText(codeCell.value)

        ' Keep only the code before the first space.
        ' This allows entries such as "MFG926 Ardwick" to be treated as "MFG926".
        If InStr(rawCode, " ") > 0 Then
            rawCode = Left(rawCode, InStr(rawCode, " ") - 1)
        End If

        If rawCode <> "" Then
            first3 = Left(rawCode, 3)

            ' SEARCH STANDARD "RAW" SHEET
            Set foundRow = wsRaw.Columns("AL").Find(What:=rawCode, LookAt:=xlWhole, MatchCase:=False)

            If Not foundRow Is Nothing Then
                wsOut.Cells(outRow, "A").value = first3 & todayStr
                wsOut.Cells(outRow, "B").value = "S04"
                wsOut.Cells(outRow, "C").value = rawCode
                wsOut.Cells(outRow, "D").value = CleanText(wsRaw.Cells(foundRow.Row, "L").value)
                
                valI = CleanText(wsRaw.Cells(foundRow.Row, "I").value)
                valM = CleanText(wsRaw.Cells(foundRow.Row, "M").value)
                wsOut.Cells(outRow, "E").value = Trim(valI & " " & valM)

                wsOut.Cells(outRow, "F").value = CleanText(wsRaw.Cells(foundRow.Row, "S").value)
                wsOut.Cells(outRow, "G").value = CleanText(wsRaw.Cells(foundRow.Row, "T").value)
                wsOut.Cells(outRow, "H").value = CleanText(wsRaw.Cells(foundRow.Row, "U").value)
                wsOut.Cells(outRow, "I").value = CleanText(wsRaw.Cells(foundRow.Row, "V").value)
                wsOut.Cells(outRow, "J").value = CleanText(wsRaw.Cells(foundRow.Row, "W").value)
                
                BJval = CleanText(wsRaw.Cells(foundRow.Row, "N").value)

                ' --- SPECIAL OVERRIDE RULE ---
                If InStr(1, UCase(BJval), "CC-SYS21/CC-WMI", vbTextCompare) > 0 Then
                    wsOut.Cells(outRow, "BJ").value = "CC"
                    wsOut.Cells(outRow, "BI").value = "GIN COLDCALL"
                Else
                    If UCase(BJval) = "OX/CC-WMI" Then BJval = "CC"
                    wsOut.Cells(outRow, "BJ").value = BJval

                    Set foundCell = lookupWS.Range("A2:A27").Find(What:=BJval, LookAt:=xlWhole, MatchCase:=False)

                    If Not foundCell Is Nothing Then
                        wsOut.Cells(outRow, "BI").value = CleanText(foundCell.Offset(0, 1).value)
                    Else
                        wsOut.Cells(outRow, "BI").value = ""
                    End If
                End If
                
                GoTo FillDefaults

            Else
                ' SEARCH "RAW_MFG" SHEET
                Set foundRow = wsRawMFG.Columns("L").Find(What:=rawCode, LookAt:=xlWhole, MatchCase:=False)

                If Not foundRow Is Nothing Then
                    wsOut.Cells(outRow, "A").value = "MFG" & todayStr
                    wsOut.Cells(outRow, "B").value = "S04"
                    wsOut.Cells(outRow, "C").value = CleanText(wsRawMFG.Cells(foundRow.Row, "L").value)
                    wsOut.Cells(outRow, "D").value = CleanText(wsRawMFG.Cells(foundRow.Row, "O").value)
                    wsOut.Cells(outRow, "E").value = "MOTOR FUEL GROUP"
                    
                    wsOut.Cells(outRow, "F").value = CleanText(wsRawMFG.Cells(foundRow.Row, "P").value)
                    wsOut.Cells(outRow, "G").value = CleanText(wsRawMFG.Cells(foundRow.Row, "Q").value)
                    wsOut.Cells(outRow, "H").value = CleanText(wsRawMFG.Cells(foundRow.Row, "R").value)
                    wsOut.Cells(outRow, "I").value = CleanText(wsRawMFG.Cells(foundRow.Row, "S").value)
                    wsOut.Cells(outRow, "J").value = CleanText(wsRawMFG.Cells(foundRow.Row, "T").value)

                    BJval = CleanText(wsRawMFG.Cells(foundRow.Row, "W").value)
                    If UCase(BJval) = "OX/CC-WMI" Then BJval = "CC"
                    wsOut.Cells(outRow, "BJ").value = BJval
                    
                    Set foundCell = lookupWS.Range("A2:A27").Find(What:=BJval, LookAt:=xlWhole, MatchCase:=False)
                    If Not foundCell Is Nothing Then
                        wsOut.Cells(outRow, "BI").value = CleanText(foundCell.Offset(0, 1).value)
                    Else
                        wsOut.Cells(outRow, "BI").value = ""
                    End If
                    
                    first3 = "MFG"
                    GoTo FillDefaults
                End If
            End If
        End If
        GoTo SkipRow

FillDefaults:
        wsOut.Cells(outRow, "K").value = 826
        poBoxFlag = ContainsPOBox(wsOut.Cells(outRow, "F").value) Or ContainsPOBox(wsOut.Cells(outRow, "G").value)
        wsOut.Cells(outRow, "L").value = IIf(poBoxFlag, "123456789", "")
        wsOut.Cells(outRow, "N").value = 0
        wsOut.Cells(outRow, "S").value = 10
        wsOut.Cells(outRow, "T").Resize(1, 3).value = 0
        wsOut.Cells(outRow, "W").value = first3
        wsOut.Cells(outRow, "AC").value = "N"
        wsOut.Cells(outRow, "AD").value = "BX1"
        wsOut.Cells(outRow, "AE").value = 5
        wsOut.Cells(outRow, "AH").value = "S04"
        wsOut.Cells(outRow, "AI").value = 0
        wsOut.Cells(outRow, "AJ").value = "D"
        wsOut.Cells(outRow, "AS").Resize(1, 3).value = 1
        wsOut.Cells(outRow, "AX").value = 0
        wsOut.Cells(outRow, "BE").Resize(1, 3).value = 0
        wsOut.Cells(outRow, "BK").Resize(1, 9).value = ""
        wsOut.Cells(outRow, "BT").value = "Y"
        wsOut.Cells(outRow, "BU").Resize(1, 10).value = ""
        wsOut.Cells(outRow, "CC").value = 6
        wsOut.Cells(outRow, "CD").Resize(1, 2).value = 0
        
        ' Highlight blanks in H, I, J
        Dim colCheck As Variant
        For Each colCheck In Array("H", "I", "J")
            With wsOut.Cells(outRow, colCheck)
                If Trim(.value) = "" Then
                    .Interior.Color = RGB(255, 0, 0) ' Red fill
                Else
                    .Interior.ColorIndex = xlNone ' Clear fill if not blank
                End If
            End With
        Next colCheck

        outRow = outRow + 1
SkipRow:
    Next codeCell
    
    ' --- 5. SORT THE OUTPUT DATA BY COLUMN C ---
    If outRow > 2 Then
        wsOut.Range("A1:CE" & (outRow - 1)).Sort _
            Key1:=wsOut.Range("C1"), Order1:=xlAscending, Header:=xlYes
    End If
    
End Sub
    
    
' --- HELPERS ---

Function CleanText(ByVal txt As Variant) As String
    Dim s As String
    Dim i As Long

    If IsError(txt) Or IsEmpty(txt) Then
        CleanText = ""
        Exit Function
    End If

    s = CStr(txt)

    ' Remove control characters (CHAR 0-31)
    For i = 0 To 31
        s = Replace(s, Chr(i), "")
    Next i

    ' Normalise spaces
    ' CHAR(160) = Non-breaking/fake space
    s = Replace(s, Chr(160), " ")

    ' Normalise problematic dashes
    ' CHAR(150) = En dash
    ' CHAR(151) = Em dash
    ' CHAR(45)  = Standard hyphen-minus
    s = Replace(s, Chr(150), Chr(45))
    s = Replace(s, Chr(151), Chr(45))

    ' Remove unwanted punctuation
    s = Replace(s, ",", "")
    s = Replace(s, "'", "")
    s = Replace(s, """", "")
    s = Replace(s, ".", "")

    ' Remove accented characters
    s = RemoveAccents(s)

    ' Remove duplicate spaces and trim
    s = Application.WorksheetFunction.Trim(s)

    ' Convert to uppercase
    CleanText = UCase(s)

End Function

Function RemoveAccents(ByVal s As String) As String
    Dim accents As Variant, replacements As Variant, i As Long
    accents = Array("�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�", "�")
    replacements = Array("a", "a", "a", "a", "a", "a", "e", "e", "e", "e", "i", "i", "i", "i", "o", "o", "o", "o", "o", "u", "u", "u", "u", "c", "n", "A", "A", "A", "A", "A", "A", "E", "E", "E", "E", "I", "I", "I", "I", "O", "O", "O", "O", "O", "U", "U", "U", "U", "C", "N")
    For i = LBound(accents) To UBound(accents): s = Replace(s, accents(i), replacements(i)): Next i
    RemoveAccents = s
End Function

Function ContainsPOBox(ByVal s As String) As Boolean
    s = LCase(s)
    ContainsPOBox = (InStr(s, "po box") > 0 Or InStr(s, "pobox") > 0 Or InStr(s, "p.o box") > 0 Or InStr(s, "p.o. box") > 0)
End Function


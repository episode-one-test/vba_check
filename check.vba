Option Explicit

' ========================================================
' 見出し番号ルール検証マクロ
' 対象レベル:
'   Level1: 1, 2, 3, ...
'   Level2: 1.1, 1.2, ... (Heading 2)
'   Level3: 1.1.1, 1.1.2, ... (Heading 3)
'   Level4: （1）, （2）, （3）, ... (Heading 4)
'   Level5: （A）, （B）, （C）, ... (Heading 5)
' ========================================================

Sub CheckHeadingNumbers()
    Dim srcDoc As Document
    Dim para As Paragraph
    Dim errors() As String
    Dim errCount As Long

    ' --- 状態管理 ---
    Dim lastNum1 As Long
    Dim lastNum2 As Long
    Dim lastNum3 As Long
    Dim lastNum4 As Long
    Dim lastNum5 As Long

    Set srcDoc = ActiveDocument
    errCount = 0
    ReDim errors(0)

    lastNum1 = 0 : lastNum2 = 0 : lastNum3 = 0
    lastNum4 = 0 : lastNum5 = 0

    Dim lineNum As Long
    lineNum = 0

    For Each para In srcDoc.Paragraphs
        Dim hLevel As Long
        hLevel = GetHeadingLevel(para)
        If hLevel = 0 Then GoTo NextPara

        lineNum = lineNum + 1
        Dim headText As String
        headText = Trim(para.Range.Text)

        Dim errMsg As String
        errMsg = ""

        Select Case hLevel

        ' ---- Level 1 ----
        Case 1
            Dim n1 As Long
            n1 = ExtractLevel1(headText)
            If n1 = -1 Then
                errMsg = "[L1] フォーマット不正"
            ElseIf lastNum1 = 0 Then
                If n1 <> 1 Then errMsg = "[L1] 最初が1でない (実:" & n1 & ")"
            Else
                If n1 = lastNum1 Then
                    errMsg = "[L1] 番号が変わっていない (前:" & lastNum1 & " 実:" & n1 & ")"
                ElseIf n1 < lastNum1 Then
                    errMsg = "[L1] 番号が戻っている (前:" & lastNum1 & " 実:" & n1 & ")"
                ElseIf n1 > lastNum1 + 1 Then
                    errMsg = "[L1] 番号が飛んでいる (前:" & lastNum1 & " 実:" & n1 & ")"
                End If
            End If
            If errMsg = "" Then
                lastNum1 = n1
                lastNum2 = 0 : lastNum3 = 0 : lastNum4 = 0 : lastNum5 = 0
            End If

        ' ---- Level 2 ----
        Case 2
            Dim n2_1 As Long, n2_2 As Long
            If Not ExtractLevel2(headText, n2_1, n2_2) Then
                errMsg = "[L2] フォーマット不正"
            ElseIf lastNum1 > 0 And n2_1 <> lastNum1 Then
                errMsg = "[L2] 親(L1)番号不一致 (期待:" & lastNum1 & " 実:" & n2_1 & ")"
            ElseIf lastNum2 = 0 Then
                If n2_2 <> 1 Then errMsg = "[L2] このL1配下の最初が1でない (実:" & n2_2 & ")"
            Else
                If n2_2 = lastNum2 Then
                    errMsg = "[L2] 番号が変わっていない (前:" & n2_1 & "." & lastNum2 & " 実:" & n2_1 & "." & n2_2 & ")"
                ElseIf n2_2 < lastNum2 Then
                    errMsg = "[L2] 番号が戻っている (前:" & n2_1 & "." & lastNum2 & " 実:" & n2_1 & "." & n2_2 & ")"
                ElseIf n2_2 > lastNum2 + 1 Then
                    errMsg = "[L2] 番号が飛んでいる (前:" & n2_1 & "." & lastNum2 & " 実:" & n2_1 & "." & n2_2 & ")"
                End If
            End If
            If errMsg = "" Then
                lastNum2 = n2_2
                lastNum3 = 0 : lastNum4 = 0 : lastNum5 = 0
            End If

        ' ---- Level 3 ----
        Case 3
            Dim n3_1 As Long, n3_2 As Long, n3_3 As Long
            If Not ExtractLevel3(headText, n3_1, n3_2, n3_3) Then
                errMsg = "[L3] フォーマット不正"
            ElseIf lastNum1 > 0 And n3_1 <> lastNum1 Then
                errMsg = "[L3] 親(L1)番号不一致 (期待:" & lastNum1 & " 実:" & n3_1 & ")"
            ElseIf lastNum2 > 0 And n3_2 <> lastNum2 Then
                errMsg = "[L3] 親(L2)番号不一致 (期待:" & lastNum2 & " 実:" & n3_2 & ")"
            ElseIf lastNum3 = 0 Then
                If n3_3 <> 1 Then errMsg = "[L3] このL2配下の最初が1でない (実:" & n3_3 & ")"
            Else
                If n3_3 = lastNum3 Then
                    errMsg = "[L3] 番号が変わっていない (前:" & lastNum3 & " 実:" & n3_3 & ")"
                ElseIf n3_3 < lastNum3 Then
                    errMsg = "[L3] 番号が戻っている (前:" & lastNum3 & " 実:" & n3_3 & ")"
                ElseIf n3_3 > lastNum3 + 1 Then
                    errMsg = "[L3] 番号が飛んでいる (前:" & lastNum3 & " 実:" & n3_3 & ")"
                End If
            End If
            If errMsg = "" Then
                lastNum3 = n3_3
                lastNum4 = 0 : lastNum5 = 0
            End If

        ' ---- Level 4 ----
        Case 4
            Dim n4 As Long
            n4 = ExtractLevel4(headText)
            If n4 = -1 Then
                errMsg = "[L4] フォーマット不正 (期待:（1）（2）...)"
            ElseIf lastNum4 = 0 Then
                If n4 <> 1 Then errMsg = "[L4] このセクション配下の最初が1でない (実:" & n4 & ")"
            Else
                If n4 = lastNum4 Then
                    errMsg = "[L4] 番号が変わっていない (前:（" & lastNum4 & "） 実:（" & n4 & "）)"
                ElseIf n4 < lastNum4 Then
                    errMsg = "[L4] 番号が戻っている (前:（" & lastNum4 & "） 実:（" & n4 & "）)"
                ElseIf n4 > lastNum4 + 1 Then
                    errMsg = "[L4] 番号が飛んでいる (前:（" & lastNum4 & "） 実:（" & n4 & "）)"
                End If
            End If
            If errMsg = "" Then
                lastNum4 = n4
                lastNum5 = 0
            End If

        ' ---- Level 5 ----
        Case 5
            Dim n5 As Long
            n5 = ExtractLevel5(headText)
            If n5 = -1 Then
                errMsg = "[L5] フォーマット不正 (期待:（A）（B）...)"
            ElseIf lastNum5 = -1 Then   ' 未出現
                If n5 <> 0 Then errMsg = "[L5] このセクション配下の最初がAでない (実:" & Chr(65 + n5) & ")"
            Else
                If n5 = lastNum5 Then
                    errMsg = "[L5] 番号が変わっていない (前:（" & Chr(65 + lastNum5) & "）)"
                ElseIf n5 < lastNum5 Then
                    errMsg = "[L5] 番号が戻っている (前:（" & Chr(65 + lastNum5) & "） 実:（" & Chr(65 + n5) & "）)"
                ElseIf n5 > lastNum5 + 1 Then
                    errMsg = "[L5] 番号が飛んでいる (前:（" & Chr(65 + lastNum5) & "） 実:（" & Chr(65 + n5) & "）)"
                End If
            End If
            If errMsg = "" Then lastNum5 = n5

        End Select

        ' エラー記録（見出しテキストの先頭40文字まで）
        If errMsg <> "" Then
            Dim snippet As String
            snippet = headText
            If Len(snippet) > 40 Then snippet = Left(snippet, 40) & "..."
            ReDim Preserve errors(errCount)
            errors(errCount) = "見出し#" & lineNum & " " & errMsg & Chr(10) & "  >" & snippet
            errCount = errCount + 1
        End If

NextPara:
    Next para

    ' --- メッセージボックスに結果表示 ---
    Dim msg As String
    msg = "【見出し番号チェック結果】" & Chr(10)
    msg = msg & "対象: " & srcDoc.Name & Chr(10)
    msg = msg & String(40, "-") & Chr(10)

    If errCount = 0 Then
        msg = msg & Chr(10) & "✅ エラーは検出されませんでした！"
    Else
        msg = msg & "❌ " & errCount & " 件のエラーを検出" & Chr(10) & Chr(10)
        Dim i As Long
        For i = 0 To errCount - 1
            msg = msg & "[" & (i + 1) & "] " & errors(i) & Chr(10) & Chr(10)
        Next i
    End If

    MsgBox msg, vbInformation, "見出し番号チェック"
End Sub

' ================================================
' ヘルパー: 段落の見出しレベルを返す (0=非見出し)
' ================================================
Function GetHeadingLevel(para As Paragraph) As Long
    Select Case para.Style.NameLocal
        Case "見出し 1", "Heading 1": GetHeadingLevel = 1
        Case "見出し 2", "Heading 2": GetHeadingLevel = 2
        Case "見出し 3", "Heading 3": GetHeadingLevel = 3
        Case "見出し 4", "Heading 4": GetHeadingLevel = 4
        Case "見出し 5", "Heading 5": GetHeadingLevel = 5
        Case Else:                    GetHeadingLevel = 0
    End Select
End Function

' ================================================
' Level1: "3 タイトル" -> 3 / 失敗:-1
' ================================================
Function ExtractLevel1(txt As String) As Long
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^(\d+)(\s|$)"
    If re.Test(txt) Then
        ExtractLevel1 = CLng(re.Execute(txt)(0).SubMatches(0))
    Else
        ExtractLevel1 = -1
    End If
End Function

' ================================================
' Level2: "1.2 タイトル" -> (1,2) / 失敗:False
' ================================================
Function ExtractLevel2(txt As String, ByRef p1 As Long, ByRef p2 As Long) As Boolean
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^(\d+)\.(\d+)(\s|$)"
    If re.Test(txt) Then
        p1 = CLng(re.Execute(txt)(0).SubMatches(0))
        p2 = CLng(re.Execute(txt)(0).SubMatches(1))
        ExtractLevel2 = True
    Else
        ExtractLevel2 = False
    End If
End Function

' ================================================
' Level3: "1.2.3 タイトル" -> (1,2,3) / 失敗:False
' ================================================
Function ExtractLevel3(txt As String, ByRef p1 As Long, ByRef p2 As Long, ByRef p3 As Long) As Boolean
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^(\d+)\.(\d+)\.(\d+)(\s|$)"
    If re.Test(txt) Then
        p1 = CLng(re.Execute(txt)(0).SubMatches(0))
        p2 = CLng(re.Execute(txt)(0).SubMatches(1))
        p3 = CLng(re.Execute(txt)(0).SubMatches(2))
        ExtractLevel3 = True
    Else
        ExtractLevel3 = False
    End If
End Function

' ================================================
' Level4: "（2）タイトル" or "(2)タイトル" -> 2 / 失敗:-1
' ================================================
Function ExtractLevel4(txt As String) As Long
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^[（\(](\d+)[）\)]"
    If re.Test(txt) Then
        ExtractLevel4 = CLng(re.Execute(txt)(0).SubMatches(0))
    Else
        ExtractLevel4 = -1
    End If
End Function

' ================================================
' Level5: "（B）タイトル" or "(B)タイトル" -> 1(A=0) / 失敗:-1
' ================================================
Function ExtractLevel5(txt As String) As Long
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^[（\(]([A-Za-z])[）\)]"
    If re.Test(txt) Then
        ExtractLevel5 = Asc(UCase(re.Execute(txt)(0).SubMatches(0))) - 65
    Else
        ExtractLevel5 = -1
    End If
End Function

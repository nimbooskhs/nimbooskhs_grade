Attribute VB_Name = "성적등급산출"
Option Explicit

' ===== 설정 (필요하면 여기만 고치세요) =====
Const RATIO_SHEET As String = "반영비율"   ' 반영비율이 있는 시트 이름
Const CUT_SHEET As String = "컷기준"       ' 성취도 컷 기준이 있는 시트 이름
Const DATA_SHEET As String = "점수"        ' 점수가 있는 시트 이름
Const CUTOUT_SHEET As String = "등급컷"     ' 고사별 5등급 컷을 표시할 시트 이름
Const MAXN As Long = 5000                 ' 점수 파일 하나에서 읽을 수 있는 최대 학생 수
Const HEADER_ROW As Long = 1               ' 데이터 시트의 머리글 행
Const MISSING_TXT As String = "미응시"     ' 점수가 비었거나 숫자가 아닐 때 표시
Const SCORE_DIGITS As Long = 0             ' 원점수(환산점수) 반올림 자리수 (0 = 소수 첫째자리에서 반올림해 일의 자리까지)

' 실행: 어느 시트에서 실행해도 '점수' 시트를 대상으로 계산합니다.
Sub 성적등급산출()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DATA_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Set ws = ActiveSheet

    ' --- 열 찾기 ---
    Dim cId As Long, c1 As Long, c2 As Long, cP1 As Long, cP2 As Long, cS As Long
    cId = FindCol(ws, "학번")
    c1 = FindCol(ws, "1차고사")
    c2 = FindCol(ws, "2차고사")
    cP1 = FindCol(ws, "수행평가1")
    cP2 = FindCol(ws, "수행평가2")
    cS = FindCol(ws, "원점수")
    If c1 = 0 Or c2 = 0 Or cP1 = 0 Or cP2 = 0 Or cS = 0 Then
        MsgBox "1차고사 / 2차고사 / 수행평가1 / 수행평가2 / 원점수 열 머리글을 찾지 못했습니다." & vbCrLf & _
               "'" & DATA_SHEET & "' 시트의 첫 줄(머리글)이 안내와 같은지 확인하세요.", vbExclamation
        Exit Sub
    End If
    If cId = 0 Then cId = 1

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, cId).End(xlUp).Row
    If lastRow <= HEADER_ROW Then
        MsgBox "데이터가 없습니다.", vbExclamation
        Exit Sub
    End If

    ' --- 반영비율 읽기 ---
    Dim ratio(1 To 4) As Double, tot As Double, k As Long
    Dim ratioNote As String
    ratio(1) = 30: ratio(2) = 30: ratio(3) = 20: ratio(4) = 20
    If Not ReadRatios(ratio) Then
        ratioNote = "'" & RATIO_SHEET & "' 시트를 읽지 못해 기본 비율(30/30/20/20)을 썼습니다."
    End If
    For k = 1 To 4: tot = tot + ratio(k): Next k
    If tot > 0 And tot <= 1.0001 Then   ' 30%를 0.3으로 입력한 경우
        For k = 1 To 4: ratio(k) = ratio(k) * 100: Next k
        tot = tot * 100
    End If
    If Abs(tot - 100) > 0.001 Then
        If MsgBox("반영비율 합계가 100이 아닙니다 (현재 " & tot & "). 그대로 계산할까요?", _
                  vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If

    ' --- 컷 읽기 ---
    Dim cutS(1 To 4) As Double
    Dim cutNote As String
    If Not ReadCuts("원점수", cutS) Then cutNote = "원점수"

    ' --- 출력 열 (이미 있으면 같은 열에 덮어씀) ---
    Dim oS As Long, oRank As Long, oGrade As Long
    oS = GetOrAddCol(ws, "원점수 성취도")
    oRank = GetOrAddCol(ws, "원점수 석차")
    oGrade = GetOrAddCol(ws, "원점수 석차등급")

    Dim n As Long
    n = lastRow - HEADER_ROW

    Dim v1 As Variant, v2 As Variant, vP1 As Variant, vP2 As Variant
    v1 = ws.Range(ws.Cells(HEADER_ROW + 1, c1), ws.Cells(lastRow, c1)).Value
    v2 = ws.Range(ws.Cells(HEADER_ROW + 1, c2), ws.Cells(lastRow, c2)).Value
    vP1 = ws.Range(ws.Cells(HEADER_ROW + 1, cP1), ws.Cells(lastRow, cP1)).Value
    vP2 = ws.Range(ws.Cells(HEADER_ROW + 1, cP2), ws.Cells(lastRow, cP2)).Value

    ' --- 원점수(환산점수) 계산: 하나라도 비면 "미응시" ---
    Dim vS() As Variant, raw() As Double, ok() As Boolean
    Dim i As Long, j As Long, cnt As Long
    ReDim vS(1 To n, 1 To 1): ReDim raw(1 To n): ReDim ok(1 To n)
    Dim x1() As Double, x2() As Double, ok1() As Boolean, ok2() As Boolean
    ReDim x1(1 To n): ReDim x2(1 To n): ReDim ok1(1 To n): ReDim ok2(1 To n)
    For i = 1 To n
        If IsNum(v1(i, 1)) Then
            x1(i) = RoundHalfUp(CDbl(v1(i, 1)), 6): ok1(i) = True
        End If
        If IsNum(v2(i, 1)) Then
            x2(i) = RoundHalfUp(CDbl(v2(i, 1)), 6): ok2(i) = True
        End If
        If IsNum(v1(i, 1)) And IsNum(v2(i, 1)) And IsNum(vP1(i, 1)) And IsNum(vP2(i, 1)) Then
            ' 석차(동점 판정)용: 소수점 아래까지 본 점수 (부동소수 오차만 6자리에서 정리)
            raw(i) = RoundHalfUp(CDbl(v1(i, 1)) * ratio(1) / 100 + CDbl(v2(i, 1)) * ratio(2) / 100 + _
                                 CDbl(vP1(i, 1)) * ratio(3) / 100 + CDbl(vP2(i, 1)) * ratio(4) / 100, 6)
            ok(i) = True
            ' 표시용 원점수(환산점수), 성취도 판정용: 소수 첫째자리에서 반올림
            vS(i, 1) = RoundHalfUp(raw(i), SCORE_DIGITS)
            cnt = cnt + 1
        Else
            vS(i, 1) = MISSING_TXT
        End If
    Next i

    ' --- 누적 인원 경계 (10/34/66/90%, 반올림) ---
    Dim b(1 To 4) As Long
    b(1) = CLng(RoundHalfUp(cnt * 0.1, 0))
    b(2) = CLng(RoundHalfUp(cnt * 0.34, 0))
    b(3) = CLng(RoundHalfUp(cnt * 0.66, 0))
    b(4) = CLng(RoundHalfUp(cnt * 0.9, 0))

    Dim rS() As Variant
    Dim rRank() As Variant, rGrade() As Variant
    ReDim rS(1 To n, 1 To 1)
    ReDim rRank(1 To n, 1 To 1): ReDim rGrade(1 To n, 1 To 1)

    Dim rk As Long
    For i = 1 To n
        rS(i, 1) = Achv(vS(i, 1), cutS)

        If ok(i) Then
            ' 소수점 아래까지 같은 점수면 동점자 -> 같은 석차, 경계에 걸리면 모두 상위 등급
            rk = 1
            For j = 1 To n
                If ok(j) Then
                    If raw(j) > raw(i) Then rk = rk + 1
                End If
            Next j
            rRank(i, 1) = rk
            If rk <= b(1) Then
                rGrade(i, 1) = 1
            ElseIf rk <= b(2) Then
                rGrade(i, 1) = 2
            ElseIf rk <= b(3) Then
                rGrade(i, 1) = 3
            ElseIf rk <= b(4) Then
                rGrade(i, 1) = 4
            Else
                rGrade(i, 1) = 5
            End If
        Else
            rRank(i, 1) = MISSING_TXT
            rGrade(i, 1) = MISSING_TXT
        End If
    Next i

    ' --- 결과 쓰기 ---
    ws.Range(ws.Cells(HEADER_ROW + 1, cS), ws.Cells(lastRow, cS)).Value = vS
    ws.Range(ws.Cells(HEADER_ROW + 1, oS), ws.Cells(lastRow, oS)).Value = rS
    ws.Range(ws.Cells(HEADER_ROW + 1, oRank), ws.Cells(lastRow, oRank)).Value = rRank
    ws.Range(ws.Cells(HEADER_ROW + 1, oGrade), ws.Cells(lastRow, oGrade)).Value = rGrade

    ' --- 고사별 5등급 컷 표시 ---
    Dim wc As Worksheet
    On Error Resume Next
    Set wc = ThisWorkbook.Worksheets(CUTOUT_SHEET)
    On Error GoTo 0
    If wc Is Nothing Then
        Set wc = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wc.Name = CUTOUT_SHEET
    End If
    wc.Cells.Clear
    wc.Cells(1, 1).Value = "고사별 5등급 컷 (석차등급 기준)"
    wc.Cells(1, 1).Font.Bold = True
    wc.Cells(2, 1).Value = "점수는 소수점 아래까지 본 값입니다. 최저점이 해당 등급의 컷(그 점수 이상이면 이 등급 이상)입니다. 동점자는 모두 상위 등급에 포함됩니다."
    Dim nr As Long
    nr = 4
    nr = WriteCuts(wc, nr, "1차고사", x1, ok1, n)
    nr = WriteCuts(wc, nr, "2차고사", x2, ok2, n)
    nr = WriteCuts(wc, nr, "원점수(환산점수)", raw, ok, n)
    wc.Columns(1).ColumnWidth = 22
    wc.Columns(2).ColumnWidth = 16
    wc.Columns(3).ColumnWidth = 10
    wc.Columns(4).ColumnWidth = 12
    wc.Columns(5).ColumnWidth = 14

    Dim done As String
    done = "완료: 응시 " & cnt & "명 / 전체 " & n & "명" & vbCrLf & _
           "반영비율(1차/2차/수행1/수행2) " & ratio(1) & "/" & ratio(2) & "/" & ratio(3) & "/" & ratio(4) & vbCrLf & _
           "석차등급 경계(누적 인원) " & b(1) & " / " & b(2) & " / " & b(3) & " / " & b(4) & vbCrLf & _
           "고사별 5등급 컷은 '" & CUTOUT_SHEET & "' 시트에 표시했습니다."
    If ratioNote <> "" Then done = done & vbCrLf & ratioNote
    If cutNote <> "" Then
        done = done & vbCrLf & "[" & cutNote & "] 컷을 '" & CUT_SHEET & "' 시트에서 못 찾아 기본값(90/80/70/60)을 썼습니다."
    End If
    ws.Activate
    MsgBox done, vbInformation
End Sub

' 한 고사의 5등급별 인원·최고점·최저점(컷)을 r행부터 표로 쓰고, 다음에 쓸 행 번호를 돌려줌
Private Function WriteCuts(wc As Worksheet, ByVal r As Long, ByVal label As String, _
                           vals() As Double, flag() As Boolean, ByVal n As Long) As Long
    Dim i As Long, j As Long, cnt As Long, rk As Long, g As Long
    Dim b(1 To 4) As Long
    Dim gc(1 To 5) As Long, gmax(1 To 5) As Double, gmin(1 To 5) As Double
    For i = 1 To n
        If flag(i) Then cnt = cnt + 1
    Next i
    b(1) = CLng(RoundHalfUp(cnt * 0.1, 0))
    b(2) = CLng(RoundHalfUp(cnt * 0.34, 0))
    b(3) = CLng(RoundHalfUp(cnt * 0.66, 0))
    b(4) = CLng(RoundHalfUp(cnt * 0.9, 0))
    For i = 1 To n
        If flag(i) Then
            rk = 1
            For j = 1 To n
                If flag(j) Then
                    If vals(j) > vals(i) Then rk = rk + 1
                End If
            Next j
            If rk <= b(1) Then
                g = 1
            ElseIf rk <= b(2) Then
                g = 2
            ElseIf rk <= b(3) Then
                g = 3
            ElseIf rk <= b(4) Then
                g = 4
            Else
                g = 5
            End If
            If gc(g) = 0 Then
                gmax(g) = vals(i): gmin(g) = vals(i)
            Else
                If vals(i) > gmax(g) Then gmax(g) = vals(i)
                If vals(i) < gmin(g) Then gmin(g) = vals(i)
            End If
            gc(g) = gc(g) + 1
        End If
    Next i

    wc.Cells(r, 1).Value = label & " (응시 " & cnt & "명)"
    wc.Cells(r, 1).Font.Bold = True
    wc.Cells(r + 1, 1).Value = "등급"
    wc.Cells(r + 1, 2).Value = "누적 인원 경계"
    wc.Cells(r + 1, 3).Value = "인원"
    wc.Cells(r + 1, 4).Value = "최고점"
    wc.Cells(r + 1, 5).Value = "최저점(컷)"
    wc.Range(wc.Cells(r + 1, 1), wc.Cells(r + 1, 5)).Font.Bold = True
    For g = 1 To 5
        wc.Cells(r + 1 + g, 1).Value = g & "등급"
        If g < 5 Then
            wc.Cells(r + 1 + g, 2).Value = b(g)
        Else
            wc.Cells(r + 1 + g, 2).Value = cnt
        End If
        wc.Cells(r + 1 + g, 3).Value = gc(g)
        If gc(g) > 0 Then
            wc.Cells(r + 1 + g, 4).Value = gmax(g)
            wc.Cells(r + 1 + g, 5).Value = gmin(g)
        Else
            wc.Cells(r + 1 + g, 4).Value = "-"
            wc.Cells(r + 1 + g, 5).Value = "-"
        End If
    Next g
    wc.Range(wc.Cells(r + 2, 4), wc.Cells(r + 6, 5)).NumberFormat = "0.0#"
    WriteCuts = r + 8
End Function

' 성취도: 컷 이상이면 해당 등급 (경계 점수는 상위 등급)
Private Function Achv(ByVal v As Variant, cuts() As Double) As String
    If Not IsNum(v) Then
        Achv = MISSING_TXT
        Exit Function
    End If
    Dim s As Double
    s = CDbl(v)
    If s >= cuts(1) Then
        Achv = "A"
    ElseIf s >= cuts(2) Then
        Achv = "B"
    ElseIf s >= cuts(3) Then
        Achv = "C"
    ElseIf s >= cuts(4) Then
        Achv = "D"
    Else
        Achv = "E"
    End If
End Function

' 반영비율 시트에서 항목명(정확히 일치)의 오른쪽 칸 숫자를 읽음
Private Function ReadRatios(ratio() As Double) As Boolean
    Dim wsR As Worksheet
    On Error Resume Next
    Set wsR = ThisWorkbook.Worksheets(RATIO_SHEET)
    On Error GoTo 0
    If wsR Is Nothing Then Exit Function

    Dim names As Variant, k As Long, f As Range, tmp(1 To 4) As Double
    names = Array("1차고사", "2차고사", "수행평가1", "수행평가2")
    For k = 0 To 3
        Set f = wsR.Cells.Find(What:=names(k), LookIn:=xlValues, LookAt:=xlWhole)
        If f Is Nothing Then Exit Function
        If Not IsNum(f.Offset(0, 1).Value) Then Exit Function
        tmp(k + 1) = CDbl(f.Offset(0, 1).Value)
    Next k
    For k = 1 To 4: ratio(k) = tmp(k): Next k
    ReadRatios = True
End Function

' 컷 시트에서 항목명(정확히 일치) 오른쪽의 숫자 4개를 A,B,C,D 하한으로 읽음. 실패 시 90/80/70/60
Private Function ReadCuts(ByVal label As String, cuts() As Double) As Boolean
    cuts(1) = 90: cuts(2) = 80: cuts(3) = 70: cuts(4) = 60
    Dim wsC As Worksheet
    On Error Resume Next
    Set wsC = ThisWorkbook.Worksheets(CUT_SHEET)
    On Error GoTo 0
    If wsC Is Nothing Then Exit Function

    Dim f As Range
    Set f = wsC.Cells.Find(What:=label, LookIn:=xlValues, LookAt:=xlWhole)
    If f Is Nothing Then Exit Function

    Dim tmp(1 To 4) As Double, k As Long, j As Long, v As Variant
    For j = 1 To 4
        v = f.Offset(0, j).Value
        If Not IsNum(v) Then Exit Function
        tmp(j) = CDbl(v)
    Next j
    For j = 1 To 4: cuts(j) = tmp(j): Next j
    ReadCuts = True
End Function

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Trim(CStr(v)) = "" Then Exit Function
    End If
    IsNum = IsNumeric(v)
End Function

' VBA Round는 은행가 반올림이라 일반(4사5입) 반올림을 따로 구현
Private Function RoundHalfUp(ByVal x As Double, ByVal digits As Long) As Double
    Dim m As Double
    m = 10 ^ digits
    RoundHalfUp = Int(x * m + 0.5 + 0.0000000001) / m
End Function

' 머리글에 key가 들어 있는 첫 열 (성취도/석차 출력 열은 제외)
Private Function FindCol(ws As Worksheet, ByVal key As String) As Long
    Dim c As Long, lastC As Long, h As String
    lastC = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        h = CStr(ws.Cells(HEADER_ROW, c).Value)
        If InStr(1, h, key) > 0 And InStr(1, h, "성취도") = 0 And InStr(1, h, "석차") = 0 Then
            FindCol = c
            Exit Function
        End If
    Next c
End Function

Private Function GetOrAddCol(ws As Worksheet, ByVal title As String) As Long
    Dim c As Long, lastC As Long
    lastC = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If CStr(ws.Cells(HEADER_ROW, c).Value) = title Then
            GetOrAddCol = c
            Exit Function
        End If
    Next c
    GetOrAddCol = lastC + 1
    ws.Cells(HEADER_ROW, GetOrAddCol).Value = title
End Function

' =====================================================================
' 점수 불러오기: 학교 시스템에서 받은 일람표(반 x 번호 표) 엑셀 4개를 읽어 '점수' 시트를 채움
' =====================================================================

Sub 점수불러오기()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DATA_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "'" & DATA_SHEET & "' 시트를 찾지 못했습니다.", vbExclamation
        Exit Sub
    End If

    Dim cId As Long, cSub As Long, c(1 To 4) As Long
    cId = FindCol(ws, "학번")
    cSub = FindCol(ws, "과목")
    c(1) = FindCol(ws, "1차고사")
    c(2) = FindCol(ws, "2차고사")
    c(3) = FindCol(ws, "수행평가1")
    c(4) = FindCol(ws, "수행평가2")
    If cId = 0 Or c(1) = 0 Or c(2) = 0 Or c(3) = 0 Or c(4) = 0 Then
        MsgBox "'" & DATA_SHEET & "' 시트의 머리글(학번, 1차고사, 2차고사, 수행평가1, 수행평가2)을 찾지 못했습니다.", vbExclamation
        Exit Sub
    End If

    If MsgBox("'" & DATA_SHEET & "' 시트의 기존 점수와 결과를 지우고 새로 불러옵니다." & vbCrLf & _
              "이어서 파일을 차례로 고르세요. (해당 점수가 없으면 [취소])", vbOKCancel + vbQuestion) = vbCancel Then Exit Sub

    Dim titles As Variant, k As Long, paths(1 To 4) As String
    titles = Array("1차고사", "2차고사", "수행평가1", "수행평가2")
    For k = 1 To 4
        paths(k) = PickFile(titles(k - 1) & " 점수 파일을 선택하세요 (없으면 취소)")
    Next k

    Dim fk() As Long, fv() As Double, fn(1 To 4) As Long
    ReDim fk(1 To 4, 1 To MAXN): ReDim fv(1 To 4, 1 To MAXN)
    Dim subj As String, subjFile As String, note As String
    For k = 1 To 4
        If paths(k) <> "" Then
            subjFile = ""
            If ReadScoreFile(paths(k), k, fk, fv, fn, subjFile) Then
                If subj = "" Then
                    subj = subjFile
                ElseIf subjFile <> "" And subjFile <> subj Then
                    note = note & vbCrLf & "주의: " & titles(k - 1) & " 파일의 과목명(" & subjFile & ")이 앞 파일(" & subj & ")과 다릅니다."
                End If
            Else
                note = note & vbCrLf & titles(k - 1) & " 파일은 일람표 형식을 찾지 못해 건너뛰었습니다."
            End If
        End If
    Next k
    ThisWorkbook.Activate

    ' 학번 목록(중복 제거, 오름차순)
    Dim total As Long, i As Long, j As Long, tmp As Long
    For k = 1 To 4: total = total + fn(k): Next k
    If total = 0 Then
        MsgBox "불러온 점수가 없습니다." & note, vbExclamation
        Exit Sub
    End If
    Dim arr() As Long, m As Long
    ReDim arr(1 To total)
    For k = 1 To 4
        For i = 1 To fn(k)
            m = m + 1: arr(m) = fk(k, i)
        Next i
    Next k
    For i = 2 To m
        tmp = arr(i): j = i - 1
        Do While j >= 1
            If arr(j) <= tmp Then Exit Do
            arr(j + 1) = arr(j): j = j - 1
        Loop
        arr(j + 1) = tmp
    Next i
    Dim u As Long
    For i = 1 To m
        If i = 1 Then
            u = 1
        ElseIf arr(i) <> arr(u) Then
            u = u + 1: arr(u) = arr(i)
        End If
    Next i
    m = u

    ' 기존 내용 지우기 (머리글은 남김)
    Dim lastU As Long, lastCol As Long
    lastU = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastCol = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastU > HEADER_ROW Then
        ws.Range(ws.Cells(HEADER_ROW + 1, 1), ws.Cells(lastU, lastCol)).ClearContents
    End If

    ' 쓰기
    Dim rw As Long, p As Long
    For i = 1 To m
        rw = HEADER_ROW + i
        ws.Cells(rw, cId).Value = arr(i)
        If cSub > 0 Then ws.Cells(rw, cSub).Value = subj
        For k = 1 To 4
            p = FindKey(fk, fn(k), k, arr(i))
            If p > 0 Then ws.Cells(rw, c(k)).Value = fv(k, p)
        Next k
    Next i
    ws.Activate

    Dim msg As String
    msg = "점수를 불러왔습니다: 학생 " & m & "명" & vbCrLf & _
          "1차고사 " & fn(1) & "명 / 2차고사 " & fn(2) & "명 / 수행평가1 " & fn(3) & "명 / 수행평가2 " & fn(4) & "명" & _
          note & vbCrLf & vbCrLf & "바로 등급 산출까지 실행할까요?"
    If MsgBox(msg, vbYesNo + vbQuestion) = vbYes Then 성적등급산출
End Sub

' 일람표 한 파일(k번째)을 읽어 fk/fv에 (학번, 점수)를 쌓음. 형식이 맞지 않으면 False
Private Function ReadScoreFile(ByVal path As String, ByVal k As Long, fk() As Long, fv() As Double, _
                               fn() As Long, subjOut As String) As Boolean
    Dim wbF As Workbook, wsF As Worksheet
    On Error Resume Next
    Set wbF = Workbooks.Open(path, 0, True)
    On Error GoTo 0
    If wbF Is Nothing Then Exit Function
    Set wsF = wbF.Worksheets(1)

    Dim lastR As Long, lastC As Long, hdr As Long, r As Long, cc As Long
    lastR = wsF.UsedRange.Row + wsF.UsedRange.Rows.Count - 1
    lastC = wsF.UsedRange.Column + wsF.UsedRange.Columns.Count - 1

    ' 학년, 과목, 머리글 행 찾기
    Dim grade As Long, g As Long, t As String, p As Long, q As Long, s As String, gotGrade As Boolean
    grade = 1
    For r = 1 To lastR
        For cc = 1 To 3
            t = CStr(wsF.Cells(r, cc).Value)
            If Not gotGrade Then
                g = GradeOf(t)
                If g > 0 Then
                    grade = g
                    gotGrade = True
                End If
            End If
            If subjOut = "" Then
                p = InStr(t, "교과목")
                If p > 0 Then
                    s = Mid(t, p + 3)
                    q = InStr(s, ":")
                    If q > 0 Then s = Mid(s, q + 1)
                    q = InStr(s, "만점")
                    If q > 0 Then s = Left(s, q - 1)
                    s = Trim(s)
                    If InStr(s, ":") > 0 Then s = Mid(s, InStrRev(s, ":") + 1)
                    If InStr(s, "(") > 0 Then s = Left(s, InStr(s, "(") - 1)
                    subjOut = Trim(s)
                End If
            End If
        Next cc
        t = Replace(Replace(Replace(CStr(wsF.Cells(r, 2).Value), vbLf, ""), vbCr, ""), " ", "")
        If t = "반번호" Then
            hdr = r
            Exit For
        End If
    Next r
    If hdr = 0 Then
        wbF.Close False
        Exit Function
    End If

    ' 반 번호가 적힌 열
    Dim clsOf() As Long, hv As Variant
    ReDim clsOf(1 To lastC)
    For cc = 3 To lastC
        hv = wsF.Cells(hdr, cc).Value
        If IsNum(hv) Then clsOf(cc) = CLng(hv)
    Next cc

    ' 번호 행을 따라 점수 읽기
    Dim nv As Variant, sv As Variant
    For r = hdr + 1 To lastR
        nv = wsF.Cells(r, 2).Value
        If Not IsNum(nv) Then Exit For
        For cc = 3 To lastC
            If clsOf(cc) > 0 Then
                sv = wsF.Cells(r, cc).Value
                If IsNum(sv) And fn(k) < MAXN Then
                    fn(k) = fn(k) + 1
                    fk(k, fn(k)) = grade * 10000 + clsOf(cc) * 100 + CLng(nv)
                    fv(k, fn(k)) = CDbl(sv)
                End If
            End If
        Next cc
    Next r
    wbF.Close False
    ReadScoreFile = True
End Function

' k번째 파일의 목록에서 학번 위치를 찾음 (없으면 0)
Private Function FindKey(fk() As Long, ByVal n As Long, ByVal k As Long, ByVal key As Long) As Long
    Dim i As Long
    For i = 1 To n
        If fk(k, i) = key Then
            FindKey = i
            Exit Function
        End If
    Next i
End Function

' "2026학년도 2학기 ... 1학년" 같은 글에서 '학년도'는 건너뛰고 'N학년'의 N을 돌려줌 (없으면 0)
Private Function GradeOf(ByVal t As String) As Long
    Dim p As Long
    p = InStr(t, "학년")
    Do While p > 0
        If p > 1 And Mid(t, p + 2, 1) <> "도" Then
            If IsNumeric(Mid(t, p - 1, 1)) Then
                GradeOf = CLng(Mid(t, p - 1, 1))
                Exit Function
            End If
        End If
        p = InStr(p + 2, t, "학년")
    Loop
End Function

Private Function PickFile(ByVal title As String) As String
    Dim f As Variant
    f = Application.GetOpenFilename("Excel 파일 (*.xls*),*.xls*", , title)
    If VarType(f) = vbBoolean Then
        PickFile = ""
    Else
        PickFile = CStr(f)
    End If
End Function

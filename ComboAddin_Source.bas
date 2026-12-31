Attribute VB_Name = "ComboModule"
Function COMBO(ParamArray array1_array2_r() As Variant) As Variant
    Dim numArr As Long
    Dim rVal As Variant, rr As Long
    Dim lists() As Variant
    Dim curList() As Variant
    Dim cnt As Long, i As Long
    Dim v As Variant
    Dim c() As Long
    Dim total As Double, outPos As Long
    Dim res() As Variant
    Dim minC As Long, maxC As Long
    Dim totalItems As Long

    numArr = UBound(array1_array2_r)
    If numArr < 1 Then
        COMBO = CVErr(xlErrValue)
        Exit Function
    End If

    rVal = array1_array2_r(numArr)
    If IsObject(rVal) Then
        If rVal.Cells.Count <> 1 Then
            COMBO = CVErr(xlErrValue)
            Exit Function
        End If
        rVal = rVal.Cells(1, 1).Value
    ElseIf IsArray(rVal) Then
        If UBound(rVal, 1) - LBound(rVal, 1) + 1 <> 1 Or UBound(rVal, 2) - LBound(rVal, 2) + 1 <> 1 Then
            COMBO = CVErr(xlErrValue)
            Exit Function
        End If
        rVal = rVal(LBound(rVal, 1), LBound(rVal, 2))
    End If

    If IsError(rVal) Then COMBO = rVal: Exit Function
    If IsEmpty(rVal) Or VarType(rVal) = vbString Or VarType(rVal) = vbBoolean Then
        COMBO = CVErr(xlErrValue)
        Exit Function
    End If
    If Not IsNumeric(rVal) Then
        COMBO = CVErr(xlErrValue)
        Exit Function
    End If
    If rVal <> Int(rVal) Or rVal < 1 Then
        COMBO = CVErr(xlErrNum)
        Exit Function
    End If
    rr = CLng(rVal)

    ReDim lists(1 To numArr)
    totalItems = 0
    For i = 0 To numArr - 1
        ReDim curList(1 To 100)
        cnt = 0
        If IsObject(array1_array2_r(i)) Or IsArray(array1_array2_r(i)) Then
            For Each v In array1_array2_r(i)
                If IsError(v) Then COMBO = v: Exit Function
                If Not IsEmpty(v) Then
                    If CStr(v) <> "" Then
                        cnt = cnt + 1
                        If cnt > UBound(curList) Then ReDim Preserve curList(1 To cnt + 100)
                        curList(cnt) = CStr(v)
                    End If
                End If
            Next v
        Else
            If IsError(array1_array2_r(i)) Then COMBO = array1_array2_r(i): Exit Function
            If Not IsEmpty(array1_array2_r(i)) Then
                If CStr(array1_array2_r(i)) <> "" Then
                    cnt = 1
                    curList(1) = CStr(array1_array2_r(i))
                End If
            End If
        End If
        If cnt = 0 Then
            COMBO = CVErr(xlErrNum)
            Exit Function
        End If
        ReDim Preserve curList(1 To cnt)
        lists(i + 1) = curList
        totalItems = totalItems + cnt
    Next i

    If rr > totalItems Then
        COMBO = CVErr(xlErrNum)
        Exit Function
    End If

    If numArr = 1 Then
        minC = rr
        maxC = rr
    ElseIf rr <= numArr Then
        minC = 0
        maxC = 1
    Else
        minC = 1
        maxC = rr
    End If

    ReDim c(1 To numArr)
    total = 0
    CountAlloc lists, numArr, 1, rr, minC, maxC, c, total
    If total <= 0 Or total > 1048576 Then
        COMBO = CVErr(xlErrNum)
        Exit Function
    End If

    ReDim res(1 To CLng(total), 1 To 1)
    outPos = 0
    FillAlloc lists, numArr, 1, rr, minC, maxC, c, res, outPos

    COMBO = res
End Function

Private Function CalcNCR(ByVal n As Long, ByVal r As Long) As Double
    Dim i As Long
    Dim res As Double
    If r < 0 Or r > n Then
        CalcNCR = 0
        Exit Function
    End If
    If r = 0 Or r = n Then
        CalcNCR = 1
        Exit Function
    End If
    If r > n - r Then r = n - r
    res = 1
    For i = 1 To r
        res = res * (n - r + i) / i
    Next i
    CalcNCR = res
End Function

Private Sub CountAlloc(ByRef lists() As Variant, ByVal numArr As Long, ByVal idx As Long, _
                       ByVal remR As Long, ByVal minC As Long, ByVal maxC As Long, _
                       ByRef c() As Long, ByRef total As Double)
    Dim hi As Long, lo As Long, take As Long, i As Long
    Dim prod As Double

    If total > 1048576 Then Exit Sub

    If idx > numArr Then
        If remR = 0 Then
            prod = 1
            For i = 1 To numArr
                prod = prod * CalcNCR(UBound(lists(i)), c(i))
            Next i
            total = total + prod
        End If
        Exit Sub
    End If

    lo = minC
    hi = UBound(lists(idx))
    If hi > maxC Then hi = maxC
    If hi > remR Then hi = remR

    For take = lo To hi
        c(idx) = take
        CountAlloc lists, numArr, idx + 1, remR - take, minC, maxC, c, total
        If total > 1048576 Then Exit Sub
    Next take
End Sub

Private Sub FillAlloc(ByRef lists() As Variant, ByVal numArr As Long, ByVal idx As Long, _
                      ByVal remR As Long, ByVal minC As Long, ByVal maxC As Long, _
                      ByRef c() As Long, ByRef res() As Variant, ByRef outPos As Long)
    Dim hi As Long, lo As Long, take As Long

    If idx > numArr Then
        If remR = 0 Then
            EmitAcrossArrays lists, numArr, c, 1, "", res, outPos
        End If
        Exit Sub
    End If

    lo = minC
    hi = UBound(lists(idx))
    If hi > maxC Then hi = maxC
    If hi > remR Then hi = remR

    For take = lo To hi
        c(idx) = take
        FillAlloc lists, numArr, idx + 1, remR - take, minC, maxC, c, res, outPos
    Next take
End Sub

Private Sub EmitAcrossArrays(ByRef lists() As Variant, ByVal numArr As Long, ByRef c() As Long, _
                             ByVal arrIdx As Long, ByVal prefix As String, _
                             ByRef res() As Variant, ByRef outPos As Long)
    If arrIdx > numArr Then
        outPos = outPos + 1
        res(outPos, 1) = prefix
        Exit Sub
    End If

    If c(arrIdx) = 0 Then
        EmitAcrossArrays lists, numArr, c, arrIdx + 1, prefix, res, outPos
    Else
        PickFromSingle lists, numArr, c, arrIdx, 1, c(arrIdx), prefix, res, outPos
    End If
End Sub

Private Sub PickFromSingle(ByRef lists() As Variant, ByVal numArr As Long, ByRef c() As Long, _
                           ByVal arrIdx As Long, ByVal startPos As Long, ByVal need As Long, _
                           ByVal prefix As String, ByRef res() As Variant, ByRef outPos As Long)
    Dim i As Long, n As Long
    Dim nextStr As String

    If need = 0 Then
        EmitAcrossArrays lists, numArr, c, arrIdx + 1, prefix, res, outPos
        Exit Sub
    End If

    n = UBound(lists(arrIdx))
    For i = startPos To n - need + 1
        If prefix = "" Then
            nextStr = lists(arrIdx)(i)
        Else
            nextStr = prefix & "-" & lists(arrIdx)(i)
        End If
        PickFromSingle lists, numArr, c, arrIdx, i + 1, need - 1, nextStr, res, outPos
    Next i
End Sub

Sub RegisterCOMBO()
    Dim desc As String
    Dim argDesc(1 To 1) As String

    desc = "Returns combinations of r items (nCr style), joined by '-', one per row. Single array combines within itself; multiple arrays combine across arrays."
    argDesc(1) = "array1, array2, ... then r (number of items per combination)."

    Application.MacroOptions _
        Macro:="COMBO", _
        Description:=desc, _
        Category:=14, _
        ArgumentDescriptions:=argDesc
End Sub

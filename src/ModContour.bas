Attribute VB_Name = "ModContour"
Option Explicit

' ============================================================
' TAO VIEN TU ANH (vector vien bao quanh anh bitmap / vector)
' - Xuat vung chon ra BMP, tach nen theo nguong, lam min, loc dom,
'   do duong vien (marching squares), don gian hoa (Douglas-Peucker),
'   tao curve trong Corel, tuy chon cach mep X mm (Contour effect).
' Ham vao: OVC_Show
' ============================================================

Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr

Private Const CT_FORM As String = "frmOVContour4"
Private Const CT_REF As Long = 400
Private Const CT_PREV_SIDE As Long = 600
Private Const CT_FINAL_SIDE As Long = 1400
Private Const CT_CORNER_COS As Double = 0.5   ' goc re > 60 do = goc nhon (giu nhon), con lai bo cong mem
Private Const CT_VW As Long = 560     ' khung xem truoc (px), ti le 4:3 khop voi o hinh
Private Const CT_VH As Long = 420
Private Const CT_ZMAX As Double = 16#

Private g_W As Long
Private g_H As Long
Private g_Rgb() As Byte
Private g_Mask() As Byte
Private g_BgR As Long, g_BgG As Long, g_BgB As Long

Private g_PX() As Single
Private g_PY() As Single
Private g_C1X() As Single
Private g_C1Y() As Single
Private g_C2X() As Single
Private g_C2Y() As Single
Private g_LS() As Long
Private g_NL As Long
Private g_NP As Long

Private g_BX As Double
Private g_BYTop As Double
Private g_BW As Double
Private g_BH As Double
Private g_Busy As Boolean
Private g_Ready As Boolean
Private g_StepTxt As String
Private g_Zoom As Double
Private g_CX As Double
Private g_CY As Double
Private g_Drag As Boolean
Private g_DVX As Double
Private g_DVY As Double
Private g_DCX As Double
Private g_DCY As Double
Private g_LVX As Double
Private g_LVY As Double
Private g_LastRt As Double
Private g_StatBase As String
Private g_MMn As Long
Private g_PvN As Long
Private g_MDn As Long
Private g_MUn As Long
Private g_IsVec As Boolean
Private g_ShowMask As Boolean
Private g_InRun As Boolean
Private g_AlphaDbg As String
Private g_HasAlpha As Boolean

Public Function OVC_AlphaDbg() As String
    OVC_AlphaDbg = g_AlphaDbg
End Function

' ---------- tien ich chung ----------

Private Function VN(ByVal t As String) As String
    Dim p As Long
    Dim q As Long
    Dim r As String
    q = 1
    Do
        p = InStr(q, t, "\u")
        If p = 0 Then Exit Do
        r = r & Mid$(t, q, p - q) & ChrW(CLng("&H" & Mid$(t, p + 2, 4)))
        q = p + 6
    Loop
    VN = r & Mid$(t, q)
End Function

Private Function OVC_Msg(ByVal prompt As String, Optional ByVal style As Long = 0, Optional ByVal title As String = "") As Long
    If Len(title) = 0 Then title = VN("T\u1ea1o vi\u1ec1n \u1ea3nh")
    OVC_Msg = MessageBoxW(GetForegroundWindow(), StrPtr(prompt), StrPtr(title), style Or &H10000)
End Function

Private Function OVC_Rd32(ByRef b() As Byte, ByVal i As Long) As Long
    Dim lo As Long
    lo = CLng(b(i)) + CLng(b(i + 1)) * 256& + CLng(b(i + 2)) * 65536
    If b(i + 3) >= 128 Then
        OVC_Rd32 = lo + (CLng(b(i + 3)) - 256&) * 16777216
    Else
        OVC_Rd32 = lo + CLng(b(i + 3)) * 16777216
    End If
End Function

' ---------- 1. Lay anh tu vung chon ----------

Private Function OVC_ExportSel(ByVal doc As Object, ByVal p As String, ByVal pxW As Long, ByVal pxH As Long) As Boolean
    ' Xuat VUNG CHON hien tai ra BMP 24-bit (nen trong suot -> bi do tren nen trang/den neu co hinh nen).
    Dim dd As Document
    Dim ef As ExportFilter
    On Error Resume Next
    Kill p
    On Error GoTo EH
    Set dd = doc
    Set ef = dd.ExportBitmap(CStr(p), cdrBMP, cdrSelection, cdrRGBColorImage, CLng(pxW), CLng(pxH), 72&, 72&, cdrNoAntiAliasing, False, False, False)
    ef.Finish
    OVC_ExportSel = (Len(Dir$(p)) > 0)
    Exit Function
EH:
    OVC_ExportSel = False
End Function

Private Function OVC_CaptureAlpha(ByVal doc As Object, ByVal pxW As Long, ByVal pxH As Long) As Boolean
    ' Anh co nen TRONG SUOT (sticker/PNG): xuat 2 lan, nen den va nen trang (hinh chu nhat tam sau anh),
    ' alpha = 1 - (trang - den)/255 -> bien mat na chinh xac, ke ca vien trang cua sticker.
    ' Neu anh khong trong suot thi giu ban xuat nen trang nhu cu.
    Dim dd As Document
    Dim sr As ShapeRange
    Dim sel As ShapeRange
    Dim rc As Shape
    Dim lyr As Layer
    Dim pB As String
    Dim pW As String
    Dim bB() As Byte
    Dim i As Long
    Dim n As Long
    Dim dmax As Long
    Dim dv As Long
    Dim nT As Long
    Dim okB As Boolean
    Dim okW As Boolean
    Dim l As Double, t As Double, r As Double, b As Double

    g_HasAlpha = False
    Set dd = doc
    pB = Environ$("TEMP") & "\ovqr_ct_blk.bmp"
    pW = Environ$("TEMP") & "\ovqr_ct_wht.bmp"

    On Error GoTo EH
    g_StepTxt = "alpha rect"
    Set sr = Application.CreateShapeRange
    sr.AddRange dd.SelectionRange
    l = sr.LeftX: t = sr.TopY: r = sr.RightX: b = sr.BottomY
    Set lyr = dd.ActiveLayer
    Set rc = lyr.CreateRectangle(CDbl(l), CDbl(t), CDbl(r), CDbl(b))
    rc.Outline.SetNoOutline
    rc.Fill.UniformColor.RGBAssign 0, 0, 0
    rc.OrderToBack
    Set sel = Application.CreateShapeRange
    sel.AddRange sr
    sel.Add rc
    sel.CreateSelection

    g_StepTxt = "alpha xuat den"
    okB = OVC_ExportSel(doc, pB, pxW, pxH)
    rc.Fill.UniformColor.RGBAssign 255, 255, 255
    g_StepTxt = "alpha xuat trang"
    okW = OVC_ExportSel(doc, pW, pxW, pxH)

    rc.Delete
    Set rc = Nothing
    sr.CreateSelection
    If Not (okB And okW) Then
        g_AlphaDbg = "export fail okB=" & CStr(okB) & " okW=" & CStr(okW)
        GoTo FIN
    End If

    g_StepTxt = "alpha doc"
    If Not OVC_ReadBmp(pB) Then GoTo FIN
    n = g_W * g_H * 3
    ReDim bB(0 To n - 1)
    For i = 0 To n - 1
        bB(i) = g_Rgb(i)
    Next i
    If Not OVC_ReadBmp(pW) Then GoTo FIN
    If g_W * g_H * 3 <> n Then GoTo FIN

    ' dem diem trong suot
    nT = 0
    For i = 0 To n - 1 Step 3
        dmax = CLng(g_Rgb(i)) - CLng(bB(i))
        dv = CLng(g_Rgb(i + 1)) - CLng(bB(i + 1))
        If dv > dmax Then dmax = dv
        dv = CLng(g_Rgb(i + 2)) - CLng(bB(i + 2))
        If dv > dmax Then dmax = dv
        If dmax > 128 Then nT = nT + 1
    Next i
    g_AlphaDbg = "nT=" & CStr(nT) & " px=" & CStr(g_W * g_H) & " okB=" & CStr(okB) & " okW=" & CStr(okW)
    If nT * 500 < (g_W * g_H) Then
        OVC_CaptureAlpha = True   ' khong trong suot -> giu anh nen trang
        GoTo FIN
    End If

    g_StepTxt = "alpha mask"
    For i = 0 To n - 1 Step 3
        dmax = CLng(g_Rgb(i)) - CLng(bB(i))
        dv = CLng(g_Rgb(i + 1)) - CLng(bB(i + 1))
        If dv > dmax Then dmax = dv
        dv = CLng(g_Rgb(i + 2)) - CLng(bB(i + 2))
        If dv > dmax Then dmax = dv
        If dmax < 0 Then dmax = 0
        If dmax > 255 Then dmax = 255
        ' alpha = 255 - dmax ; D = alpha -> xam dam = co vat the
        g_Rgb(i) = CByte(dmax)
        g_Rgb(i + 1) = CByte(dmax)
        g_Rgb(i + 2) = CByte(dmax)
    Next i
    g_HasAlpha = True
    OVC_CaptureAlpha = True
FIN:
    On Error Resume Next
    If Not rc Is Nothing Then rc.Delete
    sr.CreateSelection
    Kill pB
    Kill pW
    Exit Function
EH:
    g_AlphaDbg = "ERR " & CStr(Err.Number) & " " & Err.Description & " @ " & g_StepTxt
    OVC_CaptureAlpha = False
    Resume FIN
End Function

Private Function OVC_Capture(ByVal doc As Object, ByVal side As Long) As Boolean
    ' Xuat vung chon ra BMP (canh dai = side px) roi doc vao g_Rgb.
    Dim p As String
    Dim pxW As Long
    Dim pxH As Long
    Dim flt As Object
    Dim sr As Object

    g_StepTxt = "selection"
    Set sr = doc.SelectionRange
    If sr.Count = 0 Then Exit Function
    g_BX = sr.LeftX
    g_BYTop = sr.TopY
    g_BW = sr.SizeWidth
    g_BH = sr.SizeHeight
    If g_BW <= 0 Or g_BH <= 0 Then Exit Function

    If g_BW >= g_BH Then
        pxW = side
        pxH = CLng(side * g_BH / g_BW)
    Else
        pxH = side
        pxW = CLng(side * g_BW / g_BH)
    End If
    If pxW < 16 Then pxW = 16
    If pxH < 16 Then pxH = 16

    ' Thu xuat theo alpha (anh nen trong suot); loi/khong trong suot thi xuat nen trang nhu thuong.
    If OVC_CaptureAlpha(doc, pxW, pxH) Then
        OVC_Capture = True
        Exit Function
    End If

    p = Environ$("TEMP") & "\ovqr_ct_src.bmp"
    On Error Resume Next
    Kill p
    On Error GoTo 0

    g_StepTxt = "export " & CStr(pxW) & "x" & CStr(pxH)
    Dim dd As Document
    Dim ef As ExportFilter
    Set dd = doc
    Set ef = dd.ExportBitmap(CStr(p), cdrBMP, cdrSelection, cdrRGBColorImage, CLng(pxW), CLng(pxH), 72&, 72&, cdrNoAntiAliasing, False, False, False)
    g_StepTxt = "export finish"
    ef.Finish
    g_StepTxt = "export xong"
    If Len(Dir$(p)) = 0 Then Exit Function

    g_StepTxt = "doc BMP"
    OVC_Capture = OVC_ReadBmp(p)
    On Error Resume Next
    Kill p
End Function

Private Function OVC_ReadBmp(ByVal p As String) As Boolean
    Dim ff As Integer
    Dim n As Long
    Dim b() As Byte
    Dim off As Long
    Dim w As Long
    Dim h As Long
    Dim bpp As Long
    Dim stride As Long
    Dim topDown As Boolean
    Dim x As Long
    Dim y As Long
    Dim sy As Long
    Dim o As Long
    Dim d As Long
    Dim bytesPx As Long

    ff = FreeFile
    Open p For Binary Access Read As #ff
    n = LOF(ff)
    If n < 54 Then
        Close #ff
        Exit Function
    End If
    ReDim b(0 To n - 1)
    Get #ff, , b
    Close #ff

    If b(0) <> 66 Or b(1) <> 77 Then Exit Function
    off = OVC_Rd32(b, 10)
    w = OVC_Rd32(b, 18)
    h = OVC_Rd32(b, 22)
    bpp = CLng(b(28)) + CLng(b(29)) * 256&
    If bpp <> 24 And bpp <> 32 Then Exit Function
    If OVC_Rd32(b, 30) <> 0 And OVC_Rd32(b, 30) <> 3 Then Exit Function
    topDown = False
    If h < 0 Then
        h = -h
        topDown = True
    End If
    If w < 2 Or h < 2 Then Exit Function

    bytesPx = bpp \ 8
    stride = ((w * bpp + 31) \ 32) * 4
    If off + stride * h > n Then Exit Function

    g_W = w
    g_H = h
    ReDim g_Rgb(0 To w * h * 3 - 1)
    For y = 0 To h - 1
        If topDown Then sy = y Else sy = h - 1 - y
        o = off + sy * stride
        d = y * w * 3
        For x = 0 To w - 1
            g_Rgb(d) = b(o + 2)
            g_Rgb(d + 1) = b(o + 1)
            g_Rgb(d + 2) = b(o)
            d = d + 3
            o = o + bytesPx
        Next x
    Next y
    OVC_ReadBmp = True
End Function

' ---------- 2. Tach nen -> mat na ----------

Private Sub OVC_EstimateBg(ByVal mode As Long)
    Dim cnt(0 To 4095) As Long
    Dim sr(0 To 4095) As Long
    Dim sg(0 To 4095) As Long
    Dim sb(0 To 4095) As Long
    Dim x As Long
    Dim y As Long
    Dim k As Long
    Dim best As Long
    Dim i As Long
    Dim pass As Long
    Dim idx As Long

    If mode = 1 Then
        g_BgR = 255: g_BgG = 255: g_BgB = 255
        Exit Sub
    End If
    If mode = 2 Then
        g_BgR = 0: g_BgG = 0: g_BgB = 0
        Exit Sub
    End If

    For pass = 0 To 3
        Select Case pass
            Case 0: y = 0
            Case 1: y = g_H - 1
        End Select
        If pass <= 1 Then
            For x = 0 To g_W - 1
                idx = (y * g_W + x) * 3
                k = (CLng(g_Rgb(idx)) \ 16) * 256& + (CLng(g_Rgb(idx + 1)) \ 16) * 16& + (CLng(g_Rgb(idx + 2)) \ 16)
                cnt(k) = cnt(k) + 1
                sr(k) = sr(k) + g_Rgb(idx): sg(k) = sg(k) + g_Rgb(idx + 1): sb(k) = sb(k) + g_Rgb(idx + 2)
            Next x
        Else
            If pass = 2 Then x = 0 Else x = g_W - 1
            For y = 0 To g_H - 1
                idx = (y * g_W + x) * 3
                k = (CLng(g_Rgb(idx)) \ 16) * 256& + (CLng(g_Rgb(idx + 1)) \ 16) * 16& + (CLng(g_Rgb(idx + 2)) \ 16)
                cnt(k) = cnt(k) + 1
                sr(k) = sr(k) + g_Rgb(idx): sg(k) = sg(k) + g_Rgb(idx + 1): sb(k) = sb(k) + g_Rgb(idx + 2)
            Next y
        End If
    Next pass

    best = 0
    For i = 1 To 4095
        If cnt(i) > cnt(best) Then best = i
    Next i
    If cnt(best) > 0 Then
        g_BgR = (sr(best) + cnt(best) \ 2) \ cnt(best)
        g_BgG = (sg(best) + cnt(best) \ 2) \ cnt(best)
        g_BgB = (sb(best) + cnt(best) \ 2) \ cnt(best)
    Else
        g_BgR = 255: g_BgG = 255: g_BgB = 255
    End If
End Sub

Private Sub OVC_Blur(ByRef a() As Single, ByVal w As Long, ByVal h As Long, ByVal r As Long)
    ' 1 luot lam mo hop (box) ngang roi doc. BIEN = NHAN LAI GIA TRI MEP (khong coi ngoai anh la 0)
    ' de duong thang cham mep anh khong bi cong / co vao.
    Dim t() As Single
    Dim x As Long
    Dim y As Long
    Dim rowB As Long
    Dim s As Double
    Dim inv As Double
    Dim k As Long
    Dim p As Long
    Dim q As Long

    If r <= 0 Then Exit Sub
    ReDim t(0 To w * h - 1)
    inv = 1# / (2 * r + 1)

    For y = 0 To h - 1
        rowB = y * w
        s = 0
        For k = -r To r
            p = k
            If p < 0 Then p = 0
            If p > w - 1 Then p = w - 1
            s = s + a(rowB + p)
        Next k
        t(rowB) = s * inv
        For x = 1 To w - 1
            p = x + r
            If p > w - 1 Then p = w - 1
            q = x - r - 1
            If q < 0 Then q = 0
            s = s + a(rowB + p) - a(rowB + q)
            t(rowB + x) = s * inv
        Next x
    Next y

    For x = 0 To w - 1
        s = 0
        For k = -r To r
            p = k
            If p < 0 Then p = 0
            If p > h - 1 Then p = h - 1
            s = s + t(p * w + x)
        Next k
        a(x) = s * inv
        For y = 1 To h - 1
            p = y + r
            If p > h - 1 Then p = h - 1
            q = y - r - 1
            If q < 0 Then q = 0
            s = s + t(p * w + x) - t(q * w + x)
            a(y * w + x) = s * inv
        Next y
    Next x
End Sub

Private Function OVC_Label(ByRef m() As Byte, ByVal w As Long, ByVal h As Long, ByVal target As Byte, _
                           ByRef lab() As Long, ByRef ar() As Long, ByRef tb() As Byte) As Long
    ' Danh nhan thanh phan lien thong (4 huong) cua gia tri target.
    Dim stk() As Long
    Dim sp As Long
    Dim n As Long
    Dim cap As Long
    Dim i As Long
    Dim cur As Long
    Dim cx As Long
    Dim cy As Long
    Dim a As Long
    Dim t As Byte
    Dim nb As Long

    ReDim lab(0 To w * h - 1)
    ReDim stk(0 To w * h)
    cap = 256
    ReDim ar(0 To cap)
    ReDim tb(0 To cap)
    n = 0

    For i = 0 To w * h - 1
        If m(i) = target And lab(i) = 0 Then
            n = n + 1
            If n > cap Then
                cap = cap * 2
                ReDim Preserve ar(0 To cap)
                ReDim Preserve tb(0 To cap)
            End If
            a = 0
            t = 0
            sp = 0
            stk(0) = i
            sp = 1
            lab(i) = n
            Do While sp > 0
                sp = sp - 1
                cur = stk(sp)
                a = a + 1
                cy = cur \ w
                cx = cur - cy * w
                If cx = 0 Or cy = 0 Or cx = w - 1 Or cy = h - 1 Then t = 1
                If cx > 0 Then
                    nb = cur - 1
                    If m(nb) = target And lab(nb) = 0 Then lab(nb) = n: stk(sp) = nb: sp = sp + 1
                End If
                If cx < w - 1 Then
                    nb = cur + 1
                    If m(nb) = target And lab(nb) = 0 Then lab(nb) = n: stk(sp) = nb: sp = sp + 1
                End If
                If cy > 0 Then
                    nb = cur - w
                    If m(nb) = target And lab(nb) = 0 Then lab(nb) = n: stk(sp) = nb: sp = sp + 1
                End If
                If cy < h - 1 Then
                    nb = cur + w
                    If m(nb) = target And lab(nb) = 0 Then lab(nb) = n: stk(sp) = nb: sp = sp + 1
                End If
            Loop
            ar(n) = a
            tb(n) = t
        End If
    Next i
    OVC_Label = n
End Function

Private Sub OVC_CloseMask(ByRef m() As Byte, ByVal w As Long, ByVal h As Long, ByVal r As Long)
    ' Dong hinh thai (dilate roi erode, nhan vuong (2r+1)). Dem vien 2r de khong an mep anh.
    Dim pw As Long
    Dim ph As Long
    Dim pad As Long
    Dim f() As Single
    Dim x As Long
    Dim y As Long
    Dim sx As Long
    Dim sy As Long
    Dim n As Long

    pad = 2 * r
    pw = w + 2 * pad
    ph = h + 2 * pad
    ReDim f(0 To pw * ph - 1)
    For y = 0 To ph - 1
        sy = y - pad
        If sy < 0 Then sy = 0
        If sy > h - 1 Then sy = h - 1
        For x = 0 To pw - 1
            sx = x - pad
            If sx < 0 Then sx = 0
            If sx > w - 1 Then sx = w - 1
            f(y * pw + x) = m(sy * w + sx)
        Next x
    Next y
    OVC_Blur f, pw, ph, r
    n = pw * ph - 1
    For x = 0 To n
        If f(x) > 0.001 Then f(x) = 1 Else f(x) = 0
    Next x
    OVC_Blur f, pw, ph, r
    For y = 0 To h - 1
        For x = 0 To w - 1
            If f((y + pad) * pw + x + pad) > 0.999 Then m(y * w + x) = 1 Else m(y * w + x) = 0
        Next x
    Next y
End Sub

Private Sub OVC_BuildMask(ByVal tol As Long, ByVal smooth As Long, ByVal minSize As Long, _
                          ByVal keepHoles As Boolean, ByVal bgMode As Long, ByVal sc As Double)
    Dim n As Long
    Dim i As Long
    Dim x As Long
    Dim y As Long
    Dim d As Long
    Dim dd As Long
    Dim idx As Long
    Dim r As Long
    Dim minA As Long
    Dim f() As Single
    Dim lab() As Long
    Dim ar() As Long
    Dim tb() As Byte
    Dim cnt As Long
    Dim dmap() As Long
    Dim t1 As Double
    Dim t2 As Double
    Dim gx As Long
    Dim gy As Long
    Dim rc As Long
    Dim tolD As Long

    g_StepTxt = "tach nen"
    OVC_EstimateBg bgMode
    n = g_W * g_H
    ReDim g_Mask(0 To n - 1)

    ' B1: ban do "khac nen" D (0..255) theo mau nen
    ReDim dmap(0 To n - 1)
    idx = 0
    For i = 0 To n - 1
        d = g_Rgb(idx) - g_BgR
        If d < 0 Then d = -d
        dd = g_Rgb(idx + 1) - g_BgG
        If dd < 0 Then dd = -dd
        If dd > d Then d = dd
        dd = g_Rgb(idx + 2) - g_BgB
        If dd < 0 Then dd = -dd
        If dd > d Then d = dd
        dmap(i) = d
        idx = idx + 3
    Next i

    ' B2: anh -> den trang tu dong: "muc" = khac nen > t1 HOAC la canh (Sobel cua D) > t2.
    '     Canh giup bat vien xam nhat cua vat the trang tren nen trang (vd gau truc trang).
    g_StepTxt = "den trang"
    ' Thanh Tolerance giong Dau Trau: CAO = nhay hon (lay ca vung xam nhat) -> do khac toi thieu = 255 - tol
    tolD = 255 - tol
    If tolD < 0 Then tolD = 0
    t1 = 4# + tolD * 0.25
    t2 = 16# + tolD * 0.15
    For y = 0 To g_H - 1
        For x = 0 To g_W - 1
            i = y * g_W + x
            If dmap(i) > t1 Then
                g_Mask(i) = 1
            ElseIf x > 0 And x < g_W - 1 And y > 0 And y < g_H - 1 Then
                gx = (dmap(i - g_W + 1) + 2 * dmap(i + 1) + dmap(i + g_W + 1)) - (dmap(i - g_W - 1) + 2 * dmap(i - 1) + dmap(i + g_W - 1))
                gy = (dmap(i + g_W - 1) + 2 * dmap(i + g_W) + dmap(i + g_W + 1)) - (dmap(i - g_W - 1) + 2 * dmap(i - g_W) + dmap(i - g_W + 1))
                If gx < 0 Then gx = -gx
                If gy < 0 Then gy = -gy
                If gx + gy > t2 Then g_Mask(i) = 1
            End If
        Next x
    Next y
    ' dong cac ke ho cua vien (dilate -> erode) de vung ben trong khep kin, roi lap lo o buoc duoi
    g_StepTxt = "dong ke ho"
    If g_HasAlpha Then
        rc = 0   ' mat na alpha da sach, khong dong ke ho (tranh dinh cac hinh sat nhau)
    Else
        rc = CLng(1.5 * sc)
        If rc < 1 Then rc = 1
        If rc > 4 Then rc = 4
        OVC_CloseMask g_Mask, g_W, g_H, rc
    End If
    Erase dmap

    g_StepTxt = "lam min"
    If g_HasAlpha Then
        r = CLng(smooth / 100# * 1.5 * sc)
    Else
        r = CLng(smooth / 100# * 4# * sc)
    End If
    If r > 0 Then
        ReDim f(0 To n - 1)
        For i = 0 To n - 1
            f(i) = g_Mask(i)
        Next i
        OVC_Blur f, g_W, g_H, r
        OVC_Blur f, g_W, g_H, r
        For i = 0 To n - 1
            If f(i) >= 0.5 Then g_Mask(i) = 1 Else g_Mask(i) = 0
        Next i
    End If

    minA = CLng(minSize * sc * sc)
    If minA < 0 Then minA = 0

    g_StepTxt = "loc dom"
    cnt = OVC_Label(g_Mask, g_W, g_H, 1, lab, ar, tb)
    For i = 0 To n - 1
        If lab(i) > 0 Then
            If ar(lab(i)) < minA Then g_Mask(i) = 0
        End If
    Next i

    g_StepTxt = "lap lo"
    cnt = OVC_Label(g_Mask, g_W, g_H, 0, lab, ar, tb)
    For i = 0 To n - 1
        If lab(i) > 0 Then
            If tb(lab(i)) = 0 Then
                If (Not keepHoles) Or ar(lab(i)) < minA Then g_Mask(i) = 1
            End If
        End If
    Next i
End Sub

' ---------- 3. Do duong vien (marching squares) ----------

Private Sub OVC_AddLoopPt(ByRef rx() As Single, ByRef ry() As Single, ByRef cap As Long, ByVal n As Long, ByVal x As Single, ByVal y As Single)
    If n > cap Then
        cap = cap * 2
        ReDim Preserve rx(0 To cap)
        ReDim Preserve ry(0 To cap)
    End If
    rx(n) = x
    ry(n) = y
End Sub

Private Sub OVC_AddSeg(ByRef a1() As Long, ByRef a2() As Long, ByVal p As Long, ByVal q As Long)
    If a1(p) < 0 Then a1(p) = q Else a2(p) = q
    If a1(q) < 0 Then a1(q) = p Else a2(q) = p
End Sub

Private Sub OVC_DPRange(ByRef x() As Single, ByRef y() As Single, ByRef keep() As Byte, ByRef stk() As Long, _
                        ByVal lo As Long, ByVal hi As Long, ByVal eps As Double)
    Dim sp As Long
    Dim a As Long
    Dim b As Long
    Dim i As Long
    Dim mi As Long
    Dim md As Double
    Dim dx As Double
    Dim dy As Double
    Dim ln As Double
    Dim dist As Double
    Dim ax As Double
    Dim ay As Double

    sp = 0
    stk(0) = lo
    stk(1) = hi
    sp = 2
    Do While sp > 0
        sp = sp - 2
        a = stk(sp)
        b = stk(sp + 1)
        If b - a >= 2 Then
            ax = x(a): ay = y(a)
            dx = x(b) - ax
            dy = y(b) - ay
            ln = Sqr(dx * dx + dy * dy)
            md = -1
            mi = -1
            For i = a + 1 To b - 1
                If ln > 0.000000000001 Then
                    dist = Abs((x(i) - ax) * dy - (y(i) - ay) * dx) / ln
                Else
                    dist = Sqr((x(i) - ax) * (x(i) - ax) + (y(i) - ay) * (y(i) - ay))
                End If
                If dist > md Then
                    md = dist
                    mi = i
                End If
            Next i
            If md > eps Then
                keep(mi) = 1
                stk(sp) = a: stk(sp + 1) = mi
                stk(sp + 2) = mi: stk(sp + 3) = b
                sp = sp + 4
            End If
        End If
    Loop
End Sub

Private Sub OVC_EmitLoop(ByRef rx() As Single, ByRef ry() As Single, ByVal n As Long, ByVal eps As Double)
    ' rx/ry: n diem vong kin (can mang >= n+1 phan tu). Don gian hoa roi them vao g_PX/g_PY.
    Dim keep() As Byte
    Dim stk() As Long
    Dim farI As Long
    Dim i As Long
    Dim best As Double
    Dim d As Double
    Dim cntK As Long
    Dim startIdx As Long

    If n < 3 Then Exit Sub
    ReDim keep(0 To n)
    ReDim stk(0 To 2 * (n + 4))
    rx(n) = rx(0)
    ry(n) = ry(0)

    farI = 0
    best = -1
    For i = 1 To n - 1
        d = (rx(i) - rx(0)) * (rx(i) - rx(0)) + (ry(i) - ry(0)) * (ry(i) - ry(0))
        If d > best Then best = d: farI = i
    Next i
    keep(0) = 1
    keep(farI) = 1
    keep(n) = 1
    OVC_DPRange rx, ry, keep, stk, 0, farI, eps
    OVC_DPRange rx, ry, keep, stk, farI, n, eps

    cntK = 0
    For i = 0 To n - 1
        If keep(i) = 1 Then cntK = cntK + 1
    Next i
    If cntK < 3 Then Exit Sub

    startIdx = g_NP
    If g_NP + cntK > UBound(g_PX) Then
        ReDim Preserve g_PX(0 To (g_NP + cntK) * 2)
        ReDim Preserve g_PY(0 To (g_NP + cntK) * 2)
        ReDim Preserve g_C1X(0 To (g_NP + cntK) * 2)
        ReDim Preserve g_C1Y(0 To (g_NP + cntK) * 2)
        ReDim Preserve g_C2X(0 To (g_NP + cntK) * 2)
        ReDim Preserve g_C2Y(0 To (g_NP + cntK) * 2)
    End If
    If g_NL + 2 > UBound(g_LS) Then ReDim Preserve g_LS(0 To (g_NL + 2) * 2)
    For i = 0 To n - 1
        If keep(i) = 1 Then
            g_PX(g_NP) = rx(i)
            g_PY(g_NP) = ry(i)
            g_NP = g_NP + 1
        End If
    Next i
    g_LS(g_NL) = startIdx
    g_NL = g_NL + 1
    g_LS(g_NL) = g_NP
    OVC_BuildHandles rx, ry, n, keep, startIdx, cntK
End Sub

Private Sub OVC_BuildHandles(ByRef rx() As Single, ByRef ry() As Single, ByVal n As Long, ByRef keep() As Byte, _
                             ByVal st As Long, ByVal m As Long)
    ' Tinh 2 diem dieu khien Bezier cho tung doan (m diem giu lai, bat dau o g_PX(st)).
    ' Tiep tuyen lay tu duong vien day (rx/ry) quanh moi dinh -> cong mem, dinh nhon (goc re lon) giu nhon.
    Dim idx() As Long
    Dim tx() As Double
    Dim ty() As Double
    Dim cor() As Byte
    Dim i As Long
    Dim j As Long
    Dim q As Long
    Dim gp As Long
    Dim gn As Long
    Dim w As Long
    Dim ia As Long
    Dim ib As Long
    Dim ax As Double, ay As Double, bx As Double, byy As Double
    Dim la As Double, lb As Double
    Dim L As Double
    Dim nx As Long
    Dim ex As Double, ey As Double
    Dim flat As Boolean
    Dim kk As Long
    Dim cnt As Long
    Dim ddv As Double

    If m < 3 Then Exit Sub
    ReDim idx(0 To m - 1)
    ReDim tx(0 To m - 1)
    ReDim ty(0 To m - 1)
    ReDim cor(0 To m - 1)
    q = 0
    For i = 0 To n - 1
        If keep(i) = 1 Then idx(q) = i: q = q + 1
    Next i

    For j = 0 To m - 1
        If j = 0 Then gp = idx(0) + n - idx(m - 1) Else gp = idx(j) - idx(j - 1)
        If j = m - 1 Then gn = idx(0) + n - idx(j) Else gn = idx(j + 1) - idx(j)
        If gp < gn Then w = gp \ 2 Else w = gn \ 2
        If w < 1 Then w = 1
        ia = (idx(j) - w + n * 4) Mod n
        ib = (idx(j) + w) Mod n
        ax = rx(idx(j)) - rx(ia): ay = ry(idx(j)) - ry(ia)
        bx = rx(ib) - rx(idx(j)): byy = ry(ib) - ry(idx(j))
        la = Sqr(ax * ax + ay * ay): lb = Sqr(bx * bx + byy * byy)
        If la < 0.000001 Or lb < 0.000001 Then
            cor(j) = 1
        Else
            ax = ax / la: ay = ay / la: bx = bx / lb: byy = byy / lb
            If ax * bx + ay * byy < CT_CORNER_COS Then
                cor(j) = 1
            Else
                tx(j) = ax + bx: ty(j) = ay + byy
                L = Sqr(tx(j) * tx(j) + ty(j) * ty(j))
                If L < 0.000001 Then
                    cor(j) = 1
                Else
                    tx(j) = tx(j) / L: ty(j) = ty(j) / L
                End If
            End If
        End If
    Next j

    For j = 0 To m - 1
        nx = j + 1
        If nx >= m Then nx = 0
        ex = g_PX(st + nx) - g_PX(st + j)
        ey = g_PY(st + nx) - g_PY(st + j)
        L = Sqr(ex * ex + ey * ey)
        ' Doan THANG (cac diem day nam sat day cung) -> giu thang, khong cho tay nam cong.
        flat = False
        If L > 0.000001 Then
            flat = True
            If nx = 0 Then cnt = idx(0) + n - idx(j) Else cnt = idx(nx) - idx(j)
            For kk = 1 To cnt - 1
                ia = (idx(j) + kk) Mod n
                ddv = Abs((rx(ia) - g_PX(st + j)) * ey - (ry(ia) - g_PY(st + j)) * ex) / L
                If ddv > 1.2 Then flat = False: Exit For
            Next kk
        End If
        If flat Then
            g_C1X(st + j) = g_PX(st + j) + ex / 3#
            g_C1Y(st + j) = g_PY(st + j) + ey / 3#
            g_C2X(st + j) = g_PX(st + nx) - ex / 3#
            g_C2Y(st + j) = g_PY(st + nx) - ey / 3#
        Else
        If cor(j) = 1 Then
            g_C1X(st + j) = g_PX(st + j) + ex / 3#
            g_C1Y(st + j) = g_PY(st + j) + ey / 3#
        Else
            g_C1X(st + j) = g_PX(st + j) + tx(j) * L / 3#
            g_C1Y(st + j) = g_PY(st + j) + ty(j) * L / 3#
        End If
        If cor(nx) = 1 Then
            g_C2X(st + j) = g_PX(st + nx) - ex / 3#
            g_C2Y(st + j) = g_PY(st + nx) - ey / 3#
        Else
            g_C2X(st + j) = g_PX(st + nx) - tx(nx) * L / 3#
            g_C2Y(st + j) = g_PY(st + nx) - ty(nx) * L / 3#
        End If
        End If
    Next j
End Sub

Private Sub OVC_Trace(ByVal smooth As Long, ByVal detail As Long, ByVal sc As Double)
    Const PAD As Long = 3
    Dim pw As Long
    Dim ph As Long
    Dim f() As Single
    Dim ins() As Byte
    Dim a1() As Long
    Dim a2() As Long
    Dim seen() As Byte
    Dim x As Long
    Dim y As Long
    Dim r As Long
    Dim i As Long
    Dim cas As Long
    Dim cen As Boolean
    Dim eT As Long, eR As Long, eB As Long, eL As Long
    Dim s As Long
    Dim cur As Long
    Dim prev As Long
    Dim nx As Long
    Dim rx() As Single
    Dim ry() As Single
    Dim cap As Long
    Dim n As Long
    Dim eps As Double
    Dim k As Long
    Dim fa As Single
    Dim fb As Single
    Dim u As Single
    Dim t As Long
    Dim ex As Long
    Dim ey As Long

    g_StepTxt = "do vien"
    pw = g_W + 2 * PAD
    ph = g_H + 2 * PAD
    ReDim f(0 To pw * ph - 1)
    For y = 0 To g_H - 1
        For x = 0 To g_W - 1
            If g_Mask(y * g_W + x) = 1 Then f((y + PAD) * pw + x + PAD) = 1
        Next x
    Next y
    r = CLng(smooth / 100# * 4# * sc)
    If r > 2 Then r = 2
    If r > 0 Then
        OVC_Blur f, pw, ph, r
        OVC_Blur f, pw, ph, r
    End If

    ReDim ins(0 To pw * ph - 1)
    For i = 0 To pw * ph - 1
        If f(i) >= 0.5 Then ins(i) = 1
    Next i

    ReDim a1(0 To 2 * pw * ph - 1)
    ReDim a2(0 To 2 * pw * ph - 1)
    For i = 0 To 2 * pw * ph - 1
        a1(i) = -1
        a2(i) = -1
    Next i

    For y = 0 To ph - 2
        For x = 0 To pw - 2
            i = y * pw + x
            cas = 0
            If ins(i) = 1 Then cas = cas + 8
            If ins(i + 1) = 1 Then cas = cas + 4
            If ins(i + pw + 1) = 1 Then cas = cas + 2
            If ins(i + pw) = 1 Then cas = cas + 1
            If cas <> 0 And cas <> 15 Then
                eT = 2 * i
                eB = 2 * (i + pw)
                eL = 2 * i + 1
                eR = 2 * (i + 1) + 1
                Select Case cas
                    Case 1: OVC_AddSeg a1, a2, eL, eB
                    Case 2: OVC_AddSeg a1, a2, eB, eR
                    Case 3: OVC_AddSeg a1, a2, eL, eR
                    Case 4: OVC_AddSeg a1, a2, eT, eR
                    Case 6: OVC_AddSeg a1, a2, eT, eB
                    Case 7: OVC_AddSeg a1, a2, eL, eT
                    Case 8: OVC_AddSeg a1, a2, eT, eL
                    Case 9: OVC_AddSeg a1, a2, eT, eB
                    Case 11: OVC_AddSeg a1, a2, eT, eR
                    Case 12: OVC_AddSeg a1, a2, eL, eR
                    Case 13: OVC_AddSeg a1, a2, eR, eB
                    Case 14: OVC_AddSeg a1, a2, eL, eB
                    Case 5, 10
                        cen = ((f(i) + f(i + 1) + f(i + pw + 1) + f(i + pw)) / 4 >= 0.5)
                        If (cas = 5 And cen) Or (cas = 10 And Not cen) Then
                            OVC_AddSeg a1, a2, eL, eT
                            OVC_AddSeg a1, a2, eB, eR
                        Else
                            OVC_AddSeg a1, a2, eT, eR
                            OVC_AddSeg a1, a2, eL, eB
                        End If
                End Select
            End If
        Next x
    Next y

    ReDim seen(0 To 2 * pw * ph - 1)
    ReDim g_PX(0 To 4095)
    ReDim g_C1X(0 To 4095)
    ReDim g_C1Y(0 To 4095)
    ReDim g_C2X(0 To 4095)
    ReDim g_C2Y(0 To 4095)
    ReDim g_PY(0 To 4095)
    ReDim g_LS(0 To 255)
    g_NL = 0
    g_NP = 0
    g_LS(0) = 0
    eps = (0.15 + (100 - detail) / 100# * 2# * sc) * 0.8

    cap = 4095
    ReDim rx(0 To cap)
    ReDim ry(0 To cap)

    For s = 0 To 2 * pw * ph - 1
        If a1(s) >= 0 And seen(s) = 0 Then
            n = 0
            prev = -1
            cur = s
            Do
                seen(cur) = 1
                ' vi tri cua canh cur (noi suy tuyen tinh tai muc 0.5)
                t = cur \ 2
                ey = t \ pw
                ex = t - ey * pw
                If (cur And 1) = 0 Then
                    fa = f(t): fb = f(t + 1)
                    If fb <> fa Then u = (0.5 - fa) / (fb - fa) Else u = 0.5
                    OVC_AddLoopPt rx, ry, cap, n, ex + u - PAD, ey - PAD
                Else
                    fa = f(t): fb = f(t + pw)
                    If fb <> fa Then u = (0.5 - fa) / (fb - fa) Else u = 0.5
                    OVC_AddLoopPt rx, ry, cap, n, ex - PAD, ey + u - PAD
                End If
                n = n + 1
                If a1(cur) <> prev Then nx = a1(cur) Else nx = a2(cur)
                If nx < 0 Then Exit Do
                If nx = s Then Exit Do
                If seen(nx) = 1 Then Exit Do
                prev = cur
                cur = nx
            Loop
            If n + 1 > cap Then
                cap = (n + 1) * 2
                ReDim Preserve rx(0 To cap)
                ReDim Preserve ry(0 To cap)
            End If
            OVC_EmitLoop rx, ry, n, eps
        End If
    Next s
End Sub

Private Sub OVC_Process(ByVal tol As Long, ByVal smooth As Long, ByVal minSize As Long, ByVal detail As Long, _
                        ByVal keepHoles As Boolean, ByVal bgMode As Long)
    Dim sc As Double
    If g_W >= g_H Then sc = g_W / CT_REF Else sc = g_H / CT_REF
    OVC_BuildMask tol, smooth, minSize, keepHoles, bgMode, sc
    OVC_Trace smooth, detail, sc
End Sub

' ---------- 4. Xem truoc ----------

Private Sub OVC_PutPx(ByRef buf() As Byte, ByVal x As Long, ByVal y As Long, ByVal stride As Long, ByVal r As Long, ByVal g As Long, ByVal b As Long)
    Dim o As Long
    If x < 0 Or y < 0 Or x >= CT_VW Or y >= CT_VH Then Exit Sub
    o = 54 + (CT_VH - 1 - y) * stride + x * 3
    buf(o) = b
    buf(o + 1) = g
    buf(o + 2) = r
End Sub

Private Sub OVC_Line(ByRef buf() As Byte, ByVal x0 As Long, ByVal y0 As Long, ByVal x1 As Long, ByVal y1 As Long, ByVal stride As Long)
    Dim dx As Long
    Dim dy As Long
    Dim sx As Long
    Dim sy As Long
    Dim er As Long
    Dim e2 As Long
    Dim guard As Long

    dx = Abs(x1 - x0)
    dy = -Abs(y1 - y0)
    If x0 < x1 Then sx = 1 Else sx = -1
    If y0 < y1 Then sy = 1 Else sy = -1
    er = dx + dy
    guard = 0
    Do
        OVC_PutPx buf, x0, y0, stride, 230, 20, 20
        If x0 = x1 And y0 = y1 Then Exit Do
        e2 = 2 * er
        If e2 >= dy Then er = er + dy: x0 = x0 + sx
        If e2 <= dx Then er = er + dx: y0 = y0 + sy
        guard = guard + 1
        If guard > 100000 Then Exit Do
    Loop
End Sub

' ---------- 4b. Phong to / di chuyen khung xem ----------

Private Function OVC_Scale() As Double
    Dim s0 As Double
    s0 = CT_VW / g_W
    If CT_VH / g_H < s0 Then s0 = CT_VH / g_H
    OVC_Scale = s0 * 0.96 * g_Zoom
End Function

Private Sub OVC_ClampView()
    If g_Zoom < 1# Then g_Zoom = 1#
    If g_Zoom > CT_ZMAX Then g_Zoom = CT_ZMAX
    If g_CX < 0 Then g_CX = 0
    If g_CX > g_W Then g_CX = g_W
    If g_CY < 0 Then g_CY = 0
    If g_CY > g_H Then g_CY = g_H
End Sub

Private Sub OVC_ShowStat(ByVal f As Object)
    f.lblStat.Caption = g_StatBase & "  |  Zoom " & Format$(g_Zoom * 100#, "0") & "%" & vbCrLf & _
        VN("K\u00e9o chu\u1ed9t: di chuy\u1ec3n  |  Nh\u00e1y \u0111\u00fap: ph\u00f3ng to  |  Chu\u1ed9t ph\u1ea3i: thu nh\u1ecf")
End Sub

Private Sub OVC_ResetView()
    g_Zoom = 1#
    g_CX = g_W / 2#
    g_CY = g_H / 2#
    g_Drag = False
    g_LastRt = 0
End Sub

Private Sub OVC_ZoomAt(ByVal f As Object, ByVal factor As Double, ByVal vx As Double, ByVal vy As Double)
    Dim sc0 As Double
    Dim sc1 As Double
    Dim ix As Double
    Dim iy As Double
    If Not g_Ready Then Exit Sub
    sc0 = OVC_Scale()
    ix = (vx - CT_VW / 2#) / sc0 + g_CX
    iy = (vy - CT_VH / 2#) / sc0 + g_CY
    g_Zoom = g_Zoom * factor
    If g_Zoom < 1# Then g_Zoom = 1#
    If g_Zoom > CT_ZMAX Then g_Zoom = CT_ZMAX
    sc1 = OVC_Scale()
    g_CX = ix - (vx - CT_VW / 2#) / sc1
    g_CY = iy - (vy - CT_VH / 2#) / sc1
    If g_Zoom <= 1.0001 Then g_CX = g_W / 2#: g_CY = g_H / 2#
    OVC_ClampView
    OVC_Render f, CLng(f.sbOp.Value)
    OVC_ShowStat f
End Sub

Public Sub OVC_ZoomBtn(ByVal f As Object, ByVal factor As Double)
    OVC_ZoomAt f, factor, CT_VW / 2#, CT_VH / 2#
End Sub

Public Sub OVC_ViewFit(ByVal f As Object)
    If Not g_Ready Then Exit Sub
    OVC_ResetView
    OVC_Render f, CLng(f.sbOp.Value)
    OVC_ShowStat f
End Sub

Public Sub OVC_MouseDown(ByVal f As Object, ByVal Button As Long, ByVal X As Double, ByVal Y As Double)
    Dim vx As Double
    Dim vy As Double
    g_MDn = g_MDn + 1
    If Not g_Ready Then Exit Sub
    vx = X * CT_VW / f.imgCt.Width
    vy = Y * CT_VH / f.imgCt.Height
    g_LVX = vx: g_LVY = vy
    If Button = 1 Then
        g_Drag = True
        g_DVX = vx: g_DVY = vy
        g_DCX = g_CX: g_DCY = g_CY
    ElseIf Button = 2 Then
        g_Drag = False
        OVC_ZoomAt f, 0.5, vx, vy
    End If
End Sub

Public Function OVC_Dbg() As String
    OVC_Dbg = "zoom=" & g_Zoom & " cx=" & g_CX & " cy=" & g_CY & " drag=" & g_Drag & " md=" & g_MDn & " mm=" & g_MMn & " mu=" & g_MUn & " dvx=" & g_DVX & " lvx=" & g_LVX & " lvy=" & g_LVY & " pv=" & g_PvN
End Function

Public Sub OVC_MouseMove(ByVal f As Object, ByVal Button As Long, ByVal X As Double, ByVal Y As Double)
    Dim vx As Double
    Dim vy As Double
    Dim sc As Double
    g_MMn = g_MMn + 1
    If Not g_Ready Then Exit Sub
    vx = X * CT_VW / f.imgCt.Width
    vy = Y * CT_VH / f.imgCt.Height
    g_LVX = vx: g_LVY = vy
    If Not g_Drag Then Exit Sub
    If Button <> 1 Then g_Drag = False: Exit Sub
    If g_Zoom <= 1.0001 Then Exit Sub
    If Timer - g_LastRt < 0.04 And Timer >= g_LastRt Then Exit Sub
    sc = OVC_Scale()
    g_CX = g_DCX - (vx - g_DVX) / sc
    g_CY = g_DCY - (vy - g_DVY) / sc
    OVC_ClampView
    OVC_Render f, CLng(f.sbOp.Value)
    g_LastRt = Timer
End Sub

Public Sub OVC_MouseUp(ByVal f As Object)
    Dim sc As Double
    g_MUn = g_MUn + 1
    If Not g_Drag Then Exit Sub
    g_Drag = False
    If Not g_Ready Then Exit Sub
    If g_Zoom <= 1.0001 Then Exit Sub
    sc = OVC_Scale()
    g_CX = g_DCX - (g_LVX - g_DVX) / sc
    g_CY = g_DCY - (g_LVY - g_DVY) / sc
    OVC_ClampView
    OVC_Render f, CLng(f.sbOp.Value)
    OVC_ShowStat f
End Sub

Public Sub OVC_DblClick(ByVal f As Object)
    OVC_ZoomAt f, 2#, g_LVX, g_LVY
End Sub

' ---------- 4c. Ve khung xem ----------

Private Sub OVC_Render(ByVal f As Object, ByVal opacity As Long)
    Dim buf() As Byte
    Dim stride As Long
    Dim total As Long
    Dim x As Long
    Dim y As Long
    Dim o As Long
    Dim idx As Long
    Dim i As Long
    Dim k As Long
    Dim a As Long
    Dim p As String
    Dim ff As Integer
    Dim j As Long
    Dim hdr As Long
    Dim vw As Long
    Dim vh As Long
    Dim sc As Double
    Dim colI() As Long
    Dim iy As Long
    Dim ix As Long
    Dim s As Long
    Dim ns As Long
    Dim tt As Double
    Dim u1 As Double
    Dim nj As Long
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    Dim x2 As Double, y2 As Double, x3 As Double, y3 As Double
    Dim mnx As Double, mxx As Double, mny As Double, mxy As Double
    Dim bx As Double
    Dim byy As Double
    Dim xa As Long, ya As Long, xb As Long, yb As Long
    Dim hx As Double, hy As Double

    vw = CT_VW: vh = CT_VH
    On Error Resume Next
    g_ShowMask = CBool(f.chkMask.Value)
    On Error GoTo 0
    sc = OVC_Scale()
    hx = vw / 2#: hy = vh / 2#
    stride = ((vw * 3 + 3) \ 4) * 4
    total = 54 + stride * vh
    ReDim buf(0 To total - 1)
    buf(0) = 66: buf(1) = 77
    buf(2) = total And &HFF: buf(3) = (total \ 256) And &HFF: buf(4) = (total \ 65536) And &HFF: buf(5) = (total \ 16777216) And &HFF
    buf(10) = 54
    buf(14) = 40
    buf(18) = vw And &HFF: buf(19) = (vw \ 256) And &HFF
    buf(22) = vh And &HFF: buf(23) = (vh \ 256) And &HFF
    buf(26) = 1
    buf(28) = 24

    ReDim colI(0 To vw - 1)
    For x = 0 To vw - 1
        ix = Int((x + 0.5 - hx) / sc + g_CX)
        If ix < 0 Or ix >= g_W Then ix = -1
        colI(x) = ix
    Next x

    a = opacity
    For y = 0 To vh - 1
        o = 54 + (vh - 1 - y) * stride
        iy = Int((y + 0.5 - hy) / sc + g_CY)
        If iy < 0 Or iy >= g_H Then
            For x = 0 To vw - 1
                buf(o) = 224: buf(o + 1) = 224: buf(o + 2) = 224
                o = o + 3
            Next x
        Else
            idx = iy * g_W
            For x = 0 To vw - 1
                ix = colI(x)
                If ix < 0 Then
                    buf(o) = 224: buf(o + 1) = 224: buf(o + 2) = 224
                Else
                    i = (idx + ix) * 3
                    If g_ShowMask Then
                        If g_Mask(idx + ix) = 1 Then
                            buf(o) = 0: buf(o + 1) = 0: buf(o + 2) = 0
                        Else
                            buf(o) = 255: buf(o + 1) = 255: buf(o + 2) = 255
                        End If
                    ElseIf g_Mask(idx + ix) = 1 Then
                        buf(o) = g_Rgb(i + 2)
                        buf(o + 1) = g_Rgb(i + 1)
                        buf(o + 2) = g_Rgb(i)
                    Else
                        buf(o) = g_Rgb(i + 2) + (255 - g_Rgb(i + 2)) * a \ 255
                        buf(o + 1) = g_Rgb(i + 1) + (255 - g_Rgb(i + 1)) * a \ 255
                        buf(o + 2) = g_Rgb(i) + (255 - g_Rgb(i)) * a \ 255
                    End If
                End If
                o = o + 3
            Next x
        End If
    Next y

    ' duong vien (Bezier) -> toa do khung xem
    For k = 0 To g_NL - 1
        hdr = g_LS(k)
        For j = g_LS(k) To g_LS(k + 1) - 1
            If j = g_LS(k + 1) - 1 Then nj = hdr Else nj = j + 1
            x0 = (g_PX(j) + 0.5 - g_CX) * sc + hx: y0 = (g_PY(j) + 0.5 - g_CY) * sc + hy
            x1 = (g_C1X(j) + 0.5 - g_CX) * sc + hx: y1 = (g_C1Y(j) + 0.5 - g_CY) * sc + hy
            x2 = (g_C2X(j) + 0.5 - g_CX) * sc + hx: y2 = (g_C2Y(j) + 0.5 - g_CY) * sc + hy
            x3 = (g_PX(nj) + 0.5 - g_CX) * sc + hx: y3 = (g_PY(nj) + 0.5 - g_CY) * sc + hy
            mnx = x0: mxx = x0: mny = y0: mxy = y0
            If x1 < mnx Then mnx = x1
            If x2 < mnx Then mnx = x2
            If x3 < mnx Then mnx = x3
            If x1 > mxx Then mxx = x1
            If x2 > mxx Then mxx = x2
            If x3 > mxx Then mxx = x3
            If y1 < mny Then mny = y1
            If y2 < mny Then mny = y2
            If y3 < mny Then mny = y3
            If y1 > mxy Then mxy = y1
            If y2 > mxy Then mxy = y2
            If y3 > mxy Then mxy = y3
            If mxx >= 0 And mnx <= vw And mxy >= 0 And mny <= vh Then
                ns = CLng(Sqr((x3 - x0) * (x3 - x0) + (y3 - y0) * (y3 - y0)) / 4#) + 4
                If ns > 64 Then ns = 64
                xa = CLng(x0): ya = CLng(y0)
                For s = 1 To ns
                    tt = s / ns
                    u1 = 1# - tt
                    bx = u1 * u1 * u1 * x0 + 3# * u1 * u1 * tt * x1 + 3# * u1 * tt * tt * x2 + tt * tt * tt * x3
                    byy = u1 * u1 * u1 * y0 + 3# * u1 * u1 * tt * y1 + 3# * u1 * tt * tt * y2 + tt * tt * tt * y3
                    xb = CLng(bx): yb = CLng(byy)
                    OVC_Line buf, xa, ya, xb, yb, stride
                    xa = xb: ya = yb
                Next s
            End If
        Next j
    Next k

    g_PvN = (g_PvN + 1) Mod 4
    p = Environ$("TEMP") & "\ovqr_ct_pv" & CStr(g_PvN) & ".bmp"
    On Error Resume Next
    Kill p
    On Error GoTo 0
    ff = FreeFile
    Open p For Binary Access Write As #ff
    Put #ff, , buf
    Close #ff
    Set f.imgCt.Picture = LoadPicture(p)
    f.Repaint
End Sub

' ---------- 5. Giao dien ----------

Private Function OVC_AddLbl(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = cap
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    Set OVC_AddLbl = c
End Function

Private Function OVC_AddSb(ByVal des As Object, ByVal nm As String, ByVal t As Single, ByVal mn As Long, ByVal mx As Long, ByVal v As Long) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.ScrollBar.1", nm, True)
    c.Left = 424: c.Top = t: c.Width = 262: c.Height = 14
    c.Min = mn
    c.Max = mx
    c.SmallChange = 1
    c.LargeChange = IIf(mx > 100, 10, 5)
    c.Value = v
    Set OVC_AddSb = c
End Function

Public Sub OVC_RebuildUI()
    ' Xoa form cu (neu co) truoc khi dung lai. Ten form da xoa bi chan den khi khoi dong lai Corel -> doi ten CT_FORM.
    Dim vbeObj As Object
    Dim prj As Object
    Dim c As Object
    Dim n As Long
    Dim i As Long
    On Error Resume Next
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        Unload VBA.UserForms(i)
    Next i
    Set vbeObj = Application.VBE
    Set prj = OVC_FindProject(vbeObj)
    If prj Is Nothing Then Exit Sub
    For Each c In prj.VBComponents
        If c.Type = 3 Then
            If Left$(CStr(c.Name), 10) = "frmOVConto" Then
                prj.VBComponents.Remove c
                n = n + 1
            End If
        End If
    Next c
    OVC_Msg VN("\u0110\u00e3 x\u00f3a form vi\u1ec1n c\u0169 (") & CStr(n) & VN("). B\u00e2y gi\u1edd ch\u1ea1y OVC_SetupUI."), vbInformation
End Sub

Private Function OVC_FindProject(ByVal vbeObj As Object) As Object
    Dim p As Object
    Dim comp As Object
    Dim ln As Long
    On Error Resume Next
    For Each p In vbeObj.VBProjects
        For Each comp In p.VBComponents
            If comp.Type = 1 Then
                ln = 0
                ln = comp.CodeModule.ProcStartLine("OVC_SetupUI", 0)
                If Err.Number = 0 And ln > 0 Then
                    Set OVC_FindProject = p
                    Exit Function
                End If
                Err.Clear
            End If
        Next comp
        Err.Clear
    Next p
End Function

Public Sub OVC_SetupUI()
    Dim vbeObj As Object
    Dim prj As Object
    Dim comp As Object
    Dim c As Object
    Dim des As Object
    Dim ctl As Object
    Dim code As String
    Dim found As Boolean
    Dim stage As String

    On Error GoTo EH
    stage = "vbe"
    Set vbeObj = Application.VBE
    Set prj = OVC_FindProject(vbeObj)
    If prj Is Nothing Then Set prj = vbeObj.ActiveVBProject

    For Each c In prj.VBComponents
        If StrComp(CStr(c.Name), CT_FORM, vbTextCompare) = 0 Then found = True
    Next c
    If found Then Exit Sub

    stage = "tao form"
    Set comp = prj.VBComponents.Add(3)
    comp.Name = CT_FORM
    comp.Properties("Caption") = "Tao vien tu anh"
    comp.Properties("Width") = 704
    comp.Properties("Height") = 408
    Set des = comp.Designer

    stage = "preview"
    Set ctl = OVC_AddLbl(des, "lblPv", VN("Xem tr\u01b0\u1edbc"), 12, 4, 200, 14)
    ctl.Font.Bold = True
    Set ctl = des.Controls.Add("Forms.CommandButton.1", "cmdZin", True)
    ctl.Caption = "+"
    ctl.Left = 296: ctl.Top = 1: ctl.Width = 32: ctl.Height = 18
    ctl.TakeFocusOnClick = False
    ctl.ControlTipText = VN("Ph\u00f3ng to")
    Set ctl = des.Controls.Add("Forms.CommandButton.1", "cmdZout", True)
    ctl.Caption = ChrW(&H2212)
    ctl.Left = 332: ctl.Top = 1: ctl.Width = 32: ctl.Height = 18
    ctl.TakeFocusOnClick = False
    ctl.ControlTipText = VN("Thu nh\u1ecf")
    Set ctl = des.Controls.Add("Forms.CommandButton.1", "cmdZfit", True)
    ctl.Caption = VN("V\u1eeba")
    ctl.Left = 368: ctl.Top = 1: ctl.Width = 44: ctl.Height = 18
    ctl.TakeFocusOnClick = False
    ctl.ControlTipText = VN("V\u1eeba khung (v\u1ec1 100%)")
    Set ctl = des.Controls.Add("Forms.Image.1", "imgCt", True)
    ctl.Left = 12: ctl.Top = 20: ctl.Width = 400: ctl.Height = 300
    ctl.PictureSizeMode = 1
    ctl.BorderStyle = 1
    ctl.BackColor = &HFFFFFF
    Set ctl = OVC_AddLbl(des, "lblStat", "", 12, 326, 400, 40)
    ctl.Font.Size = 8
    ctl.ForeColor = &H808080

    stage = "thanh truot"
    Set ctl = OVC_AddLbl(des, "lblOp", VN("\u0110\u1ed9 m\u1edd n\u1ec1n"), 424, 4, 150, 14)
    Set ctl = OVC_AddLbl(des, "lblOpV", "150", 640, 4, 46, 14)
    ctl.TextAlign = 3
    Set ctl = OVC_AddSb(des, "sbOp", 18, 0, 255, 150)

    Set ctl = OVC_AddLbl(des, "lblTol", VN("Ng\u01b0\u1ee1ng t\u00e1ch n\u1ec1n (Tolerance)"), 424, 40, 200, 14)
    Set ctl = OVC_AddLbl(des, "lblTolV", "40", 640, 40, 46, 14)
    ctl.TextAlign = 3
    Set ctl = OVC_AddSb(des, "sbTol", 54, 0, 255, 215)

    Set ctl = OVC_AddLbl(des, "lblSm", VN("L\u00e0m m\u1ecbn (Smoothing)"), 424, 76, 200, 14)
    Set ctl = OVC_AddLbl(des, "lblSmV", "50", 640, 76, 46, 14)
    ctl.TextAlign = 3
    Set ctl = OVC_AddSb(des, "sbSm", 90, 0, 100, 50)

    Set ctl = OVC_AddLbl(des, "lblMin", VN("L\u1ecdc \u0111\u1ed1m nh\u1ecf (Min Size)"), 424, 112, 200, 14)
    Set ctl = OVC_AddLbl(des, "lblMinV", "20", 640, 112, 46, 14)
    ctl.TextAlign = 3
    Set ctl = OVC_AddSb(des, "sbMin", 126, 0, 500, 20)

    Set ctl = OVC_AddLbl(des, "lblDet", VN("Chi ti\u1ebft (Detail)"), 424, 148, 200, 14)
    Set ctl = OVC_AddLbl(des, "lblDetV", "50", 640, 148, 46, 14)
    ctl.TextAlign = 3
    Set ctl = OVC_AddSb(des, "sbDet", 162, 0, 100, 50)

    stage = "tuy chon"
    Set ctl = OVC_AddLbl(des, "lblBg", VN("M\u00e0u n\u1ec1n"), 424, 190, 70, 16)
    Set ctl = des.Controls.Add("Forms.ComboBox.1", "cboBg", True)
    ctl.Style = 2
    ctl.Left = 500: ctl.Top = 187: ctl.Width = 110: ctl.Height = 20

    Set ctl = OVC_AddLbl(des, "lblCn", VN("Ki\u1ec3u g\u00f3c"), 424, 216, 70, 16)
    Set ctl = des.Controls.Add("Forms.ComboBox.1", "cboCn", True)
    ctl.Style = 2
    ctl.Left = 500: ctl.Top = 213: ctl.Width = 110: ctl.Height = 20

    Set ctl = OVC_AddLbl(des, "lblOff", VN("C\u00e1ch m\u00e9p (mm)"), 424, 242, 90, 16)
    Set ctl = des.Controls.Add("Forms.TextBox.1", "txtOff", True)
    ctl.Left = 520: ctl.Top = 239: ctl.Width = 60: ctl.Height = 20
    ctl.Value = "0"

    Set ctl = des.Controls.Add("Forms.CheckBox.1", "chkHoles", True)
    ctl.Caption = VN("Gi\u1eef l\u1ed7 (Keep Holes)")
    ctl.Left = 424: ctl.Top = 266: ctl.Width = 180: ctl.Height = 18
    Set ctl = des.Controls.Add("Forms.CheckBox.1", "chkMask", True)
    ctl.Caption = VN("Xem \u0111en tr\u1eafng (Mask)")
    ctl.Left = 424: ctl.Top = 306: ctl.Width = 240: ctl.Height = 18
    ctl.Value = True
    Set ctl = des.Controls.Add("Forms.CheckBox.1", "chkAuto", True)
    ctl.Caption = VN("T\u1ef1 c\u1eadp nh\u1eadt xem tr\u01b0\u1edbc khi k\u00e9o")
    ctl.Left = 424: ctl.Top = 286: ctl.Width = 240: ctl.Height = 18
    ctl.Value = True

    stage = "nut"
    Set ctl = des.Controls.Add("Forms.CommandButton.1", "cmdTrace", True)
    ctl.Caption = VN("D\u00f2 vi\u1ec1n (Trace)")
    ctl.Left = 424: ctl.Top = 338: ctl.Width = 86: ctl.Height = 28
    Set ctl = des.Controls.Add("Forms.CommandButton.1", "cmdApply", True)
    ctl.Caption = VN("\u00c1p d\u1ee5ng (Apply)")
    ctl.Left = 516: ctl.Top = 338: ctl.Width = 96: ctl.Height = 28
    ctl.Default = True
    Set ctl = des.Controls.Add("Forms.CommandButton.1", "cmdCancel", True)
    ctl.Caption = VN("H\u1ee7y (Cancel)")
    ctl.Left = 618: ctl.Top = 338: ctl.Width = 68: ctl.Height = 28
    ctl.Cancel = True

    stage = "code"
    code = "Option Explicit" & vbCrLf
    code = code & "Private Sub UserForm_Initialize()" & vbCrLf & "  Me.Font.Name = ""Segoe UI""" & vbCrLf & "  OVC_InitForm Me" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbOp_Change()" & vbCrLf & "  OVC_OnChange Me, 0" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbOp_Scroll()" & vbCrLf & "  OVC_OnChange Me, 0" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub chkMask_Click()" & vbCrLf & "  OVC_OnChange Me, 0" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbTol_Scroll()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbSm_Scroll()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbMin_Scroll()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbDet_Scroll()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbTol_Change()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbSm_Change()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbMin_Change()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub sbDet_Change()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub cboBg_Change()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub chkHoles_Click()" & vbCrLf & "  OVC_OnChange Me, 1" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub cmdTrace_Click()" & vbCrLf & "  OVC_Run Me" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub cmdApply_Click()" & vbCrLf & "  OVC_Apply Me" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub cmdCancel_Click()" & vbCrLf & "  Unload Me" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub cmdZin_Click()" & vbCrLf & "  OVC_ZoomBtn Me, 2" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub cmdZout_Click()" & vbCrLf & "  OVC_ZoomBtn Me, 0.5" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub cmdZfit_Click()" & vbCrLf & "  OVC_ViewFit Me" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub imgCt_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)" & vbCrLf & "  OVC_MouseDown Me, Button, X, Y" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub imgCt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)" & vbCrLf & "  OVC_MouseMove Me, Button, X, Y" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub imgCt_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)" & vbCrLf & "  OVC_MouseUp Me" & vbCrLf & "End Sub" & vbCrLf
    code = code & "Private Sub imgCt_DblClick(ByVal Cancel As MSForms.ReturnBoolean)" & vbCrLf & "  OVC_DblClick Me" & vbCrLf & "End Sub" & vbCrLf
    comp.CodeModule.AddFromString code
    stage = "xoa form cu"
    On Error Resume Next
    For Each c In prj.VBComponents
        If StrComp(CStr(c.Name), "frmOVContour1", vbTextCompare) = 0 Then
            prj.VBComponents.Remove c
            Exit For
        End If
    Next c
    Exit Sub

EH:
    OVC_Msg "Loi tao form (" & stage & "): " & Err.Number & " " & Err.Description, vbExclamation
End Sub

Public Sub OVC_InitForm(ByVal f As Object)
    Dim bad As String
    g_Busy = True
    On Error Resume Next
    f.cboBg.Clear
    f.cboBg.AddItem VN("T\u1ef1 \u0111\u1ed9ng")
    f.cboBg.AddItem VN("Tr\u1eafng")
    f.cboBg.AddItem VN("\u0110en")
    f.cboCn.Clear
    f.cboCn.AddItem VN("Tr\u00f2n (Round)")
    f.cboCn.AddItem VN("Nh\u1ecdn (Sharp)")
    If Err.Number <> 0 Then bad = bad & "combo:" & Err.Description & ";": Err.Clear
    f.sbOp.Value = OVC_GetI("Opacity", 150)
    If Err.Number <> 0 Then bad = bad & "sbOp:" & Err.Description & ";": Err.Clear
    f.sbTol.Value = OVC_GetI("TolBW", 215)
    If Err.Number <> 0 Then bad = bad & "sbTol:" & Err.Description & ";": Err.Clear
    f.sbSm.Value = OVC_GetI("Smooth", 50)
    If Err.Number <> 0 Then bad = bad & "sbSm:" & Err.Description & ";": Err.Clear
    f.sbMin.Value = OVC_GetI("MinSize", 20)
    If Err.Number <> 0 Then bad = bad & "sbMin:" & Err.Description & ";": Err.Clear
    f.sbDet.Value = OVC_GetI("Detail", 50)
    If Err.Number <> 0 Then bad = bad & "sbDet:" & Err.Description & ";": Err.Clear
    f.cboBg.ListIndex = OVC_GetI("Bg", 0)
    If Err.Number <> 0 Then bad = bad & "cboBg:" & Err.Description & ";": Err.Clear
    f.cboCn.ListIndex = OVC_GetI("Corner", 0)
    If Err.Number <> 0 Then bad = bad & "cboCn:" & Err.Description & ";": Err.Clear
    f.txtOff.Value = GetSetting("OngVietCorel", "Contour", "OffMM", "0")
    If Err.Number <> 0 Then bad = bad & "txtOff:" & Err.Description & ";": Err.Clear
    f.chkMask.Value = (OVC_GetI("Mask", 1) = 1)
    If Err.Number <> 0 Then bad = bad & "chkMask:" & Err.Description & ";": Err.Clear
    f.chkHoles.Value = (OVC_GetI("Holes", 0) = 1)
    If Err.Number <> 0 Then bad = bad & "chkHoles:" & Err.Description & ";": Err.Clear
    OVC_Labels f
    If Err.Number <> 0 Then bad = bad & "labels:" & Err.Description & ";": Err.Clear
    If Len(bad) > 0 Then f.lblStat.Caption = "Init: " & bad
    g_Busy = False
End Sub

Private Function OVC_GetI(ByVal k As String, ByVal d As Long) As Long
    OVC_GetI = CLng(Val(GetSetting("OngVietCorel", "Contour", k, CStr(d))))
End Function

Private Sub OVC_Labels(ByVal f As Object)
    f.lblOpV.Caption = CStr(f.sbOp.Value)
    f.lblTolV.Caption = CStr(f.sbTol.Value)
    f.lblSmV.Caption = CStr(f.sbSm.Value)
    f.lblMinV.Caption = CStr(f.sbMin.Value)
    f.lblDetV.Caption = CStr(f.sbDet.Value)
End Sub

Private Sub OVC_SaveSettings(ByVal f As Object)
    SaveSetting "OngVietCorel", "Contour", "Opacity", CStr(f.sbOp.Value)
    SaveSetting "OngVietCorel", "Contour", "TolBW", CStr(f.sbTol.Value)
    SaveSetting "OngVietCorel", "Contour", "Smooth", CStr(f.sbSm.Value)
    SaveSetting "OngVietCorel", "Contour", "MinSize", CStr(f.sbMin.Value)
    SaveSetting "OngVietCorel", "Contour", "Detail", CStr(f.sbDet.Value)
    SaveSetting "OngVietCorel", "Contour", "Bg", CStr(f.cboBg.ListIndex)
    SaveSetting "OngVietCorel", "Contour", "Corner", CStr(f.cboCn.ListIndex)
    SaveSetting "OngVietCorel", "Contour", "OffMM", CStr(f.txtOff.Value)
    SaveSetting "OngVietCorel", "Contour", "Holes", IIf(f.chkHoles.Value, "1", "0")
    SaveSetting "OngVietCorel", "Contour", "Mask", IIf(f.chkMask.Value, "1", "0")
End Sub

Private Function OVC_GetForm() As Object
    Dim i As Long
    For i = 0 To VBA.UserForms.Count - 1
        If StrComp(CStr(VBA.UserForms(i).Name), CT_FORM, vbTextCompare) = 0 Then
            Set OVC_GetForm = VBA.UserForms(i)
            Exit Function
        End If
    Next i
    Set OVC_GetForm = VBA.UserForms.Add(CT_FORM)
End Function

Private Function OVC_SelIsVector(ByVal sr As Object) As Boolean
    ' Vector = vung chon khong chua anh bitmap nao (ke ca trong nhom).
    Dim s As Object
    Dim hasBmp As Boolean
    Dim fs As Object
    On Error Resume Next
    For Each s In sr
        If s.Type = cdrBitmapShape Then
            hasBmp = True
        ElseIf s.Type = cdrGroupShape Then
            Set fs = Nothing
            Set fs = s.Shapes.FindShapes(, cdrBitmapShape)
            If Not fs Is Nothing Then
                If fs.Count > 0 Then hasBmp = True
            End If
        End If
    Next s
    OVC_SelIsVector = Not hasBmp
End Function

Public Sub OVC_Show()
    Dim doc As Object
    Dim f As Object
    On Error GoTo EH
    If Documents.Count = 0 Then
        OVC_Msg VN("Ch\u01b0a c\u00f3 t\u00e0i li\u1ec7u n\u00e0o \u0111ang m\u1edf."), vbExclamation
        Exit Sub
    End If
    Set doc = ActiveDocument
    If doc.SelectionRange.Count = 0 Then
        OVC_Msg VN("H\u00e3y ch\u1ecdn \u1ea3nh (ho\u1eb7c h\u00ecnh) c\u1ea7n t\u1ea1o vi\u1ec1n tr\u01b0\u1edbc."), vbExclamation
        Exit Sub
    End If
    g_Ready = False
    g_StepTxt = "getform"
    Set f = OVC_GetForm()
    If f Is Nothing Then Exit Sub
    g_IsVec = OVC_SelIsVector(doc.SelectionRange)
    On Error Resume Next
    If g_IsVec Then
        f.Caption = "Tao vien - VECTOR (contour truc tiep)"
    Else
        f.Caption = "Tao vien - ANH (tu chuyen den trang)"
    End If
    On Error GoTo EH
    g_StepTxt = "capture"
    If Not OVC_Capture(doc, CT_PREV_SIDE) Then
        OVC_Msg VN("Kh\u00f4ng l\u1ea5y \u0111\u01b0\u1ee3c \u1ea3nh t\u1eeb v\u00f9ng ch\u1ecdn. [") & g_StepTxt & "]", vbExclamation
        Exit Sub
    End If
    g_Busy = True
    If f.cboCn.ListIndex < 0 Then f.cboCn.ListIndex = 0
    If f.cboBg.ListIndex < 0 Then f.cboBg.ListIndex = 0
    g_Busy = False
    OVC_ResetView
    g_Ready = True
    g_StepTxt = "show"
    f.Show vbModeless
    g_StepTxt = "run"
    OVC_Run f
    Exit Sub
EH:
    OVC_Msg VN("Kh\u00f4ng m\u1edf \u0111\u01b0\u1ee3c form vi\u1ec1n (") & CT_FORM & "). " & Err.Number & ": " & Err.Description & " [" & g_StepTxt & "]" & vbCrLf & _
            VN("H\u00e3y ch\u1ea1y OVC_SetupUI tr\u01b0\u1edbc."), vbExclamation
End Sub

Public Sub OVC_OnChange(ByVal f As Object, ByVal kind As Long)
    If g_Busy Then Exit Sub
    OVC_Labels f
    If Not g_Ready Then Exit Sub
    If kind = 0 Then
        OVC_Render f, CLng(f.sbOp.Value)
    Else
        If f.chkAuto.Value Then OVC_Run f
    End If
End Sub

Public Sub OVC_Run(ByVal f As Object)
    Dim t0 As Double
    If Not g_Ready Then Exit Sub
    If g_InRun Then Exit Sub
    g_InRun = True
    On Error GoTo EH
    t0 = Timer
    OVC_Process CLng(f.sbTol.Value), CLng(f.sbSm.Value), CLng(f.sbMin.Value), CLng(f.sbDet.Value), CBool(f.chkHoles.Value), f.cboBg.ListIndex
    OVC_Render f, CLng(f.sbOp.Value)
    g_StatBase = VN("S\u1ed1 \u0111\u01b0\u1eddng vi\u1ec1n: ") & CStr(g_NL) & VN("  |  S\u1ed1 \u0111i\u1ec3m: ") & CStr(g_NP) & _
                        VN("  |  M\u00e0u n\u1ec1n RGB(") & g_BgR & "," & g_BgG & "," & g_BgB & ")  |  " & Format$(Timer - t0, "0.00") & " s"
    OVC_ShowStat f
    g_InRun = False
    Exit Sub
EH:
    g_InRun = False
    f.lblStat.Caption = "Loi: " & Err.Number & " " & Err.Description & " [" & g_StepTxt & "]"
End Sub

' ---------- 6. Ap dung: tao curve trong Corel ----------

Private Function OVC_VectorOutline(ByVal doc As Object, ByVal offMM As Double, ByVal cn As Long) As Object
    ' Vector: contour truc tiep tu duong vector (khong qua bitmap). Nhan ban vung chon, doi thanh curve,
    ' han (weld) thanh 1 hinh, roi tao Contour ra ngoai offMM (mm) neu > 0.
    Dim dup As Object
    Dim col As Collection
    Dim s As Object
    Dim t As Object
    Dim u As Object
    Dim i As Long
    Dim eff As Effect
    Dim ts As Shape
    Dim tr As ShapeRange
    Dim p As Object
    Dim res As Object

    g_StepTxt = "v dup"
    Set dup = doc.SelectionRange.Duplicate
    g_StepTxt = "v ungroup"
    On Error Resume Next
    Set u = dup.UngroupAll
    If Not u Is Nothing Then Set dup = u
    Err.Clear
    dup.ConvertToCurves
    Err.Clear
    On Error GoTo 0

    g_StepTxt = "v collect"
    Set col = New Collection
    For Each s In dup
        col.Add s
    Next s
    Set t = col(1)
    g_StepTxt = "v weld"
    If col.Count > 1 Then
        On Error Resume Next
        For i = 2 To col.Count
            Set u = Nothing
            Set u = col(i).Weld(t, False, False)
            If Not u Is Nothing Then Set t = u
        Next i
        If Err.Number <> 0 Then
            Err.Clear
            Set t = dup.Group
        End If
        On Error GoTo 0
    End If

    g_StepTxt = "v contour"
    If offMM > 0.0001 Then
        g_StepTxt = "v contour " & TypeName(t) & " " & CStr(t.Type) & " n=" & CStr(col.Count)
        Set ts = t
        Set eff = ts.CreateContour(cdrContourOutside, CDbl(offMM), CLng(1))
        On Error Resume Next
        Select Case cn
            Case 1: eff.Contour.CornerType = 0
            Case Else: eff.Contour.CornerType = 1
        End Select
        On Error GoTo 0
        g_StepTxt = "v separate"
        Set tr = eff.Separate
        Set res = Nothing
        For Each p In tr
            If p.StaticID <> t.StaticID Then Set res = p
        Next p
        If Not res Is Nothing Then
            t.Delete
            Set t = res
        End If
    End If
    Set OVC_VectorOutline = t
End Function

Public Sub OVC_Apply(ByVal f As Object)
    Dim doc As Object
    Dim c As Curve
    Dim sp As SubPath
    Dim shp As Object
    Dim k As Long
    Dim i As Long
    Dim i0 As Long
    Dim i1 As Long
    Dim offMM As Double
    Dim oldUnit As Long
    Dim cmdOpen As Boolean
    Dim stage As String
    Dim eff As Effect
    Dim ts As Shape
    Dim tr As ShapeRange
    Dim p As Object
    Dim res As Object
    Dim cn As Long
    Dim sx As Double
    Dim sy As Double
    Dim lyr As Object
    Dim nj As Long

    On Error GoTo EH
    Set doc = ActiveDocument
    If doc.SelectionRange.Count = 0 Then
        OVC_Msg VN("V\u00f9ng ch\u1ecdn \u0111\u00e3 b\u1ecb b\u1ecf. H\u00e3y ch\u1ecdn l\u1ea1i \u1ea3nh r\u1ed3i m\u1edf l\u1ea1i."), vbExclamation
        Exit Sub
    End If
    OVC_SaveSettings f
    offMM = Val(Replace$(CStr(f.txtOff.Value), ",", "."))
    If offMM < 0 Then offMM = 0
    cn = f.cboCn.ListIndex

    oldUnit = doc.Unit
    doc.Unit = cdrMillimeter
    doc.BeginCommandGroup VN("T\u1ea1o vi\u1ec1n \u1ea3nh")
    cmdOpen = True

    If g_IsVec Then
        stage = "vector"
        Set shp = OVC_VectorOutline(doc, offMM, cn)
        stage = "dinh dang"
        shp.Fill.ApplyNoFill
        shp.Outline.Width = 0.1
        shp.Outline.Color.RGBAssign 255, 0, 0
        shp.Name = "VIEN_ANH"
        doc.ClearSelection
        shp.CreateSelection
        doc.EndCommandGroup
        cmdOpen = False
        doc.Unit = oldUnit
        ActiveWindow.Refresh
        Unload f
        Exit Sub
    End If

    stage = "capture"
    If Not OVC_Capture(doc, CT_FINAL_SIDE) Then Err.Raise vbObjectError + 700, "OVC", VN("Kh\u00f4ng l\u1ea5y \u0111\u01b0\u1ee3c \u1ea3nh")
    stage = "process"
    OVC_Process CLng(f.sbTol.Value), CLng(f.sbSm.Value), CLng(f.sbMin.Value), CLng(f.sbDet.Value), CBool(f.chkHoles.Value), f.cboBg.ListIndex
    If g_NL = 0 Then
        doc.EndCommandGroup
        cmdOpen = False
        doc.Unit = oldUnit
        OVC_Msg VN("Kh\u00f4ng t\u00ecm th\u1ea5y vi\u1ec1n. Th\u1eed gi\u1ea3m Ng\u01b0\u1ee1ng t\u00e1ch n\u1ec1n ho\u1eb7c \u0111\u1ed5i M\u00e0u n\u1ec1n."), vbExclamation
        Exit Sub
    End If

    stage = "curve"
    sx = g_BW / g_W
    sy = g_BH / g_H
    Set c = Application.CreateCurve(doc)
    For k = 0 To g_NL - 1
        i0 = g_LS(k)
        i1 = g_LS(k + 1) - 1
        Set sp = c.CreateSubPath(g_BX + (g_PX(i0) + 0.5) * sx, g_BYTop - (g_PY(i0) + 0.5) * sy)
        For i = i0 To i1
            If i = i1 Then nj = i0 Else nj = i + 1
            sp.AppendCurveSegment2 g_BX + (g_PX(nj) + 0.5) * sx, g_BYTop - (g_PY(nj) + 0.5) * sy, _
                g_BX + (g_C1X(i) + 0.5) * sx, g_BYTop - (g_C1Y(i) + 0.5) * sy, _
                g_BX + (g_C2X(i) + 0.5) * sx, g_BYTop - (g_C2Y(i) + 0.5) * sy
        Next i
        sp.Closed = True
    Next k
    Set lyr = doc.ActiveLayer
    Set shp = lyr.CreateCurve(c)

    If offMM > 0.0001 Then
        stage = "contour"
        Set ts = shp
        Set eff = ts.CreateContour(cdrContourOutside, CDbl(offMM), CLng(1))
        stage = "corner"
        On Error Resume Next
        Select Case cn
            Case 1: eff.Contour.CornerType = 0
            Case Else: eff.Contour.CornerType = 1
        End Select
        On Error GoTo EH
        stage = "separate"
        Set tr = eff.Separate
        Set res = Nothing
        For Each p In tr
            If p.StaticID <> shp.StaticID Then Set res = p
        Next p
        If Not res Is Nothing Then
            shp.Delete
            Set shp = res
        End If
    End If

    stage = "dinh dang"
    shp.Fill.ApplyNoFill
    shp.Outline.Width = 0.1
    shp.Outline.Color.RGBAssign 255, 0, 0
    shp.Name = "VIEN_ANH"
    doc.ClearSelection
    shp.CreateSelection

    doc.EndCommandGroup
    cmdOpen = False
    doc.Unit = oldUnit
    ActiveWindow.Refresh
    Unload f
    Exit Sub

EH:
    Dim msg As String
    msg = "Loi " & Err.Number & ": " & Err.Description & " [" & stage & " / " & g_StepTxt & "]"
    On Error Resume Next
    If cmdOpen Then doc.EndCommandGroup
    doc.Unit = oldUnit
    OVC_Msg msg, vbCritical
End Sub

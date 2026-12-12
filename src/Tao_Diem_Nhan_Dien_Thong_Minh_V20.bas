Option Explicit

Private Const TEST_QR As String = "jd6596A9907d1"
Private Const QR_N As Long = 21
Private Const DIR_ARROW_SIZE_V20 As Double = 2
Private Const DIR_ARROW_GAP_V20 As Double = 1.5
' Doi hau to khi doi noi dung icon (Corel giu khoa file icon cu, khong ghi de duoc).
Private Const ICON_VER_V20 As String = "_v3"
Private Const FORM_NAME_V20 As String = "frmOVTool20"
Private Const FORM_NAME_OLD19_V20 As String = "frmOVTool19"
Private Const FORM_NAME_OLD18_V20 As String = "frmOVTool18"
Private Const FORM_NAME_OLD15_V20 As String = "frmOVTool15"
Private Const FORM_NAME_OLD17_V20 As String = "frmOVTool17"
Private Const FORM_NAME_OLD16_V20 As String = "frmOVTool16"
Private Const FORM_NAME_OLD14_V20 As String = "frmOVTool14"
Private Const FORM_NAME_OLD13_V20 As String = "frmOVTool13"
Private Const FORM_NAME_OLD12_V20 As String = "frmOVTool12"
Private Const FORM_NAME_OLD10_V20 As String = "frmOVTool10"
Private Const FORM_NAME_OLD11_V20 As String = "frmOVTool11"
Private Const FORM_NAME_OLD9_V20 As String = "frmOVTool9"
Private Const FORM_NAME_OLD4_V20 As String = "frmOVTool4"
Private Const FORM_NAME_OLD5_V20 As String = "frmOVTool5"
Private Const FORM_NAME_OLD6_V20 As String = "frmOVTool6"
Private Const FORM_NAME_OLD7_V20 As String = "frmOVTool7"
Private Const FORM_NAME_OLD8_V20 As String = "frmOVTool8"
Private Const FORM_NAME_OLD_V20 As String = "frmQR4MarksV20"
Private Const FORM_NAME_OLD2_V20 As String = "frmQR4V20Bar"
Private Const FORM_NAME_OLD3_V20 As String = "frmOVTool3"
Private Const BAR_NAME_V20 As String = "OngViet QR4Marks"
Private Const UI_H_BAR_V20 As Single = 168
Private Const UI_H_FULL_V20 As Single = 664
Private Const UI_H_PV_V20 As Single = 516
Private Const UI_TOP_BODY_V20 As Single = 122
Private Const UI_SCROLL_V20 As Single = 860
Private Const UI_W_BAR_V20 As Single = 520
Private Const UI_W_PV_V20 As Single = 1100
Private Const ORD_FEEDWIN_V20 As Long = 2000
Private Const ORD_BAND_V20 As Long = 5600
Private Const PV_W As Long = 720
Private Const PV_H As Long = 400
Private Const PV_STRIDE As Long = 2160

' --- V20.10: trang thai xem truoc / thu tu cat ---
Private g_PvRaw As String
Private g_PvNConv As Long
Private g_PvHave As Boolean
Private g_PvOpen As Boolean
Private g_OrdSync As Boolean
Private g_PvPlaying As Boolean
Private g_PvHi As Boolean
Private g_PvPtX() As Long
Private g_PvPtY() As Long
Private g_PvPcS() As Long
Private g_PvPcE() As Long
Private g_PvPcStr() As Long
Private g_PvBnd() As Long
Private g_PvNPc As Long
Private g_PvNPt As Long
Private g_PvNStr As Long
Private g_PvLen As Long
Private g_PvHgt As Long
Private g_PvShown As Long
Private g_PvBuf() As Byte
Private g_PvBufOk As Boolean
Private g_PvScale As Double
Private g_PvVX As Double
Private g_PvVY As Double
Private g_PvDragX As Single
Private g_PvDragY As Single
Private Const SETTINGS_APP_V20 As String = "OngVietCorel"
Private Const SETTINGS_SECTION_V20 As String = "QR4MarksV11"

' ===== MA VACH MAY CAT DECAL (SWPBarCode / SignWorkPro) =====
' Sao y quy tac cua macro SWPAddBarCode.gms (SignWorkPro):
' - Industrial 2 of 5, dung 4 chu so (0001..9999), khong co so kiem tra.
' - Dau ma 110, cuoi ma 101, moi chu so 5 vach (2 rong + 3 hep).
' - Vach hep 0.6 mm, vach rong 1.8 mm, khoang trang co dinh 1.32 mm, cao 8 mm.
' - Cach mep trai mark 22 mm, nam ngay tren mep tren mark (mark T1: ha 2.5 mm).
' - Ten doi tuong: "SWPBarCode" & Str$(so) -> SWPcut.gms doc so tu ten nay.
Private Const BC_NARROW_V20 As Double = 0.6
Private Const BC_WIDE_V20 As Double = 1.8
Private Const BC_SPACE_V20 As Double = 1.32
Private Const BC_HEIGHT_V20 As Double = 8
Private Const BC_START_OFFSET_V20 As Double = 22
Private Const BC_T1_DROP_V20 As Double = 2.5
Private Const BC_TEXT_GAP_V20 As Double = 5
Private Const BC_DIGIT_PITCH_V20 As Double = 3
Private Const BC_TEXT_SIZE_V20 As Double = 15
Private Const BC_MIN_LEN_V20 As Double = 128

' ============================================================
' V11
' - QR mac dinh 16 mm.
' - Tu luu tat ca thong so bang SaveSetting/GetSetting.
' - Dong Corel/mo lai van giu thong so lan truoc.
' - Co macro QR4Marks_ResetSettings_V20 de khoi phuc mac dinh.
'
' V20
' - Them tao ma vach may cat decal theo SWPBarCode (SignWorkPro).
' - Ma vach bam theo SWPMark neu co trong vung chon, neu khong
'   thi bam theo khung doi tuong dang chon.
' - Ma vach (cung nhu QR) KHONG duoc xuat kem PLT.
' ============================================================


Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr

Private Function VN(ByVal t As String) As String
    ' Giai ma \uXXXX thanh ky tu Unicode (giu file nguon thuan ASCII, hien thi tieng Viet co dau).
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

Private Function QR4Marks_Msg_V20(ByVal prompt As String, Optional ByVal style As Long = 0, Optional ByVal title As String = "") As Long
    ' Thay MsgBox: dung MessageBoxW de hien dung tieng Viet co dau (MsgBox cua VBA chi ho tro ANSI).
    If Len(title) = 0 Then title = "CorelDRAW"
    QR4Marks_Msg_V20 = MessageBoxW(GetForegroundWindow(), StrPtr(prompt), StrPtr(title), style Or &H10000)
End Function


Public Function QR4Marks_FormTitle_V20() As String
    ' Thanh tieu de form la ANSI nen dung chuoi khong dau.
    QR4Marks_FormTitle_V20 = "Tao diem nhan dien thong minh V20.16 - Hotline: 039 2828 211"
End Function

Public Sub QR4Marks_FixTitle_V20()
    ' Thanh tieu de cua form VBA chi hien ANSI (SetWindowTextW van ra dau ?), nen giu tieu de khong dau.
End Sub


Public Sub QR4Marks_SetupUI_V20()

    Dim vbeObj As Object
    Dim prj As Object
    Dim comp As Object
    Dim c As Object
    Dim des As Object
    Dim ctl As Object
    Dim formCode As String
    Dim stage As String
    Dim found As Boolean
    Dim errNo As Long
    Dim errTxt As String
    Dim i As Long

    ' Form dang mo (modeless) lam VBE khong cho them/doi ten form -> dong het truoc.
    On Error Resume Next
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        Unload VBA.UserForms(i)
    Next i
    On Error GoTo EH

    stage = "Lay Application.VBE"
    Set vbeObj = Application.VBE

    ' V20: tao form vao DUNG project dang chua module nay (vd file .gms rieng),
    ' khong phu thuoc project dang duoc chon trong VBA Editor.
    stage = "Tim project chua module V20"
    Set prj = QR4Marks_FindOwnProject_V20(vbeObj)

    If prj Is Nothing Then
        stage = "Lay ActiveVBProject"
        Set prj = vbeObj.ActiveVBProject
    End If

    ' Neu form V9 da ton tai thi KHONG xoa, chi mo lai.
    stage = "Kiem tra form V9 da ton tai"
    found = False

    For Each c In prj.VBComponents
        If StrComp(CStr(c.Name), FORM_NAME_V20, vbTextCompare) = 0 Then
            found = True
            Exit For
        End If
    Next c

    If found Then
        QR4Marks_Show_V20
        Exit Sub
    End If

    stage = "Tao UserForm moi"
    Set comp = prj.VBComponents.Add(3)

    stage = "Dat ten form V9"
    On Error Resume Next
    comp.Name = FORM_NAME_V20
    If StrComp(CStr(comp.Name), FORM_NAME_V20, vbTextCompare) <> 0 Then
        Err.Clear
        comp.Properties("Name") = FORM_NAME_V20
    End If
    If StrComp(CStr(comp.Name), FORM_NAME_V20, vbTextCompare) <> 0 Then
        Err.Clear
        vbeObj.MainWindow.Visible = True
        comp.Name = FORM_NAME_V20
    End If
    If StrComp(CStr(comp.Name), FORM_NAME_V20, vbTextCompare) <> 0 Then
        errNo = Err.Number
        errTxt = Err.Description
        prj.VBComponents.Remove comp
        On Error GoTo EH
        Err.Raise 75, "SetupUI", "Khong doi duoc ten form (" & CStr(errNo) & ": " & errTxt & ")"
    End If
    On Error GoTo EH

    stage = "Dat Caption/kich thuoc form"
    comp.Properties("Caption") = QR4Marks_FormTitle_V20()
    comp.Properties("Width") = UI_W_BAR_V20
    comp.Properties("Height") = UI_H_FULL_V20

    stage = "Lay Designer"
    Set des = comp.Designer

    ' ===== THANH CONG CU (luon hien) =====
    stage = "Tao thanh cong cu"
    Set ctl = AddLabelV20(des, "lblCode", "Ma:", 14, 13, 24, 18)
    Set ctl = AddTextV20(des, "txtCode", TEST_QR, 40, 10, 150, 21)
    Set ctl = AddLabelV20(des, "lblBCValue", "So:", 200, 13, 20, 18)
    Set ctl = AddTextV20(des, "txtBCValue", "0001", 222, 10, 46, 21)
    ctl.MaxLength = 4
    ctl.ControlTipText = VN("S\u1ed1 m\u00e3 v\u1ea1ch 0001-9999")
    Set ctl = AddButtonV20(des, "cmdBCRandom", VN("Ng\u1eabu nhi\u00ean"), 274, 9, 80, 23)
    Set ctl = AddLabelV20(des, "lblPassN", "Pass:", 366, 13, 30, 18)
    Set ctl = AddTextV20(des, "txtPassN", "10", 398, 10, 40, 21)
    ctl.MaxLength = 3
    ctl.ControlTipText = VN("S\u1ed1 \u0111o\u1ea1n (pass) chia \u0111i\u1ec3m \u0111\u1ecbnh v\u1ecb d\u1ecdc 2 c\u1ea1nh tr\u00e1i/ph\u1ea3i")

    Set ctl = AddIconButtonV20(des, "cmdCreate", ChrW(&H2714) & vbCr & VN("T\u1ea0O"), 14, 42, VN("T\u1ea1o theo c\u00e1c m\u1ee5c \u0111\u00e3 t\u00edch trong C\u00e0i \u0111\u1eb7t (Enter)"))
    ctl.Default = True
    Set ctl = AddIconButtonV20(des, "cmdQuickQR", ChrW(&H25A6) & vbCr & "QR", 62, 42, VN("Ch\u1ec9 t\u1ea1o QR vector"))
    Set ctl = AddIconButtonV20(des, "cmdQuickMark", ChrW(&H25CF) & vbCr & "Mark", 110, 42, VN("Ch\u1ec9 t\u1ea1o 4 \u0111i\u1ec3m nh\u1eadn di\u1ec7n tr\u00f2n"))
    Set ctl = AddIconButtonV20(des, "cmdQuickBC", ChrW(&H2503) & ChrW(&H2502) & ChrW(&H2503) & vbCr & VN("M\u00e3 v\u1ea1ch"), 158, 42, VN("Ch\u1ec9 t\u1ea1o m\u00e3 v\u1ea1ch m\u00e1y c\u1eaft decal (SWPBarCode)"))
    Set ctl = AddIconButtonV20(des, "cmdExport", ChrW(&H21E9) & vbCr & "PLT", 206, 42, VN("Xu\u1ea5t PLT (t\u00ean file = m\u00e3 QR)"))
    Set ctl = AddIconButtonV20(des, "cmdSettings", ChrW(&H2699) & vbCr & VN("C\u00e0i \u0111\u1eb7t"), 254, 42, VN("M\u1edf / \u0111\u00f3ng b\u1ea3ng c\u00e0i \u0111\u1eb7t chi ti\u1ebft"))
    Set ctl = AddIconButtonV20(des, "cmdClose", ChrW(&H2715) & vbCr & VN("\u0110\u00f3ng"), 302, 42, VN("\u0110\u00f3ng (Esc)"))
    ctl.Cancel = True
    Set ctl = AddIconButtonV20(des, "cmdStitch", ChrW(&H2506) & vbCr & VN("\u0110\u01b0\u1eddng may"), 350, 42, VN("\u0110\u1ed5i vector \u0111ang ch\u1ecdn th\u00e0nh \u0111\u01b0\u1eddng may n\u00e9t \u0111\u1ee9t (n\u00e9t li\u1ec1n / h\u1edf theo mm)"))

    Set ctl = AddIconButtonV20(des, "cmdPass", ChrW(&H22EE) & vbCr & VN("Chia pass"), 398, 42, VN("Chia \u0111i\u1ec3m \u0111\u1ecbnh v\u1ecb: th\u00eam c\u1eb7p ch\u1ea5m + s\u1ed1 pass d\u1ecdc 2 c\u1ea1nh (ch\u1ecdn c\u1ea3 c\u1ee5m c\u00f3 4 mark)"))

    Set ctl = AddIconButtonV20(des, "cmdContour", ChrW(&H25EF) & vbCr & VN("Vi\u1ec1n \u1ea3nh"), 446, 42, VN("T\u1ea1o vector vi\u1ec1n t\u1eeb \u1ea3nh bitmap \u0111ang ch\u1ecdn (Trace / Smoothing / Min Size / c\u00e1ch m\u00e9p mm)"))

    AddLineV20 des, "linBar", 14, 94, 472

    ' ===== QR =====
    stage = VN("T\u1ea1o QR")
    Set ctl = AddTitleV20(des, "lblQRTitle", "QR VECTOR", 14, 102, 150, 16)
    AddLineV20 des, "linQR", 14, 120, 340

    Set ctl = AddCheckV20(des, "chkQR", VN("T\u1ea1o QR"), 14, 128, 70, 18, True)
    Set ctl = AddLabelV20(des, "lblQRSize", VN("K\u00edch th\u01b0\u1edbc:"), 96, 130, 30, 18)
    Set ctl = AddTextV20(des, "txtQRSize", "16", 128, 127, 34, 21)
    Set ctl = AddLabelV20(des, "lblQRSizeMM", "mm", 166, 130, 24, 18)

    stage = "Tao option vi tri QR"
    Set ctl = AddLabelV20(des, "lblQRPos", VN("V\u1ecb tr\u00ed:"), 14, 156, 38, 18)
    Set ctl = AddOptionV20(des, "optCenter", VN("Gi\u1eefa"), 54, 154, 80, 18, True)
    Set ctl = AddOptionV20(des, "optTL", VN("Tr\u00ean tr\u00e1i"), 138, 154, 80, 18, False)
    Set ctl = AddOptionV20(des, "optTR", VN("Tr\u00ean ph\u1ea3i"), 222, 154, 80, 18, False)
    Set ctl = AddOptionV20(des, "optBL", VN("D\u01b0\u1edbi tr\u00e1i"), 54, 176, 80, 18, False)
    Set ctl = AddOptionV20(des, "optBR", VN("D\u01b0\u1edbi ph\u1ea3i"), 138, 176, 80, 18, False)
    Set ctl = AddOptionV20(des, "optCustom", VN("T\u00f9y ch\u1ec9nh"), 222, 176, 80, 18, False)

    stage = "Tao QR X Y"
    Set ctl = AddLabelV20(des, "lblQX", "X:", 54, 200, 14, 18)
    Set ctl = AddTextV20(des, "txtQROffX", "5", 68, 197, 40, 21)
    Set ctl = AddLabelV20(des, "lblQY", "Y:", 122, 200, 14, 18)
    Set ctl = AddTextV20(des, "txtQROffY", "5", 136, 197, 40, 21)
    Set ctl = AddHintV20(des, "lblQRNote1", VN("mm t\u1eeb m\u00e9p \u0111\u1ed1i t\u01b0\u1ee3ng (T\u00f9y ch\u1ec9nh: X t\u1eeb tr\u00e1i, Y t\u1eeb d\u01b0\u1edbi)"), 54, 220, 300, 14)

    ' ===== MARK =====
    stage = "Tao MARK"
    Set ctl = AddTitleV20(des, "lblMarkTitle", VN("4 \u0110I\u1ec2M NH\u1eacN DI\u1ec6N TR\u00d2N"), 14, 244, 190, 16)
    AddLineV20 des, "linMark", 14, 262, 340

    Set ctl = AddCheckV20(des, "chkMarks", VN("T\u1ea1o mark"), 14, 270, 76, 18, True)
    Set ctl = AddLabelV20(des, "lblDia", VN("\u0110K:"), 96, 272, 22, 18)
    Set ctl = AddTextV20(des, "txtMarkDia", "5", 120, 269, 34, 21)
    Set ctl = AddLabelV20(des, "lblDiaMM", "mm", 158, 272, 24, 18)

    stage = "Tao checkbox 4 goc"
    Set ctl = AddLabelV20(des, "lblCorner", VN("G\u00f3c:"), 14, 298, 28, 18)
    Set ctl = AddCheckV20(des, "chkTL", VN("Tr\u00ean tr\u00e1i"), 44, 296, 76, 18, True)
    Set ctl = AddCheckV20(des, "chkTR", VN("Tr\u00ean ph\u1ea3i"), 122, 296, 76, 18, True)
    Set ctl = AddCheckV20(des, "chkBL", VN("D\u01b0\u1edbi tr\u00e1i"), 200, 296, 76, 18, True)
    Set ctl = AddCheckV20(des, "chkBR", VN("D\u01b0\u1edbi ph\u1ea3i"), 278, 296, 76, 18, True)

    stage = "Tao mark offset"
    Set ctl = AddLabelV20(des, "lblOff", VN("C\u00e1ch m\u00e9p:"), 14, 324, 56, 18)
    Set ctl = AddLabelV20(des, "lblOX", "X", 74, 324, 10, 18)
    Set ctl = AddTextV20(des, "txtMarkOffX", "5", 86, 321, 34, 21)
    Set ctl = AddLabelV20(des, "lblOXMM", "mm", 123, 324, 22, 18)
    Set ctl = AddLabelV20(des, "lblOY", "Y", 156, 324, 10, 18)
    Set ctl = AddTextV20(des, "txtMarkOffY", "5", 168, 321, 34, 21)
    Set ctl = AddLabelV20(des, "lblOYMM", "mm", 205, 324, 22, 18)

    stage = "Tao checkbox group"
    Set ctl = AddCheckV20(des, "chkGroupMarks", VN("Nh\u00f3m 4 mark"), 14, 348, 100, 18, True)
    Set ctl = AddCheckV20(des, "chkGroupAll", VN("Nh\u00f3m QR + mark"), 130, 348, 120, 18, False)
    Set ctl = AddHintV20(des, "lblMarkNote1", VN("C\u00e1ch m\u00e9p: t\u1eeb m\u00e9p \u0111\u1ed1i t\u01b0\u1ee3ng t\u1edbi m\u00e9p mark (mark n\u1eb1m trong khung)"), 14, 370, 340, 14)

    ' ===== MA VACH MAY CAT DECAL (SWPBarCode) =====
    stage = "Tao MA VACH"
    Set ctl = AddTitleV20(des, "lblBCTitle", VN("M\u00c3 V\u1ea0CH M\u00c1Y C\u1eaeT DECAL (SWPBarCode)"), 14, 394, 260, 16)
    AddLineV20 des, "linBC", 14, 412, 340

    Set ctl = AddCheckV20(des, "chkBarcode", VN("T\u1ea1o m\u00e3 v\u1ea1ch"), 14, 420, 88, 18, False)
    Set ctl = AddCheckV20(des, "chkBCAutoInc", VN("T\u1ef1 t\u0103ng s\u1ed1"), 120, 420, 90, 18, True)

    stage = "Tao huong ma vach"
    ' GroupName rieng de khong anh huong nhom option vi tri QR.
    Set ctl = AddLabelV20(des, "lblBCDir", VN("H\u01b0\u1edbng:"), 14, 446, 40, 18)
    Set ctl = AddOptionV20(des, "optBCH", VN("Ngang"), 56, 444, 64, 18, False)
    ctl.GroupName = "grpBCDir"
    ctl.Value = True
    Set ctl = AddOptionV20(des, "optBCV", VN("D\u1ecdc"), 124, 444, 56, 18, False)
    ctl.GroupName = "grpBCDir"
    Set ctl = AddHintV20(des, "lblBCNote1", VN("S\u1ed1 0001-9999. B\u00e1m theo SWPMark; n\u1ebfu kh\u00f4ng c\u00f3: c\u00e1ch m\u00e9p tr\u00e1i 22 mm"), 14, 466, 340, 14)

    ' ===== DUONG DAN PLT =====
    stage = "Tao duong dan PLT"
    Set ctl = AddTitleV20(des, "lblPLTTitle", VN("XU\u1ea4T PLT"), 14, 490, 100, 16)
    AddLineV20 des, "linPLT", 14, 508, 340
    Set ctl = AddLabelV20(des, "lblPLTPath", VN("Th\u01b0 m\u1ee5c:"), 14, 519, 50, 18)
    Set ctl = AddTextV20(des, "txtPLTPath", "", 66, 516, 238, 21)
    Set ctl = AddButtonV20(des, "cmdBrowsePLT", "...", 310, 515, 44, 23)
    Set ctl = AddCheckV20(des, "chkNative", VN("PLT m\u00e1y c\u1eaft decal (SignWorkPro)"), 14, 544, 200, 18, True)
    Set ctl = AddCheckV20(des, "chkPltBC", VN("Ghi s\u1ed1 m\u00e3 v\u1ea1ch"), 220, 544, 134, 18, False)
    Set ctl = AddCheckV20(des, "chkNoArrow", VN("B\u1ecf m\u0169i t\u00ean \u0111\u1ecbnh v\u1ecb (m\u00e1y kh\u00f4ng c\u1eaft)"), 14, 566, 240, 18, True)


    Set ctl = AddCheckV20(des, "chkCopies", VN("Nh\u00e2n b\u1ea3n:"), 14, 590, 76, 18, False)
    ctl.ControlTipText = VN("Nh\u00e2n b\u1ea3n job khi c\u1eaft (ch\u1ec9 \u00e1p d\u1ee5ng khi chia pass / b\u0103ng t\u1ea3i)")
    Set ctl = AddTextV20(des, "txtCopyN", "2", 92, 587, 34, 21)
    ctl.MaxLength = 3
    Set ctl = AddLabelV20(des, "lblCopyN", VN("b\u1ea3n, c\u00e1ch"), 130, 590, 54, 18)
    Set ctl = AddTextV20(des, "txtCopyGap", "10", 188, 587, 34, 21)
    Set ctl = AddLabelV20(des, "lblCopyGap", VN("mm (khi chia pass)"), 226, 590, 120, 18)

    ' ===== THU TU CAT + XEM TRUOC (V20.10) =====
    stage = "Tao THU TU CAT"
    Set ctl = AddLabelV20(des, "lblOrd", VN("Th\u1ee9 t\u1ef1 c\u1eaft:"), 14, 617, 58, 18)
    Set ctl = AddComboV20(des, "cboOrder", 74, 614, 108, 21)
    ctl.ControlTipText = VN("None = gi\u1eef th\u1ee9 t\u1ef1 c\u1ee7a Corel; Reduce Feed = \u00edt ch\u1ea1y b\u0103ng t\u1ea3i; Reduce Travel = \u00edt di chuy\u1ec3n kh\u00f4ng c\u1eaft; Strip Mode = c\u1eaft xong t\u1eebng d\u1ea3i")
    Set ctl = AddCheckV20(des, "chkOrdIn", VN("Trong tr\u01b0\u1edbc"), 188, 616, 92, 18, False)
    ctl.ControlTipText = VN("C\u1eaft c\u00e1c \u0111\u01b0\u1eddng n\u1eb1m b\u00ean trong (l\u1ed7 ch\u1eef, h\u00ecnh l\u1ed3ng) tr\u01b0\u1edbc khi c\u1eaft \u0111\u01b0\u1eddng bao ngo\u00e0i")
    Set ctl = AddButtonV20(des, "cmdPreview", VN("Xem tr\u01b0\u1edbc"), 284, 613, 70, 23)
    ctl.ControlTipText = VN("Xem tr\u01b0\u1edbc h\u00ecnh c\u1eaft + ch\u1ea1y th\u1eed th\u1ee9 t\u1ef1 c\u1eaft")
    Set ctl = AddHintV20(des, "lblOrdNote", VN("\u00c1p d\u1ee5ng khi xu\u1ea5t PLT m\u00e1y c\u1eaft decal (kh\u00f4ng \u00e1p d\u1ee5ng PLT th\u00f4 c\u1ee7a Corel)"), 14, 640, 340, 14)

    ' ===== DUONG MAY NET DUT =====
    stage = "Tao DUONG MAY"
    Set ctl = AddTitleV20(des, "lblStTitle", VN("\u0110\u01af\u1edcNG MAY N\u00c9T \u0110\u1ee8T (ch\u1ecdn vector -> b\u1ea5m n\u00fat \u0110\u01b0\u1eddng may)"), 14, 660, 340, 16)
    AddLineV20 des, "linSt", 14, 678, 340
    Set ctl = AddLabelV20(des, "lblStDash", VN("N\u00e9t li\u1ec1n:"), 14, 689, 50, 18)
    Set ctl = AddTextV20(des, "txtStDash", "3", 66, 686, 34, 21)
    Set ctl = AddLabelV20(des, "lblStDashMM", "mm", 103, 689, 22, 18)
    Set ctl = AddLabelV20(des, "lblStGap", VN("N\u00e9t \u0111\u1ee9t (h\u1edf):"), 136, 689, 70, 18)
    Set ctl = AddTextV20(des, "txtStGap", "2", 208, 686, 34, 21)
    Set ctl = AddLabelV20(des, "lblStGapMM", "mm", 245, 689, 22, 18)
    Set ctl = AddCheckV20(des, "chkStKeep", VN("Gi\u1eef \u0111\u01b0\u1eddng g\u1ed1c"), 14, 712, 120, 18, False)
    Set ctl = AddCheckV20(des, "chkStEven", VN("Chia \u0111\u1ec1u (kh\u00f4ng c\u1ee5t n\u00e9t cu\u1ed1i)"), 140, 712, 190, 18, True)

    ' ===== CHIA PASS =====
    stage = "Tao CHIA PASS"
    Set ctl = AddTitleV20(des, "lblPassTitle", VN("CHIA PASS (\u0111i\u1ec3m \u0111\u1ecbnh v\u1ecb) - ch\u1ecdn c\u00e1ch chia"), 14, 742, 340, 16)
    AddLineV20 des, "linPass", 14, 760, 340
    Set ctl = AddOptionV20(des, "optPassCnt", VN("Chia theo s\u1ed1 l\u01b0\u1ee3ng:"), 14, 770, 108, 18, True)
    ctl.GroupName = "grpPassMode"
    Set ctl = AddTextV20(des, "txtPassCnt", "10", 126, 767, 40, 21)
    Set ctl = AddLabelV20(des, "lblPassCntu", VN("pass (c\u00f9ng \u00f4 Pass tr\u00ean c\u00f9ng)"), 170, 770, 190, 18)
    Set ctl = AddOptionV20(des, "optPassMM", VN("Chia theo mm:"), 14, 794, 90, 18, False)
    ctl.GroupName = "grpPassMode"
    Set ctl = AddTextV20(des, "txtPassMM", "1000", 108, 791, 50, 21)
    Set ctl = AddLabelV20(des, "lblPassMMu", VN("mm / pass (\u0111o\u1ea1n cu\u1ed1i = ph\u1ea7n c\u00f2n l\u1ea1i)"), 162, 794, 200, 18)

    ' ===== XEM TRUOC (panel ben phai, chi hien khi bam Xem truoc) =====
    stage = "Tao XEM TRUOC"
    Set ctl = AddTitleV20(des, "lblPvTitle", VN("XEM TR\u01af\u1edaC"), 14, 104, 80, 16)
    Set ctl = AddLabelV20(des, "lblOrd2", VN("Ch\u1ebf \u0111\u1ed9 c\u1eaft:"), 140, 106, 62, 16)
    Set ctl = AddComboV20(des, "cboOrder2", 204, 102, 118, 21)
    ctl.ControlTipText = VN("None = gi\u1eef th\u1ee9 t\u1ef1 c\u1ee7a Corel; Reduce Feed = \u00edt ch\u1ea1y b\u0103ng t\u1ea3i; Reduce Travel = \u00edt di chuy\u1ec3n kh\u00f4ng c\u1eaft; Strip Mode = c\u1eaft xong t\u1eebng d\u1ea3i")
    Set ctl = AddCheckV20(des, "chkOrdIn2", VN("Trong tr\u01b0\u1edbc"), 336, 104, 110, 18, False)
    ctl.ControlTipText = VN("C\u1eaft c\u00e1c \u0111\u01b0\u1eddng n\u1eb1m b\u00ean trong (l\u1ed7 ch\u1eef, h\u00ecnh l\u1ed3ng) tr\u01b0\u1edbc khi c\u1eaft \u0111\u01b0\u1eddng bao ngo\u00e0i")
    Set ctl = AddHintV20(des, "lblPvHint", VN("K\u00e9o chu\u1ed9t \u0111\u1ec3 di chuy\u1ec3n, +/- ph\u00f3ng to. N\u00e9t cam = di chuy\u1ec3n kh\u00f4ng c\u1eaft, n\u00e9t \u0111\u1ecf = \u0111ang c\u1eaft"), 14, 126, 436, 14)
    Set ctl = des.Controls.Add("Forms.Image.1", "imgPrev", True)
    ctl.Left = 14: ctl.Top = 144: ctl.Width = 400: ctl.Height = 222
    ctl.BorderStyle = 1
    ctl.BackColor = &HFFFFFF
    ctl.PictureSizeMode = 3
    ctl.PictureAlignment = 2
    Set ctl = AddButtonV20(des, "cmdPvIn", "+", 422, 144, 28, 28)
    ctl.ControlTipText = VN("Ph\u00f3ng to")
    Set ctl = AddButtonV20(des, "cmdPvOut", "-", 422, 176, 28, 28)
    ctl.ControlTipText = VN("Thu nh\u1ecf")
    Set ctl = AddButtonV20(des, "cmdPvFit", "[ ]", 422, 208, 28, 28)
    ctl.ControlTipText = VN("V\u1eeba khung")
    Set ctl = AddButtonV20(des, "cmdPvRefresh", VN("C\u1eadp nh\u1eadt"), 14, 374, 70, 24)
    ctl.ControlTipText = VN("\u0110\u1ecdc l\u1ea1i v\u00f9ng ch\u1ecdn \u0111ang ch\u1ecdn trong Corel")
    Set ctl = AddButtonV20(des, "cmdPvPlay", VN("Ch\u1ea1y th\u1eed"), 88, 374, 70, 24)
    Set ctl = AddButtonV20(des, "cmdPvNext", VN("B\u01b0\u1edbc ti\u1ebfp"), 162, 374, 70, 24)
    Set ctl = AddLabelV20(des, "lblPvSpd", VN("T\u1ed1c \u0111\u1ed9:"), 244, 378, 40, 18)
    Set ctl = AddComboV20(des, "cboPvSpd", 286, 375, 56, 21)
    Set ctl = AddCheckV20(des, "chkPvTravel", VN("Hi\u1ec7n \u0111\u01b0\u1eddng di chuy\u1ec3n"), 14, 404, 150, 18, True)
    Set ctl = AddButtonV20(des, "cmdPvClose", VN("\u0110\u00f3ng"), 380, 374, 70, 24)
    Set ctl = AddLabelV20(des, "lblPvStep", "", 200, 405, 120, 16)
    Set ctl = AddLabelV20(des, "lblPvStat", "", 14, 426, 436, 34)

    ' ===== CODE FORM =====
    ' V20.15: them hang "May:" ngay duoi o Ma -> doi toan bo dieu khien ben duoi xuong 24 px
    stage = "Doi bo cuc xuong 24px"
    Dim ci As Long
    For ci = 0 To des.Controls.Count - 1
        If des.Controls(ci).Top >= 30 Then des.Controls(ci).Top = des.Controls(ci).Top + 24
    Next ci

    stage = "Tao hang chon may"
    Set ctl = AddLabelV20(des, "lblMachine", VN("M\u00e1y:"), 14, 38, 30, 18)
    Set ctl = AddOptionV20(des, "optSign", "SignWorkPro", 46, 36, 96, 18, True)
    ctl.GroupName = "grpMachine"
    ctl.ControlTipText = VN("Xu\u1ea5t PLT cho m\u00e1y c\u1eaft decal SignWorkPro")
    Set ctl = AddOptionV20(des, "optMyCut", "MyCut", 150, 36, 70, 18, False)
    ctl.GroupName = "grpMachine"
    ctl.ControlTipText = VN("Xu\u1ea5t PLT cho m\u00e1y MyCut: c\u00f3 mark = c\u1eaft b\u1ebf (CCD qu\u00e9t mark, chia pass \u0111\u01b0\u1ee3c), kh\u00f4ng mark = c\u1eaft th\u01b0\u1eddng")
    ctl.Value = False
    Set ctl = AddHintV20(des, "lblMachineNote", VN("MyCut: c\u00f3 mark = c\u1eaft b\u1ebf, kh\u00f4ng mark = c\u1eaft th\u01b0\u1eddng"), 230, 39, 256, 14)

    stage = "Tao code UserForm"

    formCode = "Option Explicit" & vbCrLf
    formCode = formCode & "Private Sub UserForm_Initialize()" & vbCrLf
    formCode = formCode & "  Me.Caption = QR4Marks_FormTitle_V20()" & vbCrLf
    formCode = formCode & "  Me.Font.Name = ""Segoe UI""" & vbCrLf
    formCode = formCode & "  QR4Marks_PvReset_V20" & vbCrLf
    formCode = formCode & "  QR4Marks_LoadSettings_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_SetSettingsOpen_V20 Me, False" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub UserForm_Activate()" & vbCrLf
    formCode = formCode & "  QR4Marks_FixTitle_V20" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub txtPassN_Change()" & vbCrLf
    formCode = formCode & "  On Error Resume Next" & vbCrLf
    formCode = formCode & "  If CStr(Me.txtPassCnt.Value) <> CStr(Me.txtPassN.Value) Then Me.txtPassCnt.Value = Me.txtPassN.Value" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub txtPassCnt_Change()" & vbCrLf
    formCode = formCode & "  On Error Resume Next" & vbCrLf
    formCode = formCode & "  If CStr(Me.txtPassN.Value) <> CStr(Me.txtPassCnt.Value) Then Me.txtPassN.Value = Me.txtPassCnt.Value" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdCreate_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_CreateFromForm_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdSettings_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_SetSettingsOpen_V20 Me, (Me.Tag <> ""1"")" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdQuickQR_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_QuickRun_V20 Me, 1" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdQuickMark_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_QuickRun_V20 Me, 2" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdQuickBC_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_QuickRun_V20 Me, 3" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdStitch_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_Stitch_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdPass_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_MultiMark_V20" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdContour_Click()" & vbCrLf
    formCode = formCode & "  ModContour.OVC_Show" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdBCRandom_Click()" & vbCrLf
    formCode = formCode & "  Me.txtBCValue.Value = QR4Marks_RandomBarcode_V20()" & vbCrLf
    formCode = formCode & "  Me.txtCode.Value = QR4Marks_RandomCode_V20()" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub txtBCValue_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)" & vbCrLf
    formCode = formCode & "  If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdExport_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_ExportPLT_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdBrowsePLT_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_BrowsePLTFolder_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub cmdPreview_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "  QR4Marks_PvOpen_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdPvRefresh_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvRefresh_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdPvIn_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvZoom_V20 Me, 1" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdPvOut_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvZoom_V20 Me, -1" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdPvFit_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvZoom_V20 Me, 0" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdPvPlay_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvPlay_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdPvNext_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvNext_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdPvClose_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvStop_V20" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "  Unload Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cboOrder_Change()" & vbCrLf
    formCode = formCode & "  QR4Marks_OrdSync_V20 Me, 0" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub chkOrdIn_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_OrdSync_V20 Me, 0" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cboOrder2_Change()" & vbCrLf
    formCode = formCode & "  QR4Marks_OrdSync_V20 Me, 1" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub chkOrdIn2_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_OrdSync_V20 Me, 1" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub chkPvTravel_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvZoom_V20 Me, 9" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub imgPrev_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)" & vbCrLf
    formCode = formCode & "  If Button = 1 Then QR4Marks_PvMouse_V20 Me, 0, X, Y" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub imgPrev_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)" & vbCrLf
    formCode = formCode & "  If Button = 1 Then QR4Marks_PvMouse_V20 Me, 1, X, Y" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf
    formCode = formCode & "Private Sub cmdClose_Click()" & vbCrLf
    formCode = formCode & "  QR4Marks_PvStop_V20" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "  Unload Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    formCode = formCode & "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf
    formCode = formCode & "  QR4Marks_PvStop_V20" & vbCrLf
    formCode = formCode & "  QR4Marks_SaveSettings_V20 Me" & vbCrLf
    formCode = formCode & "End Sub" & vbCrLf

    comp.CodeModule.AddFromString formCode

    stage = "Mo form V9"
    QR4Marks_Show_V20
    Exit Sub

EH:
    errNo = Err.Number
    errTxt = Err.Description
    ' Don form moi bi do dang (UserForm1...) de khong de rac trong project.
    On Error Resume Next
    If Not comp Is Nothing Then
        If StrComp(CStr(comp.Name), FORM_NAME_V20, vbTextCompare) <> 0 Then prj.VBComponents.Remove comp
    End If
    On Error GoTo 0
    QR4Marks_Msg_V20 VN("L\u1ed7i ") & errNo & ": " & errTxt & vbCrLf & vbCrLf & _
           VN("D\u1eebng t\u1ea1i b\u01b0\u1edbc: ") & stage & vbCrLf & _
           VN("N\u1ebfu v\u1eeba ch\u1ea1y RebuildUI: \u0111\u00f3ng VBA Editor m\u1edf l\u1ea1i r\u1ed3i ch\u1ea1y QR4Marks_SetupUI_V20."), _
           vbCritical, VN("T\u1ea0O GIAO DI\u1ec6N - CH\u1ea8N \u0110O\u00c1N")
End Sub


Private Function QR4Marks_FindOwnProject_V20(ByVal vbeObj As Object) As Object

    ' Tra ve VBProject co module chua Sub QR4Marks_SetupUI_V20.
    Dim p As Object
    Dim comp As Object
    Dim ln As Long

    On Error Resume Next

    For Each p In vbeObj.VBProjects
        For Each comp In p.VBComponents
            If comp.Type = 1 Then
                ln = 0
                ln = comp.CodeModule.ProcStartLine("QR4Marks_SetupUI_V20", 0)
                If Err.Number = 0 And ln > 0 Then
                    Set QR4Marks_FindOwnProject_V20 = p
                    Exit Function
                End If
                Err.Clear
            End If
        Next comp
        Err.Clear
    Next p

    Set QR4Marks_FindOwnProject_V20 = Nothing
End Function


Public Sub QR4Marks_Show_V20()

    Dim f As Object

    On Error GoTo EH

    Set f = QR4Marks_GetForm_V20()
    If f Is Nothing Then Exit Sub
    On Error Resume Next
    QR4Marks_FixIcons_V20
    On Error GoTo EH
    f.Show vbModeless
    ' Mac dinh hien khung xem truoc: neu dang chon san vector thi doc luon.
    On Error Resume Next
    If Documents.Count > 0 Then
        If ActiveSelectionRange.Count > 0 Then QR4Marks_PvRefresh_V20 f
    End If
    Exit Sub

EH:
    QR4Marks_Msg_V20 VN("Kh\u00f4ng m\u1edf \u0111\u01b0\u1ee3c ") & FORM_NAME_V20 & "." & vbCrLf & _
           VN("L\u1ed7i ") & Err.Number & ": " & Err.Description & vbCrLf & _
           VN("H\u00e3y ch\u1ea1y QR4Marks_SetupUI_V20 tr\u01b0\u1edbc."), _
           vbExclamation, VN("T\u1ea1o \u0111i\u1ec3m nh\u1eadn di\u1ec7n th\u00f4ng minh")
End Sub


Private Function QR4Marks_GetForm_V20() As Object
    ' Lay form dang mo; chua co thi tao moi (khong tao trung nhieu ban).
    Dim i As Long
    Dim f As Object

    For i = 0 To VBA.UserForms.Count - 1
        If StrComp(CStr(VBA.UserForms(i).Name), FORM_NAME_V20, vbTextCompare) = 0 Then
            Set QR4Marks_GetForm_V20 = VBA.UserForms(i)
            Exit Function
        End If
    Next i

    Set f = VBA.UserForms.Add(FORM_NAME_V20)
    Set QR4Marks_GetForm_V20 = f
End Function




Public Sub QR4Marks_LoadSettings_V20(ByVal f As Object)

    Dim ctl As Object

    On Error Resume Next

    f.Font.Name = "Segoe UI"

    For Each ctl In f.Controls
        If InStr(" cmdCreate cmdQuickQR cmdQuickMark cmdQuickBC cmdExport cmdSettings cmdClose cmdStitch cmdPass cmdContour ", " " & ctl.Name & " ") = 0 Then
            ctl.Font.Name = "Segoe UI"
        End If
    Next ctl

    f.txtCode.Value = QR4Marks_RandomCode_V20()
    f.txtQRSize.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QRSize", "16")
    f.txtQROffX.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QROffX", "5")
    f.txtQROffY.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QROffY", "5")

    f.txtMarkDia.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "MarkDia", "5")
    f.txtMarkOffX.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "MarkOffX", "5")
    f.txtMarkOffY.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "MarkOffY", "5")

    f.txtPLTPath.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PLTPath", QR4Marks_DefaultPLTPath_V20())

    f.chkQR.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkQR", "True"))
    f.chkMarks.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkMarks", "True"))
    f.chkTL.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkTL", "True"))
    f.chkTR.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkTR", "True"))
    f.chkBL.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkBL", "True"))
    f.chkBR.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkBR", "True"))

    f.chkGroupMarks.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "GroupMarks", "True"))
    f.chkGroupAll.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "GroupAll", "False"))

    f.chkBarcode.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkBarcode", "False"))
    f.txtBCValue.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "BCValue", "0001")
    f.chkBCAutoInc.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "BCAutoInc", "True"))
    f.chkNative.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PltNative", "True"))
    f.chkPltBC.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PltBC", "False"))
    f.chkNoArrow.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "NoArrow", "True"))
    f.optMyCut.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PltMyCut", "False"))
    f.optSign.Value = Not CBool(f.optMyCut.Value)
    f.chkCopies.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "CopyOn", "False"))
    f.txtCopyN.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "CopyN", "2")
    f.txtCopyGap.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "CopyGap", "10")
    Dim om As Long
    f.cboOrder.Clear
    f.cboOrder.AddItem "None"
    f.cboOrder.AddItem "Reduce Feed"
    f.cboOrder.AddItem "Reduce Travel"
    f.cboOrder.AddItem "Strip Mode"
    f.cboOrder2.Clear
    f.cboOrder2.AddItem "None"
    f.cboOrder2.AddItem "Reduce Feed"
    f.cboOrder2.AddItem "Reduce Travel"
    f.cboOrder2.AddItem "Strip Mode"
    om = CLng(Val(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "OrdMode", "0")))
    If om < 0 Or om > 3 Then om = 0
    f.cboOrder.ListIndex = om
    f.chkOrdIn.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "OrdIns", "False"))
    f.cboPvSpd.Clear
    f.cboPvSpd.AddItem "1x"
    f.cboPvSpd.AddItem "2x"
    f.cboPvSpd.AddItem "5x"
    f.cboPvSpd.AddItem "10x"
    f.cboPvSpd.AddItem "50x"
    f.cboPvSpd.AddItem "200x"
    f.cboPvSpd.ListIndex = 2
    f.chkPvTravel.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PvTravel", "True"))
    f.txtPassN.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PassN", "10")
    f.txtPassMM.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PassMM", "1000")
    If UCase$(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PassMode", "N")) = "M" Then
        f.optPassMM.Value = True
    Else
        f.optPassCnt.Value = True
    End If
    f.txtStDash.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StDash", "3")
    f.txtStGap.Value = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StGap", "2")
    f.chkStKeep.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StKeep", "False"))
    f.chkStEven.Value = CBool(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StEven", "True"))

    If UCase$(GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "BCDir", "H")) = "V" Then
        f.optBCV.Value = True
    Else
        f.optBCH.Value = True
    End If

    Dim pos As String
    pos = GetSetting(SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QRPos", "CENTER")

    f.optCenter.Value = False
    f.optTL.Value = False
    f.optTR.Value = False
    f.optBL.Value = False
    f.optBR.Value = False
    f.optCustom.Value = False

    Select Case UCase$(pos)
        Case "TL"
            f.optTL.Value = True
        Case "TR"
            f.optTR.Value = True
        Case "BL"
            f.optBL.Value = True
        Case "BR"
            f.optBR.Value = True
        Case "CUSTOM"
            f.optCustom.Value = True
        Case Else
            f.optCenter.Value = True
    End Select
End Sub


Public Sub QR4Marks_SaveSettings_V20(ByVal f As Object)

    On Error Resume Next

    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "Code", CStr(f.txtCode.Value)
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QRSize", CStr(f.txtQRSize.Value)
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QROffX", CStr(f.txtQROffX.Value)
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QROffY", CStr(f.txtQROffY.Value)

    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "MarkDia", CStr(f.txtMarkDia.Value)
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "MarkOffX", CStr(f.txtMarkOffX.Value)
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "MarkOffY", CStr(f.txtMarkOffY.Value)

    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PLTPath", Trim$(CStr(f.txtPLTPath.Value))

    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkQR", CStr(CBool(f.chkQR.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkMarks", CStr(CBool(f.chkMarks.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkTL", CStr(CBool(f.chkTL.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkTR", CStr(CBool(f.chkTR.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkBL", CStr(CBool(f.chkBL.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkBR", CStr(CBool(f.chkBR.Value))

    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "GroupMarks", CStr(CBool(f.chkGroupMarks.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "GroupAll", CStr(CBool(f.chkGroupAll.Value))

    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "ChkBarcode", CStr(CBool(f.chkBarcode.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "BCValue", Trim$(CStr(f.txtBCValue.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "CopyOn", CStr(CBool(f.chkCopies.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "CopyN", Trim$(CStr(f.txtCopyN.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "CopyGap", Trim$(CStr(f.txtCopyGap.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "OrdMode", CStr(QR4Marks_OrdMode_V20(f))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "OrdIns", CStr(CBool(f.chkOrdIn.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PvTravel", CStr(CBool(f.chkPvTravel.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PassN", Trim$(CStr(f.txtPassN.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PassMM", Trim$(CStr(f.txtPassMM.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PassMode", IIf(CBool(f.optPassMM.Value), "M", "N")
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "BCAutoInc", CStr(CBool(f.chkBCAutoInc.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PltNative", CStr(CBool(f.chkNative.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PltBC", CStr(CBool(f.chkPltBC.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "NoArrow", CStr(CBool(f.chkNoArrow.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "PltMyCut", CStr(CBool(f.optMyCut.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StDash", Trim$(CStr(f.txtStDash.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StGap", Trim$(CStr(f.txtStGap.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StKeep", CStr(CBool(f.chkStKeep.Value))
    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "StEven", CStr(CBool(f.chkStEven.Value))

    If f.optBCV.Value Then
        SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "BCDir", "V"
    Else
        SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "BCDir", "H"
    End If

    Dim pos As String
    pos = "CENTER"

    If f.optTL.Value Then pos = "TL"
    If f.optTR.Value Then pos = "TR"
    If f.optBL.Value Then pos = "BL"
    If f.optBR.Value Then pos = "BR"
    If f.optCustom.Value Then pos = "CUSTOM"

    SaveSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20, "QRPos", pos
End Sub


Public Sub QR4Marks_ResetSettings_V20()

    On Error Resume Next
    DeleteSetting SETTINGS_APP_V20, SETTINGS_SECTION_V20

    QR4Marks_Msg_V20 VN("\u0110\u00e3 x\u00f3a th\u00f4ng s\u1ed1 \u0111\u00e3 l\u01b0u.") & vbCrLf & _
           VN("L\u1ea7n m\u1edf ti\u1ebfp theo s\u1ebd v\u1ec1 m\u1eb7c \u0111\u1ecbnh: QR 16 mm, mark 5 mm, m\u00e3 v\u1ea1ch t\u1eaft v\u00e0 \u0111\u01b0\u1eddng d\u1eabn PLT m\u1eb7c \u0111\u1ecbnh."), _
           vbInformation, VN("T\u1ea1o \u0111i\u1ec3m nh\u1eadn di\u1ec7n th\u00f4ng minh")
End Sub



Public Function QR4Marks_DefaultPLTPath_V20() As String

    On Error Resume Next

    If Documents.Count > 0 Then
        If Len(ActiveDocument.FilePath) > 0 Then
            QR4Marks_DefaultPLTPath_V20 = ActiveDocument.FilePath
            Exit Function
        End If
    End If

    QR4Marks_DefaultPLTPath_V20 = Environ$("USERPROFILE") & "\Desktop"
End Function


Public Function QR4Marks_FolderExists_V20(ByVal folderPath As String) As Boolean

    Dim fso As Object

    On Error GoTo EH
    Set fso = CreateObject("Scripting.FileSystemObject")
    QR4Marks_FolderExists_V20 = fso.FolderExists(folderPath)
    Exit Function

EH:
    QR4Marks_FolderExists_V20 = False
End Function


Public Sub QR4Marks_BrowsePLTFolder_V20(ByVal f As Object)

    Dim sh As Object
    Dim folderObj As Object
    Dim startPath As String

    On Error GoTo EH

    startPath = Trim$(CStr(f.txtPLTPath.Value))
    If Len(startPath) = 0 Then
        startPath = QR4Marks_DefaultPLTPath_V20()
    End If

    Set sh = CreateObject("Shell.Application")
    Set folderObj = sh.BrowseForFolder(0, VN("Ch\u1ecdn th\u01b0 m\u1ee5c xu\u1ea5t file PLT"), 0, startPath)

    If folderObj Is Nothing Then Exit Sub

    f.txtPLTPath.Value = folderObj.Self.Path
    Exit Sub

EH:
    QR4Marks_Msg_V20 VN("Kh\u00f4ng m\u1edf \u0111\u01b0\u1ee3c h\u1ed9p tho\u1ea1i ch\u1ecdn th\u01b0 m\u1ee5c.") & vbCrLf & _
           VN("L\u1ed7i ") & Err.Number & ": " & Err.Description, _
           vbExclamation, VN("\u0110\u01af\u1edcNG D\u1eaaN PLT")
End Sub


Public Sub QR4Marks_ExportPLT_V20(ByVal f As Object)

    Dim doc As Document
    Dim ef As ExportFilter
    Dim folderPath As String
    Dim fileBase As String
    Dim pltPath As String
    Dim ans As VbMsgBoxResult

    Dim sel As ShapeRange
    Dim qrList As New Collection
    Dim s As Shape
    Dim qrShape As Shape
    Dim qrText As String
    Dim oldQRVisible As Boolean
    Dim qrHidden As Boolean

    Dim bcList As New Collection
    Dim bcOldVisible() As Boolean
    Dim bcHidden As Boolean
    Dim bi As Long
    Dim midOn As Boolean

    On Error GoTo EH

    If Documents.Count = 0 Then
        QR4Marks_Msg_V20 VN("Ch\u01b0a c\u00f3 t\u00e0i li\u1ec7u CorelDRAW."), vbExclamation, VN("XU\u1ea4T PLT")
        Exit Sub
    End If

    If ActiveSelectionRange.Count = 0 Then
        QR4Marks_Msg_V20 VN("Ch\u01b0a c\u00f3 v\u00f9ng ch\u1ecdn \u0111\u1ec3 xu\u1ea5t PLT.") & vbCrLf & _
               VN("H\u00e3y ch\u1ecdn c\u1ee5m c\u00f4ng vi\u1ec7c c\u1ea7n xu\u1ea5t (c\u00f3 QR hay kh\u00f4ng \u0111\u1ec1u \u0111\u01b0\u1ee3c)."), _
               vbExclamation, VN("XU\u1ea4T PLT")
        Exit Sub
    End If

    Set doc = ActiveDocument
    Set sel = ActiveSelectionRange
    midOn = QR4Marks_HasMidMarks_V20(sel)

    ' ========================================================
    ' TIM QR CHI TRONG VUNG CHON
    ' Khong quet toan trang, de tranh lay nham QR o cum khac.
    ' ========================================================
    For Each s In sel
        QR4Marks_FindQRRecursive_V20 s, qrList
    Next s

    If qrList.Count > 1 Then
        QR4Marks_Msg_V20 VN("V\u00d9NG CH\u1eccN C\u00d3 ") & CStr(qrList.Count) & " MA QR." & vbCrLf & vbCrLf & _
               VN("Kh\u00f4ng xu\u1ea5t PLT \u0111\u1ec3 tr\u00e1nh xu\u1ea5t nh\u1ea7m.") & vbCrLf & _
               VN("H\u00e3y thu h\u1eb9p v\u00f9ng ch\u1ecdn \u0111\u1ec3 ch\u1ec9 c\u00f2n \u0110\u00daNG 1 m\u00e3 QR."), _
               vbCritical, VN("PH\u00c1T HI\u1ec6N NHI\u1ec0U QR")
        Exit Sub
    End If

    If qrList.Count = 1 Then
        Set qrShape = qrList.Item(1)
        qrText = QR4Marks_QRTextFromShape_V20(qrShape)

        If Len(qrText) = 0 Then
            QR4Marks_Msg_V20 VN("T\u00ecm th\u1ea5y QR nh\u01b0ng kh\u00f4ng \u0111\u1ecdc \u0111\u01b0\u1ee3c t\u00ean m\u00e3 QR.") & vbCrLf & _
                   VN("QR ph\u1ea3i \u0111\u01b0\u1ee3c t\u1ea1o b\u1edfi GMS v\u00e0 c\u00f3 t\u00ean d\u1ea1ng QRDATA_<MA>."), _
                   vbExclamation, VN("KI\u1ec2M TRA QR")
            Exit Sub
        End If

        fileBase = SafeFileNameV20(qrText)

        If Len(fileBase) = 0 Then
            QR4Marks_Msg_V20 VN("M\u00e3 QR kh\u00f4ng h\u1ee3p l\u1ec7 \u0111\u1ec3 \u0111\u1eb7t t\u00ean file PLT."), vbExclamation, VN("XU\u1ea4T PLT")
            Exit Sub
        End If

        ' Cap nhat o Ma tren form cho de doi chieu, nhung TEN FILE lay tu QR trong vung chon.
        On Error Resume Next
        f.txtCode.Value = qrText
        On Error GoTo EH
    Else
        ' V20: vung chon KHONG co QR van xuat duoc PLT.
        ' Ten file lay tu o Ma tren form; o Ma trong thi dung ngay gio.
        On Error Resume Next
        qrText = Trim$(CStr(f.txtCode.Value))
        On Error GoTo EH
        fileBase = SafeFileNameV20(qrText)
        If Len(fileBase) = 0 Then fileBase = "PLT_" & Format$(Now, "yyyymmdd_hhnnss")
    End If

    folderPath = Trim$(CStr(f.txtPLTPath.Value))

    If Len(folderPath) = 0 Then
        QR4Marks_Msg_V20 VN("Ch\u01b0a ch\u1ec9 \u0111\u1ecbnh th\u01b0 m\u1ee5c xu\u1ea5t PLT.") & vbCrLf & _
               VN("H\u00e3y b\u1ea5m n\u00fat ... tr\u00ean GMS \u0111\u1ec3 ch\u1ecdn th\u01b0 m\u1ee5c."), _
               vbExclamation, VN("XU\u1ea4T PLT")
        Exit Sub
    End If

    If Not QR4Marks_FolderExists_V20(folderPath) Then
        QR4Marks_Msg_V20 VN("Th\u01b0 m\u1ee5c xu\u1ea5t PLT kh\u00f4ng t\u1ed3n t\u1ea1i:") & vbCrLf & folderPath, _
               vbExclamation, VN("XU\u1ea4T PLT")
        Exit Sub
    End If

    If Right$(folderPath, 1) <> "\" Then
        folderPath = folderPath & "\"
    End If

    ' V20: che do may cat decal - tinh so ma vach ghi vao PLT
    Dim nativeMode As Boolean
    Dim bcNum As Long
    Dim bcTmp As Collection
    Dim bcNm As String
    Dim ps As Shape
    Dim myCutMode As Boolean
    myCutMode = CBool(f.optMyCut.Value)
    nativeMode = CBool(f.chkNative.Value) Or myCutMode
    bcNum = 0
    If nativeMode And Not myCutMode And CBool(f.chkPltBC.Value) Then
        Set bcTmp = New Collection
        For Each ps In sel
            QR4Marks_FindBarcodeRecursive_V20 ps, bcTmp
        Next ps
        If bcTmp.Count > 0 Then
            bcNm = CStr(bcTmp.Item(1).Name)
            bcNum = QR4Marks_BarcodeValue_V20(Mid$(bcNm, 12, 4))
        Else
            bcNum = QR4Marks_BarcodeValue_V20(CStr(f.txtBCValue.Value))
        End If
        If bcNum = 0 Then
            QR4Marks_Msg_V20 VN("S\u1ed1 m\u00e3 v\u1ea1ch kh\u00f4ng h\u1ee3p l\u1ec7 (c\u1ea7n 1-9999)."), vbExclamation, VN("XU\u1ea4T PLT")
            Exit Sub
        End If
        fileBase = Format$(bcNum, "0000") & "-" & fileBase
    End If

    pltPath = folderPath & fileBase & ".plt"

    If Len(Dir$(pltPath)) > 0 Then
        ans = QR4Marks_Msg_V20(VN("File \u0111\u00e3 t\u1ed3n t\u1ea1i:") & vbCrLf & pltPath & vbCrLf & vbCrLf & _
                     VN("Ghi \u0111\u00e8 file n\u00e0y?"), vbYesNo + vbQuestion, VN("XU\u1ea4T PLT"))
        If ans <> vbYes Then Exit Sub

        On Error Resume Next
        Kill pltPath
        On Error GoTo EH
    End If

    ' ========================================================
    ' QR CHI DUNG DE DAT TEN - KHONG XUAT KEM PLT
    ' Tam an QR khi export, sau do khoi phuc trang thai cu.
    ' Shape.Visible la thuoc tinh cua Shape trong CorelDRAW.
    ' ========================================================
    If Not qrShape Is Nothing Then
        oldQRVisible = qrShape.Visible
        qrShape.Visible = False
        qrHidden = True
    End If

    ' V20: ma vach SWPBarCode chi de in/doc, cung an khi xuat PLT.
    ' V20.15: MyCut + chia pass -> xuat nguyen file Corel (giu so pass + mark), nen KHONG an so pass.
    Dim keepPassVis As Boolean
    keepPassVis = False
    If myCutMode And midOn Then
        Dim passTmp As Collection
        Set passTmp = New Collection
        For Each s In sel
            QR4Marks_FindPassRecursive_V20 s, passTmp
        Next s
        keepPassVis = (passTmp.Count >= 2)
    End If

    For Each s In sel
        QR4Marks_FindBarcodeRecursive_V20 s, bcList
        If Not keepPassVis Then QR4Marks_FindPassRecursive_V20 s, bcList
    Next s

    If bcList.Count > 0 Then
        ReDim bcOldVisible(1 To bcList.Count)
        For bi = 1 To bcList.Count
            bcOldVisible(bi) = bcList.Item(bi).Visible
        Next bi
        bcHidden = True
        For bi = 1 To bcList.Count
            bcList.Item(bi).Visible = False
        Next bi
    End If

    ActiveWindow.Refresh

    Dim rawPath As String
    If nativeMode Then
        rawPath = Environ$("TEMP") & "\ovqr_raw_" & Format$(Now, "hhnnss") & ".plt"
    Else
        rawPath = pltPath
    End If

    Set ef = doc.ExportEx(rawPath, cdrPLT, cdrSelection)
    ef.Finish

    Dim nConv As Long
    Dim passCol As Collection
    Dim ordMode As Long, ordIns As Boolean
    ordMode = QR4Marks_OrdMode_V20(f)
    ordIns = CBool(f.chkOrdIn.Value)
    Set passCol = New Collection
    nConv = 0
    If midOn And nativeMode Then
        For Each ps In sel
            QR4Marks_FindPassRecursive_V20 ps, passCol
        Next ps
        nConv = passCol.Count
    End If

    If myCutMode And keepPassVis Then
        ' MyCut chia pass: file mau (8pass_mycut) la HPGL Corel xuat thang, khong chuyen doi/bang tai
        FileCopy rawPath, pltPath
        On Error Resume Next
        Kill rawPath
        On Error GoTo EH
    ElseIf nConv >= 2 Then
        ' V20.8: chia pass -> PLT bang tai (noi tiep cac dai) + penfile.txt
        Dim copyN As Long, copyGap As Double
        copyN = 1: copyGap = 0
        If CBool(f.chkCopies.Value) Then
            copyN = CLng(Val(Replace(CStr(f.txtCopyN.Value), ",", ".")))
            copyGap = Val(Replace(CStr(f.txtCopyGap.Value), ",", "."))
            If copyN < 1 Then copyN = 1
            If copyN > 999 Then copyN = 999
            If copyGap < 0 Then copyGap = 0
        End If
        QR4Marks_ExportConveyor_V20 rawPath, pltPath, folderPath, bcNum, CBool(f.chkNoArrow.Value), nConv, copyN, copyGap, ordMode, ordIns
    Else
        If midOn Then QR4Marks_WritePenFile_V20 rawPath, folderPath
        If myCutMode Then
            QR4Marks_ConvertMyCutFile_V20 rawPath, pltPath, ordMode, ordIns
        ElseIf nativeMode Then
            QR4Marks_ConvertPltFile_V20 rawPath, pltPath, bcNum, CBool(f.chkNoArrow.Value), ordMode, ordIns
        End If
    End If

    If qrHidden Then
        qrShape.Visible = oldQRVisible
        qrHidden = False
    End If

    If bcHidden Then
        For bi = 1 To bcList.Count
            bcList.Item(bi).Visible = bcOldVisible(bi)
        Next bi
        bcHidden = False
    End If

    ActiveWindow.Refresh

    Dim bcNote As String
    If bcList.Count > 0 Then
        bcNote = vbCrLf & VN("M\u00e3 v\u1ea1ch SWPBarCode (") & CStr(bcList.Count) & VN(") c\u0169ng KH\u00d4NG \u0111\u01b0\u1ee3c xu\u1ea5t k\u00e8m PLT.")
    End If

    If qrShape Is Nothing Then
        If midOn Then bcNote = bcNote & vbCrLf & VN("\u0110\u00e3 sinh penfile.txt c\u00f9ng th\u01b0 m\u1ee5c.")
        QR4Marks_Msg_V20 VN("\u0110\u00e3 xu\u1ea5t PLT:") & vbCrLf & pltPath & vbCrLf & vbCrLf & _
               VN("V\u00f9ng ch\u1ecdn kh\u00f4ng c\u00f3 QR, t\u00ean file l\u1ea5y t\u1eeb \u00f4 M\u00e3 / ng\u00e0y gi\u1edd.") & bcNote, _
               vbInformation, VN("XU\u1ea4T PLT")
    Else
        If midOn Then bcNote = bcNote & vbCrLf & VN("\u0110\u00e3 sinh penfile.txt c\u00f9ng th\u01b0 m\u1ee5c.")
        QR4Marks_Msg_V20 VN("\u0110\u00e3 xu\u1ea5t PLT:") & vbCrLf & pltPath & vbCrLf & vbCrLf & _
               VN("T\u00ean file l\u1ea5y t\u1eeb QR trong V\u00d9NG CH\u1eccN: ") & qrText & vbCrLf & _
               VN("QR KH\u00d4NG \u0111\u01b0\u1ee3c xu\u1ea5t k\u00e8m PLT.") & bcNote, _
               vbInformation, VN("XU\u1ea4T PLT")
    End If
    Exit Sub

EH:
    Dim ehMsg As String
    ehMsg = VN("L\u1ed7i ") & Err.Number & ": " & Err.Description

    On Error Resume Next
    If qrHidden Then
        qrShape.Visible = oldQRVisible
    End If
    If bcHidden Then
        For bi = 1 To bcList.Count
            bcList.Item(bi).Visible = bcOldVisible(bi)
        Next bi
    End If
    If qrHidden Or bcHidden Then
        ActiveWindow.Refresh
    End If

    QR4Marks_Msg_V20 VN("Kh\u00f4ng xu\u1ea5t \u0111\u01b0\u1ee3c PLT.") & vbCrLf & ehMsg, _
           vbCritical, VN("XU\u1ea4T PLT")
End Sub


Private Sub QR4Marks_FindQRRecursive_V20(ByVal shp As Shape, ByRef qrList As Collection)

    Dim nm As String
    Dim child As Shape

    On Error Resume Next
    nm = CStr(shp.Name)
    On Error GoTo 0

    ' ========================================================
    ' CHI NHAN DOI TUONG QR THUC
    '
    ' V16:
    '   QRDATA_<MA>
    '
    ' Tuong thich ban cu:
    '   QR_<MA>
    '
    ' Loai tru cac group phu tro:
    '   QR_4_MARKS
    '   QR_PLUS_MARKS
    ' de tranh 1 QR bi dem thanh 2.
    ' ========================================================
    If UCase$(Left$(nm, 7)) = "QRDATA_" Then
        qrList.Add shp
        Exit Sub
    End If

    If UCase$(Left$(nm, 3)) = "QR_" Then
        If UCase$(nm) <> "QR_4_MARKS" And UCase$(nm) <> "QR_PLUS_MARKS" Then
            qrList.Add shp
            Exit Sub
        End If
    End If

    If shp.Type = cdrGroupShape Then
        For Each child In shp.Shapes
            QR4Marks_FindQRRecursive_V20 child, qrList
        Next child
    End If
End Sub


Private Sub QR4Marks_FindBarcodeRecursive_V20(ByVal shp As Shape, ByRef bcList As Collection)

    Dim nm As String
    Dim child As Shape

    On Error Resume Next
    nm = CStr(shp.Name)
    On Error GoTo 0

    If UCase$(Left$(nm, 10)) = "SWPBARCODE" Then
        bcList.Add shp
        Exit Sub
    End If

    If shp.Type = cdrGroupShape Then
        For Each child In shp.Shapes
            QR4Marks_FindBarcodeRecursive_V20 child, bcList
        Next child
    End If
End Sub


Private Function QR4Marks_FindSWPMarkRecursive_V20(ByVal shp As Shape) As Shape

    ' Tim mark cua SignWorkPro (ten "SWPMark ..." do SWPaddmark.gms tao).
    Dim nm As String
    Dim child As Shape
    Dim found As Shape

    On Error Resume Next
    nm = CStr(shp.Name)
    On Error GoTo 0

    If Left$(nm, 7) = "SWPMark" Then
        Set QR4Marks_FindSWPMarkRecursive_V20 = shp
        Exit Function
    End If

    If shp.Type = cdrGroupShape Then
        For Each child In shp.Shapes
            Set found = QR4Marks_FindSWPMarkRecursive_V20(child)
            If Not found Is Nothing Then
                Set QR4Marks_FindSWPMarkRecursive_V20 = found
                Exit Function
            End If
        Next child
    End If

    Set QR4Marks_FindSWPMarkRecursive_V20 = Nothing
End Function


Public Function QR4Marks_RandomCode_V20() As String

    ' Ma/ten file ngau nhien cung dang mau cu: jd6596A9907d1 (13 ky tu).
    Randomize
    QR4Marks_RandomCode_V20 = "jd" & Format$(Int(Rnd * 10000), "0000") & "A" & _
                              Format$(Int(Rnd * 10000), "0000") & "d" & CStr(Int(Rnd * 10))
End Function

Public Function QR4Marks_RandomBarcode_V20() As String

    ' Giong nut Generate cua SWPAddBarCode: so ngau nhien 1..9999, 4 chu so.
    Randomize
    QR4Marks_RandomBarcode_V20 = Format$(Int(Rnd * 9999) + 1, "0000")
End Function


Private Function QR4Marks_BarcodeValue_V20(ByVal txt As String) As Long

    ' Tra ve 1..9999 neu hop le, nguoc lai tra ve 0.
    Dim s As String
    Dim i As Long

    s = Trim$(txt)

    If Len(s) < 1 Or Len(s) > 4 Then
        QR4Marks_BarcodeValue_V20 = 0
        Exit Function
    End If

    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then
            QR4Marks_BarcodeValue_V20 = 0
            Exit Function
        End If
    Next i

    QR4Marks_BarcodeValue_V20 = CLng(s)
End Function


Private Function CreateSWPBarcodeV20(ByVal lyr As Layer, _
                                     ByVal frameLeft As Double, _
                                     ByVal frameTop As Double, _
                                     ByVal markType As Long, _
                                     ByVal horizontal As Boolean, _
                                     ByVal bcValue As Long) As Shape

    ' Ve ma vach giong het SWPAddBarCode.gms (don vi tai lieu = mm).
    ' frameLeft/frameTop: mep trai/mep tren cua SWPMark (hoac khung doi tuong).

    Dim table As Variant
    Dim digits(0 To 3) As Long
    Dim bits(0 To 25) As Long
    Dim i As Long
    Dim j As Long
    Dim b As Long
    Dim rest As Long
    Dim divisor As Long
    Dim x As Double
    Dim y As Double
    Dim w As Double
    Dim sr As New ShapeRange
    Dim s As Shape
    Dim ts As Shape
    Dim result As Shape

    ' Bang Industrial 2 of 5: 1 = vach rong, 0 = vach hep (thu tu 0..9).
    table = Array( _
        0, 0, 1, 1, 0, _
        1, 0, 0, 0, 1, _
        0, 1, 0, 0, 1, _
        1, 1, 0, 0, 0, _
        0, 0, 1, 0, 1, _
        1, 0, 1, 0, 0, _
        0, 1, 1, 0, 0, _
        0, 0, 0, 1, 1, _
        1, 0, 0, 1, 0, _
        0, 1, 0, 1, 0)

    rest = bcValue
    divisor = 1000
    For i = 0 To 3
        digits(i) = rest \ divisor
        rest = rest Mod divisor
        divisor = divisor \ 10
    Next i

    ' Dau ma 110, cuoi ma 101
    bits(0) = 1: bits(1) = 1: bits(2) = 0
    bits(23) = 1: bits(24) = 0: bits(25) = 1

    b = 3
    For i = 0 To 3
        For j = 0 To 4
            bits(b) = table(digits(i) * 5 + j)
            b = b + 1
        Next j
    Next i

    If horizontal Then

        x = frameLeft + BC_START_OFFSET_V20
        If markType = 1 Then
            y = frameTop - BC_T1_DROP_V20
        Else
            y = frameTop
        End If

        For i = 0 To 25
            If bits(i) = 0 Then
                w = BC_NARROW_V20
            Else
                w = BC_WIDE_V20
            End If

            Set s = lyr.CreateRectangle2(x, y, w, BC_HEIGHT_V20)
            sr.Add s

            x = x + w + BC_SPACE_V20
        Next i

        x = x + BC_TEXT_GAP_V20

        For i = 0 To 3
            Set ts = lyr.CreateArtisticText(x + i * BC_DIGIT_PITCH_V20, y, Str$(digits(i)), cdrEnglishUS, , "Arial", BC_TEXT_SIZE_V20)
            sr.Add ts
        Next i

    Else

        x = frameLeft
        y = frameTop - BC_START_OFFSET_V20

        For i = 0 To 25
            If bits(i) = 0 Then
                w = BC_NARROW_V20
            Else
                w = BC_WIDE_V20
            End If

            Set s = lyr.CreateRectangle2(x - BC_HEIGHT_V20, y - w, BC_HEIGHT_V20, w)
            sr.Add s

            y = y - w - BC_SPACE_V20
        Next i

        y = y - BC_TEXT_GAP_V20

        For i = 0 To 3
            Set ts = lyr.CreateArtisticText(x - BC_HEIGHT_V20, y - i * BC_DIGIT_PITCH_V20, Str$(digits(3 - i)), cdrEnglishUS, , "Arial", BC_TEXT_SIZE_V20)
            ts.Rotate 90
            sr.Add ts
        Next i

    End If

    Set result = sr.Combine
    result.Fill.UniformColor.CMYKAssign 20, 20, 20, 100
    result.Outline.SetNoOutline
    result.Name = "SWPBarCode" & Str$(bcValue)

    Set CreateSWPBarcodeV20 = result
End Function


Private Function QR4Marks_QRTextFromShape_V20(ByVal qrShape As Shape) As String

    Dim nm As String
    Dim up As String

    On Error Resume Next
    nm = CStr(qrShape.Name)
    On Error GoTo 0

    up = UCase$(nm)

    If Left$(up, 7) = "QRDATA_" Then
        QR4Marks_QRTextFromShape_V20 = Mid$(nm, 8)
        Exit Function
    End If

    If Left$(up, 3) = "QR_" Then
        If up <> "QR_4_MARKS" And up <> "QR_PLUS_MARKS" Then
            QR4Marks_QRTextFromShape_V20 = Mid$(nm, 4)
            Exit Function
        End If
    End If

    QR4Marks_QRTextFromShape_V20 = ""
End Function


' ============================================================
' V20: CHUYEN HPGL (Corel) -> DINH DANG MAY CAT DECAL (SignWorkPro Save)
' Quy tac suy ra tu file mau, doi chieu tung byte:
'   Sx = -Hy + bx ; Sy = Hx + by (xoay 90 do), don vi 0.025 mm
'   Bo vong tron mark (SP8 khep kin), tam giac huong lap 3 lan,
'   le 480 don vi (12 mm) quanh khung cat, GB<so ma vach 4 chu so>.
' ============================================================
Private Function QR4Marks_HpglToSwp_V20(ByVal hp As String, ByVal bc As Long, ByVal skipArrow As Boolean, _
                                        Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False) As String

    Dim cmds() As String
    Dim tk() As String
    Dim i As Long, j As Long, k As Long, n As Long
    Dim c As String, rest As String
    Dim pen As Long
    Dim isOpen As Boolean
    Dim px() As Long, py() As Long
    Dim ps() As Long, pe() As Long, pp() As Long
    Dim np As Long, nPt As Long
    Dim v() As Long, nv As Long
    Dim minHx As Long, maxHx As Long, minHy As Long, maxHy As Long
    Dim haveCut As Boolean
    Dim offX As Long, offY As Long, w As Long, h As Long
    Dim isCirc As Boolean
    Dim xMin As Long, xMax As Long, yMin As Long, yMax As Long
    Dim body As String, seg As String, rep As Long

    hp = Replace(hp, vbCr, "")
    hp = Replace(hp, vbLf, "")
    cmds = Split(hp, ";")

    ReDim px(0 To 1000): ReDim py(0 To 1000)
    ReDim ps(0 To 100): ReDim pe(0 To 100): ReDim pp(0 To 100)
    np = 0: nPt = 0: pen = 1: isOpen = False

    For i = LBound(cmds) To UBound(cmds)
        c = UCase$(Left$(Trim$(cmds(i)), 2))
        rest = Trim$(Mid$(Trim$(cmds(i)), 3))
        If c = "SP" Then
            pen = CLng(Val(rest))
            isOpen = False
        ElseIf c = "PU" Or c = "PD" Then
            rest = Replace(rest, ",", " ")
            tk = Split(rest, " ")
            nv = 0
            ReDim v(0 To UBound(tk) + 1)
            For j = 0 To UBound(tk)
                If Len(tk(j)) > 0 Then
                    v(nv) = CLng(Val(tk(j)))
                    nv = nv + 1
                End If
            Next j
            If c = "PU" Then
                isOpen = False
                If nv >= 2 Then
                    If np > UBound(ps) Then
                        ReDim Preserve ps(0 To np * 2): ReDim Preserve pe(0 To np * 2): ReDim Preserve pp(0 To np * 2)
                    End If
                    If nPt + 1 > UBound(px) Then
                        ReDim Preserve px(0 To nPt * 2 + 2): ReDim Preserve py(0 To nPt * 2 + 2)
                    End If
                    ps(np) = nPt: pp(np) = pen
                    px(nPt) = v(nv - 2): py(nPt) = v(nv - 1)
                    nPt = nPt + 1
                    pe(np) = nPt - 1
                    np = np + 1
                    isOpen = True
                End If
            ElseIf isOpen Then
                For k = 0 To nv - 2 Step 2
                    If nPt + 1 > UBound(px) Then
                        ReDim Preserve px(0 To nPt * 2 + 2): ReDim Preserve py(0 To nPt * 2 + 2)
                    End If
                    px(nPt) = v(k): py(nPt) = v(k + 1)
                    nPt = nPt + 1
                Next k
                pe(np - 1) = nPt - 1
            End If
        End If
    Next i

    ' ---- khung bao cua cac duong cat (khong tinh SP8) ----
    For i = 0 To np - 1
        If pe(i) > ps(i) And pp(i) <> 8 Then
            For k = ps(i) To pe(i)
                If Not haveCut Then
                    minHx = px(k): maxHx = px(k): minHy = py(k): maxHy = py(k)
                    haveCut = True
                Else
                    If px(k) < minHx Then minHx = px(k)
                    If px(k) > maxHx Then maxHx = px(k)
                    If py(k) < minHy Then minHy = py(k)
                    If py(k) > maxHy Then maxHy = py(k)
                End If
            Next k
        End If
    Next i

    If Not haveCut Then
        QR4Marks_HpglToSwp_V20 = ""
        Exit Function
    End If

    ' ---- tim tam cac mark (vong tron SP8 khep kin) de neo toa do vao mark ----
    Dim nM As Long
    Dim mmxMin As Long, mmxMax As Long, mmyMin As Long, mmyMax As Long
    Dim cxm As Long, cym As Long
    nM = 0
    For i = 0 To np - 1
        If pe(i) > ps(i) And pp(i) = 8 Then
            If pe(i) - ps(i) + 1 >= 12 And px(ps(i)) = px(pe(i)) And py(ps(i)) = py(pe(i)) Then
                xMin = px(ps(i)): xMax = xMin: yMin = py(ps(i)): yMax = yMin
                For k = ps(i) To pe(i)
                    If px(k) < xMin Then xMin = px(k)
                    If px(k) > xMax Then xMax = px(k)
                    If py(k) < yMin Then yMin = py(k)
                    If py(k) > yMax Then yMax = py(k)
                Next k
                If Abs((xMax - xMin) - (yMax - yMin)) <= 2 Then
                    cxm = (xMin + xMax) \ 2
                    cym = (yMin + yMax) \ 2
                    If nM = 0 Then
                        mmxMin = cxm: mmxMax = cxm: mmyMin = cym: mmyMax = cym
                    Else
                        If cxm < mmxMin Then mmxMin = cxm
                        If cxm > mmxMax Then mmxMax = cxm
                        If cym < mmyMin Then mmyMin = cym
                        If cym > mmyMax Then mmyMax = cym
                    End If
                    nM = nM + 1
                End If
            End If
        End If
    Next i

    If nM >= 2 Then
        ' Neo goc toa do vao tam mark: hinh lech so voi 4 diem van dung vi tri.
        offX = 16 + mmyMax
        offY = -mmxMin
        w = (mmyMax - mmyMin) + 33
        h = (mmxMax - mmxMin) + 1
    Else
        offX = 480 + maxHy
        offY = 480 - minHx
        w = (-minHy + offX) + 480
        h = (maxHx + offY) + 480
    End If

    ' ---- tam giac huong (SP8, khong phai vong tron) lap 3 lan, roi cac duong cat ----
    For i = 0 To np - 1
        If pe(i) > ps(i) And pp(i) = 8 Then
            isCirc = False
            If pe(i) - ps(i) + 1 >= 12 And px(ps(i)) = px(pe(i)) And py(ps(i)) = py(pe(i)) Then
                xMin = px(ps(i)): xMax = xMin: yMin = py(ps(i)): yMax = yMin
                For k = ps(i) To pe(i)
                    If px(k) < xMin Then xMin = px(k)
                    If px(k) > xMax Then xMax = px(k)
                    If py(k) < yMin Then yMin = py(k)
                    If py(k) > yMax Then yMax = py(k)
                Next k
                If Abs((xMax - xMin) - (yMax - yMin)) <= 2 Then isCirc = True
            End If
            If Not isCirc And Not skipArrow Then
                seg = QR4Marks_SwpSeg_V20(px, py, ps(i), pe(i), offX, offY)
                For rep = 1 To 3
                    If Len(body) > 0 Then body = body & " "
                    body = body & seg
                Next rep
            End If
        End If
    Next i

    Dim cand() As Long, nCand As Long, revP() As Boolean, ci As Long
    ReDim cand(0 To np): ReDim revP(0 To np)
    nCand = 0
    For i = 0 To np - 1
        If pe(i) > ps(i) And pp(i) <> 8 Then
            cand(nCand) = i
            nCand = nCand + 1
        End If
    Next i
    If ordMode <> 0 Or ordIns Then QR4Marks_CutOrder_V20 px, py, ps, pe, cand, nCand, revP, ordMode, ordIns, ORD_BAND_V20, maxHy
    For ci = 0 To nCand - 1
        i = cand(ci)
        If Len(body) > 0 Then body = body & " "
        body = body & QR4Marks_SwpSeg_V20(px, py, ps(i), pe(i), offX, offY, revP(i))
    Next ci

    QR4Marks_HpglToSwp_V20 = "U0,0 I" & CStr(w) & "," & CStr(h) & " GF0,0; GB" & Format$(bc, "0000") & _
                             "; GP; U0,0 D0,0,0,40 U " & body & " U" & CStr(w) & ",0 @ VM0;"
End Function

' ============================================================
' V20.15: CHUYEN HPGL (Corel) -> PLT MAY MYCUT
' Quy tac suy ra tu cap file mau (SignWorkPro "plt" va "mycut" cung 1 job),
' doi chieu tung byte (trung 100%, cung thu tu cat):
'   - Chi giu cac duong cat (SP khac 8); bo 4 mark va mui ten dinh vi.
'   - Goc toa do = tam mark goc tren-phai, xoay 180 do so voi PLT SignWorkPro:
'       x' = (Hy - minTamMarkY) + 1 ; y' = (maxTamMarkX - Hx)   (don vi 0.025 mm)
'   - Header: CR;SC1;MN4;TB25;<rong>,<cao>;CT1; + 1025 dau cach, voi
'       rong/cao = khoang cach giua cac mark - 1.
'   - KHONG co mark: header chi "CR;IN;PA;", goc = khung bao cac duong cat,
'       cuoi file PU<rong khung bao>,0;!PG;
'   - Moi duong: PU x,y;PD x,y;PD ...;  (diem dau lap lai 1 lan)
'   - Cuoi file: PU<rong>,0;!PG;  (khong xuong dong)
' ============================================================
Private Function QR4Marks_HpglToMyCut_V20(ByVal hp As String, _
                                          Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False) As String

    Dim cmds() As String
    Dim tk() As String
    Dim i As Long, j As Long, k As Long, n As Long
    Dim c As String, rest As String
    Dim pen As Long
    Dim isOpen As Boolean
    Dim px() As Long, py() As Long
    Dim ps() As Long, pe() As Long, pp() As Long
    Dim np As Long, nPt As Long
    Dim v() As Long, nv As Long
    Dim minHx As Long, maxHx As Long, minHy As Long, maxHy As Long
    Dim haveCut As Boolean
    Dim offX As Long, offY As Long, w As Long, h As Long
    Dim isCirc As Boolean
    Dim xMin As Long, xMax As Long, yMin As Long, yMax As Long
    Dim body As String, seg As String, rep As Long

    hp = Replace(hp, vbCr, "")
    hp = Replace(hp, vbLf, "")
    cmds = Split(hp, ";")

    ReDim px(0 To 1000): ReDim py(0 To 1000)
    ReDim ps(0 To 100): ReDim pe(0 To 100): ReDim pp(0 To 100)
    np = 0: nPt = 0: pen = 1: isOpen = False

    For i = LBound(cmds) To UBound(cmds)
        c = UCase$(Left$(Trim$(cmds(i)), 2))
        rest = Trim$(Mid$(Trim$(cmds(i)), 3))
        If c = "SP" Then
            pen = CLng(Val(rest))
            isOpen = False
        ElseIf c = "PU" Or c = "PD" Then
            rest = Replace(rest, ",", " ")
            tk = Split(rest, " ")
            nv = 0
            ReDim v(0 To UBound(tk) + 1)
            For j = 0 To UBound(tk)
                If Len(tk(j)) > 0 Then
                    v(nv) = CLng(Val(tk(j)))
                    nv = nv + 1
                End If
            Next j
            If c = "PU" Then
                isOpen = False
                If nv >= 2 Then
                    If np > UBound(ps) Then
                        ReDim Preserve ps(0 To np * 2): ReDim Preserve pe(0 To np * 2): ReDim Preserve pp(0 To np * 2)
                    End If
                    If nPt + 1 > UBound(px) Then
                        ReDim Preserve px(0 To nPt * 2 + 2): ReDim Preserve py(0 To nPt * 2 + 2)
                    End If
                    ps(np) = nPt: pp(np) = pen
                    px(nPt) = v(nv - 2): py(nPt) = v(nv - 1)
                    nPt = nPt + 1
                    pe(np) = nPt - 1
                    np = np + 1
                    isOpen = True
                End If
            ElseIf isOpen Then
                For k = 0 To nv - 2 Step 2
                    If nPt + 1 > UBound(px) Then
                        ReDim Preserve px(0 To nPt * 2 + 2): ReDim Preserve py(0 To nPt * 2 + 2)
                    End If
                    px(nPt) = v(k): py(nPt) = v(k + 1)
                    nPt = nPt + 1
                Next k
                pe(np - 1) = nPt - 1
            End If
        End If
    Next i

    ' ---- khung bao cua cac duong cat (khong tinh SP8) ----
    For i = 0 To np - 1
        If pe(i) > ps(i) And pp(i) <> 8 Then
            For k = ps(i) To pe(i)
                If Not haveCut Then
                    minHx = px(k): maxHx = px(k): minHy = py(k): maxHy = py(k)
                    haveCut = True
                Else
                    If px(k) < minHx Then minHx = px(k)
                    If px(k) > maxHx Then maxHx = px(k)
                    If py(k) < minHy Then minHy = py(k)
                    If py(k) > maxHy Then maxHy = py(k)
                End If
            Next k
        End If
    Next i

    If Not haveCut Then
        QR4Marks_HpglToMyCut_V20 = ""
        Exit Function
    End If

    ' ---- tim tam cac mark (vong tron SP8 khep kin) de neo toa do vao mark ----
    Dim nM As Long
    Dim mmxMin As Long, mmxMax As Long, mmyMin As Long, mmyMax As Long
    Dim cxm As Long, cym As Long
    nM = 0
    For i = 0 To np - 1
        If pe(i) > ps(i) And pp(i) = 8 Then
            If pe(i) - ps(i) + 1 >= 12 And px(ps(i)) = px(pe(i)) And py(ps(i)) = py(pe(i)) Then
                xMin = px(ps(i)): xMax = xMin: yMin = py(ps(i)): yMax = yMin
                For k = ps(i) To pe(i)
                    If px(k) < xMin Then xMin = px(k)
                    If px(k) > xMax Then xMax = px(k)
                    If py(k) < yMin Then yMin = py(k)
                    If py(k) > yMax Then yMax = py(k)
                Next k
                If Abs((xMax - xMin) - (yMax - yMin)) <= 2 Then
                    cxm = (xMin + xMax) \ 2
                    cym = (yMin + yMax) \ 2
                    If nM = 0 Then
                        mmxMin = cxm: mmxMax = cxm: mmyMin = cym: mmyMax = cym
                    Else
                        If cxm < mmxMin Then mmxMin = cxm
                        If cxm > mmxMax Then mmxMax = cxm
                        If cym < mmyMin Then mmyMin = cym
                        If cym > mmyMax Then mmyMax = cym
                    End If
                    nM = nM + 1
                End If
            End If
        End If
    Next i

    ' goc toa do: co mark -> tam cac mark; khong mark -> khung bao cac duong cat
    Dim oyMin As Long, oxMax As Long, wTb As Long, hTb As Long
    Dim hdr As String
    If nM >= 2 Then
        oyMin = mmyMin: oxMax = mmxMax
        wTb = (mmyMax - mmyMin) - 1
        hTb = (mmxMax - mmxMin) - 1
        hdr = "CR;SC1;MN4;TB25;" & CStr(wTb) & "," & CStr(hTb) & ";CT1;" & Space$(1025) & "IN;PA;"
    Else
        oyMin = minHy: oxMax = maxHx
        wTb = maxHy - minHy
        hdr = "CR;IN;PA;"
    End If

    Dim cand() As Long, nCand As Long, revP() As Boolean, ci As Long
    ReDim cand(0 To np): ReDim revP(0 To np)
    nCand = 0
    For i = 0 To np - 1
        If pe(i) > ps(i) And pp(i) <> 8 Then
            cand(nCand) = i
            nCand = nCand + 1
        End If
    Next i
    If ordMode <> 0 Or ordIns Then QR4Marks_CutOrder_V20 px, py, ps, pe, cand, nCand, revP, ordMode, ordIns, ORD_BAND_V20, maxHy

    Dim parts() As String, np2 As Long
    Dim xx As Long, yy As Long
    ReDim parts(0 To nPt + nCand + 8)
    np2 = 0
    parts(np2) = hdr: np2 = np2 + 1
    For ci = 0 To nCand - 1
        i = cand(ci)
        If revP(i) Then
            xx = py(pe(i)) - oyMin + 1: yy = oxMax - px(pe(i))
        Else
            xx = py(ps(i)) - oyMin + 1: yy = oxMax - px(ps(i))
        End If
        parts(np2) = "PU" & CStr(xx) & "," & CStr(yy) & ";PD" & CStr(xx) & "," & CStr(yy) & ";": np2 = np2 + 1
        If revP(i) Then
            For k = pe(i) - 1 To ps(i) Step -1
                parts(np2) = "PD" & CStr(py(k) - oyMin + 1) & "," & CStr(oxMax - px(k)) & ";": np2 = np2 + 1
            Next k
        Else
            For k = ps(i) + 1 To pe(i)
                parts(np2) = "PD" & CStr(py(k) - oyMin + 1) & "," & CStr(oxMax - px(k)) & ";": np2 = np2 + 1
            Next k
        End If
    Next ci
    parts(np2) = "PU" & CStr(wTb) & ",0;!PG;": np2 = np2 + 1
    ReDim Preserve parts(0 To np2 - 1)
    QR4Marks_HpglToMyCut_V20 = Join(parts, "")
End Function

Private Sub QR4Marks_ConvertMyCutFile_V20(ByVal rawPath As String, ByVal outPath As String, _
                                          Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False)
    Dim ff As Integer
    Dim txt As String
    Dim res As String

    ff = FreeFile
    Open rawPath For Binary Access Read As #ff
    txt = Space$(LOF(ff))
    Get #ff, , txt
    Close #ff

    On Error Resume Next
    Kill rawPath
    On Error GoTo 0

    res = QR4Marks_HpglToMyCut_V20(txt, ordMode, ordIns)
    If Len(res) = 0 Then
        Err.Raise vbObjectError + 513, "ConvertMyCut", VN("Kh\u00f4ng c\u00f3 \u0111\u01b0\u1eddng c\u1eaft (SP kh\u00e1c 8) trong v\u00f9ng ch\u1ecdn.")
    End If

    ff = FreeFile
    Open outPath For Output As #ff
    Print #ff, res;
    Close #ff
End Sub

' kiem thu: doi 1 file PLT tho thanh PLT MyCut (khong xoa file tho)
Public Sub QR4Marks_MyCutFromFile_V20(ByVal rawFile As String, ByVal outPlt As String, _
                                      Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False)
    Dim tmp As String
    tmp = Environ$("TEMP") & "\ovqr_mycut_tmp.plt"
    FileCopy rawFile, tmp
    QR4Marks_ConvertMyCutFile_V20 tmp, outPlt, ordMode, ordIns
End Sub

Private Function QR4Marks_SwpSeg_V20(px() As Long, py() As Long, ByVal a As Long, ByVal b As Long, _
                                     ByVal offX As Long, ByVal offY As Long, Optional ByVal rev As Boolean = False) As String
    Dim k As Long
    Dim s As String
    If rev Then
        s = "M" & CStr(-py(b) + offX) & "," & CStr(px(b) + offY) & " K"
        For k = b - 1 To a Step -1
            If k < b - 1 Then s = s & ","
            s = s & CStr(-py(k) + offX) & "," & CStr(px(k) + offY)
        Next k
    Else
        s = "M" & CStr(-py(a) + offX) & "," & CStr(px(a) + offY) & " K"
        For k = a + 1 To b
            If k > a + 1 Then s = s & ","
            s = s & CStr(-py(k) + offX) & "," & CStr(px(k) + offY)
        Next k
    End If
    QR4Marks_SwpSeg_V20 = s
End Function

Private Sub QR4Marks_ConvertPltFile_V20(ByVal rawPath As String, ByVal outPath As String, ByVal bc As Long, ByVal skipArrow As Boolean, _
                                        Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False)

    Dim ff As Integer
    Dim txt As String
    Dim res As String

    ff = FreeFile
    Open rawPath For Binary Access Read As #ff
    txt = Space$(LOF(ff))
    Get #ff, , txt
    Close #ff

    On Error Resume Next
    Kill rawPath
    On Error GoTo 0

    res = QR4Marks_HpglToSwp_V20(txt, bc, skipArrow, ordMode, ordIns)
    If Len(res) = 0 Then
        Err.Raise vbObjectError + 513, "ConvertPlt", VN("Kh\u00f4ng c\u00f3 \u0111\u01b0\u1eddng c\u1eaft (SP kh\u00e1c 8) trong v\u00f9ng ch\u1ecdn.")
    End If

    ff = FreeFile
    Open outPath For Output As #ff
    Print #ff, res;
    Close #ff
End Sub

Private Function SafeFileNameV20(ByVal s As String) As String

    Dim badChars As Variant
    Dim i As Long

    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    For i = LBound(badChars) To UBound(badChars)
        s = Replace$(s, CStr(badChars(i)), "_")
    Next i

    SafeFileNameV20 = Trim$(s)
End Function


Public Sub QR4Marks_CreateFromForm_V20(ByVal f As Object)

    Dim doc As Document
    Dim lyr As Layer
    Dim target As ShapeRange

    Dim bx As Double
    Dim by As Double
    Dim bw As Double
    Dim bh As Double
    Dim oldUnit As cdrUnit

    Dim qrSize As Double
    Dim qrOffX As Double
    Dim qrOffY As Double
    Dim markDia As Double
    Dim markOffX As Double
    Dim markOffY As Double

    Dim qr As Shape
    Dim markGroup As Shape
    Dim allGroup As Shape
    Dim srMarks As New ShapeRange
    Dim srMade As New ShapeRange
    Dim srExport As New ShapeRange

    Dim radius As Double
    Dim qx As Double
    Dim qy As Double
    Dim qrText As String
    Dim commandStarted As Boolean

    ' V20 - ma vach SWPBarCode
    Dim bcValue As Long
    Dim bcHoriz As Boolean
    Dim bcMarkType As Long
    Dim swpMark As Shape
    Dim sh As Shape
    Dim fLeft As Double
    Dim fRight As Double
    Dim fTop As Double
    Dim fBottom As Double
    Dim bcShape As Shape
    Dim bcGroup As Shape
    Dim bcGroupedWithMark As Boolean
    Dim markID As Long
    Dim srBC As ShapeRange
    Dim arrowY As Double
    Dim bcx As Double
    Dim bcy As Double
    Dim bcw As Double
    Dim bch As Double
    Dim nextBC As Long

    On Error GoTo EH

    If Documents.Count = 0 Then
        QR4Marks_Msg_V20 VN("Ch\u01b0a c\u00f3 t\u00e0i li\u1ec7u CorelDRAW."), vbExclamation
        Exit Sub
    End If

    If ActiveSelectionRange.Count = 0 Then
        QR4Marks_Msg_V20 VN("H\u00e3y CH\u1eccN \u0111\u1ed1i t\u01b0\u1ee3ng c\u1ea7n \u0111\u1eb7t QR + 4 mark tr\u01b0\u1edbc."), vbExclamation, VN("QR + 4 Mark")
        Exit Sub
    End If

    Set doc = ActiveDocument
    Set lyr = ActiveLayer
    Set target = ActiveSelectionRange

    oldUnit = doc.Unit
    doc.Unit = cdrMillimeter

    target.GetBoundingBox bx, by, bw, bh, True

    qrSize = NumValueV20(f.txtQRSize.Value, VN("K\u00edch th\u01b0\u1edbc QR"))
    qrOffX = NumValueV20(f.txtQROffX.Value, "QR X")
    qrOffY = NumValueV20(f.txtQROffY.Value, "QR Y")

    markDia = NumValueV20(f.txtMarkDia.Value, VN("\u0110\u01b0\u1eddng k\u00ednh mark"))
    markOffX = NumValueV20(f.txtMarkOffX.Value, "Offset X")
    markOffY = NumValueV20(f.txtMarkOffY.Value, "Offset Y")

    qrText = Trim$(CStr(f.txtCode.Value))

    If f.chkQR.Value Then

        If Len(qrText) = 0 Then
            QR4Marks_Msg_V20 VN("M\u00e3 QR \u0111ang tr\u1ed1ng."), vbExclamation, "QR"
            GoTo CleanExit
        End If

        If Not QRTextSupportedV20(qrText) Then
            QR4Marks_Msg_V20 VN("V17 h\u1ed7 tr\u1ee3 m\u00e3 QR t\u1ed1i \u0111a 17 k\u00fd t\u1ef1 ASCII.") & vbCrLf & _
                   VN("M\u00e3 hi\u1ec7n t\u1ea1i d\u00e0i h\u01a1n 17 k\u00fd t\u1ef1 ho\u1eb7c c\u00f3 k\u00fd t\u1ef1 Unicode."), _
                   vbExclamation, "QR"
            GoTo CleanExit
        End If

        If qrSize <= 0 Then
            QR4Marks_Msg_V20 VN("K\u00edch th\u01b0\u1edbc QR ph\u1ea3i > 0."), vbExclamation
            GoTo CleanExit
        End If

        If qrSize > bw Or qrSize > bh Then
            QR4Marks_Msg_V20 VN("QR l\u1edbn h\u01a1n \u0111\u1ed1i t\u01b0\u1ee3ng \u0111ang ch\u1ecdn."), vbExclamation
            GoTo CleanExit
        End If
    End If

    If f.chkMarks.Value Then

        If markDia <= 0 Then
            QR4Marks_Msg_V20 VN("\u0110\u01b0\u1eddng k\u00ednh mark ph\u1ea3i > 0."), vbExclamation
            GoTo CleanExit
        End If

        If markDia + 2 * markOffX > bw Then
            QR4Marks_Msg_V20 VN("Mark/Offset X qu\u00e1 l\u1edbn so v\u1edbi \u0111\u1ed1i t\u01b0\u1ee3ng."), vbExclamation
            GoTo CleanExit
        End If

        If markDia + 2 * markOffY > bh Then
            QR4Marks_Msg_V20 VN("Mark/Offset Y qu\u00e1 l\u1edbn so v\u1edbi \u0111\u1ed1i t\u01b0\u1ee3ng."), vbExclamation
            GoTo CleanExit
        End If
    End If

    ' ===== V20: KIEM TRA MA VACH SWPBarCode =====
    If f.chkBarcode.Value Then

        bcValue = QR4Marks_BarcodeValue_V20(CStr(f.txtBCValue.Value))

        If bcValue < 1 Or bcValue > 9999 Then
            QR4Marks_Msg_V20 VN("S\u1ed1 m\u00e3 v\u1ea1ch ph\u1ea3i t\u1eeb 0001 \u0111\u1ebfn 9999 (t\u1ed1i \u0111a 4 ch\u1eef s\u1ed1).") & vbCrLf & _
                   VN("B\u1ea5m 'Ng\u1eabu nhi\u00ean' \u0111\u1ec3 t\u1ea1o s\u1ed1 m\u1edbi."), vbExclamation, VN("M\u00c3 V\u1ea0CH")
            GoTo CleanExit
        End If

        ' Lenh cat SWPcut chi lay 1 ma vach dau tien tim thay ->
        ' canh bao neu vung chon da co SWPBarCode.
        Dim oldBCList As New Collection
        For Each sh In target
            QR4Marks_FindBarcodeRecursive_V20 sh, oldBCList
        Next sh

        If oldBCList.Count > 0 Then
            If QR4Marks_Msg_V20(VN("V\u00f9ng ch\u1ecdn \u0110\u00c3 C\u00d3 m\u00e3 v\u1ea1ch: ") & CStr(oldBCList.Item(1).Name) & vbCrLf & vbCrLf & _
                      VN("SignWorkPro ch\u1ec9 \u0111\u1ecdc 1 m\u00e3 v\u1ea1ch trong v\u00f9ng ch\u1ecdn.") & vbCrLf & _
                      VN("V\u1eabn t\u1ea1o th\u00eam m\u00e3 v\u1ea1ch ") & Format$(bcValue, "0000") & "?", _
                      vbYesNo + vbExclamation, VN("M\u00c3 V\u1ea0CH")) <> vbYes Then
                GoTo CleanExit
            End If
        End If

        bcHoriz = Not CBool(f.optBCV.Value)
        bcMarkType = 0

        ' Neu vung chon co SWPMark (mark cua SignWorkPro) thi bam theo mark,
        ' giong het SWPAddBarCode. Neu khong, bam theo khung doi tuong.
        For Each sh In target
            Set swpMark = QR4Marks_FindSWPMarkRecursive_V20(sh)
            If Not swpMark Is Nothing Then Exit For
        Next sh

        If Not swpMark Is Nothing Then
            fLeft = swpMark.LeftX
            fRight = swpMark.RightX
            fTop = swpMark.TopY
            fBottom = swpMark.BottomY
            If Mid$(swpMark.Name, 9, 2) = "T1" Then bcMarkType = 1
        Else
            fLeft = bx
            fRight = bx + bw
            fTop = by + bh
            fBottom = by
        End If

        If bcHoriz Then
            If fRight - fLeft < BC_MIN_LEN_V20 Then
                QR4Marks_Msg_V20 VN("Chi\u1ec1u NGANG c\u1ee7a ") & IIf(swpMark Is Nothing, VN("\u0111\u1ed1i t\u01b0\u1ee3ng"), "SWPMark") & _
                       VN(" nh\u1ecf h\u01a1n ") & CStr(BC_MIN_LEN_V20) & VN(" mm, kh\u00f4ng \u0111\u1ee7 cho m\u00e3 v\u1ea1ch.") & vbCrLf & _
                       VN("H\u00e3y ch\u1ecdn h\u01b0\u1edbng D\u1ecdc ho\u1eb7c \u0111\u1ed1i t\u01b0\u1ee3ng l\u1edbn h\u01a1n."), vbExclamation, VN("M\u00c3 V\u1ea0CH")
                GoTo CleanExit
            End If
        Else
            If fTop - fBottom < BC_MIN_LEN_V20 Then
                QR4Marks_Msg_V20 VN("Chi\u1ec1u D\u1eccC c\u1ee7a ") & IIf(swpMark Is Nothing, VN("\u0111\u1ed1i t\u01b0\u1ee3ng"), "SWPMark") & _
                       VN(" nh\u1ecf h\u01a1n ") & CStr(BC_MIN_LEN_V20) & VN(" mm, kh\u00f4ng \u0111\u1ee7 cho m\u00e3 v\u1ea1ch.") & vbCrLf & _
                       VN("H\u00e3y ch\u1ecdn h\u01b0\u1edbng Ngang ho\u1eb7c \u0111\u1ed1i t\u01b0\u1ee3ng l\u1edbn h\u01a1n."), vbExclamation, VN("M\u00c3 V\u1ea0CH")
                GoTo CleanExit
            End If
        End If
    End If

    doc.BeginCommandGroup "ONG VIET - QR + 4 MARK V9"
    commandStarted = True

    ' QR
    If f.chkQR.Value Then

        If f.optCenter.Value Then
            qx = bx + (bw - qrSize) / 2
            qy = by + (bh - qrSize) / 2

        ElseIf f.optTL.Value Then
            qx = bx + qrOffX
            qy = by + bh - qrOffY - qrSize

        ElseIf f.optTR.Value Then
            qx = bx + bw - qrOffX - qrSize
            qy = by + bh - qrOffY - qrSize

        ElseIf f.optBL.Value Then
            qx = bx + qrOffX
            qy = by + qrOffY

        ElseIf f.optBR.Value Then
            qx = bx + bw - qrOffX - qrSize
            qy = by + qrOffY

        Else
            qx = bx + qrOffX
            qy = by + qrOffY
        End If

        Set qr = CreateQRCodeVectorV20(lyr, qx, qy, qrSize, qrText)
        qr.Name = "QRDATA_" & qrText
        srMade.Add qr
    End If

    ' MARK
    If f.chkMarks.Value Then

        radius = markDia / 2

        If f.chkTL.Value Then
            srMarks.Add MakeBlackCircleV20(lyr, bx + markOffX + radius, by + bh - markOffY - radius, radius, "MARK_TL")
        End If

        If f.chkTR.Value Then
            srMarks.Add MakeBlackCircleV20(lyr, bx + bw - markOffX - radius, by + bh - markOffY - radius, radius, "MARK_TR")
        End If

        If f.chkBL.Value Then
            srMarks.Add MakeBlackCircleV20(lyr, bx + markOffX + radius, by + markOffY + radius, radius, "MARK_BL")
        End If

        If f.chkBR.Value Then
            srMarks.Add MakeBlackCircleV20(lyr, bx + bw - markOffX - radius, by + markOffY + radius, radius, "MARK_BR")
        End If

        If srMarks.Count > 0 Then

            If f.chkGroupMarks.Value Then
                Set markGroup = srMarks.Group
                markGroup.Name = "QR_4_MARKS"
                srMade.Add markGroup
            Else
                AddRangeToRangeV20 srMade, srMarks
            End If

        End If
    End If


    ' ===== V20: MA VACH SWPBarCode =====
    If f.chkBarcode.Value Then

        Set bcShape = CreateSWPBarcodeV20(lyr, fLeft, fTop, bcMarkType, bcHoriz, bcValue)
        bcShape.GetBoundingBox bcx, bcy, bcw, bch, False

        ' Giong SWPAddBarCode: nhom ma vach voi SWPMark (chi khi mark nam
        ' truc tiep trong vung chon, khong nam trong group khac).
        bcGroupedWithMark = False

        If Not swpMark Is Nothing Then
            Dim markIsTop As Boolean
            markIsTop = False

            On Error Resume Next
            markIsTop = (swpMark.ParentGroup Is Nothing)
            If Err.Number <> 0 Then markIsTop = False
            Err.Clear

            If markIsTop Then
                markID = swpMark.StaticID
                If Err.Number <> 0 Then markIsTop = False
                Err.Clear
            End If

            If markIsTop Then
                Set srBC = New ShapeRange
                srBC.Add swpMark
                srBC.Add bcShape
                Set bcGroup = srBC.Group
                If Err.Number = 0 Then
                    If Not bcGroup Is Nothing Then bcGroupedWithMark = True
                End If
                Err.Clear
            End If
            On Error GoTo EH
        End If

        If Not bcGroupedWithMark Then
            srMade.Add bcShape
        End If
    End If


    ' MUI TEN CHI HUONG - GIUA CANH TREN, dinh tam giac huong LEN TREN
    ' V20: neu ma vach nam de len cho mui ten thi dua mui ten len tren ma vach.
    ' V20: CHI tao mui ten khi dang tao mark (QR / ma vach don le khong co mui ten).
    Dim dirArrow As Shape
    If f.chkMarks.Value Then
    arrowY = by + bh + DIR_ARROW_GAP_V20 + DIR_ARROW_SIZE_V20 / 2

    If Not bcShape Is Nothing Then
        If (bx + bw / 2 + DIR_ARROW_SIZE_V20 / 2 > bcx) And _
           (bx + bw / 2 - DIR_ARROW_SIZE_V20 / 2 < bcx + bcw) And _
           (arrowY + DIR_ARROW_SIZE_V20 / 2 > bcy) And _
           (arrowY - DIR_ARROW_SIZE_V20 / 2 < bcy + bch) Then
            arrowY = bcy + bch + DIR_ARROW_GAP_V20 + DIR_ARROW_SIZE_V20 / 2
        End If
    End If

    Set dirArrow = CreateDirectionArrowV20(lyr, bx + bw / 2, arrowY, DIR_ARROW_SIZE_V20)
    dirArrow.Name = "DIR_ARROW_TOP_CENTER"
    srMade.Add dirArrow
    End If

    If f.chkGroupAll.Value And srMade.Count > 1 Then
        Set allGroup = srMade.Group
        allGroup.Name = "QR_PLUS_MARKS"
    End If

    ' Chon DOI TUONG GOC + tat ca QR/MARK/MUI TEN de nut XUAT PLT
    ' xuat dung toan bo bo cuc vua tao.
    If bcGroupedWithMark Then
        ' SWPMark da vao group voi ma vach -> chon group thay cho mark.
        For Each sh In target
            If sh.StaticID <> markID Then srExport.Add sh
        Next sh
        srExport.Add bcGroup
    Else
        AddRangeToRangeV20 srExport, target
    End If

    If Not allGroup Is Nothing Then
        srExport.Add allGroup
    Else
        AddRangeToRangeV20 srExport, srMade
    End If

    If srExport.Count > 0 Then
        srExport.CreateSelection
    End If

    doc.EndCommandGroup
    commandStarted = False

    ' V20: tu tang so ma vach cho lan tao tiep theo (9999 -> 0001).
    If Not bcShape Is Nothing Then
        If f.chkBCAutoInc.Value Then
            nextBC = bcValue + 1
            If nextBC > 9999 Then nextBC = 1
            f.txtBCValue.Value = Format$(nextBC, "0000")
        End If
    End If

    doc.Unit = oldUnit
    ActiveWindow.Refresh
    Exit Sub

CleanExit:
    On Error Resume Next
    If commandStarted Then doc.EndCommandGroup
    doc.Unit = oldUnit
    Exit Sub

EH:
    Dim msg As String

    msg = VN("L\u1ed7i ") & Err.Number & ": " & Err.Description

    On Error Resume Next
    If commandStarted Then doc.EndCommandGroup
    If Not doc Is Nothing Then doc.Unit = oldUnit

    QR4Marks_Msg_V20 msg, vbCritical, VN("T\u1ea1o \u0111i\u1ec3m nh\u1eadn di\u1ec7n th\u00f4ng minh")
End Sub



Private Function CreateDirectionArrowV20(ByVal lyr As Layer, _
                                        ByVal cx As Double, _
                                        ByVal cy As Double, _
                                        ByVal arrowSize As Double) As Shape

    Dim s As Shape

    On Error GoTo Fallback

    Set s = lyr.CreatePolygon2(cx, cy, arrowSize / 2, 3, 0)
    s.Fill.UniformColor.RGBAssign 0, 0, 0
    s.Outline.SetNoOutline
    Set CreateDirectionArrowV20 = s
    Exit Function

Fallback:
    ' Neu CreatePolygon2 khong ho tro tren may, dung 3 doan thang tao mui ten tam giac.
    Dim l1 As Shape, l2 As Shape, l3 As Shape
    Dim sr As New ShapeRange
    Dim halfW As Double
    Dim h As Double

    halfW = arrowSize / 2
    h = arrowSize

    Set l1 = lyr.CreateLineSegment(cx - halfW, cy - h / 2, cx, cy + h / 2)
    Set l2 = lyr.CreateLineSegment(cx, cy + h / 2, cx + halfW, cy - h / 2)
    Set l3 = lyr.CreateLineSegment(cx + halfW, cy - h / 2, cx - halfW, cy - h / 2)

    sr.Add l1
    sr.Add l2
    sr.Add l3

    Set CreateDirectionArrowV20 = sr.Group
End Function


Private Function QRTextSupportedV20(ByVal qrText As String) As Boolean

    Dim i As Long
    Dim c As Long

    If Len(qrText) < 1 Or Len(qrText) > 17 Then
        QRTextSupportedV20 = False
        Exit Function
    End If

    For i = 1 To Len(qrText)
        c = AscW(Mid$(qrText, i, 1))
        If c < 0 Or c > 255 Then
            QRTextSupportedV20 = False
            Exit Function
        End If
    Next i

    QRTextSupportedV20 = True
End Function


Private Function CreateQRCodeVectorV20(ByVal lyr As Layer, _
                                       ByVal x0 As Double, _
                                       ByVal y0 As Double, _
                                       ByVal qrSize As Double, _
                                       ByVal qrText As String) As Shape

    ' QR Code Version 1-L, Byte mode
    ' Capacity used here: 1..17 single-byte characters.
    ' Mask pattern: 0
    ' Error correction: L (7 ECC codewords)

    Dim modules() As Integer
    Dim funcs() As Boolean
    ReDim modules(0 To 20, 0 To 20)
    ReDim funcs(0 To 20, 0 To 20)

    Dim x As Long
    Dim y As Long
    Dim i As Long
    Dim dx As Long
    Dim dy As Long
    Dim xx As Long
    Dim yy As Long
    Dim dark As Boolean

    ' -1 = unset
    For y = 0 To 20
        For x = 0 To 20
            modules(x, y) = -1
            funcs(x, y) = False
        Next x
    Next y

    ' Finder patterns + separators
    QRDrawFinderV20 modules, funcs, 0, 0
    QRDrawFinderV20 modules, funcs, 14, 0
    QRDrawFinderV20 modules, funcs, 0, 14

    ' Timing patterns
    For i = 8 To 12
        QRSetFunctionV20 modules, funcs, 6, i, ((i Mod 2) = 0)
        QRSetFunctionV20 modules, funcs, i, 6, ((i Mod 2) = 0)
    Next i

    ' Reserve format information areas
    For i = 0 To 5
        QRSetFunctionV20 modules, funcs, 8, i, False
    Next i

    QRSetFunctionV20 modules, funcs, 8, 7, False
    QRSetFunctionV20 modules, funcs, 8, 8, False
    QRSetFunctionV20 modules, funcs, 7, 8, False

    For i = 9 To 14
        QRSetFunctionV20 modules, funcs, 14 - i, 8, False
    Next i

    For i = 0 To 7
        QRSetFunctionV20 modules, funcs, 20 - i, 8, False
    Next i

    For i = 8 To 14
        QRSetFunctionV20 modules, funcs, 8, 6 + i, False
    Next i

    ' Fixed dark module
    QRSetFunctionV20 modules, funcs, 8, 13, True

    ' Build data + ECC codewords
    Dim codewords() As Long
    codewords = QRBuildCodewordsV20(qrText)

    ' Place bits, zig-zag, mask 0
    Dim bitIndex As Long
    Dim rightCol As Long
    Dim upward As Boolean
    Dim vert As Long
    Dim j As Long
    Dim bitValue As Long
    Dim invertMask As Boolean

    bitIndex = 0
    rightCol = 20
    upward = True

    Do While rightCol >= 1

        If rightCol = 6 Then rightCol = 5

        For vert = 0 To 20

            If upward Then
                y = 20 - vert
            Else
                y = vert
            End If

            For j = 0 To 1
                x = rightCol - j

                If Not funcs(x, y) Then

                    bitValue = QRCodewordBitV20(codewords, bitIndex)
                    bitIndex = bitIndex + 1

                    invertMask = (((x + y) Mod 2) = 0)

                    If invertMask Then
                        bitValue = bitValue Xor 1
                    End If

                    modules(x, y) = bitValue
                End If
            Next j
        Next vert

        upward = Not upward
        rightCol = rightCol - 2
    Loop

    ' Format information: ECL=L (01), mask=0
    QRDrawFormatV20 modules, funcs

    ' Draw black modules as Corel vector rectangles
    Dim moduleSize As Double
    Dim px As Double
    Dim py As Double
    Dim s As Shape
    Dim sr As New ShapeRange

    moduleSize = qrSize / 21#

    For y = 0 To 20
        For x = 0 To 20

            If modules(x, y) = 1 Then

                px = x0 + x * moduleSize
                py = y0 + (20 - y) * moduleSize

                Set s = lyr.CreateRectangle2(px, py, moduleSize, moduleSize)
                s.Fill.UniformColor.RGBAssign 0, 0, 0
                s.Outline.SetNoOutline
                sr.Add s
            End If
        Next x
    Next y

    If sr.Count = 0 Then
        Set CreateQRCodeVectorV20 = Nothing
    Else
        Set CreateQRCodeVectorV20 = sr.Group
    End If
End Function


Private Sub QRDrawFinderV20(ByRef modules() As Integer, _
                            ByRef funcs() As Boolean, _
                            ByVal leftX As Long, _
                            ByVal topY As Long)

    Dim dx As Long
    Dim dy As Long
    Dim x As Long
    Dim y As Long
    Dim dark As Boolean

    For dy = -1 To 7
        For dx = -1 To 7

            x = leftX + dx
            y = topY + dy

            If x >= 0 And x <= 20 And y >= 0 And y <= 20 Then

                dark = False

                If dx >= 0 And dx <= 6 And dy >= 0 And dy <= 6 Then
                    If dx = 0 Or dx = 6 Or dy = 0 Or dy = 6 Then
                        dark = True
                    ElseIf dx >= 2 And dx <= 4 And dy >= 2 And dy <= 4 Then
                        dark = True
                    End If
                End If

                QRSetFunctionV20 modules, funcs, x, y, dark
            End If
        Next dx
    Next dy
End Sub


Private Sub QRSetFunctionV20(ByRef modules() As Integer, _
                             ByRef funcs() As Boolean, _
                             ByVal x As Long, _
                             ByVal y As Long, _
                             ByVal dark As Boolean)

    If dark Then
        modules(x, y) = 1
    Else
        modules(x, y) = 0
    End If

    funcs(x, y) = True
End Sub


Private Function QRBuildCodewordsV20(ByVal qrText As String) As Long()

    Dim bits As String
    Dim i As Long
    Dim v As Long

    bits = ""

    ' Byte mode = 0100
    QRAppendBitsV20 bits, 4, 4

    ' Version 1 byte-mode character count = 8 bits
    QRAppendBitsV20 bits, Len(qrText), 8

    For i = 1 To Len(qrText)
        v = AscW(Mid$(qrText, i, 1))
        If v < 0 Then v = v + 65536
        QRAppendBitsV20 bits, v And 255, 8
    Next i

    ' Version 1-L has 19 data codewords = 152 data bits
    Dim capacityBits As Long
    capacityBits = 152

    For i = 1 To 4
        If Len(bits) < capacityBits Then bits = bits & "0"
    Next i

    Do While (Len(bits) Mod 8) <> 0
        bits = bits & "0"
    Loop

    Dim data(0 To 18) As Long
    Dim dataCount As Long
    Dim p As Long
    Dim b As Long
    Dim k As Long

    dataCount = 0
    p = 1

    Do While p <= Len(bits)

        b = 0

        For k = 0 To 7
            b = b * 2

            If Mid$(bits, p + k, 1) = "1" Then
                b = b + 1
            End If
        Next k

        data(dataCount) = b
        dataCount = dataCount + 1
        p = p + 8
    Loop

    Dim padToggle As Boolean
    padToggle = False

    Do While dataCount < 19

        If padToggle Then
            data(dataCount) = &H11
        Else
            data(dataCount) = &HEC
        End If

        padToggle = Not padToggle
        dataCount = dataCount + 1
    Loop

    Dim divisor() As Long
    divisor = QRRSGeneratorV20(7)

    Dim ecc() As Long
    ecc = QRRSRemainderV20(data, divisor)

    Dim result(0 To 25) As Long

    For i = 0 To 18
        result(i) = data(i)
    Next i

    For i = 0 To 6
        result(19 + i) = ecc(i)
    Next i

    QRBuildCodewordsV20 = result
End Function


Private Sub QRAppendBitsV20(ByRef bits As String, _
                            ByVal value As Long, _
                            ByVal count As Long)

    Dim i As Long

    For i = count - 1 To 0 Step -1

        If ((value \ CLng(2 ^ i)) And 1) <> 0 Then
            bits = bits & "1"
        Else
            bits = bits & "0"
        End If
    Next i
End Sub


Private Function QRGFMulV20(ByVal x As Long, ByVal y As Long) As Long

    Dim z As Long

    z = 0

    Do While y > 0

        If (y And 1) <> 0 Then
            z = z Xor x
        End If

        y = y \ 2
        x = x * 2

        If x >= 256 Then
            x = x Xor &H11D
        End If
    Loop

    QRGFMulV20 = z
End Function


Private Function QRRSGeneratorV20(ByVal degree As Long) As Long()

    Dim result() As Long
    ReDim result(0 To degree - 1)

    Dim i As Long
    Dim j As Long
    Dim root As Long

    result(degree - 1) = 1
    root = 1

    For i = 0 To degree - 1

        For j = 0 To degree - 1

            result(j) = QRGFMulV20(result(j), root)

            If j + 1 < degree Then
                result(j) = result(j) Xor result(j + 1)
            End If
        Next j

        root = QRGFMulV20(root, 2)
    Next i

    QRRSGeneratorV20 = result
End Function


Private Function QRRSRemainderV20(ByRef data() As Long, _
                                  ByRef divisor() As Long) As Long()

    Dim degree As Long
    Dim result() As Long
    Dim i As Long
    Dim j As Long
    Dim factor As Long

    degree = UBound(divisor) - LBound(divisor) + 1
    ReDim result(0 To degree - 1)

    For i = LBound(data) To UBound(data)

        factor = data(i) Xor result(0)

        For j = 0 To degree - 2
            result(j) = result(j + 1)
        Next j

        result(degree - 1) = 0

        For j = 0 To degree - 1
            result(j) = result(j) Xor QRGFMulV20(divisor(j), factor)
        Next j
    Next i

    QRRSRemainderV20 = result
End Function


Private Function QRCodewordBitV20(ByRef codewords() As Long, _
                                  ByVal bitIndex As Long) As Long

    Dim byteIndex As Long
    Dim bitInByte As Long

    byteIndex = bitIndex \ 8
    bitInByte = 7 - (bitIndex Mod 8)

    If byteIndex > UBound(codewords) Then
        QRCodewordBitV20 = 0
    Else
        QRCodewordBitV20 = (codewords(byteIndex) \ CLng(2 ^ bitInByte)) And 1
    End If
End Function


Private Sub QRDrawFormatV20(ByRef modules() As Integer, _
                            ByRef funcs() As Boolean)

    Dim data5 As Long
    Dim remVal As Long
    Dim fmt As Long
    Dim i As Long
    Dim bitOn As Boolean

    ' Error correction level L = format bits 01.
    ' Mask pattern 0.
    data5 = 8

    remVal = data5 * 1024

    For i = 14 To 10 Step -1

        If ((remVal \ CLng(2 ^ i)) And 1) <> 0 Then
            remVal = remVal Xor (&H537 * CLng(2 ^ (i - 10)))
        End If
    Next i

    fmt = ((data5 * 1024) Or (remVal And 1023)) Xor &H5412

    ' Important:
    ' Older VBA hosts can raise Syntax Error when a function call with
    ' parentheses is used directly as the final argument of a Sub call.
    ' Evaluate the Boolean first, then pass the variable.

    For i = 0 To 5
        bitOn = QRBitV20(fmt, i)
        QRSetFunctionV20 modules, funcs, 8, i, bitOn
    Next i

    bitOn = QRBitV20(fmt, 6)
    QRSetFunctionV20 modules, funcs, 8, 7, bitOn

    bitOn = QRBitV20(fmt, 7)
    QRSetFunctionV20 modules, funcs, 8, 8, bitOn

    bitOn = QRBitV20(fmt, 8)
    QRSetFunctionV20 modules, funcs, 7, 8, bitOn

    For i = 9 To 14
        bitOn = QRBitV20(fmt, i)
        QRSetFunctionV20 modules, funcs, 14 - i, 8, bitOn
    Next i

    For i = 0 To 7
        bitOn = QRBitV20(fmt, i)
        QRSetFunctionV20 modules, funcs, 20 - i, 8, bitOn
    Next i

    For i = 8 To 14
        bitOn = QRBitV20(fmt, i)
        QRSetFunctionV20 modules, funcs, 8, 6 + i, bitOn
    Next i

    QRSetFunctionV20 modules, funcs, 8, 13, True
End Sub


Private Function QRBitV20(ByVal value As Long, ByVal bitIndex As Long) As Boolean

    QRBitV20 = (((value \ CLng(2 ^ bitIndex)) And 1) <> 0)
End Function


Private Function MakeBlackCircleV20(ByVal lyr As Layer, ByVal cx As Double, ByVal cy As Double, ByVal radius As Double, ByVal shapeName As String) As Shape

    Dim s As Shape

    Set s = lyr.CreateEllipse2(cx, cy, radius)
    s.Fill.UniformColor.RGBAssign 0, 0, 0
    s.Outline.SetNoOutline
    s.Name = shapeName

    Set MakeBlackCircleV20 = s
End Function


Private Sub AddRangeToRangeV20(ByVal dest As ShapeRange, ByVal src As ShapeRange)

    Dim i As Long

    For i = 1 To src.Count
        dest.Add src(i)
    Next i
End Sub


Private Function NumValueV20(ByVal v As Variant, ByVal fieldName As String) As Double

    Dim s As String

    s = Trim$(CStr(v))
    s = Replace$(s, ",", ".")

    If Len(s) = 0 Then
        Err.Raise vbObjectError + 900, , fieldName & VN(" \u0111ang tr\u1ed1ng.")
    End If

    If Not IsNumeric(s) And Val(s) = 0 And s <> "0" And s <> "0.0" Then
        Err.Raise vbObjectError + 901, , fieldName & VN(" kh\u00f4ng ph\u1ea3i s\u1ed1.")
    End If

    NumValueV20 = Val(s)
End Function


Private Function AddLabelV20(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    Set AddLabelV20 = c
End Function


Private Function AddTitleV20(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    c.Font.Bold = True
    Set AddTitleV20 = c
End Function


Private Function AddTextV20(ByVal des As Object, ByVal nm As String, ByVal txt As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.TextBox.1", nm, True)
    c.Value = txt
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    Set AddTextV20 = c
End Function


Private Function AddCheckV20(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal val As Boolean) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.CheckBox.1", nm, True)
    c.Caption = cap
    c.Value = val
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    Set AddCheckV20 = c
End Function


Private Function AddOptionV20(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal val As Boolean) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.OptionButton.1", nm, True)
    c.Caption = cap
    c.Value = val
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    Set AddOptionV20 = c
End Function


Private Function AddButtonV20(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.CommandButton.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    Set AddButtonV20 = c
End Function


Private Function AddComboV20(ByVal des As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.ComboBox.1", nm, True)
    c.Style = 2
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    Set AddComboV20 = c
End Function


Private Function AddHintV20(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = des.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    c.Font.Size = 8
    c.ForeColor = &H808080
    Set AddHintV20 = c
End Function


Private Sub AddLineV20(ByVal des As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single)
    ' Duong ke ngan cach giua cac muc (label cao 1).
    Dim c As Object
    Set c = des.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = ""
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = 1
    c.BackColor = &HC0C0C0
    c.BorderStyle = 0
End Sub


Public Sub QR4Marks_RebuildUI_V20()
    ' BUOC 1 cua tao lai giao dien: xoa form cu. VBE khong cho tao lai form cung ten
    ' ngay trong cung lan chay macro, nen sau khi xoa hay chay QR4Marks_SetupUI_V20.
    Dim vbeObj As Object
    Dim prj As Object
    Dim c As Object
    Dim n As Long
    Dim i As Long

    On Error GoTo EH

    Set vbeObj = Application.VBE
    Set prj = QR4Marks_FindOwnProject_V20(vbeObj)
    If prj Is Nothing Then Set prj = vbeObj.ActiveVBProject

    ' Dong form dang mo (neu co) de VBE cho phep xoa.
    On Error Resume Next
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        Unload VBA.UserForms(i)
    Next i
    On Error GoTo EH

    For Each c In prj.VBComponents
        If c.Type = 3 Then
            If StrComp(CStr(c.Name), FORM_NAME_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD2_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD3_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD4_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD5_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD6_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD7_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD8_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD9_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD10_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD11_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD12_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD13_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD14_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD15_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD16_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD17_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD19_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD18_V20, vbTextCompare) = 0 Or _
               StrComp(CStr(c.Name), FORM_NAME_OLD_V20, vbTextCompare) = 0 Then
                prj.VBComponents.Remove c
                n = n + 1
                Exit For
            End If
        End If
    Next c

    ' Xoa them UserForm rong con sot lai tu lan chay loi truoc do.
    For Each c In prj.VBComponents
        If c.Type = 3 Then
            If Left$(CStr(c.Name), 8) = "UserForm" And c.CodeModule.CountOfLines <= 2 Then
                prj.VBComponents.Remove c
                n = n + 1
                Exit For
            End If
        End If
    Next c

    QR4Marks_Msg_V20 VN("\u0110\u00e3 x\u00f3a form c\u0169 (") & CStr(n) & ")." & vbCrLf & vbCrLf & _
           VN("B\u00e2y gi\u1edd h\u00e3y ch\u1ea1y ti\u1ebfp macro QR4Marks_SetupUI_V20 \u0111\u1ec3 d\u1ef1ng giao di\u1ec7n m\u1edbi."), _
           vbInformation, VN("T\u1ea0O L\u1ea0I GIAO DI\u1ec6N")
    Exit Sub

EH:
    QR4Marks_Msg_V20 VN("Kh\u00f4ng x\u00f3a \u0111\u01b0\u1ee3c form c\u0169: ") & Err.Description & vbCrLf & vbCrLf & _
           VN("H\u00e3y x\u00f3a th\u1ee7 c\u00f4ng form frmQR4MarksV20 (chu\u1ed9t ph\u1ea3i -> Remove) r\u1ed3i ch\u1ea1y QR4Marks_SetupUI_V20."), _
           vbCritical, VN("T\u1ea0O L\u1ea0I GIAO DI\u1ec6N")
End Sub


Private Function AddIconButtonV20(ByVal des As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal tip As String) As Object
    ' Nut bieu tuong: ky hieu + chu nho, dung font Segoe UI Symbol.
    Dim c As Object
    Set c = des.Controls.Add("Forms.CommandButton.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = 46
    c.Height = 46
    c.WordWrap = True
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    c.ControlTipText = tip
    Set AddIconButtonV20 = c
End Function


Private Function QR4Marks_IsPvCtl_V20(ByVal nm As String) As Boolean
    ' Dieu khien thuoc khung XEM TRUOC (hien o che do mac dinh, an khi mo Cai dat).
    Select Case nm
        Case "imgPrev", "cboPvSpd", "chkPvTravel", "cboOrder2", "chkOrdIn2", "lblOrd2"
            QR4Marks_IsPvCtl_V20 = True
        Case Else
            QR4Marks_IsPvCtl_V20 = (Left$(nm, 5) = "cmdPv" Or Left$(nm, 5) = "lblPv")
    End Select
End Function

Private Sub QR4Marks_ShowView_V20(ByVal f As Object, ByVal previewMode As Boolean)
    ' Duoi thanh cong cu: hoac khung XEM TRUOC (mac dinh) hoac bang CAI DAT.
    Dim c As Object
    Dim isPv As Boolean
    On Error Resume Next
    For Each c In f.Controls
        If c.Top >= UI_TOP_BODY_V20 Then
            isPv = QR4Marks_IsPvCtl_V20(CStr(c.Name))
            c.Visible = (isPv = previewMode)
        End If
    Next c
End Sub

Public Sub QR4Marks_SetSettingsOpen_V20(ByVal f As Object, ByVal openIt As Boolean)
    ' openIt = True: hien bang cai dat chi tiet. False (mac dinh): hien khung xem truoc duoi thanh cong cu.
    On Error Resume Next
    If openIt Then
        g_PvOpen = False
        g_PvPlaying = False
        QR4Marks_ShowView_V20 f, False
        f.Width = UI_W_BAR_V20
        f.Height = UI_H_FULL_V20
        f.ScrollBars = 2              ' co thanh keo doc khi bang cai dat dai hon man hinh
        f.ScrollHeight = UI_SCROLL_V20
        f.KeepScrollBarsVisible = 0
        f.Tag = "1"
    Else
        f.ScrollTop = 0
        f.ScrollBars = 0
        QR4Marks_ShowView_V20 f, True
        f.Width = UI_W_BAR_V20
        f.Height = UI_H_PV_V20
        g_PvOpen = True
        f.Tag = "0"
    End If
End Sub


Public Sub QR4Marks_QuickRun_V20(ByVal f As Object, ByVal qMode As Long)
    ' Chay nhanh mot chuc nang: tam bat/tat cac o tick roi tra lai nhu cu.
    ' qMode 1 = chi QR, 2 = chi 4 mark, 3 = chi ma vach.
    Dim oQR As Boolean
    Dim oMk As Boolean
    Dim oBC As Boolean

    QR4Marks_SaveSettings_V20 f

    oQR = CBool(f.chkQR.Value)
    oMk = CBool(f.chkMarks.Value)
    oBC = CBool(f.chkBarcode.Value)

    f.chkQR.Value = (qMode = 1)
    f.chkMarks.Value = (qMode = 2)
    f.chkBarcode.Value = (qMode = 3)

    On Error GoTo EH
    QR4Marks_CreateFromForm_V20 f

    f.chkQR.Value = oQR
    f.chkMarks.Value = oMk
    f.chkBarcode.Value = oBC
    QR4Marks_SaveSettings_V20 f
    Exit Sub

EH:
    f.chkQR.Value = oQR
    f.chkMarks.Value = oMk
    f.chkBarcode.Value = oBC
    QR4Marks_Msg_V20 VN("L\u1ed7i ") & Err.Number & ": " & Err.Description, vbCritical, VN("T\u1ea0O NHANH")
End Sub


' ============================================================
' NUT TREN THANH CONG CU (chay nhanh khong can mo bang cai dat)
' ============================================================
Private Sub QR4Marks_BarRun_V20(ByVal which As Long)
    ' which: 0 = tao theo muc da tick, 1 = QR, 2 = Mark, 3 = Ma vach, 4 = Xuat PLT
    Dim f As Object

    On Error GoTo EH

    Set f = QR4Marks_GetForm_V20()
    If f Is Nothing Then Exit Sub
    If Not f.Visible Then f.Show vbModeless

    Select Case which
        Case 0
            QR4Marks_SaveSettings_V20 f
            QR4Marks_CreateFromForm_V20 f
            QR4Marks_SaveSettings_V20 f
        Case 1, 2, 3
            QR4Marks_QuickRun_V20 f, which
        Case 4
            QR4Marks_SaveSettings_V20 f
            QR4Marks_ExportPLT_V20 f
        Case 5
            QR4Marks_SaveSettings_V20 f
            QR4Marks_Stitch_V20 f
    End Select
    Exit Sub

EH:
    QR4Marks_Msg_V20 VN("L\u1ed7i ") & Err.Number & ": " & Err.Description & vbCrLf & _
           VN("N\u1ebfu ch\u01b0a c\u00f3 form, h\u00e3y ch\u1ea1y QR4Marks_SetupUI_V20 tr\u01b0\u1edbc."), _
           vbExclamation, VN("QR4Marks - N\u00daT NHANH")
End Sub

Public Sub QR4Marks_BtnCreate_V20()
    QR4Marks_BarRun_V20 0
End Sub

Public Sub QR4Marks_BtnQR_V20()
    QR4Marks_BarRun_V20 1
End Sub

Public Sub QR4Marks_BtnMark_V20()
    QR4Marks_BarRun_V20 2
End Sub

Public Sub QR4Marks_BtnBarcode_V20()
    QR4Marks_BarRun_V20 3
End Sub

Public Sub QR4Marks_BtnExport_V20()
    QR4Marks_BarRun_V20 4
End Sub

Public Sub QR4Marks_BtnStitch_V20()
    QR4Marks_BarRun_V20 5
End Sub


Private Function QR4Marks_MacroID_V20(ByVal macroName As String) As String
    ' Tra ve "TenProject.TenModule.TenMacro" cho nut tren thanh cong cu.
    Dim prj As Object
    Dim comp As Object
    Dim ln As Long

    Set prj = QR4Marks_FindOwnProject_V20(Application.VBE)
    If prj Is Nothing Then Exit Function

    For Each comp In prj.VBComponents
        If comp.Type = 1 Then
            ln = 0
            On Error Resume Next
            ln = comp.CodeModule.ProcStartLine(macroName, 0)
            On Error GoTo 0
            If ln > 0 Then
                QR4Marks_MacroID_V20 = CStr(prj.Name) & "." & CStr(comp.Name) & "." & macroName
                Exit Function
            End If
        End If
    Next comp
End Function


Private Function QR4Marks_IconNames_V20() As Variant
    QR4Marks_IconNames_V20 = Array("vien", "settings", "create", "qr", "mark", "barcode", "plt", "stitch", "pass")
End Function


Private Function QR4Marks_TipFor_V20(ByVal iconName As String) As String
    Select Case iconName
        Case "vien": QR4Marks_TipFor_V20 = VN("Vi\u1ec1n \u1ea3nh (t\u1ea1o \u0111\u01b0\u1eddng vi\u1ec1n c\u1eaft t\u1eeb \u1ea3nh)")
        Case "settings": QR4Marks_TipFor_V20 = VN("M\u1edf b\u1ea3ng QR4Marks")
        Case "create": QR4Marks_TipFor_V20 = VN("T\u1ea1o QR / mark / m\u00e3 v\u1ea1ch theo c\u00e0i \u0111\u1eb7t")
        Case "qr": QR4Marks_TipFor_V20 = VN("Ch\u1ec9 t\u1ea1o QR vector")
        Case "mark": QR4Marks_TipFor_V20 = VN("Ch\u1ec9 t\u1ea1o 4 \u0111i\u1ec3m nh\u1eadn di\u1ec7n tr\u00f2n")
        Case "barcode": QR4Marks_TipFor_V20 = VN("Ch\u1ec9 t\u1ea1o m\u00e3 v\u1ea1ch m\u00e1y c\u1eaft decal (SWPBarCode)")
        Case "plt": QR4Marks_TipFor_V20 = VN("Xu\u1ea5t PLT (t\u00ean file = m\u00e3 QR)")
        Case "stitch": QR4Marks_TipFor_V20 = VN("\u0110\u1ed5i vector th\u00e0nh \u0111\u01b0\u1eddng may n\u00e9t \u0111\u1ee9t")
        Case "pass": QR4Marks_TipFor_V20 = VN("Chia \u0111i\u1ec3m \u0111\u1ecbnh v\u1ecb (s\u1ed1 pass d\u1ecdc 2 c\u1ea1nh)")
    End Select
End Function


Private Function QR4Marks_IcoB64_V20(ByVal iconName As String) As String
    Select Case iconName
        Case "vien": QR4Marks_IcoB64_V20 = QR4Marks_Ico_vien_V20()
        Case "qr": QR4Marks_IcoB64_V20 = QR4Marks_Ico_qr_V20()
        Case "mark": QR4Marks_IcoB64_V20 = QR4Marks_Ico_mark_V20()
        Case "barcode": QR4Marks_IcoB64_V20 = QR4Marks_Ico_barcode_V20()
        Case "plt": QR4Marks_IcoB64_V20 = QR4Marks_Ico_plt_V20()
        Case "create": QR4Marks_IcoB64_V20 = QR4Marks_Ico_create_V20()
        Case "settings": QR4Marks_IcoB64_V20 = QR4Marks_Ico_settings_V20()
        Case "stitch": QR4Marks_IcoB64_V20 = QR4Marks_Ico_stitch_V20()
        Case "pass": QR4Marks_IcoB64_V20 = QR4Marks_Ico_pass_V20()
    End Select
End Function


Private Function QR4Marks_DecodeB64_V20(ByVal b64 As String) As Byte()
    Dim xml As Object
    Dim node As Object

    Set xml = CreateObject("MSXML2.DOMDocument")
    Set node = xml.createElement("b64")
    node.DataType = "bin.base64"
    node.Text = b64
    QR4Marks_DecodeB64_V20 = node.nodeTypedValue
End Function


Private Function QR4Marks_IconFolder_V20() As String
    ' Icon NHUNG SAN trong macro (base64) -> tu ghi ra thu muc co dinh, khong phu thuoc Downloads/GMS.
    ' File thieu hoac sai kich thuoc se duoc ghi lai moi lan goi.
    Dim dst As String
    Dim names As Variant
    Dim i As Long
    Dim p As String
    Dim bytes() As Byte
    Dim fn As Integer

    dst = Environ$("APPDATA") & "\OngViet"
    On Error Resume Next
    MkDir dst
    dst = dst & "\QR4Marks"
    MkDir dst
    dst = dst & "\icons"
    MkDir dst
    dst = dst & "\"

    names = QR4Marks_IconNames_V20()
    For i = LBound(names) To UBound(names)
        p = dst & "ovqr_" & names(i) & ICON_VER_V20 & ".ico"
        Err.Clear
        bytes = QR4Marks_DecodeB64_V20(QR4Marks_IcoB64_V20(CStr(names(i))))
        If Err.Number = 0 Then
            If Len(Dir$(p)) = 0 Then
                fn = FreeFile
                Open p For Binary Access Write As #fn
                Put #fn, , bytes
                Close #fn
            ElseIf FileLen(p) <> UBound(bytes) + 1 Then
                Kill p
                fn = FreeFile
                Open p For Binary Access Write As #fn
                Put #fn, , bytes
                Close #fn
            End If
        End If
    Next i
    On Error GoTo 0

    QR4Marks_IconFolder_V20 = dst
End Function


Private Function QR4Marks_MacroFor_V20(ByVal iconName As String) As String
    Select Case iconName
        Case "vien": QR4Marks_MacroFor_V20 = "QR4Marks_BtnContour_V20"
        Case "settings": QR4Marks_MacroFor_V20 = "QR4Marks_Show_V20"
        Case "create": QR4Marks_MacroFor_V20 = "QR4Marks_BtnCreate_V20"
        Case "qr": QR4Marks_MacroFor_V20 = "QR4Marks_BtnQR_V20"
        Case "mark": QR4Marks_MacroFor_V20 = "QR4Marks_BtnMark_V20"
        Case "barcode": QR4Marks_MacroFor_V20 = "QR4Marks_BtnBarcode_V20"
        Case "plt": QR4Marks_MacroFor_V20 = "QR4Marks_BtnExport_V20"
        Case "stitch": QR4Marks_MacroFor_V20 = "QR4Marks_BtnStitch_V20"
        Case "pass": QR4Marks_MacroFor_V20 = "QR4Marks_BtnMultiMark_V20"
    End Select
End Function


Private Function QR4Marks_CapFor_V20(ByVal iconName As String) As String
    Select Case iconName
        Case "vien": QR4Marks_CapFor_V20 = VN("Vi\u1ec1n \u1ea3nh")
        Case "settings": QR4Marks_CapFor_V20 = "QR4Marks"
        Case "create": QR4Marks_CapFor_V20 = VN("T\u1ea1o")
        Case "qr": QR4Marks_CapFor_V20 = "QR"
        Case "mark": QR4Marks_CapFor_V20 = "Mark"
        Case "barcode": QR4Marks_CapFor_V20 = VN("M\u00e3 v\u1ea1ch")
        Case "plt": QR4Marks_CapFor_V20 = "PLT"
        Case "stitch": QR4Marks_CapFor_V20 = VN("\u0110\u01b0\u1eddng may")
        Case "pass": QR4Marks_CapFor_V20 = VN("Chia pass")
    End Select
End Function


Public Function QR4Marks_FixIcons_V20(Optional ByVal logPath As String = "") As Long
    ' CORE FIX icon: Corel chi luu ID macro khi nap lai workspace -> nut mat icon / caption / tooltip
    ' (hien icon "macro" mac dinh). Ham nay nhan dien nut theo ten macro (trong caption/tooltip) hoac
    ' theo tooltip chuan, roi dat LAI caption + tooltip + icon cho moi nut tren MOI thanh/Property bar.
    ' Chay tu dong khi Corel khoi dong (ThisMacroStorage) va moi lan mo bang QR4Marks.
    Dim iconDir As String
    Dim names As Variant
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim cb As Object
    Dim ctl As Object
    Dim tip As String
    Dim cap As String
    Dim ip As String
    Dim fixed As Long
    Dim lg As String
    Dim fn As Integer
    Dim nBars As Long
    Dim hit As Boolean

    On Error Resume Next
    iconDir = QR4Marks_IconFolder_V20()
    names = QR4Marks_IconNames_V20()
    nBars = Application.FrameWork.CommandBars.Count
    For i = 1 To nBars
        Err.Clear
        Set cb = Nothing
        Set cb = Application.FrameWork.CommandBars.Item(i)
        If Not cb Is Nothing Then
            For j = 1 To cb.Controls.Count
                Err.Clear
                Set ctl = Nothing
                Set ctl = cb.Controls.Item(j)
                tip = ""
                cap = ""
                tip = CStr(ctl.TooltipText)
                cap = CStr(ctl.Caption)
                If Len(logPath) > 0 Then lg = lg & "  " & CStr(cb.Name) & " #" & CStr(j) & " cap=[" & cap & "] tip=[" & tip & "]" & vbCrLf
                If InStr(1, cap & "|" & tip, "QR4Marks_", vbBinaryCompare) > 0 Or StrComp(tip, "QR4Marks", vbBinaryCompare) = 0 Or Len(tip) > 0 Then
                    For k = LBound(names) To UBound(names)
                        hit = False
                        If InStr(1, cap & "|" & tip, QR4Marks_MacroFor_V20(CStr(names(k))) & "|", vbBinaryCompare) > 0 Then hit = True
                        If Right$(cap, Len(QR4Marks_MacroFor_V20(CStr(names(k))))) = QR4Marks_MacroFor_V20(CStr(names(k))) Then hit = True
                        If Right$(tip, Len(QR4Marks_MacroFor_V20(CStr(names(k))))) = QR4Marks_MacroFor_V20(CStr(names(k))) Then hit = True
                        If StrComp(tip, QR4Marks_TipFor_V20(CStr(names(k))), vbBinaryCompare) = 0 Then hit = True
                        If hit Then
                            ip = iconDir & "ovqr_" & names(k) & ICON_VER_V20 & ".ico"
                            Err.Clear
                            ctl.Caption = QR4Marks_CapFor_V20(CStr(names(k)))
                            ctl.TooltipText = QR4Marks_TipFor_V20(CStr(names(k)))
                            ctl.DescriptionText = QR4Marks_TipFor_V20(CStr(names(k)))
                            Err.Clear
                            ctl.SetIcon2 ip
                            If Err.Number <> 0 Then
                                lg = lg & "SetIcon2 loi " & Err.Number & " " & Err.Description & vbCrLf
                                Err.Clear
                                ctl.SetCustomIcon ip
                            End If
                            If Err.Number = 0 Then fixed = fixed + 1
                            lg = lg & "  -> FIX " & CStr(cb.Name) & " #" & CStr(j) & " " & CStr(names(k)) & " err=" & CStr(Err.Number) & vbCrLf
                            Exit For
                        End If
                    Next k
                End If
            Next j
        End If
    Next i

    If Len(logPath) > 0 Then
        fn = FreeFile
        Open logPath For Output As #fn
        Print #fn, "bars=" & CStr(nBars) & " fixed=" & CStr(fixed) & " dir=" & iconDir
        Print #fn, lg
        Close #fn
    End If
    On Error GoTo 0
    QR4Marks_FixIcons_V20 = fixed
End Function


Private Function QR4Marks_AddButton_V20(ByVal cb As Object, ByVal macroName As String, _
                                        ByVal capt As String, ByVal tip As String, _
                                        ByVal iconName As String, ByVal iconDir As String) As Boolean
    Dim id As String
    Dim btn As Object

    id = QR4Marks_MacroID_V20(macroName)
    If Len(id) = 0 Then Exit Function

    On Error GoTo EH
    Set btn = cb.Controls.AddCustomButton("2cc24a3e-fe24-4708-9a74-9c75406eebcd", id, cb.Controls.Count + 1, False)
    btn.Caption = capt
    btn.TooltipText = tip
    On Error Resume Next
    btn.DescriptionText = tip
    If Len(Dir$(iconDir & "ovqr_" & iconName & ICON_VER_V20 & ".ico")) > 0 Then
        btn.SetIcon2 iconDir & "ovqr_" & iconName & ICON_VER_V20 & ".ico"
        If Err.Number <> 0 Then
            Err.Clear
            btn.SetCustomIcon iconDir & "ovqr_" & iconName & ICON_VER_V20 & ".ico"
        End If
    End If
    On Error GoTo 0
    QR4Marks_AddButton_V20 = True
    Exit Function

EH:
    QR4Marks_AddButton_V20 = False
End Function


Private Sub QR4Marks_FillBar_V20(ByVal cb As Object, ByRef okCount As Long, ByRef failCount As Long)
    Dim iconDir As String
    iconDir = QR4Marks_IconFolder_V20()

    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnContour_V20", QR4Marks_CapFor_V20("vien"), QR4Marks_TipFor_V20("vien"), "vien", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_Show_V20", "QR4Marks", QR4Marks_TipFor_V20("settings"), "settings", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnCreate_V20", VN("T\u1ea1o"), QR4Marks_TipFor_V20("create"), "create", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnQR_V20", "QR", QR4Marks_TipFor_V20("qr"), "qr", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnMark_V20", "Mark", QR4Marks_TipFor_V20("mark"), "mark", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnBarcode_V20", VN("M\u00e3 v\u1ea1ch"), QR4Marks_TipFor_V20("barcode"), "barcode", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnExport_V20", "PLT", QR4Marks_TipFor_V20("plt"), "plt", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnStitch_V20", VN("\u0110\u01b0\u1eddng may"), QR4Marks_TipFor_V20("stitch"), "stitch", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
    If QR4Marks_AddButton_V20(cb, "QR4Marks_BtnMultiMark_V20", VN("Chia pass"), QR4Marks_TipFor_V20("pass"), "pass", iconDir) Then okCount = okCount + 1 Else failCount = failCount + 1
End Sub


Private Function QR4Marks_FindBar_V20(ByVal wantName As String, ByVal partial As Boolean) As Object
    Dim i As Long
    Dim nm As String

    On Error Resume Next
    For i = 1 To Application.FrameWork.CommandBars.Count
        nm = CStr(Application.FrameWork.CommandBars.Item(i).Name)
        If partial Then
            If InStr(1, nm, wantName, vbTextCompare) > 0 Then
                Set QR4Marks_FindBar_V20 = Application.FrameWork.CommandBars.Item(i)
                Exit Function
            End If
        Else
            If StrComp(nm, wantName, vbTextCompare) = 0 Then
                Set QR4Marks_FindBar_V20 = Application.FrameWork.CommandBars.Item(i)
                Exit Function
            End If
        End If
    Next i
End Function


Public Sub QR4Marks_AddToolbar_V20()
    ' Tao thanh cong cu rieng "OngViet QR4Marks" gom cac nut nhanh co icon.
    Dim cb As Object
    Dim okCount As Long
    Dim failCount As Long

    On Error GoTo EH

    Set cb = QR4Marks_FindBar_V20(BAR_NAME_V20, False)
    If Not cb Is Nothing Then
        cb.Delete
        Set cb = Nothing
    End If

    Set cb = Application.FrameWork.CommandBars.Add(BAR_NAME_V20)
    cb.Visible = True

    QR4Marks_FillBar_V20 cb, okCount, failCount

    QR4Marks_Msg_V20 VN("\u0110\u00e3 t\u1ea1o thanh c\u00f4ng c\u1ee5 '") & BAR_NAME_V20 & "': " & CStr(okCount) & VN(" n\u00fat") & _
           IIf(failCount > 0, VN(", l\u1ed7i ") & CStr(failCount) & VN(" n\u00fat"), "") & "." & vbCrLf & vbCrLf & _
           VN("K\u00e9o thanh n\u00e0y l\u00ean d\u00f2ng Property bar n\u1ebfu mu\u1ed1n."), _
           IIf(failCount > 0, vbExclamation, vbInformation), VN("QR4Marks - THANH C\u00d4NG C\u1ee4")
    Exit Sub

EH:
    QR4Marks_Msg_V20 VN("Kh\u00f4ng t\u1ea1o \u0111\u01b0\u1ee3c thanh c\u00f4ng c\u1ee5: ") & Err.Number & " - " & Err.Description, _
           vbCritical, VN("QR4Marks - THANH C\u00d4NG C\u1ee4")
End Sub


Public Sub QR4Marks_AddToPropertyBar_V20()
    ' Thu them thang cac nut vao Property bar (neu ban Corel cho phep).
    Dim cb As Object
    Dim okCount As Long
    Dim failCount As Long

    On Error GoTo EH

    Set cb = QR4Marks_FindBar_V20("Property", True)
    If cb Is Nothing Then
        QR4Marks_Msg_V20 VN("Kh\u00f4ng t\u00ecm th\u1ea5y Property bar trong danh s\u00e1ch thanh c\u00f4ng c\u1ee5.") & vbCrLf & _
               VN("H\u00e3y d\u00f9ng QR4Marks_AddToolbar_V20 r\u1ed3i k\u00e9o thanh n\u00e0y l\u00ean d\u00f2ng Property bar."), _
               vbExclamation, VN("QR4Marks - PROPERTY BAR")
        Exit Sub
    End If

    QR4Marks_FillBar_V20 cb, okCount, failCount

    QR4Marks_Msg_V20 VN("Property bar '") & CStr(cb.Name) & VN("': th\u00eam ") & CStr(okCount) & VN(" n\u00fat") & _
           IIf(failCount > 0, VN(", l\u1ed7i ") & CStr(failCount) & VN(" n\u00fat"), "") & ".", _
           IIf(failCount > 0, vbExclamation, vbInformation), VN("QR4Marks - PROPERTY BAR")
    Exit Sub

EH:
    QR4Marks_Msg_V20 VN("Kh\u00f4ng th\u00eam \u0111\u01b0\u1ee3c v\u00e0o Property bar: ") & Err.Number & " - " & Err.Description & vbCrLf & _
           VN("H\u00e3y d\u00f9ng QR4Marks_AddToolbar_V20 r\u1ed3i k\u00e9o thanh n\u00e0y l\u00ean d\u00f2ng Property bar."), _
           vbExclamation, VN("QR4Marks - PROPERTY BAR")
End Sub


Public Sub QR4Marks_RemoveToolbar_V20()
    Dim cb As Object

    On Error Resume Next
    Set cb = QR4Marks_FindBar_V20(BAR_NAME_V20, False)
    If Not cb Is Nothing Then
        cb.Delete
        QR4Marks_Msg_V20 VN("\u0110\u00e3 x\u00f3a thanh c\u00f4ng c\u1ee5 '") & BAR_NAME_V20 & "'.", vbInformation, VN("QR4Marks - THANH C\u00d4NG C\u1ee4")
    Else
        QR4Marks_Msg_V20 VN("Ch\u01b0a c\u00f3 thanh c\u00f4ng c\u1ee5 '") & BAR_NAME_V20 & "'.", vbInformation, VN("QR4Marks - THANH C\u00d4NG C\u1ee4")
    End If
End Sub


' ============================================================
' DUONG MAY NET DUT
' Doi vector dang chon thanh cac net cat roi nhau (net lien / ho, mm).
' Moi net la mot doan cat thuc su (khong phai kieu net dut cua vien)
' nen xuat PLT may cat se cat tung doan.
' ============================================================
Private Sub QR4Marks_StitchCollect_V20(ByVal shp As Shape, ByVal col As Collection)
    Dim sub1 As Shape

    On Error Resume Next
    If shp.Type = cdrGroupShape Then
        For Each sub1 In shp.Shapes
            QR4Marks_StitchCollect_V20 sub1, col
        Next sub1
        Exit Sub
    End If
    Select Case shp.Type
        Case cdrTextShape, cdrBitmapShape, cdrCustomShape
            ' bo qua
        Case Else
            col.Add shp
    End Select
End Sub


Private Sub QR4Marks_StitchPoint_V20(ByVal seg As Segment, ByVal off As Double, ByRef px As Double, ByRef py As Double)
    Dim x As Double
    Dim y As Double
    seg.GetPointPositionAt x, y, IIf(off <= 0, 0, IIf(off >= seg.Length, 1, off / seg.Length))
    px = x
    py = y
End Sub


Private Function QR4Marks_StitchDash_V20(ByVal c As Curve, ByVal sp As SubPath, ByRef segs() As Segment, _
                                        ByRef cum() As Double, ByVal nSeg As Long, _
                                        ByVal a As Double, ByVal b As Double) As Long
    ' Them mot net (tu vi tri a den b doc theo duong) vao curve c. Tra ve so diem.
    Dim i As Long
    Dim lo As Double
    Dim hi As Double
    Dim px As Double
    Dim py As Double
    Dim lastX As Double
    Dim lastY As Double
    Dim t As Double
    Dim stp As Double
    Dim nsp As SubPath
    Dim started As Boolean
    Dim cnt As Long

    stp = 0.4

    For i = 1 To nSeg
        lo = a
        If cum(i - 1) > lo Then lo = cum(i - 1)
        hi = b
        If cum(i) < hi Then hi = cum(i)
        If hi - lo > 0.00001 Then
            If Not started Then
                QR4Marks_StitchPoint_V20 segs(i), lo - cum(i - 1), px, py
                Set nsp = c.CreateSubPath(px, py)
                lastX = px: lastY = py
                started = True
                cnt = 1
            End If

            If segs(i).Type = cdrCurveSegment Then
                t = lo + stp
                Do While t < hi - 0.00001
                    QR4Marks_StitchPoint_V20 segs(i), t - cum(i - 1), px, py
                    nsp.AppendLineSegment px, py
                    cnt = cnt + 1
                    t = t + stp
                Loop
            End If

            QR4Marks_StitchPoint_V20 segs(i), hi - cum(i - 1), px, py
            If Abs(px - lastX) + Abs(py - lastY) > 0.0005 Then
                nsp.AppendLineSegment px, py
                cnt = cnt + 1
                lastX = px: lastY = py
            End If
        End If
    Next i

    QR4Marks_StitchDash_V20 = cnt
End Function


Public Sub QR4Marks_Stitch_V20(ByVal f As Object)
    Dim doc As Document
    Dim oldUnit As cdrUnit
    Dim lyr As Layer
    Dim col As New Collection
    Dim sh As Shape
    Dim sel As ShapeRange
    Dim dup As Shape
    Dim outShape As Shape
    Dim srNew As New ShapeRange
    Dim c As Curve
    Dim sp As SubPath
    Dim sg As Segment
    Dim dashL As Double
    Dim gapL As Double
    Dim keepOrig As Boolean
    Dim evenIt As Boolean
    Dim segs() As Segment
    Dim cum() As Double
    Dim nSeg As Long
    Dim total As Double
    Dim n As Long
    Dim k As Long
    Dim pitch As Double
    Dim d As Double
    Dim g As Double
    Dim a As Double
    Dim made As Long
    Dim dashCount As Long
    Dim i As Long
    Dim cmdOpen As Boolean
    Dim w As Double

    On Error GoTo EH

    Set doc = ActiveDocument
    If doc Is Nothing Then Exit Sub
    If ActiveSelectionRange.Count = 0 Then
        QR4Marks_Msg_V20 VN("H\u00e3y ch\u1ecdn vector (\u0111\u01b0\u1eddng, h\u00ecnh) c\u1ea7n \u0111\u1ed5i th\u00e0nh \u0111\u01b0\u1eddng may."), vbExclamation, VN("\u0110\u01af\u1edcNG MAY")
        Exit Sub
    End If

    dashL = NumValueV20(f.txtStDash.Value, VN("N\u00e9t li\u1ec1n"))
    gapL = NumValueV20(f.txtStGap.Value, VN("N\u00e9t \u0111\u1ee9t (h\u1edf)"))
    If dashL <= 0 Then Err.Raise vbObjectError + 910, , VN("N\u00e9t li\u1ec1n ph\u1ea3i l\u1edbn h\u01a1n 0.")
    If gapL < 0 Then Err.Raise vbObjectError + 911, , VN("N\u00e9t \u0111\u1ee9t kh\u00f4ng \u0111\u01b0\u1ee3c \u00e2m.")
    keepOrig = CBool(f.chkStKeep.Value)
    evenIt = CBool(f.chkStEven.Value)

    Set sel = ActiveSelectionRange
    For Each sh In sel
        QR4Marks_StitchCollect_V20 sh, col
    Next sh
    If col.Count = 0 Then
        QR4Marks_Msg_V20 VN("Kh\u00f4ng c\u00f3 vector h\u1ee3p l\u1ec7 trong v\u00f9ng ch\u1ecdn."), vbExclamation, VN("\u0110\u01af\u1edcNG MAY")
        Exit Sub
    End If

    oldUnit = doc.Unit
    doc.Unit = cdrMillimeter
    doc.BeginCommandGroup VN("\u0110\u01b0\u1eddng may n\u00e9t \u0111\u1ee9t")
    cmdOpen = True

    For Each sh In col
        Set lyr = sh.Layer
        Set dup = sh.Duplicate(0, 0)
        On Error Resume Next
        dup.ConvertToCurves
        Err.Clear
        On Error GoTo EH

        Set c = Nothing
        On Error Resume Next
        Set c = dup.Curve
        On Error GoTo EH

        If Not c Is Nothing Then
            Dim nc As Curve
            Set nc = Application.CreateCurve(doc)
            dashCount = 0

            For Each sp In c.Subpaths
                nSeg = sp.Segments.Count
                If nSeg > 0 Then
                    ReDim segs(1 To nSeg)
                    ReDim cum(0 To nSeg)
                    cum(0) = 0
                    For i = 1 To nSeg
                        Set segs(i) = sp.Segments(i)
                        cum(i) = cum(i - 1) + segs(i).Length
                    Next i
                    total = cum(nSeg)

                    If total > 0.0001 Then
                        d = dashL
                        g = gapL
                        If sp.Closed Then
                            n = CLng(total / (dashL + gapL))
                            If n < 1 Then n = 1
                            If evenIt Then
                                pitch = total / n
                                d = pitch * dashL / (dashL + gapL)
                                g = pitch - d
                            End If
                        Else
                            n = Int((total + gapL) / (dashL + gapL))
                            If n < 1 Then n = 1
                            If evenIt Then
                                If n = 1 Then
                                    d = total
                                    g = 0
                                Else
                                    d = dashL
                                    g = (total - n * dashL) / (n - 1)
                                End If
                            End If
                        End If

                        If gapL <= 0.00001 Then
                            d = total
                            n = 1
                            g = 0
                        End If

                        a = 0
                        For k = 1 To n
                            If a >= total Then Exit For
                            QR4Marks_StitchDash_V20 nc, sp, segs, cum, nSeg, a, IIf(a + d > total, total, a + d)
                            dashCount = dashCount + 1
                            a = a + d + g
                        Next k
                    End If
                End If
            Next sp

            If dashCount > 0 Then
                Set outShape = lyr.CreateCurve(nc)
                outShape.Fill.ApplyNoFill
                On Error Resume Next
                w = dup.Outline.Width
                If w <= 0 Then w = 0.1
                outShape.Outline.Width = w
                outShape.Outline.Color.CopyAssign dup.Outline.Color
                On Error GoTo EH
                outShape.Name = "DUONG_MAY"
                srNew.Add outShape
                made = made + dashCount
                If Not keepOrig Then sh.Delete
            End If
        End If

        dup.Delete
    Next sh

    doc.EndCommandGroup
    cmdOpen = False
    doc.Unit = oldUnit

    If srNew.Count > 0 Then
        doc.ClearSelection
        srNew.CreateSelection
    End If
    ActiveWindow.Refresh

    If made = 0 Then
        QR4Marks_Msg_V20 VN("Kh\u00f4ng t\u1ea1o \u0111\u01b0\u1ee3c n\u00e9t n\u00e0o (\u0111\u01b0\u1eddng qu\u00e1 ng\u1eafn ho\u1eb7c kh\u00f4ng ph\u1ea3i \u0111\u01b0\u1eddng cong)."), vbExclamation, VN("\u0110\u01af\u1edcNG MAY")
    End If
    Exit Sub

EH:
    Dim msg As String
    msg = VN("L\u1ed7i ") & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Not dup Is Nothing Then dup.Delete
    If cmdOpen Then doc.EndCommandGroup
    If Not doc Is Nothing Then doc.Unit = oldUnit
    QR4Marks_Msg_V20 msg, vbCritical, VN("\u0110\u01af\u1edcNG MAY N\u00c9T \u0110\u1ee8T")
End Sub


' ============================================================
' CHIA NHIEU DIEM DINH VI + PENFILE.TXT
' - QR4Marks_MultiMark_V20: them diem tron dinh vi trung gian doc 2 canh dai
'   (chia N doan / pass), dua tren cac MARK_TL/TR/BL/BR trong vung chon.
' - QR4Marks_WritePenFile_V20: khi xuat PLT neu vung chon co diem trung gian
'   thi sinh them penfile.txt (2 khung HPGL + toa do cac diem dinh vi).
' ============================================================
Private Sub QR4Marks_MMCollect_V20(ByVal shp As Shape, ByVal corner As Collection, ByVal mid As Collection)
    Dim s As Shape
    Dim nm As String

    nm = UCase$(shp.Name)
    If Left$(nm, 9) = "MARK_MID_" Or Left$(nm, 5) = "PASS_" Then
        mid.Add shp
        Exit Sub
    End If
    If Len(nm) = 7 And Left$(nm, 5) = "MARK_" Then
        corner.Add shp
        Exit Sub
    End If
    If shp.Type = cdrGroupShape Then
        For Each s In shp.Shapes
            QR4Marks_MMCollect_V20 s, corner, mid
        Next s
    End If
End Sub

Public Function QR4Marks_HasMidMarks_V20(ByVal sel As ShapeRange) As Boolean
    Dim corner As New Collection
    Dim mid As New Collection
    Dim s As Shape

    For Each s In sel
        QR4Marks_MMCollect_V20 s, corner, mid
    Next s
    QR4Marks_HasMidMarks_V20 = (mid.Count > 0)
End Function

Public Sub QR4Marks_MultiMark_V20()
    Dim doc As Document
    Dim oldUnit As cdrUnit
    Dim sel As ShapeRange
    Dim srAll As ShapeRange
    Dim corner As New Collection
    Dim mid As New Collection
    Dim s As Shape
    Dim lyr As Layer
    Dim cmdOpen As Boolean
    Dim txt As String
    Dim n As Long, i As Long
    Dim xMin As Double, xMax As Double, yMin As Double, yMax As Double
    Dim cx As Double, cy As Double, r As Double
    Dim alongY As Boolean
    Dim t As Shape
    Dim m As Shape
    Dim made As Long
    Dim useMM As Boolean
    Dim passMM As Double, stepY As Double

    On Error GoTo EH

    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    If ActiveSelectionRange.Count = 0 Then
        QR4Marks_Msg_V20 VN("H\u00e3y ch\u1ecdn c\u1ee5m c\u00f4ng vi\u1ec7c (c\u00f3 s\u1eb5n 4 mark) \u0111\u1ec3 chia \u0111i\u1ec3m \u0111\u1ecbnh v\u1ecb."), vbExclamation, VN("CHIA \u0110I\u1ec2M \u0110\u1ecaNH V\u1eca")
        Exit Sub
    End If
    Set sel = ActiveSelectionRange
    Set srAll = New ShapeRange
    For Each s In sel
        srAll.Add s
        QR4Marks_MMCollect_V20 s, corner, mid
    Next s

    If corner.Count < 3 Then
        QR4Marks_Msg_V20 VN("V\u00f9ng ch\u1ecdn c\u1ea7n c\u00f3 \u00edt nh\u1ea5t 3 mark g\u00f3c (MARK_TL/TR/BL/BR).") & vbCrLf & _
               VN("H\u00e3y b\u1ea5m n\u00fat Mark tr\u01b0\u1edbc, r\u1ed3i ch\u1ecdn c\u1ea3 c\u1ee5m v\u00e0 chia \u0111i\u1ec3m."), vbExclamation, VN("CHIA \u0110I\u1ec2M \u0110\u1ecaNH V\u1eca")
        Exit Sub
    End If

    ' che do chia: theo so luong (o Pass) hoac theo mm (cai dat)
    useMM = False
    passMM = 0
    On Error Resume Next
    useMM = CBool(QR4Marks_GetForm_V20().optPassMM.Value)
    passMM = Val(Replace(Trim$(CStr(QR4Marks_GetForm_V20().txtPassMM.Value)), ",", "."))
    On Error GoTo EH

    If useMM Then
        If passMM <= 0 Then
            QR4Marks_Msg_V20 VN("Chi\u1ec1u d\u00e0i m\u1ed7i pass (mm) ph\u1ea3i l\u1edbn h\u01a1n 0."), vbExclamation, VN("CHIA \u0110I\u1ec2M \u0110\u1ecaNH V\u1eca")
            Exit Sub
        End If
    Else
        txt = ""
        On Error Resume Next
        txt = Trim$(CStr(QR4Marks_GetForm_V20().txtPassN.Value))
        On Error GoTo EH
        If Len(txt) = 0 Then
            QR4Marks_Msg_V20 VN("H\u00e3y nh\u1eadp s\u1ed1 pass (2-200) v\u00e0o \u00f4 Pass tr\u00ean thanh c\u00f4ng c\u1ee5."), vbExclamation, VN("CHIA \u0110I\u1ec2M \u0110\u1ecaNH V\u1eca")
            Exit Sub
        End If
        If Len(txt) = 0 Then Exit Sub
        n = CLng(Val(txt))
        If n < 2 Or n > 200 Then
            QR4Marks_Msg_V20 VN("S\u1ed1 \u0111o\u1ea1n ph\u1ea3i t\u1eeb 2 \u0111\u1ebfn 200."), vbExclamation, VN("CHIA \u0110I\u1ec2M \u0110\u1ecaNH V\u1eca")
            Exit Sub
        End If
        SaveSetting "OngVietCorel", "MultiMark", "Pass", CStr(n)
    End If

    oldUnit = doc.Unit
    doc.Unit = cdrMillimeter
    doc.BeginCommandGroup VN("Chia \u0111i\u1ec3m \u0111\u1ecbnh v\u1ecb")
    cmdOpen = True

    For i = 1 To corner.Count
        Set s = corner.Item(i)
        cx = s.CenterX: cy = s.CenterY
        If i = 1 Then
            xMin = cx: xMax = cx: yMin = cy: yMax = cy
            r = s.SizeWidth / 2
            Set lyr = s.Layer
        Else
            If cx < xMin Then xMin = cx
            If cx > xMax Then xMax = cx
            If cy < yMin Then yMin = cy
            If cy > yMax Then yMax = cy
        End If
    Next i

    alongY = True   ' luon chia theo chieu doc (2 mark moi hang, o 2 canh trai/phai)

    If useMM Then
        stepY = passMM
        n = CLng(Int((yMax - yMin) / passMM - 0.0001)) + 1
        If n < 2 Then Err.Raise vbObjectError + 921, , VN("Chi\u1ec1u cao khung (") & Format$(yMax - yMin, "0.0") & VN(" mm) kh\u00f4ng l\u1edbn h\u01a1n ") & CStr(passMM) & VN(" mm/pass.")
        If n > 200 Then Err.Raise vbObjectError + 922, , VN("Chia ra ") & CStr(n) & VN(" pass (t\u1ed1i \u0111a 200). H\u00e3y t\u0103ng mm/pass.")
    Else
        stepY = (yMax - yMin) / n
    End If

    ' xoa diem trung gian cu (chay lai thi thay the)
    For i = mid.Count To 1 Step -1
        mid.Item(i).Delete
    Next i

    For i = 1 To n - 1
        If alongY Then
            cy = yMax - stepY * i
            Set m = lyr.CreateEllipse2(xMin, cy, r)
        Else
            cx = xMin + (xMax - xMin) * i / n
            Set m = lyr.CreateEllipse2(cx, yMax, r)
        End If
        m.Fill.UniformColor.RGBAssign 0, 0, 0
        m.Outline.SetNoOutline
        m.Name = "MARK_MID_" & CStr(i) & "_A"
        srAll.Add m
        If alongY Then
            Set m = lyr.CreateEllipse2(xMax, cy, r)
        Else
            Set m = lyr.CreateEllipse2(cx, yMin, r)
        End If
        m.Fill.UniformColor.RGBAssign 0, 0, 0
        m.Outline.SetNoOutline
        m.Name = "MARK_MID_" & CStr(i) & "_B"
        srAll.Add m
        made = made + 2
        ' so pass nam GIUA 2 cham theo chieu doc (giua moi doan), ngoai ben TRAI cot cham (khong vao ban in)
        Set t = lyr.CreateArtisticText(xMin, cy + stepY / 2, CStr(i))
        t.Text.Story.Size = CSng(r * 2 * 2.835 * 1.1)
        t.Fill.UniformColor.RGBAssign 0, 0, 0
        t.Outline.SetNoOutline
        t.CenterX = xMin - r - t.SizeWidth / 2 + 3
        t.CenterY = cy + stepY / 2
        t.Name = "PASS_" & CStr(i)
        srAll.Add t
    Next i
    Set t = lyr.CreateArtisticText(xMin, (yMin + yMax - stepY * (n - 1)) / 2, CStr(n))
    t.Text.Story.Size = CSng(r * 2 * 2.835 * 1.1)
    t.Fill.UniformColor.RGBAssign 0, 0, 0
    t.Outline.SetNoOutline
    t.CenterX = xMin - r - t.SizeWidth / 2 + 3
    t.CenterY = (yMin + yMax - stepY * (n - 1)) / 2
    t.Name = "PASS_" & CStr(n)
    srAll.Add t

    doc.EndCommandGroup
    cmdOpen = False
    doc.Unit = oldUnit

    doc.ClearSelection
    srAll.CreateSelection
    ActiveWindow.Refresh
    QR4Marks_Msg_V20 VN("\u0110\u00e3 th\u00eam ") & CStr(made) & VN(" \u0111i\u1ec3m \u0111\u1ecbnh v\u1ecb trung gian (") & CStr(n) & VN(" \u0111o\u1ea1n") & IIf(useMM, ", " & CStr(passMM) & " mm/pass", "") & ")." & vbCrLf & _
           VN("Khi xu\u1ea5t PLT s\u1ebd sinh th\u00eam penfile.txt."), vbInformation, VN("CHIA \u0110I\u1ec2M \u0110\u1ecaNH V\u1eca")
    Exit Sub

EH:
    Dim msg As String
    msg = VN("L\u1ed7i ") & Err.Number & ": " & Err.Description
    On Error Resume Next
    If cmdOpen Then doc.EndCommandGroup
    If Not doc Is Nothing Then doc.Unit = oldUnit
    QR4Marks_Msg_V20 msg, vbCritical, VN("CHIA \u0110I\u1ec2M \u0110\u1ecaNH V\u1eca")
End Sub

Public Sub QR4Marks_BtnContour_V20()
    ModContour.OVC_Show
End Sub


Public Sub QR4Marks_BtnMultiMark_V20()
    QR4Marks_MultiMark_V20
End Sub

' Doc HPGL tho do Corel xuat, ghi penfile.txt vao folderPath.
Public Sub QR4Marks_WritePenFile_V20(ByVal rawPath As String, ByVal folderPath As String)
    Dim ff As Integer
    Dim txt As String
    Dim cmds() As String
    Dim i As Long, j As Long, k As Long, nv As Long
    Dim c As String, rest As String
    Dim tk() As String
    Dim v() As Long
    Dim pen As Long
    Dim haveCut As Boolean
    Dim x0 As Long, x1 As Long, y0 As Long, y1 As Long
    Dim sx0 As Long, sx1 As Long, sy0 As Long, sy1 As Long, sn As Long
    Dim inSub As Boolean, subPen As Long
    Dim mx() As Long, my() As Long, nm As Long
    Dim px As Long, py As Long
    Dim out As String
    Dim ob As String

    ff = FreeFile
    Open rawPath For Binary Access Read As #ff
    txt = Space$(LOF(ff))
    Get #ff, , txt
    Close #ff

    txt = Replace(Replace(txt, vbCr, ""), vbLf, "")
    cmds = Split(txt, ";")
    ReDim mx(0 To 255): ReDim my(0 To 255)
    pen = 1: nm = 0: inSub = False

    For i = LBound(cmds) To UBound(cmds) + 1
        If i > UBound(cmds) Then
            c = "PU"
            rest = ""
        Else
            c = UCase$(Left$(Trim$(cmds(i)), 2))
            rest = Trim$(Mid$(Trim$(cmds(i)), 3))
        End If
        If c = "SP" Then
            pen = CLng(Val(rest))
        End If
        If c = "PU" Or c = "PD" Or c = "SP" Then
            If c = "PU" Or c = "SP" Then
                ' ket thuc duong hien tai: neu la mark tron (SP8, >=12 diem, vuong) thi ghi tam
                If inSub And subPen = 8 And sn >= 12 Then
                    If Abs((sx1 - sx0) - (sy1 - sy0)) <= 2 Then
                        If nm > UBound(mx) Then
                            ReDim Preserve mx(0 To nm * 2): ReDim Preserve my(0 To nm * 2)
                        End If
                        mx(nm) = (sx0 + sx1) \ 2: my(nm) = (sy0 + sy1) \ 2
                        nm = nm + 1
                    End If
                End If
                inSub = False
            End If
            If c <> "SP" And Len(rest) > 0 Then
                tk = Split(Replace(rest, ",", " "), " ")
                nv = 0
                ReDim v(0 To UBound(tk) + 1)
                For j = 0 To UBound(tk)
                    If Len(tk(j)) > 0 Then
                        v(nv) = CLng(Val(tk(j)))
                        nv = nv + 1
                    End If
                Next j
                For k = 0 To nv - 2 Step 2
                    px = v(k): py = v(k + 1)
                    If c = "PU" Then
                        inSub = True: subPen = pen: sn = 0
                        sx0 = px: sx1 = px: sy0 = py: sy1 = py
                    End If
                    If inSub Then
                        sn = sn + 1
                        If px < sx0 Then sx0 = px
                        If px > sx1 Then sx1 = px
                        If py < sy0 Then sy0 = py
                        If py > sy1 Then sy1 = py
                    End If
                    If pen <> 8 Then
                        If Not haveCut Then
                            x0 = px: x1 = px: y0 = py: y1 = py
                            haveCut = True
                        Else
                            If px < x0 Then x0 = px
                            If px > x1 Then x1 = px
                            If py < y0 Then y0 = py
                            If py > y1 Then y1 = py
                        End If
                    End If
                Next k
            End If
        End If
    Next i

    If Not haveCut Then Exit Sub

    out = "SP3;" & vbCrLf & "IN;" & vbCrLf
    For k = 1 To 8
        out = out & "VS32," & CStr(k) & ";" & vbCrLf
    Next k
    out = out & "WU0;" & vbCrLf
    For k = 1 To 8
        out = out & "PW0.350," & CStr(k) & ";" & vbCrLf
    Next k
    out = out & "LT;" & vbCrLf
    out = out & QR4Marks_PenRect_V20(x0 - 480, y0 - 480, x1 + 480, y1 + 480)
    out = out & "SP1;" & vbCrLf & "LT;" & vbCrLf
    out = out & QR4Marks_PenRect_V20(x0, y0, x1, y1)
    If nm > 0 Then
        out = out & "SP8;" & vbCrLf & "LT;" & vbCrLf
        For k = 0 To nm - 1
            out = out & "PU" & CStr(mx(k)) & " " & CStr(my(k)) & ";" & vbCrLf
            out = out & "PD" & CStr(mx(k)) & " " & CStr(my(k)) & ";" & vbCrLf
        Next k
    End If

    ff = FreeFile
    Open folderPath & "penfile.txt" For Output As #ff
    Print #ff, out;
    Close #ff
End Sub

Private Function QR4Marks_PenRect_V20(ByVal xa As Long, ByVal ya As Long, ByVal xb As Long, ByVal yb As Long) As String
    QR4Marks_PenRect_V20 = "PU" & CStr(xa) & " " & CStr(ya) & ";" & vbCrLf & _
                           "PD" & CStr(xb) & " " & CStr(ya) & ";" & vbCrLf & _
                           "PD" & CStr(xb) & " " & CStr(yb) & ";" & vbCrLf & _
                           "PD" & CStr(xa) & " " & CStr(yb) & ";" & vbCrLf & _
                           "PD" & CStr(xa) & " " & CStr(ya) & ";" & vbCrLf
End Function

' Chu so pass (PASS_n) chi de nhin tren ban in, khong xuat kem PLT.
Private Sub QR4Marks_FindPassRecursive_V20(ByVal shp As Shape, ByRef col As Collection)
    Dim s As Shape
    If UCase$(Left$(shp.Name, 5)) = "PASS_" Then
        col.Add shp
        Exit Sub
    End If
    If shp.Type = cdrGroupShape Then
        For Each s In shp.Shapes
            QR4Marks_FindPassRecursive_V20 s, col
        Next s
    End If
End Sub

' ============================================================
' V20.8: PLT BANG TAI (chia pass) - xuat tung dai (pass) noi tiep
' Quy tac suy ra tu file mau test_ban_tai.plt + penfile.txt, da doi chieu
' tung byte (tai tao lai dung file mau):
'   - Khung trong = bao cua duong cat + mark/cham pass; khung ngoai = khung trong +- 480 (mo rong them neu co tam giac huong).
'   - Sx = ymax_ngoai - Hy ; Sy = Hx - xmin_ngoai.
'   - Chieu dai L chia n dai (n = so pass): dai dau = L \ n,
'     cac dai sau them 1 neu con du. Moi dai: "U0,0 I<rong>,<cao> GQ;GP;",
'     ket thuc "U<dai dau>,0 GE; @ GR<dai dau>;", dai dau them GF0,0; GB....
'   - Duong cat bi cat tai ranh gioi dai, tach thanh duong con moi (M ... K ...).
' ============================================================
Private Sub QR4Marks_ConvPush_V20(sx() As Long, sy() As Long, ByRef sc As Long, ByVal x As Long, ByVal y As Long)
    If sc > 0 Then
        If sx(sc - 1) = x And sy(sc - 1) = y Then Exit Sub
    End If
    sx(sc) = x: sy(sc) = y
    sc = sc + 1
End Sub

Private Sub QR4Marks_ConvFlush_V20(sx() As Long, sy() As Long, ByRef sc As Long, ByVal off As Long, ByRef out As String)
    Dim k As Long
    Dim s As String
    If sc >= 2 Then
        s = "M" & CStr(sx(0) - off) & "," & CStr(sy(0)) & " K"
        For k = 1 To sc - 1
            If k > 1 Then s = s & ","
            s = s & CStr(sx(k) - off) & "," & CStr(sy(k))
        Next k
        If Len(out) > 0 Then out = out & " "
        out = out & s
    End If
    sc = 0
End Sub

' Cat 1 duong (gx,gy) i0..i1 theo dai a<=x<=b, them vao out (toa do dai = x - a).
Private Sub QR4Marks_ConvClip_V20(gx() As Long, gy() As Long, ByVal i0 As Long, ByVal i1 As Long, _
                                  ByVal a As Long, ByVal b As Long, ByRef out As String)
    Dim sx() As Long, sy() As Long, sc As Long
    Dim i As Long
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    Dim t0 As Double, t1 As Double, lo As Double, hi As Double
    Dim tmp As Double
    Dim pax As Long, pay As Long, pbx As Long, pby As Long
    Dim fwd As Boolean

    ReDim sx(0 To 2 * (i1 - i0) + 6)
    ReDim sy(0 To 2 * (i1 - i0) + 6)
    sc = 0

    For i = i0 To i1 - 1
        x0 = gx(i): y0 = gy(i): x1 = gx(i + 1): y1 = gy(i + 1)
        If gx(i) = gx(i + 1) Then
            If gx(i) >= a And gx(i) <= b Then
                QR4Marks_ConvPush_V20 sx, sy, sc, gx(i), gy(i)
                QR4Marks_ConvPush_V20 sx, sy, sc, gx(i + 1), gy(i + 1)
            Else
                QR4Marks_ConvFlush_V20 sx, sy, sc, a, out
            End If
        Else
            t0 = (a - x0) / (x1 - x0)
            t1 = (b - x0) / (x1 - x0)
            If t0 < t1 Then
                lo = t0: hi = t1
            Else
                lo = t1: hi = t0
            End If
            If lo < 0 Then lo = 0
            If hi > 1 Then hi = 1
            If lo > hi Then
                QR4Marks_ConvFlush_V20 sx, sy, sc, a, out
            Else
                fwd = (gx(i) < gx(i + 1))
                If lo <= 0 Then
                    pax = gx(i): pay = gy(i)
                ElseIf lo >= 1 Then
                    pax = gx(i + 1): pay = gy(i + 1)
                Else
                    If fwd Then pax = a Else pax = b
                    pay = CLng(Int(y0 + (y1 - y0) * (pax - x0) / (x1 - x0) + 0.000000001))
                End If
                If hi <= 0 Then
                    pbx = gx(i): pby = gy(i)
                ElseIf hi >= 1 Then
                    pbx = gx(i + 1): pby = gy(i + 1)
                Else
                    If fwd Then pbx = b Else pbx = a
                    pby = CLng(Int(y0 + (y1 - y0) * (pbx - x0) / (x1 - x0) + 0.000000001))
                End If
                If lo > 0 Then QR4Marks_ConvFlush_V20 sx, sy, sc, a, out
                QR4Marks_ConvPush_V20 sx, sy, sc, pax, pay
                QR4Marks_ConvPush_V20 sx, sy, sc, pbx, pby
                If hi < 1 Then QR4Marks_ConvFlush_V20 sx, sy, sc, a, out
            End If
        End If
    Next i
    QR4Marks_ConvFlush_V20 sx, sy, sc, a, out
End Sub

Private Sub QR4Marks_ExportConveyor_V20(ByVal rawPath As String, ByVal pltPath As String, ByVal folderPath As String, _
                                        ByVal bc As Long, ByVal skipArrow As Boolean, ByVal nStrips As Long, _
                                        Optional ByVal copyN As Long = 1, Optional ByVal copyGapMM As Double = 0, _
                                        Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False)
    Const MARGIN As Long = 480

    Dim ff As Integer
    Dim hp As String
    Dim cmds() As String, tk() As String, v() As Long
    Dim i As Long, j As Long, k As Long, q As Long
    Dim c As String, rest As String
    Dim pen As Long, isOpen As Boolean
    Dim px() As Long, py() As Long
    Dim ps() As Long, pe() As Long, pp() As Long
    Dim bx0() As Long, bx1() As Long, by0() As Long, by1() As Long
    Dim kind() As Long      ' 1 = cat, 2 = mark tron, 3 = mui ten, 4 = hinh chu nhat (co the la khung)
    Dim np As Long, nPt As Long, nv As Long
    Dim w As Long, h As Long, cnt As Long, bestCnt As Long, bestD As Long
    Dim nMk As Long
    Dim mx0 As Long, mx1 As Long, my0 As Long, my1 As Long
    Dim mcx As Long, mcy As Long
    Dim frameIdx As Long
    Dim bestArea As Double, area As Double
    Dim okRect As Boolean, isRect As Boolean
    Dim fx0 As Long, fx1 As Long, fy0 As Long, fy1 As Long
    Dim ox0 As Long, ox1 As Long, oy0 As Long, oy1 As Long
    Dim cx0 As Long, cx1 As Long, cy0 As Long, cy1 As Long, haveC As Boolean
    Dim hH As Long, ll As Long
    Dim baseW As Long, remN As Long
    Dim widths() As Long, bnd() As Long
    Dim gx() As Long, gy() As Long
    Dim pgs() As Long, pge() As Long, ngp As Long, ngn As Long
    Dim keep() As Boolean
    Dim out As String, strip As String
    Dim pen_txt As String
    Dim haveArrow As Boolean
    Dim ax0 As Long, ax1 As Long, ay0 As Long, ay1 As Long

    On Error GoTo EH

    ff = FreeFile
    Open rawPath For Binary Access Read As #ff
    hp = Space$(LOF(ff))
    Get #ff, , hp
    Close #ff
    On Error Resume Next
    Kill rawPath
    On Error GoTo EH

    hp = Replace(hp, vbCr, "")
    hp = Replace(hp, vbLf, "")
    cmds = Split(hp, ";")

    ReDim px(0 To 1000): ReDim py(0 To 1000)
    ReDim ps(0 To 100): ReDim pe(0 To 100): ReDim pp(0 To 100)
    np = 0: nPt = 0: pen = 1: isOpen = False

    For i = LBound(cmds) To UBound(cmds)
        c = UCase$(Left$(Trim$(cmds(i)), 2))
        rest = Trim$(Mid$(Trim$(cmds(i)), 3))
        If c = "SP" Then
            pen = CLng(Val(rest))
            isOpen = False
        ElseIf c = "PU" Or c = "PD" Then
            rest = Replace(rest, ",", " ")
            tk = Split(rest, " ")
            nv = 0
            ReDim v(0 To UBound(tk) + 1)
            For j = 0 To UBound(tk)
                If Len(tk(j)) > 0 Then
                    v(nv) = CLng(Val(tk(j)))
                    nv = nv + 1
                End If
            Next j
            If c = "PU" Then
                isOpen = False
                If nv >= 2 Then
                    If np > UBound(ps) Then
                        ReDim Preserve ps(0 To np * 2): ReDim Preserve pe(0 To np * 2): ReDim Preserve pp(0 To np * 2)
                    End If
                    If nPt + 1 > UBound(px) Then
                        ReDim Preserve px(0 To nPt * 2 + 2): ReDim Preserve py(0 To nPt * 2 + 2)
                    End If
                    ps(np) = nPt: pp(np) = pen
                    px(nPt) = v(nv - 2): py(nPt) = v(nv - 1)
                    nPt = nPt + 1
                    pe(np) = nPt - 1
                    np = np + 1
                    isOpen = True
                End If
            ElseIf isOpen Then
                For k = 0 To nv - 2 Step 2
                    If nPt + 1 > UBound(px) Then
                        ReDim Preserve px(0 To nPt * 2 + 2): ReDim Preserve py(0 To nPt * 2 + 2)
                    End If
                    px(nPt) = v(k): py(nPt) = v(k + 1)
                    nPt = nPt + 1
                Next k
                pe(np - 1) = nPt - 1
            End If
        End If
    Next i

    ' ---- khung bao + phan loai tung duong ----
    ReDim kind(0 To np): ReDim keep(0 To np)
    ReDim bx0(0 To np): ReDim bx1(0 To np): ReDim by0(0 To np): ReDim by1(0 To np)
    For i = 0 To np - 1
        kind(i) = 0
        If pe(i) > ps(i) Then
            bx0(i) = px(ps(i)): bx1(i) = bx0(i): by0(i) = py(ps(i)): by1(i) = by0(i)
            For k = ps(i) To pe(i)
                If px(k) < bx0(i) Then bx0(i) = px(k)
                If px(k) > bx1(i) Then bx1(i) = px(k)
                If py(k) < by0(i) Then by0(i) = py(k)
                If py(k) > by1(i) Then by1(i) = py(k)
            Next k
            w = bx1(i) - bx0(i): h = by1(i) - by0(i)
            If pe(i) - ps(i) + 1 >= 12 And px(ps(i)) = px(pe(i)) And py(ps(i)) = py(pe(i)) And Abs(w - h) <= 2 Then
                kind(i) = 2                          ' mark tron (moi mau pen)
            ElseIf pp(i) = 8 Then
                kind(i) = 3                          ' mui ten dinh vi
            Else
                kind(i) = 1
                If pe(i) - ps(i) = 4 And px(ps(i)) = px(pe(i)) And py(ps(i)) = py(pe(i)) Then
                    isRect = True
                    For k = ps(i) To pe(i)
                        If (px(k) <> bx0(i) And px(k) <> bx1(i)) Or (py(k) <> by0(i) And py(k) <> by1(i)) Then isRect = False
                    Next k
                    If isRect And w > 0 And h > 0 Then kind(i) = 4
                End If
            End If
        End If
    Next i

    ' ---- mark: cac vong tron cung duong kinh pho bien nhat ----
    bestCnt = 0: bestD = 0
    For i = 0 To np - 1
        If kind(i) = 2 Then
            cnt = 0
            For j = 0 To np - 1
                If kind(j) = 2 Then
                    If Abs((bx1(j) - bx0(j)) - (bx1(i) - bx0(i))) <= 2 Then cnt = cnt + 1
                End If
            Next j
            If cnt > bestCnt Then bestCnt = cnt: bestD = bx1(i) - bx0(i)
        End If
    Next i
    nMk = 0
    For i = 0 To np - 1
        If kind(i) = 2 Then
            If Abs((bx1(i) - bx0(i)) - bestD) <= 2 Then
                mcx = (bx0(i) + bx1(i)) \ 2: mcy = (by0(i) + by1(i)) \ 2
                If nMk = 0 Then
                    mx0 = mcx: mx1 = mcx: my0 = mcy: my1 = mcy
                Else
                    If mcx < mx0 Then mx0 = mcx
                    If mcx > mx1 Then mx1 = mcx
                    If mcy < my0 Then my0 = mcy
                    If mcy > my1 Then my1 = mcy
                End If
                nMk = nMk + 1
            Else
                kind(i) = 1                          ' vong tron khac (chu so...) coi la net thuong
            End If
        End If
    Next i

    ' ---- khung: hinh chu nhat lon nhat nam trong cac mark (hoac bao tron net cat) ----
    frameIdx = -1: bestArea = 0
    For i = 0 To np - 1
        If kind(i) = 4 Then
            okRect = True
            If nMk >= 2 Then
                If bx0(i) < mx0 Or bx1(i) > mx1 Or by0(i) < my0 Or by1(i) > my1 Then okRect = False
            Else
                For j = 0 To np - 1
                    If j <> i And (kind(j) = 1 Or kind(j) = 4) Then
                        If bx0(j) < bx0(i) Or bx1(j) > bx1(i) Or by0(j) < by0(i) Or by1(j) > by1(i) Then okRect = False
                    End If
                Next j
            End If
            If okRect Then
                area = CDbl(bx1(i) - bx0(i)) * CDbl(by1(i) - by0(i))
                If area > bestArea Then bestArea = area: frameIdx = i
            End If
        End If
    Next i

    ' ---- net cat: neu co khung thi chi giu net cham vao khung (bo chu so pass, v.v.) ----
    For i = 0 To np - 1
        keep(i) = False
        If (kind(i) = 1 Or kind(i) = 4) And i <> frameIdx Then
            keep(i) = True
            If frameIdx >= 0 Then
                If bx1(i) < bx0(frameIdx) Or bx0(i) > bx1(frameIdx) Or by1(i) < by0(frameIdx) Or by0(i) > by1(frameIdx) Then keep(i) = False
            End If
            If keep(i) Then
                If Not haveC Then
                    cx0 = bx0(i): cx1 = bx1(i): cy0 = by0(i): cy1 = by1(i): haveC = True
                Else
                    If bx0(i) < cx0 Then cx0 = bx0(i)
                    If bx1(i) > cx1 Then cx1 = bx1(i)
                    If by0(i) < cy0 Then cy0 = by0(i)
                    If by1(i) > cy1 Then cy1 = by1(i)
                End If
            End If
        End If
    Next i

    If frameIdx < 0 And Not haveC Then
        Err.Raise vbObjectError + 513, "Conveyor", VN("Kh\u00f4ng c\u00f3 \u0111\u01b0\u1eddng c\u1eaft (SP kh\u00e1c 8) trong v\u00f9ng ch\u1ecdn.")
    End If

    ' ---- khung trong (cat) va khung ngoai (mark) ----
    If frameIdx >= 0 Then
        fx0 = bx0(frameIdx): fx1 = bx1(frameIdx): fy0 = by0(frameIdx): fy1 = by1(frameIdx)
    ElseIf nMk >= 2 Then
        fx0 = mx0 + MARGIN: fx1 = mx1 - MARGIN: fy0 = my0 + MARGIN: fy1 = my1 - MARGIN
        If fx1 <= fx0 Or fy1 <= fy0 Then
            fx0 = cx0: fx1 = cx1: fy0 = cy0: fy1 = cy1
        End If
    Else
        fx0 = cx0: fx1 = cx1: fy0 = cy0: fy1 = cy1
    End If
    If nMk >= 2 Then
        ox0 = mx0: ox1 = mx1: oy0 = my0: oy1 = my1
    Else
        ox0 = fx0 - MARGIN: ox1 = fx1 + MARGIN: oy0 = fy0 - MARGIN: oy1 = fy1 + MARGIN
    End If
    If Not skipArrow Then
        For i = 0 To np - 1
            If kind(i) = 3 Then
                If bx0(i) < ox0 Then ox0 = bx0(i)
                If bx1(i) > ox1 Then ox1 = bx1(i)
                If by0(i) < oy0 Then oy0 = by0(i)
                If by1(i) > oy1 Then oy1 = by1(i)
            End If
        Next i
    End If
    If fx0 < ox0 Then ox0 = fx0
    If fx1 > ox1 Then ox1 = fx1
    If fy0 < oy0 Then oy0 = fy0
    If fy1 > oy1 Then oy1 = fy1
    hH = ox1 - ox0
    ll = oy1 - oy0

    If nStrips < 2 Then nStrips = 2
    baseW = ll \ nStrips
    remN = ll - baseW * nStrips
    ReDim widths(0 To nStrips - 1)
    ReDim bnd(0 To nStrips)
    bnd(0) = 0
    For k = 0 To nStrips - 1
        If k < nStrips - remN Then widths(k) = baseW Else widths(k) = baseW + 1
        bnd(k + 1) = bnd(k) + widths(k)
    Next k

    ' ---- danh sach duong theo thu tu: cat -> khung trong -> mui ten ----
    ReDim gx(0 To nPt + 10): ReDim gy(0 To nPt + 10)
    ReDim pgs(0 To np + 3): ReDim pge(0 To np + 3)
    ngp = 0: ngn = 0
    Dim cand() As Long, nCand As Long, revP() As Boolean, ci As Long
    ReDim cand(0 To np): ReDim revP(0 To np)
    nCand = 0
    For i = 0 To np - 1
        If keep(i) Then
            cand(nCand) = i
            nCand = nCand + 1
        End If
    Next i
    If ordMode <> 0 Or ordIns Then QR4Marks_CutOrder_V20 px, py, ps, pe, cand, nCand, revP, ordMode, ordIns, baseW, oy1
    For ci = 0 To nCand - 1
        i = cand(ci)
        pgs(ngp) = ngn
        If revP(i) Then
            For k = pe(i) To ps(i) Step -1
                gx(ngn) = oy1 - py(k): gy(ngn) = px(k) - ox0
                ngn = ngn + 1
            Next k
        Else
            For k = ps(i) To pe(i)
                gx(ngn) = oy1 - py(k): gy(ngn) = px(k) - ox0
                ngn = ngn + 1
            Next k
        End If
        pge(ngp) = ngn - 1
        ngp = ngp + 1
    Next ci
    pgs(ngp) = ngn
    gx(ngn) = oy1 - fy0: gy(ngn) = fx0 - ox0: ngn = ngn + 1
    gx(ngn) = oy1 - fy0: gy(ngn) = fx1 - ox0: ngn = ngn + 1
    gx(ngn) = oy1 - fy1: gy(ngn) = fx1 - ox0: ngn = ngn + 1
    gx(ngn) = oy1 - fy1: gy(ngn) = fx0 - ox0: ngn = ngn + 1
    gx(ngn) = oy1 - fy0: gy(ngn) = fx0 - ox0: ngn = ngn + 1
    pge(ngp) = ngn - 1
    ngp = ngp + 1
    If Not skipArrow Then
        For i = 0 To np - 1
            If kind(i) = 3 Then
                pgs(ngp) = ngn
                For k = ps(i) To pe(i)
                    gx(ngn) = oy1 - py(k): gy(ngn) = px(k) - ox0
                    ngn = ngn + 1
                Next k
                pge(ngp) = ngn - 1
                ngp = ngp + 1
            End If
        Next i
    End If

    ' ---- ghep tung dai ----
    Dim cgW As Long
    out = ""
    For k = 0 To nStrips - 1
        strip = ""
        For i = 0 To ngp - 1
            If pge(i) > pgs(i) Then
                QR4Marks_ConvClip_V20 gx, gy, pgs(i), pge(i), bnd(k), bnd(k + 1), strip
            End If
        Next i
        If k = 0 Then
            out = out & "U0,0 I" & CStr(widths(k)) & "," & CStr(hH) & " GF0,0; GB" & Format$(bc, "0000") & _
                  "; GP; U0,0 D0,0,0,40 U "
        Else
            out = out & "U0,0 I" & CStr(widths(k)) & "," & CStr(hH) & " GQ;GP; "
        End If
        If k = nStrips - 1 And copyN >= 2 Then
            ' Nhan ban: dai cuoi them khoang cach (mm*40) + lenh GC<so ban>,0
            cgW = widths(0) + CLng(copyGapMM * 40#)
            out = out & strip & " U" & CStr(widths(0)) & ",0 GE;U" & CStr(cgW) & ",0 @ GR" & CStr(cgW) & ";GC" & CStr(copyN) & ",0;"
        Else
            out = out & strip & " U" & CStr(widths(0)) & ",0 GE; @ GR" & CStr(widths(0)) & ";"
        End If
    Next k
    out = out & "VM0;"

    ff = FreeFile
    Open pltPath For Output As #ff
    Print #ff, out;
    Close #ff

    ' ---- penfile.txt: dung cau truc file mau (khung ngoai, net cat, khung trong, mui ten) ----
    pen_txt = "SP3;" & vbCrLf & "IN;" & vbCrLf
    For k = 1 To 8
        pen_txt = pen_txt & "VS32," & CStr(k) & ";" & vbCrLf
    Next k
    pen_txt = pen_txt & "WU0;" & vbCrLf
    For k = 1 To 8
        pen_txt = pen_txt & "PW0.350," & CStr(k) & ";" & vbCrLf
    Next k
    pen_txt = pen_txt & "LT;" & vbCrLf
    pen_txt = pen_txt & QR4Marks_PenRect_V20(ox0, oy0, ox1, oy1)
    pen_txt = pen_txt & "SP1;" & vbCrLf & "LT;" & vbCrLf
    For i = 0 To np - 1
        If keep(i) Then pen_txt = pen_txt & QR4Marks_PenPoly_V20(px, py, ps(i), pe(i))
    Next i
    pen_txt = pen_txt & "LT;" & vbCrLf
    pen_txt = pen_txt & QR4Marks_PenRect_V20(fx0, fy0, fx1, fy1)
    pen_txt = pen_txt & "SP8;" & vbCrLf & "LT;" & vbCrLf
    If Not skipArrow Then
        For i = 0 To np - 1
            If kind(i) = 3 Then pen_txt = pen_txt & QR4Marks_PenPoly_V20(px, py, ps(i), pe(i))
        Next i
    End If

    ff = FreeFile
    Open folderPath & "penfile.txt" For Output As #ff
    Print #ff, pen_txt;
    Close #ff
    Exit Sub

EH:
    Err.Raise Err.Number, "Conveyor", Err.Description
End Sub

' Kiem thu / dung lai: doi 1 file PLT tho cua Corel thanh PLT bang tai + penfile.txt (khong xoa file tho).
Public Sub QR4Marks_ConveyorFromFile_V20(ByVal rawFile As String, ByVal outPlt As String, ByVal folderPath As String, ByVal nStrips As Long, _
                                                  Optional ByVal copyN As Long = 1, Optional ByVal copyGapMM As Double = 0, _
                                                  Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False)
    Dim tmp As String
    tmp = Environ$("TEMP") & "\ovqr_conv_tmp.plt"
    FileCopy rawFile, tmp
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    QR4Marks_ExportConveyor_V20 tmp, outPlt, folderPath, 0, False, nStrips, copyN, copyGapMM, ordMode, ordIns
End Sub

Private Function QR4Marks_PenPoly_V20(px() As Long, py() As Long, ByVal a As Long, ByVal b As Long) As String
    Dim k As Long
    Dim s As String
    s = "PU" & CStr(px(a)) & " " & CStr(py(a)) & ";" & vbCrLf
    For k = a + 1 To b
        s = s & "PD" & CStr(px(k)) & " " & CStr(py(k)) & ";" & vbCrLf
    Next k
    QR4Marks_PenPoly_V20 = s
End Function

' ============================================================
' V20.10: THU TU CAT (Cutting Order) + XEM TRUOC
' Che do: 0 None (giu thu tu cua Corel), 1 Reduce Feed (it chay bang tai),
'         2 Reduce Travel (it di chuyen khong cat), 3 Strip Mode (cat xong dai nay moi sang dai sau).
' "Trong truoc": duong nam ben trong duong dong khac (lo chu, hinh long) duoc cat truoc.
' Duong bao ngoai cung (khung) luon cat cuoi cung khi doi thu tu.
' Truc bang tai: gx = oy1 - y  (y cang lon cang cat som).
' ============================================================
Public Function QR4Marks_OrdMode_V20(ByVal f As Object) As Long
    Dim m As Long
    m = 0
    On Error Resume Next
    m = CLng(f.cboOrder.ListIndex)
    On Error GoTo 0
    If m < 0 Or m > 3 Then m = 0
    QR4Marks_OrdMode_V20 = m
End Function

Private Function QR4Marks_PtInPoly_V20(px() As Long, py() As Long, ByVal a As Long, ByVal b As Long, _
                                       ByVal x As Double, ByVal y As Double) As Boolean
    ' Diem (x,y) co nam trong da giac dong px/py(a..b) (diem b trung diem a) hay khong.
    Dim i As Long, j As Long
    Dim ins As Boolean
    j = b - 1
    For i = a To b - 1
        If (py(i) > y) <> (py(j) > y) Then
            If x < (CDbl(px(j)) - px(i)) * (y - py(i)) / (CDbl(py(j)) - py(i)) + px(i) Then ins = Not ins
        End If
        j = i
    Next i
    QR4Marks_PtInPoly_V20 = ins
End Function

' Sap xep lai cac duong cat. idx(0..nc-1) = chi so duong (theo thu tu goc) -> ghi de bang thu tu moi.
' rev(chi so duong) = True: cat nguoc chieu (chi dung cho duong ho). feedOrg: goc truc bang tai (oy1).
Private Sub QR4Marks_CutOrder_V20(px() As Long, py() As Long, ps() As Long, pe() As Long, _
                                  idx() As Long, ByVal nc As Long, rev() As Boolean, _
                                  ByVal mode As Long, ByVal insides As Boolean, _
                                  ByVal bandW As Long, ByVal feedOrg As Long)
    Dim bx0() As Long, bx1() As Long, by0() As Long, by1() As Long
    Dim isCl() As Boolean, pend() As Long, dn() As Boolean, el() As Boolean
    Dim res() As Long
    Dim pcn() As Long, pmb() As Long, npair As Long
    Dim c As Long, m As Long, k As Long, i As Long, j As Long
    Dim s As Long, e As Long
    Dim lastC As Long
    Dim bestArea As Double, area As Double
    Dim okAll As Boolean, okPt As Boolean
    Dim nres As Long, remaining As Long
    Dim curX As Double, curY As Double
    Dim f0 As Long, b0 As Long, bnd As Long
    Dim bc As Long, bd As Double, d As Double, d1 As Double, br As Boolean, r As Boolean
    Dim anyEl As Boolean
    Dim dx As Double, dy As Double
    Dim fk As Long

    If nc < 2 Then Exit Sub
    If mode = 0 And Not insides Then Exit Sub

    ReDim bx0(0 To nc): ReDim bx1(0 To nc): ReDim by0(0 To nc): ReDim by1(0 To nc)
    ReDim isCl(0 To nc): ReDim pend(0 To nc): ReDim dn(0 To nc): ReDim el(0 To nc)
    ReDim res(0 To nc)
    ReDim pcn(0 To 255): ReDim pmb(0 To 255)
    npair = 0

    For c = 0 To nc - 1
        i = idx(c)
        s = ps(i): e = pe(i)
        bx0(c) = px(s): bx1(c) = px(s): by0(c) = py(s): by1(c) = py(s)
        For k = s To e
            If px(k) < bx0(c) Then bx0(c) = px(k)
            If px(k) > bx1(c) Then bx1(c) = px(k)
            If py(k) < by0(c) Then by0(c) = py(k)
            If py(k) > by1(c) Then by1(c) = py(k)
        Next k
        isCl(c) = (e - s >= 3) And (px(s) = px(e)) And (py(s) = py(e))
        rev(i) = False
    Next c

    ' duong bao tat ca duong con lai (khung): luon cat cuoi cung
    lastC = -1: bestArea = -1
    For c = 0 To nc - 1
        If isCl(c) Then
            okAll = True
            For m = 0 To nc - 1
                If m <> c Then
                    If bx0(m) < bx0(c) Or bx1(m) > bx1(c) Or by0(m) < by0(c) Or by1(m) > by1(c) Then
                        okAll = False: Exit For
                    End If
                End If
            Next m
            If okAll Then
                area = CDbl(bx1(c) - bx0(c)) * CDbl(by1(c) - by0(c))
                If area > bestArea Then bestArea = area: lastC = c
            End If
        End If
    Next c

    ' quan he long nhau: duong m nam trong duong dong c
    If insides Then
        For c = 0 To nc - 1
            If isCl(c) Then
                For m = 0 To nc - 1
                    If m <> c Then
                        If bx0(m) >= bx0(c) And bx1(m) <= bx1(c) And by0(m) >= by0(c) And by1(m) <= by1(c) Then
                            If Not (bx0(m) = bx0(c) And bx1(m) = bx1(c) And by0(m) = by0(c) And by1(m) = by1(c)) Then
                                j = idx(m)
                                i = idx(c)
                                okPt = QR4Marks_PtInPoly_V20(px, py, ps(i), pe(i), px(ps(j)), py(ps(j)))
                                If Not okPt Then
                                    k = ps(j) + (pe(j) - ps(j) + 1) \ 2
                                    okPt = QR4Marks_PtInPoly_V20(px, py, ps(i), pe(i), px(k), py(k))
                                End If
                                If okPt Then
                                    If npair > UBound(pcn) Then
                                        ReDim Preserve pcn(0 To npair * 2): ReDim Preserve pmb(0 To npair * 2)
                                    End If
                                    pcn(npair) = c: pmb(npair) = m
                                    npair = npair + 1
                                    pend(c) = pend(c) + 1
                                End If
                            End If
                        End If
                    End If
                Next m
            End If
        Next c
    End If

    ' diem xuat phat: goc (gx=0, gy=0) = (xmin, ymax)
    curX = bx0(0): curY = by1(0)
    For c = 1 To nc - 1
        If bx0(c) < curX Then curX = bx0(c)
        If by1(c) > curY Then curY = by1(c)
    Next c

    remaining = nc
    If lastC >= 0 Then remaining = nc - 1
    nres = 0

    Do While nres < remaining
        anyEl = False
        For c = 0 To nc - 1
            el(c) = (Not dn(c)) And (c <> lastC) And (pend(c) = 0)
            If el(c) Then anyEl = True
        Next c
        If Not anyEl Then
            For c = 0 To nc - 1
                el(c) = (Not dn(c)) And (c <> lastC)
            Next c
        End If

        If mode = 1 Then
            f0 = 2147483647
            For c = 0 To nc - 1
                If el(c) Then
                    If -by1(c) < f0 Then f0 = -by1(c)
                End If
            Next c
            For c = 0 To nc - 1
                If el(c) Then
                    If -by1(c) > f0 + ORD_FEEDWIN_V20 Then el(c) = False
                End If
            Next c
        ElseIf mode = 3 Then
            b0 = 2147483647
            For c = 0 To nc - 1
                If el(c) Then
                    bnd = QR4Marks_OrdBand_V20(by0(c), by1(c), bandW, feedOrg)
                    If bnd < b0 Then b0 = bnd
                End If
            Next c
            For c = 0 To nc - 1
                If el(c) Then
                    If QR4Marks_OrdBand_V20(by0(c), by1(c), bandW, feedOrg) <> b0 Then el(c) = False
                End If
            Next c
        End If

        bc = -1: bd = 0: br = False
        For c = 0 To nc - 1
            If el(c) Then
                If mode = 0 Then
                    bc = c: br = False
                    Exit For
                End If
                i = idx(c)
                dx = CDbl(px(ps(i))) - curX: dy = CDbl(py(ps(i))) - curY
                d = dx * dx + dy * dy
                r = False
                If Not isCl(c) Then
                    dx = CDbl(px(pe(i))) - curX: dy = CDbl(py(pe(i))) - curY
                    d1 = dx * dx + dy * dy
                    If d1 < d Then d = d1: r = True
                End If
                If bc < 0 Then
                    bd = d: bc = c: br = r
                ElseIf d < bd Then
                    bd = d: bc = c: br = r
                End If
            End If
        Next c

        If bc < 0 Then Exit Do
        dn(bc) = True
        i = idx(bc)
        rev(i) = br
        res(nres) = i
        nres = nres + 1
        For k = 0 To npair - 1
            If pmb(k) = bc Then pend(pcn(k)) = pend(pcn(k)) - 1
        Next k
        If br Then
            curX = px(ps(i)): curY = py(ps(i))
        Else
            curX = px(pe(i)): curY = py(pe(i))
        End If
    Loop

    If lastC >= 0 Then
        res(nres) = idx(lastC)
        nres = nres + 1
    End If
    For c = 0 To nres - 1
        idx(c) = res(c)
    Next c
End Sub

Private Function QR4Marks_OrdBand_V20(ByVal y0 As Long, ByVal y1 As Long, ByVal bandW As Long, ByVal feedOrg As Long) As Long
    Dim cy As Double
    If bandW <= 0 Then
        QR4Marks_OrdBand_V20 = 0
        Exit Function
    End If
    cy = (CDbl(y0) + CDbl(y1)) / 2#
    QR4Marks_OrdBand_V20 = CLng(Int((CDbl(feedOrg) - cy) / CDbl(bandW)))
End Function

' ---------- kiem thu: doi 1 file PLT tho thanh PLT 1 trang (khong bang tai), co thu tu cat ----------
Public Sub QR4Marks_SingleFromFile_V20(ByVal rawFile As String, ByVal outPlt As String, _
                                       Optional ByVal ordMode As Long = 0, Optional ByVal ordIns As Boolean = False)
    Dim tmp As String
    tmp = Environ$("TEMP") & "\ovqr_single_tmp.plt"
    FileCopy rawFile, tmp
    QR4Marks_ConvertPltFile_V20 tmp, outPlt, 0, True, ordMode, ordIns
End Sub

' ============================================================
' XEM TRUOC (panel ben phai cua form)
' Xem truoc = doc lai chinh noi dung file PLT se xuat (da co thu tu cat, da chia dai).
' ============================================================
Public Sub QR4Marks_PvReset_V20()
    g_PvOpen = False
    g_PvHave = False
    g_PvPlaying = False
    g_PvNPc = 0
    g_PvShown = 0
End Sub

Public Sub QR4Marks_PvStop_V20()
    g_PvPlaying = False
    g_PvOpen = False
End Sub

Public Sub QR4Marks_PvOpen_V20(ByVal f As Object)
    QR4Marks_SetSettingsOpen_V20 f, False
    QR4Marks_PvRefresh_V20 f
End Sub

Public Sub QR4Marks_PvClose_V20(ByVal f As Object)
    g_PvPlaying = False
    g_PvOpen = False
    f.cmdPvPlay.Caption = VN("Ch\u1ea1y th\u1eed")
    QR4Marks_SetSettingsOpen_V20 f, True
End Sub

Public Sub QR4Marks_OrdSync_V20(ByVal f As Object, ByVal src As Long)
    ' Dong bo o "Che do cat" ben trai (cboOrder/chkOrdIn) va tren panel xem truoc (cboOrder2/chkOrdIn2).
    ' src = 0: doi o ben trai; src = 1: doi o tren panel.
    If g_OrdSync Then Exit Sub
    g_OrdSync = True
    On Error Resume Next
    If src = 1 Then
        f.cboOrder.ListIndex = f.cboOrder2.ListIndex
        f.chkOrdIn.Value = f.chkOrdIn2.Value
    Else
        f.cboOrder2.ListIndex = f.cboOrder.ListIndex
        f.chkOrdIn2.Value = f.chkOrdIn.Value
    End If
    On Error GoTo 0
    g_OrdSync = False
    QR4Marks_PvOnChange_V20 f
End Sub

Public Sub QR4Marks_PvOnChange_V20(ByVal f As Object)
    ' Doi che do / tick "Trong truoc" khi panel dang mo -> dung lai xem truoc.
    If Not g_PvOpen Then Exit Sub
    If Not g_PvHave Then Exit Sub
    If g_PvPlaying Then g_PvPlaying = False
    QR4Marks_PvBuild_V20 f
End Sub

Private Function QR4Marks_PvReadFile_V20(ByVal p As String) As String
    Dim ff As Integer
    Dim t As String
    ff = FreeFile
    Open p For Binary Access Read As #ff
    t = Space$(LOF(ff))
    Get #ff, , t
    Close #ff
    QR4Marks_PvReadFile_V20 = t
End Function

' Xuat vung chon dang chon ra PLT tho (nhu khi xuat that) va giu lai trong bo nho.
Public Sub QR4Marks_PvRefresh_V20(ByVal f As Object)
    Dim doc As Document
    Dim ef As ExportFilter
    Dim sel As ShapeRange
    Dim s As Shape
    Dim qrList As New Collection
    Dim bcList As New Collection
    Dim passCol As New Collection
    Dim qrShape As Shape
    Dim oldQR As Boolean, qrHid As Boolean
    Dim bcOld() As Boolean, bcHid As Boolean
    Dim bi As Long
    Dim rawPath As String
    Dim midOn As Boolean

    On Error GoTo EH

    g_PvHave = False
    If Documents.Count = 0 Then
        QR4Marks_Msg_V20 VN("Ch\u01b0a c\u00f3 t\u00e0i li\u1ec7u CorelDRAW."), vbExclamation, VN("XEM TR\u01af\u1edaC")
        Exit Sub
    End If
    If ActiveSelectionRange.Count = 0 Then
        QR4Marks_Msg_V20 VN("H\u00e3y ch\u1ecdn c\u1ee5m c\u00f4ng vi\u1ec7c c\u1ea7n xem tr\u01b0\u1edbc, r\u1ed3i b\u1ea5m C\u1eadp nh\u1eadt."), vbExclamation, VN("XEM TR\u01af\u1edaC")
        Exit Sub
    End If

    Set doc = ActiveDocument
    Set sel = ActiveSelectionRange
    midOn = QR4Marks_HasMidMarks_V20(sel)

    For Each s In sel
        QR4Marks_FindQRRecursive_V20 s, qrList
    Next s
    If qrList.Count >= 1 Then
        Set qrShape = qrList.Item(1)
        oldQR = qrShape.Visible
        qrShape.Visible = False
        qrHid = True
    End If

    For Each s In sel
        QR4Marks_FindBarcodeRecursive_V20 s, bcList
        QR4Marks_FindPassRecursive_V20 s, bcList
    Next s
    If bcList.Count > 0 Then
        ReDim bcOld(1 To bcList.Count)
        For bi = 1 To bcList.Count
            bcOld(bi) = bcList.Item(bi).Visible
            bcList.Item(bi).Visible = False
        Next bi
        bcHid = True
    End If

    ActiveWindow.Refresh
    rawPath = Environ$("TEMP") & "\ovqr_pv_raw.plt"
    On Error Resume Next
    Kill rawPath
    On Error GoTo EH
    Set ef = doc.ExportEx(rawPath, cdrPLT, cdrSelection)
    ef.Finish

    If qrHid Then
        qrShape.Visible = oldQR
        qrHid = False
    End If
    If bcHid Then
        For bi = 1 To bcList.Count
            bcList.Item(bi).Visible = bcOld(bi)
        Next bi
        bcHid = False
    End If
    ActiveWindow.Refresh

    g_PvRaw = QR4Marks_PvReadFile_V20(rawPath)
    On Error Resume Next
    Kill rawPath
    On Error GoTo EH

    g_PvNConv = 0
    If midOn Then
        For Each s In sel
            QR4Marks_FindPassRecursive_V20 s, passCol
        Next s
        g_PvNConv = passCol.Count
    End If
    g_PvHave = True
    QR4Marks_PvBuild_V20 f
    Exit Sub

EH:
    On Error Resume Next
    If qrHid Then qrShape.Visible = oldQR
    If bcHid Then
        For bi = 1 To bcList.Count
            bcList.Item(bi).Visible = bcOld(bi)
        Next bi
    End If
    QR4Marks_Msg_V20 VN("Kh\u00f4ng xem tr\u01b0\u1edbc \u0111\u01b0\u1ee3c: ") & Err.Description, vbExclamation, VN("XEM TR\u01af\u1edaC")
End Sub

' Tao lai noi dung PLT theo thu tu cat dang chon va ve lai.
Public Sub QR4Marks_PvBuild_V20(ByVal f As Object)
    Dim mode As Long, ins As Boolean
    Dim txt As String
    Dim tmpDir As String, tmpRaw As String, tmpPlt As String
    Dim ff As Integer
    Dim i As Long
    Dim trav As Double, back As Double
    Dim dx As Double, dy As Double
    Dim ex As Long, ey As Long, sx As Long, sy As Long

    On Error GoTo EH
    If Not g_PvHave Then Exit Sub

    mode = QR4Marks_OrdMode_V20(f)
    ins = CBool(f.chkOrdIn.Value)
    tmpDir = Environ$("TEMP") & "\"

    If g_PvNConv >= 2 Then
        tmpRaw = tmpDir & "ovqr_pv_c.plt"
        tmpPlt = tmpDir & "ovqr_pv_out.plt"
        ff = FreeFile
        Open tmpRaw For Output As #ff
        Print #ff, g_PvRaw;
        Close #ff
        QR4Marks_ExportConveyor_V20 tmpRaw, tmpPlt, tmpDir, 0, CBool(f.chkNoArrow.Value), g_PvNConv, 1, 0, mode, ins
        txt = QR4Marks_PvReadFile_V20(tmpPlt)
        Kill tmpPlt
    Else
        txt = QR4Marks_HpglToSwp_V20(g_PvRaw, 0, CBool(f.chkNoArrow.Value), mode, ins)
    End If

    If Len(txt) = 0 Then
        g_PvHave = False
        QR4Marks_Msg_V20 VN("Kh\u00f4ng c\u00f3 \u0111\u01b0\u1eddng c\u1eaft (SP kh\u00e1c 8) trong v\u00f9ng ch\u1ecdn."), vbExclamation, VN("XEM TR\u01af\u1edaC")
        Exit Sub
    End If

    QR4Marks_PvParse_V20 txt

    ' thong ke: di chuyen khong cat, lui bang tai (chi tinh trong cung 1 dai)
    trav = 0: back = 0
    For i = 1 To g_PvNPc - 1
        If g_PvPcStr(i) = g_PvPcStr(i - 1) Then
            ex = g_PvPtX(g_PvPcE(i - 1)): ey = g_PvPtY(g_PvPcE(i - 1))
            sx = g_PvPtX(g_PvPcS(i)): sy = g_PvPtY(g_PvPcS(i))
            dx = CDbl(sx) - ex: dy = CDbl(sy) - ey
            trav = trav + Sqr(dx * dx + dy * dy)
            If ex > sx Then back = back + (ex - sx)
        End If
    Next i

    f.lblPvStat.Caption = VN("\u0110o\u1ea1n c\u1eaft: ") & CStr(g_PvNPc) & VN("   |   Kh\u1ed5: ") & Format$(g_PvLen / 40#, "0") & " x " & _
                          Format$(g_PvHgt / 40#, "0") & " mm" & IIf(g_PvNStr >= 2, "   |   " & CStr(g_PvNStr) & VN(" d\u1ea3i"), "") & vbCrLf & _
                          VN("Di chuy\u1ec3n kh\u00f4ng c\u1eaft: ") & Format$(trav / 40000#, "0.00") & VN(" m   |   L\u00f9i b\u0103ng t\u1ea3i: ") & _
                          Format$(back / 40000#, "0.00") & " m"

    QR4Marks_PvFit_V20
    g_PvShown = g_PvNPc
    g_PvHi = False
    QR4Marks_PvRedraw_V20 f
    Exit Sub

EH:
    QR4Marks_Msg_V20 VN("Kh\u00f4ng d\u1ef1ng \u0111\u01b0\u1ee3c xem tr\u01b0\u1edbc: ") & Err.Description, vbExclamation, VN("XEM TR\u01af\u1edaC")
End Sub

' Doc noi dung PLT dang SignWorkPro (M..K..) thanh cac doan; toa do toan cuc theo truc bang tai.
Private Sub QR4Marks_PvParse_V20(ByVal txt As String)
    Dim tk() As String, cv() As String
    Dim t As String, ch As String
    Dim i As Long, j As Long
    Dim off As Long, wSum As Long, w As Long, h As Long

    txt = Replace(txt, vbCr, " ")
    txt = Replace(txt, vbLf, " ")
    txt = Replace(txt, ";", " ")
    tk = Split(txt, " ")

    ReDim g_PvPtX(0 To 4096): ReDim g_PvPtY(0 To 4096)
    ReDim g_PvPcS(0 To 1024): ReDim g_PvPcE(0 To 1024): ReDim g_PvPcStr(0 To 1024)
    ReDim g_PvBnd(0 To 1024)
    g_PvNPt = 0: g_PvNPc = 0: g_PvNStr = 0
    g_PvLen = 0: g_PvHgt = 0
    off = 0: wSum = 0
    g_PvBnd(0) = 0

    For i = 0 To UBound(tk)
        t = tk(i)
        If Len(t) > 1 Then
            ch = Left$(t, 1)
            If ch = "I" Then
                If Mid$(t, 2, 1) >= "0" And Mid$(t, 2, 1) <= "9" Then
                    cv = Split(Mid$(t, 2), ",")
                    If UBound(cv) >= 1 Then
                        w = CLng(Val(cv(0))): h = CLng(Val(cv(1)))
                        off = wSum
                        wSum = wSum + w
                        g_PvNStr = g_PvNStr + 1
                        If g_PvNStr <= 1024 Then g_PvBnd(g_PvNStr) = wSum
                        If h > g_PvHgt Then g_PvHgt = h
                    End If
                End If
            ElseIf ch = "M" Then
                cv = Split(Mid$(t, 2), ",")
                If UBound(cv) >= 1 Then
                    If g_PvNPc > UBound(g_PvPcS) Then
                        ReDim Preserve g_PvPcS(0 To g_PvNPc * 2): ReDim Preserve g_PvPcE(0 To g_PvNPc * 2)
                        ReDim Preserve g_PvPcStr(0 To g_PvNPc * 2)
                    End If
                    If g_PvNPt > UBound(g_PvPtX) - 2 Then
                        ReDim Preserve g_PvPtX(0 To g_PvNPt * 2): ReDim Preserve g_PvPtY(0 To g_PvNPt * 2)
                    End If
                    g_PvPtX(g_PvNPt) = off + CLng(Val(cv(0))): g_PvPtY(g_PvNPt) = CLng(Val(cv(1)))
                    g_PvPcS(g_PvNPc) = g_PvNPt: g_PvPcE(g_PvNPc) = g_PvNPt
                    g_PvPcStr(g_PvNPc) = g_PvNStr
                    g_PvNPt = g_PvNPt + 1
                    g_PvNPc = g_PvNPc + 1
                End If
            ElseIf ch = "K" Then
                If g_PvNPc > 0 Then
                    cv = Split(Mid$(t, 2), ",")
                    For j = 0 To UBound(cv) - 1 Step 2
                        If g_PvNPt > UBound(g_PvPtX) - 2 Then
                            ReDim Preserve g_PvPtX(0 To g_PvNPt * 2): ReDim Preserve g_PvPtY(0 To g_PvNPt * 2)
                        End If
                        g_PvPtX(g_PvNPt) = off + CLng(Val(cv(j))): g_PvPtY(g_PvNPt) = CLng(Val(cv(j + 1)))
                        g_PvNPt = g_PvNPt + 1
                    Next j
                    g_PvPcE(g_PvNPc - 1) = g_PvNPt - 1
                End If
            End If
        End If
    Next i
    g_PvLen = wSum
End Sub

Private Sub QR4Marks_PvInitBuf_V20()
    Dim sz As Long, i As Long
    sz = 54 + PV_STRIDE * PV_H
    ReDim g_PvBuf(0 To sz - 1)
    g_PvBuf(0) = 66: g_PvBuf(1) = 77
    QR4Marks_PvPutLong_V20 2, sz
    QR4Marks_PvPutLong_V20 10, 54
    QR4Marks_PvPutLong_V20 14, 40
    QR4Marks_PvPutLong_V20 18, PV_W
    QR4Marks_PvPutLong_V20 22, PV_H
    g_PvBuf(26) = 1
    g_PvBuf(28) = 24
    QR4Marks_PvPutLong_V20 34, PV_STRIDE * PV_H
    QR4Marks_PvPutLong_V20 38, 2835
    QR4Marks_PvPutLong_V20 42, 2835
End Sub

Private Sub QR4Marks_PvPutLong_V20(ByVal pos As Long, ByVal v As Long)
    g_PvBuf(pos) = v And &HFF&
    g_PvBuf(pos + 1) = (v \ &H100&) And &HFF&
    g_PvBuf(pos + 2) = (v \ &H10000) And &HFF&
    g_PvBuf(pos + 3) = (v \ &H1000000) And &HFF&
End Sub

Private Sub QR4Marks_PvClear_V20()
    Dim i As Long
    If Not g_PvBufOk Then
        QR4Marks_PvInitBuf_V20
        g_PvBufOk = True
    End If
    For i = 54 To UBound(g_PvBuf)
        g_PvBuf(i) = 255
    Next i
End Sub

Private Sub QR4Marks_PvPix_V20(ByVal x As Long, ByVal y As Long, ByVal cb As Long, ByVal cg As Long, ByVal cr As Long)
    Dim o As Long
    If x < 0 Or x >= PV_W Or y < 0 Or y >= PV_H Then Exit Sub
    o = 54 + (PV_H - 1 - y) * PV_STRIDE + x * 3
    g_PvBuf(o) = cb: g_PvBuf(o + 1) = cg: g_PvBuf(o + 2) = cr
End Sub

' Ve doan thang (toa do man hinh, don vi pixel), cat theo khung anh roi Bresenham.
Private Sub QR4Marks_PvLine_V20(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                                ByVal cb As Long, ByVal cg As Long, ByVal cr As Long, ByVal thick As Long)
    Dim t0 As Double, t1 As Double, dx As Double, dy As Double, rr As Double
    Dim p(0 To 3) As Double, q(0 To 3) As Double
    Dim k As Long
    Dim ax As Long, ay As Long, ex As Long, ey As Long
    Dim stx As Long, sty As Long, ddx As Long, ddy As Long, er As Long, e2 As Long

    dx = x1 - x0: dy = y1 - y0
    p(0) = -dx: q(0) = x0
    p(1) = dx: q(1) = (PV_W - 1) - x0
    p(2) = -dy: q(2) = y0
    p(3) = dy: q(3) = (PV_H - 1) - y0
    t0 = 0: t1 = 1
    For k = 0 To 3
        If p(k) = 0 Then
            If q(k) < 0 Then Exit Sub
        Else
            rr = q(k) / p(k)
            If p(k) < 0 Then
                If rr > t1 Then Exit Sub
                If rr > t0 Then t0 = rr
            Else
                If rr < t0 Then Exit Sub
                If rr < t1 Then t1 = rr
            End If
        End If
    Next k

    ax = CLng(x0 + t0 * dx): ay = CLng(y0 + t0 * dy)
    ex = CLng(x0 + t1 * dx): ey = CLng(y0 + t1 * dy)
    ddx = Abs(ex - ax): ddy = -Abs(ey - ay)
    If ax < ex Then stx = 1 Else stx = -1
    If ay < ey Then sty = 1 Else sty = -1
    er = ddx + ddy
    Do
        QR4Marks_PvPix_V20 ax, ay, cb, cg, cr
        If thick > 1 Then
            QR4Marks_PvPix_V20 ax + 1, ay, cb, cg, cr
            QR4Marks_PvPix_V20 ax, ay + 1, cb, cg, cr
        End If
        If ax = ex And ay = ey Then Exit Do
        e2 = 2 * er
        If e2 >= ddy Then er = er + ddy: ax = ax + stx
        If e2 <= ddx Then er = er + ddx: ay = ay + sty
    Loop
End Sub

Private Function QR4Marks_PvSX_V20(ByVal gx As Double) As Double
    QR4Marks_PvSX_V20 = (gx - g_PvVX) * g_PvScale
End Function

Private Function QR4Marks_PvSY_V20(ByVal gy As Double) As Double
    QR4Marks_PvSY_V20 = (PV_H - 1) - (gy - g_PvVY) * g_PvScale
End Function

Private Sub QR4Marks_PvFit_V20()
    Dim a As Double, b As Double
    If g_PvLen <= 0 Or g_PvHgt <= 0 Then Exit Sub
    a = (PV_W - 24) / CDbl(g_PvLen)
    b = (PV_H - 24) / CDbl(g_PvHgt)
    If a < b Then g_PvScale = a Else g_PvScale = b
    g_PvVX = -((PV_W / g_PvScale) - g_PvLen) / 2
    g_PvVY = -((PV_H / g_PvScale) - g_PvHgt) / 2
End Sub

' Ve 1 doan (k) len anh: net noi tu cuoi doan truoc (cam) roi doan cat.
Private Sub QR4Marks_PvDrawPiece_V20(ByVal k As Long, ByVal showTravel As Boolean, ByVal red As Boolean)
    Dim j As Long
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    If k < 0 Or k >= g_PvNPc Then Exit Sub
    If showTravel And Not red Then
        ' duong di chuyen chi ve mot lan (khi doan duoc ve lan dau); khi ve lai mau den se phu len nen khong ve them
    End If
    For j = g_PvPcS(k) To g_PvPcE(k) - 1
        x0 = QR4Marks_PvSX_V20(g_PvPtX(j)): y0 = QR4Marks_PvSY_V20(g_PvPtY(j))
        x1 = QR4Marks_PvSX_V20(g_PvPtX(j + 1)): y1 = QR4Marks_PvSY_V20(g_PvPtY(j + 1))
        If red Then
            QR4Marks_PvLine_V20 x0, y0, x1, y1, 0, 0, 230, 1
        Else
            QR4Marks_PvLine_V20 x0, y0, x1, y1, 20, 20, 20, 1
        End If
    Next j
End Sub

Private Sub QR4Marks_PvDrawTravel_V20(ByVal k As Long)
    ' net di chuyen khong cat tu cuoi doan k-1 den dau doan k (cung dai)
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    If k <= 0 Or k >= g_PvNPc Then Exit Sub
    If g_PvPcStr(k) <> g_PvPcStr(k - 1) Then Exit Sub
    x0 = QR4Marks_PvSX_V20(g_PvPtX(g_PvPcE(k - 1))): y0 = QR4Marks_PvSY_V20(g_PvPtY(g_PvPcE(k - 1)))
    x1 = QR4Marks_PvSX_V20(g_PvPtX(g_PvPcS(k))): y1 = QR4Marks_PvSY_V20(g_PvPtY(g_PvPcS(k)))
    QR4Marks_PvLine_V20 x0, y0, x1, y1, 60, 170, 255, 1
End Sub

' Ve nen: khung kho + ranh gioi cac dai.
Private Sub QR4Marks_PvDrawBase_V20()
    Dim k As Long
    Dim xa As Double, ya As Double, xb As Double, yb As Double
    QR4Marks_PvClear_V20
    xa = QR4Marks_PvSX_V20(0): xb = QR4Marks_PvSX_V20(g_PvLen)
    ya = QR4Marks_PvSY_V20(0): yb = QR4Marks_PvSY_V20(g_PvHgt)
    QR4Marks_PvLine_V20 xa, ya, xb, ya, 190, 190, 190, 1
    QR4Marks_PvLine_V20 xb, ya, xb, yb, 190, 190, 190, 1
    QR4Marks_PvLine_V20 xb, yb, xa, yb, 190, 190, 190, 1
    QR4Marks_PvLine_V20 xa, yb, xa, ya, 190, 190, 190, 1
    If g_PvNStr >= 2 Then
        For k = 1 To g_PvNStr - 1
            xa = QR4Marks_PvSX_V20(g_PvBnd(k))
            QR4Marks_PvLine_V20 xa, ya, xa, yb, 235, 180, 120, 1
        Next k
    End If
End Sub

Private Sub QR4Marks_PvShow_V20(ByVal f As Object)
    Dim p As String
    Dim ff As Integer
    p = Environ$("TEMP") & "\ovqr_pv.bmp"
    On Error Resume Next
    Kill p
    On Error GoTo 0
    ff = FreeFile
    Open p For Binary Access Write As #ff
    Put #ff, , g_PvBuf
    Close #ff
    Set f.imgPrev.Picture = LoadPicture(p)
End Sub

' Ve lai tu dau den doan g_PvShown (hien thi tinh).
Private Sub QR4Marks_PvRedraw_V20(ByVal f As Object)
    Dim k As Long
    Dim showT As Boolean
    showT = False
    On Error Resume Next
    showT = CBool(f.chkPvTravel.Value)
    On Error GoTo 0
    QR4Marks_PvDrawBase_V20
    For k = 0 To g_PvShown - 1
        If showT Then QR4Marks_PvDrawTravel_V20 k
        QR4Marks_PvDrawPiece_V20 k, False, False
    Next k
    If g_PvHi And g_PvShown > 0 Then QR4Marks_PvDrawPiece_V20 g_PvShown - 1, False, True
    QR4Marks_PvShow_V20 f
End Sub

Public Sub QR4Marks_PvZoom_V20(ByVal f As Object, ByVal dirn As Long)
    Dim cx As Double, cy As Double
    If g_PvNPc = 0 Then Exit Sub
    If dirn = 9 Then
        QR4Marks_PvRedraw_V20 f
        Exit Sub
    End If
    If dirn = 0 Then
        QR4Marks_PvFit_V20
    Else
        cx = g_PvVX + (PV_W / 2#) / g_PvScale
        cy = g_PvVY + (PV_H / 2#) / g_PvScale
        If dirn > 0 Then g_PvScale = g_PvScale * 1.5 Else g_PvScale = g_PvScale / 1.5
        g_PvVX = cx - (PV_W / 2#) / g_PvScale
        g_PvVY = cy - (PV_H / 2#) / g_PvScale
    End If
    QR4Marks_PvRedraw_V20 f
End Sub

' Keo chuot de di chuyen khung nhin: phase 0 = nhan, 1 = tha.
Public Sub QR4Marks_PvMouse_V20(ByVal f As Object, ByVal phase As Long, ByVal x As Single, ByVal y As Single)
    Dim kx As Double, ky As Double
    If g_PvNPc = 0 Then Exit Sub
    If phase = 0 Then
        g_PvDragX = x: g_PvDragY = y
        Exit Sub
    End If
    On Error Resume Next
    kx = PV_W / f.imgPrev.InsideWidth
    ky = PV_H / f.imgPrev.InsideHeight
    On Error GoTo 0
    If kx <= 0 Then kx = 1
    If ky <= 0 Then ky = 1
    If Abs(x - g_PvDragX) * kx < 3 And Abs(y - g_PvDragY) * ky < 3 Then Exit Sub
    g_PvVX = g_PvVX - ((x - g_PvDragX) * kx) / g_PvScale
    g_PvVY = g_PvVY + ((y - g_PvDragY) * ky) / g_PvScale
    QR4Marks_PvRedraw_V20 f
End Sub

Public Sub QR4Marks_PvNext_V20(ByVal f As Object)
    Dim showT As Boolean
    If g_PvNPc = 0 Then Exit Sub
    If g_PvPlaying Then
        g_PvPlaying = False
        Exit Sub
    End If
    showT = CBool(f.chkPvTravel.Value)
    If g_PvShown >= g_PvNPc Or g_PvShown <= 0 Then
        g_PvShown = 0
        QR4Marks_PvDrawBase_V20
    Else
        QR4Marks_PvDrawPiece_V20 g_PvShown - 1, False, False
    End If
    If showT Then QR4Marks_PvDrawTravel_V20 g_PvShown
    QR4Marks_PvDrawPiece_V20 g_PvShown, False, True
    g_PvShown = g_PvShown + 1
    g_PvHi = True
    QR4Marks_PvShow_V20 f
    f.lblPvStep.Caption = CStr(g_PvShown) & " / " & CStr(g_PvNPc)
End Sub

Public Sub QR4Marks_PvPlay_V20(ByVal f As Object)
    Dim stepN As Long, n As Long
    Dim showT As Boolean
    Dim t As Single
    Dim spd As Variant

    If g_PvPlaying Then
        g_PvPlaying = False
        Exit Sub
    End If
    If g_PvNPc = 0 Then Exit Sub

    spd = Array(1, 2, 5, 10, 50, 200)
    stepN = 5
    On Error Resume Next
    stepN = CLng(spd(f.cboPvSpd.ListIndex))
    On Error GoTo 0
    If stepN < 1 Then stepN = 1
    showT = CBool(f.chkPvTravel.Value)

    g_PvPlaying = True
    f.cmdPvPlay.Caption = VN("D\u1eebng")
    If g_PvShown >= g_PvNPc Or g_PvShown <= 0 Then
        g_PvShown = 0
        QR4Marks_PvDrawBase_V20
    End If

    Do While g_PvPlaying And g_PvShown < g_PvNPc
        n = 0
        Do While n < stepN And g_PvShown < g_PvNPc
            If g_PvShown > 0 Then QR4Marks_PvDrawPiece_V20 g_PvShown - 1, False, False
            If showT Then QR4Marks_PvDrawTravel_V20 g_PvShown
            QR4Marks_PvDrawPiece_V20 g_PvShown, False, True
            g_PvShown = g_PvShown + 1
            n = n + 1
        Loop
        g_PvHi = True
        QR4Marks_PvShow_V20 f
        f.lblPvStep.Caption = CStr(g_PvShown) & " / " & CStr(g_PvNPc)
        t = Timer + 0.03
        Do While Timer < t
            DoEvents
        Loop
    Loop

    If g_PvOpen Then
        On Error Resume Next
        If g_PvShown >= g_PvNPc Then
            QR4Marks_PvDrawPiece_V20 g_PvNPc - 1, False, False
            g_PvHi = False
            QR4Marks_PvShow_V20 f
        End If
        f.cmdPvPlay.Caption = VN("Ch\u1ea1y th\u1eed")
    End If
    g_PvPlaying = False
End Sub

' Kiem thu xem truoc: nap file PLT tho (khong can chon trong Corel) roi mo panel xem truoc.
Public Sub QR4Marks_PvTestFromFile_V20(ByVal rawFile As String, ByVal nPass As Long)
    Dim f As Object
    Set f = QR4Marks_GetForm_V20()
    f.Show vbModeless
    QR4Marks_SetSettingsOpen_V20 f, False
    f.Top = 5
    g_PvOpen = True
    g_PvRaw = QR4Marks_PvReadFile_V20(rawFile)
    g_PvNConv = nPass
    g_PvHave = True
    QR4Marks_PvBuild_V20 f
End Sub


Private Function QR4Marks_Ico_qr_V20() As String
    Dim s As String
    s = s & "AAABAAYAEBAAAAAAIADnAgAAZgAAABQUAAAAACAAIwQAAE0DAAAYGAAAAAAgAKEFAABwBwAAICAAAAAAIADKBgAAEQ0AADAwAAAAACAAgAsAANsTAAAAAAAAAAAgAJsDAABbHwAAiVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACrklEQVR4Xk1TS2sTURT+zp1pHmqKBQVJOncSLQS6Laj4oLVCRagLt/6KulZwIRVcuRase8GNiAjiQhdaH4jgA42gpMSO1iDYlthMZu58csJUemCYe+953O9837kShuF5kodJrgMQAGUAv0UkTNP0ZhRFrTAML5LcTXLEGLNOch/JNWNMw8+TLwCIABgAo/l6xvO8hwBaAOZJjmlxkj9IHhSRzySPagG9+YeI/AJALSIiD5xz86VSKQOALMt+ikhMUtFpXIlk1xjzXW8UEdG/JpPk8EwT+/2+rr3cp4HbPo1VGwYrLIVdBRAMT8k5Y8xfAIcBOBEZB1AjuQfAmPIjIgcANHwlDMAqyQckxRgzR/KdiLxVqLVabQbAXQC7AMwB+EhyGcBPAK9hrb1hrd2GpHtaa68okiAIrjcajf++IAj+hGG4kMMfmtTr9aZzzlYqlaeDwUAGg8FJ5cH3/Vnn3GPnXFoul5eTJNFW75F8qYme5y2FYfh1SNYOU8JctVo9ViwW"
    s = s & "n8VxfDyKoufqn5qaGul2ux0A71U+Y8y5lZWVpyYIggVr7fLExERRkzU4iqIXhUJhNIqiV7q31t7udru34jg+lGXZVd/3lbNN5ds3xuzSIUmSZKzZbPb6/b6i6Ldarc3x8fGy53l7sixTlVQxGGNSnZ00TQvNZrNisiwrqvja39bW1mOSn51zl/NZuETyk4gEIlItFovfAJxut9tHPM87E8fxhso4nMRcFmX8rzFGJaKIrAL4RPJ+PnBnSabW2lktDGDRFxF9GAdJlvKkkOT+nNg6gFOdTmc2l3VRRPZ6nnctSZKZdrt9R9/Cmoi0SOqM6xRu5YjgnFvyff/R5ORkQX29Xk8RbCRJUsmy7MP09LSvLUwAOCEiKpG2oGje5Gp8AaDftj3ZqXkURfgHXnVxAW21gZYAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAFAAAABQIBgAAAI2JHQ0AAAPqSURBVHhefVTPjxRVEP6+6jerZDDsirAg29124gIKaGQCEQ0XAzHBCEblL/BgyF70rBFj/HHzYOI/4UG8SGKiMTEYgkgQdNGo2ZnpZlkXVgUcgenu98rU2ONpYyWd1+9VvXpfVX1VTNN0O8n93vseyRTAbwAmVbUEMBSR9e12+6NLly4NZmZmdjrn9oUQugAykoshhA0kB/hX7nWqejCKog9U9XOSB0II"
    s = s & "F1R1B4A/APgoijYPBoMvAQxIPuuce7csy89E5OkQwjck9wLIATCKotgc/hRCOKGqZ1T1JoAfVfU8yVskv6vrehPJP+15kt97708AOB1CuKWqFwH8SvKqqb33iWvCPAJAARwGsJ7kVgB38jyfM0dHjx6N+v2+/WbAyLa2leRaVd0DYKQkucsQLqvqKUNmzuxVVb0uIsM0TSfLsnTz8/OG3AO4AuCURUXS7vzQOLe8U1VvGMJ1ALYDWFDVrSSvA5g1paqedM49NhwODfHl5sFtAH5RVbtjoc4CuNscAthmCMvGyS0Ls/luALhJcghgUVVt1cb2dmNzneTfzb/pzeFtF0XR0MruvT9fFMWchWnIzFme5y8CCEmSvJ5l2eG6rl/udrtZlmV7VNWo1i+K4iUAEQCjGVwI4T7n3G4A99uB5cw511HVRQBVw68EwG4RuafZW4gPAJhqcmv5HQmnp6fb7XZ7PYAbCwsLlnwmSTLtnPN1XR8DkIjIWyGEcnJy8mar1SqXlpZ2TExMvOe9P0NyM4CVPM9fGxV67Hk1SZKkiKJoBsCmbre7PLaJ43j/xMTEV2VZfg1gD8l+nudWOLo4jne0Wq2DIYTTvV7vWzvsdDo8d+6c8fJIVVVrq6oadDqd1srKys4oivYPh8OLVVUdIHlHVedU1RhgeaShmJudndUkSd7+P7QmaZq+arZx"
    s = s & "HL9i+6mpqXVZltm+918OkyR5SkSOqeqn3vuuiPxlvPLeh8XFxbNmmCTJNpIbQwiW2+erqvpERK567wciso/ktRDCz865NQ7AgwCMHmucc8+EEKxTHhYR49u4iu9EUfRcCOGkqh6ylnPOHVLVj4uieMEejePYumuddcplmzSqejaEYEWat4+k8cryaD16qq7ruwB8oaorAC7UdU2SZ7Zs2TIjIkFVP7RBYjzcICJ7SVpPP2FWqmrtZAjHLMhE5EmSb3a73ffTNH0cwPEQwm0ReYNkryiKnSNiN8Oxp6rXrPwAjB5rVNXacIQQwO82UVTVHrA02Wr7ZRE5D2CpqbKYchTVKhW2s2Dn/X7/uCEa2/T7/dMAHlnljjeEG0Vkl/e+IPloMwgeAkbDYizSoB0jXg3ESPcPOGACHje/v7EAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAGAAAABgIBgAAAOB3PfgAAAVoSURBVHhefVbti13lEZ+Z5zn37DY2Jpvoutt7zt3d3CQSk1YS8ENb2EBhoxR8++JbEPzkHyAav/ihVBD8A/xcahUEQYRiNZbSpU3wgzGNL21Tm3XvvbuJxpgX39ZzzzMz8rucC4uKA4fnYeaZmWdmfjPP4dnZ2R15nh9MKW2Y2RetVuvG4XB4UUR+SkSTRHSeiGaZ+et+v3+SiHx6enpL"
    s = s & "q9X6pYjUqvpZlmU3qeplZs6gl1I6z8wz7s6RmW9j5teI6BMR+ZeIHBGRN4joYAjhBjN7UUQeVNUeEe0iIp2YmCiZ+biZDZn5zyJyb0rppLtPhRBuZuaXmPk+EaEYQvjczM4RUc/dV1T1HFZmzs2sgGN3v0xEF6ghd6/cHTpX3H0VOsz8fyK63swyd4et/zBzK6rqlyLyLjN/zMyrRPSuiGB1EbliZi+o6tMi4kRk8GFmFTND5wtmHkCHiFbc/TqIG9777h4RQRFCuAf5d/dTMcbDVVVtZ2akaKuZPbe2tnaqubzAcZ7n28wMOohmR4zxt1VVzRERUtQxMxaRu5mZEMFARF4holEEKaUrzPwWEf1bVWeQhna7PYUI+v3+VTiqquoqM7+CCIjodEoJtTiDCFQVdfqbmdWjCBq03EpEfXdHGg64+wVmPqCqbWY+GkI4amYfEtHi4uKir6+vTwyHwwNwzsyfMfOt7v4VM1/n7vuJ6H/ufsuoBg0U55E7dx+GELoppY+IqGDmOWa+QUR2Iu9EVC8vL1NZlqhP18zczFZCCNBfIaIO9Ou63iUi+5AiLorilhDCY2Z2jYj+xMxb3f1zIjoKVDDzH4mIU0pfi8jWEALSdtbdf4I0ENHPYoy3q+oH7v536DPzeVWdDiEItdvt2+fm5rwoigoNhBxjLYpiY2FhwTudzuExPMuy"
    s = s & "fHv37t1eluUzY16n0/ldt9sF7x9j3mZCDdAH/2Xma3met4jom2Y9bWbbzezLTfh/J6U00cA4gO/uA1U9hSJ/x8FIzs03gt8Y5w3hgJVl+ZsQwuMppd5gMHh0kxHUT8uyfCDG+HBK6R0UmZlvVtVnB4PBm0QUcAiG9QfCg3MUcU+e50spJUAUDnAehPwTEBRjhHza3bdkWdZV1ZebMxyR78nJyXZd17a+vg4kjJ2ha9nd/1nX9VNE9OlYqdvttuq6XmBmM7PXU0oABcbL3pQSEPXBeKpQURRLTZGvzczM7FxcXERU+EKz30wZeGVZ7gNUmw8GR1QUxYn5+flL7Xb7/kZ3QjAR3R3NcmnPnj1Xl5eXExHh02aP7ho7RR+kPM8BaQzAy1mW4eyYpph5h4iERvcbbrfb+0MIT7r7JTN7K8a4G6giohtFZMrdn+/1ehh+gOlREZlX1bNEtNRYPR5C2GtmaM4TItLCJFbVOyEHTDsxxoeGwyGKeCjLsl9vbGzg4MEY42Rd128T0cgBET2RZRlGyF+Y+Q4w3H02y7I7qqp6r9/v/xy8ubm5pSzLfo/Jg9A/VtW/Yt6LyLmmY/FyfVjXNV4yvGhjei2lhDm1vAlFJ1NKgPRpohHcAYyLdV0fB8wxTREFxvNXmIYYv1iZeRvyqarZ2DrGQ8P/pNfr3QV+p9N5BDzIyrJ8QUQO"
    s = s & "mNmxfr9/ZJQizHAROaSqeL0mQgjYX3L3X4gI3trtmyL4VYzxoKoiAtwWtC/GeFtd17C1Lca4UFUVbEGe4fZ9M/sDEV109zUzu+Du6MozZoZCrzWGmJmPqeos3u5x14vI86r6HlKJ8ZxS2oliN/KaMQrw6ONddvf3Y4x3pZReZeb9IrKLmZdWV1dxY+T5hzr+R0ncXeAZ6cFvB/bNmmMP+SYL4+bbzJOmT3CB78m/BWWI4r3n/9yPAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAGkUlEQVR4XsVX329cVxH+ZubejZ062I4bq3a2u41pkVgECFLyAAILpUjtA/wHiKdWlSoBoqpUFXjiAUiLEOWNigfEn9BIbQUItiAeojr8dpGI3KyTEJS6SRrW9WbvPWfQdznXulllAxEPHOnq/pgzc86ZmW++uQJAOp3OQoxRzCyOx+Oxmc0AQAhh1Gq1WiEEnZQB2Lt48eIe9QF4u92eBcDrjnpNm5ybdbvd+Rjjb8zsXnffyvP8FwAep1BVX3L3k2a21pSJCNz9eQAvdLvdA4PBYKSqT4nIM+4+Va9h8xFVPebunhVFYVmWHTOz2aIogogcMbPldJIj7t7Nsmy5KIooIkuquswNhBAW0hx6gOMw9biBEG7Rm2qTc7OZmZmyKIo/hBCW"
    s = s & "ROQ8gAshhL8loxdE5M8hhKGIvAXgqrtfTbIbvJuZp/fL1KNR2mjoTbP5T4Yu29vbK8yMbj8E4G0R2QTwSjK6mQy+CWAYY/yeqr4QQnVqxh8nTpwoBoMBRISbfoXeAW7Ru61NeroKgYjMishXVHUuhHDJ3V9W1SdpJcbYAvB5VT1aluVNM3t+MBhcT5urxpUrV6oV3f3TZvZlbripN8XmF0RktcqJprH/x8jcfc/dfxBj3A+Bu4+5GRHpu/ulGOMRERkSjp1OZ5GQrWG4vLxcBV1Efh1jfHFSrw7rpE13/3cIZmdn86IoTgJYAnA+xfyx5I23AXwGwAMA3lLVp0XkySzL6ObvAjh15syZnNB394dE5LGk39S7nc11oqtKwtFolJnZx82sVZblPBcys4cSxO4H8FHCK8m2RORwSrT3sY7kec48KQGsUC/BcFKvabPt7h/KsmylCcOzhCEXB7ATY6yhtgPg9yGEY0nWhOG7XPjcuXMVHAFco17ywKRe0+Y1EWFYDzAEsrKyctDMnjOzQ+5eQ62KK2Od3D43KUuDVfGgu78H4KX64zQ9fmcpZtjLsqwAIKurq0tmRhcdojDP8/u2trZ4Oqytrc0XRfEPcgNlqrpSw7Db7S64+xUzy0MIhYgsN2UxRuodCCHcVNX7JuFbjxqGOeMqIlVOJIIRPvNbLbsTTFnSaz2ihQl2"
    s = s & "h/lEUXVlqvqeu38zhHAPoZXn+W6tzGd3/3qM8SAAziNzLqbCw9s3allTL3ny++5+zzT41purieS/Gp1O5xlVfTblx3e2t7fJiM1RUTNDV5blz0Vk3t2Z2G8QvvQk4bu9vX2KCGIS01XS7XZnyOe8J9c0R7a+vs7vVJhPMDzMZ35ryPT48eN8J7/k7v6RBMsPs8ao6mFeACoWrQeNOvn8Di4gxjl4vzHBhmWqhIETNjY2Iu+9Xu/GcDi8EGNcEJGLAC6RKVP9uJzsVTHMUifzlKpWOSAiL05uqN/vV5uIMf6whluMsdp0r9erDLXb7XUz+6yI+O7u7usi8rCqtlT1ZgjhkwDu5bzEmlUaVRtgEpnZtxLU2Bv8GMDNutVqeia1YPsJxDmnT59m9ruqPmpmVX6UZcn8+GWv12ttbm6OO53Op8iUlIVQ9QGvsZWoSnFaoHD3GXcv2aCk3U2DUZ24lPvZs2eLZIN8UO+3CkljWHI/R7UwgEpvaiWcrFp07WAwYIGqV2Hyzs/Oztp4PC6Tmx9Ni75qZr8FwEJEZv2YiJDU2De8DuB3qRWMkqrdq6q61IRMmvwjACdV9f0xRtbwhycq4Ruqyqq3BeBlAF9MG/hpamTWYozX5+bmegxFypnWcDh8M0EUt2PD8wkujBeLzlG+hxDmYoz7DQyrnYjcz0TjKUXkaINFj7p7m4cK"
    s = s & "IRwajUYL7XabscdoNGLfscJOrErC1JTWbDjZQBJCfwkh7IrIu3me78eWvwtlWf4xhMDawGLzToNF3xGRP6Vm9sbi4uK1jY2NKua9Xi8Mh8PL7s4ihbtpSnfZwNaJxec8z38GgPDdb1gTXCsWBfBX0vvOzs7nOp3OJ1QVCaLH6xy4m6Z0ZGZcgNTLdpzV8at0JWtCq9U6NcGiX0vQvsBwmNkTREJZlt8mROuD/K9Naes/sSgAtmyTg1Dmd7mbpnS3LMv9km1mZMfnQghMpmksStnVGCP/Gf7OEMQYf5WgzHzyGoavJRgyCfsi8qUEw58AWBeRB9z9epZljyQ3V6x3m5Pd9dDUgHxQVR8E8AEAqyLyIC8+81uS9fjjPLFCxX6JKSdHU6acl+beEnY2JDwJ/w2IT7p4zGYxWWPxGKX3vTS3Ocp+vz/t1LfI+v1+xZST41+OarOyDFrpbAAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAwAAAAMAgGAAAAVwL5hwAAC0dJREFUeF7dWW+MXUUVP2fmvve2fa/Fyh/Bdt9Ks0ZYQ0SKuGDgEaOG+AE1oWhMkMREjSbGRExAo6Kk/iHED/rRT6iJHyiGxA/EiGlYSeozsVAlPiRswd2lkJYutOxuu/vuzDnmNzvzet/du2VZUIIn2b3vzZ135szMOWfO7zdEb3Nh"
    s = s & "2D86Onq9tfZG770wsyGiU8z8iKreUpwfMz+oqh8novNUVay1RlX/pKo7jTGXe++9tdaKyL9nZ2d/QxT0a3qOjY29R1VvK7S9Hp1PMfNRZv4YxlZV2EkZ/jHzJ621d6kqGWPIObfAzCestfegLfYhETmiqvuyLNsmIpRlGfX7fby+zlp7E/paa9HvEBEVJ4DBPDO/zxizWZ1/UNWDtVrtHuccbA52pQksOOdyEclVtUZEx4jojPce38MMeFXO4J33fkRVc+dcjZmXVPWV+Pu+c65ORPNVnqmq/TiGnFW5YZ2vYKw4jlPVYHv4JyKNLMtqMB474L1voYMxBm3FHUD/FtpFJPTN8xwGN6y1aLPGGOOca6wzAbx/TZ1YGCLaEvsmm7bAPoyDZ3kH5kVkhoicSDASvraItuIE0Kaqz4rICvpiksyM1X4Vu0BEfVWtM/PJdXLD6agzxAWMqNJJRND1YrQJnoEJvYh2VYVNXlVt8Az8Gxsbu0xV3y8ighUUkSUietIYM8nMYQtUlUWkS0RXGGOaqS8z/3N5eXmuVqs1jDGh79LSkpufn18oTCIE8/j4+IX9fv+Gc+ms1WqIlyf7/f4Oa+2uNI73/vl6vY6JXYG2oSAWkc9lWXY3BoRbqOqLzPwNY8wDaQfQTkS3qurPjTGX4AsC1jm379ixY9+D3efIyCGI+/3+B4wxyGSh"
    s = s & "a5VO7Ipz7i5r7YettZ9J4xDRQ977v2ZZ9tOUVIKO+AXuAIELQDtcBLOE4Bk+ow3vin2ZOcdO7tmzB9uMlU5/VZJ0wgXOpdMRUUggqhrGw3fmgZ3p3WoufTtLyEIxGCEIQDQhi8C/B6uJj9HvGjGlhr4x7eqhQ4ewE68lSedqAK6vE3Yh00AwHroj+yBpQLDbQf4/glhVP8HM30QKx9mAI9sYs09Vf4YTN62WtfarIvJdIkLp4Ky1mff+R41G4zpjzKe8931rbb3ZbP55fn7+0zHGoCAF8XuJCDoHabSsE+N7739srb0SFYIxBr6P/P+w9/6wtfY7xTSaXOh8a+2Y9z5kBu99Q1VxYI2VDrIWEe02xlyMiUUXOJ+ItjPzDgQ5ailVfcc6vrR1IzqJCLouQd+CTch8M8w8Fs+PMESYgDFmJR7x6dBYRMTHtmIpgWyFAw5ZIPQ1xiBzhd/jIBMRxAay2BphZl9RSqzRicymqmdi36ATpQ3aY9twKaGq22q1Wg1HOHJ7nucXE9FIPLYHLiQiI0R0McoO730tFnMoO3agDYEWz4Z3xvhKWQ5Bi5RbryglNqQzz3PsSjONk1YnFXO/996jnAgnHDO/SkSHvfc/KC4jMx9m5jucc9uRx51zcJdHmfkpnNIop5nZqupzsWSGT0NCyaqqT4sIdKYSe8M6mbmHEsd7j0ohxdVq"
    s = s & "Fmq327cw860i4o0xMOB0q9X6cq/XCwMnmZiYqC8uLv6SmbemviLy4Nzc3ANlfxkdHf2CtfZ29IuTglt+dmZmZnmzOqsk7AARXWWt3RvjAUFMJ0+evKPT6ZxaXFwMk2y1WvrMM89sy7Ls9lgChFICxR0R/W5ycrLe7XbzycnJWrfb7TPzZcaYjyaM4b13eZ43O52Oe706O50OTU1NYde00+kMHb7JhRaRAhMeQGWZZZlMTU3BBVbDnUjb7TZcDHhgB4IYPk9Ei6hzGo0GvrtGI1TSnohOv1k6p6amBos/NTW1mtejhNmo6lbkb1SZeDLz+SKSDB8I2vCu2JeItqKuW1lZwWSy+ETQvh6d7yrpRLoe6Ox0OljocHqXJbkQgusADgiAEqzqmTNn1pQGaGs2mw+LCDJP6Kuq/8KKd7tdoDXqdrshcNG+EZ15nq80Go37RQQlOnYOOh8v6izuQFnWrPJmJAbspc45n2WZ9d4/Nzc39+uN6BobGwM8/RLqr0QUeO+R2S41xkxU6ExEQZC0A1Ul8JCvld2u4ILIMl83xlyNoEaAi8jfIqjHbhb1FD8HQ7z3OJ1/gTMFyQNPEblbVa81xtxU0olFqZxAiPCNrFjJoOAtRPQyCAARQdpFXLwc22HwegsRBChOVY8750JiiEQBEsMrFTrXSEpJmBVWq/i3YVFVwMkiEK8E9XH1"
    s = s & "hsaJySIA+AKQh2eENmZuxndIFusGMVYRAbQpAYjfIKhfM87Kykp/ZGTkhKomFIaJnFbVF4qgXlXn1p1AZMx2g5mLbFu+e/fuv8Rz4FwS3GNpaem2ZrOJMhz+G0B9/FFyn+C37XYb9cwHS6D+sDHmKpQIcCfEAfgnVb1aVQ8kUE9Ex6POIVdPQfxFay2AeSqnV44cOfLu6MtDQVMlYCDm5yu5rKFgh1HW2j8WQT2wyMzMzCNlve12G5jgerQjkL33jxHRDZVBHME8TtnAzIGrSau0QalKx2uSAkBQIgmi3sCDFWIDbozVhi2BYIjPOp7nioEUYGVWoZxeB1VkSaoyWHFSQQ+4pSLOTm1VhsUFTNkRP0xjD9lUCeqRVUoKirLRdFvsl2IiTaAI6pOLpj4hmaC8Abpj5pGI/JCF1iSBSlAP7ifP8wNg24qWt1qtpeXl5S3AAakdAVcukSHxhN2Cz0iV9XodhjWcc9cXgzjLMvj2Sr/fB2+a0B/KkssBlFJiYWawck+prupMknZgCNSr6vNZFhiMXxXZ6YWFhduJaJ8xZhSVayR07yWie1FwIWulp6qC2bsThxH65Xk+Z4z5dgT1qz7LjOD8moj8xFo7pHN2dhZ6h6Tdbt8ZdTpmPstOq64F9XHrkPYGg4GjQd8I4INDY6urfDi6AH4f+sXcjkOpTBQ0iahKpxkfH69N"
    s = s & "T0+78fHxbHp6GgkGbhVsSux0cIUCqAd7jCp0AOpRHsQ/0BtwgwC20zNSi2skAfBi/0QUlHTC96t0ys6dOzGej0/U8gHUp/74nFyoCtRviXcGxe2G/5VB/fZ1dmD7GyAKtmFdjx49GorB9AQwhDtG1m7Vrhhw1zLzRwp3ZK9aax/13t9cNM5aC/B/I3igVPqKyMHZ2dmDJRJL2u02yK7rijqZ+TFVvbWok5nBgOPAqtI5JLt27epkWXajcy5cA+Bl2oGdRHRNvMdCPX/CGPN3Zr6mSGyp6mMicqW19oICO4aLEdq7dy/v379/8AR7p6oDnSAKms3m/b1e74dFqyJRcCeIAuiMBMDT7Xb7+8aYjog4YwzYuifm5ua+RURn8WUBDwyBehE5BWONMXtLzNxDzPx5Y8x5+HHkgADq9x8/fjzsZnoS0Z7NEAVYWGb+h6p+qEQKIFmYiYmJrNfrCYD+YAIoHYoAnIheIqJltJUu+UCJvOR9uK8qgvoq2RRRAMIMl3lEtBBtShjjFOKh1+sh6EE4nJ0AeNAsywBEAOxxQ3JhZOZQgwyCODJzFwKAg+6LOwAAXiUB1Ced3vt1iQJjDIiCrKATCwQKJ/w+Xt2GXS9LqkYf997vL4DqE8yMy7z9pUu+Z1X1tyJyQepLRLgTposuuijMND03CuqriAIRmcZBJSKIi3Tx+EQ0fqiU"
    s = s & "+W9kof+ppCx0c5Zl4aY+krtgoL+SZdl9xR3w3r+AO4NardYC8Ih1+n1EdBCMWYl02ixRAFmv6l2DrwfMnHMO9UsC1bipX0ZbAeyjIlhm5mPOOTDKqW/xOrUob4QoSJN4TUnMHKo9FHGo4MIz1u6YYPiL7ah9Bn1iQfWWXhS+pYO/GfIf9Cr7rjIbP3cAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAABAAAAAQAIBgAAAFxyqGYAAANiSURBVHhe7d2xjeQwEADB+w9E+cfFRO7tP0eGoMHedJW9AEVq1Q6N+foCAAAAAAAAALb4c7eR67q+737zxDnnv2ew3jM/z3Oa9/fM9Pfw99njAr+ZAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAECYAAAAAADAcmYDDs8+3G76PK33jFsACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMAAAAAAFjObMDh2YDT602b3p/1nnELAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAGECAAAAAADLfdxswGnTs+Wm"
    s = s & "2d8z55zbb+Q3cwsAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAYQIAAAAAAMutnnv2ibbP6ps2fZ7T673NLQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQAAAAAALHc7G3DbLDTetf3/sm1/bgEgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAgTAAAAAAAYLmPmw04PXtter1p0/vbvt60t8/TLQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQAAAAAALGc24HV9v/mOzzm3Z/wm+3vm5/vbdp5uASBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMACBMAAAAAABgudu5ddOz0LavB5/ELQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCE"
    s = s & "CQCE/QM7z7sM1h6F6QAAAABJRU5ErkJggg=="
    QR4Marks_Ico_qr_V20 = s
End Function

Private Function QR4Marks_Ico_mark_V20() As String
    Dim s As String
    s = s & "AAABAAYAEBAAAAAAIABoAgAAZgAAABQUAAAAACAA6AIAAM4CAAAYGAAAAAAgALsDAAC2BQAAICAAAAAAIABkBQAAcQkAADAwAAAAACAA5gcAANUOAAAAAAAAAAAgAIIHAAC7FgAAiVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACL0lEQVR4XoVTz4tSURT+7g/j6XuCMCgM6HsEMhAYTNkuyEXE5NSuTSAhuHIX/S/tZxNCEG2CnGQ2/gnNIjBczHs+mUWL8Jn61Hfvi3tFc0zqg8td3HO+c79zvkOwHwQArVQq6ka3240BSADq/i/oPyLY7puusAUVIAAkHMd5DOAeABLH8SUh5MJ13RDYxGhsE6jKMp/PP6KUvmWM3WVsVVAIoc53KeVr3/fPt0nWBDrZtu2HAC4YY8Z8PhdBEGjN6XSaGIbBpJRSCHHq+/6XNYki0CTFYvHWfD6/5JwfTafTZTabTdRqNXDO0Wq1MBwOI9M0uRBimEwm7/R6vV9rCVq34zhPKaVtVTmTybB2uw3LshBFkZZRrVZxfX0dGYbBoyh6ORgM3gPgtFwu665LKcuMsXg0GsX1el0nHx8fo1QqYblcotlsIggCqBgAD1ROpVL5MzJCyGZ8iURCNy4MQ30UgZISxysbbMcq/VqCbdvPGWOfwjAUuVyOdTodLBYLnXxw"
    s = s & "cICTkxNcXV1FqVRKSXjled47JWHTxMPDwyTn/Bvn3JlMJpFt27zRaOjKZ2dn6Pf7wrIsJoT4QQg5cl13tO0D/YtCofCEUnpOKaWz2Swaj8f6y6ofqrKUys144brux+0xrrGexikAZaTblK7aohKFEH4cx288z/uwz0g3SLLZrGWa5jMhxH1KqbLyVwCfPc/7uWvlffhrYXZ25QZ2l2kNPR01Z4Vut6tXYt86/wY0V+vvRM/oEQAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAUAAAAFAgGAAAAjYkdDQAAAq9JREFUeF6VVE1rE1EUPfe92kmCYLGUhjLzMllorbgK2E3BTVai4FbcqqDQvyB0132XFboobrqTbkQLupFQSqEu+rGKMR+LKhQFA5M0ybtyp5lhHKKkd/Med86cdz/OvcD4RuNDR5sQTADQic9yF9+lydUY0YzEjHpJohgUCoUMgCfM/BDADYmKiL4CeNdut9+cnZ39HkY/SD6eJpRXreu6d7XWG0R0R8BEFzBmjs4qgOf1ev1TmjRJGJIZY0oAPhLRNQB94et0OiEuk8kIowVwhZm7RHQ/TRoRykmu6zpKqS9EdFPIer3exPn5OYrFIpRSqNVq4ek4jjw0Ya09JaLbjUbj1zBtjgordbNa68dKqZhsamoKm5ub2Nvbw+7uLra2tjA3N4du"
    s = s & "tyud7mut8wCeSTVSariQhjFm2/d96/t+b3p6mnd2dlhsfX2d19bWwvv+/j7n83kuFAp9wXqe93kYXdz1OG3P846KxSLPzs4OFhcXYzLHcXhycpJXV1dDX7lc5pmZGStYY0xrqIiwf2ktxU2SWol1u924u51OJ/RprWOfkAwGg/g/qUWUv+jpGzPfymQytlqtqkqlguXlZbTbbQRBgJWVFZycnODw8BC5XM4ys2LmZqvVCobTc6Gr4TjB87yXvu9LfXpSp1KpxJVKJUxT7ODggJeWlqQkIUawxphXSY6kbDA/P381CIIjIvKki9JNEfXCwkKY5vHxMfr9PrLZ7MBaK438qbVeqNVqPyLZJIUdjpzruveUUh+IyAHQk7SCICCZklwux0QUClsIrLWPms3mdnJa0qMXkhpjygA2lFJm1OhZa79ba1+0Wq23/xu9yKJIryulngJ4AKA4XA4NZn5PRK/r9frpqOXwL/tLTqIz13WzKXByT45l0YJNkke+Sy/YtIXLY5ww/gCpRCzG/CPAIwAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAYAAAAGAgGAAAA4Hc9+AAAA4JJREFUeF7FVUFLK1cU/s69M20UcVUoPpNoLQ/avpS30v4CtZta3CnC21lxXZDiTnDXdcGd8KTQ56Lbboq6k0o3LRYaeAhDTLJoJVVr"
    s = s & "EGfmnvJdZ0IS8qSvpfSDMJfMvd855zvfPQP8x5DX4DdAZ78Cnd+/AhMIHmDguweTfOglM3Y5eblcnjLGFFXVWGvrZ2dnL7MqiJ693XhVAAsgLRaLQ9baNVV9BuCJiLzBw6qaiMivAL4B8FUURX8A92f6qx0UwG8slUok/Npa+9Q5R1KezSsyIgJjDJxzL+M4ftZoNI4HBekP4EudmJh4X1UPjTFvp2kai4i11oqq+v0iommaqqqm1tpQVf8EMBdFEYP0yNUdgGspFotvisiP1toPSG6MIQEuLy9hrSU5kiTB6OhoXkFijAlUteGc+/D8/LyVyeRL7nYIpaG2n5HcOefJSUasrq5ibm4OQRDg8PAQe3t7uLu7QxiGJOfeRwA2AHyR8fqDeQWdZ7lc/klEnrB+lpumKXZ3dzE7O9vTv5OTEywvL/sg1lr2hhI24zh+3Gw22xm3Uq88kJZKpXdU9T1qba01lGVlZcWTn56eYmFhwVdxfHyMmZkZrK+v4+rqigFMZoJH1tpKxum5uwNQ0xL1zN1Czefn5+kUbG5uemmY+cbGBlgZ3w0PD/s1nUdXichkV9KdAB68RLkOzIgNpebE7e2tDxiGoV8TedO7QFl7nJkT+o4nSVKn9VgZs4njGAcHB94tW1tbqFQqmJycxPb2tic/OjrCzc2NXzMepRWR824X9TfZlkqlX4wx"
    s = s & "j9nkbCxgf38f09PTPU2uVqtYXFz0PQiC4P4WOvd7u91+9+Li4jpvcm5TbuCann4uItscByyDLllaWsLa2ppvdm7TnZ0dtFotFAoFElN/nn+RkXuubpt21lNTU6NJkvwsImXn7i8Rm3h9fY2hoSHfl3a7jZGREd+PNE1JTo1azrlKrVZrZtn7sTJwVIyPj38UBMH3AEayCxcYY4Ru8ta7n0GaJRBmQ+6TKIq+659HHddkIIOt1+s/qOrHqhoFQUACyWcPTcA1/8vm0G+q+ukg8kEV5PATdWxs7K0wDD8HsER/U57MznzUAXwbx/GXjUaj9jrjOkdnKvK7AKBijJmgs4wxtUKhcFqtVukWb9FB34K/A6bsTf4K8N0//mR2gyT9H332y2v1v+IvbACyNiCOdcQAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAIAAAACAIBgAAAHN6evQAAAUrSURBVHhe7VdNSFxXFP7uvTNaUhJbYxQd5z06aZVqoIsQ2uhKSCktGIqFqpCEgq5cVEuF0o3QbSldNFm1gpuACcGfgru2aVOIi1KXDbaIM86bUTsw/lv/3ru3nJt35flmHG2zbA8MMvfOPec73/kV+K8LewYCwm/VM+g6tZDRCABR5AX37+jvqeW0DNDvSLEX0Mwty6qg7xcuXNiamZk5CNwRQAmczMppANBv"
    s = s & "NL2JRKLadd13AbwFoJls+0bXAMwyxr5jjE2kUqkF/5xAE5Bj5SQARkHEtu1PlFIfcs6rSZtSR0PO2FNVUsoNAN9sb29/ls/nN/1wBZk7IqUAaOOWZdUyxh5wzlullGTYBfQ789F4nmJSijEWEUIQkCdSyvcdx/mtFIjjAJBxZdt2jVLqe855s+d5B6TcN6zFeB1ig3C4QoioUmpJKXUtnU4/8XOoIBzFMlZ7dvny5YiUciJgPGqMk4ecc7iui4ODAw2EznxhjLGolNJljNUqpaZs237B3IWToRgAne25XG5QCPGG7zkZ10KG19fXsbW1hYqKClRWVmJ3dxerq6v6zrBCJSmlPBBCvCSl/NxPxgJ7YUQ642tra6ui0egfjLEKn1790Bi/fv06bt26haamJn02NzeHe/fuYXR0FGfOnNEg/HeUG7ocOeeXUqnU7+FQUEyDQjy60Wi0g3P+ItHoN5dD40NDQxgYGDjyqLq6Gi0tLbh69Sr6+/s1iADlZJzY+ADAp2EAYUpMbb0TbCIU342NDbS3tx8aX1tbw/DwMO7cuYOlpSVtr7u7G729vfoukBPcZ+NNH9SRkgyGwDQcEY/HZznnLyuliD5ONG9ubmJychKtra063p2dnZientZ0NzY2Ynx8HPF4HPPz82hra9OM+UKlyag/eJ6XWFxczPvJrJ0tSArLss4xxs4H"
    s = s & "Mlpnek1NDRoaGrRBMvb48WPEYjH9mZ2dxcjIiDZKIBKJBPb29g5BEAOMsXNlZWVV4WooACClLCgVUkDKjVeU9Sbj6Y7opjOTqHQX7pQk1KdOLMOLFy9uKKXWDX2kqKysDLlcDslkkgCio6ND057JZLC8vIyqqircvHlT31E+LCwsoLy8XH8n8Utzi3O+avQelnUAER3yR48eUebTYNHt1SjY39/H3bt3tXd1dXWYmJjA4OAg+vr6MDU1hebmZn13//595PN5RCKHBWaMpZLJZC7YSbXuECX0yo3H4x8JIb4MlyE1n9u3b6OrqyvMpJaHDx/q/hCoABKXytDzvK8cx+n3y5qcLApAD6BYLFYvhKCm8ZwZOqa57OzsoKenBzdu3NDJRl47joOxsTENzrTlQA54jDEqxSvpdHomPJiKDSNqRl48Hv9CCPFxsBWbNkut+OzZs7BtW3ubTqexsrKiW3OgCwa9H3cc571iU7EYAD2MGhsbn9/Z2fmVc94QDAUJGfU8T5caeUoJRzH3x7VhlzwXSqkVz/Ney2azi/7FkYlYahxL27ZfBfADTbXwUDIl55fXkbKjcUxxB/CX53lvZzKZn48bx6UWEh0Ky7KaAHxLndEsJBTTIglMJSvJa845db6c53md2Wz2p1ILSakNlnq2oGVCSvm6lPJrAPtCiEgAwOFmRGf+HRl/EIlE"
    s = s & "rvjGiYl/tZIFe4WOW319/SXOeTeAawBeAWAWDdr9kgB+lFKOZjKZX/zHmsWiNXtMGR4nBWt5XV3dedPbGWNryWTyz8BjvdKdZi3/p2L++Tgud4juUmEtkFJJeJIUbMUnPfhfisnfW0pHsyR7k78AAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAMAAAADAIBgAAAFcC+YcAAAetSURBVHhe7VlbaBRXGP7Pmd2NGmuqPhRCZtdUG5NYEKqitrRBKQYvpdY+KCVFrQ+l+CQiSqkg+FBpwfpS9KGCKH2oTwpGo/VCsF5asFAKXmKMurNBqAiiRpPNzDnl+3vOdk1mZnejlrbkg0lmd86Z8/33/5wlGsUoRvGfhngB7CURv1e0tLTw6zs7O+0yioi0uf5VAOlEBYww1qlgfCSe1QJW24FdIZ1Ov6q1nkFEU4UQNfheaz0gpbwaBEF3Lpe7QlQYj/kALDMiPIsA0CATr6ure91xnJVa66VE1CylrApjo5SC+1wTQvyolDroed5PZlzhXZVipALwgrW1tQ2JRGILEX0E0lpraBscIJg29yQEL4M/Du5xmWdHtNZfZrPZ8+Y5G6wSISoVgIMTJs9kMp9prXdIKScopUDIF0IUAjiChA1guIwjpRSQUin1ted5nxvB8Y6yXaoSAQrkXdf9znGcdUXEYZFK3mUBSwkp"
    s = s & "pVRKnenr63v/3r17D4nKF6LcRTEOmgnS6fQ+KeVqpZRvMkm574jDoJQyqbU+l0wml3R3d0OIstzJZoFSYJ93XXev4zggP2jS5vMgDyShECHEWwMDA8emTZuWMgor+f5yBAB533XdTx3H+cT3fZBPxkmMIHUchxKJBF+4N4Ech0QQBIOJROLNfD7/TVE8xKKUhBBQp9PpKUT0OxGNidMMSEopaWBggJ48eUK+Dy8j/m7s2LE0ZgymE9JpFCkEeSCESCilWj3PO2HctFBnhqJU9eSMQ0TbpJTVxu9DhYaW8/k89fX1oZjRvHnzaPr06SxUNpulixcv0vXr19ki48aNoyAI5WQTBbCDiE6WSqtxFuB0lslkGrXWvxX5/LA5IP/o0SOaOHEibdmyhZYvX873xYBFTp8+Tdu3b6dr167RpEmTChYKQSCldHzf/yCXyx0ya/9lziGIiwF+FgRBm5QSQQVLRJJvbm6mI0eO0Nq1a5k8rFF8wYWWLl1KR48epWXLltH9+/dZ8AhwvRBCrDPPI4tbnAXYnK7r/iqlnKm1hs2fWhHuAT+HS5w4cYKmTJlCg4OD7CZhQYtnyWSSrdHa2sqWwNyQmAB5oZR6WFVVNbW7u/uuUd4wQaIswMHrum69EGKGKfvD1IXghM9v3bq1QB4EQf7gwYO0evVqWrVqFe3Zs4cDG88gBKyxc+fO"
    s = s & "4pZiKFChleM4L+Xz+bnmYai54gTAAk1SSgT6sIgDSZDKZDK0YsUK1iIEQnBu3LiR1qxZwy518uRJ2rBhAwvy4MEDdhuMmT17Ngc6YgfzhgICmH5qJp7ZvUVZMWAHa61fw4RCV1YELPr48WOaP38+VVdXsyuB3KFDh2j37t1UW1tLNTU1NGHCBM5KHR0dtGvXLp6HsbDqwoUL2SJhAtgGUAjBHDo7O0PjoFQhezkqyrAANNnQ0MBkbOd5+PBhdhFYBM9xwVII7OPHjxfiAPORZiG0nRuBp9NZBVmIlR/1Vgtoz7bIADJPmEYBaB6C2QCPGjcEsRxiLSCEeBKZ57RmAihSxs34/4IFC9ivbSYC2aqqKvb/uXPn8j2ExHzMhYVKtBmRHIBQAewmPAiC6xgERwwJMnaV8+fPF9wC2m1ra6PFixeT53mFOtDb20uNjY20adMmJm57ozNnzkS6kHUrrXWXCeLQlB9lAW5WhBBdZhs4bBzIQoCuri6usDYDIaD3799Pmzdvpvr6enJdl4sbghv30Disc/PmTTp79iyNHz8+tDcqUtplE8ShzhBVyPj7WbNmJe7evXtFCDHVpLWnBAHp/v5+TqUoZMg48HMQBEAWn+E2NgYwB9fKlSvp1KlTPCekL4I/ohbkU6nUtBs3bnhRm5woC+AFzqVLlwa11h3Gg4a1kMVWWL9+fcH3"
    s = s & "bebBvFQqxa5kBQP5bdu2FQSOaOqUlBLV+Oc48pExYMBRKaX83tSBUGFBACmyvb2de5xz586xX0PrNkNBCFgFrQM0j3qAORHkLeAFB8yHyGRTaj/AO7F0Ot0hpWw17XRoCw7SaCtAes6cOZyNmpqaCu00AvbChQucjVDgYsgr0wfd1lo353K5/mKFDkVZAtTV1c1xHOeiiYPIDTzII3tAELiN7TbharhHgMMSJTTP++MgCNZ6nrcvrpXmRBOV54tgrYAjlM3Y9gkhYreUNlCHVlhzihG3pI/eKwiCY57nLSm1GytXAHsigZ7mtJTyHbOpjxViBMBW0tFae4lEYnZPT49toWPPiEr1QgBUhpeoVCr1Ho4+YGIiwub+eQGaZ/K+77/b09Pzhz1AK7VAOS5kwVvMyZMnv1RdXd3uOM7bwd/OPNKTZlYM3EYpdSsIgkW9vb2o/mWflZZjAQssJnFyJoRYpJT6FlrDZfYLfB5aSmNmDMbyUaTx+XYhxPxKyZcbA2GZi4mm02mcRn8hpZyHz2ZrqJCthrZPCGjTHhQOeJVS6HO+ymaze80iFZ2LjlQAO4+PGo0gHxLRx9g4SSkj9xBGSHSXSMk/+L5/4M6dO49HejL9LAJYPOWr9fX1ryil3tBaz8IPHESFDRGK0VUiuiyl/OXWrVu3i8xatr+/SIBEJfGE5IGKXkkS+UcA"
    s = s & "Qk5LSwvI2d/BIFzxd5UIOopRjOL/jj8BquqengT73OsAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAABAAAAAQAIBgAAAFxyqGYAAAdJSURBVHhe7d1tctvGEgVQJeV1yPtflr0Rp1gKS5RMkACIGfTHOb/fk0hM34sGzYre3gAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAKCPf/q81X7e39//HPWuf//+bVYKcqjJHRnyvZRDXgogmQiBf0Yh5KEAgssQ+GcUQlwKIKAKoV+iDGJRAEFUDr0yiEsBnKhj6JVBLArgBIK/zCPCXApgIsFfTxHMoQAmEPz9FMFYCmAgwT+OIhhDAQwg+OMogmMpgAMJ/jyK4Bj/HvNjEP65XO9j2ABeZBDPZxvYzwbwAuGPwTnsZwPYwcDFZRvYxgawkfDH5ny2UQAbGK4cnNN6HgFWMFB5eSR4zAbwhPDn5vwUwG6GpwbnuMwGsMDQ1OI871MAdxiWmpzr3xTAN4akNuf7lQK4YTh6cM6fFMD/DEUvzvuDAnh7MwxNKQEFYAia614CrTeA7ofPh85z0LYAOh86f+s6Dy0LoOth81jHuWhXAB0PmfW6zUerAuh2uOzTaU5aFQDwVZsC6NTqvK7LvLQogC6HybE6zE35AuhwiIxTfX7KFwCwrHQBVG9v"
    s = s & "5qg8R2ULoPKhMV/VeSpbAMBzJQugaltzropzVa4AKh4ScVSbr3IFAKxXqgCqtTMxVZqzUgUAbFOmACq1MvFVmbcf8S81R/j169fmH/Pz58/N/x9yKfHXgau08ZH2BP4ZhfC37H992AZQyIjQ37r9+cqghvQbQPe7/+jQr9G9DDJvATaApCIE/+r6WroXQUapN4COd/9IwV/SsQiybgFl/hmwgwzhv8jyOnnLuwF0uvtnDlSnbSDjFmADCC5z+G0D8SmAwLKH//uHhMST8kPA6ut/leDfU/2RINtjgA0gmMrh90gQjwIIpHr4PRLEk64Aqq7/XcJfvQSyzWe6AgCOowAC6Hb3r74FZJKqALKtV2t0DX/lEsg0p6kKoJru4a9cAlkoAGhMAZzE3f8r1+Mcab4JmOm56pkzh33NN/Giv74sMnwr0H8QpIE1ob91+78/swwYzwYw2cxAbQ3+I1lf95lsAJziyOBfXX/mzCJgvBQfAlZ5/p8RnhHhX3o8GGXGdZohw9ymKADWGR3+79sA+SmAImaFXwnUogAmGbnWzg7/jBIYeb34pACSOyv8M0qA8RRAYmeHXwnkpwAmsM7u47qNF74AMvxTyhmi3P1tAY9Fn9/wBQCMowASinb3twXkpQAG8xz7GtdvLAUAjSmAZKKu/x4DclIA0JgCgMYUADSmAKAxBQCNKQBoTAFA"
    s = s & "YwoAGlMAyUT/amz018dXCgAaUwCDRf/qbnSu31gKIKGoa3bU18UyBQCNhS+ADH9f7QzR7rbRXk8U0ec3fAFU4Dl2H9dtPAWQWJS7bpTXwXYKILmzw3f27+c1CmCSkevsWSEc+XtHXi8+KYAiRobxntm/jzEUQCGzQjnr9zBeigKI/k8pa81Ya0eHc/TPv5hxnWbIMLc/ZlwI5rqG9MggzQg+8/0z/1fuE/1vrG0xO0yvFEGm1xqNDYAQbkO8pgxmh57zpNkALmwBta0ppywy3P0vUnwIWFGlYT+C63EOBQCNKYATuet9cB3Ok6oAsjxXbdF9+Cu+/0xzmqoAqqoYgjW6vu9IFAA0lq4AMq1XW3S7G1Z9v9nmM10BVFY1FN91eZ8ZKIBgqoej+vvLJtU3AW9V+lbgkkpfye0Q/Gzr/4UNILAqoanyPipSAMFlD0/2119d2keAiw6PAbcyPRJ0C37G9d8jQDJZQpXldfKWewPouAVcRdwGugY/693/wn8SLKlr2CIUQdfgV5D6M4Crbp8FLJlZBkL/IfPd3wZQzG0oR5SB0NdTYgPo/FnAWnsKQeAfy373twE0IszcU+aLQBXamDyqzFuZAgC2K1UAVVqZ2CrNWakCALYpVwCV2pl4qs1XuQK4qHZIxFBxrkoWALBO2QKo2Nacp+o8lS0AjwIcpWr4L0oXAPBY+QKo"
    s = s & "3N6MV31+yheARwH2qh7+Vo8AHQ6T43SZlxYbAHBfqwLo0uq8ptOctCoAnwfwTKfwt/oM4Fa3Q2adjnPRbgO46njYLOs6D20LwOMAbga+Cdi2+fnQ9c5/1XoDcAforXv4234IeI9h6MV5f7AB3DAUPTjnTwrgG8NRm/P9SgHcYUhqcq5/UwALDEstzvM+BfCAoanBOS5TAE8Yntyc32Nl/jrwDO/v739m/B5eJ/jr2AA2MFQ5OKf1FMBGhis257ONR4AXeCSIQ/D3sQG8wNDF4Bz2swEcxDYwn+C/zgZwEMM4l+t9DBvAALaBcQT/WApgIEVwHMEfQwFMoAj2E/yxFMBEimA9wZ9DAZxAESwT/LkUwIkUwSfBP4cCCKJjGQj9+RRAQJXLQOhjUQDBVSgDoY9LASSToRAEPg8FkFyEQhD4vBRAYUeWg5ADAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABF/AczU5HFYb293QAAAABJRU5ErkJggg=="
    QR4Marks_Ico_mark_V20 = s
End Function

Private Function QR4Marks_Ico_barcode_V20() As String
    Dim s As String
    s = s & "AAABAAYAEBAAAAAAIAA8AQAAZgAAABQUAAAAACAAoAEAAKIBAAAYGAAAAAAgAAgCAABCAwAAICAAAAAAIAAeAgAASgUAADAwAAAAACAAtAIAAGgHAAAAAAAAAAAgALUCAAAcCgAAiVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAABA0lEQVR4Xs2Tv0oDYRDEf7NGLSxsYhUPsT20EJ9BLH0FH9FC8XWSzuIsIsS/mJE97gtnCAGjhQPL7ux8O3fc3gffoTV8nfZ3+PEbtANVVV0D58AZcCtp3/a7pEvg3vZA0sV8Pr+LiD3bT5KubN9EGtg+AI6Bk4gYAUeSDoHTzJKqrCMie6nlmeSj1kDSB/AGPOeTuzpzy7veSq01SI8ukpc6c5+v1IrBxvg/Bs5lbBKDbo255x1Ju7a3gYzPwrO3pC14axARU9sPtieSHnMYeAXGkhogz42BRtKL7WnRyq87qOs6ZrNZDIfDHG7RNM1W4f16WfsV+pen1Pkxly9VQdEW+Quu1YVdGP+GWwAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAUAAAAFAgGAAAAjYkdDQAAAWdJREFUeF7tVEtKBDEQfVWTpGmGQQbR2Qy4mbVLL+AZvIA3EG/h3kN4LzciIoowHzpV8kI3tE0PCDO48kFIquqlUkmqCjgy"
    s = s & "pOevW3P2wTlD3W84x0GJarVaVWZ24u5iZnXO+bNpmgltIuIxxpmZfeScNYSQYoxht9t9kUN7XdfaNM00pfRWHC6XyytVvQcQAVwDeBSRMzNzbgBwC+BBRHjoJYALd39S1bm7NwCovxGRu0CHjMzdg4hQju7O6Lh2QlUDdeRwdJxW5i3KXnKKwxaMhMPaqDp5ONNuLfeHjft05Cv6P99hmA17OWMOD8K/w8PxJ284bAwl9wex7+V0ic28YuazQlh+KiKUS+IKM9mMt6GdelZT4bTVNFHVwikJulgsplVVnbMXqOos5/zKBrBer0tgKaVTM3vJOdNBraoJwHtKabLZbNg8qJ9vt9vnw39hpHGWLtWOfl330W+oXdn133FMdxx8A87Pq/hyaV6WAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAABz0lEQVR4Xu1VwWoUQRB9VT2rKIhZ9aS7V297E7y54Gf4Gx4Fxat+iUcv4gd4DYInCaggGPEgJNkkmN2uevKGmWFyyilCJA+aqa73pqurZ+YNcNFhowYKAAJDTvEY0moEAO+0uuZIJF739fyYOx/0u+JsNnsEYLeUcp+kZ+bnUsodAH8ioprZ1N1vk/xE8p607r6ICN2zjohw9xskf5FcmNnRZrPZUYG2zfl8/hHAGwAvzOyq"
    s = s & "mT0j+ZjkTwAHZvawaZoHEfGU5BNpJ5PJq/V6/Q7AbzM7BLAA8NbdX2fmLoCXTX8wZrYieQJgD8AVAIoPtROSxwBWmRmdZiVe827hIwDSqEibB7BPcq3dt9CxdA+xkNQD77tTvh9DnqR4acf8sEbH2VDgvHBZ4ExcHtGZ+I+OyMz0ecteZWy1i/tciicpThpZRHbzQdNZebtGrxm8CMAUwHUActCJYpI35TEk5fFbpZSm1irNlnjNI0IaFZZ1tHl3bzLzFoBrKtD+WDLzOcmv7v4jM0vTNNvuvh0Rx6WUTWa+B3A3Mz+Y2Q7Jb7XWfQBfZIBd19PM/E7ywN33aq1y6H8HOaDeKnWlobjPtfFyuTyV7+anNKM1+viC4y+SZPFCUFp6kAAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAgAAAAIAgGAAAAc3p69AAAAeVJREFUeF7tVz2LFFEQrOqZ3WMvM9wfYiYIF2ikif9D/AdGIkZiJmYGZmb+FDE4z8CvUxDlODgP95zXJTXMDMuwK5et4BTMvrdV3b29PQOvBpjwv4OjAQQAdVyvJTDw5sa6v1+W72ONvs5u4c7b7pfL5X5d169IPgBwLSKuZ+ZF0zT36rp+Ukp5VFXVLQBfI+ItgLtuvZRyn+QdAF828Zl5DOCY5O3MfFjX9WOSkPQSwIe6//+LxWKW"
    s = s & "mQcAnpdSrkbEgSSQvELyZlVVL9wYgHeSmqqqHGv9aSnF/NEmnuQhyX1JNwA8c1030DSNeQwNRISapikkL0j+zMwi6VdENJLOJZk/I3kOYGW9vZHSbwBbeQBtPIBT13Kef9i8aw4NdKi6W+KHsZLky9HtSjIkWfPese0Q/JBu4zttqOFaXV5bxx87xdTANIFpAtMEpglMExifhrZftkq+kmR2nqDn25Vkq3enWL//Ky+pj1/Pa4/WAd1x66b2vAdgI+F1IbX8guReZs6sr8Vv5V3L8X2tPo/kXNJsmMB8Ps/VamWXcgLgfWYe2kh0BuS1pBNJRwA+k/ze6TYkp3ZDAD5t4iV9jIhvkt5ExJnzbEhs1Uj+2KkX+Cex/p4wfmcYo3fUl+V7bMubsBv8AV4FIkhrhq7/AAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAACe0lEQVR4Xu2Yz4oTQRDGq6rnj+Ofo7lNchcvelDwkicQZD152xcQNoheQ0B8AZ/AVxAEwUtAjzm5D6AGj3vYHDTOJF0lNds9zM6OsNkVhoX+wZCe5puvurvSlw8gEAgEAv8ZGo/HEQCQ89Vx81G6NMbp9bepb/rspHHrQIDqaXo2fa42urOK6XRKs9mM8zx/nCTJXlEU74ui+JRl2VsnET2JsixfxXF8"
    s = s & "L0mSZy3NarlcHgyHw5dEdMdauzXGRMz8Yb1ef3Q+59aMRqMXRHS3LMs3xphbRPTcWmsRUU9ffSZ5nk+0LRXz+VxbzUT0gIj2EfHIGPNFx16DiBDH8WsAuO81URR9NsbsW2vXAHAgIk+J6KGIABEBMx9HUTTfVcPMe3EcPwKAdwBwW+t5T1drIiJP6g00+K2nBwC/EFGYWccKIyIRkRWRLs2RihDxWL8RkYKZ05bPThrXxY2IlM5zw8wxQO2z6toAIWL7Elcb0MsrIigiZzQi4r2qSywi1l28+hLvqtF1uHrVJRZ9OZmra3nzK0vYQN+EDvRN6EDfhA70TehA34QO9E3oQN+EDvRN6EDfhA70TehA33TlQhohaqajv4qOfS7k585oEFFzI6/z76d8LqjRWr6e1jjl07WBlIg0VEpPcqQqi1R0Dtxc0tYw802nu+6+yVQPALXPrhqtwcwaZMVRFGn9ag1Nn3oDg8HAn+4PZl6IyPc0TTXWW7iFVeGuiPwRkZ9ek2XZxlq70CzV6b6KyDUR0W81Bvx2EQ0iHlprbxhjVtvtVuvqmjSyjBq1Dvv+C1+aOl5v0JyrTr1VxXfKzzc1XXrlMpp2Pc+/agUCgUDg/PwFEtS0v4W+RlAAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAABAAAAAQAIBgAAAFxyqGYAAAJ8"
    s = s & "SURBVHhe7dTBCcMwEABBJ4Wo/7rUiPPw22BBAnZ2poC7Q4jdNgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAB4gtevjxxj7Fd3zDlP71mZs+pbe+82Z5X7D6V3eK9+EuB/CACECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCE"
    s = s & "CQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQCECQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAz/ABLb0qk8YXS24AAAAASUVORK5CYII="
    QR4Marks_Ico_barcode_V20 = s
End Function

Private Function QR4Marks_Ico_plt_V20() As String
    Dim s As String
    s = s & "AAABAAYAEBAAAAAAIAAbAgAAZgAAABQUAAAAACAAWwIAAIECAAAYGAAAAAAgAMkCAADcBAAAICAAAAAAIACwAwAApQcAADAwAAAAACAA+AQAAFULAAAAAAAAAAAgAMMEAABNEAAAiVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAB4klEQVR4XqVSQWsTURD+Zt7bTbs0kcRDG/DQm+ChOejNf+C9gojQS6UHBQu29ZbWkxjRgyfFc4UGPPoLvIpFKlZKL0WNRW2T2rTd7O6MvE2iljUi9IP32B2+b+abeQOcEJTVKwGkowvvxw3RNVgLhO2Vz7XKB6gSiPRPDWcSTNbTmEThWQ6Kd90BUSXl1bN8O6gDNtqRg50YxkJFw0G8gQkgRLBkQa4jd/0d2RbGRiyqalXZ9CWqYlwMjY1MwayDx5dSuzz3drebgMDkNbFEMQB3jqFnrTv503Ov8h4XZtn4JNHROBtvCsSQJHrOxq6rqPUoebR1b2IXPU2vBVJMrpjvwcU2FNsclBbNUGFKk0g1DpW94Arnx5ZE4h9bm+t7jusKpk5/+alfTtz3l/sTT5Jm46omsYCNgEwaj5sfZ7ZrlRrOvdM+93iC1BKAmy9zjQeVZUQH0+SPGB4+ZbXTvuUSo7rmA4tIF+p/UJ5/c6N8e/XOv7jUH8aZ2bUSlfLFo9Ze"
    s = s & "yveJOfRonzqiPlG+oyIuPpQrID782mo8vPDNaS2uv7Z4ikisLBivOO8PJwB3Xzfn9sd3NQS+C0gMBEVo1HoGYBpVt6fl8+mQSOSFHO58knDfVcouWBcCMIN09ff/CfETqbu+Cig84M8AAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAFAAAABQIBgAAAI2JHQ0AAAIiSURBVHherVRNaxNRFD33fQymYqEimtSPhe50I6TgRkR/g8RddyKCoIvaiGAZsnGhFbtVcClCgxvXStF1AzG46KoLW0wQQdSm6STz3pU3M4mJnbZj8Qxv8+65l3vPufOA/wzapZ6L8bGZ+lGZG58AAnQ32j+/LUw1gTiWlit2LOgvSRcjIe6DsALoFa31o4ifxP6t4D6hMualjpeGrAV303oEO2u4T6QXLC06QxT8JQXwgMMEiu+gUOLItL+RPnL1mgHgDlBudOItIcAiQOVKCMCdVAxpw+SSTvifJswWPYQQOe4FhoS4AKnORraYcBXg95Da9coq7DxYe1z8Ana9U2TcUIfE8FmsV/C9cK/xQRw48hKeAQcbYNOLuiGpT5M35g7CH81ba2NvWi4HRLbf7nb3HKFCNn+3dpW8Q69gugLWiJgpDWlP8dbm9eaT8y/63OHZt5tSIQufVWu++Nr2NqdJegQhLSAMeTllg/bNpJiKuHuA"
    s = s & "EGnJBH/Rc9z8bH16cm6Vj/ufuTBTvx3lP1vWA17sWEbE64PC7Mc7+XJjLspK7jK4nJBLpRFu8W1N1J5Pxa7cWNYo/GKcu/znV6wCqFK8Ykm7/aeI8uXGOyG9MxwGljGsLyVa87CbTEoT97pfpTl8af3pqY6TYXSxmQsATgKwNFIw5W3g6HO7q8y4HOjoCvbZLKS+GKKrEBBwcA+d2wB0CBEY25qf7CQDZ36VMuM3HXnDspgMVbAAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAGAAAABgIBgAAAOB3PfgAAAKQSURBVHhe3VVNSFRRFP7OvW+cSQ2ainSyct+vpdA2qJ1QG6eV5CJo00ZIbRO83jIUchkuIqg2Y5ugoJ1thBb9KSQtRDKCyQrGyZlp3s+9J+786OjM2CNy07d58O79zvnOufc7lxAWNotNWx3SYak7CvpDdLPOACgxNv8AVsthKAXWwSpllwfTUxcLABNAZk9DWGHlM+O8jLZ3sQrAxZ8FN3ogFHdzX7cBEbLsrin2coqALMWCpqprEUqFAQOSQBLlrsqwlYeu4G/xPydgJiRTomQw890CLWKVNQjYdtNOND5kE5RKTlXVuDQ6X+Nc5szSUg7TfRv/kimJ6cvr+9d5m4QZ1QTsH37TGYnuugcpd7NfVEQkmeksCdFq7hNr7RHoFbP2yYqC"
    s = s & "iJRfzF//frd3sVSN46wnrneyUe+Q7rg53y8jbc9IWGDlgQMX4AqPCGTFQEICsgUq/+PK1/Geh1Vurej63pkhlkzJlTsnn2s326+DosuBF0CrDaJWzIHnsQpY5b4NNQtu0HwW2WzBoSAx8vYStbQ/YeVJ6KBMEVJTJCaVm7u6Mt5zH9deRzDV5zfySnMfOBQYYnrizFP2cgMkIxoiokFCmeAIETwcjDoAnSPvBg/eWuQu+zMnxuaGS+TK2nbYck2ZkILAdA0lA91tz8SWndOPEqNz+xj5eHr81GT30Exs+UKvjwxvzKUkgCQ0qPn4/ucoH3Ll7nbceH9cRNts+AUNUKPzqf6rfy4JiqLtkn/lJ9MTJ2arxiu3aOFYKREJccTac2iAvbUm8beBVhCte+G7H18AmEU8Y8RUEhz9UH48tPikVr88Zr9Q8XR4EKC1WxCkeaHEysTrq9wJbDEaE+yXoV+rhrh9TtXeot94fh/XXjqA2gAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAgAAAAIAgGAAAAc3p69AAAA3dJREFUeF7tl8+PFEUUx7+vqnt+7OyPAC6Li/FiNCEhsOLGxINBrsKBg0uQm5flhAmiCeHSmYMHjasHb/4Fhr0ZPZiQrCc1kchiImGWLAm/XFaN67LMDNVdVY9U9QATen71qtFEPknNVE+9"
    s = s & "evXqVeV9ewibggn82ERyz/T4r/99fNx5eebkt2WxfWcJ6+vp1LExqN/X4tW5qXpeXyLXhIgDZ5+EIyd0E8uJ4VpiUNNNuyyk+MD7iha8zaDkMm6jQjLYwuQSSCARgsGjgy7azqYCICIDkzCYtXdmkgCEtJ+TTQUAtuSi8Nt3uH6ajtzkuwP/AE8CeJKB/hlgV/dbbRK+z+65E+73yZFH9t6ui22L/gEQ8cN2nBLX93UgA1lvd3za2zxsfQSqWx1wO+St0dJoiJFSvHJLjWwdFzGpoMD3dGxRAbcJH/v1Ss+e/mlLTDoo8Da93rzKlYl9UqgbfLO6+49WzcioZecMRJFPo6yrcaHWFkrbKtdj8+cStKrFBssA3rZqwxUgVwEDG9+FtfyGH9NBLTZrV4aGJq7yxsqiVvycP4ao81F0r14RC1TJjp/8cW9YKp+DDJ/iuAkI6Sph2tpxhZDcmAHJ0MUfU6IO/vLRnnMPfGWPDT3uQJUszrL87ZN9F2288TqsqZMQDBObzOIOdyQmMYC7H4KNujuTLr4QeF9d6H0Jj5BxDm7PvfyDUXcOgWSTZEHC2qxDtgwhyY0b1Tj268cvfYHZ8yGqB3qK1GAC4ndxQE+cuvCaLJS/AtshNom79ekG/OIBkywIoxpvrs5Nfe7fHarUVyEHC8DRcuiDKA59ydaUYRKvhRDSkgyFUc1j"
    s = s & "fnG388+m/WA/+teBB7jdzJ4PV+de/AZx/TAJKfylI6FFcVhaVX8r7+Kbw+0OwMSpxaOTZ2q8M7rGO95dfMc7a43lofMRzJyVwAyAeaTf7cwDO6YCfPqCevq9C7NMYvz2h3vfx4mlIl59XmO+05wW850q6L9MJgP7Iw6WGpdesYJD6N6XWIZCsNVkSZhB3gjFsP5+pTrdSAUq/RPzSAucchHx8p3vRjkc/lqGlTJE4sptzxyRKEI6C//RG47VLgCXEYFQTXUhI0aiOMxkYX1laxecvwOVdZIJoFAsmbhx72fWagxWO5kbvFZ0xKU6FSIm2yGE/zvd0vsX096VzAvJfQEPiOconypGAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAAEv0lEQVR4Xu2Zz2tcVRTHv+feO7+aZrSFYtPGRRaKxC5iGlBcaEqLSMHowgRXihtdqIiSEARhMktt0kJdiC5cuDP5A4Rq2qwEpRjTahBFi23tGEYbJ5l5M+/lvXvkvplJYprJvPnRTAPzgVkkb96933O+9753zh2gTWuhpk8/zBK9lcadA5In3KbPuZdpogNMAPHh8asvi1CsR9tZBoni+AwWUpF23dW/Ov4530wXVNOynwAh6UfxlogdGCAhACoNzwxSYejVtNW9kv74JuCiFHCj8zcv"
    s = s & "gBIEvaytZZfXch4YsvRvTTJk7EjL+KGGRW+m6QEwkyTyU08gKgbA0CASjObPJxq1sNW0A2g1bQdaTduBVtN2oNW0HWg1e96B2oq5BJuAKwUtkGCNwtUdewzLFHQJVkiB0MWbKtM5AIPA4gxjZsQL6mxtASRJAzCfitD4FccUotvDOp08kQ0qLgjBOrJEQiCZ1IfHrpwW0c6ndOHfLEEoIuJyNMxk/jQNzSuQoR64jl9CF8tpZghJrPUKEc4z4HLpBnPZ3MbQroh0xtjJ/5764Nhn/n1EVXuHYA5MTJiBBBdCi1jLT4UO9jyic7cBqdY7FlP0m8xrOwt4xoSS+KIQAmuQEHER6XwftCVv2gVFOqGzf1uk+ZR/z8SE+VLVAII5UMyiaVC4+51vYl7kwJck1dPayRWME1vmkb7gSrDfTpaukul1PKGiisHXtZM5uTT1xLWy40GWUPCnkLEzweLmuSfzdu7aELtrP8hoPOqLMR3YxmfnpBA2vstaCBWNMHOG7JVni+IvKbNcg4g3BA/AYDbx9LS8/dHpFdezXtSuc4PC+xRYB35qrMOsSYUFExXIs0ZunX38l6L42s6NagvAMDLiYXhapicHfhOudZK1d4PCHbKmIFj7TT4LWYCbG7p15vhsPeL97RXUqjsoZevIu98+zJH4LAnVzU7OA4nyScT2mMxLZcTbcLJDqcmB"
    s = s & "C/57IUl1ndjV7kAZY3XikjLWk70SzAlfvMm8KsDJF8W/djlUr/jGHChTcuLo2PcPabVvloR8kB3LWz9SKbMuvrhsUh/2f9VI5svU78AWJ/480/8r2ZlT7Lk3SEUkmDc2NmuGVMxC5uFYz/viG8x88wLwn04by0nY+ecYKJAMmSC0/xYm5Ylwh9SF7Kupyccu4JPLIXw6sFb3/ttE4w5sdeJc/wI8a8g8YUgo8/LzKNKhXGv5zaWzx7/wM/96c8TfHcyeANA1Ov9M13s/20cTf/ADowtv+JOVrt37mCybIMbmX+gaW3j7borf+T3g1/9zdS2zXhwSi8ljjhHfm/gxvIh04PLgfyyma+oP9hzbO2AynyR9ZHS+Dx0H+3RhWbO3qTzeBUgKLUL7hZfPXF+a6rtY6QeRSv2AWTZaC/lSKHb/OHlrQCRY69A0tAcRuw/aXv0awEUMQ2AGdxSN1VTltJVxtZ1zN34v2jVc+F0fMjvNWCUAY4RpZNh0HvUXfvVAZj4zr+lSK7NzAMwxEY1L9mzpN167ifakiMbhOav7aw9gAh6SZtHw52yvfsdunqGrdFrNRjBzQRELTvlDz+x8GrJnqfIiSwhgUODRQcZPc7u7B9bnHNSl86g29yT/AU1HF3Wjz483AAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAAQAAAAEACAYA"
    s = s & "AABccqhmAAAEiklEQVR4Xu3c2XFVRxRAUeQslAThKQjCUxKEIReFXViyhjfcobv3Wr/A073d52xAVfDtGwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAsJeHvT6YfTw+Pb/s88nb+fnju7maxF+TPCewAwGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAMAGAsIfauz8+Pb/U3pnr/PzxPbMXuT8BlC6X69XmIxeAX2qXzGWKc5EMgAjwVnH5f8kGQAT4V3X58wEQAcrLLwD/qA9BlXuP/xXgvwxDi/v+Lf09AN8IarL8fwjAG4Zjbe73NQF4hyFZk3v9PwH4gGFZi/t8nwB8wtCswT1+TAC+YHjm5v4+"
    s = s & "JwAXMERzcm9fE4ALGaa5uK/LCMAVDNUc3NPlBOBKhmts7uc6AgBhAnADv8uMyb1cTwBuZNjG4j5uIwB3MHRjcA+3E4A7Gb5zOf/7CMAGDOE5nPv9BGAjhvFYznsbArAhQ3kM57wdAdiY4dyX892WAOzAkO7DuW5PAHZiWLflPPchADsytNtwjvsRgJ0Z3vs4v30JwAEM8W2c2/4E4CCG+TrO6xgCcCBDfRnndBwBOJjh/pzzOZYAnMCQv8+5HE8ATmLYX3Me5xCAExn635zDeQTgZPXhr7//2QRgANUlqL73SARgELVlqL3vqARgIJWlqLznDARgMKsvx+rvNxsBGNCqS7Lqe81MAAa12rKs9j6rEICBrbI0q7zHigRgcLMvz+zPvzoBmMCsSzTrc5cIwCRmW6bZnrdKACYyy1LN8px8E4DZjL5coz8fr/kTwIRGXbJRn4uPCcCkRlu20Z6HywgAhAnAxEb5XXeU5+B6AjC5s5fv7K/PfQRgAWct4Vlfl+0IwCKOXsajvx77EICFHLWUR30d9icAi9l7Off+fI4lAAvaa0n3+lzOIwCL2npZt/48xiAAC9tqabf6HMYjAIu7d3nv/fWMTQACbl3iW38d8xCAiGuX+dqfz5wEIOTSpb705zE/AYj5arm/+nHWIgBBHy255e8RgKi3y275Iejx6fkl+NoAAAAAAAAA"
    s = s & "AAAAAAAAAACjexj9Af17dWY38n+24n8EgjABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABgDABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAIAt/Q23RumcjdnkygAAAABJRU5ErkJggg=="
    QR4Marks_Ico_plt_V20 = s
End Function

Private Function QR4Marks_Ico_create_V20() As String
    Dim s As String
    s = s & "AAABAAYAEBAAAAAAIAD3AQAAZgAAABQUAAAAACAAZAIAAF0CAAAYGAAAAAAgAMMCAADBBAAAICAAAAAAIACsAwAAhAcAADAwAAAAACAAoQUAADALAAAAAAAAAAAgAKYGAADREAAAiVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAABvklEQVR4Xr1Tvy8EURCet7tvncM5nUh0W8ix5/bOxXXbiOhZClqhoJRg8SxBVBI/IrmORnLX+ge2USgoiEJOodCKHO7H3rt98pYVEu6i8TXzkpn5ZuabeQD/CgbIyBgit/9aF4CAwCt2m32dsbW+Q41oHQCAeCeeow6QDroXJyA3LYfl6WoVHQMBZIwaQl0Cneiibdk0asZXcJM0VHosFxBCBCxws5Es+17cMES/XQ5PMABQzdhAr5Wg2maS9SxqM56Px/4KPvP73ChCku3R5fhDfLufqWb8hOfoRJf83PcHAUF5VHAw3LLOXHR/ZV0cKLNKQw5yZbFKj3CL3OG8VG4bJWkKCBFssFyfQPDYLHADodCIHA7MCTLajS5rw7m9XFld0izchAdpkZZYlY2fW+d54+YG8XifgB8E4oqmQqmG1ycnLTfjCSfv5EGAHQBYxEGMnefK7PXm5T4vxgX9Orp/UdwyLqLadXeKg9IQLVIQAxLQ10rmauNy7Kdkb7UfbMwT"
    s = s & "LZN1UYGO0CI9k1tlcEv0tijhSe6zwf5su7b6fG3zapu2lVztWUh0+SLXu7afxvqq0x/BAHnb+fgDtfAG4+2atvtdH2IAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAFAAAABQIBgAAAI2JHQ0AAAIrSURBVHhezZS/b9NAFMff3TkJbf4FZlQhHBK7ZUOBhZHtGCplYEEMsBMp7cU0CWJgQAwIOpeht3aBsngBVUKhchMkEOykeynEfu/QJXFQ0gwtZOArWfKP5+99/bnnB/Cfic0vjxmZSRDzMJ1jMgXcJrqk/KVSc2Xv8pp/fZBwdP+sKzEpJe9e7ArHLLxzFoRvEgNxP77W2dgPpZRisNppVVZlobVGgdmnIst97BNgjLv8B30ApbjWmk5tWFZlJwzCxK0WV51zmbuUEBmk7xRnKtGT6AggsLnMCUMbO+UxlgJuzQoPChd4TrzAGJExxg1SpfNorye3pYAAyNZPM7TXZgzZFhlgUkve7Q64vWcCPO5wwCOsR612kCY/iW3UV4V177G75t2xBbbYHvbcrRWflxorpvhw2bi10pv0+XSoYUIFXH6S7PPSt00n79zGn2hMYm5GjfbOwKxaXBX5zJax3MgcUtwvdlqdQ6gDSz811YihAr2tyQB8pZjAkEGWZdpVvueqK+d5TrykCW6dnsUwbWY1NAwCUnXF"
    s = s & "DjbaLexjIHLCAYIcI9oBTF4DQF5khaCY6gfN/bcWg76lcVa7TWxKCrhQ856JRXEPj9GSZTwjgH4lu1Hj441RjTUbbt6UJtomDEK0L0SN9n08Tl45iw6zO2oS7BHGFbtxIYS2PWaazZbNZP9LKUVh3d8qNZe/uFXvqi0e9Ohf6g+KdDyl4+ofxMYmo0kyL51pIv0G6jv/2NBJpTkAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAGAAAABgIBgAAAOB3PfgAAAKKSURBVHhe7VU9TxRRFL3vvjczuESNIaEzcRMK4zKz7KyCicV20tnokmhp1M5grHBZMowJoJUBOxNLG6cwobEmUQsVluwCFfFHGBR2Zt675s2yYVmWiAt0nmYm83HuPed+PID/aMIDPD0zCFhC3gjSuD8x7JJnnmYuduI8lqzi+yIHBuRM5EfMvlTVKbteoqJFSfdydObTwLKQPQfEV5jANJoI0Vb0ocYrd7Rf4PuqawWF6QIHH5RS/C328LQK5Y4KlS7Bon5e3NjoPvmCVxDab7vkPnFnh8mezG27c8Nkl3Pz+nmxWOTNevxzFP1zEATSLrnX0WKfKCaJJpoqVF8v4Nkb/Zl+CsYCLYV0kI4BEpIrAWmp+zqj1XfgK8DYJVIkAdkvIubW/O8/kgK3/NdeA6ZJdIbJR23Ds893i6cpViE3"
    s = s & "uaC6fKDJE+vak+oEx3NfOKXcff0u/yhv6Ouhvk82fG++b0fTIgYeMLtun2eW+VL08IcylLGqy1u12dWPA/MD1ub4Zt2Zyo8wAZ//5nsr9kbcB+U8cwZZj1EjBREAIUO2E4fy5vrM6pfLE9f6LEt+O4rvrWjUwAfleR5W56prcQijDAGBmAKCXmHgYqY8lDWNeAEtsed7fDTf93WRHv1gLJB2eeget8Q7GcoIORoqVr8ZshQpioxew4i2ooXaTGVc+77kL8UdC7mLA22qi7r8ZjkanMw9NlJiId6JI8aYQYpibgmhQtmx3w/DgVWhyXWQtZnKa7ktp8UZwwAFIQpEJeVPQryrsw7WAz1IyTB1hWbbOeXcK70Ghp5fJaeUu52sAr1FTwC6dROFzpQ7mi1lhxNOz+t6QXZG87RKyI93fhyKxJLTIj8u/gBhYzOq5WahyQAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAgAAAAIAgGAAAAc3p69AAAA3NJREFUeF7tVk1oVFcUPufcezOZ2Ja6ELpUEFpCJtPMVMRNp0sRUaS8bFxU9y3dSKnR+BxqVKTQhZBlt5W+rSK6Mi5cGGhMYoKLLFuQAUWwJpm5P6ecl3lhks4kI04UxG8zM8x777v3fD/vAnzAB+wwoj8jBTHQDtN0AANm/0RRpN7uIpq7LoyP/FQ4"
    s = s & "X/hcyNNpvA1U4ooWnsJY6VT52kEejsu14njpRMrdMhXB+oh6hggUJOCHz341hDmeZgaFAIYMga/73+borzMpVxWCfPTWHAwYQSQT6EcT/kDCfvCsgg8WCIGBV4U4WozWN97TBVQuVlSSJP65fzlJ/XrIN7xnYNZ5bdyKvTn/y8xYHMeUJEm6+55OQHSfqk65oXMjp3VenXbL1iEgklEU6v5va/UpmVAVqmtOaKI3Hvif7mzAAwIBoyIKDf/N/MTMfYmiTKjVb28uQRvdWQYPHFS/Vr7hxoRcJrSZfFsJummxdrrLg3Vea7dsbz2eeHS1Kc+GnW/nAZQiSUYTn8alQ5Vuq7vT38mEpmBKTLeu+9YSSFHEgEJcvFCuDp0rnZTvWbmsIwIlppO8K0OT4ngEJNFdrgmeTz65Ov0sGo0oy3w7bDah/E4fMHyhdF0PmO/9qltx1h1ZmJi9l+041X00otpgzbzgl9OoKY2c3KsHjLavGmdbRu/aMrdJQbrz8mr540Yf39B5fdgvuwZq7AOAf7luD81dmXssvqgt1FB2Xzhf+l0PaIlcprtyK+7W/KWZoy26tx19hrSzW2GdddinNXDqZGLHgQx9hDlzd/Dnka+T0WRJrt+Ud0JDmOY90/1iZ91bsVEC0R+B9/+wPzew+5M7KqcqbsWlu1M5pTjAEwj2EHrcw0bNcuC+bvPe"
    s = s & "CRt7QOo6Blq6vlQ3dTzuG35BiOVmX/eeNH3BgW4HwBtIlGfP2G3eO6F9EzabbfDMgc/MrvAANe6TBcjbU6pVfMqWRaSg86+v+9YxFCTgpTYXf51+ahv+KAd+SmZtEmxDYMtprkk3e76LvHcnQQukNsXJi1ceLdq6O44Ar0hLyHnN1YTS9l3n/bUXIJCopYu4PPswLIdjTQkUA6Pepc12Pd8zZC04PDbybbFa/ufLarleGC9PCkHznNebt+pWyE61xR+Lnxbj4t7mtTtPvAGtR+t3etZ/Z+TvI/4DeIL8rlCub8sAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAMAAAADAIBgAAAFcC+YcAAAVoSURBVHhe7ZlLaJxVFMfPfU1mJulDLLSVSrPoQtNO8xjbCoojmCJdSYXpwhIiLqobF4JKmzZ8k7aTCt25akXEUNx0Ni66sBErAR8optMkbanFndhAFKStJpP57r1HzjePTOaRfDMpnVbmD4FAMl/Oufd3/vd/vwC01FJLLbX0v5ID3Pt6LIXACnXH43HxWPXgOI636ruGe2K7h6P76Pv4Ra+JYlPVtOIPH5oImQRg1wddm2V78DoTrN1qeGfm5OSYV0McBKTAVKvnUWCNxSDGgQHKUPACV+JJzGJABPjnuxPR8zucvevzxVdd7KY3EHNiYmJkQu8+0efI"
    s = s & "sOw3Ga0JG5PRRraJI2HQP0SO977kOA4rnZGCmooQDWoqlTK7jvXslyE5bl1LxRe5R4uLgQ2BNvd+dnyapw/Ed8ZZ6lBqGUrNa6DI/Z7NqsNeBYAtqJF8KEcFgmWSMbA4B9pEp0an/vA+MwK2dBaahVAJ9+YCl3yr1dYWiwdAZGiZYAw1DFLxnq2WFU9qSgPl3OuM1oyxou8jopFhJXXGJqdHr16OOTFJqD0SNkreThxHjvf0izb5dQX3VHxICpvRV6ZOpV+h4idGJqh4bL6NOsBT8ZR9Zii6lSt+AS0ioEdBbhYRLFecWdfMcQ4D5DoTMEHMVy3+YSNU5D4gcYwpsaWMe/C454yji4PpkfSdeCpeMbTlemgzUOA+crw3IUNyv5mv4F7nuNfJ6WT6K4/7Msts2gz44j4ohc7qb2dOetzT4VaT+4Zt1AtX9UbdPPdd73dtqcm95NxqO+dqfpiKW437xhpAyJ2C5MX+myjPOeXcL/m9awdvjU7Oxi+uzn19DSAwb+UZYHci+l5kqOc1aoIYrQpliSr8vpL7nN8v6tP1cF+qlaNE/rin4iPDfR+rDvWuXtD3UbM9M6d/+bWQZao1smrOIb8PSmEX9ZWpk+n+WMI/9/4aoLIZ4PbB7cENnZs+FQF+WC9olyuuAPF3zOj+6Y+mb1dtwmfOQcS/xDz2pM+mZ8EBVi0qrKZa"
    s = s & "NsogAazb6e7c2LnpSxkSVDwd98q61jDBn4aAuhw5GnnCO+KXz4TvnAMuDKTPpu/Uy/2qM1B4oDXihFqnXnXvuxnGmMc8ZRazaDRXvJMF1CXvwpEALDTRUM7x4fe1VGsGGG3pDtjbEbb6GxEUz+V3oDi4iLmDxy64303dSr8MXYDR2aiY/GTSfVA5x49qIeRlj99Gfr5nLH/duva2CAhJg1d4KO2InnddHpIvdj/b9xnxO3l+Uvc6vU89qJzjRyu6UGFAIx9GtvGw+pFxvs1kjSmLvlq1K6n/NWPzd+++Hd64/pIIin69oJf/HqCmRbAZc4Ass3A6+ylyJa16I8vHWR0Z6nuet7FxQFhHIYwxtrR7udsTnaY/ccn35W9WxWd7uLUr6f6TTV5PXjtReOZai/dm0s9DCn9w57HuF2RQXgaEEGqkTy9rggc4t1mbM+C8Cn7fSM7xI19plN4aRI9E1Y0zU9+bDL7FBKPXIJTSl3I6AyqeroVLi0L5fg05x498NUAid6Emrp+5etFk9JtccWpieWIs3ZHSe22DOcePfDdQ2sRM8tqYyZqjsl0uc6ZSFe+1a8g5fuRrBspFO+H5/XDvqAzKYzqjXQZMlXCvZVDKteYcP6prBwqi4mmwZ06lh/SCOac6AgoQst45gZDlSkjj2j95BgZoierJ9/WqoR3wRDE7FedzN+bY3/be"
    s = s & "FzKsDlmDQOZqNc7rRTx4Izk5/qD8vpYabyCnnBcBQI8TfQMZHgTGZ92MPnfzzLWbK8XtR0nUROVC+L+1rUlr3YGi8v+MAELKY77Ka8CWWmqppQr9B+xsY9gp2x6xAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAAQAAAAEACAYAAABccqhmAAAGbUlEQVR4Xu3ZQXLcNhAFUDkH8sL38yr3yyIXckply4pUM54hCYL9G+9tZc2QNP5vEHp5AQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAgzNfv336EXfIhfx36bWjkLfwrlYACgBteS2CFIlAA8PJyd+p3LwEFwPIehfzRz5N9Sb54OGpruP/9+59WmbEDgA22FkZ1CoBl7Q3z3t+rqNV2Bp41KsTprwR2ACxnVPhfjfysKygAOCi5BLwCsJSzw5r2SmAHwDLODn/iK4EdAEuYEf7PEnYDdgBwkitKZysFQHtXBvHK736GVwBaqxTAiq8EdgC0VSn8VQ8IFQBMVK2UvALQUrWg3VLhlcAOgHYSwl/llUAB0EpK+F/ZAcCiKoT/lR0AbSRN/yoUAC0khb/K9LcDoAXh388OACapNPnfKACiJU3/ihQAsZLCX3H6OwMglvCPYQcAJ6o6+Z0BECtp+ldnB0CUpPBX"
    s = s & "n/7OAIgi/OPZAcBgCZPfGQBRkqZ/EjsAyksKf9L0dwZAecJ/LjsAGCBt8jsDoLyk6Z/KDoCSksKfOv2dAVCS8M9jBwA7JU9+ZwCUlDT9O7ADoIyk8HeY/s4AKEP4r2EHABt0mfzOACgjafp3YwfApZLC3236OwPgUsJ/PTsAeKDj5HcGwKWSpn9ndgBMlxT+ztPfGQDTCX8tdgBwQ/fJ7wyA6ZKm/yrsAJgiKfyrTH9nAEwh/HXZAcAvK01+ZwBMkTT9V2QHwGmSwr/i9HcGwGmEP4MdAEtbdfI7A+A0SdN/dXYADJUU/tWnvzMAhhL+PHYALMfkf6cAGCJp+qMAGCgp/Kb/R3YAHCL82RQASzD5b1MA7JY0/VEADJQUftP/PjsANhP+PhQAbZn8jykANkma/jymAHhaUvhN/+coAJ4i/D0pAFox+bdZugCSptqVPKe+li2At0Vtcf9Z0vMx/bdbsgA+L+qkRT5T0nMR/n2WK4B7izppsfOR8O+3TAG8BvxRyB/9fCWexRqWKIAti3nLv+0q6RmY/se0L4CkxVxB0vMS/uNaF8Dexbz395hH+MdoWwBHQ3z09xOteM+ra1kAoxbyqM9JkHSvpv847Qpg9EIe/XkVJd2j8I/VqgDOWshnfS7bCP94LQrgmb/xH9W1BLreF8+JL4CZC3jmd82QdD+m/zmiC+CKBXzF"
    s = s & "d54h6T6E/zyxBXDlAr7yu1cj/OeKLIAKAaxwDXslXztjxRVApcVb6VqelXTNpv/5ogogafFWlPT8hH+OiAKY8We+vZJClUL45ylfAAkBc42kKl0ACcF6U/laK1/bZ6b/XGULIGnRVi6BpOco/POVLYDUxZAUuEpS/7/TlS2AV6mLokoJVLkO6ipdAEpgv6TwpxZ9B+ULQAlsJ/w8K6IAlEBPJv/1YgpACTwnafpzvagCSDYjmDO+YxTTv4a4ArBwbhN+9ogrAK8C2RR4LZEFoAQ+Spr+1BJbAErgp6Twm/71RBfA6iUg/BwVXwCrl0ACk7+uFgWwYgkkTX/qalMAK5VAUvhN/9paFcAKJSD8jNSuAFYogQQmf4aWBdC1BJKmPxnaFkCyW0FPCr/pn6N1AXRZiMLPWVoXQNdXgaq6FO5Kvqxys0lTNJUCyNN+B/DG4jyX55tpmQJIfh2oTvhzLVUASmA84c+2XAEoAXi3ZAEogTFM/3zLFoASOEb4e1i6AJTAPsLfx/IFoARYmQJgE9O/FwXwi4X9mGfUjwL4Hwv8Ps+mJwXwiYXOShTADUrgI8+jLwVwh0X/k+fQmwLw3nuX8PenAB4QAjpTAE9YsQRWvOcVKYAnrRSIle51dQpggxWCscI98k4BbCQgdKIA+E25rUcB7NAxKB3viccUwE6dAtPpXthGARwgOKRT"
    s = s & "AAell0D69XOMAhggNUSp1804CmCQtDClXS/nUAADCRVpFMBgCSWQcI3MoQBOUDlgla+N+RTASSoGreI1cS0FcCKBozoFsAhlxC0K4GQVglfhGqhJAUxwZQCv/G7qUwCTCCIVKYCJZpfA7O8jjwKYbFYoZ30P2RTABc4O59mfTx9f+txKpq/fv/0YdeWCz1Z2ABcbFdpRn8Na7AAK2bMbEHyOUABF/akMhB4AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAGC3/wAtN70Z9IZ43gAAAABJRU5ErkJggg=="
    QR4Marks_Ico_create_V20 = s
End Function

Private Function QR4Marks_Ico_settings_V20() As String
    Dim s As String
    s = s & "AAABAAYAEBAAAAAAIAC1AgAAZgAAABQUAAAAACAABgQAABsDAAAYGAAAAAAgAGIFAAAhBwAAICAAAAAAIAACCAAAgwwAADAwAAAAACAAQA0AAIUUAAAAAAAAAAAgAJ4LAADFIQAAiVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACfElEQVR4XnVTPWhUQRCe3X1v92GhpEksk1qwEC0lSZfSBE5u95IiF1tLO/FAQQyIP43docR3PxJICiEEBeFKEUUL0xgkpjJXB+7e/so8910RcWDZ2d3v25n9ZgcgWqvVoujGmdTr9UuNRuMrDvQBgJzB/GsbGxszCMQTpdROs9kMOJRSuxFNImZitIoopXzivT9USu3haQjhvY0WQngXL91DDGKrjMpo9Xp9JkmS3+gzxqAoihXG2BwA3I8ZPXDO/RRCvHHOldGttRf7/f4JmZ+fT6anp9MkSXY450ta6xGShBCZ974EU0pBa+1CCIZznmmt9621K8Ph0JQZVNZoNJZDCDml9BzuOee+4EQpvRYxmhDSzPO8U3HI6urqHGPsjtb6EwCcF0I8M8Zg6NudTudFfPsaIaSdpmlaFMU9APjBOV8Yj8fPiVLqW5Zll7XWGHGcpmlmrf3c7XavosAHBwdke3vbSSk/cM4XtdZjxljGOYfRaPQLa59hFEIIjjSmViqF"
    s = s & "5KmpqfJ/EELKPUJIgtgQAvoZLpadc3ettR9xg1L6iFJ6RSm11u12X6MGUsobhJDrSPTebwLAMWNsEQAenxXxJgBsAYAIf20QRVzACscsbuV5/moiIpZxdnY20VrvxjKO8QIhBME0q+cZYzB6wTkXWEbO+fLR0ZGlg8HAFkVxgTG2hJ8E6wwAa8aYlrX21Dk30lo/9N43kYwYxCIHueVX7vf7Q+fc0zRNT40x+71er+O9/84Y45TSNIRw2Ov1XuIZYhCLnKq5JhYbpVRdSrmFjbS+vh6klG//20wVG29rt9snrVarfHYIYbMoikNjzDGltOyJWq1WYSa8P61yXn50lb4eAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAABQAAAAUCAYAAACNiR0NAAADzUlEQVR4Xn1Vz4scRRSuV/WqZxBdsgFRlIXFHyNOMFfxEBY08ZK48bIyPTMI60Y9JJJD8LzsH+CPQ0TdNXqYobeXycE1G9hDFERQ9CSKA4siiwcHhDghLGNP16t68jo96yDRgqa7q7/3VdV73/ca1NRYWloy9Xod+v0+1+t1XltbC41G41lEfEtgRHQpTdMvVldXdb/fhwm21+v5CQ1M8ckzT94laH9/f8Y595O19iGZd879bq09Nj8/f1sWu1vshLAgi+P4hWq1+lyWZZ9vbm5ea7fbjwHAz977"
    s = s & "YiGtteAe73a7v/wbq9QdDi3HnJBVKpXPmPmi3JvN5hkJJKJ3jDEsl/f+XZlrtVqnp7FCLhzCpWdnZ3W59bNKqZBl2a3y6M/HcfyiMeaJUA5EPNZoNGJmPi2Y8XgsWDm6xCrhwuFwKBMAAJ8qpVaq1eqRPM8VM7cQ8Q2ttcrzvMAYY05FUXSKiA4EU6lUjghRGQvCpaWaslqSJDtZlp0NIbwdQhgi4lEiImZWiKgRsci3zGmt72Xmv7z3lyVGYoVDuArQwsICzs3NHe12u380Gg3Zxa5zzltrrfc+9d5vaK0JAF7WWq8QkYuiCMfjcStN083l5eX7B4PB7d3d3TG02+2nmfkjRHzYOXdZKfWMtfYkMzMRXU2S5KVprTabzQ+sta/LzonoO2beRsRLzHyTiM5DHMc/VCqVp5xzIgsBFfmy1oJz7kStVvu63++jkNbrddrb23vSGPMjMwMzB2OMLtNS6FQqXJEJ2VGZ4KLq5asXR5QVZHkGgH9cAaABoMCGUOg8QgA4T0RXEPFB59wGABy31p4oyV/t9XrfKKUOSeI4PicFEgIi+p6IbogamHnIzBeK1RcXF++bmZl5YOKAKIq28zwnRJSivB9C2BBSrXVba/1mCEGKYrMsW0nT9ONms/mIUmqYJMkQxLMTX4riEfGk9/4VkYb3nqy16P2dDSIWeZJqIzPnxphPiOi6"
    s = s & "2FS+CxeIXXq9Xojj+IzYST6Uwh5Za+8ptVcQGmOKwuV57oQ0iqLihOPxeLFWq12XHE+sJwUprCd2iqKIAaBDROeY+SvRc1mMb51zF5RSnSiKhOjQenJKsZ4urSdjWxpKaSdJ+rUkSa4453akCFqUTfRlkiTvAcBVkVaJFVVIrBKuu7av0Wh0Y2tra0cckGXZb1rrQlqiGWZ+NEmSX/+rff1vgx0MBtWDgwNpsPMiE+/9n8aYWqfTGZZdZrpRFzouHFCOop9N2rpoe319fdRut18LIXzIzJH0yk6nc7P8BRxip38BfwOaR2JyHYRG1gAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAYAAAAGAgGAAAA4Hc9+AAABSlJREFUeF6NVl1oHUUUPmd2Z3fvtQoiFDGmrWJqioLaSJGKpsWKVvukhmTvXQsFSR6Eij8IPoX0TVBU+hQVEXt/uI21KFGK2tpgfVFixZfWRmltGypq7YMhd2d3Z0a+ZTfEthEHlp3dmfPtme9855wlunLw+Pi4ICIuljCnWq02FEXRd7gwX76GvZfZLI3cuBzFJjsxMWGIyA4ODrpEZOr1+n1CiA4z34sLc7zDWrFnyabAWBqll7kXBWjQ399/4+Tk5JlyV61We933/eeVUine+b4vlVJvtFqtF8s9Y2Nj606ePPnbzMxMXGKVoLnn"
    s = s & "8Hp4eHiL53lvE9HN1trvjTE7+/r6zszNze0KguDdOI41jIIgcOI4fiZN0/ellGuFEB8w80YiOp8kyWin0zlaYsLr/BRRFFWNMSc8z+tVSmXVatXtdruftlqtHUUMOkKInHut9YF2u53PwzCcrlarjy8uLma+77tJkpwTQmxoNBqLWHfHx8e54Hw1M/cmSZIys03TVFtr19Tr9Y3MvJuI7jHG4NgshBiIoqijtd7LzOuSJMHJbGHbS0Srieg0TrGklMHBQdHT0/NNpVLZlCQJWWvh6UUiui4IApmmKRljcoqEEI6UkpRS2Pe34zjXMjN5nkfdbvfb+fn5+2dmZiAUk6sI4EWwQqXUQWPMD1mWXXIc5wZmlnEcJ/ig53kOLuzFO9wBrrVeNMb8CFuwthwz129B0dKIouguIjpmra1aa63ruo7W+k9jzFGEgJkfkFLeBBrhuRACdG5vNBpHLpe9C/AwDPt939+WpunZZrP5iTHmJd/3V8FLKaVnjDlMRE+32+0LRcCvz7JsUko5lKZp4jiOlyTJK0R0pFarbQuCYMPi4uKxiYmJ4zwyMvKo67oHpJTwFry+w8wPCyHW4pmILiZJcvvU1NRfo6OjcnZ2lmZnZ9OhoSHP87wTzHwL9llrL1prO1LKZx3HoSzLsjRNd3EYhsellHdnWQaeXdd1hdZ5LDX4Vkrtb7fbwwMD"
    s = s & "AwDPE62ch2H4VhAEuyFrKBLAWmt4lQohPK31BQTXA8951jHn92KUcxhfbTAzX23NWGvZWmsgEMHMe4Dt+76HDM2y7KC1dh5SzLLMCiG27NixowrvQVFBE04CB7ZnWYYvQVmXsizr4NSQNZgwxuzJ82B4eHhzpVJ5TCl1Zv369e+dOnWqEwTBUwgyiE7T9EPwOTU1tYD9+MjCwsJeKeUYkgu1KUmSr1ut1oP1ej30PO9OpdRXrVbry5VkupmIDhtjPHgqpXTSNP3FWnsIsRFCPOS67h1JkhghhC2C+mSr1fp4OZegKj9BUXKpp6dnjRDiNWvtrVrr21zXvQblwVqbOY6DY+f2EAFEgjwTQoAKBPUnZp6DxPv6+s5OT08zaP3PUmGMWWDmVSgLKBX4EPQghIDasI6PKWb2kXC+719ZKooGYXp7e3uZeVO3203hHTNDq78S0SNa60PMjCSDKBDQP7TWR40xT6CoIZO11ilsgQEs1CFgo0zkFZKIfrfWnvM8T+IZarDWnm42m5/v27dvu9b6I8dxGJcx5kij0djabDahuJ+L+gQbCQxgAQPYOUUrNRyUB6XUWSnlVtd1v8iyLG+lAIzjuKa13v9/Gk45VmyZIyMjL1cqlVeVUsh2DoLAjeP4zXa7/UJpvFLLXN7084aNnlr241JdRATvNYoa1GQMkpQ/K8sG7rCBbfnj"
    s = s & "sEL25+NfvyDlX0IYhjujKDodRdH5MAyfK6ktgFb8bfkHW+opIwdeDDMAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAIAAAACAIBgAAAHN6evQAAAfJSURBVHhelVf/bxxHFZ83s7N3F2MhkEjrkCIQYBM7RaVpWiqgiagQv0B/oRffF7sBQQL5gVQg9YeCwDYSvyFBSRGRBRGO7duTr0ol/gK7iqANAUSpDNigtlSx2wBJRRv7dmdmH/psZo+N7SjNSOtb78y89+bz3vu8N0Lc3qCJiQmJLc1m8+tjY2NLePCOb36ObkdkJmynwcy5sp7AiYkJmpqaSuv1+tNhGJ4moofw4B3fMIc1BXmZDMi6mZ6dJrApU5Rvyk+Nb7Va7b4wDH9nrXVFoUEQqCRJDrbb7YvF9UUZU1NTLITA0xvBDpYxFtZqtT1a63fNzs6uQHG1Wg2FEAkRHZBSQjAe7fcbKSVhTghxcXl5Oeh0OgnmxsfHB40xb09NTa3toOsGBLKTLy8v7wrD8BQRPcrMZSnli9baE1EUXYCARqMByJfiOE6JKHchh2FISZIcarVaz2FdvV6/PwiCn6dp+nEi6jLzM0mSfHN4eHijiETPBdVqVXU6HVev13/V19d3dGNjA3IywcaYK865u51zbywsLKSNRmNOa1231mYQB0EgjTHzURSNQ45S6g6l"
    s = s & "1J+11u9NkgSQ065du8S1a9dmoij6cq4LezMDECRElMFORK9IKfPAwW9SqVTCbrf77Var9WOsP3r06AHn3IwQYpiZBRH9NU3TY8aY5/0hHq9UKj/Z3NyEy+A6oMVpmqbM/MF2u72W68xiYHJyEoawUqqfmTXWEfXAkdf3caler39eKTVhrT3IzIA/P8DHiOh8qVR6sdls/lAI8W7sEaKXZZSmsIGUlLK/qLOnBRYdPnxY7dmz54+lUml/HMewHkpgJCxYDYJgSEopjDE7xRNckX03xrxORHd4Ax0zu1KpFMZx/NLa2tonFhcXHRDB2h4PAIWlpSWrlPoafF0ul8MwDPMskVDunGNjDHyHzfi1/sm+GWNSPEqpO3N0wjBUkAWZkA0dHvFs9AxAZE5MTARzc3MvGGPuNcY8niTJd5h5RSklnHNQAsQQF1new0A8Wmvl5wCzdM6lQEoI8a8kSX5grT0JmZANHUX4MhcUo7I46vX6p7XWi9bioEIhEJDv3qDzzPxbZrZEdJ+U8nNYBJRgBV611jKO48fa7facN7BHQiAr8Avl0Tg6OnpXpVL5aBzHr0VRtAqjgiC4EIYh0MDpwTQQvsHMX52fn18oGttsNh+WUs4y8wAQyNPTWrteqVSGzpw581a1Wv1AX1/fR6y1/5ybm/t7Lw3r9fp3tdZPCiH6wHbW2qeI6JdCiL8A"
    s = s & "bp+qjBMlSVJtt9vPHDp06AYo4dsjR458slQqLTnnMIfDgUdgxENpmt6rtUaG9DGzsdaettZ+i2q12li5XJ5FZCNakSqA2Fr7khBiJI9k+NwY85soij51/PhxPT09Db/0IAVVg34bjUYUhmEtSRLMK3iDmZeJaATvaZpmaJbLZdrc3Pw+YP0GIPMTmZ8RyVLK/YU8B0cIKeUSvg0MDGwrKpcvX0YlhLzFgmsyF0spRyAX8ZHHEtxKRMewAQWlSDw5uWzLdQTclnK745qtH+FGGOCDE6mSfQPHgOXmAa/3s8VC+JqZL+UQY2OaZnH1ICJ3fX19WxkfGhrKSjgzP1gwAEpBwZeUUlle4hAgNvCDEGIhaxhWV1ef1lqfyOk3juOWc+6U1hpplu3zVM3W2oejKFqCzwE7Jnfv3i3h/9HR0UGt9UVmRqD1gtAY80UhBKroE7lxcRyf6+/vH++dpNlsHtRaD6dp+vLZs2efg2ErKyvLWushxERGBEph/RvOuWoUReeLUNdqtZEgCDpEtA9VMmMkKck592YYhh+amZl5EyW6VCrty3X00jAnha2+azQaX9Ba/9obkAUojPDZssDM5xG8RHS/EGI0CII+rPU1xIIlu93uyXa7fWp7tFyPtWK/J9fX19X09LTx3dCX0jR9T5qmJ8DtyBQIzoMpDFFl/z+Qxkglr/x6fWdGU/Ez"
    s = s & "pdRr3W73XKfTuYQUvnr1aoqyjd03NKVQPjY29oDW+g9BEPxUaz1FRHciANEj+AKUxQPyvPjAsJwzvHLIR3f1BGSVy+XfQzZ0DA8P91LsnZZjbPi31vp9MCb3cRFBZkYVlOCLJEm6RFT2+Ny6HHsC4b17936YiNALAELwQ4C08XCfTpLkmBDiZdBrntOZH4lQdvHtdWMMIh1ZlZdssKH2Mvd7Hai8GfrZn8nJyQwS59xbIELf9eYwgRXhz/9EUfSLNE3vYebPCiH+hM7NNxavOOce6Xa7I61W60dCiFfzYPUooIqCIwx0FHVmBkAIqh96NSFEq1KpgCQwx76TucLMHQTQ/Pz8f5MkuTsIgkHf4wH691trP9PpdK6gSFlrn43j+Ar2eg6RXmYLOqAr74i23mJu1ZZTtVq9S2v9KmLS933ZGeCmOI4fyNv3d9qWF0tqdiERQrwthPhKrVZDic4uJtDgK6AJgmAfer8kSeCaPIsM0o+I7hFCXABLekMO5BcTj+62sdPdMKNnbMiV4/+BgYHMn0qpf/i0zCLfQ4wYAVH9LY/8PMggA7JudnG96aURXI7msXiLKVxenqpUKifjOM70lUolsbm5+ezg4OCj+L9wr8xuWwjy3Odbx21dpeFrf3HlZrP5PSJ6DMWTiM4ppZ6cmZnpbu39bjX+B7E0AtcPuAT4AAAAAElFTkSu"
    s = s & "QmCCiVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAANB0lEQVR4XrVae4xU1Rk/r3tnBhbqathIaaLSQhSINhJrqLY8TKumgVDjrDszuyqSEFONj/6Dj5hl+4faJk1rY5p2U7ogO3NH1mgUH9uYWPDRh0qTCpKgjdCHKSwKiMjcufc8mt/lnM3s3TsLCP2Syd7cex7f+R6/73GWknNI/f39bGBgQN9www0zZ82aVTbGfBfLU0pfP3ToUG10dPSYG3OutqXnaiFCCCOE6FKpdL3neb+ilM43xiTLU0qJMeaDOI7vCYLgD27sudgbm541QaqEEFMqlS5ljG0jhMyPokhKKRV+eMY7fMMYjLVzzppO9wC0WCxyu+kkre3ZswfvIO7HPc/z4jiOKaWCEMLxwzPe4RvGYKydkyaKPbAXFHc6pzvVIDDORkZGVOti2MC9M8ZQSqlZu3bt+Y1G4yNK6UxrOum1MRDjjxUKhbkbN2487OZi7dY1Hdl3MLWTtphBkFI7SqQKRtesWTOLUnpRGIbNWq222zKffN+wYUPyN4qiDkJIwUqu3YYYW7BjD7u5mOPWLJfLi/L5fM4Y88+hoaFDljmn4ckqa8N9MuG22247T0r5C0rpSkrpBVprwxjbE8fx4/V6fRgS2rp1q4YG1q1bN+348eMfMsYuVErBcSeYpzFGc86J"
    s = s & "1vpAR0fHvMHBwRPQQHd3d6Lhnp6eXs/zHtBaL2CMUWPMp8aYbUKI+zdv3ny0nWAmHQCLQjL79++fKaV8M5fLLWw2m9g4sRUwIYQgjUbjoXq9/pi1VwImyuXy4/l8fn0YhhEhxG8VjjEmLhQKXhiGP63Vag+0zuvp6XmwUCg8KqUkOLwxBoKiuVyONJvN94UQ11588cXHNmzYAB4maHfSAZwtlkqloUKhcDvMxjLjxirYMmOMSymvDoLg7aVLlyam2NXVNd3zvLd838ehoZlEC5B+LpdjURTtjuP42rGxsS/wfseOHbJUKn1LCPFXrbWyvgMHTqYRQiKYU6PR2BQEwZosP0mjUGKLvb29XZTSm8BEinkQh4SgBUrp7dBYoVDgYGZkZOQzSum3lVIvQFOIC/jhWSn1Eud8GcZgbFdXFwPiYA2shTUtajmCwHwriJvAU4vvjdMEJ3aIE0XRXN/3Z8Js2sAZVUrh2xVWpc1SqTSPc36zMeYGpdRcOy/Rml1nMWPslb6+vteUUiO1Wm0nvlUqlcun2gfnYozNBE+EkLE0KmaiEGMMDgbptYVZ2Cgh5D/FYnFOPp9/RGvd53neNK11Ysf420IUzo0f5/wqY8z63t7eZ7XWG7TW/4VvTYGGiQmCp6wxWROB/Yg5ezjnl1hJO7t0BLNgSqlXjTGLCoXC7DAMsZG0zMA0J8UB"
    s = s & "aybwDZ7L5Wiz2WwQQj5ijC1sowXFOYe298VxvGBkZCROx4RJkdiqKKKUPiKESBgBY4QQBDM4GkwHzBPO+fc457MbjQa+AyFc9M0UDJzajqFhGAIMCpZ5CMZhvdsHa1LwAF5GRkYi8JbWwqQXcBQ4V7VaDZrN5kOQdC6XE0II7vs+F0KMMyelNNCQY2oqM0gTtABhWA0nhBPaPaAhgb3BA3gBT+mMwJ06k1zaWyqVlgghegghi5RSRwghX+GcX2c3bpdLQYoJnFvGnD9lmVYCmfAppdQHlNJdnPNOQshuKWU9CII/T5WCTym1NO6Wy+VOxtjfCSFfs046Yb41L+J5Hpx23JHxDMuL4zhxyHSUtuZnOOcnoihaXq/X33VSzcL+CejQihRLly4FnifSw6m3b9/Ourq6zOeffy5GR0cBlb8rFAprwzCEfU5AMJsqMDArpdyutX6FEPIeghFj7DJjzArG2GqYRRzHWYdQMJ9ms/mOlHKJjQnjSaQzHwTNZcuWaRRO4yaUVpHNGpOzuYywXC5fQgh5vyWwjR8ezFuHH9Na31mtVp/LsstKpXIVIeT3nPNF7Q4BX4ui6MZ6vT5aLBZ9OG/WWo5n4R5Wr159wcyZM+9VSl1PKZ1BCPmXMWZrtVr9faJjY3ry+Xwe0rdOe9J4bZJmjPkEJWS1Wt2LQ4+NjVFoD2PwjL/VavWd"
    s = s & "YrF4re/72z3P+2bGIeAL+N1BCBkF86VSaaUQ4lat9UKrzR1hGP56YGAg2SdZuK+vDyre5vv+15FQ2egHmCRhGD738ccfd8+ZM2eH53lLsGkq5CfSj+N4VRAE26aS2uLFi72dO3fGt9xyy3zP83YaY6anaofEmbXWn3Z0dMw+duxYfz6ffxg8ArZBSDuklEellJUgCF6mq1atmtHR0YGs83KbRSa2jRQBlM/nRRiGNULICs75hamAozzPg8q3B0GwHPaJPCdL5Y7cIUql0hO5XO4eW26O+xPMV2sNLW/hnK9RSiX5VAuiSSGED0TUWl/Npk+ffrPneWAek3wbbAB3SSnYbDZhl2VKKZhPQy8kBpR5/nRLwLlz54IZSPkFrOcYcwSNnMzaE+aToAnBt/Dlx3EsPc/rpJTej4/X44RT5CNImzM7CNjcqnYP3MHZ/FS0YMGCJKfnnP9DStlMYGtyyUjtnpkwjwMiiBJClmMyCo8ziqJpUkpNaTZZJISQLm6cBXnIM96a6gAOIrMSRkppkutTSudhDYc2U5HtRiCRu0gIkdMn7XKSAAEMNiPOIuwLJ30X6FGN4/gA8Bdln1UnhANbjX3fZ1LKvxhjDp/U9sSC3aLI96fqHLSSPSR85zrkVRBC63cbg6RSCqiHDaEp15kAX0nGa7X+BBKkA1rrWwkhjVwu51lfgBcx1LBS"
    s = s & "yl1SylXGmP02JWitSUUURZDGyu7u7iuBQECZdhoAbiPSF4vF8xljP4rj2DnpuA9bBAyNMTfHcfxMoVBAIgkLSMj3fYGDSSl/jDxJYNF6vf5qT0/PNb7v9xNCrqGUTjPGHIyi6IUoivpRBpZKpdc451faODCexFnU8Hzf31KpVJZUq9Vj69at844cOaLhsGAIZtPZ2ckGBwehYeRKQ0KIC+M4Bri31houEv8pCIJPCCHdlUplPWOsQgiZC+lrrXfGcfzzer3+0ngga00l+vr6Lpg2bVr+8OHDh0dGRlBwJEIpl8tXMMb+ZtPnSS0TSEVrjSRszfDw8O4sLRSLxVm5XO63nPMfZjAPYahcLod8qDcIglp/fz8fGBiQ4G/fvn2zPc+TGzduPIi1Hc/jzuN6lS5JArV0G2BqCD7b8vn8D5rNZmYyh0Mopb4wxgxprV9SSu31fT82xqCeXU4pXSeE+Gob5pP5UsqP4jhe1NnZKffu3ZtosDU4gk9o1CV34xGwhXH0J+nAwECC661FBOf8vjiOYWJoH04o+BFoYF6Msem+79+ttb5bShkBZYQQeaAV0pQs5kHIgQghOOx9LZpP/AYWAJ5sX2ii07dzuIyCZqFS6qgx5jLO+QILf1kFDRhB6YkYlXzHWKCNMQbRPWvPkw1WYz6DwDnnaFN++YLGMV8ulx/knD9qW4JJYQIp"
    s = s & "tnQcHCK1E8SpvjtYTubjbLZHlOyFKK+UeqhWqz3Wripr25mrVCol3/draCzZKsqNHS8LW6quNJqcklyQgpbcRYilJO2EicIsbUevjLo4qzr7sm0VV8PuJYTMwya2g+ZwfSqNJDZsAyckfJRSel7qEOOHOaO2inUYJFqXUkrREwIj6Z5QYtZQNSFkl9Z6mdb6TSAISkLb8Mok2DnSb4wzxryvtS4SQt6wa024g7DEwQN4AU9QjGsKO8rsKmitp2UU3hPIotDsp59++o2nnnrqO1LKlUqpwBiDnj4awuk7ApSGRy283nro0KHF1Wr1GULIeadKQ8ALeMqSSlrVSXMJjVSt9YeU0g6YYkayJdG3CcPwN/Pnz7/rxRdf5Ki0sAHuCU6cOPEEpfQO2yqHuSD//6MQorJ58+YDLhABz4UQT+bz+TuzYovrVhhjjjPG5g0PD4+l7wnSGkhUhIHGmGdh26hDUxJKdAo0IoQMIX6gSEH6gBfHjx9/mDF2u63ckMMgOMFnVjSbzSf7+/sFxqLjYWPMENay8NpqRkl7HTyAF/DkTLxVE5Oc7SwvOG70ff/lKIqyutoKbfhGo7G+Vqv97P92wWEpMaXTuWKCFB28lcvl533fX4kytLVz4eARiIJUYcaMGQsGBwcTFbp2+Tm7Ymoh12wl6Us+a1Lj3x2VSqUPhRDfQDnYpvuGaNv0"
    s = s & "fX/epk2b/t0SnNxaZ3zJN9UtZWIGkJC9LXQ3hm3bfZTSLPRJo5e03Y9WSnwP2qzVarvch9O5Zj3VRbdL5iZcdKe7xHBMu+nrtns9CdORKgshEF3fq9frB9Opgbs+ar3otu/ScDyBptLABAmlmU5RUtdyzn8Zx3GfEKID/2eA7kGChSdvWFA/InX4Cd61uak3yIKz8L4dnUoDp0WAUqS7W7Zs+UBK2UMpPYg4gaiMn43QzTAM7x0eHh5t1+v/MnRW7ZQ0OTtG69D3/bu01iuQPRBC3lZKDQZB8Oap2uVnSv8DFaNn09ZD0L0AAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAABAAAAAQAIBgAAAFxyqGYAAAtlSURBVHhe7d1tcttGEIRhJ+VT+oC+ZlKoFGMKIglgsTvTPfM+f20Jsx/TWFCk9OMHAADo569+Q+7r169f/5wZ/e/fv9kXTbDQhZ1t+CMEQl0EQEGzGn+PIKiHAChkVeMTBHURAAVENT5BUM/f9YbUS1bzbzKvjTk4AZhSaz5eH/DECcCQWvNzGvBFAJhRbP4H5drwGgFgxKHBHGrEHwQA0BgBYMLpzupUa3cEgAHHhnKsuSMCAGiMABDnfCd1rr0LAkBYhQaqMIbKCACgMQIAaIwAEFXp6FxpLNUQAEBjBADQGAEgqOKRueKYKiAAgMYIAKAx"
    s = s & "AgBojAAAGiMAgMYIAKAxAgBo7Ge1sV/5eTO/yhqbznumxN8FuLKA7yiFwYzxKKo2x0rjGWUbACubJHthV44tU+V5zR7bKLsAiGyOzEWNHGeELnOZOc4RVi8CRjdF9PUwX/QaRl/vLpsAyJrYrOvivqy1y7ruCPlHAKXJjD7eKY39js7zFj32q6RPAGoNoFYPvlNbI7V69mQDQHXiVOvCtZ/nR1LeM5IBoDxhm6j61I+PZ0SNIWpNRqnWJxkA+COqgVZwrr0LuQBQTco9lzo7cFkLxTqlAkBxgj6JqtfxThpVc9QazKJWr0wAqE3MWVF1RzXUDFG1Rs39bEp1ywQAgHgSAaCUiCOi6o+6s94RVWPUnK+iUr9EAOC8qAYboVwbXiMADCk2mmJNOJb+WQCVo9AMGU2QPX8dxzxTxvw94wRgLnMDZV4bc5T7nYAdPRox6jRA49eR+ggQtWEjKTTHqnmtPLZMmfPKCaCAVQ2/9+o6mZsX9xEAhqIa/ox9LQSCFwLAhFLTf/JcJ2GgjwAQ5tL07xAG+ggAMe5NTxh4IQBEVG38Vx5j5REhHwGQrFPj7xEE+QiAJJ0bnyDQQQAEo/Hf40QQjwAIQuOfRxDESX0r8KZSY7x6UavS+LLs57XSnGa/EMqnAReqtFEzMY/r8AiwABt2Ph4L1kg/AWQfgWaJ/khuV1sQVNszmdID"
    s = s & "oBLu/DGY53kIgEnYlHAkEQBVjnTAWSp7XiIAAOSQCQCVRARWU9rrMgGwUZoYYAW1PS4VAIQAKlNr/o1cAACIIxkAikkJ3KG6pyUDgEcBVKLa/PKPAMoTB5yhvofTPw58Fu+0gxP1xn+QfQTYc5lQwGmv2gQArwvAgVPzb2weAfZ4JIASt8Z/sA2AZzPCgM/z97Gt9cw946xEAIyGQeXfNYfPntf+Shi43unfKRcAo65sAtRQrZlHWL0IuArN3xPrzmcBgNbanwC4C/TWff1bB0D3xcd/Ou+D1gEAdNc2ADqnPr7ruh/aBgAA47cC39E17a/83Js56oG/DVjUlWZ/hb903EO7dwJWvrPdbformMcaOAEUENn4D3x4qoZWJ4Bqd62Mxn+HufXECcCQUuNzIvDW5seAVe5Qis3/TL2+s6rslyNtAqACl+ZyqRNN3gfgnubODcXca+MEIM65+Tfu9Ve39EXAK+nPRvmuypzM+h181Sj0x/QfA14Z1DszN/6MejLMnAMVrMWcjx7P3BtTAmDlwt4d7MraVrk7ZmUd12PlmO/ulVsBsHJge6MDjaxxhtFxOumyJpHjHN03wy8CRg5uM3K9ka8B9kb20cjX3DF6vaEAGL3YXVnXjTKa4m6qjzNrn45c99IjwMgFVjmziZTqPXJmPNVUWx+l8ZzdT6dPAEqDO/NIoFbvJ2cX"
    s = s & "qxqncR/tp6N/j3a2nlMBcPabRVOtC72o7sMzdR0GwJlvkkm9viNOd8EV3Mevvv+O6jsMAAB1fQyAo/RQsa/TpW73u98sLvPgus8+9cPbAPj0RYrc6oU3t/32rt6XAeA2uAenul3uelGc5sNpnz17VTevAQCNfQsA13RzPAXAT7X+4ASQwOm4G4l5iUcAAI19CQD34w2AY899zgkAaIwAABr7PwA4/sfgha7PmJ8Yj37nBAA0RgAAjREAQGMEANAYAQA0RgAAjREAQGMEANAYAQA0RgAAjf0fALwFMwZvuf6M+Ynx6HdOAEBjBADQ2JcA4DEAqO+5zzkBAI0RAAl4oes15iXetwBwfwxwrx/a3PfXvn5OAEBjLwPANeWc6ua4+5XTfDjts2ev6n57AnAbpFu98Oa2397V+/ERwGWQ+zpd6na6663kMg+u++xTP/AaANDYYQB8Sg8F6vUdcbn7reI+fvX9d1TfYQBsjr5JFtW60IvqPjxT16kAUAyBo8Ed/bsS97vgKKdxH+2no3+Pdraev0YKy1y4swPbZNY54srY3FVem8yxXd1Dp08Az65eZJas60bJ3DiRqo8za5+OXHcoADIeCUYGN/I1wN7IPhr5mjtGrzf0CLC3MtFHB/awsrZV7o5ZWcf1WDnmu3tlSgA8mzHYu4OaXU+GmXOgYsbeyDBzLWbMwcx6pgfA"
    s = s & "aPPNHFTkCWWllXMSbcbGz7ByDa7Myao6lgaAiisTrWbVwkdi/nUNvwiIGM7Ns3Gvv7oWJ4AqG9HpNFCh8Z3mexQnACMuTeVSJ370CYAqaa7eXOr1nVVlvxz5efQfoOfRZEqbtErjd9PmNYCHihs1MwiYT2+cAArIOBFUbPyO2p0AqvxE4MiKU0GHpl8xb8o4ART1qlmvbO4OzY4fPU8AXU4BuOZKQFbB+wCAxtoGQMe0x3td90PbAADQ6J2Ar3RNfXzVeR+0PwF0Xnzo/sr7KO0DAOis3BuBrvz8+vnuf+XrUMNj/a+sfbUTY4kAuLKA72wLO+P7oI8KYWAbADQrlLiGgV0A0PhQ5hYEVi8C0vxQ57ZHbQLAbWLRl9NelX8EcJpMYE/9kUD6BEDzw536HpYNAPWJA85S3suSAaA8YcAI1T0tGQAAYsgFgGpSAncp7m2pAFCcIGAmtT0uEwBqEwOsorTXZQIAQDyJAFBKRCCCyp6XCAAAOQiASdTf8gm8kh4AKkehu7ZxEAK4QmHvpwdANYTAWszvXPxtwAVGftccPqPx10g9ASgcgWbaj4dNO0flX96a3QOcABbjNDCOAF2PAAhCEJxH48chAIIRBO/R+PEIgCQEwR80fh4CIFnnIKDx8xEAIjoFAY2vgwAQU/VHXjS9JgJAmHsY0PT6CAATLmFA03shAAztmyzz"
    s = s & "3WQ0vLf0vwyUuXlnU2mGlXOqMMaV44uWPZ+cAAqJaIzHNbI3LuZI/TAQ5olo/mfR18Ma6QFQ5U6SOY6sZsy6buZcz6QwDh4BjGU14KuTgMJmxnXpJwCMUWh+Hgn8SQSA+90jun615n+IrCt6zmdTqV8iAHBeZJONUK8PX8kEgEoiXuVadwWuc69Ut0wAbJQm5ozoel3urpF1Rq/BXWr1SgWAUwhEL2RkU80QWW/0WoxSrFMuAPBdZDPN5Fp3J5IBoJiUz9Tr60h9TVTrkwwA5UeB6IV0v4tG1h+9Nmep1rWRDQDFEFBeSPxHbY3U6tlL/zjwWZF3kr3MRcwc9yxZ85c5d1ljvkr6BKDw3J25kJkbeKascWStXdZ1R9gEQMbxzmkh8Vr0GkZf7y6bR4C9lXcVlUVcOcZoCnO6cj4VxjfCNgCezVhYtQWcMSY1SnM8Y36VxjOqRACMhoHyAs7YoGpU5/vKXKuOYVS5AKjiyqZ0Ua15KrB6ERDAXAQA0BgBADRGAACNEQBAYwQA0BgBADRGAACNEQCiqr1pptp4qiAAgMYIAKAxAkBYlWNzlXFURAAAjREAQGMEgDj347N7/dURAEBjBIAB17uoa92dEAAm3JrJrd6uCAAjLk3lUifE/zQYgLU4AZhRv7uq14evCABDqk2mWhfeIwBMqTWbWj04h78LUEDm3xCg8b1x"
    s = s & "Aiggqwmzrot5CIAiopsx+npYg0eAglY+EtD4tRAAxc0IA5q+LgKgkSthQNMDQHH/At8Fbopb12nEAAAAAElFTkSuQmCC"
    QR4Marks_Ico_settings_V20 = s
End Function

Private Function QR4Marks_Ico_stitch_V20() As String
    Dim s As String
    s = s & "AAABAAYAEBAAAAAAIAC2AQAAZgAAABQUAAAAACAAPgIAABwCAAAYGAAAAAAgAMcCAABaBAAAICAAAAAAIAADBAAAIQcAADAwAAAAACAAdgYAACQLAAAAAAAAAAAgAEkHAACaEQAAiVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAABfUlEQVR4Xr2Sv0tCURTHz7nP9zBT0dYGqcTh+eMKDjkFri0tvdU/IoiGhoampqAh90YftDU1hAQR5DP8MfQD3BwiCipQzOc9cf1Vmf1C8At3uXzP53C+5wBMQgSA0H3/V694PFV0feY8GPQSABsGsp/QfTM5HJlpl2sJAQSC/H7XAPCRTIahyG4lztev4/FbhWiHEH1XnB9XdN0tvX3/ANAjd4MyTZLdGMBFiyirl8sFJLpXGfMAgPtLmhVd106jUb+s7ZPz4fDCWTI51fv7dtQOrMT5hgawKTRtri7Es7PR8CiqemcD7EdCoTWrWmUJy7KriYT31bbzLaK9B78/M1urKQ4JEERHqqJwpxAN3bJaAPB4E49vN4U4RNNsUzc4PLCsl9VYrICI3lQuZwOA/WmcciyW1hDnWwBPkWJxd8SGpJ/kWtuKkkbG6p3ZZOIngYATEZfbiE0BsHjJuW9471nD6NyBUNUVxlgKAXwjmowhSd/qXtvfDuwX32T0BorVh54j"
    s = s & "eMVOAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAABQAAAAUCAYAAACNiR0NAAACBUlEQVR4Xt1TvWsUURCfeXt3m2wgJ4oWAYksq8Tk9u07DmIKNXZ2YrMWgh+tCDb+Aec/kHRqoYWl3Db2NrnKDzTkNjHqGc6QCEKqgCHk2I+RedzK3Rk8g2CRaXZ35s3vY94swGELJAD8r6b+io1VBb4v7FbLtACKZ217i1ViECT/pDb0vKvLUn7LQPazL/7EQNWqrjdc98pGufwMiQwEmF+R8vyilHcQgKrQi/ELkNn6GYPVVSTfN4QQN0ZyuVspUbMUhvOE+OSUaT4KS6WJBwBEfaAD4+v4+NArKc/xwZrvG8tSXm4pde/19PQo53qEZB+LSh1v9h2oARgN173YdBzzt8ZOrExOFjqv+oIFz+GDUqePCdHca7fnmOCL4xT4OeF5N53h4fqeZd1lZQuzswbnmWhJyhOflHpD+fzjjnI9PsFDze/sbPxIku8IcGlzZmbozNpam4kE0dGtKNoEohfXgiBZqNdTzvsAlIvj7YjIKiDefl8uj3FdzzKz/HZq6uSSlCPaWqWSz6zUbLvYP+TsZvlSPivldde1bwZl5neVStGK45cpQEsAXEiI7rth+JztsoLuxqyHwa8r9TQmGk0AMNe1pKIRRaZA3I7S9CEh7iLRrnYQBLTf"
    s = s & "KvBKfVxfP4JRJClN5wBxbODKHDR6/uXOPDnHinQNAdIBoHpc3HDgBT8c8RPBkMW5w3YTMwAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAYAAAAGAgGAAAA4Hc9+AAAAo5JREFUeF7tVc9rE0EU/mZnNtuWKqIUfxxEJFJJM7tbtoK0hygo/QNkhXrxKh49qlBz7UXw4NmjJAehYntQaIMHQZKGZOuWUvSiFQotLWq3MftjZLZNDaHBiC0i+F1mD+9933vfezML/MdBYRxQBEAOiv9gICsWtk3lOW9Zp8uGcUR2kgPovipKUkfXPYfzuw3idnZ15KEAFAJEpcHB5CHgWuh5j4OuriKNorENRVnpVZRjerlclcJZIGrupmMBWBZ1fH92oKdneMHzJmqqmtXC8Fw3IS9rYbiJILAGXHddkhPImrahNKvJSvfyMg+QEqASQqY+1GoLgtInQ6WSFwix+j2KWBelfZGm9T8ASN629+ToGFPJpCaDG8VUOL9Y5fxsRwRvdT3d3EXj29X19JJhXJpPpRI75LG1rYOdT6V6W4XiyzKTyTBH13MnGCtWOR+Jk22bYnwcRctSA+DR0URiJlTVGzJ+NpPZXUsZV02nj7uGMRky9lpkMmx7DNtFKDL4cqEQgJCPpxIJjRByXwpOl8sMrkuY7/drijKyUq/XEUWv5ABnC4Wf"
    s = s & "m5LPR6rveyFgnO/uNt9tbNySReRSKTV2QK6WVJJVLJnmQ8c0L7S26ZimUeF8bC9b4k5lvmFc/2RZzxzTHP7lmhZ1fTRB6ZoqxJmaEG8GK5XlBnnzCrZDhXOuUKoQQjZ374G0RSb0ra9fOalp08v1+qQCjFLgq2BM94BVq1QK2gnkbJvaAJzFxexhxu59C8OnAhiNSSWkr1lAzJnm+y9B8CIEbgvgKghJYmtr7bnrhkNNF6gVdj4v5G13OP+8FYZz8P2bhLE7bdv8Q7R/IeIXc2fw8pSt/45YUy7Z91e2gX/vR/RX8QPhovtJpvC4RwAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAgAAAAIAgGAAAAc3p69AAAA8pJREFUeF7tVs9rXFUUPve++95kWjNNYpVafySU2oRJZu67naGWCj5qEQRx4eL9A1LBheBSpMVRUHDhQtCF4sKFoNBZuLCI4qIGAkrom7zOr46tnVa7EWOCYJsm79eR85gxM5OkM4koKPk2AzPn3vOdc77z3QHYxS7+R2AIwBGA/adq+rtsqWrGAKKLudyeA4w9/GsQLB913cVBu8AHDdwCSMnRtjXd8/ICsaojvk2kMJfTBxnHjgnQ5RdzOf1SJjPJisWQc87HhBAQRQ4DQOY4Pn32I7EjAlQxXS58//SYYZTqUr6AnC//4vufCM6/"
    s = s & "LGcyo02limUpn4tJ2La2VQu3rQFSOrW9KqVpcL6AiMAZg5UgmJKVyg8l07xPj6L5/bo+sRQEPwkh8pOOs0QEiEwvkZ11gO5izIsQP08JAXfC8C1KTkKMNO13AKiHADAixLgXBM9S4m8ta8sudOEcgHa3ucUCsyzRPvSjUqfqU1P3UoEIECcpmWb6hlIXqtns07EYC4X+/kAXF2B7HaFx9NuiQWK60JDycUepg3GlHa7WdrnLUk5cU+oMxdDBC5YlNutY53ffHz6cuj4+PrRZHKeq6YdyJnOoZppfDwsxJ6LolVgwtr1eoW2T4aAH8NKoEG8OIzbcbPbJk7OzQVccxEqLxU2CrEl59oFUqnZrZORFOk+EOytuOxlcMc39HuJVg7G9PqLnIyqzXL7SbmGP8n0PcXFNCJl3nCWSdqfC25tCRRmadi3BOdwKghu3h4bkY/Pzf3RuBK0UsdKOuO5iCHBmTNeFwZjOGTt2jvbXsjgUCnGr28ofFUJHxPfyjvMbWlbsCV1VtdwxW6k0PcR3kpzD/YYxMbS6asdxltUWOnV1vWWulPuSjL28AvDpUde9upXAGkqdWg3DiiyXY8/fbL9bnUNXyvF7OP8oQPw49LyvZur15db7scETNmBBymOXT5wYrqbTRk2pJ/opfhDMTU4OU9zPx48nW+TXQcxq6bQ+PT0dVhqNk3uFOL8S"
    s = s & "RXOIGKaEeOp2GL6Gvv/uajK59oXjhG8ARAMkZWjb3Gk2+R7Py2ia9tkaYokhTumcl7r2mOYxXa8H3928aTDO33/QMBIIsMA4n92n0ajhLCQSB3KOE7w+QObWeAGKxYiH4UjA+TePJBJHGOIdBPjwoGE8v+GathlVTTPdVOr8pUzmIQpqmOYHzsxMvnVpXwPqRNtDylI+c12pSs00H6Xf3Wz21YHq6DGkbT9gnSgAxD7Q13VbrP+qlJ7UbdtqD3rP3+2Z/sfQ7w/KLnbxr+NPcCOPjI9EmEwAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAMAAAADAIBgAAAFcC+YcAAAY9SURBVHhe7VhtaFtVGH7PObk3/drKtn7gwP0Yrpa09yONww6RVBD8YKA/zHA/ZFOm/lCRDcW5H0v7Q8HNMQUFFf0hiMoiqGxDcbq2gqisGctNmm1S2RisG/tka5M2H+cceS/3bmmWNXdZJyJ5IDS9Oec97+fzvucC1FFHHXXUUUcd3iEB6J5IhEUBqPdd/2OQf9u2ccPoaaG08QLAeUnp5H3xeBEAA1Mb7nQYiYxEWKlqHOB7SukhRYgxNZdbispjWtWm/m1s9AhJYjEuAQh+nD0zREpOACa0VOqcrXwkUvr7LaFmy6vAVuhEONyQ1vW1BEDix/G02sIYI1L+ijLGAwEfGom/"
    s = s & "VxNaCXfEgOFwmKFCVy5ffrldVfceM80vfgwElhIAAVJOZoQ4UwQYxjW96XQ+ZRjPWobxDSroGOm5Nj0v9ApUABU9HAgEmlQ1XpRSaWKMcSFOzUq5wZ/J/H4JwO9rbZ0BgLbGQiHayNiLKqVwMZ/fYiSTu5Fm18Vi3MuZC20AiQKQR/r7/Yuy2UQzY6umOM8phFBGiJzlfI2RTB52jbQM48vlqrp+MpfDNVjsGQrQc28icRr7xBBGrAoWNIUwiQcB5OKrVxspIfFZIUQzY/5mxpRZzjej8sPhsA+L1k4XId69kM8XKQDLS8k7VLU1B/A+AJBBZ001LHQE5iChaf1NjL0zI2W71tWlQSxmFzPqvgeArQPgCcP47C5FeW6KcygIcaAg5a5eyzqAa2ot7JpRQpWAeewKOqLrHU6BXnMYpgiuT/b03D0RDI6kTXN9zQdXAuZpeRPyAnuf01+cXPcMNAgjgxtcAz1vdoECSjtjqVfng92sML8dlA5r1WTYe52I4dl2ndwuxnX9/iO6/qYXOTIatcngiK5/+5dpfnW0ry/kZd98SIVCK1KBwNKyLn4DrrEQLkTLE5r22FHD2E8I+a1NUd62gsE1dmjLZpprEYtEGBkaEriuhbEnFUqfJkKMpQxjf7q7e1k1BVy4UcJh75hp7lgkZUr4fFuxkEfC4TnzVCmu02g0SgY6OiSh"
    s = s & "9K1livJ4AYDnhRBQLG73xAbF4nYUNl0sZhVCcGxY4SsWp1Futf22EwBkwjSf8BOS8FP6+qwQiyghL1i9vZ0Do6M4T1Wk/OsP02mCMwkH2HqFc0mkZBnORQNjDycN4wHsjG6BucCI4fOEaW5oU9VHp4XIAYBqe12IzV0TE7mRkZGqvSYSi9kNi+Xzf+akvJjjvDArZX4xY61A6StOFOY3wJkaaTCR+CnL+R/NjIEkhLUpik8CvGGHOBKZE76B0VGBz6kQuRkhjrdQ6l/s8/myQhzWk8lf0GsPjY7ivD8vUEF0Rm86fVYA7GpiTAEpxbQQ4KN0m6VpK1FOpVvcXKuc7kcBhpoZYwohp88WCjt9Ur42CEDGY7HyidH+X7Osr+PnzweznG9jhJwDgA+wEY2EK3utEpw0IX6//6Mpzs+1K0oDAchTgO8YY8iM3il1GMCXMIyN6dWrl5XToivI/VtOu2NdXW2pQECt5vVKcKnU0vUtfweDnx8LhbpLycJNYfde7ekMFOry8j5NW1K66UB3t20grinl8ttBuafn6wvzRgWVdijQTrN4IHDPCdM8aZlmFJ8nDOOlk8HgmYSmPVWqsCPUe7grwKVtu6s7PcYyzfBR0/wYlyPVp0xzB36f9yB3pB03zVUM4Gc/pSuyQgCXcl8jpWu5lKAQAnkhhjI+3+698fjUkDOs3U4USnqD"
    s = s & "fbdIGMbzjYR8iMV9qVg8SKTs7lTV5Wfz+U9vSnFueMZCoVYp5UEVlee8wIWYlEJEZzmfQOFZIfLtqhr1FwoP4vy+Z4Hu2ZiWKN8yjJ2divLJjJRCSIk3OktKuQGn1wbGNt3UAKS2QQAIrVw5TaQczAkhOlVVQYbBuR4I2YgvBVoYUydzuVd7LWs/hhtH5IXwPgQC2AwJE+LgVLF4Zglj/mnOM1LKXXoy+XOG8/damYc6diORNIyB46b5g6VpS9yuiHUwruvP2IV8KzTnES7vj2madrKv75Cl67td0jjV39+YNM1NnkRVauNl02bVblsrSs/GtxxeZ6sb4PD9nKLHZzcb8hYSlRzoDp8Lec6dRs0vv+qoo4466qjjP4t/ADgywnNg4sJjAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAAQAAAAEACAYAAABccqhmAAAHEElEQVR4Xu3cW47jNhAF0EmQ7QSz/2UMsqAEwkANt2JLJMWi+DgHyNfYtFUqXpWctn/8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACAav6othK8+Ofnz39zCvL3r1968QGKTojcADgSCG382eZlgB4JAFiYAKA7xv92BAAsTADAwgQALEwA0BX3/20JAFiYAICF"
    s = s & "CQBYmACgG+7/2xMAsDABwO0v7jAuAbC4/Vt7d7+9x5gEAF+2EHgqCNz/P0MALOzTZn8qBGqb5TgiCYBFXW2OJ6eBGtzapBEAnLoKit6MHlytCYAF5W7q3MfnqnX/P/stTQQBsJjSzdzzlTXlvZUe9+z+mv0AqWvbSClX7JTHbO5uzLvPX51fBV5I7c2SusmjlBzP0++5N24BFlGyWa5ErJkiZeR/Z9v8T73nXpkAFhHd+K2urLWOo9X77Z0JYAG1Ns2Z6NcovepzTgBMLnpj7iKvqBHHELHmiPxfgImN3uSjv/8RmAC4LeLq32Lzt3iN3gmASbVq7ojNv4lal+8EAEtrFZS9EgATatXU0Vfp6PV3rerVIwFAkVabs9XrrEoATGblq9kdq9ZNAExmu2JGXzWj1z9q/XorEQCTigqCmTfjilOAAJhcVBC0NnPwPEkALKJGEKywCVebAnwbcFEljd5DAJS871Q9HF9rJoBF5TZ77uNHUmM6GpUJgKSrak8BUGsK6OmYniIA+PJpY/W4Ue6EQI/H8xRfB+bLvjHubK6e2fj/ZwLgoy0Iet40OUHV83E8SQAwrJQAsPHPCQCGNtLnFj3yGQBTccWHxaTcCgAAAAAAAAAAAABAY/7MlUh+E3AAWwgIAiJ0HwArN/7x2AUBtXX7deCVN/6VvTa++spd3f0giB94+O1THd4R"
    s = s & "BM/p/WfTrnQzAeQ0PN+91k4YtDFLvz4+AeQUcpXmzqnJJ6vUqrXZJtRHJoAaDc45nxPUNWvPNp0AahRx9itbjRr5nKCenPMxYm82mQByikgME0G6lfo1dAKIKuSISZsiql67WetWS436j1bjkAmgRiGhlZX7NWwCiC7qaEl7Rb3ai6r5SL0ZMgFAz6I2/ojCvgsQnYIzncToY4k+F6OJrkf0+awpLACA/oUGgKS9Fn21iD4Ho4quS/R5rSU0ADg3SpMwr/AAkLTPia796KLrM0LAhwcA743QHMyvSQBI2vaiaz6L6Dr1HvRNAoDvem8K1tEsAFZP2paiaz2b6Hr1HPjNAoDfem4G1hP2XYBPojdAdJrXElWHUY6/R1HnZNfjuTEBPGRrhh4bgrU0D4Dopo9O8doEQT9W7M2pvg0YfQIj7e/9ToCNfPw8o/lnALs7jX40Y+OX1GfGOjyhpPY5ejpPQ08APRWytu3Ychpx5lrMosdz9NgEsMlp8Fc9FjJSSp1Wq0m0lJqn6vncDDMB9FzEaFefD6xcm56NcF4enQBSpoARitja8eqkRjFKp4CRzke3E8BIRWztdSJQpz6Meh4enwCOU8CohWROV1PA6P3azQQweiFZyyz92sUEAD17nQJm2fhAoqvbAAAAAAA6VfODnZprQUvNfxCkB/uGrbFxa64FrS0XAMdNfycE"
    s = s & "3q11Zz14daeXUp+7VAB8KkpqsVLVXo/13Jksc567zF8CpmzKnL/yqr0ebD71VWpvvnv+2XOXCICUzbq7KnTOWqlrwtnm31z1Zenzp78FyN2wZ4/PXWtX+jzWcdUjUf8+9QRwVbQzx8S9s5ZJgE9K+uq1N3Off+zraQMgtzCtpIxyrOFOj+b+aOyr1x6cMgDuFLYVQbC2p3t077/pPgOoWdjITVrzfTKWmue+tEf39zBVANQsbIv79oj3S7+2813znJdu/t32XqYJgJqF3dwtbqraTUGfavfnp3v6XFMEQGRxW4VB9DHwnIhze7xAlV6whg+AFsVtEQKlJ5B+tZ7uSnpo6ACI2PxnSgqcImpdnhPZmzX7ZegAqFmIXcSarOepPsp93aEDoMVofpRb4Cu116MfEec2Zc2Ux+yGD4CaIZBauNTHXam1DpReqKYIgJohkKp0827P2/9LfS3GVdon79Rca6oJYHenQHeemyPywyH61Kq3SqaAKa9CJZus9CTlvlbp6zCP3J65O+Gevd40twCvcjdZ7uNLXsvYz6Zk89911t9TBsDdxMx1FSBX/846Snqh5DmpprwFeOdT8tYqbvT6zCd1Gojo0X3NaSeA1o4nycjPlWPPvJPymFT7Wq9rLjMB7F5Tt2ZxX9ePWJe5mSAb+1RweNL+BSL9CQsTAAAAAAAAAAAAAAAAAAAA"
    s = s & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADOg/p2p0az6+SXkAAAAASUVORK5CYII="
    QR4Marks_Ico_stitch_V20 = s
End Function

Private Function QR4Marks_Ico_pass_V20() As String
    Dim s As String
    s = s & "AAABAAUAEBAAAAAAIAAWAgAAVgAAABgYAAAAACAA/QIAAGwCAAAgIAAAAAAgAAUDAABpBQAAMDAAAAAAIABkBQAAbggAAAAAAAAAACAAJgkAANINAACJUE5HDQoaCgAAAA1JSERSAAAAEAAAABAIBgAAAB/z/2EAAAHdSURBVHhe3ZO/qhpBFMa/2R13zfoHX0BI4iSGGMEiKQxCcrHzFqbRFDFXbPJKQmqrQIKPIHhLdUEbl63sgzGIuu7OzIbZRUPuJZI6H5xizvmGmfnNOQQAGo1Gs1wuv+acS0qppnJ/08njOM50OBx+QbPZfGfbdniSlDIUQob8Tqicqp20XC7DTqdzozHG3lQqFWy3W38ymQhCiNA0IvQ7oXKqNpvNxHq99ovFYsgYq1PDMI6HwwFvr6702XSq9/t9vLzu4cdmBz1Bo5eIgCObteDefsPHzgcw9gS2PSOmaXqUxMJ+t4vMnnfEz4PE9y2HbpIoJ30BmQhxPB6j9X4fewEQGgQBkskkxuMxXNdFtVqNS08f3Of4rIcXpefI5/NIp9PwfR9n4pZlIZfLXfqASMqTSqXOPqrrOjzPQ61Wg23bUAxeXfew3ux/M+Ac2Yxi8DViUCgUMJ/PYRgGqKbFl1AgTww2EYMAuhkfJH0OSeWZgfJKKaPa/8CAEKJaNAJ5j4ERMxBB8AcD5RVCQO2lnHPT"
    s = s & "sqxwNBqJxWKBer1+sQ8eP3oIxpjIZDKa53lJtFqt947jnIfkX7VarcJut/sp6tV2u31TKpVqalQTicTFcQ6CIKSUEtd1J4PB4PMvCkxoFmIvN2QAAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAGAAAABgIBgAAAOB3PfgAAALESURBVHhe7VUxTFNhEL77///1NSXBPJxYSGxEW2mFJtDNgUVDmLqS1MWwGAcXTZx0ctC4MSJhIGExJCwkDrSLJtQBFhNa0xoJYgIMOAj9eb73n7m/tjZqMRbjxDWX9L13991/d99/hwAgAMAAwAXP8y4hIhERQhfCvlJK3N/f/wAAFQBAC5TNZm9NT08/GxwcPEdEbGj1b4T9mr5bW1tH8/Pzj4rF4lPGiM/MzPh8bCIKicicUhmDFhcXqbe3d1R5npfIZDKOMcYIIbhcLQmC0NYOqHMuAgGUku0GnHo4PDws+vv70wIRA601CSGwWCzC2NgYjI+Pw2a5bB0jrE5nZZvt7Y8wOTkJmUwGlpeXORhqrVEIEaggCNBxHDTGUD6fh52dHXuau3duw/MXL6Hw9jNIR/6SBJ880F/hWuo8PHxwD1ZWVqzf1NQU7O7uQjQaBcZWNhyibZDWupXq8bGGL9pA+VMdpKt+H+DIh6sXCXxdb/n5vg/GmB8k8TzvRqFQ4L6YpaUlisfj"
    s = s & "lEqlqFR6873vf5bNzTJls1kaGBigubk5S5aNjQ1KJBI3bQZSNpqUy+VsLfmZ1RCBOaHBLAIREonLUCqVbAW4NO2YNkC7RCKR1iPa30k0an5vSBO8XSwtwzC0735mEd81KVixgzauapNFIyMjTRa1MBWDK6VsY/4li1zXtUHOWHTGou5n0f9jUV9f3/XV1VW7ZJqzKJ1On3oWra+vUzKZzCsiUq7r8rg2uVwOJyYmwHEcO4uCMGzMopMWjgA7i9bW1qBer0MsFrOX1nVdMsY44vDw8H2lUoHv2yyMRqNGSsmLzCgpTURJE3E6K9uwLSKaWCzG/0PGqlaruLe39075vl9eWFi439PT8ziZTHJGXS19Fj45b91qtQqzs7NPDg4OXvGwZOUijA4NDV1pDr5uhUtbq9VqWuvXjP0Nx5bGjXDNKx4AAAAASUVORK5CYIKJUE5HDQoaCgAAAA1JSERSAAAAIAAAACAIBgAAAHN6evQAAALMSURBVHhe7VdBSxtREP7e7hpaikiVQku2WUgiQqkl4NGDv0BoQ3+B9eChFK2HHkQhYPDopZBi/oT/wIBQhF4K9uDFHGqjSYoItiLZfbtT5rm7dDWW7TbaSz7YfY+F/WZ2Zt7sNwIX0AB4/n4EAPn7XkMAOPFt8Z74poyn0+ni5OTkO9M0LSL1nK9egjRNo2az2drZ2Xm/v79f"
    s = s & "9W0Dpmk+L5fLdH5+TjcNKSVVq1UaHR19HXydXiwWP0spPSKyebVt2+t0Omp1Xfefrt+5fBsOEbkzMzNNAEMG3yzLSuu6LlzXNYQQYmBgIAw9EUGIZNnwPA+XuaSUOtvK5/NcayY7wAgKEJqmoVarYXt7G4VCAdPT08oJj+JXpios0Z2L4X8Q21TFPrywsND2c+9VKhV+GF5LS0uJy6JS+dCNi1NN5XLZBvCEnR2en5/fW19ff3B2dka5XE60222kUik4jqO8Pfz2FR/bg6g3fkJL6Soi3cCZIkkYGUrh5bM7yOWyaLWiXPV6nTKZjFhdXXWWl5cLQQoUXNdVRjkNbIRXKSU8KfHlsINPe6fQ7xrwwoRFoRywXWQe3cOLpynY9lUu5r+MSApKpVIkbLOzs4lTcA1XJAVXIrCysoJsNoutrS1MTExgbm7ur4uQoQt05eIo67oeCUIYAT7znqcc7Am6cfm9ICxCbsMRXC4wPstJEYcrkgJ+gcNzk32Ai/qPRdjvA/0+0O8Dcc5uXMTh6veBvh64Isn+lx5QGov/1bfYB0JdN7K4uPid/923oQccx+E5g9bW1libPeVjeNpoNI6FEPeFECwYDF9IXCgbXU88FwRRDfoBzwOGYSiBcXBw8AMADydAPp9/tbGx0RMVFAebm5s0Pj5eYtvhcDo2NvZmamrqrWVZD4lISzoN"
    s = s & "XQdfZXtHR0cntVqturu7yw6oKThwhGM+COBx3FabEC0Ax8G7vwAvM8omLbtXJQAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAwAAAAMAgGAAAAVwL5hwAABStJREFUeF7tWktIo1cUPv8jidIWpBjEUq0FE4mPSAiKLoMPnDpFUVIqFUF0pcVu3FhailMQURe1KJQpdNVqF8VREBcNIjKDG6vBBxMHBtHYdpFaqEkZk/yPW8419+9voh0zapsp/wd/Hv/j3u+ce865J+cEQAev1yvov2cikjlyOpI8AKher/fV7e3tJkmSHKqqZoQMPM+DIAhHVqv1x7W1tV8BKG+C5JgAlLzb7W7lef4Lp9P5ls1mow9mCoLBIPj9/j8ikchnu7u7X6qqitaiaEtSVVV11+PxEJ/PRwghUiYefr+ftLe3E6fTOYSKRXPCFeCamppeC4VCTyYmJvI8Ho+iqqpICF2hjIIgCOr+/j7p6enhI5FI6cbGxh4laLfb3+vt7UXNy7IsE1VV8XPGQZLQMIg0MjJCiouLR5C7iC/xeNxhs9lQ5WeOwZ25Bq6CoijUF9iKCMLtBiqcj3HAIIJzM19kvEpKSgjP8yWaAOjAHLuaABLGU6JIZdTAzt8GkLBeQYw4E4QhwZUq+8Iww0iGw2EYHR2F+vp6aG1thdnZWSoUXr9pH2Ekl5eX"
    s = s & "obOzExoaGmBwcBAODg7OWcCFKCoq+nRsbIzaF9qZoigkFAoRl8vFzEp77+/vpz6C98iKSiRZJRJ7x89XPRLP4Bg4FmJ6ejplvry8PLK1tUWvx2IxynFubo7Y7fYfNGH0AiRuIt3d3XQwi8VCBEGgh8lkoufm5+cTDn5zzr63t0fH5nmeiKJI58O58Zzb7cboojmxXoDzBg4AJpMJIpEILC4u0qWLx+OauaD54Llvv5uFlpYW+ObRb/DT02fAWwRQ0wy7PMeBKqnwxusCfHL3TZh78EAbX5ZlqlwWQDY3N+Hx48dQUVGRYkEpAiBJfBAHuczOT6NROtCjp3/C9w9/B/EVE8hqevuGwHOgRBWoKLJQAU5PT7UokwzkgYq8CCkC4I05OTlQW1sLS0tLYLFY6DkUDCMECtbybjMd66sPCuF+19vXCkiqcpZvvXPnDnx+7x7Le6hTYwSUJAlNHEpLS6lik8N4ShRiUWZ8fBysVivEYjGqARwQPzc2NkJXVxf9bjaJIPLctQ6z6YxsTU0NDAwMUAUhUZwTyaPJTk1NQXZ2trZH6JEiANu0UOLV1VXo6OiAgoIC3DxgaGgIFhYW6Kpom11i97vOO46FQkxOTtLD5XJBYWEhVZbP54Pm5uaUPYIhxYTo5sDz9AGHwwEzMzMQjUbBbDZrG4t+M9Pn4y8MjtNWHlcBD5wzKyuL"
    s = s & "Dsn2CLZL/+MKMDAh8CEcCL8zx07atG8MLIAgcE4kziLRZbhwBRjY0urzk9sirwcqivni836TXCpAJuRCDMm50HNNyMiFrpIPGbnQWTJn5EJGLmTkQkkwcqEXgZELXQIjF0oTyXUhIxcy6kJpwKgL6X+FGXWhNGDkQv+XXOhcYfMlqQv93eAghIgcx10oRCbWhTDF4TiO9rroT0qTyXR0dHREO5bnShaJPjGrUie3m24DrHiLcybXhBiPYDCITZFfNAHy8/OX1tfXnwUCAYvD4VBlWeb/jQJWOkDy2PgIh8PYy+YsFsssfZ7996CysvJDbCIHAgFsu2A/U86gZjflcnx8LPX19ZHy8vKvUcGs0Y0QeJ5XysrKPs7NzR2uq6sTsRp92y3VqwK1f3h4CCsrK9j0u9/W1vbR8PCwRLurukHo/yWqq6tLT05O3uc4zoHXVPXcPf8FsG+GQvxsNpvndnZ2Hl5K4mX4u02iNawp/i/esT9Eb8ZV8gAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAEAAAABAAgGAAAAXHKoZgAACO1JREFUeF7t3VFu4zgWhtHOYHZUr6n11JpqPclrrSkDoWHAY1RkyhLJX7rnPDdCRlf8Iqdi9z//AAAAAAAAAABX8TbzG3l/f/+auT6k+Pz8nHIWhy7qwEObUUEYEgAHH17TOwRd"
    s = s & "A+DgwzF6haBLABx86OPoEPzn6G06/NDP0efr0CeAVzb38fHR72rBCfz8+XPzLo96EjgkAFsOvgMP67YEYW8Idgeg9fA7+LBNawj2RGBXAFoOv4MP+7SE4NUIHP5LwHsOP+zX8xy9HIBnP/17bhqqeXaenp3H77z0EmBtsWcbBfZZe0mw9aXA5ieAV0sD9Lf1fG4OwBo//aG/I8/ZpgB49IcMaxHY8hSwKQDfObJIQJsjzl1zALZUBZir9bw2B8BPf8iz9ymgKQCtNQFytJzbpgD46Q+59jwF7AoAcG4CAIU9DUDL6wgg07Pz+zQAXv9Dvld/D/ByAIDzEwAoTACgMAGAwgQAChMAKEwAoDABgMIEAAoTAChMAKCw/579e397e/6/Nvj6+jr7t8kkV7+/ThmAlqHcu//vxYBnKt1fpwrA1sH8ze1rCAGPKt5fpwjAEYP5bthCQOX7K/6XgD2G893LA+qpfn9FB6D3cG5GrUOWUXMftc4rYgMw+qKNXo+5Rs979HqtIgMw62LNWpexZs151rpr4gIw+yLNXp++Zs939vqPogKQcnFS9sGxUuaaso9FVACAsWICkFTFRdp+2Cdtnin7iQkAMF5EAFJq+Ch1X2yTOseEfUUEAJhDAKCw6QFIeAxak74/1qXPb/b+TvFuwDN4+/XnDNu8lK/fPy71/cww/QkAmEcAoDAB"
    s = s & "gMIEAAoTAChMAKAwAYDCpv8dwPKpvLP/GGJN66cG+zfpTFe5v3rxBACFCQAUFhGA1sfs0VL3xTapc0zYV0QAgDliApBQw3tp+2GftHmm7CcmAMB4UQFIqWLKPjhWylxT9rGICsBi9sWZvT59zZ7v7PUfxQVgZgTShkMfs+Y8a901kQGYEYHE4dDP6HmPXq9VbABGRiB1OPQ1au6j1nlFdABGRCB5OPTXe/69v/5e098M1OJ2EY9801D6YBin8v11igDcHDEoB5/vVLy/ThWAxxAsWp4KHHq2uL9frn5/nTIA9xxuerr6/RX/S0CgHwGAwgQAChMAKEwAoDABgMIEAAoTAChMAKAwAYDCBAAKEwAoTACgMAGAwgQAChMAKEwAoDABgMIEAAoTAChMAKAwAYDCTv+x4Ff/3Hbmuvr9dcoAtAzl3v1/f/XPeWe/SvfXqQKwdTB/c/saQsCjivfXKQJwxGC+G7YQUPn+iv8lYI/hfPfygHqq31/RAeg9nJtR65Bl1NxHrfOK2ACMvmij12Ou0fMevV6ryADMuliz1mWsWXOete6auADMvkiz16ev2fOdvf6jqACkXJyUfXCslLmm7GMRFQBgrJgAJFVxkbYf9kmbZ8p+YgIAjBcRgJQaPkrdF9ukzjFhXxEBAOYQAChsegASHoPWpO+Pdenzm72/U7wb8Azefv05wzYv"
    s = s & "5ev3j0t9PzNMfwIA5hEAKEwAoDABgMIEAAoTAChMAKCw6X8HsHwq7+w/hljT+qnB/k0601Xur148AUBhAgCFRQSg9TF7tNR9sU3qHBP2FREAYI6YACTU8F7aftgnbZ4p+4kJADBeVABSqpiyD46VMteUfSyiArCYfXFmr09fs+c7e/1HcQGYGYG04dDHrDnPWndNZABmRCBxOPQzet6j12sVG4CREUgdDn2NmvuodV4RHYAREUgeDv31nn/vr7/X9DcDtbhdxCPfNJQ+GMapfH+dIgA3RwzKwec7Fe+vUwXgMQSLlqcCh54t7u+Xq99fpwzAPYebnq5+f8X/EhDoRwCgMAGAwgQAChMAKEwAoDABgMIEAAoTAChMAKAwAYDCBAAKEwAoTACgMAGAwgQAChMAKEwAoDABgMIEAAoTAChMAKCw038s+NU/t525rn5/nTIALUO5d//fX/1z3tmv0v11qgBsHczf3L6GEPCo4v11igAcMZjvhi0EVL6/4n8J2GM43708oJ7q91d0AHoP52bUOmQZNfdR67wiNgCjL9ro9Zhr9LxHr9cqMgCzLtasdRlr1pxnrbsmLgCzL9Ls9elr9nxnr/8oKgApFydlHxwrZa4p+1hEBQAYKyYASVVcpO2HfdLmmbKfmAAA40UEIKWGj1L3xTapc0zYV0QAgDkEAAqbHoCEx6A16ftj"
    s = s & "Xfr8Zu/vFO8GPIO3X3/OsM1L+fr941LfzwzTnwCAeQQAChMAKEwAoDABgMIEAAoTAChs+t8BLJ/KO/uPIda0fmqwf5POdJX7qxdPAFCYAEBhEQFofcweLXVfbJM6x4R9RQQAmCMmAAk1vJe2H/ZJm2fKfmICAIwXFYCUKqbsg2OlzDVlH4uoACxmX5zZ69PX7PnOXv9RXABmRiBtOPQxa86z1l0TGYAZEUgcDv2Mnvfo9VrFBmBkBFKHQ1+j5j5qnVdEB2BEBJKHQ3+959/76+81/c1ALW4X8cg3DaUPhnEq31+nCMDNEYNy8PlOxfvrVAF4DMGi5anAoWeL+/vl6vfXKQNwz+Gmp6vfX/G/BAT6EQAoTACgMAGAwgQAChMAKEwAoDABgMIEAAoTAChMAKCwlwPw8+fPwpcNsrx6Hp8G4PPz8y3rWwVaPTu/TwMAXJcAQGG7AvDq6w7gOHvOYVMAnr2OAPK0nNumAKzZUx9gn73nrzkALTUBMrSe1+YAeAqALHt/+i82BWCtKkdsBmizdt5af/pvDsAzIgD9HXnONj0BLLbUBRhr6/l8+c9839/fv9a+tY+Pj7HfOVzcs5/8Ww//rpcAzxZ7tlmg3bPz9Ow8fmfzS4Atnm0aeK7nOXr5JcDNs5cCN14SwDatB//Vn/6L3QFYtEZgIQSwrvXgL/Yc/sMCsPVp4J4g"
    s = s & "UN2WA3+z9+DfHPIEcG/L0wCw3VGHf3H4LwGP3Bzw/44+X4c/AXgagOMdffC7vQT4Gy8L4DW9Dv7QANwIAbTpffCnBOCRIMC/Rh14AAAAAAAA4PL+B1JH6YuF/RPJAAAAAElFTkSuQmCC"
    QR4Marks_Ico_pass_V20 = s
End Function


Private Function QR4Marks_Ico_vien_V20() As String
    Dim s As String
    s = s & "AAABAAUAEBAAAAAAIAC9AwAAVgAAABgYAAAAACAA7wYAABMEAAAgIAAAAAAgAGkLAAACCwAAMDAAAAAAIACqFgAAaxYAAEBAAAAAACAAPSQAABUtAACJUE5HDQoaCgAAAA1JSERSAAAAEAAAABAIBgAAAB/z/2EAAAOESURBVHhedVNtTFNXGH7PubeU29KPqy1YKlEKS6EOCiaigm7BbpmJbu4jlyxjJi5O8SNuiyRTwo/SuM24MCGbY9XppjXG2CpmwlyWbinKZBrmR6LyUZQKA1ZDFdpebEu995hbcWFb9vx5k3Nynvd53+c54PP5nm9ubv7E6/VuHh4eZgAA3AcOZEjVbrdjqT6DmwOKkH+eofb29s8AxKBCzjwI87wtGolE9Drdc8Yc9bvFxSsnThyue3u+UaXFxrpTK4upCQAR7HbAjgZCACGCOju73hHl8nU589mvA4PD2snx0JsYE394IqoQVK97EkM7fHM1DJucuhW8P5XrWmbbd7qiLLcbQAAAglBjY6NObzTujE1rVfF4jF2QX9Cfs6AwOtjV8oIYctlompdPJs3kYTgWKcobz0xCMh5Dlc6q9U0fY4ySiKZlUP9B7dqygo4dCjVfgRWUUm5Y/fP9O8w8W97n1t7bQMLH9ejPVSUhw+JXvPy9ljeUSk26mDav7cNjpzn0/XWijXrW+jF/Q59bqhcz"
    s = s & "yAAuMk/B9btZEBgAQnRWpBkaJSXlg6ibz9+0MPe3niF/03IijBZaaw5tozWBH19esbRX2z8STfQE3+PH+zxs05GYePCLv+D8JRXWxuLiklWxR9MUw+iohYaKFzWHAaAr5cyWb4GeMyd90t9bOnG1L5iZLmtJ21cbQadas/BYiAFDlgAJAfl7xh1n+WmeSVBFRwhZjBsaOjDABdHhABFJRL9eI9bzx9/3Bu/+oltamn9RJoRx4IEpaVmkMMrGfOaH05mgzBHDjHr5Gee9r2ouOtBjMhMOmhAikfT7jt6JgEyjx9kbXVtr1n8H6Cr0jYi6P1qbN6kSV6pYuFkyOjpgveAAlEpAqjUQGiFEdrcQJlvHMiq4TG5c/vLg7x37DStstZ8WGFEIAPaeDZBvcNf+11gV6wNAScl/APRUhJQq8BH6B+cGz1svseTE3vTknvpysnOXa4PUieMsabPj/G9gADtAJXrc4K3YU1lujvv9iBob6RfKCzybEZIRi4UTpTHdbjc1M+5/kbpAFHT+5Ny+pXrJo2suNWk7uebc/z6YhaerAACOA8rjAaGt9WjZwM3uuku3eMaUZ1BazOZDSqXyHMdxkZnNPTMghb8JUt/YzVFVVR5BzmRAfd1HhWp15qvRaDjbZDI5q6ur+yRF0tJnK3gCZySBRH8PsP4AAAAASUVORK5CYIKJUE5HDQoa"
    s = s & "CgAAAA1JSERSAAAAGAAAABgIBgAAAOB3PfgAAAa2SURBVHhelVV7UFNXGv9OcpNwA3kC8lIIoDwrgW54LD4oj6KgWFYxW1vttNtOH7PV3alb3Drr3gTt7NaddMZlYDpVqbXQVRAX2ZbK2t1AfRFIkUUe8gpQJAGMGkISQi7J2blx6aKu0+7vrzvn3POd8/u+3/f7AGOMysvLFWVlZS83Nzevg/+gtraWvfRNURTrv+s72VptFqHVUsTy9ScB6XQ6hWF09LjJaBxISU4WsBCyOGadZQXFBQNVVVUHZTLZP3JycnTMhUql0v1oIIoCFgDlXVar1Z5H91F1dfX24KCgfbl5eTmNjY2BJI/3vnXOluX20F/5kr67eSRpXBUYWBSXnDwGAKiiXP26LIwsCAmP7zZMJZ4o6YicADXyBmZYZWer3AAIL12Eurvbo2Yd+LQoIPj02ujwLwQCgbHx/PlN3f29nygyMst6v+0Si/0lmUrlzhIAEJ898fx1p80YFSDmYCfmTdpgo7ZVH1ZRVbFnFCE0s8RoiQ1ialDX8Ld6Lp+fwSNYXZOmKVZu0fZjEuy8q+/p2U8KEXWrvV8ze9/kmpiRDAaT9e/yJBtuczghUp7lsK8bz4KHn0KvjsvtXOSkVrRZtpxVK5GLqQ9zCWKo7N27NyM2Pmmd3eEzizisOA7LuTkgPLY9Mz3lpsk4"
    s = s & "msLB+HbPl2+8szpiirfovI9n7KFoEQTQNxU6II9VLEQKNUkGkx14gmxY4KWfDnyKKs1LQtPM470MCIKDO3Ufr71+/eKvo1ZwQ+6Yp54hxQvklDO9PW397qu3DXR4zML+3PiEb4SDI0JkOicEqU0ELZFgCVn/wShpGTILWFR+1yAHEmUSAGn617dm3nnt7dd+Mk4gBNByWbf9+IdHqwvll8lYkR2C+HMQF43d9vn2NIu1Mm54KpN/00oTIh82dHwnBhaPBeavSRwjn5bYrKW2YcvJX8VI3wwVBQtmjfe64hKk3+XZLdpiADjmTdHRI7+jwtFFVfuVkXmbNJm7a6uHbRi4BUnhCzhF7kBmBw01DYEg4tFwn9wMoRE8z8JQI96U4YJeM/veqebQ1JqaPqZXTPX1TVumx/Q//cUvSytJkjQwKRI01ew9kRf/l5JrfRY0Ytlhtnp2uW+1HAoembBgsR8Bv3nVgriSBXjvD/6wPtUPdjzLB7bHAEEhdjA5xGB0HSrMy9v3FaMgtRoe6gVCNwSJHDbvuY4WBxJKSNzfOyRaFXgYa0qHgarwh5k7gBRpdjACgFTqxHPuCGgbiGuT+ZGuqz0EafYIPCmpkvteNdbVodraOnZv7wwCeMbDqIhIXwNd59rDPpj2bP39jIFGus4x7oYX+sHP34kP7rmDL7dLsU7HgV4TDWErXJ6E"
    s = s & "GA/613h0c/SOg3NS83iwPzv7VH4+6qOoYUaWyzq91dtrBELIiTFWNTRn9ZmHdMfEgrIVLd9KsMEY7BGL/cFmuwttl6OBF7jBI0/s4EZw/gkj/TbVdLcOLPN2YPmczNfpLlWlpeWVAzApetguWExDIISgeNPTtWxHv5nPpdG4bSPuvPfKq386n5R2dSwxK2DlqvU5xW9nkEHFR0bv7rC4OQj8Fq7AeNc1e5zworyp4cw+hICtUqkf8zxCpVJhtVqNT/+135/HcnDFvhwwu7rYz2XHFH52XFOHEJo/yxyjzgAg1o1L2q6mhAJndn/bhedXR7WudTlosM4t/h0APCrV457qbTSEEG5qMgsvNr/Xwbedi4la6XFfG4lmB4QptaW/PbB/hQTd0Ov1HIVCsQgAXiM7eW4gKpCuf2PO6rJm5lOayEjkZMxwaX8ZmAsAkvZj3ws1R2/2nApyb80VuDdtDKAvnQnHTQ2HbmCMI5gDGGNvSimKIp44AB4BwVhrSclOdp2GsIsvHNNUngn4ZHBiwv3pu0DMWs2uP5/6Mvl6p+hDjPEeJl0YY0AILT4YNi3eQaRWtzLq+d6iHwOTJoaeXjsZsO3nu65UHhDj1kopvWaNCL9QEuY+enjbfHn5pwpvKZZNtx8D7wuYGlAUxVZkh5mfLXrrj08lFuCTXziJ2FAW/fGBO7B53W0fId/p"
    s = s & "y/xaVBT6/Sj9v8CwYF6HMSY721pe2r172/j591fjto+47rJD2brhiYkCNvtB7OXz+ofgNbtH4FVCbUNngtVQfWRsfHLrtT76s5jYlVl+fJ+aPS+++LlcLh94gmL+Z7CH8MBTlCylss4NiANDhonics2RdZPTM/FpqYotbpqeFEsktTKZTFVYWGhdkvkPMXkMXjnCgxoxwBj76vVtGUqlslCj0fxscHCQ92OC/hs9URYfnWDBcQAAAABJRU5ErkJggolQTkcNChoKAAAADUlIRFIAAAAgAAAAIAgGAAAAc3p69AAACzBJREFUeF6VVwlUU1ca/u/Ly0oIgYQQIOwEMGGRCrigUiq22o4dLQO1trhMT1E7rZ62M12sY0Jre45Tq9NWx+K0gm3BNtE6VUcpaokoUBEQhaAighDWsCUQSMjy7pwXwdaOtPY7592893Lf/f/7b99/EQBAY2Mja9++fWKpVMpWKBRjmZmZRvq9RqNh6PV6nJeXR9HPGGOEEHLf0sPUO61WS9D3en0WzstD7rkPCoQxZlZVVf1Vp9M9z2QyQalQGgNlgQUmk+lEWlpaDwCg3NxcQXJyMqe0tHRAoVBgtVpNa3JXiZ8BqVQqt4a/MuceII1GI2Wz2RUkSZb19vZ+GRsbO2doaOhFAhHsnt6edWvWrCndtXPn/viZM5cihDZlZGQc1mg0rKys"
    s = s & "LAcAArVaw4yK4nkkP/aESy4CG0LIjjEgtfqOIjSmLHg/oPz8fH+JRHI6Wi7/XBEbu5vecXFxsUIq9d/V3d01j8/nH2ez2XIulxvsdDr7vLy8NiYnJ1fkq1S89Xl547s/3L5J5s/YKPL2nvDxi6sGjsfHS19PaO07SY67XC6kVgMCUE2rCOro6OB2dHTsdQBDGRQS+laETNoLAB3Dra2Mpp6eLJ2u7J9h4eEVq55Z9cKeT/Z8ERgYSKx4asUKhNAgxjhCW5B7wNhduZBNciA8iKJ6x/3au82PdSxa8uSeF9acOVlTk+tACDk0GmDo9aq78TQFIiQkxCoUiS6OOV0xJqstvXfENueGoXvlIE/wUGpq6rHwEL8cDx+xd13Tjbk1Z2uWGzo78YkTJ78ymbB3td41BwhHEotJ9gTHb73e3JWI2WP6sAWR/0or+GTZx4+kX9U1Xq0+MDg+GJSdjSk15AHGKnfATsHtp5MnTyY3Nbd8HygL4rJZzNH6+noyMEwOiXPm7UyOlB1r6+lMbGluWe8j9n7TZBxJu1av236z6UKNHUeIfDxqw9gcsIHPK06poI3X3lSIsd1CJcUNMqWhMrjdGUB5+c285iRXVBytTd98MA/Z6OzKzs520bJJeui7eLGha2hoBTjtHIkkZLS9Y4RKmRv03Df79z9fN3P26mWZT+wL9B8v6ervezcq"
    s = s & "Pqms9cKnF55Z0DxfJKoDbLXhfivB6R3YAtQYBT38yLaYlH/U88YL59n78/04qJUauNmvFAfdUM6XVUu2tuOt8hCkp1Oalk0PU9GKMcYBb7/9+mY+1+ITHcSJHh1uSOWLEHF7KHJYKl97cP6clLE+44i37cp78+Kln8ULg4ecrS1iVvuPCAtbxNjlySDKSYsZwnN7kmatHOy7soMrExXGd1ns9qZaklj+ZAzn+nBqZXzKu5sUcknttm3bCLcCGGNS36Bf9+0Xqs3zZl5XzIt3wq2OCegacWC5rMs5YOIzHWy5CZiu5sbmjAByggpcFHUI8XmD0DLMh5Y6AryPBIEMRNCQfp0SZ0gIF7HyAEZPnEaD7x1y4U640bkQIjh7nTFxnuR/6/5Q/ukPiU+2nV1vdu++ubnZ9/i3J3RVh79SJPm32GJSCSTwNhNR0ZiU+rEQw0FRwHQS4whg0CyCg4f9ISVsAIJ9++HbugQIiuAB50ordOq8IOaPFlvEYxT7wDfUV6lruzd4DpXsNhsaRyDgkVtDt/6jFhLn/WyCZZWjrHWPr8/2Mbtj4LuSH/lsxxXBhnX91OUaHrnjkD+ZmZkMNlYbFGr1IOJiIiNlgpLJrJSUN0zMCLAS1VdF0OYtAJKUAUUuBFtcCQSGXISH4lyEzQooLEgsXjYLrABL3gRYYkcIjZ3VXegoO8WY8fKr"
    s = s & "689KJB4j6wEQSdf2uQ9FyU03CniLUo0EW0Rhq4jCMQlv3qy8CpLW2zuF5mEDLqsXEJ4cD2Jpmg0WLzbDrV4raM4KYOHcZghmGF2hIQbXyOg4wRVjyk9EUbEOprfBCBHBfqgFAAiVSkUuenj+STrptu9Q/1QHfqijhNjR/5oXMgvb6thOf7aIsTDWCg2XS7nB3OPkW88ZYEECBeWNDBgeRxAus4Egwg6+sgkgmQ7oGxqF1i5gjIxFsMzmaLL8YjTnxIVYoq031pfHnWDS0V5WVka88847zrKyMjItDUiMMWNKA1IqA9eAiWHrN3kTljHstBNW6lJXEHGioj7o/RcaIDbJDkKBJ7LY2RAoBIiTTwDwAcasbPD3szqV8Ulko3H593bDRFGUsCFq3CFlnPtx1OErZLSLPNkGmrQwxi6MMaSnpztpi08yqhtuejUY+qJOH9uzk2E3LBuxknDmfAumrK3w3qZBiI20OF1jQPX1cJGuxgsYPBt4Skxw+BQXQmQsSJodyiotl5QlpeYekclnhgz2NAli5DMr4+JCv6BZe5LC78ecdxRQqVQEzVbDVhymPXRktbeQu1Hz5bsSPr6OpSJERAb7ga/YHyZsNrBarHCzmwFMYTwAUwhRwlMQHXLdoSuRMe3MxaB8lAHD/f3Q1s01J6ckFgeHPlWqUER+B6BGAPencJIWnp+by/Tm"
    s = s & "ojaCIPL27d29lIIRv+vtTruLt4TdVIOK+J7CTpuDwZN53rLzPZ0gmzEHvEQzqNFb9kzTqGd4z802ADg4wU6mcHtTAMnjm/m+HOvGY8cEEUpl5HcqlY5Qq8Fden8Jdxp2+/u7sEpFfBysFGFzHXdBJBPOmHiUkyGC7GefPvXsykeK7v2wzP1YfOT4hU5jwEZmbFuYMsYRjbAeeto77UsXOm2jhkue58r5fIANRFPTObqBuZ/8Owq4fZGXRxUVnXdaRgAs9gmgKBdhNx/Dpm5q+6Cx1eErDddQFJAFBWtIu32eq7u7G63KXHYMY1wBAMnVdfqEGt03ObNm1yiZnH5Wjyl4NCxcpsnK0t5X8N0s+Pm/TKaNajM6HVebrTArYoyQxzDx1daK0L+rPtpeUFzvt/rphEKE0CjGhQyEkItmNbovAIAS+ir8+lwV3yF4yWLr5E4QM0r37d3wiSYri5GtBbpPnDYQISsri0EbKPeN014f7Np1Q7c/FV/+nGVf+5QIx8cHO5/5kwwXHdiIW1uqtmKMWZOFxc3rNL/TeZ2fn8+8Y0qCjnx3ntPr/ur2p6DCmKD7uCUfYXZJSUnxtaKUsS1rmI7waAG1+nFfbCjnOc5+zXN+8P7GkbLyqnUYY2Jy9/esT7/LygJaKJr8fXDQ6UjPNrTo5W9sWNKxICUAJ8SL7Jf+LcGNhzzwi38O"
    s = s & "diQlzcCvvvr6Tb2+fQE9l65sv5RA5/0U1z8I7mmPaNO2GIxtwrClZxDPw/rK8nHw9iFx3kEXnPjBRkaFTkzw2a2Rh4ryM+jJavVPNf1uMCM0Xcv+26CtQGt/uQ0LN7/2l7rGL5V43ysetmiFN5WzzAvrv2fa689EOQ8d+NvuyVhw7/i3V54e91iAPkxotdlEYhiYc5596XC3a0F/ZauALSCB2vAoy6mIAMxiejKAoJgIMexpaWnk/v37/88Nvwf3fDxJHJRGoyVmJWbtuC3ecs3rMrElw/d8UoDYBMWFDEeFkXlpfkbCEMauSIRQy7lz52jLkUqlEk81mr8H05gPgUq1zc0RAwM48LP89z8UEw3p1Q09ktMXTS/nrM5O5HlwUij7RO7y5cubFQoFXQt+k3juh2n9R/s2Ozub0Gq1LlUB5iyeUTt3fGR4a8mpU1G68vMsoUgkmZ00yxURGlLrIxZ/aLFYLuXk5LRPnhmnLzq/wLT+m3KHWq0m8tYhWx5AGca4prb2gijnuVV+CkXsWqPRmFpdVSGQBgbuCgsLO4AQ2kYXH1rpB3XDrwbQ1G6magRdhgGAvm5jjK8cPXrU43xlJZGWluYRGhpqoYVqtdrfdTz/HyIcOWDKGT+oAAAAAElFTkSuQmCCiVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAAW"
    s = s & "cUlEQVR4Xr1ad3Rc1Zn/7ivTe5FGo1Fvo+LecZONDaYZ1rEEBALhZGNns5tNckhCNjk5kk7aEu8fIYQk9pJAgBAshdDdsK2RMbaFJWPJKpYsjfpommY0vbxy99yxJIxxgpcN+ztn/nhv3jx9v/uV+/u+K4CbQHNzs4R85h/FGKO6ujrJoUOHpOQ+ub6J13wuyPxhjLHm3Llzi48cObI0mUwaLBYL5GRnhwuLi7vXrFlzBiGUJM81NzfTZrMZbd26lccYLxhECDQ2NqKmpibxeivJd3sP7GVWLHyxAvR6vVhXVycihD56yWcEQ37n9XoXJZPJJrVaXYsxphiGEaRyeYzn+Y6+vr6/dHR0tPf29o7V1dUFWlpaqN27d0tWr16dY7fbJQihSH19va+5uVkkJBC6uibX2rNNv+1jxOrq6ua/Rw0NDYQ8/qxkMgTa29sXIYQ2lJWXtwVDoZclNB0rKCgojUajO0aczl+olKoZKSttaWlp+WF9fX360QcfLIuEwz8HjAsFnu994IEHvo8QmpwLNaG+vl6Y8ywhRIzNXF+PPStWsACZKBAQQsK1Xr1ZZAgEAgG9TqeTVFVVOaqqqp7leZ64XtF6/PhgMpHYpdVq75Qr5P825ZoS29rajoqiWDI0NLTNZrOp/DMzVWq1uiOEQy9qkTbQ0NBAt7a2Mg6Hg4SI2PDk01azmr7V"
    s = s & "ZpHI9HojpzKtTWiNlqGSHOjNhGZnJzQ1NREzqP3799Dl5Q/i2trazG9vhgRFHlKpVLM0TYeCwWD+hMdTffToUeWBAwe4rdu3H5TIZI8himqgGTook8m+53K5fsVQ1K78wvwRt9fTw/P8cDQa/Zfu090Pt7a20gAgjo46mOnpt2kS/2ZZZAuD3b8G3vVMInzlt3F/2zMxT9t3nM6z25966lXbE/85rMUYkwKBXa6ca0MP3UxxyHjAZDKNYowGo4nUsuGRkTurVq06urK2Vthx//2JfK128u0Tbx+05dpG5Ep5bccH5x8ZcQ5XrN+w4b83bdr87Et/fGl5PBnfbzKavrZr967TW7du7cQY8/v2PS5NAZRZTNy66dFW9cRsHFEY2FwjI6OtzB2TaUPl8Ehe0GwFZzxV/BbG+B2EEDfnDWho2MyQfCPv+nveyGTc2NiVan8g+r1gPHUHK1e23rKs5reEGQ8gZwBGAMBN0/SsIAj5P/lx0+NpUbxv7fpNF+/cduu3EUJTP/vJz540moz32PJs7y9btur3NpulDYsicBg/8P7RfY93n/5xVULUJjT66oSGntFL2KCSkkoBaBvwTKmQQtbWQ4fHXjNmlbj37n0gXVNZ0IEQcs+FEGptbaBraxtJnnyiamU8kJ9f6g3HLw9E/bP3UDyuHHHNLJHKJKlYIq7AIp/DMDJ+aDrg"
    s = s & "8YXDIw/V3f8bTyzmn40kHnacO/8DjPGPHA7H9zs7O9PjY+PfZmna5HeNBY+0T3rOnZ9aOjMbr5Iq9TKrdZs7r+Z7YZ97VNnX/ppczh/Dt6w8A7PJc9Sh9ySbo0HTmmVLzFQ8NBAeHw/9whUe/FOHoyyWTLakBgeDyOHILPYnCJCbxE2otbV1d1dv/35TlkWrVClnZRIZjI2PSlwuF5+da+OL7fbzd6xb9UsA6AGAgvcvXKgNzYbuUqpU5zavXvXEkSMn7wvNeg+OOS+mRod7zwhMbjTBGasN8r4Sk7ILJ8TFEVr/CJeTY1bh0CE2MPE6SqVnkJKJQ7Y5CeZ8NUiVVRCJ5IFIx/u15rVDvtmNMyxVta++3tRHqtWePSuY/fs7SEgtECEESOIJL774YlV3d/d3DUZjhSUnBxv0+vTlgcH0lcFhesmatQVGUw7MRtIns3OLAhWVxZPVFln7xd7uL7m9nlqWpZ6rrFkf6zl7/METbz6zTsVMyIqKs2FyIgqU6MKFBUnk9KohkLRDSUE+KNhRuDLqSQ+77J6CLBXesvSyId/arZiNhMWBEYSjSQtbWrkDWOUiGHdTT4/P2H//9UdvHzGZUPj6ykRCKFOjh4aGBhUKxRPBQEAy4uxK/vjff5h0T0+n7r7rdtltd9+780/PPfcVx7F365dv2CLR6ZlRpaJAYskt7Eol04ZQ"
    s = s & "IvlFfzjanmXQHrFbkHVxUby8uvocl06JNErRNKYxDLtTEAx0YKl4ETs9KYrFtvCDD9x7uqjqHsF58ZXV59r/UGy1dDGlZVjs6wZx5OJhPr/sBJIIK7+apRRXeWcq9mGMjyCE4vPViXgikwPkBkKIJ5vy3LXuG9/at9vjHsorK9OIXGSwQp52Fm5Y7NWZ1Mdg/FJPZfuprK+arTsO77hzZafSm0jQtBRjpSo7P08vzTFySKaNYxlQ2O/WwtQYC4lREev8MkzzWmSVRyGEQorzZ16v8UZUydKCjREhKbsU8v/WRM+0Zy9e6kNdvXy69TigLZsEZXlxfM35s8PfHZ26T40xfh0hFCI2kw8zzwZjzESjUePYcE/Z6y1P1VUW9H9l09KkUiObAT7dA0p1EvIssyJDtXNuv8AGEksqxWiQiQWcR1PBeHDKZyrg4+lFUkqZk8AspMOUNJiQgHOGAe8MwOwAiwyXTagYWSGrOIZdpmHFGOdYFJhCALlfurhh10N/PvrcwLLAbOT+vPIroMuxMYnLRTAz3SeUZB/DWdKKteFpmnn7bRHefHOqhXiCbJjEAzRZfYyxnBOEXadbWx/p/+CFmg2rfYrbF2FewYjIHUBowEWjUFRAlcUJtrJIQJPuHszRI8X81IsPuSdY3uNbJU2m7Aopl2RyVDTkiRiSEQxSlAZbsQABjxxmhyPA"
    s = s & "eqbAHVIitFIl3nXPpKCwjrG9fS2SuMC9ITFvmEEJyf19XUdQPKXHyzfuROOD79HSS6+mb1nrTF+avrT0zUORL7vD5hMAEHc4nmcymwUJm87OXv2Vgb67rvS71/afD4MplhQsIitQuhhFURwyKAGVWoDOzaYQTUuwnoliEUXpNAN6PUN2LB6cY2PgOCMBHeJhcT4D024Rzo8ZQJNlBmleCJiVQeg+z4PLh0FLiWKenuKj2MtOjoeYn/7H8/H3pvDxvvdwS2iCKWBxrEduto1z/F3b43G04dLgGRBVNqhetATZuTx47U/E6kIgBDKJfeFCh3p8qLtAgqdwUQ6TnPVZ2JffVEtDyiQsraJh+5oYVkl84LwCEAlIULZOgowGDss0omhV8wDZHpByfqo1rUfDo1IYsKlh3JOAwYlsUKXWw+JKH7CLuuBKKgRUPADWyjRCSZGOhUJACVJ250NVOblK+oNgcHJfcvkKu1alOiuXy4f9Ya73+Fsx2TFH0FK1pHL8kcf2vqxWyELf/CZAbW0jz3i9LRnRZNTIFDF1DK1c4kW5d3mpnitSaD7JwZDbCEWLtsJoUo0ch8/AyNAwCOk0FJhFWGnnobwghVhpGklUPFAigqUVKRgYksJfWzWgViOoKUbAGBSAmWWQEDHk17SCTe2DijwaadUcQrM85GXTbJHSrsG4DyYnT3dXV9cN"
    s = s & "kBBpaGigjGrmsCbL7rSWbLWYsyvcaoWMKIMYsbm2FgSmrQ2IjKXPnj5sC7v90kKrC2xFSTomEaHCy4EplxHt9jx3WrlR6PfJcvwzaUaIXsGjLgoNu+QoS8sgilZARQkPa5cnYdPaFMTSCXjrXRbkUgUsqg5Cgfos5DIyQauaFGltAGGcBlpOiRKbIGarOCY/wiJJlj0fY6wm/QUApInxVquV5GccAD4kfcb1TdR8GcWBKNilErRDzQSMwWkvNjBKhJJSvLI8BogOijKTyzudTHCl+ULWcrPIhNxJfG5Qgtp6GEimWCjIQqDTCyBVpsBqT0HBFALuuAw80zQAGwIQZ6DckEYFWSIKRhg05jFAIinQFfIUSiMRp0CtkNJmGwCoMYYoACZ5SWo7RxqsxsZGqqmpCTc0bEaNjQ5yf0EXZfaB9892rtNRoQctGiRNzKTTfsYiVTIYbBoOnH6KbjvZV5Ti/Hh9RTe7smoEZgI8SgpyGJxEIJOKcNsqDravTIDWwAFWA1ASBAqpAMZCAXKsLITSuXBxupgKY5pihEkAMQZuP4LuY4hGcjnEU0qlXSFPAEB0bqEXpEJjYyZFSZhjgNpP9N4ZAiqFJAFJOj0bk6t5n1Tg+QSXElN0IC2leqbN6GR7QFtkGoSKTUOQXyyC2ShDPNAQTSPw+BmoKRKhzMaBJEsEkCIQsAR4kQaz"
    s = s & "KS4UFlnoEe8q4bKvpi0iJLp0KK2z6XhtCmuhdwzScQ4zRp0kmBuStZO4J/YQ+Ty/PzU1XW1s5jZbcV5uzyNDYMv6Rac/OOM/MOTVPybjSyxCPCxMB+R4PKSFUZ8agsEIXmwLgCWHQiDBmGVTsKSSA4xFuHBJA94AA71OBsr1CBCHwT2FIZHEWCIVBb1OSnsjFM+h5BuPP/H479JpKJtw+QpYFtG3qmRJzIUnXnrpgDuSwGRwsNCFXS+d/1bPTMYjdHNzMx4fHy/s6zr7xanRS19hqVQhJdFA36BLuNBxnmawH+7YkML/dGsEGdRJno8LAgJAqRgLoxNK6HbKIM4JINfEIMEn4UIfC7MRBey8HVPFJWqmvcssXL4i6cgr3DKwevMXNPGERz7jHaGVCgPk5VW/tnHj4gNzUiaz0nNeuKmJBUOMn+t4nBjjF/7yV31sfGLk9orishWG8HljKv2OaDHFUTKlQM2HMBTkZDFZRhOTSiMALACfFoGSAviDCEKBYpCps0FnkYMl1wNZqn6sRRNCnspLRYSiNbTbuybmawO50gVKcEPQZwTX1Pm8RCxP1dV1ekClKu8nupJEDKlCNxrTfEKNEuNJiTq4ezfd2NjoXrPmod+UFSte5dOhZxGKb0+JId4dEFCyT8e4fCbIyrJypUUFPEWzVCTOAy1GwKQKAk/zIDMWQ0XNZqAk"
    s = s & "Juyf6KTDoRBtlEdEo5RC8pk49gyeEl1Z70JhJYdwjMauURlQLF8SCyz+UVBi5ccnJb/u7DQ31tcjsbm5mUwsuBs1MdfiqhoFgF6vF73tdOKmpqb0+JkzvncuOJOp2AzIGIQ9Mwlen5XHLFtbIwZmk388d3H6mK2gWJsUaIZLMSmWSWApIyBWqsRytQFU2kIOCdHS+Gz8X2fFYvP4+AXonYiCXOrFhdpkWpZmmL7RbDoaSOA1ywJUhWVAdebyB/D+xZHsdSspUkKFOYXwqWGUIQBkylbbJj5ieIrt6OhAr7zynCkZDygNkjgsL1SgbiGNOZCAQmXAK9csv/TIw/e1wGlSLa7+9CO0AcCzc6/EmudepHSTUdPtMzwo2JKoqrBI1OdXhOSTE37smU6LcqkEivVCXJIcpQZ7L8o+/NAqUcsUGW3W29v7iXC5Ea4SAICmJsD79/dmxn1vvdUsyiUiWKQiSPIYiKa0dNf4FIyOHaFkUum9HMc5vV7vydzc3GRzczPqfeaZhfpc21gLDkemFEbebO34qVlW9Mbi5bXr1vNQloh4lk2EnTUTs620QtbJ6zQiFQtLECeoKY3GggoLjQBQlrGnuroa+vpIJ/n3sUCAoLPz6sNMmhZTPAOjkTT0XJmFKR9LWY1BnGedwiq67ZY3XtXQ937hYRZjfAghlPrGN3ZICwsrqXD4Ajc4"
    s = s & "aEVWKxmLNKCdW1b6aZpy8LzgBACLczJoPnOKqeLkka9Wr84rY1OXAculrDuRJbAy47N6k+YFg6EdNzSQeVUVabA+FR8jEAwGMysZTKXEUFQUptxpuDSZggJNCm1cKgWzlcUj00OyU45jaz0z8kh55VZJ/xh+z54PbrJjNjZmtv+rQXm1HDKkkiCExgGAfICiqHeefb6FQuD+sijGcYDTSMJQNJxXZv359xsfcu7fv4c9frwOtbQ03XAceT0WXE9Y9/XVEXmd3vebF7JCntEXuOjQbYL/EL+1JoZoiZZ57RyC6bASc7wCReKGxLbt987cvXPHm8uX2JsQQt6enh5JX1/fR7PRq2myIMJaWuqpuvoW8eW3u3V6YSRPK3Wr4mkZFUxm+YJBs9PleksgmmfOyE9N4Ey0fMSoASwWAwJogUCQQSpNtqa2SkDWhBKAimDHQBJ6nQL4QgwuzkviNUum5PY8mc03Hts9rt85jDF+BSHkmutVqUx5/sgThAeqM38dNTZU0U13Lw4SR1+7mg0AVF9dHXnupmai8/hYCG3cmIOffhogq2pdSh0fmrAYAks1Po56t1ukD3dhmE2mwKSIU1uWsvj+ujjv9R/D57r9plDC9DVfUJnAGP8RIZRobW0llSRjyJwE+NhqNjQ0MFbrNDp+/IBY5QUEtQ3Q1NgkALram/xvsECAzOjnRyzf"
    s = s & "uq8wMuov/N3Q8VY4coq/q2dcwfYNy4V0mqbu3UyjB2/hQYuB6vGphMvOMDrV0VJWVe2qq7E/MYUxPokQihIZPCeJbxQKosuVAy0tV4k11AICdHMhcz0WCMzP8ckWPqcGHS1D/LKR5Kp6d2IAgHellldoJLetQ6CUJtDrxyjk6NeD00WLHu8oxUqtq/988J0v28srrwBAP9HwjY2NczL445iXCHMJT65vKt5vhMymcR0oMuMnhLTG8qGc4jUuQaoTiq1x9PA2DhdZARyXMLz0rgDHzyaoeJRDFaXStFEfU17sOLWx9d1DJeR9DjLMnLfwb4B0WJ/lUONa3IgAOSoiJQzd/8Xdp4sqan6QxJoee2EOs7GE4cKziHdckoIvLIBcEoPy/CDs2u5BtatGIVs/xWZbmGzSora1tZF3LOj6zwsfS2IC4l7SNJChkU6nC2CMm893Ddy51lqyJBQ+yn5wySd2jyiFFK+gVpZSaPfmJGzeHEdxjsUU1seV2SolaQ0BgEzPPi+7F3AjD2Q0uZqMFADQ845RvPOe+u6cwlXermkrdLsYKpwQsQTJYX25Em9fRoNWgQFEGrMSiYTCPLF64RSTHPx9nixuSIDE/4oVK/i6ujoqPXhMqLYXv1xSvuL7OvvDJ9PaLVinVjG3lMT4DfZYWs7Q4sAlDbRfslGXp4zGKT+fIlWIvGPv3r2M"
    s = s & "wWBgyfHs50XiEyE0D2IAwdwJ4gjGeEKVu9x/7go3HYvGN5VZwwVYGobObj9ueY8XB2aDHSVL9J3FVaXZMx7PDkNW1qm5kUgGpLpVV1ej+RPMfxRu6IFrSGROC8kKklGGXgFHfvTdb31ny/ZHfznLbPZ/4KoR2wZyxPPDRur1d5x//q+f/urbPo93w+ETrQeGhoZuwxir9u/fnzlKdTgcVDAYzBym/KOMJ7ipl5GqQja6+frdPYyzX/7DM9sKLZHFcha2eILiquHR6f6BgZ4PWZlil0KplFEUnMnLtQ0urV40+Ng/P3YQIUQUaQZkk7vZY9RPw00RyDAlbefBg/STTz5JdXZ2klaPGKL3zUR2Xe67WH/2zPsVx0+0aqY9nrBCqdJW2Ct0NZWVoJBJEwaj8S8ymex4KBQaWr16dXd1dTUZn3zm0/lrcdME5gzO7E0kNerr66mWlhYyllQOTkzoDr36qmpkZESzdOnSYoPJtIvnuNtCwaBq4PJlKp5IUOUVdtBo1O+XlpY+umHDhuE9e/awBw4cIJr//1Rr/2YS3wjzsxkiE6qqvJkyixAig9bMsHWOZBcADPb3979+4sQJ9dTUFOJ5XpmXn6/TajUTFEVlVGhOTs5N6f3PFXPSmSH/dtPQ0CCrqqpa+Jec/y/8D6QXRSnwGTIGAAAAAElFTkSuQmCCiVBORw0KGgoA"
    s = s & "AAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAkBElEQVR4Xs17CXAc13nm/15fMz33gRnMDACCuEgAvEnoPkAd3shRXI4dUMlmN/HueqWNqxKVK9lKtvYAWLWp2qqt2oqdcmpNZysbJ7ZjYq0otmxKpiRCsihRB0nwAEjivgZz39MzPd393tt6QwwXug9LyX5VDWB60N3v/9///vf9RyP4mPj2t78tdXZ2YrvdTo4ePWq1Lr///vvF0dFRfLvfj1JuNzIMgzz++OMWQoh9zEf8owLxpzHG+G/76dOnvWfPnvXWajWbqqo4HA4zp9NphUIhbXBwMNfV1VVECPH/By4Yv25iYgIdP36cC8kPfrIpAP+/m7dm6MOUMD4+jltST/A/JgAmmsdE82Yfdv0vA3HrYrtpmnsFQThqs9lur9VqUYyxaFkWFUWxhBC6ZprmiwDwMgDktoSDqakpYXh4GJ88eZIcO3aMcIFb33FwwSYnJ7km+HfvCf4/0WhC8PkiTY1NNn8Mw6/9Wg8Xnm4p8TNTQvOh6XQ6ks/nf2d1dfUrc3NzuzOZDFMUxfT7/SwUChl+vz/tcDguiKL4hs1mu7Q6v7pZaVRWx8bGNH49xph9/etfD3Z1dUUHBwf5bFrVajX95S9/ObNlGdwUMEKIC7Qd/Pm3LKk5+Vuz3kJr9ltW8mlbRdMCLly44KGUHrIs"
    s = s & "q6+9vf2ax+d7Tq/VVl0uF45Go2FBEPYUCoXDlmkedblciWqjukgp/SZC6MzWQJGmaffm89nf1apVJ0LIJIT8/ZkzZ7579OhR/eTJk8KpU6dExpjREmhr2TWXx9a5prkfP378XZYyBiDMzs4KQ0ND/DuypYRPxbc0FZDNZm0Y44hDVcWenp5XDx069C0AWOLLDwDCc3NzD23G41+yLOser8e71+lwDueL+dJf/OVfFMO+ncl9+/rEp5966g5Rkh4JBAIyv2epXIZAIHCeMXZ1YmLC5AN/5JFHtgRHrZlljz/+balrNwQHOnw2j6KD2+1isnuAgdptesMNrcf3fBWhY3R8aIi1Zn/L59zyN7+Mn2j5AGj6LoSYJAittdwy183Z2dnTuqatyDbbcwzgS7JNPioIwmNgwE7GtDcURVnZd+BAdyFfQFgQmu7QbrcPWpY1duPGDfvw2PAbx/Yc40oQbr/9dmF9/XEKcIJ/hv7+cgcw+Dd1zdxrE7BV0Qlx2HKGLPg2zUrkLfCNvY4xXuVCb7eOw4cPi9/85h/gBx+8l2UybZQxRt9jiX0omgpQVbWBEEpwh1fRtPDy8tqhRCJB4vF4emlpiQ0ODiaHhoYSjLGzr7/++matrlmiKN4uy/K91Wq1/8qlS2uq09kIBP1XSqUS3xrrGOP2dDp9TBRFdXdo9ya3qImJCW6+GKCA"
    s = s & "GOOefwJ/76//fHc6s/4lm+gcZMQCQxNAQjXK9PWUjXk7FnTJ89xzk9N//2whvWvovtpv/uv++kuTx+rHjk2SRx99lAxPjvFdo7WMWkvrIzvNpuN54YUXdiDEnmCAfx0LkoZl+WWPx/ViIBa7wb+njJGGZWW/FwhUD57+h/agGhyx2WzDyWTyyMLCwr11vR70+7yLIyMjP+7t7nnh+vw8uXr16r+1ycqXZEVe2zu87z/tGtr1FEJIGxsbEy5OTopvFgp2UfV2vHTqW4+uXn/+SUWutlvEAAQM/A4JPC4M3qAYr1jq+rlL3uzCWkd5794Hlv7V795/3uuCswgh7mDfhvHx+0W//0vCvn37yNGjo4Tvyh9mAk0L6PT5ajUMi3XD2qw3zF2GRY+YWNoIu905ABCLjYbbQUjuD+r1eLl/f0VT1ReGQ6GpeDx+5NLFCzSVSX+OAcgWhYbb55u+7bbbNn9+6lSbYrPvC/j94Y3ExsP+9rZcuczedLtRFgBMQai7CfHucbns+yW2Aun1G6bBnKYguClRdYHVTYVactTA/pjfFoH+mMTctun47BWji2FF+Mrv/cc3It4e/bHH7kf79/fWAVB1YmKU5vN5Ojo6yrj7uklXPthZNhXQ39mpp4zaWiJXXq9ZMEgZimDZEZQAuEPDPkWRRQAHAPj93d0SAJS5mTscjqVIe/gp2SZX"
    s = s & "gu2xw4Wafs9iPH2jNxb64bW5uWcOjYxIWq0+tjg/P1IqVXy33XZ7kDH2NEKo7HJFmNaAnbIo7FMd4PG4hIYrfCDrbbu7LtC6p5JbbNtIbUiKUICB9hVwegsoW12JvnF2avTc+Vo4lZIf7f9cxNJqRbNUNc56nOxnx4+jQmsnOXlyTJicHBNOnoQWR3lPNBUwHwwa/YaRiGeLm6VyhVHG2hkW9txQ7VkJY1aqVtzEsuqYQV2UBCwpiqYo9lW3LKz/5m+PvWIYOHN9aQVyhdLd8wvzj9Vr1cr3vve9HwPA3/7Zn39LqFRrf6rYin2zM9PU1Eupp5/+/pWnn70+oEhksJrOdJpEtktquOYJjpiBrn/eMAmQgvkmTa2/SMXGWQg44+B3LiNSQSgflzqRbo91xwZQ0JtDpLFibSyVO0peZ3lt7eKFt24o+vJlZ+3YsS6dsZMthvq+4ArA/QAGyHIyn88nNlYWscfrd5p17WGzUtirKAoUCwU1Ht+wqlqN+oMhK9Aeyg4M7n62p7vrGQCtaLc7Njo720/X6lqlVtMPJNOJf4EFsTTcu+P5n50+fS2XTFcUmbVdfGPqzmd//Degm2LSRFcCSFD3ueQFh89WBwSClKikfOLaNYcn2OWQmFNweFTQMhJMzyt4dgVAZDpE3TXovc8SnIFNcDjfgmomIWU2aiM2N4DiuCNZyw01"
    s = s & "fEHpecbYj7ftCuLJkyfZ2NgY3yne5he4AjgZ4dtIqZDJLG2urcyXc1lXKNyOmWm0W6oKtUoJUvE4LZWrgiBKkt3piibjmdRlsCWcLk8nQgb2Ovzxg/uUp2dvLMqVSuWB9fXl35iem8lFQj2O+ZlLc3Mzr7Vvrl4K1KuJXw21h4GwGiRTGtZwCtpiRSZKIK2lLgfqCQrRzl2oo90CrzsJtYrAri93WdWqk/SFG+j2vTm8a1cBy2oc4ptJtrSmQN2Qg+7gjkfCHR3gtLlBo/m206fjs9/4xtzavn39ZG7uCTQ2NkbeK6bgCmhpxNI0bUav1f4XIuzFgigAY6bpctp0WQC9rlUs06CO7u6eQdXh2T9z4Wrkmad//uXe3Xsbg3sPGvv3x16M2r0X+npiV+fn5nrKWnUom2ZftduDG+FYdHrlcg17xcrdg72GY2hXAiRxEzLJCjCisVDIAgtjCPg2UKlWA597GRwUoFTJgmGCEY4dWOzx3JHqCgmq3XGpI5c7F5Jz1yRZqJNwW51tJlxiNVWFgHoFwu1pSBnqPVdnA/+ewMHXugf6Xxsd/fbCduG3WGhzq+QKaBIe/mF8fHxtv8fzw6zTKVTn59nJPz5hvsVOUoz/JeFRHmNMBYD73njjHDm7PH00s7q6J+THuF5yWUtLdVe1LSjbRTXnC3S8SiB/2GTktkK14Y74PG8F"
    s = s & "3dIMdNj3DnQQdah3jdg8DUb6BQGZEua7VamGwClaoFV0ppAM0zSCSgWCsBG0dg/4krcdfWQe2cPe9WtdtqWrzAnVhquze10IhRizLIWuzhdh9cZLpFFlgBx9EY9y+CsgOQ8Vk285IHqEj3+FU/QWdW9NfJMHbFFe/vfbghXGmPOP/uQ7t81dP9/l8Ut0YKdX3jfY0Y+t3JGVxSsHavWsP9QRBldbFxRraqFc919x+Q+/eccdt6+pMg0X8qU+RVVLbjusb7711z3a2k8/3xueCe7cuWyCnzLQsagVnGIuJ0EpBVBPMSaVJSY2nNBAgJK4htao0CjLA8u20OdTnf33CUG3215OLsmVzefsDvy8x+Oed9tcFJXqmM7PGY3UJuDuLoe6/+B+QYdOPV6Kvknt+0/9ysO/9VOfU55DCOmtEJ3/bu4CrRieK4KHuL29vTzpEXvzzVc/F/Ku/Y5tkAw6HQY4lTLk4kvYoejKzg5NVO1lStkCLRbOIC3f5s1XBu4wGzVnVQue6Yx0JCytOlutVPyJXG1P1RJ2g2Rzm0zAui4pUsmgBU1G6zkZUgkZKqsAsIKQJ+NGXiMCdo8I4WieVWwpeXnzWl9hs9FjGDkjcORz68Mj913KJb2V+Vc292ob2UND+7OSv4PSlYxPXL9sB1XSmTI0TdzeJWUj1XVXqax55290stv2PsDjh+sI"
    s = s & "ocbWxGMeofHwtUklGWO20dHR3qtX3xz+xbPfvz2fu3xX0J45ctcQFUIeCwRGoFptQEEzoGExQEKV+hwJEnA0BI9aQMmyJWO1PIDLM421GdhcXyGQLfUGKeqOCUYl7CaS0mAimBQD0wFVNYwIpeB016DhAUgTO5hZDP4KAVdBBL2mghBTUVcwKXaF1iDQPi+Xcn5XLdZxtfvAnRdn3pyyS6Jwh0VmIJ+MCy51GAb27gesr8PcwhTZ2Zm0doUaUq5h671+4R9+/fSzF4UahNMAkOCTPTk5IYjnz58XDh8+zPk7d4aOml67a2Mp/sXpN88f1rKv+I7sL+OoDZFOj8WYBagAGFmGgKo1ARFGhEiQ4q4wQt11A1K5ZWahdYdC2eFynh4gmguotibUzV2CWbfhGtORz4agiyLAlCGjSoFaBNweBrQDQTpNoZ6pAaknoVG0Q0azo7rdxnYdkKz2/XWso5Rw+eob9qUfXd74+n/47suOtv2DtOH4cjLvsKfXzxPBtYN29e0X0okOmI2XBIzeIgf2lC3FlVKuL64eWlws5ku6+0dbCoCZmRUsnj17Fh8+fLhpEbOzi77V9cWRG9eX705t6u78og5t1GLrdtmsxxgQwcAMGMIMUMwL2O0HHGnDSLWLoIqUusUaowgEKoOsOQG8ig7VOoJypQLX5t2wvGqAnRow3CGAghAk0gwW"
    s = s & "sg6wefygqBhs0QoI9TqkwYD4GkCCIJAYYV4VWz6bISarOSGfLolXLm1wi62+ejF1rpQUn7MK0ItkuSGKviW7y5d3W20diBp31kU1sBy/wiSXH3n9O2BgV4SayMOe+sHNZT8xMQHiK6+8wp588smmAi5desOzNDffU8nn3UTnEZlK08tu9AvTqRCvAcxdg0iwAbs6dRho1yHURsCyMORXZRAYw6rNBFEmPKpmAgJweglAWwoatQLkEk40XXDAOqOQzclgqDJspBFcXfYAs++Gjg4VdoZXQNm9BklCIY0sQFCBzpiJBESwlqNCpVIEQxfB6VW84+Pj4p0HQtMLy/1/1aj6DuzYfYdhWdWXc4ze2L1v5GBuM4QWrpgPnZ2tK6orYA4ePrhw24NHX7O52ir/5Y+/1pR3eHiYikuTk7eYUUPTFF3L2QPOPHQcKFKzUzdNzS5s5pFw47oCluqEA3uCEOmUIFNNQaKwCem0AcW8CDaRQWebBZGgxQIBi9ochIFoIUAEBFFHftUCn4MgrWaHyzfs4HFR0OoEXA4bEFsYsBwDogSgITjA7FgDmy0HIdWEvhiDcJuJCKKgUB2cNglF27yuBw522hFCFcbKr9bMjqQqSdyx3djy8q+nfHt/sLR4PZnR1tvc2FMOte+5OLBzx1meq9na9rkVEPH8zbXPHSB++kffdQbcJuppL8O+"
    s = s & "rqKgQJEtb9TQi+cJXLskgEFjQG17QJO74VI8AfPXL0I6sQ6mXgObaEEsKMNgF0V9HYbgcZkMiRZSVAJYAvC5MOwdILC0RuHivA0kAcDrbUBXmIHkqYOgCkAhCpTVIBBIgjNQgYjXhI42EfxeEyxCwcIU2gOAvQGn2jM0YAOAyuTks4WRkZHL3d05MjHxE7KVO6wKxPnjWO+e1xwOv18UWcPj8yR5EMezU61tECFEWkSIcwCn16u2OewV2aOmoTNWQoJKkC6a0JbRoL/GgDA/3bnDW3SGDtcXl/LOtSJ1l0oEgb4ClmmwZF5CiZwE8+sIJElCWKAQa6fQ32NBKGTAgT0mmKwBL8UVSGdEiLQx6EF1aJOWwG2rMq8oULuSYrIzAwLTkSRTwAphgptQQQESFHUIlxFtCG6v4AlHGWOVrS1N57N6cmxMSNxzj4gQMrhy+IExWqI83bUtAuCp/FZ01FQA3/4AoE+1iUM2ueS36inQCjo4DREsXWFtLga3DekgykXSvrOaVHzubMKJYpGozxVzORAtEpbON1i8gNHFJQTTiyJQgsDvYTAybEAsaoAvaEBQtSBVZiBdkiFVtEGphkEza7CjtgzDsAD93joLuXVGqAmZkgAp7isMxmwOBg4bBZAZExSKJMnpJUiIAsAGADSJzZZAnMgZTz75ZJPktEx9O9fZloRtokmEVtLg"
    s = s & "zW4uPkzN+oNtTupFWoHkkwxZbi/GpsA6vA2gPsYHi8rFVSWffl1t1HSpLzQPkY4UkGoNltYpVG8gWE4hKFQAfE4E3TEG7QECLqcJkssC0c/A4ydgs1sgSRbIMtc+gVIVIFcSUElzi26Hl1FKwDQI0AaGnEWRtWBKrhyDGsUsU3I5sc3nxUjieQlO35u1h7GxsZuUFiFOe5uEbmpqqik7/2ZqagKNjjYLLW+rUTQVcP3qdY+pb9zVZrMOe1WZGkXLrBZlAYFbEgUCbolCSbdBMi0J0yvZWE57KdwdyMq7BxbwcEcGCCHIpSqoUAOIZxBYBGBXF4HPHTbhzv0NCIdNQDYGIAFYCANlGHwuAp1RCoGgBLoVgGStAy4nI5DSMbLhFIiELwMLtBqG+QRAhcgg223IsiTwtfk1hEWeraodP36cW/B2St+qWvHSXVMBvNhycvT/mf12NBVgVyWKmVi3CKYNXZbKFbtADMIahm5Z0MBlg+JCwwVzcS+6dE236Y156HNvQG94EyKcHxgiSBICg2KomQDzGwL0tCPobqfQGbJADVhA3QBM5ktRAMMUQRAI83lN1t7uxdlqL2QqvRUjH5upWOamg1miR2q4fA5BalCVpUqCtZoFUBQkOGxYl+321/SqlQQ/8LV+KwG6jdJvP9daCu+ZH2wq4NBwbyFfdD6/ej0bWkqKd1ha0G6R"
    s = s & "EqkaOilWTUjV7LhCvbCc8cBGygQF5cCllCEUAkAOAEQoBAJ1ODBsAQEGAacDiIkhUxJhMytAtw+ByL2QicDQBag3BGhYlCGBEruqIAcKoGLdmfQEev7ytx77wrPVxN85auVMv9PpcSIlgENZIJvFmpZNJht6JVNngpysVCqp1kxu8+rvEvLD6orNhMja2kx5eHj4TGLFLzVwhBLb4EFNKfstwcA1O0CpJrBkkUG20EA2XGexQIOFgwjJNhEBtRgjlGJMIey14EAvAycCWE0oUKowuL4sQINK4Kw0oG4ymLnSgEpBB4edsaCXsYDXAAvlIQ0WrmU3bdPTeded933FUayCmisUFLOeFds6JdhzKGAGAq5rCCFesAGA//w2U/6kEM+cOcMLnDxOXmvv7Dl1p/LF+sbqteLm2sI/A1VxeiNeMDwaSVWvgKnPCFF/Ge3tx+B2yyhbsMDRAIoahJCtJLSCCXS26UBMgKWUCEvrMiwnAIgggKabsLopgKkT6NmB0c4OQYz4C0ivXwXBUiLpTfX3XtbwWCHvEduiIVshtwyF3KYoy04sCJ7i7t37/44x9kOEEF//Le/OTfxWfP9x0VwCW2bCCcJqd3f3i07/DrKS+Imlm2zY5+2NBaSyW5qbA8PIsaC/AW6HB61sIkhlAcI+F/a53RiBxLM3gIECowA6AkCCAJUGgkJBBIpV"
    s = s & "EBUn2DwyxNQGdEQy4FESSGU56lfyELG5VaCdw3JVA1peAtyWAIe0BkROQ8NyQ6Fkh/Pn5xghb8LS0sszhhEquN1RHtVxZTRN/6OU4t8J3tRwa1u4GRLPpRR39DTBwWm3W+mXJNvvUZZ9iGGd1cwirdQxbKRBmJlHUNIk6IyGUV9PNzjsDmgYFAyTAKMNXt0BgTUA2yhI2APOYB9EO3YBE5xQyifBZp6HWqlADZy33CLgsI2iaqUOleQipJ1JkOwWeJwa2KEBhaIdiiUZYcHYt3Q9GjQbD9YkZW+8rNn+Jp9f+8mePXsMzmR5ZMtrDh/HCjhruqW9J554Qhwe/iKbnZ3ltDGZzc6tvvj89Oe1cgYQqyHGLJorAxUlLFisAzQi07mUms7pcsrtUhDCsqQ1ABmNGvUoFMIeiwFQZCEBJLuLOQMhXmWAhokxKSQCZaM/6GzYJQRFaFQwKiarrFwpUEesTFDVBIYkXCuokE1KTNMZ7owRb7vX8trFPKysx/dUdO28z+X5GReYc4FEInGr0eKj4lZxlKNQKNDZ2VluBs0+h4sXn5eymYRQq+VBBBNUWUTVim7VLVHaNbgHO9wRU9PJqcvTc9/PlQ1zx45OB7Ih2WxUGpbAKIiYiUIDQPSCIDuZInnB5o0Sn9dvz6xWf0Wv2H63Kva5tPQVWFxfh5UKQaq9gaPtDavHDyxf"
    s = s & "xTiTcuBSXgKPuw67YlXWHdiAxeR5OHcux+IZr7hn16GbjRWTzdaKDy2FvWsJtE7cTIoC+8bv/7544sQJND6+SdLpHf56vewUSBUiboBqxAarYDHKg1/BBk6Xhw0O7Yx/88/++8ucf3OtccXdTKC+/xxgjGDqlbPV2ctib0LL7dO1mqyJsiB2MjnQztToQFVxuTUWTxsol8XU0kXkDcks5rLqKs0KmY1FeXGRoLWUV8L+4K1Zn5mZ+agTfwtvswCOvD/JYNPPS9Hsqad+gGSBgFMm4FQQ2OsKKBLCi3mEpi/Pg7pQEEZGbEPZItzLGDvHi5+8HteaCq6Ld4+IIUoRaw8OXFwP5v+HjQWHBF+4z9uhdw4a0KbIerccrMbyZBPlKueZ1VgxVFECVUSoUbWMAhVkDE4U8PtsGlGdLoftVmAzPDwMs7Oz737kB+BtCjh+nDcsLLFIZKjZmyMIAhUFkfFZtagJJrEAYQkLyEJaeR7AXBMaVceRKxd++tUjIyM+xtjU1NRUcWpqik7AFH48UUWRSA9KJJYYwGF4/HGeeToBf/iH97OBgWCZMfYCb1CpVOp7CFj9pmVENuPxntX5GweyKSVWpQV/MMJkGWvgdDAo1SWhaLhwg7TX3G5XPCq4V31UvpXJ9vl8n3wJtFAo9KBI5OYnQkRmmAiqOoN8RoP5xQqUKjK2OxR0ZLhO"
    s = s & "O9vr4PJej8xefOZ+Sy+Shz//62R0dPSlo0eP5nmU+Y3f/xVlZ/Qh4ZnEefOhhwq0UhlAc3NzKBQKbe/+yjPGpgGA54VdVLA7Uzniw4X6EdFrfTXa1dslGYsgWFkQHAFcbPjAEuwve9yu79Yb9mmn02aOjYEwOXmSjo/f7Cr7OHjXEtiOQqHAqg1GixUKy0kTltMGBFSCBqIq7B4QmdNLcSqfkpaXr7ZnS8pdBrRpfQMj9OIN7a0DA2qWx+qMncJfQIieONF0Vbduz6O44eFhNHPsGPe4vNrMj1uE5rXXLl67PIt7LFT6PKJ1qNUsZOgxXDLbSqLD+/f/9Y/+4CSP/MZOjgm+xOOYE3JuwR9HeI63KWB8HND2JcSYQnSTWpbFLEVUhN52GxzZSWGwm0HZwmjmuoCyFQa1ehUtrF7tuDxbe3j38Frfffff/Vaire+njLFXeN2RN0kNDQ01Ged2bs499+Tb/cQtAfQ7DmzIq+m/VLByzonqasNml5HUTsWar2B3tp/hwjdVemySjo+Pf2zBW/hgC9ABGJblkN8jdDp8yGOqsL+nDqLC4MVpgs9dxFAxMPO4GqxeXxYlObMTW0q3VXMNl1IGeG1dq4yxDd7c1NbWxiuztx7Mw1j+gZ+jlLbobHM/b2ubQaMIEQRwljH2OgDwhI2Uy+VIPp9v9Pf3m089NcaVyp013Wqa"
    s = s & "+kR4hwLG4Z57/Cif50sYoGo6kGwPOPtibjRg2wCHJjCTEjabNmEpQ6CkARSrmEmYsv6dVbx7oAQ93a8jUtXCiZXUg77Ao0m73ff8xMTELEKo2VbLrWF7mbop/MQEmhwebmqnra0Nzc1F0eiWOFvXVd8pHW+14ZzlE0m9DR9oAcFwl8HqctrpyOptTiyROkHX1im8PA8wG7fApATcioR3BBE8fDujI7dprFqdhsuzSZTJkl1E3PEbuR02GohE0whBitJmpuZtg97eI7gdTzRbXCjmTVXDs7PNpAYHT/zMzDRn/n27Tz8O3kUdeYNRqx/v4MFDlb0HDj/vdrtPrcSLq6/OGuT8nISurSh0YV2l5aoC3SEED+8jcO9uCjE3BUQpKZTq7PrCsvP506f2n/7Z5APF+MKdlLLIzTTVaNP0W42S7zdY3vXGhY9GE4h7isnJSTY0NMlmvpX+pWd9O952s23dm3yQnBpy8wxdvTA1euqH/+3frS9fuydV1PF8EtGNHGOxAIiP3YPhN+8n0B5uwGKBwMVVlVxc8KFriwKqVmTU179nbezYbz/38COP/IMIwBljZes5XPnv6tj4x8bbLGArY9oUfnx8XEDHj/MtKpnLaZeyZmeDeo4IutCODKPCYgGN3L5HgJE9CLxuC+bXCfzsFwiee0VC1xZESKUtWizVWalUa3/rwuwD3//b"
    s = s & "p+57+eU3vS0BT5w48ZEDF66w1vFpK+g9B7GVW8Pj3AIAYHO1nA+GBuKetj4D231UsRvoYF8dPXyYws4owEaBwplLFH7+JoFzlw28mWhghw2xHV2KFQwQKZ9e6pk+f27/zMzlYMvznzhxotVS/6FopbI/LL31SfC+sxCNRm/15laos3Lo0J0/8Yc6/k+dyEuq6mT7euxsZCdYdoys2VUZLi1jSBYI1HUdRKxBb2eV3XWwwvbtykLQm0YC5Pxer8zb5JptOefPn9/uC/7J8J67wFavQPNtj631WgeAUzqjqefPnlNi0cHunkhBdKIiW09Z7OqyCOs5ERTZgI42Av2ddbhzn4X27wUkKBjNr4iQdthIrN3l5knorapNM97YesniQ1+q+KzwvhbQMrcTJ06IxyYnea+/3t6/d+bgwXvXj4w8AG3tw8J6igmX50t4aVO3NnMiMS0H7AyrcP8whtEDBhzYpUF/Z5F0tVeNaNAynXbMhVc5F9iewv6nxAc6Ij77vHdgaGaGh/eo4vSRe+9/cG3P3pEVHXWSaykPzKUwKtQIMkyMFGyH/nYV7t0tw0AnAkUAoAZCGGNBlLDEpGaWgI6NjX1i6vpp4wOJEEelUrkZuQEIfzU7ZR0dGn1Dy5pqGSXuIZ7CsKYEOkFKQNBVgb6gbh3pFujOCAhARZqKYxyvBlC2GsaJguJrr1s8"
    s = s & "4OFBUtP0OZubnJwUOE3mperPwsl9GD5QAVsDag7s5MmTaGZqytgxOvpWkvrnB7p/46rgGfjiTOaZh4TkuQ7eG7B3Rx12hHlSVIDEsoxeXxLQcsWJKmAHk9rNXs3Oe485r+c+BaXTacQjzk+Syvq08JH31e3NVFtMzp8tw91/98Mf3HX1/M9G7CS5fyhmBvd1lplDyKGri2X284vEWi25pmMDh185eORoZffAAdS/c8daX0/PLxBCc+8UnFvE1772NcQz1f9Y1vCRFdCK1VuvyvETExMT9vVczTt/6dzh18+9+lWrkvjVLl8Oo/oCzC7m2JmLNXrxWubPTcL++Mb6+sGzUy99Q5Gl6IE9e/7n0NDQX/PMcyusbZGv0dFR+P9VAU3wfZwnTZ944olb+XfGmOfE/372CzeuvP5ou7ccVlE2lCvTHSspUDcShRdEhP9M9agH28LhP/F4PKplGa+1BQJPEdPcCHgCmcd++7FFr9e7vqWMW2+SbZGmz9RhfhwLaCng1sC2W0P3gS+6E9feCt51W+dOSUF3Z3OVXyvkq4fW1jfgytXLmYWFRYVh7EYYM0HA1VgsWtjZtcPcEYttPvDA0R/tO3jwJwCw3DL9M2fOiPz1va33ET8zfOgu8E5sK6TwLRQ988wzvCJDAI4XAaDIGFvjjUgrG8nG8vzMRq1WiciyGFYUudwwjDXV"
    s = s & "7vBHIpFof3+fK8LLy4z1/uKVVwKzN24MiKJ44zvf+c5GKBS6ODo6us6j0q1yV9P4PgstfGwLaKGVydn+iiy/G2q+zcZsGoBv8fJ194ULv7BPT894Jcnm6e/v2eFwOO+mjD4gSVKwVq3C5uYmZDMZcDid0NHRYYqStBAOh8e/8IUv8HeMeNOTOMvzAZOTn0r8/058bAtoofX+8JZf4LG7kHj8GQQnmtsmb1rihUt+NCGKIpim2QUA8bWVleWZmZnuzfi6fX1jA/KZjBKORl1hy1IlWY5vo8o8189LdZ/F5N8c16dx562YgSB0/FbH+ba2laa1WJbFdw2eHyx3dXe/kc3nlY3NTYwxRsQwJEKItBUo8WJ7vLXUjh079s7XbT9VfOIl8H5oNShlMhmsaRqGFYA//d6fsoWFBZ4T/EzM+JfB/wX6XsgkyQj/4AAAAABJRU5ErkJggg=="
    QR4Marks_Ico_vien_V20 = s
End Function


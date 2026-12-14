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
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal uIDEvent As LongPtr) As Long
Private g_IconBoot_V20 As Boolean
Private g_IconTry_V20 As Long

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


Private Function QR4Marks_IconFolder_V20() As String
    ' Icon la file .ico o %APPDATA%\OngViet\QR4Marks\icons (ovqr_<ten>_v3.ico).
    ' File nao thieu se duoc chep tu thu muc GMS (cai dat kem file .gms). KHONG nhung base64 trong macro
    ' vi VBA khong nap lai duoc module co chuoi base64 rat lon tu file .gms.
    Dim dst As String
    Dim src As String
    Dim names As Variant
    Dim i As Long
    Dim p As String
    Dim q As String

    dst = Environ$("APPDATA") & "\OngViet"
    On Error Resume Next
    MkDir dst
    dst = dst & "\QR4Marks"
    MkDir dst
    dst = dst & "\icons"
    MkDir dst
    dst = dst & "\"
    src = Environ$("APPDATA") & "\Corel\CorelDRAW Graphics Suite 2022\Draw\GMS\"

    names = QR4Marks_IconNames_V20()
    For i = LBound(names) To UBound(names)
        p = dst & "ovqr_" & names(i) & ICON_VER_V20 & ".ico"
        If Len(Dir$(p)) = 0 Then
            q = src & "ovqr_" & names(i) & ".ico"
            If Len(Dir$(q)) > 0 Then FileCopy q, p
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


Private Sub QR4Marks_Log_V20(ByVal msg As String)
    ' Nhat ky debug icon: %USERPROFILE%\Downloads\qr4marks_fix.log
    Dim fn As Integer
    On Error Resume Next
    fn = FreeFile
    Open Environ$("USERPROFILE") & "\Downloads\qr4marks_fix.log" For Append As #fn
    Print #fn, Format$(Now, "hh:nn:ss") & " " & msg
    Close #fn
End Sub


Public Sub QR4Marks_FixIconsNow_V20()
    ' Chay tay: dat lai icon/caption/tooltip cho cac nut QR4Marks (Tools > Macros).
    Dim n As Long
    n = QR4Marks_FixIcons_V20()
End Sub


Private Sub QR4Marks_IconTimerProc_V20(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    ' Corel dung thanh cong cu SAU khi macro Start chay -> chay lai FixIcons sau vai giay (3 lan).
    Dim n As Long
    On Error Resume Next
    KillTimer 0, idEvent
    QR4Marks_Log_V20 "timer #" & CStr(g_IconTry_V20 + 1)
    n = QR4Marks_FixIcons_V20()
    QR4Marks_Log_V20 "timer fixed=" & CStr(n) & " err=" & CStr(Err.Number)
    g_IconTry_V20 = g_IconTry_V20 + 1
    If g_IconTry_V20 < 3 Then SetTimer 0, 0, 8000, AddressOf QR4Marks_IconTimerProc_V20
End Sub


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

    QR4Marks_Log_V20 "FixIcons vao boot=" & CStr(g_IconBoot_V20)
    If Not g_IconBoot_V20 Then
        g_IconBoot_V20 = True
        On Error Resume Next
        SetTimer 0, 0, 6000, AddressOf QR4Marks_IconTimerProc_V20
        On Error GoTo 0
    End If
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
    QR4Marks_Log_V20 "FixIcons ra bars=" & CStr(nBars) & " fixed=" & CStr(fixed)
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

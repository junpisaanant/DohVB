VERSION 5.00
Object = "{A8561640-E93C-11D3-AC3B-CE6078F7B616}#1.0#0"; "VSPRINT7.ocx"
Begin VB.UserControl SVSP 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   9855
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8430
   EditAtDesignTime=   -1  'True
   ScaleHeight     =   9855
   ScaleWidth      =   8430
   ToolboxBitmap   =   "VSView.ctx":0000
   Begin VB.TextBox Text1 
      Height          =   465
      Left            =   7065
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   90
      Visible         =   0   'False
      Width           =   870
   End
   Begin VB.TextBox txtPage 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   900
      TabIndex        =   3
      Top             =   165
      Width           =   555
   End
   Begin VB.ComboBox cboZoom 
      Height          =   315
      Left            =   3660
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   180
      Width           =   975
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00C0C0C0&
      DisabledPicture =   "VSView.ctx":0312
      Height          =   345
      Left            =   5670
      Picture         =   "VSView.ctx":0904
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   165
      Width           =   1215
   End
   Begin VB.CommandButton cmdZoom 
      DisabledPicture =   "VSView.ctx":0EF6
      Height          =   345
      Index           =   1
      Left            =   3240
      Picture         =   "VSView.ctx":1080
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   165
      Width           =   345
   End
   Begin VB.CommandButton cmdZoom 
      DisabledPicture =   "VSView.ctx":120A
      Height          =   345
      Index           =   0
      Left            =   2880
      Picture         =   "VSView.ctx":1394
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   165
      Width           =   345
   End
   Begin VB.CommandButton cmdPage 
      DisabledPicture =   "VSView.ctx":151E
      Height          =   345
      Index           =   3
      Left            =   2490
      Picture         =   "VSView.ctx":1B70
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   165
      Width           =   345
   End
   Begin VB.CommandButton cmdPage 
      DisabledPicture =   "VSView.ctx":1CA8
      Height          =   345
      Index           =   2
      Left            =   2130
      Picture         =   "VSView.ctx":1E32
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   165
      Width           =   345
   End
   Begin VB.CommandButton cmdPage 
      DisabledPicture =   "VSView.ctx":1FBC
      Height          =   345
      Index           =   1
      Left            =   510
      Picture         =   "VSView.ctx":2146
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   165
      Width           =   345
   End
   Begin VB.CommandButton cmdPage 
      Appearance      =   0  'Flat
      BackColor       =   &H80000009&
      DisabledPicture =   "VSView.ctx":22D0
      Height          =   345
      Index           =   0
      Left            =   150
      MaskColor       =   &H00FFFFFF&
      Picture         =   "VSView.ctx":2922
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   165
      Width           =   345
   End
   Begin VSPrinter7LibCtl.VSPrinter VSPrinter 
      Height          =   7875
      Left            =   150
      TabIndex        =   0
      Top             =   600
      Width           =   8130
      _cx             =   14340
      _cy             =   13891
      Appearance      =   0
      BorderStyle     =   1
      Enabled         =   -1  'True
      MousePointer    =   0
      BackColor       =   -2147483643
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty HdrFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _ConvInfo       =   1
      AutoRTF         =   -1  'True
      Preview         =   -1  'True
      DefaultDevice   =   0   'False
      PhysicalPage    =   -1  'True
      AbortWindow     =   -1  'True
      AbortWindowPos  =   0
      AbortCaption    =   "Printing..."
      AbortTextButton =   "Cancel"
      AbortTextDevice =   "on the %s on %s"
      AbortTextPage   =   "Now printing Page %d of"
      FileName        =   ""
      MarginLeft      =   1440
      MarginTop       =   1440
      MarginRight     =   1440
      MarginBottom    =   1440
      MarginHeader    =   0
      MarginFooter    =   0
      IndentLeft      =   0
      IndentRight     =   0
      IndentFirst     =   0
      IndentTab       =   720
      SpaceBefore     =   0
      SpaceAfter      =   0
      LineSpacing     =   100
      Columns         =   1
      ColumnSpacing   =   180
      ShowGuides      =   2
      LargeChangeHorz =   300
      LargeChangeVert =   300
      SmallChangeHorz =   30
      SmallChangeVert =   30
      Track           =   0   'False
      ProportionalBars=   -1  'True
      Zoom            =   0
      ZoomMode        =   5
      ZoomMax         =   400
      ZoomMin         =   10
      ZoomStep        =   25
      EmptyColor      =   -2147483636
      TextColor       =   0
      HdrColor        =   0
      BrushColor      =   0
      BrushStyle      =   0
      PenColor        =   0
      PenStyle        =   0
      PenWidth        =   0
      PageBorder      =   0
      Header          =   ""
      Footer          =   ""
      TableSep        =   "|;"
      TableBorder     =   7
      TablePen        =   0
      TablePenLR      =   0
      TablePenTB      =   0
      NavBar          =   0
      NavBarColor     =   -2147483633
      ExportFormat    =   0
      URL             =   ""
      Navigation      =   1
      NavBarMenuText  =   "Whole &Page|Page &Width|&Two Pages|Thumb&nail"
   End
   Begin VB.Label lblTotalPage 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FAD68B&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   315
      Left            =   1530
      TabIndex        =   10
      Top             =   165
      Width           =   555
   End
End
Attribute VB_Name = "SVSP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit
Private Const MODULE_NAME As String = "SVSP"

Private Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type
Private Const CB_FINDSTRING = &H14C&
Private Const LB_FINDSTRING = &H18F&
Private Const CB_FINDSTRINGEXACT = &H158&
Private Const LB_FINDSTRINGEXACT = &H1A2&
Private Const CB_SHOWDROPDOWN = &H14F&
Private Const CB_SETDROPPEDWIDTH = &H160&
Private Const BDR_RAISEDINNER = &H4

Private Const EM_GETLINECOUNT = &HBA
Private Const EM_LINEINDEX = &HBB
Private Const EM_LINELENGTH = &HC1


Private Const BF_LEFT = &H1
Private Const BF_RIGHT = &H4
Private Const BF_TOP = &H2
Private Const BF_BOTTOM = &H8
Private Const BF_RECT = (BF_LEFT Or BF_TOP Or BF_RIGHT Or BF_BOTTOM)
Private Declare Function GetClientRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function DrawEdge Lib "user32" (ByVal hdc As Long, qrc As RECT, ByVal edge As Long, ByVal grfFlags As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private m_Col() As Long
Private mFont As StdFont
Private m_tableCell As Variant
Event Afterfooter()
Event AfterHeader()
Event AfterUserPage()
Event AfterUserScroll()
Event AfterUserZoom()
Event BeforeFooter()
Event BeforeHeader()
Event BeforeTableCell(Row, col, txt, KeepFiring)
Event BeforeUserPage(NewPage)
Event BeforeUserScroll(Cancel)
Event BeforeUserZoom(NewZoom)
Event Click()
Event DblClick()
Event EndDoc()
Event MouseZoom(NewZoom)
Event EndPage()
Event Error()
Event LoadingDoc(Page, Of, Cancel)
Event NewColumn()
Event NewLine()
Event NewPage()
Event ReadyStateChange()
Event ResetDC()
Event SavingDoc(Page, Of, Cancel)
Event StartDoc()
Event Back()
Private mLock As clsLockUI
Private mTotalPage As Long

Public Property Let ptxtPage(pPage As String)
   txtPage.Text = pPage
End Property

Public Sub cboAddIndex(pData As String)
   cboZoom.AddItem (pData)
End Sub

Public Property Let Text(pData As String)
   VSPrinter.Text = pData
End Property

Public Property Get CurrentPage() As Long
   CurrentPage = VSPrinter.CurrentPage
End Property

Public Sub cboClear()
   txtPage.Text = ""
End Sub
Public Property Get ZoomSize() As String
   ZoomSize = cboZoom.Text
End Property
Public Property Get ZoomListIndex() As Long
   ZoomListIndex = cboZoom.ListIndex
End Property
Public Property Let ZoomListIndex(pIndex As Long)
   cboZoom.ListIndex = pIndex
End Property
Public Property Get ZoomListCount() As Long
   ZoomListIndex = cboZoom.ListCount
End Property
Private Sub cboZoom_Change()
   If val(cboZoom.Text) < VSPrinter.ZoomMin Or val(cboZoom.Text) > VSPrinter.ZoomMax Then Exit Sub
   VSPrinter.Zoom = val(cboZoom.Text)
   cmdZoom(1).Enabled = (cboZoom.ListIndex < cboZoom.ListCount - 1)
   cmdZoom(0).Enabled = (cboZoom.ListIndex > 0)
End Sub

Private Sub cboZoom_Click()
On Error GoTo ErrHandle
   'If Not mLock.LockUI Then
   '   Exit Sub
   'End If
   VSPrinter.Zoom = val(cboZoom.Text)
   cmdZoom(1).Enabled = (cboZoom.ListIndex < cboZoom.ListCount - 1)
   cmdZoom(0).Enabled = (cboZoom.ListIndex > 0)
BEFORE_EXIT:
   'If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   'If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboZoom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBack_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   RaiseEvent Back
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBack_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPage_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim p As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If
   p = VSPrinter.PreviewPage
   Select Case Index
   Case 0: p = 1
   Case 1: If p > 1 Then p = p - 1
   Case 2: If p < VSPrinter.PageCount Then p = p + 1
   Case 3: If p < VSPrinter.PageCount Then p = VSPrinter.PageCount
   End Select
   txtPage.Text = p
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPage_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPage_GotFocus(Index As Integer)
'   Select Case Index
'      Case 0
'         cmdPage(Index).Picture = LoadResPicture("FIRSTH", vbResBitmap)
'      Case 1
'         cmdPage(Index).Picture = LoadResPicture("PREVH", vbResBitmap)
'      Case 2
'         cmdPage(Index).Picture = LoadResPicture("NEXTH", vbResBitmap)
'      Case 3
'         cmdPage(Index).Picture = LoadResPicture("LASTH", vbResBitmap)
'   End Select
End Sub

Private Sub cmdPage_LostFocus(Index As Integer)
   Select Case Index
      Case 0
         'cmdPage(Index).Picture = LoadResPicture("FIRST", vbResBitmap)
      Case 1
         'cmdPage(Index).Picture = LoadResPicture("PREV", vbResBitmap)
      Case 2
         'cmdPage(Index).Picture = LoadResPicture("NEXT", vbResBitmap)
      Case 3
         'cmdPage(Index).Picture = LoadResPicture("LAST", vbResBitmap)
   End Select
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If cmdPrint.Value = False Then Exit Sub
   cmdPrint.Value = False
   Set frmPrintDialog.vsPrinterObject = VSPrinter
   mLock.UnlockUI
   frmPrintDialog.Show vbModal, UserControl.Parent
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdZoom_Click(Index As Integer)
On Error GoTo ErrHandle
   If Index = 0 Then
      If cboZoom.ListIndex > 0 Then cboZoom.ListIndex = cboZoom.ListIndex - 1
   Else
      If cboZoom.ListIndex < cboZoom.ListCount - 1 Then cboZoom.ListIndex = cboZoom.ListIndex + 1
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdZoom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPage_Change()
   Dim i As Integer

   i = val(txtPage.Text)
   If i <= 0 Then Exit Sub
   If i > VSPrinter.PageCount Then Exit Sub
   lblTotalPage.Caption = VSPrinter.PageCount
   VSPrinter.PreviewPage = i
   cmdPage(0).Enabled = (i > 1)
   cmdPage(1).Enabled = (i > 1)
   cmdPage(2).Enabled = (i < VSPrinter.PageCount)
   cmdPage(3).Enabled = (i < VSPrinter.PageCount)
End Sub

Private Sub UserControl_Initialize()
   Dim i As Integer
   Dim tmpfont As StdFont
   Set mLock = New clsLockUI
   VSPrinter.Clear
   VSPrinter.FontName = "AngsanaUPC"
   VSPrinter.FontSize = 12
   VSPrinter.TableBorder = tbNone
   cboZoom.Clear
   For i = 50 To 200 Step 25
      cboZoom.AddItem Format$(i, "@@@@ %")
   Next
   With VSPrinter
      .ZoomMin = 50
      .ZoomMax = 200
      .ZoomStep = 25
   End With
   cmdPage(0).Enabled = False
   cmdPage(1).Enabled = False
   cmdPage(2).Enabled = (VSPrinter.PageCount > 1)
   cmdPage(3).Enabled = (VSPrinter.PageCount > 1)
End Sub

Private Sub UserControl_Paint()
   Dim rc As RECT

   GetClientRect UserControl.hwnd, rc
   rc.Top = rc.Top + 1
   DrawEdge UserControl.hdc, rc, BDR_RAISEDINNER, BF_RECT
End Sub

Private Sub UserControl_Show()

'   Dim ctl As Control
'   Dim i As Long
'   If Not gCmdColl Is Nothing Then
'      For Each ctl In UserControl.Controls
'         If (TypeOf ctl Is ComboBox) Then
'               Call gCmdColl.Add(ctl)
'               Call gCmdHwnd.Add(ctl.hwnd)
'
'         End If
'      Next ctl
'   End If
End Sub

Private Sub VSPrinter_AfterUserZoom()
   If VSPrinter.Zoom < VSPrinter.ZoomMin + 5 Then
      VSPrinter.Zoom = VSPrinter.ZoomMin
   End If
   cboZoom.ListIndex = FindStringIndex(cboZoom, Format(Fix(VSPrinter.Zoom), "@@@@ %"), True)
   If cboZoom.ListIndex = -1 Then
      cboZoom.Text = "Custom(" & Format(VSPrinter.Zoom, "##0.00") & " %)"
   End If
   cmdZoom(1).Enabled = (cboZoom.ListIndex < cboZoom.ListCount - 1)
   cmdZoom(0).Enabled = (cboZoom.ListIndex > 0)
   RaiseEvent AfterUserZoom
End Sub

Private Function FindStringIndex(Obj As Object, s As String, Optional pExact As Boolean = False) As Long
On Error GoTo ErrHandle
   If TypeOf Obj Is ComboBox Then
      If pExact Then
         FindStringIndex = SendMessage(Obj.hwnd, CB_FINDSTRINGEXACT, -1&, ByVal s)
      Else
         FindStringIndex = SendMessage(Obj.hwnd, CB_FINDSTRING, -1&, ByVal s)
      End If
   ElseIf TypeOf Obj Is ListBox Then
      If pExact Then
         FindStringIndex = SendMessage(Obj.hwnd, LB_FINDSTRINGEXACT, -1&, ByVal s)
      Else
         FindStringIndex = SendMessage(Obj.hwnd, LB_FINDSTRING, -1&, ByVal s)
      End If
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindStringIndex")
   Err.Raise gErrhandler.LastErrNo, "FindStringIndex", gErrhandler.LastErrMsg
End Function
Private Sub VSPrinter_EndDoc()
   Dim i As Integer
   txtPage.Text = 1
   txtPage.Enabled = VSPrinter.PageCount > 1
   cboZoom.Enabled = VSPrinter.PageCount > 0
   RaiseEvent EndDoc
End Sub

Private Sub VSPrinter_StartDoc()
   With VSPrinter
      .PreviewPage = 1
      .Zoom = 100
      txtPage.Text = 0
      VSPrinter_MouseZoom 100
   End With
   RaiseEvent StartDoc
End Sub

Public Property Get FontName() As String
On Error GoTo 0
   FontName = UserControl.FontName
End Property

Public Property Let FontName(pFont As String)
On Error GoTo 0
   VSPrinter.FontName = pFont
End Property

Public Property Let Preview(pData As Boolean)
   VSPrinter.Preview = pData
End Property

Public Property Get Preview() As Boolean
   Preview = VSPrinter.Preview
End Property

Public Property Let currentX(pData As Variant)
   VSPrinter.currentX = pData
End Property

Public Property Get currentX() As Variant
   currentX = VSPrinter.currentX
End Property

Public Property Let currentY(pData As Variant)
   VSPrinter.currentY = pData
End Property

Public Property Get currentY() As Variant
   currentY = VSPrinter.currentY
End Property

Public Property Let FontBold(pData As Boolean)
   VSPrinter.FontBold = pData
End Property

Public Property Get FontBold() As Boolean
   FontBold = VSPrinter.FontBold
End Property

Public Property Let FontSize(pData As Integer)
   VSPrinter.FontSize = pData
End Property

Public Property Get FontSize() As Integer
   FontSize = VSPrinter.FontSize
End Property

Public Property Let TotalPage(Value As Long)
   mTotalPage = Value
   lblTotalPage.Caption = Value
End Property

Public Property Get TotalPage() As Long
   TotalPage = mTotalPage
End Property

Public Sub TableCell(Data As Variant, CellSetting As TableCellSettings, Optional Row1 As Variant, Optional Col1 As Variant, Optional Row2 As Variant, Optional Col2 As Variant, Optional UnderChar As String, Optional percentUnderChar As Variant)
   Dim Y As Double
   Dim x As Double
   Dim r As Variant
   Dim c As Long
   Dim i As Long
   Dim Curx As Double
   Dim Cury As Double
   Dim percent As Long
   Dim Lenght As Double
   Curx = VSPrinter.currentX
   Cury = VSPrinter.currentY
   If IsMissing(percentUnderChar) Then
      percent = 100
   Else
      percent = percentUnderChar
   End If
   If Row1 = "" Then
      r = 1
   Else
      r = Row1
   End If
   If Col1 = "" Then
      c = 0
   Else
      c = Col1 - 1
   End If
   Y = VSPrinter.currentY
   If c = 0 Then
      x = VSPrinter.MarginLeft
   Else
      x = VSPrinter.MarginLeft + m_Col(c - 1)
   End If
   Lenght = (percent / 100) * (VSPrinter.MarginLeft + m_Col(c))
   VSPrinter.TableCell(CellSetting, Row1, Col1, Row2, Col2) = Data
   If Trim(Col1) <> "" And Trim(UnderChar) <> "" Then
      For i = 1 To r
         Y = Y + (VSPrinter.LineSpacing / 2)
      Next
      VSPrinter.currentY = Y
      VSPrinter.currentX = x
      Do While x < Lenght
         VSPrinter.Text = UnderChar
         x = x + VSPrinter.TextWidth(UnderChar)
      Loop
   End If
   VSPrinter.currentX = Curx
   VSPrinter.currentY = Cury
End Sub

Public Property Let TableBorder(pData As TableBorderSettings)
   VSPrinter.TableBorder = pData
End Property

Public Property Get TableBorder() As TableBorderSettings
   TableBorder = VSPrinter.TableBorder
End Property

Public Property Let HdrFontName(pData As String)
   VSPrinter.HdrFontName = pData
End Property

Public Property Get HdrFontName() As String
   HdrFontName = VSPrinter.HdrFontName
End Property

Public Property Let HdrFontSize(pData As Integer)
   VSPrinter.HdrFontSize = pData
End Property

Public Property Get HdrFontSize() As Integer
   HdrFontSize = VSPrinter.HdrFontSize
End Property

Public Property Let PenWidth(pData As Integer)
   VSPrinter.PenWidth = pData
End Property

Public Property Get PenWidth() As Integer
   PenWidth = VSPrinter.PenWidth
End Property

Public Property Let PaperSize(pData As PaperSizeSettings)
   VSPrinter.PaperSize = pData
End Property

Public Property Get PaperSize() As PaperSizeSettings
   PaperSize = VSPrinter.PaperSize
End Property

Public Property Let MarginTop(pData As Variant)
   VSPrinter.MarginTop = pData
End Property

Public Property Get MarginTop() As Variant
   MarginTop = VSPrinter.MarginTop
End Property

Public Property Let MarginBottom(pData As Variant)
   VSPrinter.MarginBottom = pData
End Property

Public Property Get MarginBottom() As Variant
   MarginBottom = VSPrinter.MarginBottom
End Property

Public Property Let MarginLeft(pData As Variant)
   VSPrinter.MarginLeft = pData
End Property

Public Property Get MarginLeft() As Variant
   MarginLeft = VSPrinter.MarginLeft
End Property

Public Property Let MarginRight(pData As Variant)
   VSPrinter.MarginRight = pData
End Property

Public Property Get MarginRight() As Variant
   MarginRight = VSPrinter.MarginRight
End Property

Public Property Let Orientation(pData As OrientationSettings)
   VSPrinter.Orientation = pData
End Property

Public Property Get Orientation() As OrientationSettings
   Orientation = VSPrinter.Orientation
End Property

Public Property Let PageHeight(pData As Variant)
   VSPrinter.PageHeight = pData
End Property

Public Property Get PageHeight() As Variant
   PageHeight = VSPrinter.PageHeight
End Property

Public Property Let PageWidth(pData As Variant)
   VSPrinter.PageWidth = pData
End Property

Public Property Get PageWidth() As Variant
   PageWidth = VSPrinter.PageWidth
End Property

Public Property Let PaperWidth(pData As Variant)
   VSPrinter.PaperWidth = pData
End Property

Public Property Get PaperWidth() As Variant
   PaperWidth = VSPrinter.PaperWidth
End Property

Public Property Let PaperHeight(pData As Variant)
   VSPrinter.PaperHeight = pData
End Property

Public Property Get PaperHeight() As Variant
   PaperHeight = VSPrinter.PaperHeight
End Property

Public Property Let HdrFontBold(pData As Boolean)
   VSPrinter.HdrFontBold = pData
End Property

Public Property Get HdrFontBold() As Boolean
   HdrFontBold = VSPrinter.HdrFontBold
End Property

Public Sub AddTable(ByVal Format As String, Header As String, Body As String, colsize() As Long, Optional HeaderShade As Variant, Optional bodyShade As Variant, Optional Append As Variant)
   Dim tmpFormat As String
   Dim tmpDataH As String
   Dim tmpDataB As String
   Dim pLenght() As String
   Dim pDataCutH() As String
   Dim pDataCutB() As String
   Dim tmpstr As String
   Dim presultH As String
   Dim presultB As String
   Dim i As Long
   tmpFormat = VSP_CalTable(Format, CLng(PageWidth) - CLng(MarginLeft) - CLng(MarginRight), colsize())
   Format = Replace(tmpFormat, "<", "")
   Format = Replace(Format, "^", "")
   Format = Replace(Format, ">", "")
   Format = Replace(Format, ";", "")
   pLenght = Split(Format, "|")
   pDataCutH = Split(Header, "|")
   pDataCutB = Split(Body, "|")
   ReDim m_Col(UBound(pLenght())) As Long
   Text1.FontName = UserControl.VSPrinter.FontName
   Text1.FontSize = UserControl.VSPrinter.FontSize
   For i = 0 To UBound(pLenght)
      m_Col(i) = colsize(i)
      If UBound(pDataCutH()) > 0 Then
         If i <> UBound(pLenght()) Then
            presultH = presultH & ThaiCut(Text1, pDataCutH(i), CDbl(pLenght(i))) & "|"
         Else
            presultH = presultH & ThaiCut(Text1, pDataCutH(i), CDbl(pLenght(i)))
         End If
      End If
      If UBound(pDataCutB()) > 0 Then
         If i <> UBound(pLenght()) Then
            presultB = presultB & ThaiCut(Text1, pDataCutB(i), CDbl(pLenght(i))) & "|"
         Else
            presultB = presultB & ThaiCut(Text1, pDataCutB(i), CDbl(pLenght(i)))
         End If
      End If
   Next
   Call VSPrinter.AddTable(tmpFormat, presultH, presultB, HeaderShade, bodyShade, Append)
End Sub

Public Sub DrawLine(x1 As Variant, y1 As Variant, Optional x2 As Variant, Optional y2 As Variant)
   Call VSPrinter.DrawLine(x1, y1, x2, y2)
End Sub

Public Sub EndDoc()
   Call VSPrinter.EndDoc
End Sub

Public Sub StartDoc()
   Call VSPrinter.StartDoc
End Sub
Public Sub Clear()
   Call VSPrinter.Clear
End Sub

Public Sub StartTable()
   Call VSPrinter.StartTable
End Sub

Public Sub EndTable()
   Call VSPrinter.EndTable
End Sub

Public Sub NewPage()
   Call VSPrinter.NewPage
End Sub

Private Sub UserControl_Resize()
   VSPrinter.Width = UserControl.Width - cmdPage(0).Left
   VSPrinter.Left = cmdPage(0).Left
   VSPrinter.Height = UserControl.Height - 600
End Sub

Private Sub VSPrinter_AfterFooter()
   RaiseEvent Afterfooter
End Sub

Private Sub VSPrinter_AfterHeader()
   RaiseEvent AfterHeader
End Sub

Private Sub VSPrinter_AfterUserPage()
   RaiseEvent AfterUserPage
End Sub

Private Sub VSPrinter_AfterUserScroll()
   RaiseEvent AfterUserScroll
End Sub

Private Sub VSPrinter_BeforeFooter()
   RaiseEvent BeforeFooter
End Sub

Private Sub VSPrinter_BeforeHeader()
   RaiseEvent BeforeHeader
End Sub

Private Sub VSPrinter_BeforeTableCell(ByVal Row As Long, ByVal col As Long, Text As String, KeepFiring As Boolean)
   RaiseEvent BeforeTableCell(Row, col, Text, KeepFiring)
End Sub

Private Sub VSPrinter_BeforeUserPage(NewPage As Integer)
   RaiseEvent BeforeUserPage(NewPage)
End Sub

Private Sub VSPrinter_BeforeUserScroll(Cancel As Boolean)
   RaiseEvent BeforeUserScroll(Cancel)
End Sub

Private Sub VSPrinter_BeforeUserZoom(NewZoom As Integer)
   RaiseEvent BeforeUserZoom(NewZoom)
End Sub

Private Sub VSPrinter_Click()
   RaiseEvent Click
End Sub

Private Sub VSPrinter_DblClick()
   RaiseEvent DblClick
End Sub

Private Sub VSPrinter_MouseZoom(NewZoom As Integer)
   Static Working As Boolean
   RaiseEvent MouseZoom(NewZoom)
   If NewZoom > 0 Then
      If Working Then Exit Sub
      Working = True
      cboZoom.ListIndex = (NewZoom - VSPrinter.ZoomMin) / VSPrinter.ZoomStep
      Working = False
   End If
End Sub

Private Sub VSPrinter_EndPage()
   RaiseEvent EndPage
End Sub

Private Sub VSPrinter_Error()
   RaiseEvent Error
End Sub

Private Sub VSPrinter_LoadingDoc(ByVal Page As Integer, ByVal Of As Integer, Cancel As Boolean)
   RaiseEvent LoadingDoc(Page, Of, Cancel)
End Sub

Private Sub VSPrinter_NewColumn()
   RaiseEvent NewColumn
End Sub

Private Sub VSPrinter_NewLine()
   RaiseEvent NewLine
End Sub

Private Sub VSPrinter_NewPage()
   RaiseEvent NewPage
End Sub

Private Sub VSPrinter_ReadyStateChange(ByVal ReadyState As Long)
   RaiseEvent ReadyStateChange
End Sub

Private Sub VSPrinter_ResetDC()
   RaiseEvent ResetDC
End Sub

Private Sub VSPrinter_SavingDoc(ByVal Page As Integer, ByVal Of As Integer, Cancel As Boolean)
   RaiseEvent SavingDoc(Page, Of, Cancel)
End Sub


Private Sub HilightText(Obj As Object)
On Error GoTo ErrHandle
   With Obj
      .SelStart = 0
      .SelLength = Len(.Text)
   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightText")
   Resume Next
End Sub

Private Function VSP_CalTable(ByVal pRaw As String, pWidth As Long, pPer() As Long) As String
Dim strTemp As String
Dim i As Long
Dim Count As Long
Dim iPer As Long
Dim tPer As Long
Dim total As Long
Dim Prefix() As String
Dim Value() As Long
Dim iTemp As Long
   
   pRaw = Trim$(pRaw)
   If Len(pRaw) <= 0 Then
      VSP_CalTable = ""
      Exit Function
   End If
   Count = 0
   iPer = 1
   total = 0
   strTemp = ""
   While iPer <= Len(pRaw)
      If val(Mid$(pRaw, iPer, 1)) <= 0 Then
         strTemp = strTemp & Mid$(pRaw, iPer, 1)
      Else
         Count = Count + 1
         ReDim Preserve Prefix(Count)
         ReDim Preserve Value(Count)
         Prefix(Count) = strTemp
         tPer = InStr(iPer, pRaw, "|")
         If tPer <= 0 Then tPer = InStr(iPer, pRaw, ";")

         Value(Count) = val(Mid$(pRaw, iPer, tPer - iPer))
         total = total + Value(Count)
         iPer = tPer
         strTemp = ""
      End If
      iPer = iPer + 1
   Wend
   strTemp = ""
   ReDim pPer(Count)
   For i = 1 To Count - 1
      iTemp = CInt((Value(i) * pWidth) / total)
      strTemp = strTemp & Trim$(Prefix(i)) & Trim$(Str$(iTemp)) & "|"
      If i = 1 Then
         pPer(i - 1) = iTemp
      Else
         pPer(i - 1) = pPer(i - 2) + iTemp
      End If
   Next i
   strTemp = strTemp & Trim$(Prefix(i)) & Trim$(Str$(((Value(i) * pWidth) / total))) & ";"
   If i > 1 Then
      iTemp = CInt((Value(i) * pWidth) / total)
      pPer(i - 1) = pPer(i - 2) + iTemp
   End If
   VSP_CalTable = strTemp
End Function


Private Function ThaiCut(ctl As TextBox, txt As String, ByVal Width As Long) As String
'Comments on the width parameter:
'  The width parameter you pass into this function will use to set the width of the text box,
'so the measurment of width depending on form setting or container control (if you place the
'text box on container control rather than form). Please beware about this.
   On Error GoTo ErrorHandler
   Const FUNC_NAME = "ThaiCut"
   Dim hwnd As Long
   Dim sel_start As Long
   Dim sel_length As Long
   Dim s As String
   Dim i As Long
   Dim n As Long
   
   ctl.Width = Width
   ctl.Text = txt
   hwnd = ctl.hwnd
   n = SendMessage(hwnd, EM_GETLINECOUNT, 0, ByVal 0&)
   For i = 0 To n - 1
      sel_start = SendMessage(hwnd, EM_LINEINDEX, i, ByVal 0&)
      sel_length = SendMessage(hwnd, EM_LINELENGTH, sel_start, ByVal 0&)
      If i > 0 Then s = s & vbCrLf
      s = s & Mid$(ctl, sel_start + 1, sel_length)
   Next
   ctl.Text = ""
   ThaiCut = s
   
   Exit Function
ErrorHandler:
   Call gErrhandler.LogError(MODULE_NAME, FUNC_NAME)
   'Call Err.Raise(gErrHandler.LastErrNo, , gErrHandler.LastErrNo)
End Function

Public Property Get VSPObject() As VSPrinter7LibCtl.VSPrinter
   Set VSPObject = UserControl.VSPrinter
End Property

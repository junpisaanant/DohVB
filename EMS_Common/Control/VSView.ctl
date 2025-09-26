VERSION 5.00
Object = "{A8561640-E93C-11D3-AC3B-CE6078F7B616}#1.0#0"; "VSPRINT7.ocx"
Begin VB.UserControl SVSP 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   9855
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8430
   EditAtDesignTime=   -1  'True
   LockControls    =   -1  'True
   ScaleHeight     =   9855
   ScaleWidth      =   8430
   ToolboxBitmap   =   "VSView.ctx":0000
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
      TabIndex        =   7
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
      TabIndex        =   6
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
      TabIndex        =   5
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
      TabIndex        =   4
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
      TabIndex        =   3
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
   Begin EMS.SmartTextBox txtPage 
      Height          =   315
      Left            =   900
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   180
      Width           =   495
      _ExtentX        =   873
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   13860691
      DisableBackColor=   16777215
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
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
   Begin EMS.SmartTextBox txtTotalPage 
      Height          =   315
      Left            =   1590
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   180
      Width           =   495
      _ExtentX        =   873
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   13860691
      DisableBackColor=   16777215
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "/"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1410
      TabIndex        =   10
      Top             =   240
      Width           =   165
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
   left As Long
   Top As Long
   right As Long
   Bottom As Long
End Type
Private Const BDR_RAISEDINNER = &H4
Private Const BF_LEFT = &H1
Private Const BF_RIGHT = &H4
Private Const BF_TOP = &H2
Private Const BF_BOTTOM = &H8
Private Const BF_RECT = (BF_LEFT Or BF_TOP Or BF_RIGHT Or BF_BOTTOM)
Private Declare Function GetClientRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function DrawEdge Lib "user32" (ByVal hdc As Long, qrc As RECT, ByVal edge As Long, ByVal grfFlags As Long) As Long
Private m_Col() As Long
Private mFont As StdFont
Private m_tableCell As Variant
Private mIsReportOfForm As Boolean
Event Afterfooter()
Event AfterHeader()
Event AfterUserPage()
Event AfterUserScroll()
Event AfterUserZoom()
Event BeforeFooter()
Event BeforeHeader()
Event BeforeTableCell(row, COL, txt, KeepFiring)
Event BeforeUserPage(NewPage)
Event BeforeUserScroll(Cancel)
Event BeforeUserZoom(NewZoom)
Event Click()
Event DblClick()
Event EndDoc()
Event MouseZoom(NewZoom)
Event EndPage()
Event error()
Event LoadingDoc(page, Of, Cancel)
Event NewColumn()
Event NewLine()
Event NewPage()
Event ReadyStateChange()
Event ResetDC()
Event SavingDoc(page, Of, Cancel)
Event StartDoc()
Event Back()
Private mLock As clsLockUI
Private mTotalPage As Long
Private bThaiNumber As Boolean
Private mTabSep As String
Private mfsoFile As FileSystemObject
Private mstrFileName As String
Private mfGet As file
Private mtsmFile As TextStream
Private blnSaveFile As Boolean
Private blnCancelPrintFile  As Boolean
Private mFontName As String
Private mFormatFileType1 As String
Private mFormatFileType2 As String
Private mFileType As String
Private mNewLineSymbol As String
Private mBlnPrintData As Boolean
Private mBlnExportData As Boolean

' /* 16/08/2012
Private frmPrintDialogEX As Form

' /* 26/06/2013
Private mExportColHeader As String
Private mExportCol As String

' /* 10/03/2017
Private mAppendColPos() As Integer
Private mAppendColData() As String

Public Property Let AutoRTF(value As Boolean)
   VSPrinter.AutoRTF = value
End Property

Public Property Set SetFormPrintDialog(frm As Form)
   Set frmPrintDialogEX = frm
End Property
'*/

Public Property Get VSPrinterObj() As VSPrinter
   Set VSPrinterObj = VSPrinter
End Property
Public Property Let TableSep(val As String)
   mTabSep = val
End Property

Public Property Get newlineSymbol() As String
   newlineSymbol = mNewLineSymbol
End Property

Public Property Let newlineSymbol(sVal As String)
   mNewLineSymbol = sVal
End Property

Public Property Get ForcePrintData() As Boolean
   ForcePrintData = mBlnPrintData
End Property

Public Property Let ForcePrintData(sVal As Boolean)
   mBlnPrintData = sVal
End Property

Public Property Get ForceExportData() As Boolean
   ForceExportData = mBlnExportData
End Property

Public Property Let ForceExportData(sVal As Boolean)
   mBlnExportData = sVal
End Property

Public Property Get tsmFile() As TextStream
Set mtsmFile = tsmFile
End Property

Public Sub FreeLine()
   If mBlnPrintData Then
      VSPrinter = ""
   End If
   
   If Not mtsmFile Is Nothing And Not blnCancelPrintFile Then
      On Error Resume Next
         If mBlnExportData Then
            Call mtsmFile.WriteLine("")
         End If
      On Error GoTo 0
   End If
End Sub

Public Property Let ThaiNumber(NewVal As Boolean)
   bThaiNumber = NewVal
End Property

Public Property Let FileName(NewVal As String)

   mstrFileName = NewVal
   
   mFileType = Mid$(NewVal, InStrRev(NewVal, ".") + 1, Len(NewVal))
   
   If mFileType = "csv" Or mFileType = "CSV" Then
      mFormatFileType1 = ","
      mFormatFileType2 = """"
   ElseIf mFileType = "txt" Or mFileType = "TXT" Then
      mFormatFileType1 = "|"
      mFormatFileType2 = ""
   Else
      mFormatFileType1 = "|"
      mFormatFileType2 = ""
   End If
   
End Property
Public Property Let ColumnSpacing(val As Double)
   Me.ColumnSpacing = val
End Property
Public Property Get ColumnSpacing() As Double
   ColumnSpacing = Me.ColumnSpacing
End Property

Public Property Get FileName() As String
   FileName = mstrFileName
End Property

Public Property Let CancelPrintFile(NewVal As Boolean)
   blnCancelPrintFile = NewVal
End Property

Public Property Get CancelPrintFile() As Boolean
   CancelPrintFile = blnCancelPrintFile
End Property

Public Property Let SaveFile(NewVal As Boolean)
   blnSaveFile = NewVal
End Property

Public Property Get SaveFile() As Boolean
   SaveFile = blnSaveFile
End Property

Public Property Let ptxtPage(pPage As String)
   txtPage.Text = pPage
End Property

Public Sub cboAddIndex(pData As String)
   cboZoom.AddItem (pData)
End Sub

Public Property Let Header(pValue As String)
   VSPrinter.Header = pValue
End Property

Public Property Let Footer(pValue As String)
   VSPrinter.Footer = pValue
End Property

Public Property Let MarginFooter(pValue As Variant)
   VSPrinter.MarginFooter = pValue
End Property

Public Property Let Text(pData As String)
   If bThaiNumber Then pData = ToThaiNumber(pData)
   
   If mBlnPrintData Then
      VSPrinter.Text = pData
   End If
   If Not mtsmFile Is Nothing And Not blnCancelPrintFile Then
      On Error Resume Next
      If mBlnExportData Then
         If InStr(1, pData, vbCrLf) <> 0 Then
            Call mtsmFile.Write(mExportCol & pData)
         Else
            Call mtsmFile.Write(mFormatFileType2 & mExportCol & pData & mFormatFileType2 & mFormatFileType1)
         End If
         mExportCol = ""
      End If
      On Error GoTo 0
   End If
End Property

Public Property Let TextAlign(pData As TextAlignSettings)
   VSPrinter.TextAlign = pData
End Property

Public Property Get CurrentPage() As Long
   CurrentPage = VSPrinter.CurrentPage
End Property

'/* 11/05/2004
Public Property Let CalcText(pData As String)
   VSPrinter.CalcText = pData
End Property
'*/


'/* 30/4/2004
Public Property Let penStyle(pData As PenStyleSettings)
   VSPrinter.penStyle = pData
End Property
Public Property Get penStyle() As PenStyleSettings
   penStyle = VSPrinter.penStyle
End Property
'*/

'/* 20/4/2004
Public Property Get FontUnderline() As Boolean
   FontUnderline = VSPrinter.FontUnderline
End Property
Public Property Let FontUnderline(pData As Boolean)
   VSPrinter.FontUnderline = pData
End Property
Public Property Let CalcTable(pData As String)
   VSPrinter.CalcTable = pData 'pData=format & data
End Property
'*/

'/* 8/4/2004
Public Property Get PageCount() As Long
   PageCount = VSPrinter.PageCount
End Property
Public Sub StartOverlay(page As Integer)
   VSPrinter.StartOverlay page
End Sub
Public Sub EndOverlay()
   VSPrinter.EndOverlay
End Sub
'*/


Public Sub cboClear()
   txtPage.Text = ""
End Sub
Public Property Get ZoomSize() As String
   ZoomSize = cboZoom.Text
End Property
Public Property Get ZoomListIndex() As Long
   ZoomListIndex = cboZoom.listindex
End Property
Public Property Let ZoomListIndex(pIndex As Long)
   cboZoom.listindex = pIndex
End Property
Public Property Get ZoomListCount() As Long
   ZoomListIndex = cboZoom.ListCount
End Property
Private Sub cboZoom_Change()
   If val(cboZoom.Text) < VSPrinter.ZoomMin Or val(cboZoom.Text) > VSPrinter.ZoomMax Then Exit Sub
   VSPrinter.Zoom = val(cboZoom.Text)
   cmdZoom(1).Enabled = (cboZoom.listindex < cboZoom.ListCount - 1)
   cmdZoom(0).Enabled = (cboZoom.listindex > 0)
End Sub

Private Sub cboZoom_Click()
On Error GoTo ErrHandle
   'If Not mLock.LockUI Then
   '   Exit Sub
   'End If
   VSPrinter.Zoom = val(cboZoom.Text)
   cmdZoom(1).Enabled = (cboZoom.listindex < cboZoom.ListCount - 1)
   cmdZoom(0).Enabled = (cboZoom.listindex > 0)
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
   Select Case Index
      Case 0
         cmdPage(Index).Picture = LoadResPicture("FIRSTPAGE", vbResBitmap)
      Case 1
         cmdPage(Index).Picture = LoadResPicture("PREVPAGE", vbResBitmap)
      Case 2
         cmdPage(Index).Picture = LoadResPicture("NEXTPAGE", vbResBitmap)
      Case 3
         cmdPage(Index).Picture = LoadResPicture("LASTPAGE", vbResBitmap)
   End Select
End Sub

Private Sub cmdPage_LostFocus(Index As Integer)
   Select Case Index
      Case 0
         cmdPage(Index).Picture = LoadResPicture("FIRSTPAGE", vbResBitmap)
      Case 1
         cmdPage(Index).Picture = LoadResPicture("PREVPAGE", vbResBitmap)
      Case 2
         cmdPage(Index).Picture = LoadResPicture("NEXTPAGE", vbResBitmap)
      Case 3
         cmdPage(Index).Picture = LoadResPicture("LASTPAGE", vbResBitmap)
   End Select
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If cmdPrint.value = False Then Exit Sub
   cmdPrint.value = False
   
   '/* 16/8/2012
   Dim frmPrintDlg As Form
   Set frmPrintDlg = frmPrintDialog
   If Not frmPrintDialogEX Is Nothing Then Set frmPrintDlg = frmPrintDialogEX
   '*/
   
   Set frmPrintDlg.vsPrinterObject = VSPrinter ' frmPrintDialog -> frmPrintDlg
   mLock.UnlockUI
   frmPrintDlg.show vbModal, UserControl.Parent ' frmPrintDialog -> frmPrintDlg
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
      If cboZoom.listindex > 0 Then cboZoom.listindex = cboZoom.listindex - 1
   Else
      If cboZoom.listindex < cboZoom.ListCount - 1 Then cboZoom.listindex = cboZoom.listindex + 1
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
   txtTotalPage.Text = VSPrinter.PageCount
   VSPrinter.PreviewPage = i
   cmdPage(0).Enabled = (i > 1)
   cmdPage(1).Enabled = (i > 1)
   cmdPage(2).Enabled = (i < VSPrinter.PageCount)
   cmdPage(3).Enabled = (i < VSPrinter.PageCount)
End Sub







Private Sub UserControl_Initialize()
   Dim i As Integer
   Dim tmpFont As StdFont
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
   Call InitButton
   mNewLineSymbol = ";"
   mFontName = VSPrinter.FontName
   
   mBlnPrintData = True
   mBlnExportData = True
   
End Sub

Private Sub UserControl_Paint()
   Dim rc As RECT

   GetClientRect UserControl.hwnd, rc
   rc.Top = rc.Top + 1
   DrawEdge UserControl.hdc, rc, BDR_RAISEDINNER, BF_RECT
End Sub

Private Sub UserControl_Show()

   Dim ctl As control
   Dim i As Long
   If Not gCmdColl Is Nothing Then
      For Each ctl In UserControl.Controls
         If (TypeOf ctl Is ComboBox) Then
               Call gCmdColl.Add(ctl)
               Call gCmdHwnd.Add(ctl.hwnd)

         End If
      Next ctl
   End If
End Sub

Private Sub UserControl_Terminate()
On Error GoTo 0
   If Not mtsmFile Is Nothing Then
      mtsmFile.Close
      Set mtsmFile = Nothing
   End If
End Sub

Private Sub VSPrinter_AfterUserZoom()
   If VSPrinter.Zoom < VSPrinter.ZoomMin + 5 Then
      VSPrinter.Zoom = VSPrinter.ZoomMin
   End If
   cboZoom.listindex = FindStringIndex(cboZoom, Format(Fix(VSPrinter.Zoom), "@@@@ %"), True)
   If cboZoom.listindex = -1 Then
      cboZoom.Text = "Custom(" & Format(VSPrinter.Zoom, "##0.00") & " %)"
   End If
   cmdZoom(1).Enabled = (cboZoom.listindex < cboZoom.ListCount - 1)
   cmdZoom(0).Enabled = (cboZoom.listindex > 0)
   RaiseEvent AfterUserZoom
End Sub

Private Sub VSPrinter_EndDoc()
   Dim i As Integer
   txtPage.Text = 1
   txtPage.Enabled = VSPrinter.PageCount > 1
   cboZoom.Enabled = VSPrinter.PageCount > 0
   If Not mtsmFile Is Nothing Then
      mtsmFile.Close
      Set mtsmFile = Nothing
   End If
   RaiseEvent EndDoc
End Sub

Private Sub VSPrinter_StartDoc()
   With VSPrinter
      .PreviewPage = 1
      .Zoom = 100
      txtPage.Text = 0
      VSPrinter_MouseZoom 100
      'VSPrinter.AutoRTF = False
   End With
   
   If Not blnCancelPrintFile Then
      If blnSaveFile And mtsmFile Is Nothing Then
         On Error Resume Next
         Call OpenSaveFile(mstrFileName)
         On Error GoTo 0
      End If
   End If
   
   RaiseEvent StartDoc
End Sub

Public Property Get FontName() As String
On Error GoTo 0
   FontName = mFontName  'UserControl.FontName
End Property

Public Property Let FontName(pFont As String)
On Error GoTo 0
   VSPrinter.FontName = pFont
   mFontName = pFont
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

Public Property Let TotalPage(value As Long)
   mTotalPage = value
   txtTotalPage.Text = value
   
End Property

Public Property Get TotalPage() As Long
   TotalPage = mTotalPage
End Property

Public Sub TableCell(data As Variant, CellSetting As TableCellSettings, Optional Row1 As Variant, Optional col1 As Variant, Optional Row2 As Variant, Optional col2 As Variant, Optional UnderChar As String, Optional percentUnderChar As Variant)
   Dim Y As Double
   Dim X As Double
   Dim r As Variant
   Dim c As Long
   Dim i As Long
   Dim curX As Double
   Dim curY As Double
   Dim percent As Long
   Dim Lenght As Double
   curX = VSPrinter.currentX
   curY = VSPrinter.currentY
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
   If col1 = "" Then
      c = 0
   Else
      c = col1 - 1
   End If
   Y = VSPrinter.currentY
   If c = 0 Then
      X = VSPrinter.MarginLeft
   Else
      X = VSPrinter.MarginLeft + m_Col(c - 1)
   End If
   Lenght = (percent / 100) * (VSPrinter.MarginLeft + m_Col(c))
   If bThaiNumber And CellSetting = tcText Then
      data = ToThaiNumber(CStr(data))
   End If
   VSPrinter.TableCell(CellSetting, Row1, col1, Row2, col2) = data
   If Trim(col1) <> "" And Trim(UnderChar) <> "" Then
      For i = 1 To r
         Y = Y + (VSPrinter.LineSpacing / 2)
      Next
      VSPrinter.currentY = Y
      VSPrinter.currentX = X
      Do While X < Lenght
         VSPrinter.Text = UnderChar
         X = X + VSPrinter.TextWidth(UnderChar)
      Loop
   End If
   VSPrinter.currentX = curX
   VSPrinter.currentY = curY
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

Public Property Let PhysicalPage(pData As Boolean)
   VSPrinter.PhysicalPage = pData
End Property

Public Property Get PhysicalPage() As Boolean
   PhysicalPage = VSPrinter.PhysicalPage
End Property

Public Property Get TextHei() As Double
   TextHei = VSPrinter.TextHei
End Property

Public Property Get PaperSizes(pData As PaperSizeSettings) As Boolean
   PaperSizes = VSPrinter.PaperSizes(pData)
End Property

Public Property Let LineSpacing(pLine As Long)
   VSPrinter.LineSpacing = pLine
End Property

Public Property Get LineSpacing() As Long
   LineSpacing = VSPrinter.LineSpacing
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

Public Property Get PageHeightBeforeNewPage() As Variant
   PageHeightBeforeNewPage = VSPrinter.PageHeight - VSPrinter.MarginBottom - VSP_CHECK_NEWPAGE_ADJ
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

Private Function CheckEnableOldThaiCut(pFlagNewThaiCutManual As Boolean) As Boolean
On Error GoTo ErrHandle

   If pFlagNewThaiCutManual = True Then 'Manual new Thai cut sometime
      CheckEnableOldThaiCut = False
   Else
      CheckEnableOldThaiCut = mIsReportOfForm
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckEnableNewThaiCut")
   Err.Raise gErrhandler.LastErrNo, "CheckEnableNewThaiCut", gErrhandler.LastErrMsg
End Function
Private Function ChkNewPage(ByVal Format As String, Body As String, colsize() As Long) As Boolean
On Error GoTo ErrHandle
   Dim lRowHel As Double
   lRowHel = 0
   ChkNewPage = False
   Me.CalcTable = Format & Body
   
   If VSPrinter.currentY + VSPrinter.TextHei > Me.PageHeightBeforeNewPage Then
      If mBlnPrintData Then
         Call VSPrinter.NewPage
      End If
      GoTo BEFORE_EXIT
   End If

ChkNewPage = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function

Public Function AddTable_MAdj(ByVal Format As String, Body As String, colsize() As Long, AdjFormat As String, Optional ByRef pRetStrPrintBody As String = "", Optional numberDataDisableThaiCut As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   AddTable_MAdj = AddTable(Format, "", Body, colsize, , , , , , , True, , , AdjFormat, pRetStrPrintBody, bDataDisableThaiCut:=numberDataDisableThaiCut)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddTable_MAdj")
   Err.Raise gErrhandler.LastErrNo, "AddTable_MAdj", gErrhandler.LastErrMsg
End Function

' /* 26/06/2013

Public Sub AddExportColHeader(ByVal data As String)
   Dim str As String
      str = Mid$(data, Len(data), 1)
      If str <> "|" Then
            data = data & "|"
      End If
      mExportColHeader = data
End Sub

Public Sub AddExportCol(ByVal data As String)
Dim str As String
      str = Mid$(data, Len(data), 1)
      If str <> "|" Then
            data = data & "|"
      End If
      mExportCol = data
End Sub

Public Sub AppendExportCol(ByVal COL As Integer, ByVal data As String)
Dim str As String
ReDim mAppendColPos(UBound(mAppendColPos))
End Sub

Public Sub AddExportFreeLine(ByVal LineNum As Long)
Dim i As Long
   
   If LineNum > 0 And LineNum < 10 Then
      If Not mtsmFile Is Nothing And Not blnCancelPrintFile Then
         On Error Resume Next
         If mBlnExportData Then
            For i = 1 To LineNum
               Call mtsmFile.WriteLine("") '27/12/2017
            Next i
         End If
         On Error GoTo 0
      End If
   End If
   
End Sub

Public Function AddTable(ByVal Format As String, Header As String, Body As String, colsize() As Long, Optional HeaderShade As Variant, Optional bodyShade As Variant, Optional Append As Variant, Optional lwidth As Long = 0, Optional blEnableThaiCut As Boolean = True, Optional blEnableCheckNewPage As Boolean = False, Optional blEnableNewThaiCutManual As Boolean = False, Optional ByVal AddCheckNewPageHeight As Long = 0, Optional ByVal IgnoreWhenExceedCheckNewPageHeight As Boolean = False, Optional AdjFormat As String = "", Optional ByRef pRetStrPrintBody As String = "", Optional ByRef pRetStrFormat As String = "", Optional pExportData As String, Optional bDataDisableThaiCut As Boolean = True) As Boolean
   Dim tmpFormat As String
   Dim tmpDataH As String
   Dim tmpDataB As String
   Dim pLenght() As String
   Dim pDataCutH() As String
   Dim pDataCutB() As String
   Dim pExportLenght() As String
   Dim pDataExportCutH() As String
   Dim pDataExportCutB() As String
   Dim pAdjFormat() As String
   Dim tmpstr As String
   Dim presultH As String
   Dim presultB As String
   Dim sDataFileH As String
   Dim sDataFileB As String
   Dim thCutWidth As Double
   Dim adjWidth As Double
      
   Dim i As Long
   
      '   Call ChkNewPage(Format, Body, colsize)
      If lwidth > 0 Then
         tmpFormat = VSP_CalTable(Format, CLng(lwidth), colsize(), mNewLineSymbol)
      Else
         tmpFormat = VSP_CalTable(Format, CLng(PageWidth) - CLng(MarginLeft) - CLng(MarginRight), colsize(), mNewLineSymbol)
      End If
      Format = Replace(tmpFormat, "<", "")
      Format = Replace(Format, "^", "")
      Format = Replace(Format, ">", "")
      Format = Replace(Format, "~", "") '24/6/2004 cut text of new line
      Format = Replace(Format, "!", "") '8/4/2004 line of column
      Format = Replace(Format, mNewLineSymbol, "")
      pLenght = Split(Format, "|")
      pDataCutH = Split(Header, "|")
      pDataCutB = Split(Body, "|")
   
   
      '  Modify Export Column 13/03/2560 - add pExportData
      If pExportData = "" Then
         pExportLenght = Split(mExportCol & Body, "|")
         pDataExportCutH = Split(mExportColHeader & Header, "|")
         pDataExportCutB = Split(mExportCol & Body, "|")
      Else
         pExportLenght = Split(pExportData, "|")
         pDataExportCutH = Split(mExportColHeader & Header, "|")
         pDataExportCutB = Split(pExportData, "|")
      End If
      mExportColHeader = ""
      mExportCol = ""
   
      If (AdjFormat) = "" Then
         ReDim pAdjFormat(0 To UBound(pLenght)) As String
      Else
         pAdjFormat = Split(AdjFormat, "|")
      End If
      If blEnableThaiCut = True Then '7/5/2004
         
         ReDim m_Col(UBound(pLenght())) As Long
         frmThaiCut.Text1.FontName = UserControl.VSPrinter.Font.name
         frmThaiCut.Text1.FontSize = UserControl.VSPrinter.Font.size
         frmThaiCut.Text1.FontBold = UserControl.VSPrinter.FontBold
         frmThaiCut.Text1.FontUnderline = UserControl.VSPrinter.FontUnderline
         frmThaiCut.Text1.FontItalic = UserControl.VSPrinter.FontItalic
         
         For i = 0 To UBound(pLenght)
         
            'Column Data Type is Money, Number will be not use ThaiCut
            If bDataDisableThaiCut Then
               If UBound(pDataCutB()) > 0 Then
                  If IsNumeric(pDataCutB(i)) Then
                     If i <> UBound(pLenght()) Then
                        presultB = presultB & pDataCutB(i) & "|"
                     Else
                        presultB = presultB & pDataCutB(i)
                     End If
                     GoTo END_CUT
                  End If
               End If
            End If
         
            m_Col(i) = colsize(i)
            thCutWidth = pLenght(i)
            If pAdjFormat(i) = "" Then pAdjFormat(i) = "0"
            adjWidth = CDbl(pAdjFormat(i))
            If UBound(pDataCutH()) > 0 Then
               If i <> UBound(pLenght()) Then
                  presultH = presultH & modThaiCut.ThaiCut(frmThaiCut.Text1, pDataCutH(i), thCutWidth, CheckEnableOldThaiCut(blEnableNewThaiCutManual), adjWidth) & "|"
                  'sDataFileH = sDataFileH & mFormatFileType2 & Replace(pDataExportCutH(i), """", """""") & mFormatFileType2 & mFormatFileType1    'Data File Only
               Else
                  presultH = presultH & modThaiCut.ThaiCut(frmThaiCut.Text1, pDataCutH(i), thCutWidth, CheckEnableOldThaiCut(blEnableNewThaiCutManual), adjWidth)
                  'sDataFileH = sDataFileH & mFormatFileType2 & Replace(pDataExportCutH(i), """", """""") & mFormatFileType2       'Data File Only
               End If
            End If
            
            If UBound(pDataCutB()) > 0 Then
               If i <> UBound(pLenght()) Then
                  presultB = presultB & modThaiCut.ThaiCut(frmThaiCut.Text1, pDataCutB(i), thCutWidth, CheckEnableOldThaiCut(blEnableNewThaiCutManual), adjWidth) & "|"
                  'sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataExportCutB(i), """", """""") & mFormatFileType2 & mFormatFileType1 'Data File Only
               Else
                  presultB = presultB & modThaiCut.ThaiCut(frmThaiCut.Text1, pDataCutB(i), thCutWidth, CheckEnableOldThaiCut(blEnableNewThaiCutManual), adjWidth)
                  'sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataExportCutB(i), """", """""") & mFormatFileType2   'Data File Only
               End If
            End If
END_CUT:
         Next
         
         'Export File
         For i = 0 To UBound(pExportLenght)
            If UBound(pDataExportCutH()) > 0 Then
               If i <> UBound(pExportLenght()) Then
                  sDataFileH = sDataFileH & mFormatFileType2 & Replace(pDataExportCutH(i), """", """""") & mFormatFileType2 & mFormatFileType1    'Data File Only
               Else
                  sDataFileH = sDataFileH & mFormatFileType2 & Replace(pDataExportCutH(i), """", """""") & mFormatFileType2       'Data File Only
               End If
            End If
            
            If UBound(pDataExportCutB()) > 0 Then
               If i <> UBound(pExportLenght()) Then
                  sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataExportCutB(i), """", """""") & mFormatFileType2 & mFormatFileType1 'Data File Only
               Else
                  sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataExportCutB(i), """", """""") & mFormatFileType2   'Data File Only
               End If
            End If
         Next
         
         If Not mtsmFile Is Nothing And Not blnCancelPrintFile Then
            On Error Resume Next
            If sDataFileH <> "" Then
               If mBlnExportData Then
                  Call mtsmFile.WriteLine(Replace(sDataFileH, mNewLineSymbol, "")) '4/6/2004
               End If
            End If
            If mBlnExportData Then
               Call mtsmFile.WriteLine(Replace(sDataFileB, mNewLineSymbol, "")) '4/6/2004
            End If
            On Error GoTo 0
         End If
      '/* 7/5/2004
      Else
      
         ReDim m_Col(UBound(pLenght())) As Long
         For i = 0 To UBound(pLenght)
            m_Col(i) = colsize(i)
            If UBound(pDataCutH()) > 0 Then
               If i <> UBound(pLenght()) Then
                  presultH = presultH & pDataCutH(i) & "|"
                  'sDataFileH = sDataFileH & mFormatFileType2 & Replace(pDataCutH(i), """", """""") & mFormatFileType2 & mFormatFileType1    'Data File Only
               Else
                  presultH = presultH & pDataCutH(i)
                  'sDataFileH = sDataFileH & Replace(pDataCutH(i), """", """""") & mFormatFileType2   'Data File Only
               End If
            End If
            If UBound(pDataCutB()) > 0 Then
               If i <> UBound(pLenght()) Then
                  presultB = presultB & pDataCutB(i) & "|"
                  'sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataCutB(i), """", """""") & mFormatFileType2 & mFormatFileType1   'Data File Only
               Else
                  presultB = presultB & pDataCutB(i)
                  'sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataCutB(i), """", """""") & mFormatFileType2    'Data File Only
               End If
            End If
         Next
      
         'Expoer File
         For i = 0 To UBound(pExportLenght)
            If UBound(pDataExportCutH()) > 0 Then
               If i <> UBound(pExportLenght()) Then
                  sDataFileH = sDataFileH & mFormatFileType2 & Replace(pDataExportCutH(i), """", """""") & mFormatFileType2 & mFormatFileType1    'Data File Only
               Else
                  sDataFileH = sDataFileH & Replace(pDataExportCutH(i), """", """""") & mFormatFileType2   'Data File Only
               End If
            End If
            If UBound(pDataExportCutB()) > 0 Then
               If i <> UBound(pExportLenght()) Then
                  sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataExportCutB(i), """", """""") & mFormatFileType2 & mFormatFileType1   'Data File Only
               Else
                  sDataFileB = sDataFileB & mFormatFileType2 & Replace(pDataExportCutB(i), """", """""") & mFormatFileType2    'Data File Only
               End If
            End If
         Next
         
         If Not mtsmFile Is Nothing And Not blnCancelPrintFile Then
            On Error Resume Next
            If sDataFileH <> "" Then
               If mBlnExportData Then
                  Call mtsmFile.WriteLine(Replace(sDataFileH, mNewLineSymbol, "")) '4/6/2004
               End If
            End If
            If mBlnExportData Then
               Call mtsmFile.WriteLine(Replace(sDataFileB, mNewLineSymbol, "")) '4/6/2004
            End If
            On Error GoTo 0
         End If
      End If
      '*/

   '13/5/2004
   '/* Protect Runtime error "Method 'Addtable' of object 'IVSPrinter' failed"  when use command TableCell
      If blEnableCheckNewPage Or IgnoreWhenExceedCheckNewPageHeight Then
         VSPrinter.CalcTable = tmpFormat & presultB
         If VSPrinter.currentY + VSPrinter.TextHei > VSPrinter.PageHeight - VSPrinter.MarginBottom - AddCheckNewPageHeight Then
            If IgnoreWhenExceedCheckNewPageHeight Then
               GoTo END_ADDTABLE
            End If
            If mBlnPrintData Then
               Call VSPrinter.NewPage
            End If
         End If
      End If
   
      If mTabSep <> "" Then
         VSPrinter.TableSep = mTabSep
      End If
      If bThaiNumber Then
         presultB = ToThaiNumber(presultB)
      End If
   
      pRetStrPrintBody = presultB
      pRetStrFormat = tmpFormat
      If mBlnPrintData Then
         Call ChkNewPage(tmpFormat, presultB, colsize)
         Call VSPrinter.AddTable(tmpFormat, presultH, presultB, HeaderShade, bodyShade, Append)
      End If
      AddTable = True
   
END_ADDTABLE:
      Unload frmThaiCut
End Function

Public Sub DrawLine(x1 As Variant, y1 As Variant, Optional x2 As Variant, Optional y2 As Variant)
   Call VSPrinter.DrawLine(x1, y1, x2, y2)
End Sub

Public Sub DrawPicture(pic As IPictureDisp, pleft As Variant, ptop As Variant, Optional pWidth As Variant, Optional pHeight As Variant)
   Call VSPrinter.DrawPicture(pic, pleft, ptop, pWidth, pHeight)
End Sub


Public Sub EndDoc()
   Call VSPrinter.EndDoc
End Sub

Public Sub StartDoc(Optional pReportOfForm As Boolean = False)
   ' pReportOfForm = True  If need to use old Thaicut module  (Almost Report Form)
   ' pReportOfForm = False If need to use new Thaicut module  (Almost Report)
   mIsReportOfForm = pReportOfForm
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
   VSPrinter.Width = UserControl.Width - cmdPage(0).left
   VSPrinter.left = cmdPage(0).left - 40   ' Modifly  02/04/2547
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

Private Sub VSPrinter_BeforeTableCell(ByVal row As Long, ByVal COL As Long, Text As String, KeepFiring As Boolean)
   RaiseEvent BeforeTableCell(row, COL, Text, KeepFiring)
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
      cboZoom.listindex = (NewZoom - VSPrinter.ZoomMin) / VSPrinter.ZoomStep
      Working = False
   End If
End Sub

Private Sub VSPrinter_EndPage()
   RaiseEvent EndPage
End Sub

Private Sub VSPrinter_Error()
   RaiseEvent error
End Sub

Private Sub VSPrinter_LoadingDoc(ByVal page As Integer, ByVal Of As Integer, Cancel As Boolean)
   RaiseEvent LoadingDoc(page, Of, Cancel)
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

Private Sub VSPrinter_SavingDoc(ByVal page As Integer, ByVal Of As Integer, Cancel As Boolean)
   RaiseEvent SavingDoc(page, Of, Cancel)
End Sub

Private Sub InitButton()
On Error GoTo ErrHandle
Dim i As Integer

For i = 0 To cmdPage.count - 1
   cmdPage(i).MousePointer = 99
   'cmdPage(i).MouseIcon = LoadResPicture("HAND", vbResIcon)
   cmdPage(i).MouseIcon = LoadResPicture(102, vbResIcon)
Next

For i = 0 To cmdZoom.count - 1
   cmdZoom(i).MousePointer = 99
   'cmdZoom(i).MouseIcon = LoadResPicture("HAND", vbResIcon)
   cmdZoom(i).MouseIcon = LoadResPicture(102, vbResIcon)
Next

cmdPrint.MousePointer = 99
'cmdPrint.MouseIcon = LoadResPicture("HAND", vbResIcon)
cmdPrint.MouseIcon = LoadResPicture(102, vbResIcon)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitButton")
   Err.Raise gErrhandler.LastErrNo, "InitButton", gErrhandler.LastErrMsg
End Sub

Public Function OpenSaveFile(Optional ByVal strFileName As String) As Boolean
On Error GoTo ErrHandle
   OpenSaveFile = False
   Dim pPath() As String
   Dim i As Long
   Dim path As String
   pPath = Split(mstrFileName, "\")
   If UBound(pPath()) > 1 Then
      path = pPath(0)
      For i = 1 To UBound(pPath) - 1 'ไม่รวมพวก C:\ และไม่นับชื่อไฟล์
         path = path & "\" & pPath(i)
         If Len(Dir$(path, vbDirectory)) = 0 Then
            Call MkDir(path)
         End If
      Next i
   End If
   If Trim$(strFileName) <> "" Then
      mstrFileName = strFileName
   End If
   Set mfsoFile = New FileSystemObject
   If mfsoFile.FileExists(mstrFileName) Then              ' If this File exists
      Set mfGet = mfsoFile.GetFile(mstrFileName)        ' Get the file's information
      If mfGet.Attributes And ReadOnly Then                 ' If this file is readonly
         If MsgBox(mstrFileName & " is Read Only. Would you like to continue?", vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BeforeExit
         End If
         mfGet.Attributes = mfGet.Attributes - ReadOnly
      Else
        ' If g_MsgBox.ShowMsg(mstrFileName & " already exists. Do you want to replace it?", , vbQuestion + vbYesNo) = vbNo Then
        '    GoTo BeforeExit
        ' End If
      End If
   Else
   End If
   Set mtsmFile = mfsoFile.CreateTextFile(mstrFileName, True, False)
   OpenSaveFile = True
   
BeforeExit:
   Set mfGet = Nothing
   Set mfsoFile = Nothing
   Exit Function
ErrHandle:
   MsgBox Err.Description & "(" & mstrFileName & ")", vbCritical
   Set mfsoFile = Nothing
   Set mtsmFile = Nothing
   Set mfGet = Nothing
End Function

Public Sub CloseSaveFile()
On Error GoTo 0
   If Not mtsmFile Is Nothing Then
      mtsmFile.Close
      Set mtsmFile = Nothing
   End If
End Sub

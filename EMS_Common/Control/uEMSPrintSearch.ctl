VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.UserControl uEMSPrintSearch 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   525
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12315
   LockControls    =   -1  'True
   ScaleHeight     =   525
   ScaleWidth      =   12315
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   1440
      TabIndex        =   1
      Top             =   -60
      Width           =   6450
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1140
         TabIndex        =   4
         Top             =   150
         Width           =   4845
         _ExtentX        =   8546
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   345
         Left            =   6030
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   120
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File "
         Height          =   285
         Left            =   90
         TabIndex        =   2
         Top             =   180
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6960
      Top             =   -30
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "uEMSPrintSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "uEMSPrintSearch"
Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mLock As clsLockUI
Private mScreenNo As String

Private mGrd As GridEX
Private mDGrd As CGridEX
Private mAgrd As CgrdArray
Private mReportName As String
Private mPrintColumn As Long
Event BeforePrint()
Private mHeaderFormat As String
Private mDataFormat As String
Private mFontSize As Long
Private mMarginLeft As Long
Private mMarginRight As Long
Private mUseDefault As Boolean
Private mReportCondition As String
Private mPaperSize As PaperSizeSettings
Private mOrientation As OrientationSettings
Private mBlnNotShowCondition As Boolean
Private mBlnConditionNotBold As Boolean
Private mBlnPrintOnlyVisible As Boolean

'##################  Modifly  08/06/2004 #############
Private mPaperHeight As Double
Private mPaperWidth As Double

'################## Modified 27/09/2554 #############
Private mAdjFormat As String

Public Property Let AdjustFormat(pValue As String)
   mAdjFormat = pValue
End Property

Public Property Let PaperHeight(pValue As Double)
   mPaperHeight = pValue
End Property

Public Property Let PaperWidth(pValue As Double)
   mPaperWidth = pValue
End Property

Public Property Let Orientation(pValue As OrientationSettings)
   mOrientation = pValue
End Property

Public Property Let PaperSize(pValue As PaperSizeSettings)
   mPaperSize = pValue
End Property

Public Property Let ReportCondition(pValue As String)
   mReportCondition = pValue
End Property

Public Property Let UseDefault(pValue As Boolean)
   mUseDefault = pValue
End Property

Public Property Let FontSize(pValue As Long)
   mFontSize = pValue
End Property

Public Property Let MarginLeft(pValue As Long)
   mMarginLeft = pValue
End Property

Public Property Let MarginRight(pValue As Long)
   mMarginRight = pValue
End Property

Public Property Let HeaderFormat(pValue As String)
   mHeaderFormat = pValue
End Property

Public Property Let DataFormat(pValue As String)
   mDataFormat = pValue
End Property

Public Property Let PrintColumn(pValue As Long)
   mPrintColumn = pValue
End Property

Public Property Let ReportName(pValue As String)
   mReportName = pValue
End Property

Public Property Let GridData(pValue As GridEX)
   Set mGrd = pValue
End Property

Public Property Let GridArr(pValue As CgrdArray)
   Set mAgrd = pValue
End Property

Public Property Let DGrd(pValue As CGridEX)
   Set mDGrd = pValue
End Property

Public Property Let SCREEN_NO(pValue As String)
   mScreenNo = pValue
End Property

Public Property Let NotShowCondition(pValue As Boolean)
   mBlnNotShowCondition = pValue
End Property

Public Property Let ConditionNotBold(pValue As Boolean)
   mBlnConditionNotBold = pValue
End Property

Public Property Let PrintOnlyVisible(pValue As Boolean)
   mBlnPrintOnlyVisible = pValue
End Property

Public Property Let Enabled(pValue As Boolean)
   If chkToFile.value = 1 Then
      txtToFile.Locked = Not pValue
      cmdToFile.Enabled = pValue
   Else
      txtToFile.Locked = True
      cmdToFile.Enabled = False
   End If
   cmdPrint.Enabled = pValue
   chkToFile.Enabled = pValue
   
End Property

Public Sub ClearField()
   cmdPrint.Enabled = False
   chkToFile.value = CHK_FALSE
   chkToFile.Enabled = False
End Sub

Public Sub ReadyPrint()
   On Error GoTo ErrHandle
   Dim errcode As Long
   Dim cls As ClsRptFromSearch
   Dim vsp As SVSP
   Set cls = New ClsRptFromSearch
   Load frmPreview
   Set vsp = frmPreview.mSVSP
   cls.ReportCondition = mReportCondition
   cls.HeaderFormat = mHeaderFormat
   cls.PrintColumn = mPrintColumn
   cls.PrintOnlyVisible = mBlnPrintOnlyVisible
   cls.NotShowCondition = mBlnNotShowCondition
   cls.ConditionNotBold = mBlnConditionNotBold
   cls.SetVsp = vsp
   cls.GridData = mGrd
   cls.DGrd = mDGrd
   cls.GridArr = mAgrd
   cls.ReportName = mReportName
   cls.SCREEN_NO = mScreenNo
   cls.PaperSize = mPaperSize
'##################  Modifly  08/06/2004 #############
   If mPaperSize = pprUser Then
      cls.PaperHeight = mPaperHeight
      cls.PaperWidth = mPaperWidth
   End If
   
'##################  Modified  27/09/2011 #############

   cls.AdjustFormat = mAdjFormat

   cls.Orientation = mOrientation
   If mUseDefault Then
      cls.FontSize = G_FONTSIZEDETAIL
      cls.MarginLeft = G_MARGINLEFT
      cls.MarginRight = G_MARGINRIGHT
   Else
      cls.FontSize = mFontSize
      cls.MarginLeft = mMarginLeft
      cls.MarginRight = mMarginRight
   End If
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   Call cls.PrintData
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not cls Is Nothing Then Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not cls Is Nothing Then Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
 If chkToFile.value = CHK_TRUE Then
   If Not ValidateFileName(Trim$(txtToFile.Text)) Then
      GoTo BEFORE_EXIT
   End If
 End If
 
 RaiseEvent BeforePrint
 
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

Private Sub UserControl_Initialize()
   Set mLock = New clsLockUI
   mPaperSize = pprA4
   mOrientation = orLandscape
   cmdToFile.MousePointer = 99
   'cmdToFile.MouseIcon = LoadResPicture("HAND", vbResIcon)
   cmdToFile.MouseIcon = LoadResPicture(102, vbResIcon)
   cmdPrint.MousePointer = 99
   'cmdPrint.MouseIcon = LoadResPicture("HAND", vbResIcon)
   cmdPrint.MouseIcon = LoadResPicture(102, vbResIcon)
End Sub

Private Sub UserControl_Resize()
   UserControl.Height = 500
   If UserControl.Width > 4000 Then
      txtToFile.Width = UserControl.Width - 3200
      cmdToFile.Left = txtToFile.Left + txtToFile.Width + 100
      Frame1.Width = chkToFile.Width + txtToFile.Width + cmdToFile.Width + 350
   Else
      UserControl.Width = 4000
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If chkToFile.value = CHK_TRUE Then
   cmdToFile.Enabled = True
   txtToFile.Locked = False
   txtToFile.Text = gAppPathReport & mScreenNo & ".csv"
Else
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   txtToFile.Text = ""
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SelectFile
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub UserControl_Terminate()
   Set mLock = Nothing
End Sub

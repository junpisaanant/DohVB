VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS822 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "กำหนดครั้งที่พิจจารณาเสนออนุมัติ"
   ClientHeight    =   7815
   ClientLeft      =   -90
   ClientTop       =   1740
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7815
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   10
      Top             =   6615
      Width           =   11565
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   8100
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Frame fraToFile 
         BackColor       =   &H00FFFFFF&
         Height          =   525
         Left            =   4560
         TabIndex        =   18
         Top             =   -60
         Width           =   3525
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Height          =   345
            Left            =   3090
            TabIndex        =   21
            Top             =   120
            Width           =   345
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1110
            TabIndex        =   20
            Top             =   150
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลงไฟล์"
            Height          =   225
            Left            =   90
            TabIndex        =   19
            Top             =   180
            Width           =   975
         End
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Enabled         =   0   'False
         Height          =   375
         Left            =   3420
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   45
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Enabled         =   0   'False
         Height          =   375
         Left            =   3420
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   45
         Visible         =   0   'False
         Width           =   1100
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10410
         TabIndex        =   5
         Top             =   45
         Width           =   1100
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   9285
         TabIndex        =   4
         Top             =   45
         Width           =   1100
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2280
         TabIndex        =   3
         Top             =   45
         Width           =   1100
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1140
         TabIndex        =   2
         Top             =   45
         Width           =   1100
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   1
         Top             =   45
         Width           =   1100
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10410
         TabIndex        =   6
         Top             =   45
         Width           =   1100
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   12
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00D1F1F0&
         Height          =   1185
         Left            =   180
         TabIndex        =   11
         Top             =   5205
         Width           =   11175
         Begin EMS.SmartTextBox TxtYear 
            Height          =   315
            Left            =   4050
            TabIndex        =   7
            Top             =   225
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox TxtMark 
            Height          =   315
            Left            =   4050
            TabIndex        =   9
            Top             =   675
            Width           =   4110
            _ExtentX        =   7250
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox TxtAmount 
            Height          =   315
            Left            =   7245
            TabIndex        =   8
            Top             =   225
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   8
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ดัชนีรวม "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   1
            Left            =   5730
            TabIndex        =   16
            Top             =   270
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   0
            Left            =   2535
            TabIndex        =   15
            Top             =   270
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   2490
            TabIndex        =   14
            Top             =   720
            Width           =   1500
         End
      End
      Begin GridEX20.GridEX GrdEx 
         Height          =   4815
         Left            =   180
         TabIndex        =   0
         Top             =   240
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   8493
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS822.frx":0000
         FormatStyle(2)  =   "frmEMSS822.frx":015C
         FormatStyle(3)  =   "frmEMSS822.frx":020C
         FormatStyle(4)  =   "frmEMSS822.frx":02C0
         FormatStyle(5)  =   "frmEMSS822.frx":0398
         FormatStyle(6)  =   "frmEMSS822.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS822.frx":0530
      End
   End
End
Attribute VB_Name = "frmEMSS822"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS822"
Private Const SCREEN_ID = "EMSS822"
Private Const TITLE_NAME = "ข้อมูลดัชนีราคาผู้บริโภค"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 8
Private Const CONST_NO = 0
Private Const CONST_YEAR = 1
Private Const CONST_INDEX = 2
Private Const CONST_MARK = 3
Private Const CONST_USR_CRATE = 4
Private Const CONST_USR_DATE_CRATE = 5
Private Const CONST_USR_EDIT = 6
Private Const CONST_USR_DATE_EDIT = 7

Private errCode As Long

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode

Private mClsReport As clsReport

Private mblnReconnect As Boolean
Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   txtYear.SetFocus
   
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
    mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim iRow As Long

If grdEX.Row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.Row
      If MsgBox(GetMsg(Delete_Data_Confirm, "ดัชนีราคาผู้บริโภคปี " & Trim(txtYear.Text) & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         If Not Delete_ToDB Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount = 0 Then
            Call bSetUI(Initial)
         Else
           grdEX.Row = iRow
         End If
         Call FillData
         Call Chk_Enable_Cmd
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

For i = 1 To mCArray.ItemCount
   mCArray.data(i, CONST_NO) = i
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
   mScreenMode.Mode = Edit
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   mLock.UnlockUI
   TxtAmount.SetFocus
   
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload frmEMSS822

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

' - --------------------------- Edit -> Add Print and SaveToFile --------------------------- - '

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

'Private Sub cmdToFile_Click()
'On Error GoTo ErrHandle
'
'   If Not SelectFileDialog(cmdDialog, txtToFile) Then
'      GoTo BEFORE_EXIT
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
'   Err.Raise gErrhandler.LastErrNo, "cmdToFile_Click", gErrhandler.LastErrMsg
'End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "CSV"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      'cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

Dim mErrCode As Long
Dim cls As clsPrintGrid


   'Dim mErrCode As Long
   'Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.InitGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
   
   Call Openform_Child(frmPreview)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdPrint_Click", gErrhandler.LastErrMsg
End Sub

' - ------------------ ------------------ End Edit ------------------ ------------------ - '

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
   Dim blnAdd As Boolean
   Dim sYear As String
   
   
   If mScreenMode.Mode = Add Then
      blnAdd = True
      sYear = Trim$(txtYear.Text)
   Else
      blnAdd = False
      sYear = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_YEAR))
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If blnAdd Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   If Not LoadData(errCode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call Set_Focus_Grid(sYear)
   Call FillData
   Call Chk_Enable_Cmd
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

If grdEX.ItemCount > 0 Then
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)   'True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
Else
   cmdEdit.enabled = False
   cmdDelete.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub

Private Sub Set_Focus_Grid(ByVal sData As String)
On Error GoTo ErrHandle
Dim lngResult As Long

lngResult = mCArray.FindItem(CONST_YEAR, sData)
If lngResult > 0 Then
   grdEX.Row = lngResult
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If mScreenMode.Mode = Add Then
   
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      If mCArray.FindItem(CONST_YEAR, Trim$(txtYear.Text)) > 0 Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "ประจำปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   End If
   
End If

If Trim$(TxtAmount.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ดัชนีรวม", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   TxtAmount.SetFocus
   GoTo BEFORE_EXIT
   
Else

   If Not CheckNumberFloating(TxtAmount.Text, "99999.99") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ดัชนีรวม", " [ตัวเลขทศนิยม 5,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      TxtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
    
    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    Call HideMainMenu
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

    If Not mCArray Is Nothing Then Set mCArray = Nothing
    If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmEMSS822 = Nothing
    Call ShowMainMenu
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
 Set mLock = New clsLockUI
 Call mLock.init(Me)
    If Not mLock.LockUI Then
        Exit Sub
    End If
    
   mScreenMode.Mode = Initial
   
   Call SET_UI
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid

   Call bSetUI(mScreenMode.Mode)
   Call Set_fraToFileEnable(False)
   
   If Not LoadData(errCode) Then
      Call SET_ENABLE_UI(False, cmdExit.Name)
      GoTo BEFORE_EXIT
   Else
      cmdPrint.Visible = True
      Call Set_fraToFileEnable(True)
   End If
   
   Call FillData
   Call Chk_Enable_Cmd
   Frame2.BackColor = COLOR_TAB_PANEL
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

If Me Is Nothing Then GoTo BEFORE_EXIT

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.Name Then
         UI.enabled = Not pBlnEnabled
      Else
         UI.enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is GridEX Then
      UI.enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

fraMain.Left = 100
fraButtom.Left = 100

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
    Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนีรวม", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
m_TotalWidth = 20
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(8)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_YEAR + 1) = cfNone
mCGridEx.ColumnFormat(CONST_INDEX + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_MARK + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_CRATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_DATE_CRATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_EDIT + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_DATE_EDIT + 1) = cfNone
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sServiceName As String
LoadData = False
sServiceName = "E8_LstCusIndicator"
mCArray.Clear

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'rcode = gSASc.CallService(sServiceName, pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
      '..............
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)

ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
   pData(CONST_NO) = i + 1
   pData(CONST_YEAR) = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR" & "[" & i & "]")
   pData(CONST_INDEX) = Format$(val(gSaSc.SASDGetValue(rcode, "AMOUNT" & "[" & i & "]")), "###0.00")
   pData(CONST_MARK) = gSaSc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
   pData(CONST_USR_CRATE) = gSaSc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
   pData(CONST_USR_DATE_CRATE) = gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
   pData(CONST_USR_EDIT) = gSaSc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
   pData(CONST_USR_DATE_EDIT) = gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
   
   pData(CONST_USR_DATE_CRATE) = ThaiDate(pData(CONST_USR_DATE_CRATE))
   pData(CONST_USR_DATE_EDIT) = ThaiDate(pData(CONST_USR_DATE_EDIT))
   
   mCArray.Add pData
Next

mCGridEx.Rebind
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Set_fraToFileEnable(bEnabled As Boolean)
On Error GoTo ErrHandle

   fraToFile.enabled = bEnabled

   cmdPrint.enabled = bEnabled
'   cmdToFile.enabled = bEnabled
'   txtToFile.enabled = bEnabled
   chkToFile.enabled = bEnabled
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_fraToFileEnable")
   Err.Raise gErrhandler.LastErrNo, "Set_fraToFileEnable", gErrhandler.LastErrMsg
End Sub

Private Sub bSetUI(enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim UI As control

Select Case enScrMode
   Case Enum_ScrMode.Initial
   
      cmdAdd.Visible = True
      cmdEdit.Visible = True
      cmdDelete.Visible = True
      cmdSearch.Visible = False
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
      If grdEX.ItemCount > 0 Then
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)  'True
         cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
      Else
         cmdEdit.enabled = False
         cmdDelete.enabled = False
      End If

      cmdSave.Visible = False
      cmdCancel.Visible = False
      cmdExit.Visible = True
      grdEX.enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = True
            UI.TabStop = False
            UI.Text = ""
            UI.tag = ""
         End If
      Next
      
   Case Enum_ScrMode.Add
   
      cmdAdd.enabled = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdSearch.Visible = False
      
      '         cmdPrint.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      cmdExit.Visible = False
      grdEX.enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
               UI.Locked = False
               UI.TabStop = True
               UI.Text = ""
               UI.tag = ""
         End If
      Next
      
      Call Set_fraToFileEnable(False)
            
   Case Enum_ScrMode.Edit
   
      cmdAdd.Visible = False
      cmdEdit.enabled = False
      cmdDelete.Visible = False
      cmdSearch.Visible = False
      '         cmdPrint.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      cmdExit.Visible = False
      grdEX.enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.Name = "TxtYear" Then
               UI.Locked = True
               UI.TabStop = False
            Else
               UI.Locked = False
               UI.TabStop = True
            End If
         End If
      Next
      
      Call Set_fraToFileEnable(False)
End Select

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEx_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   If mScreenMode.Mode <> Add Then
     txtYear.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_YEAR)
     TxtAmount.Text = Format$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_INDEX), "###0.00")
     txtMark.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MARK)
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub TxtAmount_GotFocus()
On Error GoTo ErrHandle


   Call SetHighLightTextBox(TxtAmount)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtAmount_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub TxtMark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtMark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtMark_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle


   Call SetHighLightTextBox(txtYear)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sYear  As String, sMark As String, sUsed As String
Dim sAmount As String
Dim sData As String
Dim sServiceName As String
sServiceName = "E8_InsCusIndicator"
Insert_ToDB = False

sYear = Trim$(txtYear.Text)
sMark = Trim$(txtMark.Text)
sAmount = Format$(Trim$(TxtAmount.Text), "###0.00")
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "AMOUNT", sAmount) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'rcode = gSASc.CallService(sServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_ADD_FAIL, , sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_ADD_FAIL, "เนื่องจาก " & vbNewLine & "ประจำปีงบประมาณซ้ำ", sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
If val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sYear  As String, sMark As String, sUsed As String
Dim sAmount As String
Dim sData As String
Dim sServiceName As String
sServiceName = "E8_UpdCusIndicator"
Update_ToDB = False

sYear = Trim$(txtYear.Text)
sMark = Trim$(txtMark.Text)
sAmount = Format$(Trim$(TxtAmount.Text), "###0.00")
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "AMOUNT", sAmount) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'rcode = gSASc.CallService(sServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sYear  As String
Dim sData As String
Dim sServiceName As String
sServiceName = "E8_DelCusIndicator"
Delete_ToDB = False

sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'rcode = gSASc.CallService(sServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

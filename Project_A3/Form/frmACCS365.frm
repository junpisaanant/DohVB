VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS365 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8940
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14670
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8940
   ScaleWidth      =   14670
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   22
      Top             =   6540
      Width           =   1455
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   21
      Top             =   6540
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   1560
      TabIndex        =   17
      Top             =   6420
      Width           =   6285
      Begin VB.CommandButton cmdExport 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5820
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   1035
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1320
         TabIndex        =   20
         Top             =   180
         Width           =   4440
         _ExtentX        =   7832
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6510
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11670
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1545
         Left            =   150
         TabIndex        =   10
         Top             =   150
         Width           =   11355
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   9840
            TabIndex        =   7
            Top             =   630
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   9840
            TabIndex        =   6
            Top             =   255
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2535
            TabIndex        =   2
            Top             =   285
            Width           =   375
         End
         Begin VB.CommandButton cmdFind3 
            Caption         =   "..."
            Height          =   315
            Left            =   3510
            TabIndex        =   5
            Top             =   1050
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2940
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   285
            Width           =   3405
            _ExtentX        =   6006
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1770
            TabIndex        =   1
            Top             =   285
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Left            =   1770
            TabIndex        =   4
            Top             =   1050
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   20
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
         Begin EMS.ComboSelect cboBorrowName 
            Height          =   315
            Left            =   1770
            TabIndex        =   14
            Top             =   660
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            RoleName        =   "ผู้ยืม"
         End
         Begin MSMask.MaskEdBox mskCardID 
            Height          =   315
            Left            =   8025
            TabIndex        =   15
            Top             =   660
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label lblCardID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขประจำตัวประชาชน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6330
            TabIndex        =   16
            Top             =   660
            Width           =   1560
         End
         Begin VB.Label lblBorrowName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ยืม "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1290
            TabIndex        =   13
            Top             =   660
            Width           =   360
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   960
            TabIndex        =   12
            Top             =   285
            Width           =   690
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่สัญญาการยืมเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   11
            Top             =   1050
            Width           =   1545
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5130
         Left            =   90
         TabIndex        =   9
         Top             =   1350
         Width           =   11460
         Begin GridEX20.GridEX grdEX 
            Height          =   4665
            Left            =   60
            TabIndex        =   8
            Top             =   390
            Width           =   11340
            _ExtentX        =   20003
            _ExtentY        =   8229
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS365.frx":0000
            FormatStyle(2)  =   "frmACCS365.frx":015C
            FormatStyle(3)  =   "frmACCS365.frx":020C
            FormatStyle(4)  =   "frmACCS365.frx":02C0
            FormatStyle(5)  =   "frmACCS365.frx":0398
            FormatStyle(6)  =   "frmACCS365.frx":0450
            FormatStyle(7)  =   "frmACCS365.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS365.frx":0550
         End
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8190
      Top             =   6480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      FileName        =   "15"
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS365"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS365"
Private Const SCREEN_ID = "ACCS365"
Private Const TITLE_NAME = "สืบค้นข้อมูลในทะเบียนคุมบัญชีย่อยลูกหนี้เงินรองจ่าย"
Private Const CBO_NOT_SELECT_INDEX As Integer = -1
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
'GRID1

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mClsOrg As clsOrg

Private sOrgCode As String
Private sOrgID As String
Private sOrgName As String
Private sOfficer_ID As String

Private mDocNo As String
Private mOfficerName As String
Private mCardID As String
Private mFromACCS304 As Boolean

Private Enum COL
   doc_date
   doc_no
   RECEIVE_DATE
   Description
   DR_AMT
   CR_AMT
   TO_AMT
   DUE_DATE
   count
End Enum

Dim blnEOF As Boolean

Public Property Let P_DOC_NO(value As String)
   mDocNo = value
End Property

Public Property Let P_OFFICER_NAME(value As String)
   mOfficerName = value
End Property

Public Property Let P_CARD_ID(value As String)
   mCardID = value
End Property

Public Property Let P_FROM_ACCS304(value As Boolean)
   mFromACCS304 = value
End Property


Private Sub cboBorrowName_Change()
On Error GoTo ErrHandle
   
   Dim strTmp As String
   strTmp = cboBorrowName.CardID
   mskCardID.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
'   txtChequeNo.Text = ""
'   txtToFile.Text = ""
'   chkToFile.value = False
'   Frame2.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowName_Click()
On Error GoTo ErrHandle
   
   Dim strTmp As String
   strTmp = cboBorrowName.CardID
   mskCardID.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   txtChequeNo.Text = ""
   txtToFile.Text = ""
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   
   If chkToFile.value = Checked Then
      Call SetLoadFrame(True, True)
'      txtToFile.Enabled = True
'      cmdExport(6).Enabled = True
   Else
      Call SetLoadFrame(True, False)
'      txtToFile.Enabled = False
'      cmdExport(6).Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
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
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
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


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   cboBorrowName.listindex = CBO_NOT_SELECT_INDEX
   If gUser.ORG_CENTER <> gOrgCenter.Org_Center_Y_Code Then
      mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtOrgName.Text = gUser.ORG_NAME
   End If
   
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
'   chkToFile.value = Unchecked
'   chkToFile.Enabled = False
'   txtToFile.Enabled = False
'   cmdExport().Enabled = False
'   Frame2.Enabled = False

   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = "หน่วยงาน : " & mskOrg.Text & " " & txtOrgName.Text & _
                        IIf(cboBorrowName.Text <> "", ", ผู้ยืม : " & cboBorrowName.Text, "") & _
                        IIf(mskCardID.Text <> gConstCardIDFormat, ", เลขประจำตัวประชาชน : " & mskCardID.Text, "") & _
                        IIf(Len(Trim$(txtChequeNo.Text)) <> 0, ", เลขที่สัญญาการยืมเงิน : " & txtChequeNo.Text, "")

   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT


   If LoadData() Then
'      Frame2.Enabled = True
      Call SetLoadFrame(True, False)
      cmdPrint.Enabled = True
'      chkToFile.Enabled = True
'      chkToFile.value = Unchecked
'      txtToFile.Text = ""
'      cmdExport(6).Enabled = False
   Else
      mCArray.Clear
      mCGridEX.Rebind
      Call SetLoadFrame(False, False)
      GoTo BEFORE_EXIT
   End If
      
  
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      Set mClsOrg = New clsOrg
      Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
      sOrgID = mClsOrg.ORG_ID
      
      mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdFind3_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS304s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS304s
   If GetOrg_Acc(mClsOrg, mskOrg) Then
      mskOrg.Text = mClsOrg.ORG_FULLCODE
      txtOrgName.Text = mClsOrg.ORG_NAME
      sOrgID = mClsOrg.ORG_ID
   Else
      mskOrg.Text = gConstOrgFormat
      txtOrgName.Text = ""
      GoTo BEFORE_EXIT
   End If
   frm.P_LOCK_ORG = True
   Load frm
   frm.P_ORG_CODE = mskOrg.Text
   frm.P_ORG_NAME = txtOrgName.Text
   frm.P_ORG_ID = sOrgID
   frm.Show vbModal
   If frm.P_SELECTED Then
      txtChequeNo.Text = frm.P_DOC_NO
      mLock.UnlockUI
      If txtChequeNo.Enabled Then txtChequeNo.SetFocus
   End If
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_Change()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   txtToFile.Text = ""
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskCardID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtOrgName.Text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
   
   mskCardID.Text = gConstCardIDFormat
   cboBorrowName.Clear
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mClsOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         sOrgID = mClsOrg.ORG_ID
      End If
   End If

Call LstOfficerComboSelect(cboBorrowName, sOrgID)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrg_Desc_Click(Index As Integer)
On Error GoTo ErrHandle
   sOfficer_ID = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrg_Desc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_Change()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrgName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   Call SetLoadFrame(False, False)
   cmdPrint.Enabled = False
  
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrg.Enabled = True
      cmdFind.Enabled = True
   Else
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
  
'   cboBorrowName.Clone = gCboOfficer
'   cboBorrowName.LockLevel = cbsOffice
  Call LstOfficerComboSelect(cboBorrowName, gUser.ORG_ID)
  
   sOrgID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   
   If Len(mDocNo) <> 0 Then
      txtChequeNo.Text = mDocNo
   End If
   
    If Len(mOfficerName) <> 0 Then
      cboBorrowName.Text = mOfficerName
   End If
   
   If Len(mCardID) <> 0 Then
      mskCardID.Text = mCardID
   End If
   
   If mFromACCS304 Then
      If Not LoadData Then
         GoTo BEFORE_EXIT
      End If
      
      cmdPrint.Enabled = True
      Call SetLoadFrame(True, False)
   End If
  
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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdEX, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงิน/ใบสำคัญ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เงินยืม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่งคืน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันครบกำหนด", 3, jgexAlignCenter)
   m_TotalWidth = 29
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Set mClsOrg = New clsOrg
   ValidateData = False
   
   If Trim$(mskOrg.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         sOrgID = mClsOrg.ORG_ID
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(cboBorrowName.Text) = 0 _
   And mskCardID.Text = gConstCardIDFormat _
   And Len(txtChequeNo.Text) = 0 Then
      MsgBox "กรุณาระบุข้อมูล ผู้ยืมและเลขประจำตัวประชาชนหรือเลขที่สัญญาการยืมเงิน อย่างใดอย่างหนึ่ง", vbExclamation, MSG_TITLE_CRITICAL
      mLock.UnlockUI
      If cboBorrowName.Enabled Then
         cboBorrowName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(cboBorrowName.Text) <> 0 Or mskCardID.Text <> gConstCardIDFormat Then
      If Not AccValidate_Lengh(cboBorrowName.Text, lblBorrowName.Caption, 1, 100, True) Then
         mLock.UnlockUI
         If cboBorrowName.Enabled Then
            cboBorrowName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_CardID(mskCardID.Text, lblCardID.Caption, True) Then
         mLock.UnlockUI
         If mskCardID.Enabled Then
            GoTo BEFORE_EXIT
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      If Not AccValidate_Lengh(txtChequeNo.Text, Label1.Caption, 1, 20, True) Then
         mLock.UnlockUI
         If txtChequeNo.Enabled Then
            txtChequeNo.SetFocus
         End If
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

Private Sub SetLoadFrame(pEnable As Boolean, pCheck As Boolean)
   chkToFile.Enabled = pEnable
   If Not pEnable Then
      chkToFile.value = pEnable
   End If
   cmdExport.Enabled = pCheck
   txtToFile.Locked = Not pCheck
   If pCheck Then
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      txtToFile.Text = ""
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim retCode As String
   Dim i As Long
   Dim pCode As String
   Dim pMsg As String
   Dim cls As clsPipeData
   Dim sCardID As String
   Dim sBorrowName As String
 
   LoadData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   sCardID = IIf(mskCardID.Text = gConstCardIDFormat, "", UnFormat_CardID(mskCardID.Text))
   sBorrowName = cboBorrowName.Text
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Trim$(sOrgID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtChequeNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", sCardID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BORROW_NAME", sBorrowName) Then GoTo BEFORE_EXIT
 
   If Not modUtil.CallService(gSaSc, "A3_SrhBorrow", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.Description, "DESCRIPTION")
   Call cls.SetValue(COL.DR_AMT, "DR_AMT")
   Call cls.SetValue(COL.CR_AMT, "CR_AMT")
'  Call cls.SetValue(COL.TO_AMT, "TO_AMT")
   Call cls.SetValue(COL.DUE_DATE, "DUE_DATE")
   Call cls.SetValue(COL.RECEIVE_DATE, "RECEIVE_DATE")

   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To rowCount - 1
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.Description) = cls.GetValue(COL.Description)
      pData(COL.DR_AMT) = Format_Money(cls.GetValue(COL.DR_AMT))
      pData(COL.CR_AMT) = Format_Money(cls.GetValue(COL.CR_AMT))
      pData(COL.TO_AMT) = Format_Money(CDbl(Unformat_Money(pData(COL.TO_AMT))) + CDbl(Unformat_Money(pData(COL.DR_AMT))) - CDbl(Unformat_Money(pData(COL.CR_AMT))))
      pData(COL.DUE_DATE) = ThaiDate(cls.GetValue(COL.DUE_DATE))
      pData(COL.RECEIVE_DATE) = ThaiDate(cls.GetValue(COL.RECEIVE_DATE))

      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True
BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS365 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS713 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7380
   ClientLeft      =   825
   ClientTop       =   1155
   ClientWidth     =   11850
   LinkTopic       =   "Form3"
   ScaleHeight     =   7380
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1620
      TabIndex        =   31
      Top             =   6480
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   15
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5520
         TabIndex        =   17
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   16
         Top             =   180
         Width           =   4125
         _extentx        =   7276
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS713.frx":0000
         textfont        =   "frmEMSS713.frx":002C
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   435
      Left            =   180
      TabIndex        =   14
      Top             =   6570
      Width           =   1395
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10095
      TabIndex        =   18
      Top             =   6570
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6465
      Left            =   60
      TabIndex        =   19
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1785
         Left            =   180
         TabIndex        =   20
         Top             =   240
         Width           =   11220
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   3
            Left            =   2355
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1320
            Width           =   315
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   2
            Left            =   2355
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   960
            Width           =   315
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   3480
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   615
            Width           =   300
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   23
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   22
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   435
            Left            =   9540
            TabIndex        =   12
            Top             =   825
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   435
            Left            =   9540
            TabIndex        =   11
            Top             =   300
            Width           =   1395
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2160
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   255
            Width           =   315
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2490
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   255
            Width           =   6600
            _extentx        =   11642
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS713.frx":0058
            textfont        =   "frmEMSS713.frx":0084
         End
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1470
            TabIndex        =   2
            Top             =   615
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   20
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS713.frx":00B0
            textfont        =   "frmEMSS713.frx":00DC
         End
         Begin EMS.SmartTextBox txtPartTypeCode 
            Height          =   315
            Left            =   1470
            TabIndex        =   5
            Top             =   960
            Width           =   855
            _extentx        =   1508
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   2
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS713.frx":0108
            textfont        =   "frmEMSS713.frx":0134
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Left            =   1470
            TabIndex        =   0
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPartTypeName 
            Height          =   315
            Left            =   4860
            TabIndex        =   7
            Top             =   990
            Width           =   4230
            _extentx        =   7461
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   50
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS713.frx":0160
            textfont        =   "frmEMSS713.frx":018C
         End
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   4860
            TabIndex        =   4
            Top             =   630
            Width           =   4230
            _extentx        =   7461
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   50
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS713.frx":01B8
            textfont        =   "frmEMSS713.frx":01E4
         End
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1470
            TabIndex        =   8
            Top             =   1320
            Width           =   855
            _extentx        =   1508
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   4
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS713.frx":0210
            textfont        =   "frmEMSS713.frx":023C
         End
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   4860
            TabIndex        =   10
            Top             =   1350
            Width           =   4230
            _extentx        =   7461
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   50
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS713.frx":0268
            textfont        =   "frmEMSS713.frx":0294
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   30
            Top             =   1320
            Width           =   585
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4320
            TabIndex        =   29
            Top             =   1350
            Width           =   495
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อประเภทพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3750
            TabIndex        =   28
            Top             =   990
            Width           =   1065
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4305
            TabIndex        =   27
            Top             =   660
            Width           =   510
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   26
            Top             =   960
            Width           =   1155
         End
         Begin VB.Label lblOrgCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   25
            Top             =   255
            Width           =   1260
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   24
            Top             =   615
            Width           =   960
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4260
         Left            =   180
         TabIndex        =   13
         Top             =   2070
         Width           =   11235
         _ExtentX        =   19817
         _ExtentY        =   7514
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   10
         Column(1)       =   "frmEMSS713.frx":02C0
         Column(2)       =   "frmEMSS713.frx":0428
         Column(3)       =   "frmEMSS713.frx":0550
         Column(4)       =   "frmEMSS713.frx":0678
         Column(5)       =   "frmEMSS713.frx":07AC
         Column(6)       =   "frmEMSS713.frx":0900
         Column(7)       =   "frmEMSS713.frx":0A54
         Column(8)       =   "frmEMSS713.frx":0B70
         Column(9)       =   "frmEMSS713.frx":0C98
         Column(10)      =   "frmEMSS713.frx":0DCC
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS713.frx":0EF4
         FormatStyle(2)  =   "frmEMSS713.frx":1050
         FormatStyle(3)  =   "frmEMSS713.frx":1100
         FormatStyle(4)  =   "frmEMSS713.frx":11B4
         FormatStyle(5)  =   "frmEMSS713.frx":128C
         FormatStyle(6)  =   "frmEMSS713.frx":1344
         ImageCount      =   0
         PrinterProperties=   "frmEMSS713.frx":1424
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7740
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS713"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mGridEX As CGridEX
Private mArray As CGrdArray
Private mClsReport As clsReport
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS713"
Private Const TITLE_NAME = "สืบค้นทะเบียนยอดคงเหลือ"
Private Const SCREEN_ID = "EMSS713"
Private Const FilterPic = "Text (*.txt)|*.txt"

Private Const CONST_COL_COUNT = 19
Private Const CONST_COUNT = 0
Private Const CONST_ORG_ID = 1
Private Const CONST_ORG_CODE = 2
Private Const CONST_ORG_NAME = 3
Private Const CONST_PART_ID = 4
Private Const CONST_PART_CODE = 5
Private Const CONST_PART_NAME = 6
Private Const CONST_MAKE_ID = 7
Private Const CONST_MAKE_CODE = 8
Private Const CONST_MAKE_NAME = 9
Private Const CONST_REMAIN_QTY = 10
Private Const CONST_DATE = 11
Private Const CONST_PRICE = 12
Private Const CONST_PART_TYPE_ID = 13
Private Const CONST_UNIT_SHORT_NAME = 14
Private Const CONST_PART_TYPE_CODE = 15
Private Const CONST_PART_TYPE_NAME = 16
Private Const CONST_UNIT_ID = 17
Private Const CONST_UNIT_CODE = 18


Private mOrgID As String
Private mErrCode As Long

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS710 = Nothing

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS713

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   If Not ValidateData Then
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   If Not LoadData Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   Else
      cmdPrint.Enabled = True
      Frame3.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

Private Sub cmdToFile_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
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

Private Sub cmdView_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'Developer Modify
'   Select Case Index
'      Case 0
'         frmEMSS229.Show vbModal
'      Case 1
'         frmEMSS632.Show vbModal
'      Case 2
'         frmEMSS628.Show vbModal
'   End Select
   Dim sData As String
   Dim frm As Form
   
   Screen.MousePointer = vbHourglass
   Select Case Index
      Case 0
         Set frm = New frmEMSS728
         frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
         'Frm.gAmphur_Level = "N"
         Load frm
         frm.show vbModal
      
         If Not frm.SelectCancel Then
            mOrgID = CLng(frm.gORG_ID)
            mskOrgCode.Text = frm.gORG_CODE + "-" + frm.gORG_SUBCODE
            txtOrgName.Text = frm.gOrg_Name
         End If
         mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus
         Unload frm
      Case 1
         Set frm = New frmEMSS721
         frm.lMAKE_CODE = Trim$(txtMakeCode.Text)
         If Not Global_Validate_OrgCode(mskOrgCode, txtOrgName, "ศูนย์เครื่องจักรกล", False) Then
            GoTo BEFORE_EXIT
         End If
         
         mOrgID = mskOrgCode.tag
         If Len(mOrgID) <> 0 Then
            frm.OrgID = mOrgID
         End If
            
         Load frm
         frm.show vbModal
         sData = frm.gPART_CODE
         If Len(sData) > 0 Then
            txtPartCode.Text = sData
            sData = frm.gPART_NAME
            txtPartName.Text = sData
            mLock.UnlockUI
            If txtPartCode.Enabled Then txtPartCode.SetFocus
         End If
         Unload frm
      Case 2
         Set frm = New frmEMSS726
         Load frm
         frm.show vbModal
         sData = frm.TypeCode
         If Len(sData) > 0 Then
            txtPartTypeCode.Text = sData
            txtPartTypeName.Text = frm.TypeName
         End If
         mLock.UnlockUI: If txtPartTypeCode.Enabled Then txtPartTypeCode.SetFocus
         Unload frm
      Case 3
'         Set Frm = New frmEMSS722
'         Load Frm
'         Frm.Show vbModal
'         sData = Frm.gMAKE_CODE
'         If Len(sData) > 0 Then txtMakeCode.Text = sData
'         mLock.UnlockUI: If txtMakeCode.Enabled Then txtMakeCode.SetFocus
'         Unload Frm
         
         frmEMSS722.SCREENNO = SCREEN_ID
         frmEMSS722.show vbModal
                  
         If frmEMSS722.Choose Then
            sData = frmEMSS722.MakeCode
            If Len(sData) > 0 Then txtMakeCode.Text = sData
            txtMakeName.Text = frmEMSS722.MakeName
            mLock.UnlockUI: If txtMakeCode.Enabled Then txtMakeCode.SetFocus
         End If
         
         Unload frmEMSS722
   End Select
   
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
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
   
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   mskOrgCode.Text = gConstOrgFormat
   mOrgID = ""
   Call ClearGrid
   mLock.UnlockUI
   mskOrgCode.SetFocus
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
            
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   End If
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงศูนย์เครื่องจักรกล", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหมายเลขพัสดุ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงยี่ห้อ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ซื้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงประเภทพัสดุ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อหน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทพัสดุ", 0, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหน่วยนับ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยนับ", 0, jgexAlignLeft, , , False)
   
      
   m_TotalWidth = 28
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.Init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call mLock.Init(Me)
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Set mGridEX = New CGridEX
   Set mArray = New CGrdArray
   
   Call InitGrid
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   mOrgID = gUser.Org_ID
   
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Unload Me
   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub



Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   mOrgID = ""
   txtOrgName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sOrgID As String
   Dim sOrgName As String

   If mskOrgCode.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      mLock.UnlockUI
      If Not Validate_Org(mskOrgCode, , lblOrgCode.Caption) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode, lblOrgCode.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      txtOrgName.Text = sOrgName
      mOrgID = sOrgID
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
      
   If (Trim$(mskOrgCode.Text) = gConstOrgFormat And Trim$(txtMakeCode.Text) = "" And Trim$(txtMakeName.Text) = "" And Trim$(txtPartTypeCode.Text) = "" And _
      Trim$(txtPartTypeName.Text) = "" And Trim$(txtPartCode.Text) = "" And Trim$(txtPartName.Text) = "") Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode(mskOrgCode, txtOrgName, "ศูนย์เครื่องจักรกล", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim pRef As Long
   Dim nRows As Long
   Dim nCols As Long
   Dim lRows As Long
   Dim lcols As Long
   Dim sData As String
   Dim pData() As String
   Dim blnFlagOverLimitRows As Boolean
   Dim bEOF As Boolean
      
   Dim sPART_CODE As String
   Dim sPART_NAME As String
   Dim sPART_NAME_LIKE As String
   Dim sMAKE_CODE As String
   Dim sMAKE_NAME As String
   Dim sMAKE_NAME_LIKE As String
   Dim sPART_TYPE_CODE As String
   Dim sPART_TYPE_NAME As String
   Dim sPART_TYPE_NAME_LIKE As String
   Dim FLAG_PART_NAME As String
   Dim FLAG_MAKE_NAME As String
   Dim FLAG_PART_TYPE_NAME As String
   
   
   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   sPART_CODE = txtPartCode.Text
   sPART_NAME = Trim$(txtPartName.Text)
   sMAKE_CODE = Trim$(txtMakeCode.Text)
   sMAKE_NAME = Trim$(txtMakeName.Text)
   sPART_TYPE_CODE = Trim$(txtPartTypeCode.Text)
   sPART_TYPE_NAME = Trim$(txtPartTypeName.Text)
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
      
'   If Trim$(sPART_CODE) <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPART_CODE) Then GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(sPART_NAME) <> "" Then
'      Call ReplaceStarWithPercent(sPART_NAME, FLAG_PART_NAME)
'      If Not SASDAddVar(gSASc, pSASD, "PART_NAME", sPART_NAME) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", FLAG_PART_NAME) Then GoTo BEFORE_EXIT
'   Else
'      If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(sMAKE_CODE) <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sMAKE_CODE) Then GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(sMAKE_NAME) <> "" Then
'      Call ReplaceStarWithPercent(sMAKE_NAME, FLAG_MAKE_NAME)
'      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME", sMAKE_NAME) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", FLAG_MAKE_NAME) Then GoTo BEFORE_EXIT
'   Else
'      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(sPART_TYPE_CODE) <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sPART_TYPE_CODE) Then GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(sPART_TYPE_NAME) <> "" Then
'      Call ReplaceStarWithPercent(sPART_TYPE_NAME, FLAG_PART_TYPE_NAME)
'      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME", sPART_TYPE_NAME) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", FLAG_PART_TYPE_NAME) Then GoTo BEFORE_EXIT
'   Else
'      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
'   End If
'
'   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   'CALL SERVICE
   
   
   If Not AddVariable(pSASD) Then GoTo BEFORE_EXIT
   
'   pRef = gSASc.CallService("E7_SrhInventory", pSASD, CALL_SERVICE_TIMEOUT)
'   If pRef <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E7_SrhInventory" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_SrhInventory", pSASD, pRef, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pRef, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf Not SASDShow_Return_Get(gSASc, pRef) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   nRows = CLng(SASDGetValue(gSASc, pRef, "ROW_COUNT"))
   nCols = CLng(SASDGetValue(gSASc, pRef, "COL_COUNT"))
   
   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To nRows - 1
      lcols = 1
      sData = SASDGetValue_Array(gSASc, pRef, "RECORD", lRows)
      
      pData(CONST_COUNT) = lRows + 1
      pData(CONST_ORG_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_PART_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_PART_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_PART_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_MAKE_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_MAKE_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_MAKE_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_REMAIN_QTY) = Format_Number(GetParam(sData, lcols, bEOF), 0, True)
      pData(CONST_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      pData(CONST_PRICE) = Format_Number(GetParam(sData, lcols, bEOF), 2, True)
      pData(CONST_PART_TYPE_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_PART_TYPE_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_PART_TYPE_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_UNIT_ID) = GetParam(sData, lcols, bEOF)
      pData(CONST_UNIT_CODE) = GetParam(sData, lcols, bEOF)
      pData(CONST_UNIT_SHORT_NAME) = GetParam(sData, lcols, bEOF)

      mArray.Add pData
   Next lRows

   mGridEX.Rebind
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & nRows & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddVariable(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim sPartNameLike As String
   Dim sPartName As String
   Dim sPartTypeNameLike As String
   Dim sPartTypeName As String
   Dim sMakeName As String
   Dim sMakeNameLike As String
   Dim sOrgName As String
   Dim sOrgID As String
   
   AddVariable = False
   
   sPartName = ReplaceStarWithPercent(Trim$(txtPartName.Text), sPartNameLike)
   sPartTypeName = ReplaceStarWithPercent(Trim$(txtPartTypeName.Text), sPartTypeNameLike)
   sMakeName = ReplaceStarWithPercent(Trim$(txtMakeName.Text), sMakeNameLike)
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(mskOrgCode.Text) <> gConstOrgFormat Then
      If mOrgID = "" Then
         If Not Validate_Org(mskOrgCode, , lblOrgCode.Caption) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
         If Not LoadDataOrg(mskOrgCode, lblOrgCode.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
         mOrgID = sOrgID
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID_SRH", mOrgID) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPartCode.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE", txtPartCode.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPartName.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "PART_NAME", sPartName) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPartTypeCode.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", Trim$(txtPartTypeCode.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPartTypeName.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME", sPartTypeName) Then GoTo BEFORE_EXIT
   End If
      
   If Len(Trim$(txtMakeCode.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", Trim$(txtMakeCode.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMakeName.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME", sMakeName) Then GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", sPartNameLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", sPartTypeNameLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", sMakeNameLike) Then GoTo BEFORE_EXIT
   
   AddVariable = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVariable")
   Err.Raise gErrhandler.LastErrNo, "AddVariable", gErrhandler.LastErrMsg
End Function

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeName_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartName_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeName_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

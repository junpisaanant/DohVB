VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS635 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารหัสพัสดุ"
   ClientHeight    =   6690
   ClientLeft      =   1845
   ClientTop       =   3150
   ClientWidth     =   11055
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6690
   ScaleWidth      =   11055
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraPrintFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   3000
      TabIndex        =   25
      Top             =   6060
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5520
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1140
         TabIndex        =   14
         Top             =   180
         Width           =   4335
         _extentx        =   7646
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS635.frx":0000
         textfont        =   "frmEMSS635.frx":002C
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   13
         Top             =   210
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   1740
      TabIndex        =   12
      Top             =   6225
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1830
      Left            =   45
      TabIndex        =   17
      Top             =   120
      Width           =   10950
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1290
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1380
         Width           =   2055
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9405
         TabIndex        =   8
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9405
         TabIndex        =   9
         Top             =   600
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtTypeNo 
         Height          =   315
         Left            =   1290
         TabIndex        =   0
         Top             =   255
         Width           =   1005
         _extentx        =   1773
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
         textfont        =   "frmEMSS635.frx":0058
         textfont        =   "frmEMSS635.frx":0084
      End
      Begin EMS.SmartTextBox txtTypeName 
         Height          =   315
         Left            =   4680
         TabIndex        =   1
         Top             =   255
         Width           =   3975
         _extentx        =   7011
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
         textfont        =   "frmEMSS635.frx":00B0
         textfont        =   "frmEMSS635.frx":00DC
      End
      Begin EMS.SmartTextBox txtMakeNo 
         Height          =   315
         Left            =   1290
         TabIndex        =   2
         Top             =   615
         Width           =   1005
         _extentx        =   1773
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
         textfont        =   "frmEMSS635.frx":0108
         textfont        =   "frmEMSS635.frx":0134
      End
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   4680
         TabIndex        =   3
         Top             =   615
         Width           =   3975
         _extentx        =   7011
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
         textfont        =   "frmEMSS635.frx":0160
         textfont        =   "frmEMSS635.frx":018C
      End
      Begin EMS.SmartTextBox txtPartNo 
         Height          =   315
         Left            =   1290
         TabIndex        =   4
         Top             =   990
         Width           =   1905
         _extentx        =   3360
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
         textfont        =   "frmEMSS635.frx":01B8
         textfont        =   "frmEMSS635.frx":01E4
      End
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   4680
         TabIndex        =   5
         Top             =   990
         Width           =   3975
         _extentx        =   7011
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
         textfont        =   "frmEMSS635.frx":0210
         textfont        =   "frmEMSS635.frx":023C
      End
      Begin EMS.SmartTextBox txtPModel 
         Height          =   315
         Left            =   4680
         TabIndex        =   7
         Top             =   1370
         Width           =   3975
         _extentx        =   7011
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
         textfont        =   "frmEMSS635.frx":0268
         textfont        =   "frmEMSS635.frx":0294
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   7
         Left            =   4360
         TabIndex        =   26
         Top             =   1410
         Width           =   210
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   6
         Left            =   780
         TabIndex        =   24
         Top             =   1410
         Width           =   465
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   285
         TabIndex        =   23
         Top             =   1050
         Width           =   960
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   3960
         TabIndex        =   22
         Top             =   1050
         Width           =   615
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   3765
         TabIndex        =   21
         Top             =   675
         Width           =   810
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   345
         TabIndex        =   20
         Top             =   675
         Width           =   900
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3510
         TabIndex        =   19
         Top             =   315
         Width           =   1065
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   90
         TabIndex        =   18
         Top             =   315
         Width           =   1155
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   6225
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9705
      TabIndex        =   16
      Top             =   6225
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4080
      Left            =   60
      TabIndex        =   10
      Top             =   1965
      Width           =   10920
      _ExtentX        =   19262
      _ExtentY        =   7197
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS635.frx":02C0
      FormatStyle(2)  =   "frmEMSS635.frx":041C
      FormatStyle(3)  =   "frmEMSS635.frx":04CC
      FormatStyle(4)  =   "frmEMSS635.frx":0580
      FormatStyle(5)  =   "frmEMSS635.frx":0658
      FormatStyle(6)  =   "frmEMSS635.frx":0710
      FormatStyle(7)  =   "frmEMSS635.frx":07F0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS635.frx":0810
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   9060
      Top             =   6180
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS635"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS635"
Private Const TITLE_NAME = "ค้นหารหัสพัสดุ"
Private Const SCREEN_ID = "EMSS635"
Private Const CONST_COL_COUNT_EX = 28
Private Const CONST_COL_COUNT = 26
Private Const CONST_MAKE_CODE = 0
Private Const CONST_MAKE_NAME = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_PART_TYPE_ID = 4
Private Const CONST_PART_TYPE_CODE = 5
Private Const CONST_PART_TYPE_NAME = 6
Private Const CONST_UNIT_ID = 7
Private Const CONST_UNIT_CODE = 8
Private Const CONST_UNIT_SHORT_NAME = 9
Private Const CONST_PART_SIZE = 10
Private Const CONST_PART_MODEL = 11
Private Const CONST_REMARK = 12
Private Const CONST_STATUS_DESC = 13
Private Const CONST_CREATE_ORG_ID = 14
Private Const CONST_CREATE_ORG_CODE = 15
Private Const CONST_CREATE_ORG_NAME = 16
Private Const CONST_CREATE_USER = 17
Private Const CONST_CREATE_DATE = 18
Private Const CONST_UPDATE_USER = 19
Private Const CONST_UPDATE_DATE = 20
Private Const CONST_PART_ID = 21
Private Const CONST_MAKE_ID = 22
Private Const CONST_OK = 23
Private Const CONST_STATUS = 24
Private Const CONST_FLAG_FUEL = 25
Private Const CONST_PETROL_GRADE_CODE = 26
Private Const CONST_PETROL_GRADE_ORDER = 27

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private m_lMousePointer As Long
Private m_colClsPart As Collection
Private iModeOld As Enum_ScrMode
Private m_blnChoose As Boolean
Private mSTATUS As String
Private mMAKE_CODE As String
Private mFlagInsert As Boolean

Private mShowParentForm As Form
Private mPrintData As Boolean
Private mCondition As String

Private mShowPetrolGrade As Boolean

Private lost_focus_doc_no As String

'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Get ColClsPart() As Collection
   Set ColClsPart = m_colClsPart
End Property

Public Property Let FlagInsert(value As Boolean)
   mFlagInsert = value
End Property

Public Property Let ModeOld(pData As Enum_ScrMode)
   iModeOld = pData
End Property

Public Property Get ModeOld() As Enum_ScrMode
   ModeOld = iModeOld
End Property
Public Property Let lSTATUS(pData As String)
   mSTATUS = pData
End Property
Public Property Let lMAKE_CODE(pData As String)
   mMAKE_CODE = pData
End Property

Public Property Let ShowParentForm(frm As Form)
   Set mShowParentForm = frm
End Property

Public Property Let PrintData(pData As Boolean)
   mPrintData = pData
End Property

Public Property Let ShowPetrolGrade(pData As Boolean)
   mShowPetrolGrade = pData
End Property

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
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

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
      
   If MyChooseClick Then
      Me.Hide
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim oPart As clsPart
Dim lRow As Long
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   MyChooseClick = False
   Set oPart = New clsPart
   Set m_colClsPart = New Collection
   lRow = grdData.RowIndex(grdData.row)
   
   
   
   If mCArray(lRow, CONST_PART_ID) = "" Then
      oPart.PartID = 0
   Else
      oPart.PartID = mCArray(lRow, CONST_PART_ID)
   End If
   oPart.PartCode = mCArray(lRow, CONST_PART_CODE)
   oPart.PartName = mCArray(lRow, CONST_PART_NAME)
   If mCArray(lRow, CONST_PART_TYPE_ID) = "" Then
      oPart.PartTypeID = 0
   Else
      oPart.PartTypeID = mCArray(lRow, CONST_PART_TYPE_ID)
   End If
   
   oPart.PartTypeCode = mCArray(lRow, CONST_PART_TYPE_CODE)
   oPart.PartTypeName = mCArray(lRow, CONST_PART_TYPE_NAME)
   
   If mCArray(lRow, CONST_UNIT_ID) = "" Then
      oPart.UnitID = 0
   Else
      oPart.UnitID = mCArray(lRow, CONST_UNIT_ID)
   End If
   
   oPart.UnitCode = mCArray(lRow, CONST_UNIT_CODE)
   oPart.UnitName = mCArray(lRow, CONST_UNIT_SHORT_NAME)
   
   
   If mCArray(lRow, CONST_MAKE_ID) = "" Then
      oPart.MakeID = 0
   Else
      oPart.MakeID = mCArray(lRow, CONST_MAKE_ID)
   End If
   
   oPart.MakeCode = mCArray(lRow, CONST_MAKE_CODE)
   oPart.MakeName = mCArray(lRow, CONST_MAKE_NAME)
   oPart.PartSize = mCArray(lRow, CONST_PART_SIZE)
   oPart.PartModel = mCArray(lRow, CONST_PART_MODEL)
   oPart.REMARK = mCArray(lRow, CONST_REMARK)
'   If mCArray(lRow, CONST_STATUS_DESC) = "ใช้งาน" Then
'      oPart.Status = "Y"
'   Else
'      oPart.Status = "N"
'   End If
   
   oPart.Status = mCArray(lRow, CONST_STATUS)
   oPart.CreateOrgID = mCArray(lRow, CONST_CREATE_ORG_ID)
   oPart.CreateOrgCode = mCArray(lRow, CONST_CREATE_ORG_CODE)
   oPart.CreateOrgName = mCArray(lRow, CONST_CREATE_ORG_NAME)
   oPart.CrUser = mCArray(lRow, CONST_CREATE_USER)
   oPart.CrDate = mCArray(lRow, CONST_CREATE_DATE)
   oPart.UUser = mCArray(lRow, CONST_UPDATE_USER)
   oPart.UDate = mCArray(lRow, CONST_UPDATE_DATE)
   oPart.FlagFuel = mCArray(lRow, CONST_FLAG_FUEL)
   If mShowPetrolGrade Then
      oPart.PetrolGradeCode = mCArray(lRow, CONST_PETROL_GRADE_CODE)
      oPart.PetrolGradeOrder = mCArray(lRow, CONST_PETROL_GRADE_ORDER)
   End If
   m_colClsPart.Add oPart
   
   If mFlagInsert Then
      If oPart.Status <> "Y" And oPart.Status <> "P" Then
         MsgBox "ไม่สามารถนำพัสดุมาลงทะเบียนได้ เนื่องจากสถานะไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   Set oPart = Nothing
   Exit Function
ErrHandle:
   Set oPart = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   m_blnChoose = False
   Unload Me
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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

   Dim lngErrCode As Long
   Dim cls As clsPrintGrid
   Dim frmPrintPreview As frmPreview

   Set cls = New clsPrintGrid
   Set frmPrintPreview = New frmPreview
   
   Load frmPrintPreview

   Set cls.VSPrinter = frmPrintPreview.mSVSP
   Set cls.InitGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = "ข้อมูลรหัสพัสดุ"
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = mCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         Unload frmPreview
         GoTo BEFORE_EXIT
      End If
      frmPrintPreview.mSVSP.SaveFile = True
      frmPrintPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPrintPreview.mSVSP.OpenSaveFile
   Else
      frmPrintPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(lngErrCode) Then GoTo BEFORE_EXIT
   
   Call SetPosFrmPreview(frmPrintPreview)
   
   mLock.UnlockUI
   frmPrintPreview.Show vbModal, Me

   Unload frmPrintPreview
   
BEFORE_EXIT:
   If Not frmPrintPreview Is Nothing Then Set frmPrintPreview = Nothing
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
'   If Not Validate Then GoTo BEFORE_EXIT
   
   If MySearchClick Then
      If grdData.Enabled Then
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            grdData.SetFocus
            grdData.row = 1
         End If
      End If
      
      Call SaveValue
      Call SetModePrint(Ready)
      
   Else
      Call GridRebind(0)
      Call ClearPrintCondition
      If cmdChoose.Enabled Then cmdChoose.Enabled = False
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

Private Sub SaveValue()
On Error GoTo ErrHandle
    
    If Trim$(txtTypeNo.Text) <> "" Then
       lost_focus_doc_no = Trim$(txtTypeNo.Text)
    ElseIf Trim$(txtTypeName.Text) <> "" Then
       lost_focus_doc_no = Trim$(txtTypeName.Text)
    ElseIf Trim$(txtMakeNo.Text) <> "" Then
       lost_focus_doc_no = Trim$(txtMakeNo.Text)
    ElseIf Trim$(txtMakeName.Text) <> "" Then
       lost_focus_doc_no = Trim$(txtMakeName.Text)
    ElseIf Trim$(txtPartNo.Text) <> "" Then
       lost_focus_doc_no = txtPartNo.Text
    ElseIf Trim$(txtPartName.Text) <> "" Then
       lost_focus_doc_no = Trim$(txtPartName.Text)
    End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearValue()
On Error GoTo ErrHandle
   
    lost_focus_doc_no = ""
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Function Validate() As Boolean
'On Error GoTo ErrHandle
'
'   If (Trim$(txtTypeNo.Text) = "" And Trim$(txtMakeName.Text) = "" And Trim$(txtTypeNo.Text) = "" And _
'   Trim$(txtTypeName.Text) = "" And Trim$(txtPartNo.Text) = "" And Trim$(txtPartName.Text) = "") Then
'      Call MsgBox(GetMsg(Missing_Data, "ในการค้นหา"), vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Validate")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Function

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sTCode As String, sTName As String, sPCode As String, sPName As String, sMCode As String, sMName As String, sPModel As String
Dim blnTCode As String, blnTName As String, blnPCode As String, blnPName As String, blnMCode As String, blnMName As String, blnPModel As String
Dim pData() As String
Dim i As Long
Dim blnCondition As Boolean

Dim out_PART_CODE As String
Dim out_PART_NAME As String
Dim out_PART_TYPE_ID As String
Dim out_PART_TYPE_CODE As String
Dim out_PART_TYPE_NAME As String
Dim out_UNIT_ID As String
Dim out_UNIT_CODE As String
Dim out_UNIT_SHORT_NAME As String
Dim out_PART_SIZE As String
Dim out_PART_MODEL As String
Dim out_REMARK As String
Dim out_status As String
Dim out_CREATE_ORG_ID As String
Dim out_CREATE_ORG_CODE As String
Dim out_CREATE_ORG_NAME As String
Dim out_CREATE_USER As String
Dim out_CREATE_DATE As String
Dim out_UPDATE_USER As String
Dim out_UPDATE_DATE As String
Dim out_PART_ID As String
Dim out_MAKE_ID As String
Dim out_MAKE_CODE As String
Dim out_MAKE_NAME As String
Dim out_FLAG_FUEL As String
Dim out_PETROL_GRADE As String
Dim out_PETROL_GRADE_ORDER As String

Dim lng_PART_CODE As Long
Dim lng_PART_NAME As Long
Dim lng_PART_TYPE_ID As Long
Dim lng_PART_TYPE_CODE As Long
Dim lng_PART_TYPE_NAME As Long
Dim lng_UNIT_ID As Long
Dim lng_UNIT_CODE As Long
Dim lng_UNIT_SHORT_NAME As Long
Dim lng_PART_SIZE As Long
Dim lng_PART_MODEL As Long
Dim lng_REMARK As Long
Dim lng_STATUS As Long
Dim lng_CREATE_ORG_ID As Long
Dim lng_CREATE_ORG_CODE As Long
Dim lng_CREATE_ORG_NAME As Long
Dim lng_CREATE_USER As Long
Dim lng_CREATE_DATE As Long
Dim lng_UPDATE_USER As Long
Dim lng_UPDATE_DATE As Long
Dim lng_PART_ID As Long
Dim lng_MAKE_ID As Long
Dim lng_MAKE_CODE As Long
Dim lng_MAKE_NAME As Long
Dim lng_FLAG_FUEL As Long
Dim lng_PETROL_GRADE As Long
Dim lng_PETROL_GRADE_ORDER As Long

Dim sStatus As String

Dim blnEOF As Boolean
Dim blnFlagOverLimitRows As Boolean

   MySearchClick = False
   sTCode = Trim$(txtTypeNo.Text)
   sTName = Trim$(txtTypeName.Text)
   sPCode = txtPartNo.Text
   sPName = Trim$(txtPartName.Text)
   sMCode = Trim$(txtMakeNo.Text)
   sMName = Trim$(txtMakeName.Text)
   sPModel = Trim$(txtPModel.Text)
   
   Call SetPrintCondition
   
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   blnCondition = False
   If Not sTCode = "" Then
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sTCode) Then GoTo BEFORE_EXIT
   End If
   If Not sTName = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sTName, blnTName)
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME", sTName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", blnTName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sPCode = "" Then
      Call ReplaceStarWithPercent(sPCode, blnPCode)
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE_LIKE", blnPCode) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sPName = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sPName, blnPName)
      If Not SASDAddVar(gSASc, pSASD, "PART_NAME", sPName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", blnPName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sMCode = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sMCode, blnMCode)
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sMCode) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE_LIKE", blnMCode) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sMName = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sMName, blnMName)
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME", sMName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", blnMName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If cboStatus.Text <> "" Then
      blnCondition = True
      Select Case cboStatus.Text
         Case PART_STATUS_DESC_N: sStatus = "N"
         Case PART_STATUS_DESC_Y: sStatus = "Y"
         Case PART_STATUS_DESC_P: sStatus = "P"
         Case PART_STATUS_DESC_W: sStatus = "W"
      End Select
   End If
   If Not sPModel = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sPModel, blnPModel)
      If Not SASDAddVar(gSASc, pSASD, "PART_MODEL", sPModel) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PART_MODEL_LIKE", blnPModel) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_MODEL_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   
   If Not blnCondition Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
       GoTo BEFORE_EXIT
   End If
   
   'Call Service
   If sStatus <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If mShowPetrolGrade Then
      If Not SASDAddVar(gSASc, pSASD, "PETROL_GRADE_FLAG", "Y") Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E6_LstPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(lngOutCode, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim pData(IIf(mShowPetrolGrade, CONST_COL_COUNT_EX, CONST_COL_COUNT) - 1) As String
   
   out_PART_CODE = SASDGetValue(gSASc, lngOutCode, "PART_CODE")
   out_PART_NAME = SASDGetValue(gSASc, lngOutCode, "PART_NAME")
   out_PART_TYPE_ID = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_ID")
   out_PART_TYPE_CODE = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_CODE")
   out_PART_TYPE_NAME = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_NAME")
   out_UNIT_ID = SASDGetValue(gSASc, lngOutCode, "UNIT_ID")
   out_UNIT_CODE = SASDGetValue(gSASc, lngOutCode, "UNIT_CODE")
   out_UNIT_SHORT_NAME = SASDGetValue(gSASc, lngOutCode, "UNIT_SHORT_NAME")
   out_PART_SIZE = SASDGetValue(gSASc, lngOutCode, "PART_SIZE")
   out_PART_MODEL = SASDGetValue(gSASc, lngOutCode, "PART_MODEL")
   out_REMARK = SASDGetValue(gSASc, lngOutCode, "REMARK")
   out_status = SASDGetValue(gSASc, lngOutCode, "STATUS")
   out_CREATE_ORG_ID = SASDGetValue(gSASc, lngOutCode, "CREATE_ORG_ID")
   out_CREATE_ORG_CODE = SASDGetValue(gSASc, lngOutCode, "CREATE_ORG_CODE")
   out_CREATE_ORG_NAME = SASDGetValue(gSASc, lngOutCode, "CREATE_ORG_NAME")
   out_CREATE_USER = SASDGetValue(gSASc, lngOutCode, "CREATE_USER")
   out_CREATE_DATE = SASDGetValue(gSASc, lngOutCode, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSASc, lngOutCode, "UPDATE_USER")
   out_UPDATE_DATE = SASDGetValue(gSASc, lngOutCode, "UPDATE_DATETIME")
   out_PART_ID = SASDGetValue(gSASc, lngOutCode, "PART_ID")
   out_MAKE_ID = SASDGetValue(gSASc, lngOutCode, "MAKE_ID")
   out_MAKE_CODE = SASDGetValue(gSASc, lngOutCode, "MAKE_CODE")
   out_MAKE_NAME = SASDGetValue(gSASc, lngOutCode, "MAKE_NAME")
   out_FLAG_FUEL = SASDGetValue(gSASc, lngOutCode, "FLAG_FUEL")
   out_PETROL_GRADE = SASDGetValue(gSASc, lngOutCode, "PETROL_GRADE_CODE")
   out_PETROL_GRADE_ORDER = SASDGetValue(gSASc, lngOutCode, "PETROL_GRADE_ORDER")

   lng_PART_CODE = 1: lng_PART_NAME = 1
   lng_PART_TYPE_ID = 1: lng_PART_TYPE_CODE = 1
   lng_PART_TYPE_NAME = 1: lng_UNIT_ID = 1
   lng_UNIT_CODE = 1: lng_UNIT_SHORT_NAME = 1
   lng_PART_SIZE = 1: lng_PART_MODEL = 1
   lng_REMARK = 1: lng_STATUS = 1
   lng_CREATE_ORG_ID = 1: lng_CREATE_ORG_CODE = 1
   lng_CREATE_ORG_NAME = 1: lng_CREATE_USER = 1
   lng_CREATE_DATE = 1: lng_UPDATE_USER = 1
   lng_UPDATE_DATE = 1: lng_PART_ID = 1
   lng_MAKE_ID = 1: lng_MAKE_CODE = 1
   lng_MAKE_NAME = 1
   lng_FLAG_FUEL = 1
   lng_PETROL_GRADE = 1
   lng_PETROL_GRADE_ORDER = 1

   For i = 0 To Rowcount - 1
      pData(CONST_PART_CODE) = GetParam(out_PART_CODE, lng_PART_CODE, blnEOF)
      pData(CONST_PART_NAME) = Trim$(GetParam(out_PART_NAME, lng_PART_NAME, blnEOF))
      pData(CONST_PART_TYPE_ID) = Trim$(GetParam(out_PART_TYPE_ID, lng_PART_TYPE_ID, blnEOF))
      pData(CONST_PART_TYPE_CODE) = Trim$(GetParam(out_PART_TYPE_CODE, lng_PART_TYPE_CODE, blnEOF))
      pData(CONST_PART_TYPE_NAME) = Trim$(GetParam(out_PART_TYPE_NAME, lng_PART_TYPE_NAME, blnEOF))
      pData(CONST_UNIT_ID) = Trim$(GetParam(out_UNIT_ID, lng_UNIT_ID, blnEOF))
      pData(CONST_UNIT_CODE) = Trim$(GetParam(out_UNIT_CODE, lng_UNIT_CODE, blnEOF))
      pData(CONST_UNIT_SHORT_NAME) = Trim$(GetParam(out_UNIT_SHORT_NAME, lng_UNIT_SHORT_NAME, blnEOF))
      pData(CONST_PART_SIZE) = Trim$(GetParam(out_PART_SIZE, lng_PART_SIZE, blnEOF))
      pData(CONST_PART_MODEL) = Trim$(GetParam(out_PART_MODEL, lng_PART_MODEL, blnEOF))
      pData(CONST_REMARK) = Trim$(GetParam(out_REMARK, lng_REMARK, blnEOF))
      pData(CONST_STATUS) = Trim$(GetParam(out_status, lng_STATUS, blnEOF))
      
      Select Case Trim$(pData(CONST_STATUS))
         Case "Y"
            pData(CONST_STATUS_DESC) = PART_STATUS_DESC_Y
         Case "N"
            pData(CONST_STATUS_DESC) = PART_STATUS_DESC_N
         Case "P"
            pData(CONST_STATUS_DESC) = PART_STATUS_DESC_P
         Case "W"
            pData(CONST_STATUS_DESC) = PART_STATUS_DESC_W
      End Select
      
      pData(CONST_CREATE_ORG_ID) = Trim$(GetParam(out_CREATE_ORG_ID, lng_CREATE_ORG_ID, blnEOF))
      pData(CONST_CREATE_ORG_CODE) = Trim$(GetParam(out_CREATE_ORG_CODE, lng_CREATE_ORG_CODE, blnEOF))
      pData(CONST_CREATE_ORG_NAME) = Trim$(GetParam(out_CREATE_ORG_NAME, lng_CREATE_ORG_NAME, blnEOF))
      
      pData(CONST_CREATE_USER) = Trim$(GetParam(out_CREATE_USER, lng_CREATE_USER, blnEOF))
      pData(CONST_CREATE_DATE) = BCDate(Trim$(GetParam(out_CREATE_DATE, lng_CREATE_DATE, blnEOF)))
      pData(CONST_UPDATE_USER) = Trim$(GetParam(out_UPDATE_USER, lng_UPDATE_USER, blnEOF))
      pData(CONST_UPDATE_DATE) = BCDate(Trim$(GetParam(out_UPDATE_DATE, lng_UPDATE_DATE, blnEOF)))
      
      pData(CONST_PART_ID) = Trim$(GetParam(out_PART_ID, lng_PART_ID, blnEOF))
      pData(CONST_MAKE_ID) = Trim$(GetParam(out_MAKE_ID, lng_MAKE_ID, blnEOF))
      pData(CONST_MAKE_CODE) = Trim$(GetParam(out_MAKE_CODE, lng_MAKE_CODE, blnEOF))
      pData(CONST_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))

      If pData(CONST_STATUS) = "Y" Then
         pData(CONST_OK) = gOK
      ElseIf pData(CONST_STATUS) = "N" Then
         pData(CONST_OK) = gCancel
      End If
      pData(CONST_FLAG_FUEL) = Trim$(GetParam(out_FLAG_FUEL, lng_FLAG_FUEL, blnEOF))
      
      If mShowPetrolGrade Then
         pData(CONST_PETROL_GRADE_CODE) = Trim$(GetParam(out_PETROL_GRADE, lng_PETROL_GRADE, blnEOF))
         pData(CONST_PETROL_GRADE_ORDER) = Trim$(GetParam(out_PETROL_GRADE_ORDER, lng_PETROL_GRADE_ORDER, blnEOF))
      End If
      
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   MySearchClick = True

   If Not cmdChoose.Enabled Then cmdChoose.Enabled = True
   
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   
   If mMAKE_CODE <> "" Then txtMakeNo.Text = mMAKE_CODE
   
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   cmdChoose.Enabled = False
   Call ClearPrintCondition
   
   LoadCombo
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub LoadCombo()
On Error GoTo ErrHandle

   Call cboStatus.AddItem(PART_STATUS_DESC_Y)
   Call cboStatus.AddItem(PART_STATUS_DESC_N)
   Call cboStatus.AddItem(PART_STATUS_DESC_P)
   Call cboStatus.AddItem(PART_STATUS_DESC_W)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCombo")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set m_colClsPart = Nothing
   Set mLock = Nothing
   Screen.MousePointer = m_lMousePointer
   Set frmEMSS635 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'------------------------------------------------------------------------------------------------
'                                           Grid_Event
'------------------------------------------------------------------------------------------------
Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If gGrdHitTest Then
      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = vbKeyReturn Then
      KeyCode = 0
      Call MyChooseClick
      Me.Hide
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   Call GridRebind(0)
   Call ClearValue
   Call ClearPrintCondition
   cmdChoose.Enabled = False
   
   mLock.UnlockUI
   txtTypeNo.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 6, jgexAlignCenter) 'MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 10, jgexAlignLeft) 'MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 15, jgexAlignLeft) 'PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 15, jgexAlignLeft) 'PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 13, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'PART_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อหน่วยนับ", 10, jgexAlignLeft) 'UNIT_SHORT_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาดพัสดุ", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 10, jgexAlignLeft) 'PART_MODEL
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 6, jgexAlignLeft) 'STATUS
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลผู้สร้าง", 33, jgexAlignLeft) 'CREATE_ORG_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   
   If mShowPetrolGrade Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 20, jgexAlignLeft)
   End If
  
   m_TotalWidth = IIf(mShowPetrolGrade, 130, 110)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.init(IIf(mShowPetrolGrade, CONST_COL_COUNT_EX, CONST_COL_COUNT))
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind
   mCGridEX.ColumnFormat(CONST_PART_TYPE_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_MAKE_CODE + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_PART_CODE + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_MAKE_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_PART_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_PART_MODEL + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_UNIT_SHORT_NAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_STATUS_DESC + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_CREATE_ORG_NAME + 1) = cfNone
      
   If mShowPetrolGrade Then
      mCGridEX.ColumnFormat(CONST_PETROL_GRADE_CODE + 1) = cfNone
   End If
      
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtMakeName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPModel_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearPrintCondition
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtPModel.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPModel_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPModel_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPModel)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPModel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtTypeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtTypeNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeNo_Change()
On Error GoTo ErrHandle
   
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearPrintCondition
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtTypeNo.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeNo_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearPrintCondition
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtMakeNo.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartNo_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearPrintCondition
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtPartNo.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeName_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearPrintCondition
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtTypeName.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeName_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearPrintCondition
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtMakeName.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartName_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearPrintCondition
            
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtPartName.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String

   mCondition = ""
   separateChar = ""
   
   If Not Trim$(txtTypeNo.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(0).Caption & " : " & Trim$(txtTypeNo.Text)
      separateChar = ", "
   End If
   
   If Not Trim$(txtTypeName.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(1).Caption & " : " & Trim$(txtTypeName.Text)
      separateChar = ", "
   End If
   
   If Not Trim$(txtMakeNo.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(2).Caption & " : " & Trim$(txtMakeNo.Text)
      separateChar = ", "
   End If
   
   If Not Trim$(txtMakeName.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(3).Caption & " : " & Trim$(txtMakeName.Text)
      separateChar = ", "
   End If
   
   If Not Trim$(txtPartNo.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(4).Caption & " : " & Trim$(txtPartNo.Text)
      separateChar = ", "
   End If
   
   If Not Trim$(txtPartName.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(5).Caption & " : " & Trim$(txtPartName.Text)
      separateChar = ", "
   End If
   
   If Not Trim$(cboStatus.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(6).Caption & " : " & Trim$(cboStatus.Text)
      separateChar = ", "
   End If
   
   If Not Trim$(txtPModel.Text) = "" Then
      mCondition = mCondition & separateChar & lblData(7).Caption & " : " & Trim$(txtPModel.Text)
      separateChar = ", "
   End If
   
   If mCondition <> "" Then
      mCondition = "เงื่อนไข : " & mCondition
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SetModePrint(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   If mPrintData Then
      cmdPrint.Visible = True
      fraPrintFile.Visible = True
   Else
      cmdPrint.Visible = False
      fraPrintFile.Visible = False
      
      GoTo BEFORE_EXIT
   End If

   Select Case Mode
      Case Initial
         cmdPrint.Enabled = False
         chkToFile.value = Unchecked
         chkToFile.Enabled = False
         txtToFile.Text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         
      Case Ready
         cmdPrint.Enabled = True
         chkToFile.value = Unchecked
         chkToFile.Enabled = True
         txtToFile.Text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub ClearPrintCondition()
On Error GoTo ErrHandle

   mCondition = ""
   Call SetModePrint(Initial)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearPrintCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SetPosFrmPreview(pFrm As Form)
On Error GoTo ErrHandle
   If Not mShowParentForm Is Nothing Then
      pFrm.Width = mShowParentForm.Width
      pFrm.Height = mShowParentForm.Height + 80
      pFrm.Left = mShowParentForm.Left
      pFrm.Top = mShowParentForm.Top - 40
   Else
      Call CenterForm(pFrm)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPosFrmPreview")
   Err.Raise gErrhandler.LastErrNo, "SetPosFrmPreview", gErrhandler.LastErrMsg
End Sub


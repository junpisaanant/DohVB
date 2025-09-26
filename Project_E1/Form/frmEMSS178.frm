VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS178 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6915
   ClientLeft      =   615
   ClientTop       =   3375
   ClientWidth     =   9960
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6915
   ScaleWidth      =   9960
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox ChkAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ทั้งหมด"
      Height          =   240
      Left            =   405
      TabIndex        =   21
      Top             =   1920
      Width           =   1005
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   90
      TabIndex        =   15
      Top             =   5805
      Width           =   9780
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   3435
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   225
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   2115
         TabIndex        =   9
         Top             =   225
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblExpDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันสิ้นอายุภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   4
         Left            =   1065
         TabIndex        =   20
         Top             =   225
         Width           =   990
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3600
      Left            =   90
      TabIndex        =   14
      Top             =   2190
      Width           =   9780
      _ExtentX        =   17251
      _ExtentY        =   6350
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS178.frx":0000
      FormatStyle(2)  =   "frmEMSS178.frx":015C
      FormatStyle(3)  =   "frmEMSS178.frx":020C
      FormatStyle(4)  =   "frmEMSS178.frx":02C0
      FormatStyle(5)  =   "frmEMSS178.frx":0398
      FormatStyle(6)  =   "frmEMSS178.frx":0450
      FormatStyle(7)  =   "frmEMSS178.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS178.frx":0550
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1860
      Left            =   90
      TabIndex        =   13
      Top             =   30
      Width           =   9780
      Begin VB.ComboBox cboRegType 
         Height          =   315
         Left            =   1980
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   660
         Width           =   4695
      End
      Begin VB.CommandButton cmdEQ 
         Caption         =   "..."
         Height          =   300
         Left            =   2760
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1042
         Width           =   375
      End
      Begin VB.ComboBox cboEndMonth 
         Height          =   315
         Left            =   4170
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   300
         Width           =   1815
      End
      Begin VB.ComboBox cboStartMonth 
         Height          =   315
         Left            =   1980
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   300
         Width           =   1815
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8280
         TabIndex        =   8
         Top             =   660
         Width           =   1365
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8280
         TabIndex        =   7
         Top             =   300
         Width           =   1365
      End
      Begin EMS.SmartTextBox txtEQ_Code 
         Height          =   315
         Left            =   1980
         TabIndex        =   3
         Top             =   1035
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtEQ_Name 
         Height          =   315
         Left            =   3165
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1035
         Width           =   3510
         _ExtentX        =   6191
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtEqYYYY 
         Height          =   315
         Left            =   1980
         TabIndex        =   6
         Top             =   1440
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
      Begin VB.Label lblEQ_YYYY 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ. ที่ผลิต"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1005
         TabIndex        =   22
         Top             =   1500
         Width           =   915
      End
      Begin VB.Label lblEndDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3855
         TabIndex        =   19
         Top             =   360
         Width           =   180
      End
      Begin VB.Label lblStartDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1350
         TabIndex        =   18
         Top             =   360
         Width           =   570
      End
      Begin VB.Label lblRegType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทการจดทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   17
         Top             =   720
         Width           =   1605
      End
      Begin VB.Label lblEQ 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   " รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   675
         TabIndex        =   16
         Top             =   1095
         Width           =   1245
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   11
      Top             =   6465
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8535
      TabIndex        =   12
      Top             =   6465
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS178"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS178"
Private Const SCREEN_ID = "EMSS178"
Private Const TITLE_NAME = "เลือกเครื่องจักรกลที่ต้องการบันทึกการต่ออายุภาษีคราวละหลายคัน"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private tmpData As CgrdArray
Private mCar_id() As String
Private m_Cancel As Boolean

Private Const CONST_COL_COUNT = 16

Private Enum COL
   Check = 0
   DOH_NO
   License_Num
   OWNER_ORG_CODE
   EQ_TYPE_CODE
   EQ_TYPE_NAME
   EQ_MAKE_CODE
   EQ_MAKE_NAME_EN
   
   'Hide
   
   DOH_ID
   OWNER_ORG_ID
   OWNER_ORG_NAME
   RENT_ORG_ID
   RENT_ORG_CODE
   RENT_ORG_NAME
   EQ_STATUS
   EQ_STATUS_NAME
End Enum

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get getDOH_ID(Index As Long) As String
   getDOH_ID = tmpData(Index, COL.DOH_ID)
End Property

Public Property Get getDOH_NO(Index As Long) As String
   getDOH_NO = tmpData(Index, COL.DOH_NO)
End Property

Public Property Get getLICENSE_NUM(Index As Long) As String
   getLICENSE_NUM = tmpData(Index, COL.License_Num)
End Property

Public Property Get getOWNER_ORG_ID(Index As Long) As String
   getOWNER_ORG_ID = tmpData(Index, COL.OWNER_ORG_ID)
End Property

Public Property Get getOWNER_ORG_CODE(Index As Long) As String
   getOWNER_ORG_CODE = tmpData(Index, COL.OWNER_ORG_CODE)
End Property

Public Property Get getOWNER_ORG_NAME(Index As Long) As String
   getOWNER_ORG_NAME = tmpData(Index, COL.OWNER_ORG_NAME)
End Property

Public Property Get getEQ_TYPE_CODE(Index As Long) As String
   getEQ_TYPE_CODE = tmpData(Index, COL.EQ_TYPE_CODE)
End Property

Public Property Get getEQ_TYPE_NAME(Index As Long) As String
   getEQ_TYPE_NAME = tmpData(Index, COL.EQ_TYPE_NAME)
End Property

Public Property Get getEQ_MAKE_CODE(Index As Long) As String
   getEQ_MAKE_CODE = tmpData(Index, COL.EQ_MAKE_CODE)
End Property

Public Property Get getEQ_MAKE_NAME_EN(Index As Long) As String
   getEQ_MAKE_NAME_EN = tmpData(Index, COL.EQ_MAKE_NAME_EN)
End Property

Public Property Get getRENT_ORG_ID(Index As Long) As String
   getRENT_ORG_ID = tmpData(Index, COL.RENT_ORG_ID)
End Property

Public Property Get getRENT_ORG_CODE(Index As Long) As String
   getRENT_ORG_CODE = tmpData(Index, COL.RENT_ORG_CODE)
End Property

Public Property Get getRENT_ORG_NAME(Index As Long) As String
   getRENT_ORG_NAME = tmpData(Index, COL.RENT_ORG_NAME)
End Property

Public Property Get getEQ_STATUS(Index As Long) As String
   getEQ_STATUS = tmpData(Index, COL.EQ_STATUS)
End Property

Public Property Get getEQ_STATUS_NAME(Index As Long) As String
   getEQ_STATUS_NAME = tmpData(Index, COL.EQ_STATUS_NAME)
End Property

Public Property Get getEXP_DATE() As String
   getEXP_DATE = mskDate.Text
End Property

Public Property Get data() As CgrdArray
      Set data = tmpData
End Property

'==================================== SUB PROGRAM ==============================

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If cboStartMonth.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblStartDate.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboStartMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboStartMonth.listindex > cboEndMonth.listindex And cboEndMonth.listindex <> -1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblStartDate.Caption, " " & lblStartDate.Caption & " มีค่าว่ากว่า ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboStartMonth.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboRegType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRegType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboRegType.SetFocus
      GoTo BEFORE_EXIT
   End If

'   If Trim$(txtEQ_Name.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblEQ.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtEQ_Code.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Not txtEqYYYY.Text = "" Then
      If Not Len(txtEqYYYY.Text) = 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEQ_YYYY.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEqYYYY.Visible And txtEqYYYY.enabled Then
            txtEqYYYY.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If val(txtEqYYYY.Text) < 1980 Or val(txtEqYYYY.Text) > 2100 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEQ_YYYY.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEqYYYY.Visible And txtEqYYYY.enabled Then
            txtEqYYYY.SetFocus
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

Private Sub LoadMonth()
On Error GoTo ErrHandle
   
   Call LoadComboMonth(cboStartMonth)
   Call LoadComboMonth(cboEndMonth)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadMonth")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Public Function LoadData_Engid(ByRef ENG_ID As String, ByRef Eng_name As String, ByRef sDetail As String, _
                              Optional isIncludeStatus As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadData_Engid = False

   Eng_name = ""

   sID = Trim$(ENG_ID)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT

   'Output Data
   If isIncludeStatus Then
      If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลรหัสเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   Eng_name = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")

   LoadData_Engid = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Engid")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Engid", gErrhandler.LastErrMsg
End Function

Private Function LoadCboCar_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData(1) As String
Dim i As Long

   LoadCboCar_id = False
   cboRegType.Clear
   Erase mCar_id

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, "E1_LstRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT

   ReDim mCar_id(Rowcount - 1, 2) As String
   For i = 0 To Rowcount - 1
      mCar_id(i, 0) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_ID", i)
      mCar_id(i, 1) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_CODE", i)
      mCar_id(i, 2) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_NAME", i)
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_NAME", i)
      Call cboRegType.AddItem(mCar_id(i, 1) & " " & pData(0), i)
   Next i
   LoadCboCar_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboCar_id")
   Err.Raise gErrhandler.LastErrNo, "LoadCboCar_id", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   Dim k As Long
   
   Dim from_date As String
   Dim to_date As String
   Dim from_exp_mm As String
   Dim from_exp_yy As String
   Dim to_exp_mm As String
   Dim to_exp_yy As String
   Dim reg_type_id As String
   Dim EQ_TYPE_CODE As String
   Dim EQ_YYYY As String

   Dim data(CONST_COL_COUNT) As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_DOH_ID As String
   Dim out_DOH_NO As String
   Dim out_LICENSE_NUM As String
   Dim out_OWNER_ORG_ID As String
   Dim out_OWNER_ORG_CODE As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_EQ_TYPE_CODE As String
   Dim out_EQ_TYPE_NAME As String
   Dim out_EQ_MAKE_CODE As String
   Dim out_EQ_MAKE_NAME_EN As String
   Dim out_RENT_ORG_ID As String
   Dim out_RENT_ORG_CODE As String
   Dim out_RENT_ORG_NAME As String
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_DOH_ID As Long
   Dim lng_DOH_NO As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_OWNER_ORG_ID As Long
   Dim lng_OWNER_ORG_CODE As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_EQ_TYPE_CODE As Long
   Dim lng_EQ_TYPE_NAME As Long
   Dim lng_EQ_MAKE_CODE As Long
   Dim lng_EQ_MAKE_NAME_EN As Long
   Dim lng_RENT_ORG_ID As Long
   Dim lng_RENT_ORG_CODE As Long
   Dim lng_RENT_ORG_NAME As Long
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   Call GetIndexOfCboMonth(cboStartMonth, from_exp_mm)
   Call GetIndexOfCboMonth(cboEndMonth, to_exp_mm)

   from_date = from_exp_mm
   to_date = to_exp_mm
   
   reg_type_id = mCar_id(cboRegType.listindex, 0)
   EQ_TYPE_CODE = Trim$(txtEQ_Code.Text)
   EQ_YYYY = Trim$(txtEqYYYY.Text)

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TAX_MONTH_FR", from_date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TAX_MONTH_TO", to_date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_ID", reg_type_id) Then GoTo BEFORE_EXIT
   
   If Not EQ_TYPE_CODE = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Not EQ_YYYY = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_YYYY", EQ_YYYY) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "E1_LstEqRegForIns", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   out_OWNER_ORG_ID = SASDGetValue(gSaSc, rcode, "OWNER_ORG_ID")
   out_OWNER_ORG_CODE = SASDGetValue(gSaSc, rcode, "OWNER_ORG_CODE")
   out_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
   out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   out_EQ_MAKE_CODE = SASDGetValue(gSaSc, rcode, "EQ_MAKE_CODE")
   out_EQ_MAKE_NAME_EN = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME_EN")
   out_RENT_ORG_ID = SASDGetValue(gSaSc, rcode, "RENT_ORG_ID")
   out_RENT_ORG_CODE = SASDGetValue(gSaSc, rcode, "RENT_ORG_CODE")
   out_RENT_ORG_NAME = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME")
   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_DOH_ID = 1
   lng_DOH_NO = 1
   lng_LICENSE_NUM = 1
   lng_OWNER_ORG_ID = 1
   lng_OWNER_ORG_CODE = 1
   lng_OWNER_ORG_NAME = 1
   lng_EQ_TYPE_CODE = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_MAKE_CODE = 1
   lng_EQ_MAKE_NAME_EN = 1
   lng_RENT_ORG_ID = 1
   lng_RENT_ORG_CODE = 1
   lng_RENT_ORG_NAME = 1
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1

   For i = 0 To Rowcount - 1
      data(COL.Check) = "0"
      data(COL.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      data(COL.DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      data(COL.License_Num) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      data(COL.OWNER_ORG_ID) = Trim$(GetParam(out_OWNER_ORG_ID, lng_OWNER_ORG_ID, blnEOF))
      data(COL.OWNER_ORG_CODE) = Trim$(GetParam(out_OWNER_ORG_CODE, lng_OWNER_ORG_CODE, blnEOF))
      data(COL.OWNER_ORG_NAME) = Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))
      data(COL.EQ_TYPE_CODE) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
      data(COL.EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
      data(COL.EQ_MAKE_CODE) = Trim$(GetParam(out_EQ_MAKE_CODE, lng_EQ_MAKE_CODE, blnEOF))
      data(COL.EQ_MAKE_NAME_EN) = Trim$(GetParam(out_EQ_MAKE_NAME_EN, lng_EQ_MAKE_NAME_EN, blnEOF))
      data(COL.RENT_ORG_ID) = Trim$(GetParam(out_RENT_ORG_ID, lng_RENT_ORG_ID, blnEOF))
      data(COL.RENT_ORG_CODE) = Trim$(GetParam(out_RENT_ORG_CODE, lng_RENT_ORG_CODE, blnEOF))
      data(COL.RENT_ORG_NAME) = Trim$(GetParam(out_RENT_ORG_NAME, lng_RENT_ORG_NAME, blnEOF))
      data(COL.EQ_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      data(COL.EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray.Add data
   Next i
   
   mCGridEx.Rebind
   LoadData = True
   cmdSelect.enabled = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT GRID ======================================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯต้นสังกัด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อเครื่องจักรกล", 3, jgexAlignLeft)
   m_TotalWidth = 9

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   
   grdData.Columns(1).Width = 420
   grdData.Columns(2).Width = 2040
   grdData.Columns(3).Width = 1680
   grdData.Columns(4).Width = 1680
   grdData.Columns(5).Width = 1455
   grdData.Columns(6).Width = 3420
   grdData.Columns(7).Width = 1740
   grdData.Columns(8).Width = 3150


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboEndMonth_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboEndMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEndMonth_Click()
On Error GoTo ErrHandle

Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEndMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRegType_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRegType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRegType_Click()
   
   Call ClearGrid

End Sub

Private Sub cboStartMonth_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStartMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStartMonth_Click()
On Error GoTo ErrHandle

Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStartMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set tmpData = New CgrdArray
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadCboCar_id
   Call LoadMonth
   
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

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS178 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_Code_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearGrid
   txtEQ_Name.Text = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_Code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim EQName As String

   If KeyCode = vbKeyReturn Then
      If Not LoadData_Engid(txtEQ_Code.Text, EQName, lblEQ.Caption) Then
         mLock.UnlockUI: If txtEQ_Code.enabled Then txtEQ_Code.SetFocus
         GoTo BEFORE_EXIT
      End If
      txtEQ_Name.Text = EQName
   Else
      txtEQ_Name.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEquipCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   m_Cancel = True
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEQ_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS129
   Set frm = New frmEMSS129

   Load frm
   frm.Show vbModal

   txtEQ_Code.Text = frm.gId
   txtEQ_Name.Text = frm.gDesc

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEQ_Click")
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

   Dim obj As control
   For Each obj In Me
       If TypeOf obj Is SmartTextBox Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj
   
   mskDate.Text = gConstMskDate
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then

         Set tmpData = New CgrdArray

         Call tmpData.init(CONST_COL_COUNT)
         tmpData.Clear

         Dim pData(CONST_COL_COUNT) As String
         Dim flag As Boolean
         flag = False

         Dim i As Long
         For i = 1 To mCArray.ItemCount
            If mCArray.data(i, COL.Check) <> "0" Then
               pData(COL.DOH_ID) = mCArray.data(i, COL.DOH_ID)
               pData(COL.DOH_NO) = mCArray.data(i, COL.DOH_NO)
               pData(COL.License_Num) = mCArray.data(i, COL.License_Num)
               pData(COL.OWNER_ORG_ID) = mCArray.data(i, COL.OWNER_ORG_ID)
               pData(COL.OWNER_ORG_CODE) = mCArray.data(i, COL.OWNER_ORG_CODE)
               pData(COL.OWNER_ORG_NAME) = mCArray.data(i, COL.OWNER_ORG_NAME)
               pData(COL.EQ_TYPE_CODE) = mCArray.data(i, COL.EQ_TYPE_CODE)
               pData(COL.EQ_TYPE_NAME) = mCArray.data(i, COL.EQ_TYPE_NAME)
               pData(COL.EQ_MAKE_CODE) = mCArray.data(i, COL.EQ_MAKE_CODE)
               pData(COL.EQ_MAKE_NAME_EN) = mCArray.data(i, COL.EQ_MAKE_NAME_EN)
               pData(COL.RENT_ORG_ID) = mCArray.data(i, COL.RENT_ORG_ID)
               pData(COL.RENT_ORG_CODE) = mCArray.data(i, COL.RENT_ORG_CODE)
               pData(COL.RENT_ORG_NAME) = mCArray.data(i, COL.RENT_ORG_NAME)
               pData(COL.EQ_STATUS) = mCArray.data(i, COL.EQ_STATUS)
               pData(COL.EQ_STATUS_NAME) = mCArray.data(i, COL.EQ_STATUS_NAME)
            
               tmpData.Add pData
               flag = True
            End If
         Next i
      End If
   End If
   
   
   If flag = False Then
      Call GetResMsg(0, GetMsg(Require_Check_InGrid, "เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If mskDate.Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันสิ้นอายุภาษี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   m_Cancel = False
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= EVENT CHECKBOX ================================

Private Sub chkAll_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim row As Integer
   Dim i As Integer
   Dim j As Integer

   row = grdData.row
   For i = 0 To mCArray.ItemCount
      mCArray(i, 0) = ChkAll.value
   Next i
   mCGridEx.Rebind
   grdData.row = row
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCArray.Clear
   mCGridEx.Rebind
   cmdSelect.enabled = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function

Private Sub txtStartYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtStartYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqYYYY_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqYYYY_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

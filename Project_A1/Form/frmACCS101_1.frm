VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS101_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "รายละเอียดเงินโอนขายบิล [frmACCS101_1]"
   ClientHeight    =   6720
   ClientLeft      =   105
   ClientTop       =   780
   ClientWidth     =   9075
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   18267.97
   ScaleMode       =   0  'User
   ScaleWidth      =   9075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdEditSpacial 
      Caption         =   "EDIT_SPCL"
      Height          =   375
      Left            =   1410
      TabIndex        =   26
      Top             =   6300
      Visible         =   0   'False
      Width           =   1020
   End
   Begin VB.CommandButton cmdEditEX 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   30
      TabIndex        =   12
      Top             =   6300
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   6300
      TabIndex        =   13
      Top             =   6300
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6315
      Left            =   30
      TabIndex        =   16
      Top             =   -60
      Width           =   9015
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3615
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   5040
         Width           =   375
      End
      Begin VB.CheckBox chkReceived 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ได้รับเงินโอน"
         Height          =   345
         Left            =   1320
         TabIndex        =   7
         Top             =   4680
         Width           =   2505
      End
      Begin VB.ComboBox cboSendNo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   6360
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   660
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.ComboBox cboBudgetYear 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1950
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   660
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2985
         Left            =   90
         TabIndex        =   4
         Top             =   1110
         Width           =   8820
         _ExtentX        =   15558
         _ExtentY        =   5265
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStyle(1)  =   "frmACCS101_1.frx":0000
         FormatStyle(2)  =   "frmACCS101_1.frx":015C
         FormatStyle(3)  =   "frmACCS101_1.frx":020C
         FormatStyle(4)  =   "frmACCS101_1.frx":02C0
         FormatStyle(5)  =   "frmACCS101_1.frx":0398
         FormatStyle(6)  =   "frmACCS101_1.frx":0450
         FormatStyle(7)  =   "frmACCS101_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS101_1.frx":0550
      End
      Begin EMS.SmartTextBox txtStage 
         Height          =   315
         Left            =   1320
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   4350
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtTotalAmt 
         Height          =   315
         Left            =   6225
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   4155
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         Alignment       =   1
         NoChange        =   -1  'True
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2715
         TabIndex        =   1
         Top             =   285
         Width           =   4680
         _ExtentX        =   8255
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   2430
         TabIndex        =   8
         Top             =   5040
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReceiveDocNo 
         Height          =   315
         Left            =   6270
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   5040
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   795
         Left            =   1320
         TabIndex        =   11
         Top             =   5400
         Width           =   7605
         _ExtentX        =   13414
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MultiLine       =   -1  'True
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
      Begin EMS.SmartTextBox mskOrgCode 
         Height          =   315
         Left            =   1950
         TabIndex        =   0
         Top             =   285
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrgCodeHide 
         Height          =   315
         Left            =   1950
         TabIndex        =   25
         Top             =   300
         Visible         =   0   'False
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   75
         TabIndex        =   24
         Top             =   5445
         Width           =   1155
      End
      Begin VB.Label lblReceiveDocNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS "
         Enabled         =   0   'False
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   3870
         TabIndex        =   23
         Top             =   5070
         Width           =   2355
      End
      Begin VB.Label lblReceiveDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่รับเงินโอนตามระบบ GFMIS"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   105
         TabIndex        =   22
         Top             =   5085
         Width           =   2265
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1095
         TabIndex        =   21
         Top             =   330
         Width           =   720
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5430
         TabIndex        =   20
         Top             =   4170
         Width           =   735
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ "
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   495
         TabIndex        =   19
         Top             =   4395
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดที่ "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5160
         TabIndex        =   18
         Top             =   690
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   840
         TabIndex        =   17
         Top             =   690
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7710
      TabIndex        =   15
      Top             =   6300
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   7710
      TabIndex        =   14
      Top             =   6300
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS101_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS101_1"
Private Const SCREEN_ID = "ACCS101_1"
Private Const TITLE_NAME = "รายละเอียดเงินโอนขายบิล"

Private Const TEXT_STAGE_D = "ร่าง"
Private Const TEXT_STAGE_S = "รอรับเงินโอนขายบิล"
Private Const TEXT_STAGE_S_Y = "รับเงินแล้ว"

Private Const FLAG_STAGE_S = "S"
Private Const FLAG_STAGE_D = "D"

Private Enum GRDCOL
   C_BRANCH_EXP_ID
   C_EXP_ID
   C_EXP_NAME
   C_EXP_AMT
   C_COUNT
End Enum

Private mBranchBudget_D_ID As String
Private mOrgFullCode As String
Private mOldSendDate As String
Private mReceiveFlag As String
Private mSendDate As String

Private mJounrnalID As String

Private MainMode As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg

Private mCAccJournal As clsAccJournal

Public Property Let P_BRANCH_BUDGET_D_ID(sBranchBudget_D_ID As String)
   mBranchBudget_D_ID = sBranchBudget_D_ID
End Property

Public Property Let P_ORG_FULL_CODE(sOrgFullcode As String)
   mOrgFullCode = sOrgFullcode
End Property

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BBD_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXP_ID", 1, jgexAlignLeft, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
   
   m_TotalWidth = 18
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GRDCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim i As Long
Dim sServiceName As String
Dim tmpStage As String
Dim RxDate As String

Dim cls As clsPipeData

   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A1_GetBranchBudgetD"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_D_ID", mBranchBudget_D_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mskOrgCode.text = Format_OrgAddress(SASDGetValue(gSaSc, rcode, "ORG_FULLCODE"))
   txtOrgName.text = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   cboBudgetYear.text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   txtTotalAmt.text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_AMT"))

   mReceiveFlag = SASDGetValue(gSaSc, rcode, "RECEIVE_FLAG")
   chkReceived.value = IIf(mReceiveFlag = "Y", 1, 0)
   
   tmpStage = SASDGetValue(gSaSc, rcode, "STAGE")
   Select Case tmpStage
      Case FLAG_STAGE_D
         txtStage.text = TEXT_STAGE_D
      Case FLAG_STAGE_S
         If mReceiveFlag = "Y" Then
            txtStage.text = TEXT_STAGE_S_Y
         Else
            txtStage.text = TEXT_STAGE_S
         End If
   End Select
   
   mSendDate = ThaiDate(SASDGetValue(gSaSc, rcode, "SEND_DOC_DATE"))
   
   RxDate = SASDGetValue(gSaSc, rcode, "RECEIVE_DATE")
   mskDate.text = IIf(RxDate <> "", ThaiDate(RxDate), gConstMskDate)
   txtReceiveDocNo.text = SASDGetValue(gSaSc, rcode, "RECEIVE_DOC_NO")
   
   txtRemark.text = SASDGetValue(gSaSc, rcode, "REMARK")
   RowCount = Val(SASDGetValue(gSaSc, rcode, "DROW_CNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, GRDCOL.C_COUNT, rcode)
   
   Call cls.SetValue(GRDCOL.C_BRANCH_EXP_ID, "BRANCH_EXP_ID")
   Call cls.SetValue(GRDCOL.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(GRDCOL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(GRDCOL.C_EXP_AMT, "EXP_AMT")
   
   ReDim pData(GRDCOL.C_COUNT - 1) As String
   
   For i = 0 To RowCount - 1
      pData(GRDCOL.C_BRANCH_EXP_ID) = cls.GetValue(GRDCOL.C_BRANCH_EXP_ID)
      pData(GRDCOL.C_EXP_ID) = cls.GetValue(GRDCOL.C_EXP_ID)
      pData(GRDCOL.C_EXP_NAME) = cls.GetValue(GRDCOL.C_EXP_NAME)
      pData(GRDCOL.C_EXP_AMT) = Format_Number(cls.GetValue(GRDCOL.C_EXP_AMT))
      
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function UpdateTO_DB() As Boolean
On Error GoTo ErrHandle
Dim sServiceName As String
Dim pSASD As Long
Dim rcode As Long

Dim cls As clsPipeData
   
UpdateTO_DB = False
   
   sServiceName = "A1_UpdBranchBudgetDStage"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_D_ID", mBranchBudget_D_ID) Then GoTo BEFORE_EXIT

   If chkReceived.value Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_RECEIVE_FLAG", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_RECEIVE_FLAG", "N") Then GoTo BEFORE_EXIT
   End If
  
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", DateDMY2YMD(mskDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DOC_NO", txtReceiveDocNo.text) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
  
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   UpdateTO_DB = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateTO_DB")
   Err.Raise gErrhandler.LastErrNo, "UpdateTO_DB", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If chkReceived.value Then
      If Not AccValidate_Date(mskDate.text, lblReceiveDate.Caption, True, True) Then
         mLock.UnlockUI
         If mskDate.Visible = True And mskDate.Enabled = True Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskDate.text, mSendDate, lblReceiveDate.Caption, "วันที่โอนเงิน", DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskDate.Visible = True And mskDate.Enabled = True Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Lengh(txtReceiveDocNo.text, lblReceiveDocNo.Caption, 10, 10, True) Then
         mLock.UnlockUI
         If txtReceiveDocNo.Visible And txtReceiveDocNo.Enabled Then
            txtReceiveDocNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
   
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         grdData.Enabled = False
         chkReceived.Enabled = False
         cmdCalen.Enabled = False
         
         lblReceiveDate.Enabled = False
         lblReceiveDocNo.Enabled = False
         cmdCalen.Enabled = False
         mskDate.Enabled = False
         txtReceiveDocNo.Enabled = False
         
         txtRemark.Enabled = False
         
         cmdEditEX.Enabled = False
      Case Ready
         grdData.Enabled = True
         chkReceived.Enabled = False
         cmdCalen.Enabled = False
         
         lblReceiveDate.Enabled = False
         lblReceiveDocNo.Enabled = False
         cmdCalen.Enabled = False
         mskDate.Enabled = False
         txtReceiveDocNo.Enabled = False
         
         txtRemark.Enabled = False
         cmdEditEX.Enabled = cBoolTag(cmdEditEX.tag)
         
      Case Edit
         grdData.Enabled = True
         chkReceived.Enabled = True
         cmdCalen.Enabled = False
         
         txtRemark.Enabled = True
         
         cmdEditEX.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(mskOrgCodeHide, TabIndex)
   Call SetSmartTextBoxProperty(mskOrgCode, TabIndex, True)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetCtrlProperty(cboSendNo, TabIndex)
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetSmartTextBoxProperty(txtTotalAmt, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtStage, TabIndex, True)
   
   Call SetCtrlProperty(chkReceived, TabIndex)
   Call SetCtrlProperty(mskDate, TabIndex)
   Call SetCtrlProperty(cmdCalen, TabIndex)
   Call SetSmartTextBoxProperty(txtReceiveDocNo, TabIndex, , eNumberOnly, 10, Align_Left)
   Call SetSmartTextBoxProperty(txtRemark, TabIndex, , , gMaxLengthRemark250)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlTabIndex")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlTabIndex", gErrhandler.LastErrMsg
End Sub


'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkReceived_Click()
On Error GoTo ErrHandle

   Select Case chkReceived.value
      Case 0
         cmdCalen.Enabled = False
         mskDate.Enabled = False
         txtReceiveDocNo.Enabled = False
         
         lblReceiveDate.Enabled = False
         lblReceiveDocNo.Enabled = False
      Case 1
         If Not mReceiveFlag = "Y" Then
            cmdCalen.Enabled = True
            mskDate.Enabled = True
            txtReceiveDocNo.Enabled = True
            
            lblReceiveDate.Enabled = True
            lblReceiveDocNo.Enabled = True
         End If
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkReceived_Click")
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

   If MainMode = Initial Then
   ElseIf MainMode = Edit Then
      If Not LoadData Then GoTo BEFORE_EXIT
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditEX_Click()
On Error GoTo ErrHandle

   MainMode = Edit
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

Private Function LookUpAccJournal(ByRef sJournalDesc As String, Optional DeleteJournal As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sOrgID As String
Dim sBudgetYear As String
Dim sTotalAmt As String
Dim sReceiveDate As String
Dim sEfType As String

Set mCAccJournal = New clsAccJournal
LookUpAccJournal = False

   sBudgetYear = cboBudgetYear.text
   sOrgID = gUser.ORG_ID
   sTotalAmt = UnFormat_Number(txtTotalAmt.text)
   sReceiveDate = DateDMY2YMD(mskDate.text)
   sJournalDesc = "รับเงินโอนขายบิล" & _
                  " วันที่รับเงินโอนตามระบบ GFMIS " & mskDate.text & _
                  " ปีงบประมาณ" & cboBudgetYear.text & _
                  " จำนวน " & Format_Number(sTotalAmt) & " บาท"
   sEfType = "EF18"
   
   Call mCAccJournal.Initialize
   Call mCAccJournal.AddHeader(sBudgetYear, sOrgID, sReceiveDate, sJournalDesc, sEfType, mJounrnalID)
   
   Call mCAccJournal.AddJrDetail("D", sTotalAmt, "", "M295", "", "")
   Call mCAccJournal.AddJrDetail("C", sTotalAmt, "", "M160", "", "")

   If Not DeleteJournal Then
      If Not mCAccJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   End If

LookUpAccJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function UpdateBranchBudgetDStage(sToReceiveFlag As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
UpdateBranchBudgetDStage = False

   sServiceName = "A1_UpdBranchBudgetDStage"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_D_ID", mBranchBudget_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_RECEIVE_FLAG", sToReceiveFlag) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT

   If Not ChkSameCondition(chkReceived.value, 1, 0, mReceiveFlag, "Y", "N") Then
      If Not mCAccJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", DateDMY2YMD(mskDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DOC_NO", Trim$(txtReceiveDocNo.text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

UpdateBranchBudgetDStage = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateBranchBudgetDStage")
   Err.Raise gErrhandler.LastErrNo, "UpdateBranchBudgetDStage", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String
Dim DeleteJournal As Boolean
Dim bSameCondition As Boolean
   
   If mReceiveFlag = "Y" And (chkReceived.value = 0) Then
      DeleteJournal = True
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If Not ChkSameCondition(chkReceived.value, 1, 0, mReceiveFlag, "Y", "N") Then
      If Not LookUpAccJournal(sJournalDesc, DeleteJournal) Then GoTo BEFORE_EXIT
   End If
   
   If chkReceived.value Then
      If Not UpdateBranchBudgetDStage("Y") Then GoTo BEFORE_EXIT
   Else
      If Not UpdateBranchBudgetDStage("N") Then GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveStage_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
   
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg
   Set mCAccJournal = New clsAccJournal
      
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   cmdEditEX.tag = SERVICE_CODE_EDIT
   cmdEditSpacial.tag = "EDIT_SPCL"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   MainMode = Initial
   
   mskOrgCodeHide.text = mOrgFullCode
   If Not GetOrg_Acc(mCOrg, mskOrgCodeHide, ALL_ORG) Then GoTo BEFORE_EXIT
   mskOrgCode.text = mskOrgCodeHide.text
   
   ' คดีพลิก 555
   If gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "N" And Not cBoolTag(cmdEditSpacial.tag) Then
      cmdEditEX.tag = "0"
   End If
   
   If mCOrg.ORG_CENTER = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
     
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS101_1 = Nothing
   Set mCAccJournal = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

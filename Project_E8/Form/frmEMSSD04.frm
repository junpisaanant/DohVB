VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD04 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ล้าง"
   ClientHeight    =   7620
   ClientLeft      =   -210
   ClientTop       =   1350
   ClientWidth     =   11955
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7620
   ScaleWidth      =   11955
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   15
      Top             =   6585
      Width           =   11445
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   11
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdRecApprove 
         Caption         =   "บันทึกอนุมัติ"
         Height          =   375
         Left            =   135
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   13
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdApproveWait 
         Caption         =   "รออนุมัติ"
         Height          =   375
         Left            =   1560
         TabIndex        =   9
         Top             =   45
         Width           =   1470
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   12
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   915
         Left            =   120
         TabIndex        =   16
         Top             =   135
         Width           =   11265
         Begin VB.Frame fraSearch 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame4"
            Height          =   375
            Left            =   2790
            TabIndex        =   17
            Top             =   300
            Width           =   4080
            Begin VB.CommandButton cmdSearchJN5 
               Caption         =   "..."
               Height          =   345
               Left            =   3600
               TabIndex        =   1
               Top             =   30
               Width           =   375
            End
            Begin EMS.SmartTextBox txtDocNo 
               Height          =   315
               Left            =   1830
               TabIndex        =   0
               Top             =   60
               Width           =   1740
               _ExtentX        =   3069
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   40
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
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "อ้างถึงเลขที่บันทึก จน.5  "
               ForeColor       =   &H000000FF&
               Height          =   330
               Index           =   0
               Left            =   0
               TabIndex        =   18
               Top             =   120
               Width           =   1860
            End
         End
         Begin VB.CommandButton cmdLoadData 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   7230
            TabIndex        =   2
            Top             =   315
            Width           =   1335
         End
         Begin VB.CommandButton cmdChangeCond 
            Caption         =   "เปลี่ยนเงื่อนไข"
            Height          =   375
            Left            =   7230
            TabIndex        =   3
            Top             =   315
            Width           =   1335
         End
      End
      Begin VB.Frame fraMaster 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   0  'None
         Height          =   5505
         Left            =   135
         TabIndex        =   14
         Top             =   990
         Width           =   11310
         Begin VB.CheckBox chkSelectAll 
            Height          =   225
            Left            =   150
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   240
            Width           =   225
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   10740
            Picture         =   "frmEMSSD04.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   165
            Width           =   375
         End
         Begin GridEX20.GridEX grdData 
            Height          =   4830
            Left            =   135
            TabIndex        =   7
            Top             =   540
            Width           =   10995
            _ExtentX        =   19394
            _ExtentY        =   8520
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
            FormatStyle(1)  =   "frmEMSSD04.frx":0700
            FormatStyle(2)  =   "frmEMSSD04.frx":085C
            FormatStyle(3)  =   "frmEMSSD04.frx":090C
            FormatStyle(4)  =   "frmEMSSD04.frx":09C0
            FormatStyle(5)  =   "frmEMSSD04.frx":0A98
            FormatStyle(6)  =   "frmEMSSD04.frx":0B50
            ImageCount      =   0
            PrinterProperties=   "frmEMSSD04.frx":0C30
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   285
            Left            =   9525
            TabIndex        =   5
            Top             =   180
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblStatus 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   2940
            TabIndex        =   21
            Top             =   180
            Width           =   3480
         End
         Begin VB.Label lblSelect 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลือกทั้งหมด"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   390
            TabIndex        =   20
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   8715
            TabIndex        =   19
            Top             =   225
            Width           =   780
         End
      End
   End
End
Attribute VB_Name = "frmEMSSD04"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD04"
Private Const SCREEN_ID = "EMSSD04"
Private Const TITLE_NAME = "บันทึกอนุมัติ"

Private Const CONST_APPROVED As String = "Y"
Private Const CONST_APPROVE_WAIT As String = "N"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Enum GCOL
   ' ------ Grid Columns
   C_CHECKBOX = 0
   C_FLAG_APPROVE_DISP ' For Display

   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   C_OFF_EQ_NO
   
   C_QUANTITY ' For Display
   C_UNIT_SHORT_NAME
   
   ' ----- For Display
   C_UNIT_PRICE
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   
   C_FLAG_DISPOSAL
   
   C_OPINION_REMARK
   
   C_APP_CREATE_USER
   C_APP_CREATE_DATETIME
   
   ' ---- Hidden Data
   C_JN5_D_ID
   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE
   
   C_FLAG_APPROVE_D
   
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   
   C_OFF_EQ_ID
   C_OFF_EQ_MODEL
   
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_SERIAL_NO
   
   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME
   
   C_UNIT_CODE
   C_UNIT_ID

   C_COUNT
End Enum

Public Event UnloadForm()

Private iMode As Enum_ScrMode
Private mFlagApprove As String
Private mBudgetYear As String

Private mJN5_ID As String
Private mJN5_DocNo As String
Private mJN5_DocDate As String

Private mObjectCode As String
Private mProductType As String

Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

Public Property Let ProductType(pValue As String)
   mProductType = pValue
End Property

' ------------------------------------------
' SERVICE CALLER
' ------------------------------------------
Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim i As Long
   
   Dim pData() As String
   Dim cls As clsPipeData
   
   Dim sAppCreateUser As String
   Dim sAppCreateDatetime As String
   
   Dim mServiceName As String
   
   LoadData = False
   
   mCArray.Clear
   
   mServiceName = "E13_GetApprove"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   
   If mJN5_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   ElseIf mJN5_DocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5_DocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> mJN5_ID && mJN5_DocNo are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   '--- SV Master Output
   mJN5_ID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   mJN5_DocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mJN5_DocDate = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
   mBudgetYear = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mFlagApprove = SASDGetValue(gSaSc, lngSout, "FLAG_APPROVE")
   
   txtDocNo.Text = mJN5_DocNo
   MskDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "APPROVE_DATE"), True, True)
   
   sAppCreateUser = SASDGetValue(gSaSc, lngSout, "APP_CREATE_USER")
   sAppCreateDatetime = ThaiDate(SASDGetValue(gSaSc, lngSout, "APP_CREATE_DATETIME"))
   
   '--- SV Detail Ouput
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
   
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
      
      Select Case mProductType
         Case PRODUCT_TYPE_OFFICE
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
            Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
            Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
            Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
            Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
            Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
            
         Case PRODUCT_TYPE_SURVEY
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "SURVEY_TYPE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_SURVEY_ID")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_SURVEY_CODE")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_SURVEY_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_ID, "SURVEY_ID")
            Call .SetValue(GCOL.C_OFF_EQ_NO, "SURVEY_NO")
            Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "PROPERTY_DESC")
            Call .SetValue(GCOL.C_OFF_EQ_MODEL, "MODEL_DESC")
            Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "SERIAL_NO")
            Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "MAKE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "MAKE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "MAKE_NAME")
      End Select
      
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_FLAG_DISPOSAL, "FLAG_DISPOSAL")
      Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(GCOL.C_OPINION_REMARK, "OPINION_REMARK")
      Call .SetValue(GCOL.C_FLAG_APPROVE_D, "FLAG_APPROVE_D")
      
      For i = 1 To lngRowCount
      
         pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
         pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         pData(GCOL.C_UNIT_PRICE) = Format_Number(.GetValue(GCOL.C_UNIT_PRICE))
         pData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(.GetValue(GCOL.C_LAST_SALES_PRICE))
         pData(GCOL.C_CURRENT_PRICE) = Format_Number(.GetValue(GCOL.C_CURRENT_PRICE))
         pData(GCOL.C_OPINION_REMARK) = .GetValue(GCOL.C_OPINION_REMARK)
         
         pData(GCOL.C_FLAG_DISPOSAL) = .GetValue(GCOL.C_FLAG_DISPOSAL)
         If pData(GCOL.C_FLAG_DISPOSAL) = FLAG_Y Then
            pData(GCOL.C_FLAG_DISPOSAL) = gConstFLAG_OFFICER_DISPOSAL_Y
         Else
            pData(GCOL.C_FLAG_DISPOSAL) = gConstFLAG_OFFICER_DISPOSAL_N
         End If
         
         pData(GCOL.C_FLAG_APPROVE_D) = .GetValue(GCOL.C_FLAG_APPROVE_D)
         If pData(GCOL.C_FLAG_APPROVE_D) = CONST_APPROVED Then
            pData(GCOL.C_CHECKBOX) = CHECK_TRUE
            pData(GCOL.C_FLAG_APPROVE_DISP) = gConstFLAG_APPROVE_Y
         ElseIf pData(GCOL.C_FLAG_APPROVE_D) = CONST_APPROVE_WAIT _
             Or pData(GCOL.C_FLAG_APPROVE_D) = "" Then
            pData(GCOL.C_CHECKBOX) = CHECK_FALSE
            pData(GCOL.C_FLAG_APPROVE_DISP) = gConstFLAG_APPROVE_N
         End If
         
         pData(GCOL.C_APP_CREATE_USER) = sAppCreateUser
         pData(GCOL.C_APP_CREATE_DATETIME) = sAppCreateDatetime
         
         mCArray.Add pData
      Next i
   End With
   
   Call SetApproveCaption
   Call mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddCommonVars(gSaSc As SASc_5, lngSin As Long) As Boolean
On Error GoTo ErrHandle
Dim sDate As String
Dim sData As String
Dim strRecCount As String

   sDate = DateDMY2YMD(MskDate.Text)
   strRecCount = CStr(mCArray.ItemCount)

   AddCommonVars = False

   '--- Master Part
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_DATE", sDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   '--- Detail Part
   If Not SASDAddVarPipe(gSaSc, lngSin, "JN5_D_ID", mCArray, GCOL.C_JN5_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "FLAG_APPROVE_D", mCArray, GCOL.C_FLAG_APPROVE_D) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", strRecCount) Then GoTo BEFORE_EXIT
   
   AddCommonVars = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonVars")
   Err.Raise gErrhandler.LastErrNo, "AddCommonVars", gErrhandler.LastErrMsg
End Function

Private Function ApproveData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   Dim in_ApproveDate As String
   
   ApproveData = False
   
   mServiceName = "E13_UpdApprove"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "A") Then GoTo BEFORE_EXIT
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   ApproveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveData")
   Err.Raise gErrhandler.LastErrNo, "ApproveData", gErrhandler.LastErrMsg
End Function

Private Function CancelApproveData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   CancelApproveData = False
   
   sServiceName = "E13_UpdApprove"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "W") Then GoTo BEFORE_EXIT
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   CancelApproveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelApproveData")
   Err.Raise gErrhandler.LastErrNo, "CancelApproveData", gErrhandler.LastErrMsg
End Function

' ------------------------------------------
' END OF SERVICE CALLER
' ------------------------------------------

Private Sub GrdData_Checkbox_Clicked()
   On Error GoTo ErrHandle
   Dim i As Long
   Dim iRow As Long
   Dim lSum As Long
   
   iRow = grdData.RowIndex(grdData.Row)
   
   If val(grdData.value(GCOL.C_CHECKBOX + 1)) <> 0 Then
      mCArray(iRow, GCOL.C_CHECKBOX) = CHECK_TRUE
      mCArray(iRow, GCOL.C_FLAG_APPROVE_DISP) = gConstFLAG_APPROVE_Y
      mCArray(iRow, GCOL.C_FLAG_APPROVE_D) = FLAG_Y
      
      grdData.value(GCOL.C_FLAG_APPROVE_DISP + 1) = gConstFLAG_APPROVE_Y
   Else
      mCArray(iRow, GCOL.C_CHECKBOX) = CHECK_FALSE
      mCArray(iRow, GCOL.C_FLAG_APPROVE_DISP) = gConstFLAG_APPROVE_N
      mCArray(iRow, GCOL.C_FLAG_APPROVE_D) = FLAG_N
      
      grdData.value(GCOL.C_FLAG_APPROVE_DISP + 1) = gConstFLAG_APPROVE_N
   End If
   
   chkSelectAll.value = IIf(IsSelectedAll, vbChecked, vbUnchecked)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GrdData_Checkbox_Clicked")
   Err.Raise gErrhandler.LastErrNo, "GrdData_Checkbox_Clicked", gErrhandler.LastErrMsg
End Sub

Private Function IsSelectedAll() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim lngCount As Long
Dim pipe As String
Dim COL As Variant

   IsSelectedAll = False
   
   lngCount = 0
   For Each COL In mCArray.ColumnData(GCOL.C_CHECKBOX)
      If COL = CStr(CHECK_TRUE) Then
         lngCount = lngCount + 1
      End If
   Next COL
   
   IsSelectedAll = IIf(lngCount = mCArray.ItemCount, True, False)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsSelectedAll")
   Err.Raise gErrhandler.LastErrNo, "IsSelectedAll", gErrhandler.LastErrMsg
End Function

Private Sub DoSelectAll(ByVal mCase As Integer)
   On Error GoTo ErrHandle
   Dim i As Long
   
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, GCOL.C_CHECKBOX) = mCase
      If mCase <> CHECK_FALSE Then
         mCArray(i, GCOL.C_FLAG_APPROVE_D) = FLAG_Y
         mCArray(i, GCOL.C_FLAG_APPROVE_DISP) = gConstFLAG_APPROVE_Y
      Else
         mCArray(i, GCOL.C_FLAG_APPROVE_D) = FLAG_N
         mCArray(i, GCOL.C_FLAG_APPROVE_DISP) = gConstFLAG_APPROVE_N
      End If
   Next
  
   mCGridEx.Rebind
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoSelectAll")
   Err.Raise gErrhandler.LastErrNo, "DoSelectAll", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(bClearID As Boolean, Optional bClearDocNo As Boolean = False)
On Error GoTo ErrHandle

   If bClearID Then
      mJN5_ID = ""
      mJN5_DocDate = ""
   End If
   
   If bClearDocNo Then
      txtDocNo.Text = ""
   End If
   
   mJN5_DocNo = ""
   
   MskDate.Text = gConstMskDate
   chkSelectAll.value = vbUnchecked
   
   lblStatus.Caption = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = mObjectCode
   
   cmdLoadData.tag = gE8_CMD_SERACH  ' ค้นหา
   cmdRecApprove.tag = gE8_CMD_APPROVE   ' อนุมัติ
   cmdApproveWait.tag = gE8_CMD_WAIT_APPROVE ' รออนุมัติ
   cmdSearchJN5.tag = gE8_CMD_SERACH ' ค้นหา
   
   Call SetTagPermission(Me, mObjectCode, True)
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub InitialGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter) ' C_CHECKBOX
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ/ไม่อนุมัติ", 2, jgexAlignCenter) 'C_FLAG_APPROVE_DISP
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignLeft) 'C_OFF_EQ_MAKE_NAME
   If mProductType = PRODUCT_TYPE_OFFICE Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำนักงาน", 4, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำรวจ", 4, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   End If

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignLeft) 'C_OFF_EQ_NO
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'C_QUAITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 2, jgexAlignLeft) 'C_QUAITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อหรือได้มา", 2, jgexAlignRight) 'C_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight) 'C_CURRENT_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight) 'C_LAST_SALES_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ควรจำหน่าย/ระงับ", 3, jgexAlignCenter) 'C_FLAG_DISPOSAL_D
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็น", 4, jgexAlignLeft) 'C_REMARK
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 2, jgexAlignLeft) 'C_APP_CREATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 3, jgexAlignCenter) 'APP_CREATE_DATETIME

   m_TotalWidth = 16

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AllowColEdit(GCOL.C_CHECKBOX) = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetGridEdit(bEditable As Boolean)
On Error GoTo ErrHandle

   mCGridEx.Prompt_Clear

   If bEditable Then
      grdData.AllowEdit = True
      Call mCGridEx.Prompt_Add(GCOL.C_CHECKBOX + 1)
   Else
      grdData.AllowEdit = False
   End If
   
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetGridEdit")
   Err.Raise gErrhandler.LastErrNo, "SetGridEdit", gErrhandler.LastErrMsg
End Sub

Private Function SetLocalMode(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle

   Select Case enScrMode
      Case Enum_ScrMode.Initial
         txtDocNo.Locked = False
         cmdSearchJN5.enabled = cBoolTag(cmdSearchJN5.tag)
         
         cmdLoadData.Visible = True: cmdLoadData.enabled = cBoolTag(cmdLoadData.tag)
         cmdChangeCond.Visible = False
         
         grdData.enabled = False
         Call SetGridEdit(False)
         
         MskDate.enabled = False
         cmdCalen.enabled = False
         
         chkSelectAll.enabled = False
         
         '---- Main Button
         cmdRecApprove.Visible = False
         cmdApproveWait.Visible = False
      
      Case Enum_ScrMode.Ready
         txtDocNo.Locked = True
         cmdSearchJN5.enabled = False
         
         cmdLoadData.Visible = False
         cmdChangeCond.Visible = True: cmdChangeCond.enabled = True
         
         grdData.enabled = True
         Call SetGridEdit(False)
         
         MskDate.enabled = False
         cmdCalen.enabled = False
         
         chkSelectAll.enabled = False
         
         If mFlagApprove = CONST_APPROVED Then
            cmdRecApprove.Visible = True: cmdRecApprove.enabled = False
            cmdApproveWait.Visible = True: cmdApproveWait.enabled = cBoolTag(cmdApproveWait.tag)
         ElseIf (mFlagApprove = CONST_APPROVE_WAIT) Or (mFlagApprove = "") Then
            cmdRecApprove.Visible = True: cmdRecApprove.enabled = cBoolTag(cmdRecApprove.tag)
            cmdApproveWait.Visible = True: cmdApproveWait.enabled = False
         End If
         
      Case Enum_ScrMode.Edit
         txtDocNo.Locked = True
         cmdSearchJN5.enabled = False
      
         grdData.enabled = True
         Call SetGridEdit(True)
         
         MskDate.enabled = True
         cmdCalen.enabled = True
         
         chkSelectAll.enabled = True
         
         '---- Main Button
         cmdRecApprove.Visible = True: cmdRecApprove.enabled = False
         cmdApproveWait.Visible = False
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpJN5()
   On Error GoTo ErrHandle

   Dim frmSearch As frmEMSSD01s
   Set frmSearch = New frmEMSSD01s
   
   frmSearch.gSearchOption = "B" 'จัดทำ จน.6 แล้ว
   frmSearch.PRODUCT_TYPE = mProductType
   
   Call frmSearch.show(vbModal)
   If Not frmSearch.gDialogResult = vbOK Then GoTo BEFORE_EXIT
   
   mJN5_ID = frmSearch.JN5_ID
   mJN5_DocNo = frmSearch.DOC_NO
   txtDocNo.Text = frmSearch.DOC_NO
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupJN5")
   Err.Raise gErrhandler.LastErrNo, "ShowPopupJN5", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
   On Error GoTo ErrHandle
   
   Validate_Data = False
   
   If Not Validate_Date(MskDate.Text, True, , "วันที่อนุมัติ", , True) Then
      mLock.UnlockUI
      If MskDate.enabled Then MskDate.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Not Validate_Date_InBudgetYear(MskDate, mBudgetYear) Then
      mLock.UnlockUI
      If MskDate.enabled Then MskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   'Infomation :: Input of DateCompare is Thaidate()
   If DateCompare(MskDate.Text, ThaiDate(mJN5_DocDate)) > 0 Then
      Call GetResMsg(0, "วันที่อนุมัติต้องไม่น้อยกว่าวันที่ทำ จน.5 (" & ThaiDate(mJN5_DocDate) & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate.Visible And MskDate.enabled Then
         MskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_DocNo() As Boolean
   On Error GoTo ErrHandle
   
   Validate_DocNo = False

   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Sub chkSelectAll_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkSelectAll.value Then
      Call DoSelectAll(CHECK_TRUE)
   Else
      Call DoSelectAll(CHECK_FALSE)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetApproveCaption()
   On Error GoTo ErrHandle

   If mFlagApprove = CONST_APPROVED Then
      lblStatus.Caption = " ***** สถานะ อนุมัติแล้ว *****"
   Else
      lblStatus.Caption = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetApproveCaption")
   Err.Raise gErrhandler.LastErrNo, "SetApproveCaption", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChangeCond_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearScreen(True, True)
   Call ClearGrid
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChangeCond_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim pScreenNO As String
   
   If mProductType = PRODUCT_TYPE_OFFICE Then
        pScreenNO = SCREEN_ID
   Else
        pScreenNO = "EMSSD18"
   End If
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = pScreenNO
    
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
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   Call InitialGrid
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   fraMaster.BackColor = COLOR_TAB_PANEL
   lblSelect.BackColor = COLOR_TAB_PANEL
   chkSelectAll.BackColor = COLOR_TAB_PANEL
   
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   
   mLock.UnlockUI
   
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

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSSD04 Is Nothing Then Set frmEMSSD04 = Nothing
   
   RaiseEvent UnloadForm
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub cmdRecApprove_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call DoSelectAll(CHECK_FALSE)
   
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

Private Sub cmdCalen_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(MskDate)
   mLock.UnlockUI
   If MskDate.Visible And MskDate.enabled Then
      MskDate.SetFocus
   End If
   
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

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearScreen(False)
   Call ClearGrid
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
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

Private Sub cmdApproveWait_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sDocNo As String
   
   If MsgBox("ต้องการรออนุมัติใหม่ หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
      
   sDocNo = Trim$(txtDocNo.Text)
   
   If Not CancelApproveData Then GoTo BEFORE_EXIT

   Call ClearScreen(False)
   Call ClearGrid
   
   If Not LoadData() Then
      iMode = Initial
   End If
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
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

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_Data Then GoTo BEFORE_EXIT
   If Not ApproveData() Then GoTo BEFORE_EXIT
   
   Call ClearScreen(False)
   Call ClearGrid
   
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If
   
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

Private Sub cmdSearchJN5_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpJN5

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLoadData_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearScreen(True)
   
   mJN5_DocNo = Trim$(txtDocNo.Text)
   
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If
   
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

Private Sub grdData_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)

   Call GrdData_Checkbox_Clicked
   
   Call mCGridEx.RefreshRowIndex(iRow)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearScreen(True)
   Call ClearGrid

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearchJN5.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT

   mJN5_DocNo = Trim$(txtDocNo.Text)

   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



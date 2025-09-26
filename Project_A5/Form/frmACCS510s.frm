VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS510s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารายการการลงบัญชี [ACCS510s]"
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11175
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   11175
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5775
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   11145
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2595
         Left            =   90
         TabIndex        =   23
         Top             =   60
         Width           =   10920
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6345
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8700
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   330
            Left            =   2490
            TabIndex        =   1
            Top             =   255
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9465
            TabIndex        =   18
            Top             =   720
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9465
            TabIndex        =   17
            Top             =   240
            Width           =   1215
         End
         Begin VB.CommandButton cmdAccount 
            Caption         =   "..."
            Height          =   330
            Left            =   3180
            TabIndex        =   14
            Top             =   1710
            Width           =   375
         End
         Begin VB.ComboBox cboInvoiceType 
            Height          =   315
            Left            =   5205
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   990
            Width           =   900
         End
         Begin EMS.SmartTextBox txtAmountTo 
            Height          =   315
            Left            =   5220
            TabIndex        =   12
            Top             =   1350
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   1770
            TabIndex        =   11
            Top             =   1350
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2910
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   270
            Width           =   3405
            _ExtentX        =   6006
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   5205
            TabIndex        =   5
            Top             =   630
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7560
            TabIndex        =   7
            Top             =   630
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAccountName 
            Height          =   315
            Left            =   3585
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1725
            Width           =   5475
            _ExtentX        =   9657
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
         Begin EMS.SmartTextBox txtAccountCode 
            Height          =   315
            Left            =   1770
            TabIndex        =   13
            Top             =   1725
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtDetail 
            Height          =   315
            Left            =   1770
            TabIndex        =   16
            Top             =   2100
            Width           =   7290
            _ExtentX        =   12859
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   7560
            TabIndex        =   3
            Top             =   270
            Width           =   720
            _ExtentX        =   1270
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
         Begin EMS.SmartTextBox txtInvoiceNO 
            Height          =   315
            Left            =   1770
            TabIndex        =   9
            Top             =   990
            Width           =   1800
            _ExtentX        =   3175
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
         Begin EMS.SmartTextBox txtAccountNO 
            Height          =   315
            Left            =   1770
            TabIndex        =   4
            Top             =   630
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox MskOrg 
            Height          =   315
            Left            =   1770
            TabIndex        =   0
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึกบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4020
            TabIndex        =   34
            Top             =   690
            Width           =   1095
         End
         Begin VB.Label lblDateTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   7290
            TabIndex        =   33
            Top             =   690
            Width           =   180
         End
         Begin VB.Label lblAmount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Left            =   960
            TabIndex        =   32
            Top             =   1410
            Width           =   765
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชีเงินทุนฯ"
            Height          =   195
            Left            =   510
            TabIndex        =   31
            Top             =   1785
            Width           =   1215
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1035
            TabIndex        =   30
            Top             =   330
            Width           =   690
         End
         Begin VB.Label lblDetail 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   195
            Left            =   135
            TabIndex        =   29
            Top             =   2160
            Width           =   1590
         End
         Begin VB.Label lblAmountTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4935
            TabIndex        =   28
            Top             =   1410
            Width           =   180
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6600
            TabIndex        =   27
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblInvoiceNO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงใบสำคัญเลขที่"
            Height          =   195
            Left            =   360
            TabIndex        =   26
            Top             =   1050
            Width           =   1365
         End
         Begin VB.Label lblInvoiceType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บันทึกในแบบ EF"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3900
            TabIndex        =   25
            Top             =   1050
            Width           =   1215
         End
         Begin VB.Label lblAccountNO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่อ้างอิงการลงบัญชี"
            Height          =   195
            Left            =   180
            TabIndex        =   24
            Top             =   690
            Width           =   1545
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2955
         Left            =   75
         TabIndex        =   19
         Top             =   2700
         Width           =   10920
         _ExtentX        =   19262
         _ExtentY        =   5212
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS510s.frx":0000
         FormatStyle(2)  =   "frmACCS510s.frx":015C
         FormatStyle(3)  =   "frmACCS510s.frx":020C
         FormatStyle(4)  =   "frmACCS510s.frx":02C0
         FormatStyle(5)  =   "frmACCS510s.frx":0398
         FormatStyle(6)  =   "frmACCS510s.frx":0450
         FormatStyle(7)  =   "frmACCS510s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS510s.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9870
      TabIndex        =   21
      Top             =   5850
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   20
      Top             =   5850
      Width           =   1215
   End
End
Attribute VB_Name = "frmACCS510s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmAccountReference_Lookup"
Private Const SCREEN_ID As String = "AccountReference_Lookup"
Private Const TITLE_NAME As String = "รายการการลงบัญชี"

Private Enum SaveDate
   STARTDATE = 0
   ENDDATE = 1
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArrayCbo As CgrdArray
Private mLock As clsLockUI

Private mORG_ID As String
Private mORG_CENTER As String
Private mAcc_id As String
Private mJOURNAL_NO As String
Private mBUDGET_YEAR As String
Private mORG_CODE As String
Private mORG_NAME As String

Private m_OPTION_STATUS As Boolean
Private m_Cancel As Boolean

Private Enum col
   C_JOURNAL_DATE = 0
   C_JOURNAL_NO
   C_REF_DOC_NO
   C_JOURNAL_DESCRIPTION
   C_TOT_AMT
   C_EF_TYPE_NAME
   C_COUNT
End Enum

Private Enum COL_EF_TYPE
   C_EF_TYPE_CODE = 0
   C_EF_TYPE_NAME
   C_EF_FULLNAME
   C_COUNT
End Enum

Public Property Let gOPTION_STATUS(pdata As Boolean)
   m_OPTION_STATUS = pdata
End Property

Public Property Get P_JOURNAL_NO() As String
   P_JOURNAL_NO = mJOURNAL_NO
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = mBUDGET_YEAR
End Property

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_Cancel
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mORG_ID
End Property

Public Property Get P_ORG_CENTER() As String
   P_ORG_CENTER = mORG_CENTER
End Property

Public Property Get P_ORG_CODE() As String
   P_ORG_CODE = mORG_CODE
End Property

Public Property Get P_ORG_NAME() As String
   P_ORG_NAME = mORG_NAME
End Property

Public Property Let P_LET_BUDGET_YEAR(pdata As String)
   mBUDGET_YEAR = pdata
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mORG_ID = gUser.ORG_ID
   mORG_CENTER = gUser.ORG_CENTER
   
   txtYear.Text = gUser.Default_Budget_Year
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Dim cls As clsOrg
   Set cls = New clsOrg
   Dim eERR As Enum_ErrorType

   If txtOrgName.Text = "" And MskOrg.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_Acc(cls, MskOrg) Then
         mLock.UnlockUI
         If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
         GoTo BEFORE_EXIT
      Else
         MskOrg.Text = cls.ORG_FULLCODE
         txtOrgName.Text = cls.ORG_NAME
         mORG_ID = cls.ORG_ID
         mORG_CENTER = cls.ORG_CENTER
      End If
   End If

   If Not Validate_Org(MskOrg, True, lblOrg.Caption) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDate.Caption, lblDateTo.Caption, False, False, False, eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtAmount, txtAmountTo, "จำนวนเงิน", "จำนวนเงิน (ถึง)", False, False, TextBoxStyle_Number) Then
      mLock.UnlockUI
      If txtAmount.Visible And txtAmount.Enabled Then
         txtAmount.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call LoadAccountDesc
  
   ValidateData = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

'   Dim pSASD As Long
'   Dim rcode As Long
'   Dim rowCount As Long
'   Dim i As Long
'   Dim cls As clsPipeData
'   Dim pData(COL_EF_TYPE.C_COUNT) As String
   
   LoadComboData = False
   
   cboInvoiceType.Clear
   cboInvoiceType.AddItem ""
   cboInvoiceType.AddItem "EF1"
   cboInvoiceType.AddItem "EF3"
   cboInvoiceType.AddItem "EF6"
   cboInvoiceType.AddItem "EF8"
   cboInvoiceType.AddItem "EF10"
   cboInvoiceType.AddItem "EF13"
   cboInvoiceType.AddItem "EF18"
   
'   pSASD = gSaSc.SASDAlloc
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'
'   If Not modUtil.CallService(gSaSc, "A5_LstEfTypeCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
'
'   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
'
'   Set cls = New clsPipeData
'   Call cls.init(gSaSc, columnpipe, rowCount, COL_EF_TYPE.C_COUNT, rcode)
'   Call cls.SetValue(COL_EF_TYPE.C_EF_TYPE_CODE, "EF_TYPE_CODE")
'   Call cls.SetValue(COL_EF_TYPE.C_EF_TYPE_NAME, "EF_TYPE_NAME")
'   Call cls.SetValue(COL_EF_TYPE.C_EF_FULLNAME, "EF_FULLNAME")
'
'   For i = 0 To rowCount - 1
'      pData(COL_EF_TYPE.C_EF_TYPE_CODE) = cls.GetValue(COL_EF_TYPE.C_EF_TYPE_CODE)
'      pData(COL_EF_TYPE.C_EF_TYPE_NAME) = cls.GetValue(COL_EF_TYPE.C_EF_TYPE_NAME)
'      pData(COL_EF_TYPE.C_EF_FULLNAME) = cls.GetValue(COL_EF_TYPE.C_EF_FULLNAME)
'
'      cboInvoiceType.AddItem pData(COL_EF_TYPE.C_EF_FULLNAME)
'      mCArrayCbo.Add pData
'   Next i
   
   LoadComboData = True
   
BEFORE_EXIT:
'   Set cls = Nothing
'   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
'   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   MskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtYear.TabIndex = Index
   Index = Index + 1
   txtAccountNO.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtInvoiceNO.TabIndex = Index
   Index = Index + 1
   cboInvoiceType.TabIndex = Index
   Index = Index + 1
   txtAmount.TabIndex = Index
   Index = Index + 1
   txtAmountTo.TabIndex = Index
   Index = Index + 1
   txtAccountCode.TabIndex = Index
   Index = Index + 1
   cmdAccount.TabIndex = Index
   Index = Index + 1
   txtDetail.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pdata(col.C_COUNT) As String
      
   Dim sBUDGET_YEAR As String
   Dim sJOURNAL_NO As String
   Dim sJOURNAL_DATE_FR As String
   Dim sJOURNAL_DATE_TO As String
   Dim sREF_DOC_NO As String
   Dim sEF_TYPE As String
   Dim sTOT_AMT_FR As String
   Dim sTOT_AMT_TO As String
   Dim sJOURNAL_DESC As String
      
   LoadData = False
   
   mCArray.Clear
   
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sJOURNAL_NO = Trim$(txtAccountNO.Text)
   sJOURNAL_DATE_FR = Trim$(mskDate(0).Text)
   sJOURNAL_DATE_TO = Trim$(mskDate(1).Text)
   sREF_DOC_NO = Trim$(txtInvoiceNO.Text)
   
   If cboInvoiceType.listindex > 0 Then
      sEF_TYPE = cboInvoiceType.Text
   End If
   
   sTOT_AMT_FR = Trim$(txtAmount.Text)
   sTOT_AMT_TO = Trim$(txtAmountTo.Text)
   sJOURNAL_DESC = Trim$(txtDetail.Text)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If sJOURNAL_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_NO", sJOURNAL_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sJOURNAL_DATE_FR <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_FR", DateDMY2YMD(sJOURNAL_DATE_FR)) Then GoTo BEFORE_EXIT
   End If
      
   If sJOURNAL_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_TO", DateDMY2YMD(sJOURNAL_DATE_TO)) Then GoTo BEFORE_EXIT
   End If
   
   If sREF_DOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", sREF_DOC_NO) Then GoTo BEFORE_EXIT
   End If
      
   If sEF_TYPE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EF_TYPE", sEF_TYPE) Then GoTo BEFORE_EXIT
   End If
      
   If sTOT_AMT_FR <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TOT_AMT_FR", Unformat_Money(sTOT_AMT_FR)) Then GoTo BEFORE_EXIT
   End If
      
   If sTOT_AMT_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TOT_AMT_TO", Unformat_Money(sTOT_AMT_TO)) Then GoTo BEFORE_EXIT
   End If
   
   If mAcc_id <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", mAcc_id) Then GoTo BEFORE_EXIT
   End If
   
   If sJOURNAL_DESC <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DESC", sJOURNAL_DESC) Then GoTo BEFORE_EXIT
   End If
      
   If Not modUtil.CallService(gSaSc, "A5_LstJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, col.C_COUNT, rcode)
   Call cls.SetValue(col.C_JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(col.C_JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(col.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(col.C_JOURNAL_DESCRIPTION, "JOURNAL_DESCRIPTION")
   Call cls.SetValue(col.C_TOT_AMT, "TOT_AMT")
   Call cls.SetValue(col.C_EF_TYPE_NAME, "EF_TYPE_NAME")

   For i = 0 To Rowcount - 1
      pdata(col.C_JOURNAL_DATE) = ThaiDate(cls.GetValue(col.C_JOURNAL_DATE))
      pdata(col.C_JOURNAL_NO) = cls.GetValue(col.C_JOURNAL_NO)
      pdata(col.C_REF_DOC_NO) = cls.GetValue(col.C_REF_DOC_NO)
      pdata(col.C_JOURNAL_DESCRIPTION) = cls.GetValue(col.C_JOURNAL_DESCRIPTION)
      pdata(col.C_TOT_AMT) = Format_Money(cls.GetValue(col.C_TOT_AMT))
      pdata(col.C_EF_TYPE_NAME) = cls.GetValue(col.C_EF_TYPE_NAME)
      
      mCArray.Add pdata
   Next i
   
   LoadData = True

BEFORE_EXIT:
   Set cls = Nothing
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกบัญชี ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบสำคัญเลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 4, jgexAlignRight)

   m_TotalWidth = 26
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(6)

   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboInvoiceType_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInvoiceType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboInvoiceType_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInvoiceType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearGrid
   If MskOrg.Visible And MskOrg.Enabled Then
      MskOrg.SetFocus
   ElseIf txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   Call OnCmdOrgClick(MskOrg, txtOrgName, cls)
   mORG_ID = cls.ORG_ID
   mORG_CENTER = cls.ORG_CENTER
   
BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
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
   If Not LoadData Then
      cmdSelect.Enabled = False
      GoTo BEFORE_EXIT
   Else
      cmdSelect.Enabled = True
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If grdData.row < 1 Then GoTo BEFORE_EXIT

   mJOURNAL_NO = mCArray.data(grdData.row, col.C_JOURNAL_NO)
   mBUDGET_YEAR = txtYear.Text
   mORG_CODE = MskOrg.Text
   mORG_NAME = txtOrgName.Text
   m_Cancel = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   
   Set mCArrayCbo = New CgrdArray
   Call mCArrayCbo.Init(COL_EF_TYPE.C_COUNT)
   
   Call InitForm_Style(Me, True, True, True)
   Call SetTabindex
   Call LoadComboData
   Call initGrid

   cmdDate(SaveDate.STARTDATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(SaveDate.ENDDATE).Picture = LoadResPicture("CALENDAR", 0)

   Call CenterForm(Me)
   
   m_Cancel = True
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mORG_ID = gUser.ORG_ID
   mORG_CENTER = gUser.ORG_CENTER
   
   If mBUDGET_YEAR <> "" Then
      txtYear.Text = mBUDGET_YEAR
   Else
      txtYear.Text = gUser.Default_Budget_Year
   End If
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrg.Enabled = True
      cmdOrg.Enabled = True
   Else
      MskOrg.Enabled = False
      cmdOrg.Enabled = False
   End If
   
   If MskOrg.Visible And MskOrg.Enabled Then
      MskOrg.SetFocus
   ElseIf txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
      
   cmdSelect.Enabled = False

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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Visible And mskDate(Index).Enabled Then mskDate(Index).SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   Set frm = New frmACCS522
   frm.gOPTION_STATUS = True
   frm.BUDGET_YEAR = Trim$(txtYear.Text)
   frm.ORG_ID = mORG_ID
   frm.ORG_CENTER = mORG_CENTER
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mAcc_id = ""
      txtAccountCode.Text = frm.gAcc_code
      txtAccountName.Text = frm.gAcc_name
      mAcc_id = frm.gAcc_id
   End If

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_Cancel = True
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCArrayCbo = Nothing
   Set frmACCS510s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   If grdData.row < 1 Then GoTo BEFORE_EXIT

   mJOURNAL_NO = mCArray.data(grdData.row, col.C_JOURNAL_NO)
   mBUDGET_YEAR = txtYear.Text
   mORG_CODE = MskOrg.Text
   mORG_NAME = txtOrgName.Text
   m_Cancel = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   txtOrgName.Text = ""
   mORG_ID = ""
   mORG_CENTER = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_GotFocus")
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
   
   Dim cls As clsOrg
   Set cls = New clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrg) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskOrg.Text = cls.ORG_FULLCODE
      txtOrgName.Text = cls.ORG_NAME
      mORG_ID = cls.ORG_ID
      mORG_CENTER = cls.ORG_CENTER
   End If

BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_Change()
On Error GoTo ErrHandle
   txtAccountName.Text = ""
   mAcc_id = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadAccountDesc()
On Error GoTo ErrHandle
   Dim sAcc_code As String
   Dim sAcc_name As String
   
   If Not Trim$(txtAccountCode.Text) = "" Then
      If Len(Trim$(txtYear.Text)) <> 4 Then
         If Trim$(txtYear.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         Else
            Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         mLock.UnlockUI
         If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not GetAccountLookup(Trim$(txtYear.Text), Trim$(txtAccountCode.Text), mAcc_id, sAcc_code, sAcc_name, , , mORG_ID, mORG_CENTER) Then
         mLock.UnlockUI
         If txtAccountCode.Visible And txtAccountCode.Enabled Then
            txtAccountCode.Text = ""
             txtAccountCode.SetFocus
         End If
             GoTo BEFORE_EXIT
      Else
         txtAccountCode.Text = sAcc_code
         txtAccountName.Text = sAcc_name
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAccountDesc")
   Err.Raise gErrhandler.LastErrNo, "LoadAccountDesc", gErrhandler.LastErrMsg
End Sub

Private Sub txtAccountCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call LoadAccountDesc

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountNO_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountNO_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountNO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountNO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmount_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmount_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAmount)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmountTo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmountTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmountTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAmountTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmountTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDetail_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDetail_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDetail_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDetail)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDetail_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvoiceNO_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvoiceNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvoiceNO_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtInvoiceNO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvoiceNO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   txtAccountCode.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS169 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   8250
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7230
   ScaleWidth      =   8250
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   1710
      Left            =   90
      TabIndex        =   23
      Top             =   5085
      Width           =   8100
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6090
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   180
         Width           =   345
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   6090
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   540
         Width           =   345
      End
      Begin VB.CommandButton cmdFile 
         Caption         =   "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
         Height          =   330
         Left            =   4380
         TabIndex        =   15
         Top             =   900
         Width           =   2070
      End
      Begin EMS.SmartTextBox txtLicense 
         Height          =   315
         Left            =   1755
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1260
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.CommandButton cmdDOH_NO 
         Caption         =   "..."
         Height          =   300
         Left            =   3795
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   900
         Width           =   315
      End
      Begin EMS.SmartTextBox txtOrder_NO 
         Height          =   315
         Left            =   1755
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   180
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin MSMask.MaskEdBox mskDOH_NO 
         Height          =   300
         Left            =   1755
         TabIndex        =   8
         Top             =   900
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtInsur_NO 
         Height          =   315
         Left            =   1755
         TabIndex        =   7
         Top             =   540
         Width           =   2025
         _ExtentX        =   3572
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4800
         TabIndex        =   11
         Top             =   180
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   4800
         TabIndex        =   13
         Top             =   540
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdCancelDetail 
         Caption         =   "ยกเลิกรายการ"
         Height          =   345
         Left            =   6690
         TabIndex        =   32
         Top             =   960
         Width           =   1305
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   345
         Left            =   6690
         TabIndex        =   31
         Top             =   570
         Width           =   1305
      End
      Begin VB.CommandButton cmdDelDetail 
         Caption         =   "ลบรายการ"
         Height          =   345
         Left            =   6690
         TabIndex        =   33
         Top             =   570
         Width           =   1305
      End
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   345
         Left            =   6690
         TabIndex        =   34
         Top             =   180
         Width           =   1305
      End
      Begin VB.Label lblStatus 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่มีไฟล์กรมธรรม์"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4695
         TabIndex        =   30
         Top             =   1350
         Width           =   1410
      End
      Begin VB.Label lblStartDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระยะเวลาคุ้มครอง วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3120
         TabIndex        =   29
         Top             =   180
         Width           =   1605
      End
      Begin VB.Label lblEndDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4545
         TabIndex        =   28
         Top             =   540
         Width           =   180
      End
      Begin VB.Label lblLicense 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขทะเบียน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   495
         TabIndex        =   27
         Top             =   1260
         Width           =   1230
      End
      Begin VB.Label lblDOH_NO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   90
         TabIndex        =   26
         Top             =   930
         Width           =   1635
      End
      Begin VB.Label lblInsur_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรมธรรม์เลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   690
         TabIndex        =   25
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label lblOrder_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลำดับที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1245
         TabIndex        =   24
         Top             =   180
         Width           =   480
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6855
      TabIndex        =   16
      Top             =   6825
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   1440
      Left            =   90
      TabIndex        =   18
      Top             =   0
      Width           =   8100
      Begin EMS.SmartTextBox txtEquipCode 
         Height          =   315
         Left            =   1440
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   285
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtEquipName 
         Height          =   315
         Left            =   2085
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   285
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtRentGroupName 
         Height          =   315
         Left            =   2085
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   630
         Width           =   5415
         _ExtentX        =   9551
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
      Begin EMS.SmartTextBox txtRentGroupCode 
         Height          =   315
         Left            =   1440
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   630
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtQty 
         Height          =   315
         Left            =   1440
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   990
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtTotal 
         Height          =   315
         Left            =   2250
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   990
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "/"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2115
         TabIndex        =   22
         Top             =   990
         Width           =   75
      End
      Begin VB.Label lblQty 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   135
         TabIndex        =   21
         Top             =   990
         Width           =   1215
      End
      Begin VB.Label lblRentGroup 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   135
         TabIndex        =   20
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label lblEquip 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   135
         TabIndex        =   19
         Top             =   285
         Width           =   1215
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3615
      Left            =   90
      TabIndex        =   17
      Top             =   1440
      Width           =   8100
      _ExtentX        =   14288
      _ExtentY        =   6376
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS169.frx":0000
      FormatStyle(2)  =   "frmEMSS169.frx":00E0
      FormatStyle(3)  =   "frmEMSS169.frx":023C
      FormatStyle(4)  =   "frmEMSS169.frx":02EC
      FormatStyle(5)  =   "frmEMSS169.frx":03A0
      FormatStyle(6)  =   "frmEMSS169.frx":0478
      FormatStyle(7)  =   "frmEMSS169.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS169.frx":0550
   End
   Begin MSComDlg.CommonDialog exportToPdf 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS169"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS169"
Private Const SCREEN_ID = "EMSS169"
Private Const TITLE_NAME = "บันทึกเลขที่กรมธรรม์"

Private Const file = "มีไฟล์กรมธรรม์"
Private Const NON_FILE = "ไม่มีไฟล์กรมธรรม์"

Private Const FilterPic = "Adobe PDF File(*.pdf)|*.pdf"
Private mLockUI As Boolean
Private iMode As Enum_ScrMode
Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private EQCode As String
Private EQName As String
Private RentGroupCode As String
Private RentGroupName As String
Private Qty As String
Private InsurPurc_ID As String
Private InsurPurc_D_ID As String
Private Status As String
Private InsurType As String
Private EffDate As String
Private ExpDate As String
Private DOHID As String
Private InsurCnt As String
Private QtyInsur_NO As String

Private OldFileID As String
Private FileID As String
Private FilePath As String
Private FileName As String
Private Filemode As Enum_FileMode
Private mCancel As Boolean
Private Const CONST_COL_COUNT = 11

Private Enum COL
   ORDER_NO = 0
   Insur_NO
   DOH_NO
   License
   
   'Hide
   
   Insur_EQ_ID
   Insur_Purc_Detail_ID
   DOH_ID
   INSUR_EQ_FILE_ID
   Insur_Send_ID
   INSUR_EFF_DATE
   INSUR_EXP_DATE
End Enum

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property
Public Property Let EQ_Code(pData As String)
   EQCode = pData
End Property

Public Property Let EQ_Name(pData As String)
   EQName = pData
End Property

Public Property Let RentGroup_Code(pData As String)
   RentGroupCode = pData
End Property

Public Property Let RentGroup_Name(pData As String)
   RentGroupName = pData
End Property

Public Property Let Quantity(pData As String)
   Qty = pData
End Property

Public Property Let INSUR_PURC_ID(pData As String)
   InsurPurc_ID = pData
End Property

Public Property Let Insur_Purc_D_ID(pData As String)
   InsurPurc_D_ID = pData
End Property

Public Property Let Upd_Equip_Status(pData As String)
   Status = pData
End Property

Public Property Let Insur_Type(pData As String)
   InsurType = pData
End Property

Public Property Let Insur_EQ_Cnt(pData As String)
   InsurCnt = pData
End Property

Public Property Let EFF_DATE(pData As String)
   EffDate = pData
End Property

Public Property Let Exp_Date(pData As String)
   ExpDate = pData
End Property

Public Property Get Qty_Insur_NO() As String
   Dim i As Long
   Qty_Insur_NO = 0
   If Not mCArray Is Nothing Then
      For i = 1 To mCArray.ItemCount
         If mCArray(i, COL.DOH_ID) <> "" Then Qty_Insur_NO = Qty_Insur_NO + 1
      Next i
   End If
End Property

'==================================== SUB PROGRAM ==============================

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@

   If Trim$(txtInsur_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblInsur_NO.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtInsur_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If MskDoh_no.Text = ClearMskEd(MskDoh_no) Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDOH_NO(0).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      MskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If DOHID = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDOH_NO(0).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      'mskDOH_NO.Text = ClearMskEd(mskDOH_NO)
      MskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblStartDate.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(2).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEndDate.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กรมธรรม์เลขที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 2, jgexAlignLeft)

   m_TotalWidth = 7

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(ByVal pCode As String)
On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If pCode = mCArray.data(i, COL.Insur_NO) Then
         grdData.row = i

         txtOrder_NO.Text = mCArray.data(i, COL.ORDER_NO)
         txtInsur_NO.Text = mCArray.data(i, COL.Insur_NO)
         MskDoh_no.Text = mCArray.data(i, COL.DOH_NO)
         txtLicense.Text = mCArray.data(i, COL.License)
         If mCArray.data(i, COL.INSUR_EFF_DATE) = "" Then
            mskDate(1).Text = mCArray.data(i, COL.INSUR_EFF_DATE)
            mskDate(2).Text = mCArray.data(i, COL.INSUR_EXP_DATE)
         Else
            mskDate(1).Text = EffDate
            mskDate(2).Text = ExpDate
         End If
         
         If mCArray.data(i, COL.INSUR_EQ_FILE_ID) <> "" Then
            lblStatus.Caption = file
            lblStatus.enabled = True
            FileID = mCArray.data(i, COL.INSUR_EQ_FILE_ID)
         Else
            lblStatus.Caption = NON_FILE
            lblStatus.enabled = False
            FileID = ""
         End If
         
         Exit For
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Insur_EQ_ID As String
   Dim out_Insur_Purc_D_ID As String
   Dim out_Insur_NO As String
   Dim out_DOH_ID As String
   Dim out_DOH_NO As String
   Dim out_License As String
   Dim out_Insur_EQ_File_ID As String
   Dim out_Insur_Send_ID As String
   Dim out_Insur_Eff_Date As String
   Dim out_Insur_Exp_Date As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Insur_EQ_ID As Long
   Dim lng_Insur_Purc_D_ID As Long
   Dim lng_Insur_NO As Long
   Dim lng_DOH_ID As Long
   Dim lng_DOH_NO As Long
   Dim lng_License As Long
   Dim lng_Insur_EQ_File_ID As Long
   Dim lng_Insur_Send_ID As Long
   Dim lng_Insur_Eff_Date As Long
   Dim lng_Insur_Exp_Date As Long
   Dim blnEOF As Boolean
   Dim tmpRow As Long
   
   If grdData.row > 0 Then tmpRow = grdData.row
   LoadData = False

   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_PURC_D_ID", InsurPurc_D_ID) Then GoTo BEFORE_EXIT
  
   If Not modUtil.CallService(gSaSc, "E1_LstInsurEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   If Rowcount > 0 Then
      out_Insur_EQ_ID = SASDGetValue(gSaSc, rcode, "INSUR_EQ_ID")
      out_Insur_Purc_D_ID = SASDGetValue(gSaSc, rcode, "INSUR_PURC_D_ID")
      out_Insur_NO = SASDGetValue(gSaSc, rcode, "INSUR_NO ")
      out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
      out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
      out_License = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
      out_Insur_EQ_File_ID = SASDGetValue(gSaSc, rcode, "INSUR_EQ_FILE_ID")
      out_Insur_Send_ID = SASDGetValue(gSaSc, rcode, "INSUR_SEND_ID")
      out_Insur_Eff_Date = SASDGetValue(gSaSc, rcode, "INSUR_EFF_DATE")
      out_Insur_Exp_Date = SASDGetValue(gSaSc, rcode, "INSUR_EXP_DATE")
      
      lng_Insur_EQ_ID = 1
      lng_Insur_Purc_D_ID = 1
      lng_Insur_NO = 1
      lng_DOH_ID = 1
      lng_DOH_NO = 1
      lng_License = 1
      lng_Insur_EQ_File_ID = 1
      lng_Insur_Send_ID = 1
      lng_Insur_Eff_Date = 1
      lng_Insur_Exp_Date = 1

      For i = 0 To Rowcount - 1
         pData(COL.ORDER_NO) = i + 1
         pData(COL.Insur_EQ_ID) = Trim$(GetParam(out_Insur_EQ_ID, lng_Insur_EQ_ID, blnEOF))
         pData(COL.Insur_Purc_Detail_ID) = Trim$(GetParam(out_Insur_Purc_D_ID, lng_Insur_Purc_D_ID, blnEOF))
         pData(COL.Insur_NO) = Trim$(GetParam(out_Insur_NO, lng_Insur_NO, blnEOF))
         pData(COL.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
         pData(COL.DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
         pData(COL.License) = Trim$(GetParam(out_License, lng_License, blnEOF))
         pData(COL.INSUR_EQ_FILE_ID) = Trim$(GetParam(out_Insur_EQ_File_ID, lng_Insur_EQ_File_ID, blnEOF))
         pData(COL.Insur_Send_ID) = Trim$(GetParam(out_Insur_Send_ID, lng_Insur_Send_ID, blnEOF))
         pData(COL.INSUR_EFF_DATE) = modDate.ThaiDate(Trim$(GetParam(out_Insur_Eff_Date, lng_Insur_Eff_Date, blnEOF)))
         pData(COL.INSUR_EXP_DATE) = modDate.ThaiDate(Trim$(GetParam(out_Insur_Exp_Date, lng_Insur_Exp_Date, blnEOF)))
      
         mCArray.Add pData
      Next i
      
      If Rowcount <= Qty Then
         Dim j As Long
         For j = Rowcount + 1 To Qty
            pData(COL.ORDER_NO) = j
            pData(COL.Insur_Purc_Detail_ID) = ""
            pData(COL.Insur_NO) = ""
            pData(COL.DOH_ID) = ""
            pData(COL.DOH_NO) = ""
            pData(COL.License) = ""
            pData(COL.INSUR_EQ_FILE_ID) = ""
            pData(COL.Insur_Send_ID) = ""
            pData(COL.INSUR_EFF_DATE) = ""
            pData(COL.INSUR_EXP_DATE) = ""
            
            mCArray.Add pData
         Next j
      End If
   Else
      For i = 1 To Qty
         pData(COL.ORDER_NO) = i
         mCArray.Add pData
      Next i
   End If
   
   mCGridEx.Rebind
   If tmpRow > 0 Then grdData.row = tmpRow
   LoadData = True
   Call HilightGrid
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SelectFile(ByRef path As String)
On Error GoTo ErrHandle

   Dim PathName As String

   SelectFile = ""
   exportToPdf.CancelError = True
   On Error GoTo CANCEL_ERROR
   exportToPdf.FileName = ""
   exportToPdf.DialogTitle = "ระบุชื่อ File"
   exportToPdf.InitDir = gAppPathReport
   exportToPdf.DefaultExt = "pdf"
   exportToPdf.Flags = cdlOFNOverwritePrompt
   exportToPdf.Filter = FilterPic
   exportToPdf.FilterIndex = 1
   exportToPdf.ShowSave
   
   SelectFile = exportToPdf.FileName
   
   path = Mid$(SelectFile, 1, InStrRev(SelectFile, "\") - 1)
   SelectFile = Mid$(SelectFile, InStrRev(SelectFile, "\") + 1, Len(SelectFile))
CANCEL_ERROR:

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Function

Private Function getSeqFileId() As String
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   getSeqFileId = ""
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetInsurEquipFileId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   getSeqFileId = gSaSc.SASDGetValue(rcode, "FILE_ID")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getSeqFileId")
   Err.Raise gErrhandler.LastErrNo, "getSeqFileId", gErrhandler.LastErrMsg
End Function

Private Function UploadFile_ToSever(ByVal sFileName As String, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis

   UploadFile_ToSever = False

   If Not mSmtis.Connect(frmGhost.SmarTISc1, Insure) Then GoTo BEFORE_EXIT
   If Not mSmtis.SendFile(frmGhost.SmarTISc1, sFileName, FileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)

   UploadFile_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "UploadFile_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function

Private Function ReplaceFile_ToSever(ByVal sFileName As String, ByVal NewFileID As Long, ByVal OldFileID As Long) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis

   ReplaceFile_ToSever = False

   If Not mSmtis.Connect(frmGhost.SmarTISc1, Insure) Then GoTo BEFORE_EXIT
   If Not mSmtis.ReplaceFile(frmGhost.SmarTISc1, sFileName, NewFileID, OldFileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)

   ReplaceFile_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceFile_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function

Private Function DeleteFile_FromSever(pFileID As String) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis
   
   DeleteFile_FromSever = False
   
   If Trim$(pFileID) <> "" Then
      If Not mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
      If Not mSmtis.RemoveFile(frmGhost.SmarTISc1, pFileID) Then GoTo BEFORE_EXIT
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   End If

   DeleteFile_FromSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DeleteFile_FromSever")
   Err.Raise gErrhandler.LastErrNo, "DeleteImage_FromSever", gErrhandler.LastErrMsg
End Function

Private Function RecvInsureFile(FileID As String, path As String, FileName As String) As Boolean
On Error GoTo ErrHandle
   
   Dim mSmtis As clsSmtis
   Dim ErrMsg As String
   
   Set mSmtis = New clsSmtis
   
   If FileID <> "" Then
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Insure) Then
         If Not mSmtis.RecvFile(frmGhost.SmarTISc1, path, FileName, FileID) Then GoTo BEFORE_EXIT
      End If
   End If
   RecvInsureFile = True
BEFORE_EXIT:
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecvInsureFile")
   Err.Raise gErrhandler.LastErrNo, "RecvInsureFile", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
DeleteData = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_EQ_ID", mCArray(grdData.row, COL.Insur_EQ_ID)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E1_DelInsurEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
DeleteData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim Insur_EQ_ID As String
   Dim Insur_NO As String
   Dim EffDate As String
   Dim ExpDate As String
   Dim Insur_Send_ID As String

   SaveData = False

   Insur_EQ_ID = mCArray(grdData.row, COL.Insur_EQ_ID)
   Insur_NO = Trim$(txtInsur_NO.Text)
   EffDate = DateDMY2YMD(mskDate(1).Text)
   ExpDate = DateDMY2YMD(mskDate(2).Text)
   Insur_Send_ID = ""
   If FileName = "" Then FileName = mCArray(grdData.row, COL.INSUR_EQ_FILE_ID)
   Select Case InsurType
      Case modConstants.INSUR_LAW_PRICE_NAME: InsurType = modConstants.INSUR_LAW_PRICE_CODE
      Case modConstants.INSUR_CLS1_PRICE_NAME: InsurType = modConstants.INSUR_CLS1_PRICE_CODE
      Case modConstants.INSUR_CLS2_PRICE_NAME: InsurType = modConstants.INSUR_CLS2_PRICE_CODE
      Case modConstants.INSUR_CLS3_PRICE_NAME: InsurType = modConstants.INSUR_CLS3_PRICE_CODE
      Case modConstants.INSUR_CLS3_PRICE_PLUS_NAME: InsurType = modConstants.INSUR_CLS3_PRICE_PLUS_CODE
   End Select
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_PURC_ID", InsurPurc_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_PURC_D_ID", InsurPurc_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_NO", Insur_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", DOHID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_EFF_DATE", EffDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_EXP_DATE", ExpDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_TYPE", InsurType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_EQ_FILE_ID", FileID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_SEND_ID", Insur_Send_ID) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsInsurEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_EQ_ID", Insur_EQ_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "E1_UpdInsurEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   Select Case Filemode
      Case fAdd
      
         If FileName <> "" And FileID <> "" Then
            Call UploadFile_ToSever(FileName, FileID)
         End If
         
      Case fEdit
         
         Dim OldFileID As String
         OldFileID = mCArray(grdData.row, COL.INSUR_EQ_FILE_ID)
         
         If FileName <> "" And FileID <> "" And OldFileID <> "" Then
            Call ReplaceFile_ToSever(FileName, FileID, OldFileID)
         End If
         
      Case fDelete
      
         Call DeleteFile_FromSever(FileID)
         
   End Select
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function



Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      Call setButtonDetail(initial)
   ElseIf iMode = edit Then
      Call setButtonDetail(Ready)
   End If
   
   FilePath = ""
   FileName = ""
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   Call HilightGrid
   
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   mCancel = False
   Call LoadData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Ready Then
      iMode = edit
   ElseIf iMode = initial Then
      iMode = Add
   End If
   
   Call setButtonDetail(iMode)
   
'   If Not ValidateData Then GoTo BEFORE_EXIT
'   iMode = edit
'   If Not SaveData Then GoTo BEFORE_EXIT
'   mCancel = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   MskDoh_no.Mask = GetDohMask
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadData
   
   Dim i As Integer
   For i = 1 To cmdDate.count
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

   txtEquipCode.Text = EQCode
   txtEquipName.Text = EQName
   txtRentGroupCode.Text = RentGroupCode
   txtRentGroupName.Text = RentGroupName
   txtTotal.Text = Qty
   txtQty.Text = InsurCnt
   
   If mCArray(1, COL.Insur_NO) <> "" Then
      iMode = edit
      FileID = mCArray(1, COL.INSUR_EQ_FILE_ID)
      txtOrder_NO.Text = mCArray(1, COL.ORDER_NO)
      txtInsur_NO.Text = mCArray(1, COL.Insur_NO)
      DOHID = mCArray(1, COL.DOH_ID)
      MskDoh_no.Text = mCArray(1, COL.DOH_NO)
      txtLicense.Text = mCArray(1, COL.License)
      mskDate(1).Text = mCArray(1, COL.INSUR_EFF_DATE)
      mskDate(2).Text = mCArray(1, COL.INSUR_EXP_DATE)
   Else
      iMode = Add
      FileID = ""
      DOHID = ""
      MskDoh_no.Text = ClearMskEd(MskDoh_no)
      mskDate(1).Text = EffDate
      mskDate(2).Text = ExpDate
   End If
   
   If mCArray.data(1, COL.INSUR_EQ_FILE_ID) <> "" Then
      lblStatus.Caption = file
   Else
      lblStatus.Caption = NON_FILE
   End If
   Filemode = fInitial
   lblStatus.MousePointer = 99
   lblStatus.MouseIcon = LoadResPicture(102, vbResIcon)
   
   MskDoh_no.Mask = GetDohMask
   If Status = "Y" Then
      cmdSave.enabled = False
      cmdFile.enabled = False
   Else
      cmdSave.enabled = True
      cmdFile.enabled = True
   
   End If
   mCancel = True
   Call HilightGrid
   mLockUI = False
   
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
   Set frmEMSS169 = Nothing
   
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
Private Function HilightGrid()
On Error GoTo ErrHandle

   If grdData.row = -1 Then
      grdData.row = 0
   End If
   
   txtOrder_NO.Text = mCArray(grdData.row, COL.ORDER_NO)
   txtInsur_NO.Text = mCArray(grdData.row, COL.Insur_NO)
   
   If mCArray(grdData.row, COL.DOH_NO) <> "" Then
      MskDoh_no.Text = mCArray(grdData.row, COL.DOH_NO)
      DOHID = mCArray(grdData.row, COL.DOH_ID)
      iMode = Ready
   Else
      MskDoh_no.Text = ClearMskEd(MskDoh_no)
      DOHID = ""
      iMode = initial
   End If
   
   txtLicense.Text = mCArray(grdData.row, COL.License)
   
   If mCArray(grdData.row, COL.INSUR_EFF_DATE) <> "" Then
      mskDate(1).Text = mCArray(grdData.row, COL.INSUR_EFF_DATE)
      iMode = Ready
   Else
      mskDate(1).Text = EffDate
      iMode = initial
   End If
   
   If mCArray(grdData.row, COL.INSUR_EXP_DATE) <> "" Then
      mskDate(2).Text = mCArray(grdData.row, COL.INSUR_EXP_DATE)
      iMode = Ready
   Else
      mskDate(2).Text = ExpDate
      iMode = initial
   End If
   
   If mCArray.data(grdData.row, COL.INSUR_EQ_FILE_ID) <> "" Then
      lblStatus.Caption = file
      FileID = mCArray.data(grdData.row, COL.INSUR_EQ_FILE_ID)
      lblStatus.enabled = True
   Else
      lblStatus.Caption = NON_FILE
      FileID = ""
      lblStatus.enabled = False
   End If

   Call setButtonDetail(iMode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid", gErrhandler.LastErrMsg
End Function
Private Sub EnabledDetail(val As Boolean)
On Error GoTo ErrHandle
   mskDate(1).enabled = val
   cmdDate(1).enabled = val
   mskDate(2).enabled = val
   cmdDate(2).enabled = val
   txtInsur_NO.Locked = Not val
   MskDoh_no.enabled = val
   cmdDoh_no.enabled = val
   cmdFile.enabled = val
   grdData.enabled = Not val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledDetail")
   Err.Raise gErrhandler.LastErrNo, "EnabledDetail", gErrhandler.LastErrMsg
End Sub
Private Sub setButtonDetail(Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case Mode
   
      Case initial
            EnabledDetail (False)
            cmdEditDetail.enabled = True
            cmdDelDetail.enabled = False
            cmdEditDetail.Visible = True
            cmdDelDetail.Visible = True
            cmdSave.enabled = False
            cmdSave.Visible = False
            cmdCancelDetail.enabled = False
            cmdCancelDetail.Visible = False
            cmdExit.enabled = True
      Case edit, Add
            EnabledDetail (True)
            cmdEditDetail.enabled = False
            cmdDelDetail.enabled = False
            cmdEditDetail.Visible = True
            cmdDelDetail.Visible = False
            cmdSave.enabled = True
            cmdSave.Visible = True
            cmdCancelDetail.enabled = True
            cmdCancelDetail.Visible = True
            cmdExit.enabled = False
      Case Ready
            EnabledDetail (False)
            cmdEditDetail.enabled = True
            cmdDelDetail.enabled = True
            cmdEditDetail.Visible = True
            cmdDelDetail.Visible = True
            cmdSave.enabled = False
            cmdSave.Visible = False
            cmdCancelDetail.enabled = False
            cmdCancelDetail.Visible = False
            cmdExit.enabled = True
   End Select
         
   If Status = "Y" Then
      cmdFile.enabled = False
      cmdEditDetail.enabled = False
      cmdDelDetail.enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub


Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   FilePath = ""
   FileName = ""
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   Call HilightGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Code As String
   Code = Trim$(txtInsur_NO.Text)
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   mCancel = False
   Call LoadData
   
   iMode = Ready
   Call setButtonDetail(iMode)
   mCancel = False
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

'======================================= LOOKUP ================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub cmdDoh_no_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   
   Dim frm As frmEMSS128_1
   Set frm = New frmEMSS128_1
   
   frm.EQ_TYPE_NAME = txtEquipName.Text
   frm.RENT_GROUP_NAME = txtRentGroupName.Text
   
   frm.EQ_TYPE_CODE = txtEquipCode.Text
   frm.RENT_GROUP_CODE = txtRentGroupCode.Text
   Load frm
   
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      
      MskDoh_no.Text = frm.DOH_NO
      DOHID = frm.DOH_ID
      txtLicense.Text = frm.License_Num
   End If
   
   Unload frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDOH_NO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFile_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS194
   Set frm = New frmEMSS194
   

   
   
   frm.FileID = mCArray(grdData.row, COL.INSUR_EQ_FILE_ID)
   frm.FileName = txtInsur_NO.Text
   
   If FileName <> "" Then frm.OldFileName = FileName
   If FilePath <> "" Then frm.path = FilePath
   frm.lastMode = Filemode
   
   Load frm
   frm.Show vbModal
   
  If frm.SelectCancel Then GoTo BEFORE_EXIT

   Filemode = frm.Filemode
   FileName = frm.FileName
   FilePath = frm.path
      
   If Filemode = fAdd Or Filemode = fEdit Then
      If Filemode = fAdd Then
         OldFileID = FileID
         FileID = getSeqFileId
      End If
      cmdFile.Caption = "รายละเอียดไฟล์กรมธรรม์"
      lblStatus.Caption = "มีไฟล์กรมธรรม์"
      lblStatus.enabled = True
      If OldFileID = "" Then OldFileID = FileID
   End If
   
   If Filemode = fDelete Then
      If FileID <> "" Then OldFileID = FileID
      OldFileID = ""
      FileName = ""
      lblStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
      cmdFile.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
      lblStatus.enabled = False
   End If
   
   
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim file As String
   Dim path As String
   Dim fileSystem As FileSystemObject

   If FileID = "" Then GoTo BEFORE_EXIT
   
   
   file = CONST_TMP_FILE_PDF
   path = CONST_TMP_PATH
   If file = "" Then GoTo BEFORE_EXIT
   If FilePath = "" Or FileName = "" Then
     If Not RecvInsureFile(FileID, path, file) Then GoTo BEFORE_EXIT
   Else
      Set fileSystem = New FileSystemObject
      Call fileSystem.CopyFile(FilePath & "\" & FileName, path & "\" & file)
   End If


   Call OnOpenFile(path & "\" & file)

BEFORE_EXIT:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "lblStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub MskDoh_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   DOHID = ""
   txtLicense.Text = ""
   
BEFORE_EXIT:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDOH_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function Get_DOH(DohNo As String, budgetEqType As String, ByRef outDohId As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim LicenseNum As String

Get_DOH = False
   Me.MousePointer = vbHourglass
   If mLockUI Then GoTo BEFORE_EXIT
   
   mLockUI = True

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", budgetEqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", Format_Machine(DohNo, False, budgetEqType)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT

   'Output Data
    outDohId = gSaSc.SASDGetValue(rcode, "DOH_ID")
    txtLicense.Text = gSaSc.SASDGetValue(rcode, "LICENSE_NUM")
   
   Get_DOH = True
   
   mLockUI = False

   Me.MousePointer = vbNormal
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_DOH")
   Err.Raise gErrhandler.LastErrNo, "Get_DOH", gErrhandler.LastErrMsg
End Function
Private Sub mskDOH_NO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   Call Get_DOH(MskDoh_no.Text, gCurrBudgetEquipType, DOHID)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDOH_NO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

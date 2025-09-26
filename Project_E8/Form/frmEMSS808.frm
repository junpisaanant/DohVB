VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS808 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ล้าง"
   ClientHeight    =   7020
   ClientLeft      =   -150
   ClientTop       =   1755
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7020
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   12
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์เสนออนุมัติ"
         Height          =   375
         Left            =   6720
         TabIndex        =   8
         Top             =   45
         Visible         =   0   'False
         Width           =   1515
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   14
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "รอพิจารณาใหม่"
         Height          =   375
         Left            =   3330
         TabIndex        =   7
         Top             =   45
         UseMaskColor    =   -1  'True
         Width           =   1470
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไขการพิจารณา"
         Height          =   375
         Left            =   1800
         TabIndex        =   6
         Top             =   45
         Width           =   1470
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "พิจารณาเสนออนุมัติ"
         Height          =   375
         Left            =   90
         TabIndex        =   5
         Top             =   45
         Width           =   1650
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   13
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   10
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1050
         Left            =   135
         TabIndex        =   15
         Top             =   135
         Width           =   11265
         Begin VB.Frame fraSearch 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame4"
            Height          =   780
            Left            =   2160
            TabIndex        =   16
            Top             =   225
            Width           =   5640
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Left            =   2310
               TabIndex        =   17
               TabStop         =   0   'False
               Top             =   345
               Width           =   375
            End
            Begin EMS.SmartTextBox txtYear 
               Height          =   315
               Left            =   1530
               TabIndex        =   0
               Top             =   0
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
            Begin EMS.SmartTextBox txtSequnce 
               Height          =   315
               Left            =   4905
               TabIndex        =   1
               Top             =   0
               Width           =   690
               _ExtentX        =   1217
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtDesc 
               Height          =   315
               Left            =   2745
               TabIndex        =   18
               Top             =   360
               Width           =   2850
               _ExtentX        =   5027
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
            Begin MSMask.MaskEdBox MskAddress 
               Height          =   285
               Left            =   1530
               TabIndex        =   2
               Top             =   360
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประจำปีงบประมาณ "
               ForeColor       =   &H00C00000&
               Height          =   330
               Index           =   0
               Left            =   15
               TabIndex        =   21
               Top             =   45
               Width           =   1500
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ครั้งที่ "
               ForeColor       =   &H00C00000&
               Height          =   330
               Index           =   1
               Left            =   3390
               TabIndex        =   20
               Top             =   45
               Width           =   1500
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกล"
               ForeColor       =   &H00C00000&
               Height          =   330
               Left            =   180
               TabIndex        =   19
               Top             =   405
               Width           =   1320
            End
         End
         Begin VB.CommandButton cmdSelect 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   8445
            TabIndex        =   3
            Top             =   405
            Width           =   1335
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5325
         Left            =   45
         TabIndex        =   11
         Top             =   1215
         Width           =   11310
         Begin GridEX20.GridEX grdEX 
            Height          =   5190
            Left            =   90
            TabIndex        =   4
            Top             =   45
            Width           =   11220
            _ExtentX        =   19791
            _ExtentY        =   9155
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
            FormatStyle(1)  =   "frmEMSS808.frx":0000
            FormatStyle(2)  =   "frmEMSS808.frx":015C
            FormatStyle(3)  =   "frmEMSS808.frx":020C
            FormatStyle(4)  =   "frmEMSS808.frx":02C0
            FormatStyle(5)  =   "frmEMSS808.frx":0398
            FormatStyle(6)  =   "frmEMSS808.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS808.frx":0530
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00FFFFFF&
            FillColor       =   &H00FFFFFF&
            FillStyle       =   0  'Solid
            Height          =   4020
            Left            =   270
            Top             =   90
            Width           =   11265
         End
      End
   End
End
Attribute VB_Name = "frmEMSS808"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS808"
Private Const SCREEN_ID = "EMSS808"
Private Const TITLE_NAME = "พิจารณาเสนอ"

Private Enum sTypeCommand
   command_Select = 2 'แสดงข้อมูล
   command_Clear = 3   'เปลี่ยนเงื่อนไข
End Enum

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mCGridEx  As CGridEX
Private mCArray  As CgrdArray

Private Const CONST_COL_COUNT = 23
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1   'รหัสเครื่องจักรในเงินทุน 9 หลักนอกเงินทุน 8 หลัก
Private Const CONST_FLAG_EXCEED_NAME = 2  'Y : เกิน  N : ไม่เกิน
Private Const CONST_FLAG_OFFICER_DISPOSAL_NAME = 3 'Flag ความเห็น เจ้าหน้าที่Y : ควรจำหน่ายN : ควรระงับ
Private Const CONST_REASON_DISPOSAL_NAME = 4 'ชื่อของเหตุผลการจำหน่าย
Private Const CONST_FLAG_OFFICER_AFT_NAME = 5 'Flag ความเห็น คณะกรรมการ Y : ควรจำหน่ายN : ควรระงับ
Private Const CONST_OFFICER_OPINION = 6   'ความเห็นเพิ่มเติมเจ้าหน้าที่ ที่พิจารณา
Private Const CONST_OFFICER_NAME = 7   'ชื่อเจ้าหน้าที่ ที่พิจารณา
Private Const CONST_OFFICER_DATE = 8   'วันที่เจ้าหน้าที่ พิจารณา
Private Const CONST_CREATE_USER = 9 'ผู้บันทึกผลการพิจารณา
Private Const CONST_CREATE_DATETIME = 10   'วันที่บันทึกผลการพิจารณา
Private Const CONST_DOH_ID = 11  'ID ของเครื่องจักร
Private Const CONST_FLAG_EXCEED = 12  'Y : เกิน  N : ไม่เกิน
Private Const CONST_FLAG_OFFICER_DISPOSAL = 13 'Flag ความเห็น เจ้าหน้าที่Y : ควรจำหน่ายN : ควรระงับ
Private Const CONST_JN2_ID = 14  'ID ของ JN2
Private Const CONST_APPROVE_ID = 15 'ID ของการพิจารณาอนุมัติ
Private Const CONST_DISPOSAL_TYPE = 16 'ประเภทการพิจารณา1 : พิจารณา ไม่เกิน2 : พิจารณา เกิน3 : พิจารณาระงับ
Private Const CONST_REASON_DISPOSAL_ID = 17  'Id ของเหตุผลการจำหน่าย
Private Const CONST_FLAG_NOT_DELETE = 18 '  flag  ห้ามลบข้อมมูล
Private Const CONST_FLAG_STATUS = 19 '  flag  status
Private Const CONST_FLAG_OFFICER_AFT = 20 'Flag ความเห็น คณะกรรมการ Y : ควรจำหน่ายN : ควรระงับ
Private Const CONST_ESTIMATE_VALUE = 21
Private Const CONST_PRESENT_VALUE = 22

'#################  List  Before  พิจารณา ##########################
Private Const CONST_COL_COUNT_BEFORE = 14
Private Const CONST_CHK_BEFORE = 0  ' เลือก
Private Const CONST_DOH_NO_BEFORE = 1 'รหัสเครื่องจักร
Private Const CONST_DOH_MAKE_MODEL_BEFORE = 2 'ยี่ห้อ + รุ่น
Private Const CONST_CHASSIS_NUM_BEFORE = 3   'คัสซีส์
Private Const CONST_FLAG_EXCEED_NAME_BEFORE = 4   'Y : เกิน  N : ไม่เกิน
Private Const CONST_LIFE_DOH_BEFORE = 5   'อา่ยุใช้งานจริงของเครื่องจักร
Private Const CONST_EXCEED_BEFORE = 6   'จำนวนเท่่า
Private Const CONST_ECO_LIFE_DOH_BEFORE = 7   'อายุมาตรฐาน
Private Const CONST_FLAG_EXCEED_BEFORE = 8  'Y : เกิน  N : ไม่เกิน
Private Const CONST_DOH_ID_BEFORE = 9  'ID ของเครื่องจักร
Private Const CONST_JN2_ID_BEFORE = 10  'ID ของ JN2
Private Const CONST_ESTIMATE_VALUE_BEFORE = 11
Private Const CONST_PRESENT_VALUE_BEFORE = 12
Private Const CONST_INCOME_DOH = 13

Private mCheckSelect As String

Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long
Dim mcArrayAction As CgrdArray
Dim frm As frmEMSS809

   Set mcArrayAction = New CgrdArray
   Call mcArrayAction.init(CONST_COL_COUNT_BEFORE)
   If Not LoadData_Before(Errcode, mcArrayAction) Then GoTo BEFORE_EXIT
   
   If mcArrayAction.ItemCount = 0 Then
      Call GetResMsg(0, "เครื่องจักรกลได้ถูกเลือกไปหมดแล้ว", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
      
   Set frm = New frmEMSS809
   frm.gCase = Add
   Set frm.gArrayAction = mcArrayAction
   Load frm
   If frm.gCanCelLoadForm Then Unload frm: GoTo BEFORE_EXIT
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   If CheckFlagOrgCenter Then
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)     ' True
   Else
      cmdAdd.enabled = False
   End If
   frm.show vbModal
   If frm.gConfirmOK Then
      Call MakeAction(frm, mcArrayAction)
      mCGridEx.Rebind
      mLock.UnlockUI
      grdEX.Row = mCArray.ItemCount
      If grdEX.enabled Then grdEX.SetFocus
   End If
   
   Unload frm
   
BEFORE_EXIT:
   If Not mcArrayAction Is Nothing Then Set mcArrayAction = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mcArrayAction Is Nothing Then Set mcArrayAction = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub MakeAction(pForm As frmEMSS809, pArrayAction As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim pData(CONST_COL_COUNT - 1) As String

   For i = 1 To pArrayAction.ItemCount
   
      If val(pArrayAction.data(i, CONST_CHK_BEFORE)) <> 0 Then
         
         pData(CONST_FLAG_NOT_DELETE) = "N"
         pData(CONST_NO) = mCArray.ItemCount + 1
         pData(CONST_DOH_NO) = pArrayAction.data(i, CONST_DOH_NO_BEFORE)
         pData(CONST_FLAG_EXCEED) = pArrayAction.data(i, CONST_FLAG_EXCEED_BEFORE)
         pData(CONST_FLAG_OFFICER_DISPOSAL) = pForm.gFLAG_OFFICER_DISPOSAL
         pData(CONST_REASON_DISPOSAL_NAME) = pForm.gREASON_DISPOSAL_NAME
         pData(CONST_OFFICER_OPINION) = pForm.gOFFICER_OPINION
         pData(CONST_OFFICER_NAME) = pForm.gOFFICER_NAME
         pData(CONST_OFFICER_DATE) = pForm.gOFFICER_DATE
         pData(CONST_CREATE_USER) = ""
         pData(CONST_CREATE_DATETIME) = ""
         pData(CONST_DOH_ID) = pArrayAction.data(i, CONST_DOH_ID_BEFORE)
         pData(CONST_JN2_ID) = pArrayAction.data(i, CONST_JN2_ID_BEFORE)
         pData(CONST_APPROVE_ID) = ""
         pData(CONST_REASON_DISPOSAL_ID) = pForm.gREASON_DISPOSAL_ID
         pData(CONST_FLAG_OFFICER_AFT_NAME) = ""
         pData(CONST_FLAG_OFFICER_AFT) = ""
         pData(CONST_ESTIMATE_VALUE) = pArrayAction.data(i, CONST_ESTIMATE_VALUE_BEFORE)
         pData(CONST_PRESENT_VALUE) = pArrayAction.data(i, CONST_PRESENT_VALUE_BEFORE)
         
         
         'FLAG_OFFICER_DISPOSAL = 'Y'  FLAG_EXCEED = 'N'     1 : ควรจำหน่าย ไม่เกิน X เท่า
         'FLAG_OFFICER_DISPOSAL = 'Y'  FLAG_EXCEED = 'Y'     2 : ควรจำหน่าย เกิน X เท่า
         'FLAG_OFFICER_DISPOSAL = 'N'     3 : ควรระงับ
         If Trim$(pData(CONST_FLAG_OFFICER_DISPOSAL)) = FLAG_Y And Trim$(pData(CONST_FLAG_EXCEED)) = FLAG_N Then
            pData(CONST_DISPOSAL_TYPE) = DISPOSAL_TYPE_NO_EXCEED
         ElseIf Trim$(pData(CONST_FLAG_OFFICER_DISPOSAL)) = FLAG_Y And Trim$(pData(CONST_FLAG_EXCEED)) = FLAG_Y Then
            pData(CONST_DISPOSAL_TYPE) = DISPOSAL_TYPE_EXCEED
         ElseIf Trim$(pData(CONST_FLAG_OFFICER_DISPOSAL)) = FLAG_N Then
            pData(CONST_DISPOSAL_TYPE) = DISPOSAL_TYPE_HOLD
         End If
         
         If Trim$(pData(CONST_FLAG_EXCEED)) = FLAG_Y Then
            pData(CONST_FLAG_EXCEED_NAME) = gConstFLAG_EXCEED_Y
         Else
            pData(CONST_FLAG_EXCEED_NAME) = gConstFLAG_EXCEED_N
         End If
         
         If Trim$(pData(CONST_FLAG_OFFICER_DISPOSAL)) = FLAG_Y Then
            pData(CONST_FLAG_OFFICER_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
         Else
            pData(CONST_FLAG_OFFICER_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
         End If
         
         mCArray.Add pData
         
     End If
     
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeAction")
   Err.Raise gErrhandler.LastErrNo, "MakeAction", gErrhandler.LastErrMsg
End Sub

Private Sub MakeEditData(pForm As frmEMSS809)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_COL_COUNT - 1) As String

   iRow = grdEX.RowIndex(grdEX.Row)
   pData(CONST_FLAG_OFFICER_DISPOSAL) = pForm.gFLAG_OFFICER_DISPOSAL
   pData(CONST_REASON_DISPOSAL_NAME) = pForm.gREASON_DISPOSAL_NAME
   pData(CONST_OFFICER_OPINION) = pForm.gOFFICER_OPINION
   pData(CONST_OFFICER_NAME) = pForm.gOFFICER_NAME
   pData(CONST_OFFICER_DATE) = pForm.gOFFICER_DATE
   pData(CONST_REASON_DISPOSAL_ID) = pForm.gREASON_DISPOSAL_ID
   pData(CONST_FLAG_EXCEED) = Trim$(mCArray.data(iRow, CONST_FLAG_EXCEED))
   pData(CONST_FLAG_OFFICER_AFT) = pForm.gFLAG_OFFICER_AFT
   pData(CONST_PRESENT_VALUE) = pForm.gPRESENT_VALUE
   
   'FLAG_OFFICER_DISPOSAL = 'Y'  FLAG_EXCEED = 'N'     1 : ควรจำหน่าย ไม่เกิน X เท่า
   'FLAG_OFFICER_DISPOSAL = 'Y'  FLAG_EXCEED = 'Y'     2 : ควรจำหน่าย เกิน X เท่า
   'FLAG_OFFICER_DISPOSAL = 'N'     3 : ควรระงับ
   If Trim$(pData(CONST_FLAG_OFFICER_AFT)) = FLAG_Y And Trim$(pData(CONST_FLAG_EXCEED)) = FLAG_N Then
      pData(CONST_DISPOSAL_TYPE) = DISPOSAL_TYPE_NO_EXCEED
   ElseIf Trim$(pData(CONST_FLAG_OFFICER_AFT)) = FLAG_Y And Trim$(pData(CONST_FLAG_EXCEED)) = FLAG_Y Then
      pData(CONST_DISPOSAL_TYPE) = DISPOSAL_TYPE_EXCEED
   ElseIf Trim$(pData(CONST_FLAG_OFFICER_AFT)) = FLAG_N Then
      pData(CONST_DISPOSAL_TYPE) = DISPOSAL_TYPE_HOLD
   End If
   
   If Trim$(pData(CONST_FLAG_OFFICER_DISPOSAL)) = FLAG_Y Then
      pData(CONST_FLAG_OFFICER_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
   Else
      pData(CONST_FLAG_OFFICER_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
   End If
    
   If Trim$(pData(CONST_FLAG_OFFICER_AFT)) = FLAG_Y Then
      pData(CONST_FLAG_OFFICER_AFT_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
   Else
      pData(CONST_FLAG_OFFICER_AFT_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
   End If
    
   mCArray.data(iRow, CONST_FLAG_OFFICER_DISPOSAL) = pData(CONST_FLAG_OFFICER_DISPOSAL)
   mCArray.data(iRow, CONST_REASON_DISPOSAL_NAME) = pData(CONST_REASON_DISPOSAL_NAME)
   mCArray.data(iRow, CONST_OFFICER_OPINION) = pData(CONST_OFFICER_OPINION)
   mCArray.data(iRow, CONST_OFFICER_NAME) = pData(CONST_OFFICER_NAME)
   mCArray.data(iRow, CONST_OFFICER_DATE) = pData(CONST_OFFICER_DATE)
   mCArray.data(iRow, CONST_REASON_DISPOSAL_ID) = pData(CONST_REASON_DISPOSAL_ID)
   mCArray.data(iRow, CONST_DISPOSAL_TYPE) = pData(CONST_DISPOSAL_TYPE)
   mCArray.data(iRow, CONST_FLAG_OFFICER_DISPOSAL_NAME) = pData(CONST_FLAG_OFFICER_DISPOSAL_NAME)
   mCArray.data(iRow, CONST_FLAG_OFFICER_AFT) = pData(CONST_FLAG_OFFICER_AFT)
   mCArray.data(iRow, CONST_FLAG_OFFICER_AFT_NAME) = pData(CONST_FLAG_OFFICER_AFT_NAME)
   mCArray.data(iRow, CONST_PRESENT_VALUE) = Format_Number(pData(CONST_PRESENT_VALUE), 2, True)
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeEditData")
   Err.Raise gErrhandler.LastErrNo, "MakeEditData", gErrhandler.LastErrMsg
End Sub



Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim Errcode As Long
   Dim sData As String
   Dim blnFlagApprove As Boolean

   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData(Errcode, blnFlagApprove) Then GoTo BEFORE_EXIT
   Call Enbled_Command(Errcode)
   Call LockScreenDisPlay(False)
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.enabled Then grdEX.SetFocus
   Else
      If cmdAdd.enabled Then cmdAdd.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sData As String
Dim iRow As Long
   If mCArray.ItemCount > 0 Then
       sData = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO))
       If MsgBox("ต้องการรอพิจารณาใหม่" & vbNewLine & "หมายเลขเครื่องจักรกล " & sData & " หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
       iRow = grdEX.RowIndex(grdEX.Row)
       If Not Delete_ToDB Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount = 0 Then
            Call Enbled_Command(RET_DATA_NOT_FOUND)
         Else
           grdEX.Row = iRow
         End If
       mLock.UnlockUI
       If grdEX.enabled Then grdEX.SetFocus
       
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
Dim frm As frmEMSS809
Dim iRow As Long

If mCArray.ItemCount > 0 Then
   iRow = grdEX.RowIndex(grdEX.Row)
   Set frm = New frmEMSS809
   frm.gCase = edit
   frm.gFLAG_OFFICER_DISPOSAL = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_OFFICER_DISPOSAL))
   frm.gREASON_DISPOSAL_NAME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REASON_DISPOSAL_NAME))
   frm.gOFFICER_OPINION = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_OFFICER_OPINION))
   frm.gOFFICER_NAME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_OFFICER_NAME))
   frm.gOFFICER_DATE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_OFFICER_DATE))
   frm.gREASON_DISPOSAL_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REASON_DISPOSAL_ID))
   frm.gFLAG_OFFICER_AFT = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_OFFICER_AFT))
   frm.gPRESENT_VALUE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRESENT_VALUE))
   
   Load frm
   If frm.gCanCelLoadForm Then Unload frm: GoTo BEFORE_EXIT
'   mScreenMode.Mode = Edit
'   Call bSetUI(mScreenMode.Mode)
'    If CheckFlagOrgCenter Then
'      cmdEdit.Enabled = cBoolTag(cmdEdit.Tag)     'True
'    Else
'      cmdEdit.Enabled = False
'    End If
   frm.show vbModal
   If frm.gConfirmOK Then
      Call MakeEditData(frm)
      If Not Update_ToDB Then GoTo BEFORE_EXIT
      mCGridEx.Rebind
   End If
   Unload frm
   
   mLock.UnlockUI
   grdEX.Row = iRow
   If grdEX.enabled Then grdEX.SetFocus
End If

BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

Call ShowPopUpOrg_Addresss(MskAddress)
  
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gAMPHUR_LEVEL = "Y"
frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS808
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   txtDesc.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
   frmEMSS829.show 1
End Sub

Private Function ChcekDataBeforeSave() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim blnNotFlag As Boolean

ChcekDataBeforeSave = False

If mCArray.ItemCount = 0 Then
   Call GetResMsg(0, GetMsg(Require_Check_InGrid, "เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

blnNotFlag = False
For i = 1 To mCArray.ItemCount
   If Trim$(mCArray.data(i, CONST_FLAG_NOT_DELETE)) <> FLAG_Y Then
      blnNotFlag = True
      Exit For
   End If
Next

If Not blnNotFlag Then
   Call GetResMsg(0, "กรุณาเลือกเครื่องจักรกล เนื่องจากไม่พบเครื่องจักรกลตัวใหม่" & vbNewLine & "ที่จะพิจารณาเสนออนุมัติ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

ChcekDataBeforeSave = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChcekDataBeforeSave")
   Err.Raise gErrhandler.LastErrNo, "ChcekDataBeforeSave", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim Errcode As Long
   Dim sData As String
   Dim blnFlagApprove As Boolean
   
   If mScreenMode.Mode = Add Then
      If Not ChcekDataBeforeSave Then GoTo BEFORE_EXIT
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      'If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData(Errcode, blnFlagApprove) Then GoTo BEFORE_EXIT
   If blnFlagApprove Then
      sData = "ปี " & txtYear.Text & ",ครั้งที่ " & txtSequnce.Text & " อนุมัติแล้ว กรุณาเปลี่ยนเงื่อนไข " & vbNewLine & " เพื่อทำการเสนอในครั้งใหม่"
      Call GetResMsg(0, sData, , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   Call Enbled_Command(Errcode)
   Call LockScreenDisPlay(False)
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.enabled Then grdEX.SetFocus
   Else
      If cmdAdd.enabled Then cmdAdd.SetFocus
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

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long, lngCount As Long
Dim in_BUDGET_YEAR As String, in_TIMES_NO As String
Dim in_DOH_ID As String, in_JN2_ID As String
Dim in_DISPOSAL_TYPE As String, in_FLAG_EXCEED As String
Dim in_FLAG_OFFICER_DISPOSAL As String, in_REASON_DISPOSAL_ID As String
Dim in_OFFICER_OPINION As String, in_OFFICER_NAME As String
Dim in_OFFICER_DATE As String, in_JN1_ORG_ID As String
Dim in_FLAG_OFFICER_AFT As String
Dim in_PRESENT_VALUE As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String

Insert_ToDB = False

in_BUDGET_YEAR = Trim$(txtYear.Text)
in_TIMES_NO = Trim$(txtSequnce.Text)
in_JN1_ORG_ID = Trim$(MskAddress.tag)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN1_ORG_ID", in_JN1_ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
lngCount = 0
For i = 1 To mCArray.ItemCount
   If Trim$(mCArray.data(i, CONST_FLAG_NOT_DELETE)) <> FLAG_Y Then
      in_DOH_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
      in_JN2_ID = Trim$(mCArray.data(i, CONST_JN2_ID))
      in_DISPOSAL_TYPE = Trim$(mCArray.data(i, CONST_DISPOSAL_TYPE))
      in_FLAG_EXCEED = Trim$(mCArray.data(i, CONST_FLAG_EXCEED))
      in_FLAG_OFFICER_DISPOSAL = Trim$(mCArray.data(i, CONST_FLAG_OFFICER_DISPOSAL))
      in_REASON_DISPOSAL_ID = Trim$(mCArray.data(i, CONST_REASON_DISPOSAL_ID))
      in_OFFICER_OPINION = Trim$(mCArray.data(i, CONST_OFFICER_OPINION))
      in_OFFICER_NAME = Trim$(mCArray.data(i, CONST_OFFICER_NAME))
      in_OFFICER_DATE = DateDMY2YMD(Trim$(mCArray.data(i, CONST_OFFICER_DATE)))
      in_FLAG_OFFICER_AFT = Trim$(mCArray.data(i, CONST_FLAG_OFFICER_DISPOSAL))
      in_PRESENT_VALUE = Format_Number(Trim$(mCArray.data(i, CONST_PRESENT_VALUE)), 2, False)
            
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", in_DOH_ID, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN2_ID", in_JN2_ID, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_OFFICER_DISPOSAL", in_FLAG_OFFICER_DISPOSAL, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "REASON_DISPOSAL_ID", in_REASON_DISPOSAL_ID, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "OFFICER_OPINION", in_OFFICER_OPINION, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "OFFICER_NAME", in_OFFICER_NAME, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "OFFICER_DATE", in_OFFICER_DATE, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_OFFICER_AFT", in_FLAG_OFFICER_AFT, lngCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRESENT_VALUE", in_PRESENT_VALUE, lngCount) Then GoTo BEFORE_EXIT
      lngCount = lngCount + 1
   End If
Next

If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngCount)) Then GoTo BEFORE_EXIT
mServiceName = "E8_InsEquipPresent"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_ADD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Or val(sData) = RET_INVALID_PRECONDITION Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, sThaiDetail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, sThaiDetail), sData, vbCritical, MSG_TITLE_CRITICAL)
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
Dim i As Long
Dim in_APPROVE_ID As String, in_JN2_ID As String
Dim in_DISPOSAL_TYPE As String, in_DOH_ID As String
Dim in_FLAG_OFFICER_DISPOSAL As String, in_REASON_DISPOSAL_ID As String
Dim in_OFFICER_OPINION As String, in_OFFICER_NAME As String
Dim in_OFFICER_DATE As String, in_FLAG_OFFICER_AFT As String
Dim in_PRESENT_VALUE As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String

Update_ToDB = False

i = grdEX.RowIndex(grdEX.Row)
in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
in_DISPOSAL_TYPE = Trim$(mCArray.data(i, CONST_DISPOSAL_TYPE))
in_FLAG_OFFICER_DISPOSAL = Trim$(mCArray.data(i, CONST_FLAG_OFFICER_DISPOSAL))
in_REASON_DISPOSAL_ID = Trim$(mCArray.data(i, CONST_REASON_DISPOSAL_ID))
in_OFFICER_OPINION = Trim$(mCArray.data(i, CONST_OFFICER_OPINION))
in_OFFICER_NAME = Trim$(mCArray.data(i, CONST_OFFICER_NAME))
in_OFFICER_DATE = DateDMY2YMD(Trim$(mCArray.data(i, CONST_OFFICER_DATE)))
in_FLAG_OFFICER_AFT = Trim$(mCArray.data(i, CONST_FLAG_OFFICER_AFT))
in_PRESENT_VALUE = Format_Number(Trim$(mCArray.data(i, CONST_PRESENT_VALUE)), 2, False)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_OFFICER_DISPOSAL", in_FLAG_OFFICER_DISPOSAL) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "REASON_DISPOSAL_ID", in_REASON_DISPOSAL_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "OFFICER_OPINION", in_OFFICER_OPINION) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "OFFICER_NAME", in_OFFICER_NAME) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "OFFICER_DATE", in_OFFICER_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_OFFICER_AFT", in_FLAG_OFFICER_AFT) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "PRESENT_VALUE", in_PRESENT_VALUE) Then GoTo BEFORE_EXIT

mServiceName = "E8_UpdEquipPresent"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, sThaiDetail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sThaiDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sThaiDetail) > 0 Then
      gDetail = sData
      MsgBox sThaiDetail, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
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
Dim i As Long
Dim in_APPROVE_ID As String
Dim in_DOH_ID As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String

Delete_ToDB = False


in_APPROVE_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_APPROVE_ID))
in_DOH_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID))
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_DelEquipPresent"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

If val(sData) = RET_DATA_NOT_FOUND Or val(sData) = RET_INVALID_PRECONDITION Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, sThaiDetail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, sThaiDetail), sData, vbCritical, MSG_TITLE_CRITICAL)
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long
Dim sData As String
Dim blnFlagApprove As Boolean
If cmdSelect.tag = command_Select Then  ' แสดงข้อมูล

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not GetDefineAge Then GoTo BEFORE_EXIT
   If Not GetDefineTimes Then GoTo BEFORE_EXIT
   If Not LoadData(Errcode, blnFlagApprove) Then GoTo BEFORE_EXIT
   If blnFlagApprove Then
      sData = "ปี " & txtYear.Text & ",ครั้งที่ " & txtSequnce.Text & " อนุมัติแล้ว กรุณาเปลี่ยนเงื่อนไข " & vbNewLine & " เพื่อทำการเสนอในครั้งใหม่"
      Call GetResMsg(0, sData, , vbInformation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
      Call Change_CmdSelect(command_Clear)
      GoTo BEFORE_EXIT
   End If
   
'   If Errcode = RET_DATA_NOT_FOUND Then
'      Call GetResMsg(0, "เงื่อนไขที่เลือก ยังไม่เคยพิจารณาเสนอ " & vbNewLine & "กรุณาเพิ่มรายการเครื่องจักรกลเพื่อเสนออนุมัติ", , vbInformation, MSG_TITLE_INFORMATION)
'   End If
   Call Enbled_Command(Errcode)
   Call LockScreenDisPlay(False)
   Call Change_CmdSelect(command_Clear)
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.enabled Then grdEX.SetFocus
   Else
      If cmdAdd.enabled Then cmdAdd.SetFocus
   End If
Else  ' Clear ข้อมูล
   mCArray.Clear
   mCGridEx.Rebind
   txtYear.Text = ""
   txtSequnce.Text = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
         MskAddress.Text = gConstOrgAddressFormat
         MskAddress.tag = ""
         txtDesc.Text = ""
   End If
   Call LockScreenDisPlay(True)
   Call Enbled_Command(RET_DATA_NOT_FOUND)
   cmdAdd.enabled = False
   Call Change_CmdSelect(command_Select)
   Call CheckBugetEquipType
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus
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

Private Function GetDefineTimes() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String, sTime_No As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineTimes = False


sYear = Trim$(txtYear.Text)
sTime_No = Trim$(txtSequnce.Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTime_No) Then GoTo BEFORE_EXIT

If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_GetDefineTimes"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "ครั้งที่พิจารณาเสนอ" & vbNewLine & "กรุณากำหนดครั้งที่พิจารณาเสนอก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

GetDefineTimes = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineTimes")
   Err.Raise gErrhandler.LastErrNo, "GetDefineTimes", gErrhandler.LastErrMsg
End Function

Private Function GetDefineAge() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineAge = False


sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetDefineAge"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

GetDefineAge = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineAge")
   Err.Raise gErrhandler.LastErrNo, "GetDefineAge", gErrhandler.LastErrMsg
End Function

Private Sub LockScreenDisPlay(ByVal blnLock As Boolean)
On Error GoTo ErrHandle

fraSearch.enabled = blnLock
cmdFind.enabled = blnLock


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
   Err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
ValidateData = False

'If Trim$(txtYear.Text) = "" Then
'   Call GetResMsg(0, GetMsg(Missing_Data, "ประจำปีงบประมาณ [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   txtYear.SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
End If

If Trim$(txtSequnce.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtSequnce.SetFocus
   GoTo BEFORE_EXIT
Else

   If Not CheckNumberFloating(txtSequnce.Text, "99") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่", " [ตัวเลขไม่เกิน 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSequnce.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
End If
If Not Validate_MskOrgAddress(MskAddress, True, "หน่วยงาน") Then
   mLock.UnlockUI
   If MskAddress.enabled Then MskAddress.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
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

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT
mServiceName = "E1_GetOrg"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Sub Enbled_Command(ByVal Errcode As Long)
On Error GoTo ErrHandle

If Errcode = RET_DATA_NOT_FOUND Then
   If CheckFlagOrgCenter Then
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
   Else
      cmdAdd.enabled = False
   End If
   cmdEdit.enabled = False
   cmdDelete.enabled = False
Else
   If CheckFlagOrgCenter Then
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)     'True
      cmdEdit.enabled = cBoolTag(cmdEdit.tag)  ' True
      cmdDelete.enabled = cBoolTag(cmdDelete.tag)  'True
   Else
      cmdAdd.enabled = False
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Enbled_Command")
   Err.Raise gErrhandler.LastErrNo, "Enbled_Command", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    Call HideMainMenu(True)
  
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

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSS808 Is Nothing Then Set frmEMSS808 = Nothing
   Call ShowMainMenu(True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   mCheckSelect = Trim$(cmdSelect.tag)
   
   Call bSetUI(mScreenMode.Mode)
   Call InitialGrid
   Call InitFormatStyles
   Call Change_CmdSelect(command_Select)
   Call CheckBugetEquipType
'   Frame2.BackColor = COLOR_TAB_PANEL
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
    cmdSelect.tag = gE8_CMD_SERACH  ' ค้นหา
    cmdAdd.tag = gE8_CMD_ADD    ' พิจารณาเสนอ
    cmdEdit.tag = gE8_CMD_EDIT  ' แก้ไขพิจารณาเสนอ
    cmdDelete.tag = gE8_CMD_DELETE ' รอพิจารณาเสนอ
'    Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function


Private Sub CheckBugetEquipType()
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
      MskAddress.Text = gUser.Org_Code + "-" + gUser.Org_SubCode
      txtDesc.Text = gUser.Org_Name
      MskAddress.enabled = False
      cmdFind.enabled = False
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckBugetEquipType")
   Err.Raise gErrhandler.LastErrNo, "CheckBugetEquipType", gErrhandler.LastErrMsg
End Sub

Private Sub InitFormatStyles()
On Error GoTo ErrHandle
Dim fscustom As JSFormatStyle

  Set fscustom = grdEX.FormatStyles.Add("Cancel")
      'fscustom.ForeColor = vbRed
      fscustom.BackColor = &HE2D9BA
  Set fscustom = grdEX.FormatStyles.Add("Normal")
      fscustom.ForeColor = vbBlack
      fscustom.BackColor = vbWhite
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitFormatStyles")
   Err.Raise gErrhandler.LastErrNo, "InitFormatStyles", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef Errcode As Long, ByRef blnFlagApprove As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String, sTIMES_NO As String, sORG_ID As String
Dim mServiceName As String
blnFlagApprove = False
LoadData = False
mCArray.Clear
mCGridEx.DataClear

sYear = Trim$(txtYear.Text)
sORG_ID = Trim(MskAddress.tag)
sTIMES_NO = Trim$(txtSequnce.Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN1_ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTIMES_NO) Then GoTo BEFORE_EXIT

mServiceName = "E8_LstEquipPresent"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = True
   Errcode = RET_DATA_NOT_FOUND
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_DUPLICATE_DATA Then
   blnFlagApprove = True
   mCGridEx.Rebind
   LoadData = True
   Errcode = RET_DUPLICATE_DATA
   'GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
   
   pData(CONST_FLAG_STATUS) = SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
   
   If i = 0 Then
      If Trim$(pData(CONST_FLAG_STATUS)) = "A" Or Trim$(pData(CONST_FLAG_STATUS)) = "C" Then
         blnFlagApprove = True
      End If
   End If
   
   pData(CONST_FLAG_NOT_DELETE) = FLAG_Y
   pData(CONST_NO) = i + 1
   pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i), True)
   pData(CONST_FLAG_EXCEED) = SASDGetValue_Array(gSaSc, rcode, "FLAG_EXCEED", i)
   pData(CONST_FLAG_OFFICER_DISPOSAL) = SASDGetValue_Array(gSaSc, rcode, "FLAG_OFFICER_DISPOSAL", i)
   pData(CONST_REASON_DISPOSAL_NAME) = SASDGetValue_Array(gSaSc, rcode, "REASON_DISPOSAL_NAME", i)
   pData(CONST_OFFICER_OPINION) = SASDGetValue_Array(gSaSc, rcode, "OFFICER_OPINION", i)
   pData(CONST_OFFICER_NAME) = SASDGetValue_Array(gSaSc, rcode, "OFFICER_NAME", i)
   pData(CONST_OFFICER_DATE) = SASDGetValue_Array(gSaSc, rcode, "OFFICER_DATE", i)
   pData(CONST_CREATE_USER) = SASDGetValue_Array(gSaSc, rcode, "CREATE_USER", i)
   pData(CONST_CREATE_DATETIME) = SASDGetValue_Array(gSaSc, rcode, "CREATE_DATETIME", i)
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
   pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_ID", i)
   pData(CONST_DISPOSAL_TYPE) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_TYPE", i)
   pData(CONST_REASON_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, rcode, "REASON_DISPOSAL_ID", i)
   pData(CONST_FLAG_OFFICER_AFT) = SASDGetValue_Array(gSaSc, rcode, "FLAG_OFFICER_AFT", i)
   pData(CONST_ESTIMATE_VALUE) = SASDGetValue_Array(gSaSc, rcode, "ESTIMATE_VALUE", i)
   pData(CONST_ESTIMATE_VALUE) = Format_Number(pData(CONST_ESTIMATE_VALUE), 2, True)
   pData(CONST_PRESENT_VALUE) = SASDGetValue_Array(gSaSc, rcode, "PRESENT_VALUE", i)
   pData(CONST_PRESENT_VALUE) = Format_Number(pData(CONST_PRESENT_VALUE), 2, True)
   
   
   If Trim$(pData(CONST_FLAG_EXCEED)) = FLAG_Y Then
      pData(CONST_FLAG_EXCEED_NAME) = gConstFLAG_EXCEED_Y
   Else
      pData(CONST_FLAG_EXCEED_NAME) = gConstFLAG_EXCEED_N
   End If
   
   If Trim$(pData(CONST_FLAG_OFFICER_DISPOSAL)) = FLAG_Y Then
      pData(CONST_FLAG_OFFICER_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
   Else
      pData(CONST_FLAG_OFFICER_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
   End If
   
   pData(CONST_OFFICER_DATE) = ThaiDate(pData(CONST_OFFICER_DATE), True)
   pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME), True)
   
   If Trim$(pData(CONST_FLAG_OFFICER_AFT)) = FLAG_Y Then
      pData(CONST_FLAG_OFFICER_AFT_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
   Else
      pData(CONST_FLAG_OFFICER_AFT_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
   End If
   
   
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

Private Function LoadData_Before(ByRef Errcode As Long, ByRef mcArrayAction As CgrdArray) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String, sTIMES_NO As String, sORG_ID As String
Dim mServiceName As String
Dim dblCalculate As Double
Dim lngResult As Long
mcArrayAction.Clear
LoadData_Before = False

sYear = Trim$(txtYear.Text)
sORG_ID = Trim(MskAddress.tag)
sTIMES_NO = Trim$(txtSequnce.Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTIMES_NO) Then GoTo BEFORE_EXIT

mServiceName = "E8_LstEquipBeforePresent"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, "เครื่องจักรกลที่จะทำการพิจารณา"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT_BEFORE - 1) As String

For i = 0 To Rowcount - 1

   pData(CONST_DOH_ID_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_JN2_ID_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
   lngResult = mCArray.FindItem(CONST_DOH_ID, Trim$(pData(CONST_DOH_ID_BEFORE)))
   If lngResult <> 0 Then GoTo STEP_OUT   '  มีอยู่แล้วไม่แสดง
   
   pData(CONST_CHK_BEFORE) = "0" ' เลือก
   pData(CONST_DOH_NO_BEFORE) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i), True) 'รหัสเครื่องจักร
   pData(CONST_DOH_MAKE_MODEL_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "DOH_MAKE_MODEL", i) 'ยี่ห้อ + รุ่น
   pData(CONST_CHASSIS_NUM_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "CHASSIS_NUM", i) 'คัสซีส์
   pData(CONST_LIFE_DOH_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "LIFE_DOH", i) 'อา่ยุใช้งานจริงของเครื่องจักร
   pData(CONST_EXCEED_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "EXCEED", i) 'จำนวนเท่่า
   pData(CONST_ECO_LIFE_DOH_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "ECO_LIFE_DOH", i) 'อายุมาตรฐาน
   pData(CONST_ESTIMATE_VALUE_BEFORE) = SASDGetValue_Array(gSaSc, rcode, "ESTIMATE_VALUE", i)
   pData(CONST_ESTIMATE_VALUE_BEFORE) = Format_Number(pData(CONST_ESTIMATE_VALUE_BEFORE), 2, True)
   pData(CONST_PRESENT_VALUE_BEFORE) = pData(CONST_ESTIMATE_VALUE_BEFORE)
   pData(CONST_INCOME_DOH) = SASDGetValue_Array(gSaSc, rcode, "REPL_DOH_NO", i)
   
   ' ผิด เกิน = ECO_LIFE_DOH < (LIFE_DOH * EXCEED)
   ' ผิด ไม่เกิน = ECO_LIFE_DOH >= (LIFE_DOH * EXCEED)
   
   '   เกิน = LIFE_DOH > (ECO_LIFE_DOH * EXCEED)
 '     ไม่เกิน = LIFE_DOH <= (ECO_LIFE_DOH * EXCEED)
 
   dblCalculate = val(pData(CONST_ECO_LIFE_DOH_BEFORE)) * val(pData(CONST_EXCEED_BEFORE))
   If val(pData(CONST_LIFE_DOH_BEFORE)) > dblCalculate Then
      pData(CONST_FLAG_EXCEED_BEFORE) = FLAG_Y
   ElseIf val(pData(CONST_LIFE_DOH_BEFORE)) <= dblCalculate Then
      pData(CONST_FLAG_EXCEED_BEFORE) = FLAG_N
   End If
      
   If Trim$(pData(CONST_FLAG_EXCEED_BEFORE)) = FLAG_Y Then
      pData(CONST_FLAG_EXCEED_NAME_BEFORE) = gConstFLAG_EXCEED_Y
   Else
      pData(CONST_FLAG_EXCEED_NAME_BEFORE) = gConstFLAG_EXCEED_N
   End If
   
   mcArrayAction.Add pData
  
STEP_OUT:
  '=== มีอยู่แล้วไม่ แสดง
Next


LoadData_Before = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Before")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Before", gErrhandler.LastErrMsg
End Function

Private Sub Change_CmdSelect(ByVal sType As sTypeCommand)
On Error GoTo ErrHandle

cmdSelect.tag = sType
If sType = command_Select Then
   cmdSelect.Caption = "แสดงข้อมูล"
Else
   cmdSelect.Caption = "เปลี่ยนเงื่อนไข"
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_CmdSelect")
   Err.Raise gErrhandler.LastErrNo, "Change_CmdSelect", gErrhandler.LastErrMsg
End Sub


Private Sub InitialGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เกิน/ไม่เกิน อายุ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พิจารณาเสนอ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผล", 4, jgexAlignLeft)
If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then 'นอกเงินทุน
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็นคณะอนุกรรมการฯ", 0, jgexAlignCenter, , , False)
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็นคณะอนุกรรมการฯ", 3, jgexAlignCenter)
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็นเจ้าหน้าที่", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเจ้าหน้าที่", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่พิจารณา", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึกความเห็น", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกความเห็น", 3, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_EXCEED", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_OFFICER_DISPOSAL", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_TYPE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REASON_DISPOSAL_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_NOT_DELETE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_OFFICER_AFT", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าตาม จน.2", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าตาม อนุกรรมการ", 2, jgexAlignRight)

m_TotalWidth = 19
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
grdEX.AllowDelete = True
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
mCGridEx.NotOverideRowFormat = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As Control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
       
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDesc.name Then
                  UI.Locked = False
                  UI.TabStop = True
                  'UI.Text = ""
                  'UI.Tag = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is Frame Then
               If UI.name = fraSearch.name Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = MskAddress.name Then
                  'UI.Text = gConstOrgAddressFormat
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSelect.name Then
                  If CheckFlagOrgCenter Then
                     UI.enabled = cBoolTag(mCheckSelect)     'True
                  Else
                     UI.enabled = False
                  End If
                  UI.Visible = True
               ElseIf UI.name = cmdExit.name Or UI.name = cmdFind.name Then
                  UI.enabled = True
                  UI.Visible = True
               ElseIf UI.name = cmdDelete.name Or UI.name = cmdEdit.name Or UI.name = cmdAdd.name Then
                  UI.enabled = False
                  UI.Visible = True
               Else
                  UI.enabled = False
                  UI.Visible = False
               End If
            End If
         Next
         
         
      Case Enum_ScrMode.Add
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDesc.name Then
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is Frame Then
               If UI.name = fraSearch.name Then
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = MskAddress.name Then
                  'UI.Text = gConstOrgAddressFormat
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Then
                  If CheckFlagOrgCenter Then
                     UI.enabled = cBoolTag(UI.tag)  'True
                  Else
                     UI.enabled = False
                  End If
                  UI.Visible = True
               ElseIf UI.name = cmdSave.name Or UI.name = cmdCancel.name Then
                  UI.enabled = True
                  UI.Visible = True
               ElseIf UI.name = cmdSelect.name Or UI.name = cmdFind.name Then
                  UI.enabled = False
                  UI.Visible = True
               Else
                  UI.enabled = False
                  UI.Visible = False
               End If
            End If
         Next
         
      Case Enum_ScrMode.edit

         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDesc.name Then
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is Frame Then
               If UI.name = fraSearch.name Then
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = MskAddress.name Then
                  'UI.Text = gConstOrgAddressFormat
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdEdit.name Then
                  If CheckFlagOrgCenter Then
                     UI.enabled = cBoolTag(UI.tag)  'True
                  Else
                     UI.enabled = False
                  End If
                  UI.Visible = True
               ElseIf UI.name = cmdSave.name Or UI.name = cmdCancel.name Then
                  UI.enabled = True
                  UI.Visible = True
               ElseIf UI.name = cmdSelect.name Or UI.name = cmdFind.name Then
                  UI.enabled = False
                  UI.Visible = True
               Else
                  UI.enabled = False
                  UI.Visible = False
               End If
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub grdEX_BeforeDeleteEX(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


If Trim$(mCArray.data(RowIndex, CONST_FLAG_NOT_DELETE)) = FLAG_Y Then
   Cancel = True
Else
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "หมายเลขเครื่องจักรกล " & grdEX.value(CONST_DOH_NO + 1) & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      Cancel = True
      GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_BeforeDeleteEX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo ErrHandle


If Trim$(mCArray.data(RowBuffer.RowIndex, CONST_FLAG_NOT_DELETE)) = FLAG_Y Then
   RowBuffer.RowStyle = "Cancel"
End If



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_Change()
On Error GoTo ErrHandle


txtDesc.Text = ""
mCArray.Clear
mCGridEx.Rebind


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(MskAddress)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSequnce_Change()
On Error GoTo ErrHandle


mCArray.Clear
mCGridEx.Rebind


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSequnce_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSequnce_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtSequnce)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSequnce_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle


mCArray.Clear
mCGridEx.Rebind


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

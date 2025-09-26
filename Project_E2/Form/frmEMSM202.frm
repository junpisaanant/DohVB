VERSION 5.00
Begin VB.Form frmEMSM202 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7335
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   7335
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdS_Exit 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9845
      TabIndex        =   17
      Top             =   6615
      Width           =   1815
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   6225
      Index           =   0
      Left            =   60
      TabIndex        =   19
      Top             =   60
      Width           =   11600
      Begin VB.CommandButton cmdRentEquipSplitOrg 
         Caption         =   "สืบค้นค่าเช่าเครื่องจักรกล แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
         Height          =   495
         Left            =   5910
         TabIndex        =   20
         Top             =   5160
         Width           =   4110
      End
      Begin VB.CommandButton cmdTransNoReturn 
         Caption         =   "สืบค้นการโอนย้ายที่ยังไม่โอนกลับ"
         Height          =   495
         Left            =   1650
         TabIndex        =   2
         Top             =   1560
         Width           =   4110
      End
      Begin VB.CommandButton cmdRentBond 
         Caption         =   "สืบค้นสัญญาเช่าที่อยู่ระหว่างผูกพันสัญญา"
         Height          =   495
         Left            =   5910
         TabIndex        =   15
         Top             =   3960
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_NoRentEC1 
         Caption         =   "สืบค้นเครื่องจักรกลที่บันทึก EC1 ไม่ครบตามสัญญาเช่า / ใบขอใช้รถ"
         Height          =   495
         Left            =   5910
         TabIndex        =   11
         Top             =   1560
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_CalRent 
         Caption         =   "สืบค้นชั่วโมงการปฏิบัติงานสะสมและรายได้สะสม"
         Height          =   495
         Left            =   5910
         TabIndex        =   12
         Top             =   2160
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_CurrRentRate 
         Caption         =   "สืบค้นอัตราค่าเช่า ตามวันที่ระบุ"
         Height          =   495
         Left            =   5910
         TabIndex        =   13
         Top             =   2760
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Sent_Rent 
         Caption         =   " สืบค้นการคำนวณค่าเช่าส่งฝ่ายบัญชี"
         Height          =   495
         Left            =   5910
         TabIndex        =   14
         Top             =   3360
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Renter 
         Caption         =   "สืบค้นทะเบียนผู้เช่า"
         Height          =   495
         Left            =   5910
         TabIndex        =   16
         Top             =   4560
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Rent 
         Caption         =   "สืบค้นการสรุปข้อมูลสถิติเช่า/ใช้ ของศูนย์เครื่องจักรกล"
         Height          =   495
         Left            =   5910
         TabIndex        =   10
         Top             =   960
         Width           =   4110
      End
      Begin VB.CommandButton cmdStatus_Daily 
         Caption         =   "สืบค้นเครื่องจักรกลสถานะว่าง รายวัน / รายชั่วโมง"
         Height          =   495
         Left            =   1650
         TabIndex        =   8
         Top             =   5160
         Width           =   4110
      End
      Begin VB.CommandButton cmdEC1withoutRent 
         Caption         =   "สืบค้นบันทึกการปฏิบัติงานที่ไม่มีสัญญาเช่า"
         Height          =   495
         Left            =   1650
         TabIndex        =   4
         Top             =   2760
         Width           =   4110
      End
      Begin VB.CommandButton cmdGenRate 
         Caption         =   "สืบค้นข้อมูลหลักบัญชีอัตราค่าเช่าเครื่องจักรกล"
         Height          =   495
         Left            =   5910
         TabIndex        =   9
         Top             =   360
         Width           =   4110
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นวันที่เช่า/ใช้เครื่องจักรกล"
         Height          =   495
         Left            =   1650
         TabIndex        =   0
         Top             =   360
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Move 
         Caption         =   "สืบค้นการโอนย้ายระหว่างศูนย์เครื่องจักรกล"
         Height          =   495
         Left            =   1650
         TabIndex        =   1
         Top             =   960
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Rent_Cancel 
         Caption         =   "สืบค้นประวัติการขอเลิกเช่าเครื่องจักรกล"
         Height          =   495
         Left            =   1650
         TabIndex        =   6
         Top             =   3960
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Revenue 
         Caption         =   "สืบค้นรายได้จากการเช่าเครื่องจักรกล"
         Height          =   495
         Left            =   1650
         TabIndex        =   3
         Top             =   2160
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Status 
         Caption         =   "สืบค้นเครื่องจักรกลสถานะว่าง รายเดือน / รายสัปดาห์"
         Height          =   495
         Left            =   1650
         TabIndex        =   7
         Top             =   4560
         Width           =   4110
      End
      Begin VB.CommandButton cmdS_Location_Rent 
         Caption         =   "สืบค้นวันที่เริ่มเช่าเครื่องจักรกล"
         Height          =   495
         Left            =   1650
         TabIndex        =   5
         Top             =   3360
         Width           =   4110
      End
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   60
      TabIndex        =   18
      Top             =   0
      Width           =   3975
   End
   Begin VB.Image imgBorderRight 
      Height          =   8745
      Left            =   11970
      Stretch         =   -1  'True
      Top             =   390
      Width           =   150
   End
End
Attribute VB_Name = "frmEMSM202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM202"
Private Const SCREEN_ID = "EMSM202"
Private SCREEN_NO As String
Private Const TITLE_NAME = "เมนูการสืบค้น"
Private mFromLoad As Boolean


Private Sub cmdEC1withoutRent_Click()
   Call Openform_Child(frmEMSS248, frmMain.hwnd, True)
End Sub

Private Sub cmdGenRate_Click()
   Call Openform_Child(frmEMSS245, frmMain.hwnd, True)
End Sub

Private Sub cmdRentBond_Click()
   Call Openform_Child(frmEMSS226, frmMain.hwnd, True)
End Sub

Private Sub cmdRentEquipSplitOrg_Click()
Call Openform_Child(frmEMSS290, frmMain.hwnd, True)
End Sub

Private Sub cmdS_CalRent_Click()
   Call Openform_Child(frmEMSS270, frmMain.hwnd, True)
End Sub

Private Sub cmdS_CurrRentRate_Click()
   Call Openform_Child(frmEMSS271, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Ec1_Click()
   Call Openform_Child(frmEMSS221, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Exit_Click()
   Unload Me
End Sub

Private Sub cmdS_Location_ower_Click()
   Call Openform_Child(frmEMSS217, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Location_Rent_Click()
   Call Openform_Child(frmEMSS218, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Move_Click()
   Call Openform_Child(frmEMSS215, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Rate_Click()
   Call Openform_Child(frmEMSS222, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Rate_ind_Click()
   Call Openform_Child(frmEMSS223, frmMain.hwnd, True)
End Sub

Private Sub cmdS_NoRentEC1_Click()
   Call Openform_Child(frmEMSS269, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Rent_Cancel_Click()
   Call Openform_Child(frmEMSS219, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Rent_Infor_Click()
   Call Openform_Child(frmEMSS224, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Rent_Click()
   Call Openform_Child(frmEMSS268, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Renter_Click()
   Call Openform_Child(frmEMSS288, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Revenue_Click()
   Call Openform_Child(frmEMSS216, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Sent_Rent_Click()
   Call Openform_Child(frmEMSS283, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Status_Click()
   Call Openform_Child(frmEMSS220, frmMain.hwnd, True)
End Sub

Private Sub cmdSearch_Click()
   Call Openform_Child(frmEMSS213, frmMain.hwnd, True)
End Sub
Private Sub cmdS_Contract_Click()
   Call Openform_Child(frmEMSS214, frmMain.hwnd, True)
End Sub




Private Sub cmdStatus_Daily_Click()
   Call Openform_Child(frmEMSS267, frmMain.hwnd, True)
End Sub


Private Sub cmdTransNoReturn_Click()
   Call Openform_Child(frmEMSS249, frmMain.hwnd, True)
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   If mFromLoad Then
      mLock.UnlockUI: If cmdSearch.Enabled Then cmdSearch.SetFocus
      mFromLoad = True
   End If
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   SCREEN_NO = "EMSM202-" & gCurrBudgetEquipType
   Me.tag = SCREEN_NO
   
   cmdSearch.tag = "EMSS213-" & gCurrBudgetEquipType
   cmdS_Move.tag = "EMSS215-" & gCurrBudgetEquipType
   cmdTransNoReturn.tag = "EMSS249-" & gCurrBudgetEquipType
   
   cmdS_Revenue.tag = "EMSS216-" & gCurrBudgetEquipType
   cmdS_Location_Rent.tag = "EMSS218-" & gCurrBudgetEquipType
   cmdS_Rent_Cancel.tag = "EMSS219-" & gCurrBudgetEquipType
   cmdS_Status.tag = "EMSS220-" & gCurrBudgetEquipType
'   cmdS_Ec1.tag = "EMSS221-" & gCurrBudgetEquipType
   cmdGenRate.tag = "EMSS245-" & gCurrBudgetEquipType
   
   cmdEC1withoutRent.tag = "EMSS248-" & gCurrBudgetEquipType
   cmdStatus_Daily.tag = "EMSS267-" & gCurrBudgetEquipType
   cmdS_Rent.tag = "EMSS219-" & gCurrBudgetEquipType
   cmdS_NoRentEC1.tag = "EMSS269-" & gCurrBudgetEquipType
   cmdS_CalRent.tag = "EMSS270-" & gCurrBudgetEquipType
   cmdS_CurrRentRate.tag = "EMSS271-" & gCurrBudgetEquipType
   cmdS_Sent_Rent.tag = "EMSS283-" & gCurrBudgetEquipType
   cmdRentBond.tag = "EMSS226-" & gCurrBudgetEquipType
   cmdS_Renter.tag = "EMSS288-" & gCurrBudgetEquipType
   
   cmdRentEquipSplitOrg.tag = "EMSS290-" & gCurrBudgetEquipType
   
   
   
   
   
   Call SetTagPermission(Me, SCREEN_NO, True)
   
   Call InitForm_Style(Me, True, True)
   fraMain(0).BackColor = &HE8EFE0
   mFromLoad = False
   
'   cmdS_Contract.Visible = False
'   cmdS_Location_ower.Visible = False
'   cmdS_Ec1.Visible = False
   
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
   Set frmEMSM202 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

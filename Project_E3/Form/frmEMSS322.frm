VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS322 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7050
   ClientLeft      =   1365
   ClientTop       =   2550
   ClientWidth     =   11640
   LinkTopic       =   "Form1"
   ScaleHeight     =   7050
   ScaleWidth      =   11640
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   330
      Left            =   9300
      TabIndex        =   13
      Tag             =   "EMSR307"
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdAssign 
      Caption         =   "ให้แขวงดำเนินการ"
      Height          =   330
      Left            =   7050
      TabIndex        =   12
      Top             =   6600
      Width           =   2205
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1005
      Left            =   120
      TabIndex        =   15
      Top             =   0
      Width           =   11415
      Begin VB.TextBox txtDate 
         Height          =   375
         Left            =   8160
         TabIndex        =   23
         Top             =   540
         Width           =   1275
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   285
         Left            =   1350
         TabIndex        =   22
         Top             =   600
         Width           =   7275
         Begin VB.OptionButton optSP_ID1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องจักรกลมีมิเตอร์"
            Height          =   255
            Left            =   60
            TabIndex        =   4
            Top             =   0
            Width           =   1815
         End
         Begin VB.OptionButton optSP_ID2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องจักรกลขนาดเล็ก"
            Height          =   255
            Left            =   2040
            TabIndex        =   5
            Top             =   0
            Width           =   2085
         End
         Begin VB.OptionButton optSP_ID3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยานพาหนะ"
            Height          =   255
            Left            =   4110
            TabIndex        =   6
            Top             =   0
            Width           =   1695
         End
      End
      Begin VB.CommandButton cmdShow 
         Caption         =   "แสดงข้อมูล"
         Height          =   300
         Left            =   9510
         TabIndex        =   7
         Top             =   570
         Width           =   1755
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Left            =   2070
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   180
         Width           =   300
      End
      Begin EMS.SmartTextBox txtPercent 
         Height          =   315
         Left            =   10560
         TabIndex        =   3
         Top             =   180
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "20"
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
         Left            =   2430
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   180
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1410
         TabIndex        =   0
         Top             =   180
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   600
         Width           =   1245
      End
      Begin VB.Label lblFrom 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานที่ปฏิบัติงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   -60
         TabIndex        =   20
         Top             =   180
         Width           =   1455
      End
      Begin VB.Label Label10 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เปอร์เซ็นต์ที่ใกล้ครบกำหนดบริการ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   8100
         TabIndex        =   19
         Top             =   180
         Width           =   2415
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         Height          =   375
         Left            =   11160
         TabIndex        =   18
         Top             =   180
         Width           =   135
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   330
      Left            =   10440
      TabIndex        =   14
      Top             =   6600
      Width           =   1100
   End
   Begin VB.ComboBox cboServiceCar 
      Enabled         =   0   'False
      Height          =   315
      ItemData        =   "frmEMSS322.frx":0000
      Left            =   3900
      List            =   "frmEMSS322.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   6600
      Visible         =   0   'False
      Width           =   2085
   End
   Begin VB.ComboBox cboServiceSelect 
      Height          =   315
      ItemData        =   "frmEMSS322.frx":0004
      Left            =   1800
      List            =   "frmEMSS322.frx":0006
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   6600
      Width           =   2055
   End
   Begin VB.CommandButton cmd608 
      Caption         =   "จัดทำใบสั่งบริการ"
      Enabled         =   0   'False
      Height          =   330
      Left            =   120
      TabIndex        =   9
      Top             =   6600
      Width           =   1575
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4845
      Left            =   120
      TabIndex        =   8
      Top             =   1080
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8546
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS322.frx":0008
      Column(2)       =   "frmEMSS322.frx":0114
      Column(3)       =   "frmEMSS322.frx":023C
      Column(4)       =   "frmEMSS322.frx":0378
      Column(5)       =   "frmEMSS322.frx":04A4
      Column(6)       =   "frmEMSS322.frx":0600
      Column(7)       =   "frmEMSS322.frx":0774
      Column(8)       =   "frmEMSS322.frx":089C
      Column(9)       =   "frmEMSS322.frx":09A4
      Column(10)      =   "frmEMSS322.frx":0BC0
      Column(11)      =   "frmEMSS322.frx":0CEC
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS322.frx":0E0C
      FormatStyle(2)  =   "frmEMSS322.frx":0EEC
      FormatStyle(3)  =   "frmEMSS322.frx":1048
      FormatStyle(4)  =   "frmEMSS322.frx":10F8
      FormatStyle(5)  =   "frmEMSS322.frx":11AC
      FormatStyle(6)  =   "frmEMSS322.frx":1284
      ImageCount      =   0
      PrinterProperties=   "frmEMSS322.frx":133C
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "หมายเหตุ : **  คือ มิเตอร์ครบกำหนด ที่เคยให้บริการในใบสั่งบริการ มากกว่า มิเตอร์ครบกำหนดที่คำนวณได้"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   150
      TabIndex        =   24
      Top             =   6000
      Width           =   11325
   End
   Begin VB.Label lblServiceCar 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "หมายเลขรถบริการ"
      Height          =   255
      Left            =   3870
      TabIndex        =   17
      Top             =   6360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label lblServiceSelect 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "สำหรับ"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   1770
      TabIndex        =   16
      Top             =   6360
      Width           =   495
   End
End
Attribute VB_Name = "frmEMSS322"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 16
Private Const CONST_SELECT = 0
Private Const CONST_ORDER = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_SERVICE_CODE = 3
Private Const CONST_METER_DEFINE = 4
Private Const CONST_METER_TD = 5
Private Const CONST_PERCENT_CLOSEUP = 6
Private Const CONST_ORG_CODE_SCODE_OWNER = 7
Private Const CONST_ORG_PRV_OPERATE = 8
Private Const CONST_IN_WARRANTY = 9
Private Const CONST_WARRANTY_EXP_DATE = 10
Private Const CONST_WARRANTY_METER = 11

Private Const CONST_SP_ID_VOL1 = 1     '**** เครื่องจักรกลมีมิเตอร์
Private Const CONST_SP_ID_VOL2 = 2     '**** เครื่องจักรกลขนาดเล็ก
Private Const CONST_SP_ID_VOL3 = 3     '**** ยานพาหนะ

Private Const CONST_DOH_ID = 12
Private Const CONST_ORG_ID_OWNER = 13
Private Const CONST_LUBRICATE_CYCLE = 14
Private Const CONST_MODEL_CODE = 15

Private Const CONST_IN_WARRANTY_DESC_Y = "อยู่ในประกัน"
Private Const CONST_IN_WARRANTY_DESC_N = "ไม่อยู่ในประกัน"
Private Const CONST_ORG_PRV_OPERATE_Y = "ให้แขวงดำเนินการ"
Private Const CONST_ORG_PRV_OPERATE_N = ""

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mOrgID As String
Private mSpID As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String
Private mOrderName As String

Private mHaveServiceCenter As Boolean
Private mMode As Enum_ScrMode
Private mblnLock As Boolean
Private mRecordCount As Long
Private mCheckClick As Boolean
Private mShowDataNotFound As Boolean
Private mNotShowOverService As Boolean

Private maMachineID() As String
Private maMachineNo() As String
Private maServiceCode() As String
Private maMeterDefine() As String
Private maMeterActual() As String
Private maOrgIDRent() As String
Private maOrgCodeScodeRent() As String
Private maOrgIDOwner() As String
Private maOrgCodeScodeOwner() As String
Private maLubricateCycle() As String
Private maModelCode() As String
Private maSpID() As String

Dim mavarData() As Variant
Dim mRowCount As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS322"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ตรวจสอบเครื่องจักรกลที่ใกล้ครบกำหนดบริการหล่อลื่น"

Private Sub cboServiceCar_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboServiceCar_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboServiceSelect_Click()
On Error GoTo ErrHandle

   Dim strFlag As String

   Call GetServiceTypeDesc(cboServiceSelect.listindex + 1, strFlag)
   If strFlag = SEVICE_TYPE_CAR_FLAG Then
      lblServiceCar.Visible = True
      cboServiceCar.Visible = True
   Else
      lblServiceCar.Visible = False
      cboServiceCar.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboServiceSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd608_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long
   Dim lngCount As Long
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(grdData.RowIndex(i), CONST_SELECT) = "1" Then
         lngCount = lngCount + 1
      End If
   Next i
   
   If lngCount = 0 Then
      MsgBox GetMsg(Require_Check_InGrid, "เครื่องจักรกล ที่ต้องการจัดทำใบสั่งบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDataAdd Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim maMachineID(lngCount) As String
   ReDim maMachineNo(lngCount) As String
   ReDim maServiceCode(lngCount) As String
   ReDim maMeterDefine(lngCount) As String
   ReDim maMeterActual(lngCount) As String
   ReDim maOrgIDRent(lngCount) As String
   ReDim maOrgCodeScodeRent(lngCount) As String
   ReDim maOrgIDOwner(lngCount) As String
   ReDim maOrgCodeScodeOwner(lngCount) As String
   ReDim maLubricateCycle(lngCount) As String
   ReDim maModelCode(lngCount) As String
   ReDim maSpID(lngCount) As String
      
   If Not GetServiceOrderEquip Then
      GoTo BEFORE_EXIT
   End If
      
   lngCount = 0
   For i = 1 To mCArray.ItemCount
      If mCArray.data(grdData.RowIndex(i), CONST_SELECT) = "1" Then
         lngCount = lngCount + 1

         'maMachineID(lngCount) = mCArray.Data(grdData.RowIndex(i), CONST_DOH_ID)
         'maMachineNo(lngCount) = mCArray.Data(grdData.RowIndex(i), CONST_DOH_NO)
         maServiceCode(lngCount) = mCArray.data(grdData.RowIndex(i), CONST_SERVICE_CODE)
         maMeterDefine(lngCount) = mCArray.data(grdData.RowIndex(i), CONST_METER_DEFINE)
         'maMeterActual(lngCount) = mCArray.Data(grdData.RowIndex(i), CONST_METER_TD)
         'maOrgIDRent(lngCount) = mOrgID
         'maOrgCodeScodeRent(lngCount) = mskOrgCode.Text
         'maOrgIDOwner(lngCount) = mCArray.Data(grdData.RowIndex(i), CONST_ORG_ID_OWNER)
         'maOrgCodeScodeOwner(lngCount) = mCArray.Data(grdData.RowIndex(i), CONST_ORG_CODE_SCODE_OWNER)
         'maLubricateCycle(lngCount) = mCArray.Data(grdData.RowIndex(i), CONST_LUBRICATE_CYCLE)
         'maModelCode

      End If
   Next i
   
   frmEMSS331.MachineID = maMachineID
   frmEMSS331.MachineNo = maMachineNo
   frmEMSS331.ServiceCode = maServiceCode
   frmEMSS331.MeterDefine = maMeterDefine
   'frmEMSS331.MeterActual = maMeterActual
   frmEMSS331.OrgIDRent = maOrgIDRent
   frmEMSS331.OrgCodeScodeRent = maOrgCodeScodeRent
   frmEMSS331.OrgIDOwner = maOrgIDOwner
   frmEMSS331.OrgCodeScodeOwner = maOrgCodeScodeOwner
   frmEMSS331.LubricateCycle = maLubricateCycle
   frmEMSS331.ModelCode = maModelCode
   frmEMSS331.SpID = maSpID
   
   frmEMSS331.DOH_Count = lngCount
   frmEMSS331.Mode = Add
   frmEMSS331.From322 = True
   frmEMSS331.OrderName = mOrderName
   Call Openform_Child(frmEMSS331, , True)
   frmEMSS331.txtP608.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd608_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetServiceOrderEquip() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long
   Dim lngCount As Long
   Dim lngCountGet As Long
   Dim lngRow As Long

   GetServiceOrderEquip = False
   
   strServiceName = "E3_GetServiceOrderEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   For i = 1 To mCArray.ItemCount
      If mCArray.data(grdData.RowIndex(i), CONST_SELECT) = "1" Then
         
         lngCount = lngCount + 1
         maMachineNo(lngCount) = mCArray.data(grdData.RowIndex(i), CONST_DOH_NO)
         If Not SASDAddVar_Array(gSASc, lngSin, "DOH_NO", Format_Machine(maMachineNo(lngCount), False), lngCount - 1) Then
            GoTo BEFORE_EXIT
         End If
         
      End If
   Next i
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", lngCount) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DEFAULT_PERCENT", Trim$(txtPercent.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "หมายเลขเครื่องจักรกล") Then
      GoTo BEFORE_EXIT
   End If

   lngCountGet = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))

   For i = 1 To lngCountGet
      lngRow = i - 1
      maMachineID(i) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      'maServiceCode(i) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      'maMeterDefine(i) = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow)
      'maMeterActual(i) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      maOrgIDRent(i) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_RENT", lngRow)
      maOrgCodeScodeRent(i) = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_RENT", lngRow)
      maOrgIDOwner(i) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_OWNER", lngRow)
      maOrgCodeScodeOwner(i) = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow)
      maLubricateCycle(i) = SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow)
      maModelCode(i) = SASDGetValue_Array(gSASc, lngSout, "MODEL_CODE", lngRow)
      maSpID(i) = SASDGetValue_Array(gSASc, lngSout, "SP_ID", lngRow)
   Next i

   GetServiceOrderEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetServiceOrderEquip")
   err.Raise gErrhandler.LastErrNo, "GetServiceOrderEquip", gErrhandler.LastErrMsg
End Function

Private Sub cmdAssign_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim strID As String
   Dim lngResult As Long
   Dim strOrgCode As String
   Dim frm As frmEMSS815
   Dim blnSelect As Boolean
   Dim strOrgId As String
   Dim strOrgSubCode As String
   Dim strOrgName As String
   
   strID = mCArray.data(grdData.RowIndex(grdData.RowIndex(grdData.row)), CONST_DOH_ID)
   strOrgId = Trim$(mCArray.data(grdData.RowIndex(grdData.RowIndex(grdData.row)), CONST_ORG_PRV_OPERATE))
   
   If Not UpdORGPrvOperate Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchLubricateSchedule Then
      GoTo BEFORE_EXIT
   End If
   
   lngResult = mCArray.FindItem(CONST_DOH_ID, strID)
   If lngResult > 0 Then
      grdData.row = lngResult
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAssign_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectOrg2()
On Error GoTo ErrHandle

   
   
   
      
   Me.Enabled = True
   If mskOrgCode.Enabled Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg2")
   err.Raise gErrhandler.LastErrNo, "SelectOrg2", gErrhandler.LastErrMsg
End Sub

Private Function UpdORGPrvOperate() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strID As String
   Dim strMeterDefine As String
   Dim strServiceCode As String
   Dim strOrgPrvOperate As String

   UpdORGPrvOperate = False
   
   strServiceName = "E3_UpdORGPrvOperate"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.RowIndex(grdData.row)), CONST_DOH_ID)
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgPrvOperate = mCArray.data(grdData.RowIndex(grdData.RowIndex(grdData.row)), CONST_ORG_PRV_OPERATE)
   If Len(strOrgPrvOperate) > 0 Then
      strOrgPrvOperate = ""
   Else
      strOrgPrvOperate = mOrgID
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID_SERVICE", strOrgPrvOperate) Then
      GoTo BEFORE_EXIT
   End If
   
   strMeterDefine = mCArray.data(grdData.RowIndex(grdData.RowIndex(grdData.row)), CONST_METER_DEFINE)
   If Not SASDAddVar(gSASc, lngSin, "METER_DEFINE", strMeterDefine) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceCode = mCArray.data(grdData.RowIndex(grdData.RowIndex(grdData.row)), CONST_SERVICE_CODE)
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_CODE", strServiceCode) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   UpdORGPrvOperate = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdORGPrvOperate")
   err.Raise gErrhandler.LastErrNo, "UpdORGPrvOperate", gErrhandler.LastErrMsg
End Function

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectOrg

BEFORE_EXIT:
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

Private Sub SelectOrg()
On Error GoTo ErrHandle

   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.gService_Type = gUser.Org_Level
   frm.show vbModal
   If Not frm.SelectCancel Then
      mOrgID = frm.gOrg_ID
      mOrgCode = frm.gOrg_Code
      mOrgSubCode = frm.gORG_SUBCODE
      mOrgName = frm.gOrg_Name
      mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
      txtOrgName.Text = mOrgName
   End If
   Unload frm
      
   Me.Enabled = True
   If mskOrgCode.Enabled Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   Dim clsReport As clsReport
'   Dim strDohId As String
'   Dim strYearMonth As String
'   Dim errcode As Long
'
'   Set clsReport = New clsRptEMSR314
'   Load frmPreview
'   Set clsReport.VSPrinter = frmPreview.mSVSP
'
'   strDohId = mCArray.data(grdData.RowIndex(grdData.Row), CONST_DOH_ID)
'Debug.Assert False
'   strYearMonth = "254705"
'
'   Call clsReport.ClearParam
'   Call clsReport.AddParam(strYearMonth, "YEAR_MONTH")
'   Call clsReport.AddParam(strDohId, "DOH_ID")
'   Call clsReport.AddParam(txtOrgName.Text, "ORG_NAME")
'   Call clsReport.AddParam(GetServerUserDate(True), "DATE_TIME")
Dim mClsReport As clsReport
Dim Errcode As Long
Dim sSPID As String
Dim sDateTime As String

   sDateTime = GetServerUserDate(True)
   Set mClsReport = New clsRptEMSR307
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   '===== Service Parameter ==========
   Call mClsReport.AddParam(Trim$(mOrgID), "RENT_ORG_ID")
   Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   If optSP_ID1.value = True Then
      sSPID = CONST_SP_ID_VOL1
   ElseIf optSP_ID2.value = True Then
      sSPID = CONST_SP_ID_VOL2
   ElseIf optSP_ID3.value = True Then
      sSPID = CONST_SP_ID_VOL3
   End If
   Call mClsReport.AddParam(sSPID, "SP_ID")
   Call mClsReport.AddParam(Trim$(txtPercent.Text), "SRH_SCROPE")
   
   '===== Report Parameter ==========
   Call mClsReport.AddParam(sDateTime, "DATETIME")
   Call mClsReport.AddParam(mskOrgCode.Text, "ORG_CODE_SCODE")
   Call mClsReport.AddParam(txtOrgName.Text, "ORG_NAME")
   Call mClsReport.AddParam(mskOrgCode.Text, "ORG_CODE_SCODE_TO")
   Call mClsReport.AddParam(txtOrgName.Text, "ORG_NAME_TO")
   
   If Not mClsReport.Previews(Errcode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   Set mClsReport = Nothing
   'Set frmPreview = Nothing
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

Public Sub cmdShow_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not mblnLock Then
   
      If Not ValidateData Then
         GoTo BEFORE_EXIT
      End If
      
      If Len(mOrgID) = 0 Then
         If Not GetOrgCode Then
            Me.Enabled = True
            If mskOrgCode.Enabled Then
               mskOrgCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      'If Not UpdatePlanMeter Then
      '   GoTo BEFORE_EXIT
      'End If
      
      mShowDataNotFound = True
      mNotShowOverService = False
      If Not SearchLubricateSchedule Then
         GoTo BEFORE_EXIT
      End If
      
      If mOrgID = gUser.ORG_ID Then
         cmdAssign.Enabled = False
      Else
         cmdAssign.Enabled = cBoolTag(cmdAssign.tag)
      End If
      
      txtDate.Locked = True
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
      txtPercent.Locked = True
      optSP_ID1.Enabled = False
      optSP_ID2.Enabled = False
      optSP_ID3.Enabled = False
      cmdShow.Caption = "เปลี่ยนเงื่อนไข"
      
   Else
      
      mRecordCount = 0
      txtDate.Locked = False
      mskOrgCode.Enabled = True
      cmdOrg.Enabled = True
      txtPercent.Locked = False
      optSP_ID1.Enabled = True
      optSP_ID2.Enabled = True
      optSP_ID3.Enabled = True
      cmdShow.Caption = "แสดงข้อมูล"
      mCArray.Clear
      mCGridEx.Rebind
      
      Me.Enabled = True
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      
   End If
   
   txtPercent.Locked = Not mblnLock
   mskOrgCode.Enabled = mblnLock
   cmdOrg.Enabled = mblnLock
   optSP_ID1.Enabled = mblnLock
   optSP_ID2.Enabled = mblnLock
   optSP_ID3.Enabled = mblnLock
   mblnLock = Not mblnLock

   Call RefreshMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShow_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddGridCondition()
On Error GoTo ErrHandle

   Dim fmtCon As JSFmtCondition
   Dim col As JSColumn
   Dim fstCustom As JSFormatStyle
   
   Set fstCustom = grdData.FormatStyles.Add("FM")
   fstCustom.ForeColor = vbRed
   fstCustom.FontBold = True
   
'   Set col = grdData.Columns(CONST_PERCENT_CLOSEUP)
'   grdData.FmtConditions.Clear
'   Set fmtCon = grdData.FmtConditions.Add(col.Index, jgexGreaterThan, 0)
'   fmtCon.FormatStyle.ForeColor = vbRed
'   fmtCon.FormatStyle.FontBold = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddGridCondition")
   err.Raise gErrhandler.LastErrNo, "AddGridCondition", gErrhandler.LastErrMsg
End Sub

Public Sub RefreshMode()
On Error GoTo ErrHandle

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetLocalMode
   cmd608.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshMode")
   err.Raise gErrhandler.LastErrNo, "RefreshMode", gErrhandler.LastErrMsg
End Sub

Private Function UpdatePlanMeter() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngRetCode As Long

   UpdatePlanMeter = False
   
   strServiceName = "E3_UpdPlanMeter"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "3") Then
      GoTo BEFORE_EXIT
   End If
'   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYEAR_MONTH) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not SASDAddVar(gSASc, lngSin, "PLAN_ORG_ID", mOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", mSpID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout, lngRetCode, , , "แผนบริการหล่อลื่น") Then
      If lngRetCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      End If
   End If

   UpdatePlanMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePlanMeter")
   err.Raise gErrhandler.LastErrNo, "UpdatePlanMeter", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Dim i As Long
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdShow.tag = "SEARCH"
   cmd608.tag = "NEW-SERVICE-ORDER"
   cmdAssign.tag = "SERVICE-BY-PRV"
   cmdPrint.tag = "PRINT"

   Call InitForm_Style(Me)
   Call InitGrid
   
   mskOrgCode.Mask = gConstOrgAddressMask
   optSP_ID1.value = True
   
   cboServiceSelect.Clear
   For i = 1 To SEVICE_TYPE_COUNT
      cboServiceSelect.AddItem GetServiceTypeDesc(i)
   Next i
   
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME
   mOrgID = gUser.ORG_ID
   
'--------------------------------------------------------------
txtDate.Visible = Not PRODUCTION_MODE
'--------------------------------------------------------------
   
   mMode = Initial
   Call SetLocalMode
   
   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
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

Private Function ListLubricateCar() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRecorCount As Long
   Dim strServiceType As String
   Dim strDohNo As String

   ListLubricateCar = False
   
   strServiceName = "E3_LstLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "2") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecorCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   
   cboServiceCar.Clear
   For i = 1 To lngRecorCount
   
      lngRow = i - 1
      
      strDohNo = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
      If Len(strDohNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         strDohNo = FormatMask(strDohNo, gConstMachineMask8)
      Else
         strDohNo = FormatMask(strDohNo, gConstMachineMask9)
      End If
      strServiceType = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TYPE", lngRow)
      If strServiceType = SEVICE_TYPE_CENTER_FLAG Then
         mHaveServiceCenter = True
      ElseIf strServiceType = SEVICE_TYPE_CAR_FLAG Then
         cboServiceCar.AddItem strDohNo
      End If
      
   Next i
   
   If cboServiceCar.ListCount > 0 Then
      cboServiceCar.listindex = 0
   End If
   
   ListLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListLubricateCar")
   err.Raise gErrhandler.LastErrNo, "ListLubricateCar", gErrhandler.LastErrMsg
End Function

Public Function SearchLubricateSchedule() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strT As String
   Dim strD As String
   Dim strInWarrant As String
   Dim strOrgPrvOperate As String
   Dim blnOver As Boolean
   
   Dim hcYear As String
   Dim hcMonth As String
   Dim hcDay As String
   Dim hcDate As String

   SearchLubricateSchedule = False
   
   strServiceName = "E3_SrhLubricateSchedule"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "RENT_ORG_ID_FROM", mOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", mSpID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SRH_SCROPE", Trim$(txtPercent.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
'========================================================================='
      
If Not PRODUCTION_MODE Then

   If Len(Trim$(txtDate.Text)) = 0 Then
      txtDate.Text = "10/02/2004"
   End If
   hcDate = Trim$(txtDate.Text)
   
   hcYear = Right$(hcDate, 4)
   hcMonth = mID$(hcDate, 4, 2)
   hcDay = Left$(hcDate, 2)
   
   If Not SASDAddVar(gSASc, lngSin, "YEAR", hcYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MONTH", hcMonth) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DAY", hcDay) Then
      GoTo BEFORE_EXIT
   End If
End If
   
'========================================================================='
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , mShowDataNotFound) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      
      pData(CONST_SELECT) = "0"
      pData(CONST_ORDER) = CStr(i)
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow), True)
      pData(CONST_METER_DEFINE) = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow)
      pData(CONST_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      pData(CONST_ORG_ID_OWNER) = SASDGetValue_Array(gSASc, lngSout, "OWNER_ORG_ID", lngRow)
      pData(CONST_ORG_CODE_SCODE_OWNER) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow))
      pData(CONST_LUBRICATE_CYCLE) = SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow)
      
      strOrgPrvOperate = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_SERVICE", lngRow)
      If Len(strOrgPrvOperate) > 0 Then
         pData(CONST_ORG_PRV_OPERATE) = Format_OrgAddress(strOrgPrvOperate, True)
      Else
         pData(CONST_ORG_PRV_OPERATE) = ""
      End If
      
      strT = SASDGetValue_Array(gSASc, lngSout, "METER_LAST_T", lngRow)
      strD = SASDGetValue_Array(gSASc, lngSout, "METER_LAST_D", lngRow)
'      If strT <> strD Then
'         pData(CONST_METER_TD) = "(" & strD & ") " & strT
'      Else
'         pData(CONST_METER_TD) = strT
'      End If
      pData(CONST_METER_TD) = FormatMeter(strT, strD, mSpID)
      
      strInWarrant = SASDGetValue_Array(gSASc, lngSout, "IN_WARRANTY", lngRow)
      If strInWarrant = "Y" Then
         pData(CONST_IN_WARRANTY) = CONST_IN_WARRANTY_DESC_Y
      Else
         pData(CONST_IN_WARRANTY) = CONST_IN_WARRANTY_DESC_N
      End If
      
      pData(CONST_WARRANTY_EXP_DATE) = ThaiDate(SASDGetValue_Array(gSASc, lngSout, "WARRANTY_EXP_DATE", lngRow))
      pData(CONST_WARRANTY_METER) = SASDGetValue_Array(gSASc, lngSout, "WARRANTY_METER", lngRow)
      pData(CONST_PERCENT_CLOSEUP) = SASDGetValue_Array(gSASc, lngSout, "PERCENT_CLOSEUP", lngRow)
      If val(pData(CONST_PERCENT_CLOSEUP)) > 0 Then
         blnOver = True
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i

   mCGridEx.Rebind
   
   mOrderName = SASDGetValue(gSASc, lngSout, "ORDER_NAME")
   
   If Not mNotShowOverService Then
      If blnOver Then
         MsgBox "มีเครื่องจักรกลที่เลยกำหนดบริการ แต่ยังไม่ได้สั่งบริการ", vbExclamation, MSG_TITLE_EXCLAMATION
      End If
   End If
   
   SearchLubricateSchedule = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchLubricateSchedule")
   err.Raise gErrhandler.LastErrNo, "SearchLubricateSchedule", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)
   grdData.HideSelection = 0

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ครบกำหนด", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์สะสม", 5, jgexAlignRight)
   
   If Not PRODUCTION_MODE Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PERCENT_CLOSEUP", 3, jgexAlignRight)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PERCENT_CLOSEUP", 0, jgexAlignCenter, jgexNoButton, , False)
   End If
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ให้แขวงดำเนินการ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประกัน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หมดอายุประกัน", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ครบกำหนดประกัน", 5, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID_OWNER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "LUBRICATE_CYCLE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MODEL_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 26

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   Call AddGridCondition
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS322 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngValue As Long
   Dim blnHaveSelect As Boolean
   Dim i As Long

   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If mCheckClick Then
      If val(mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_CODE)) <= 0 Then
         GoTo BEFORE_EXIT
      End If
      lngValue = val(mCArray.data(grdData.RowIndex(grdData.row), CONST_SELECT))
      lngValue = (lngValue + 1) Mod 2
      mCArray.data(grdData.RowIndex(grdData.row), CONST_SELECT) = lngValue
   End If
   Call grdData.RefreshRowIndex(grdData.RowIndex(grdData.row))
   
'--- For Disabled cmdAdd When No Have Check(Grid) ---
   If lngValue = 0 Then
      For i = 1 To mCArray.ItemCount
         If val(mCArray.data(grdData.RowIndex(i), CONST_SELECT)) = 1 Then
            blnHaveSelect = True
            Exit For
         End If
      Next i
      If Not blnHaveSelect Then
         cmd608.Enabled = False
      End If
   Else
      cmd608.Enabled = cBoolTag(cmd608.tag)
   End If
'-------------------------------------------------------

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mCheckClick = False
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.HitTest(X, Y) <> jgexHTCell Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ColFromPoint(X, Y).Index <> CONST_SELECT + 1 Then
      GoTo BEFORE_EXIT
   End If
   
   mCheckClick = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Dim lngCurRow As Long
   Dim CurrentRow As JSRowData
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   lngCurRow = grdData.RowIndex(grdData.row)

   If Len(mCArray.data(lngCurRow, CONST_ORG_PRV_OPERATE)) > 0 Then
      cmdAssign.Caption = "ยกเลิก" & CONST_ORG_PRV_OPERATE_Y
   Else
      cmdAssign.Caption = CONST_ORG_PRV_OPERATE_Y
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo ErrHandle

   Dim lngRow As Long
   Dim lngCurRow As Long
   Dim CurrentRow As JSRowData

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If

   lngRow = mCArray.ItemCount
   If lngRow <= 0 Then
      GoTo BEFORE_EXIT
   End If

   lngCurRow = RowBuffer.RowIndex
   If val(mCArray.data(lngCurRow, CONST_PERCENT_CLOSEUP)) > 0 Then
      RowBuffer.RowStyle = "FM"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   mOrgID = ""
   txtOrgName.Text = ""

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

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   If Not ValidateOrgCode Then
      GoTo BEFORE_EXIT
   End If
   If Not GetOrgCode Then
      GoTo BEFORE_EXIT
   End If
   Me.Enabled = True
   If mskOrgCode.Enabled Then
      Call SetHighLightMaskEdBox(mskOrgCode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   ValidateOrgCode = False
   
   If mskOrgCode.Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "รหัสหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode.Enabled Then mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      strOrg = ReplaceMask(mskOrgCode.Text)
      If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
         MsgBox GetMsg(Invalid_Data, "รหัสหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

Private Function ReplaceOrg(pString As String) As String
On Error GoTo ErrHandle

   ReplaceOrg = Replace(Format_OrgAddress(pString, False), "_", "")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function GetOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim str As String

   GetOrgCode = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   str = ReplaceOrg(mskOrgCode.Text)
   strOrgCode = Left$(str, 3)
   If Len(str) = 5 Then
      strOrgSubCode = Right$(str, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode.Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mOrgID = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtOrgName.Text = strData
   
   GetOrgCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgCode")
   err.Raise gErrhandler.LastErrNo, "GetOrgCode", gErrhandler.LastErrMsg
End Function

Private Sub optSP_ID1_Click()
On Error GoTo ErrHandle
   
   mSpID = "1"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optSP_ID1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optSP_ID2_Click()
On Error GoTo ErrHandle

   mSpID = "2"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optSP_ID2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optSP_ID3_Click()
On Error GoTo ErrHandle

   mSpID = "3"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optSP_ID3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Not ValidateOrgCode Then
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtPercent.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เปอร์เซ็นต์ ที่ใกล้ครบกำหนดบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPercent.Enabled Then
         txtPercent.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(Trim$(txtPercent.Text)) Or val(Trim$(txtPercent.Text)) = 0 Then
      MsgBox GetMsg(Invalid_Data, "เปอร์เซ็นต์ ที่ใกล้ครบกำหนดบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPercent.Enabled Then
         txtPercent.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If val(Trim$(txtPercent.Text)) > 50 Then
      MsgBox GetMsg(Invalid_Data, "เปอร์เซ็นต์ ที่ใกล้ครบกำหนดบริการ") & vbCrLf & "(ไม่เกิน 50 เปอร์เซ็นต์)", vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPercent.Enabled Then
         txtPercent.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDataAdd() As Boolean
On Error GoTo ErrHandle

   Dim strFlag As String

   ValidateDataAdd = False
   
   If cboServiceSelect.listindex < 0 Then
      MsgBox GetMsg(Require_Data_Combo, "หน่วยบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboServiceSelect.Enabled Then
         cboServiceSelect.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call GetServiceTypeDesc(cboServiceSelect.listindex + 1, strFlag)
   If strFlag = SEVICE_TYPE_CENTER_FLAG Then
      If Not mHaveServiceCenter Then
         If strFlag = SEVICE_TYPE_CENTER_FLAG Then
            MsgBox GetMsg(Invalid_Data, "หน่วยบริการ") & " (ตรวจสอบหน่วยบริการหล่อลื่น ประจำหน่วยงาน)", vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If strFlag = SEVICE_TYPE_CAR_FLAG Then
      If cboServiceCar.listindex < 0 Then
      
         If Len(cboServiceCar.Text) = 0 Then
            MsgBox GetMsg(Require_Data_Combo, "หมายเลขรถบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboServiceCar.Enabled Then
               cboServiceCar.SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            MsgBox GetMsg(Invalid_Data, "หมายเลขรถบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboServiceCar.Enabled Then
               cboServiceCar.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      End If
   End If
   
   ValidateDataAdd = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataAdd")
   err.Raise gErrhandler.LastErrNo, "ValidateDataAdd", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   If mMode = Initial Then
      cmd608.Enabled = False
      cboServiceSelect.Enabled = False
      cboServiceCar.Enabled = False
      cmdAssign.Enabled = False
      cmdPrint.Enabled = False
      cboServiceSelect.listindex = -1
   ElseIf mMode = Ready Then
      cboServiceSelect.Enabled = True
      cboServiceCar.Enabled = True
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cboServiceSelect.listindex = 0
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Get ServiceSelect() As Long
   ServiceSelect = cboServiceSelect.listindex
End Property

Public Property Get ServiceCar() As String
   ServiceCar = cboServiceCar.List(cboServiceCar.listindex)
End Property

Private Sub txtPercent_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPercent)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPercent_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let ShowDataNotFound(pBln As Boolean)
   mShowDataNotFound = pBln
End Property

Public Property Let NotShowOverService(pBln As Boolean)
   mNotShowOverService = pBln
End Property

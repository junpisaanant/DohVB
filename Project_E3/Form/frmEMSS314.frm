VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS314 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7020
   ClientLeft      =   2355
   ClientTop       =   2850
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSearch 
      Caption         =   "เลือกศูนย์เครื่องจักรกล"
      Height          =   300
      Left            =   1260
      TabIndex        =   2
      Top             =   6600
      Width           =   1785
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   3
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPermision 
      Caption         =   "กำหนดสิทธิ์"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   6285
      Left            =   120
      TabIndex        =   0
      Top             =   180
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   11086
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
      ColumnsCount    =   12
      Column(1)       =   "frmEMSS314.frx":0000
      Column(2)       =   "frmEMSS314.frx":0174
      Column(3)       =   "frmEMSS314.frx":029C
      Column(4)       =   "frmEMSS314.frx":03D8
      Column(5)       =   "frmEMSS314.frx":0534
      Column(6)       =   "frmEMSS314.frx":0668
      Column(7)       =   "frmEMSS314.frx":07C4
      Column(8)       =   "frmEMSS314.frx":0940
      Column(9)       =   "frmEMSS314.frx":0ABC
      Column(10)      =   "frmEMSS314.frx":0BF0
      Column(11)      =   "frmEMSS314.frx":0D24
      Column(12)      =   "frmEMSS314.frx":0F54
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS314.frx":1088
      FormatStyle(2)  =   "frmEMSS314.frx":1168
      FormatStyle(3)  =   "frmEMSS314.frx":12C4
      FormatStyle(4)  =   "frmEMSS314.frx":1374
      FormatStyle(5)  =   "frmEMSS314.frx":1428
      FormatStyle(6)  =   "frmEMSS314.frx":1500
      ImageCount      =   0
      PrinterProperties=   "frmEMSS314.frx":15B8
   End
End
Attribute VB_Name = "frmEMSS314"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 18
Private Const CONST_ORG_CODE_SHOW = 0
Private Const CONST_ORG_NAME_SHOW = 1
Private Const CONST_SP_DESC = 2

Private Const CONST_CODE1_STATUS = 3
Private Const CONST_CODE2_STATUS = 4
Private Const CONST_CODE3_STATUS = 5
Private Const CONST_CODE4_STATUS = 6
Private Const CONST_CODE5_STATUS = 7
Private Const CONST_CODE6_STATUS = 8
Private Const CONST_CODE7_STATUS = 9
Private Const CONST_CODE8_STATUS = 10
Private Const CONST_CODE9_STATUS = 11

Private Const CONST_UPDATE_USER = 12
Private Const CONST_UPDATE_DATETIME = 13

Private Const CONST_ORG_ID = 14
Private Const CONST_SP_ID = 15
Private Const CONST_ORG_CODE = 16
Private Const CONST_ORG_NAME = 17

Private mOrgID As String
Private mOrgID_List As String
Private mRow1 As Long

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS314"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "สิทธิ์การให้บริการกับรหัสบริการ"

Private Sub cmdPermision_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   Call Openform_Child(frmEMSS314a, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPermision_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not SelectOrg Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectOrg() As Boolean
On Error GoTo ErrHandle

   Dim blnSelectCancel As Boolean
   Dim strOrgId As String
   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815
   
   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gINCLUDE_SUB_ORG = "Y"
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาศูนย์เครื่องจักรกล"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
      blnSelectCancel = Frm.SelectCancel
      strOrgId = Frm.gOrg_ID
      'mskOrgCode.Text = Frm.gOrg_Code & "-" & Frm.gORG_SUBCODE
      'txtDescOrgCode.Text = Frm.gOrg_Name
      'mOrgCode = FRM.gORG_CODE
      'mOrgSubCode = FRM.gORG_SUBCODE
      'mOrgName = FRM.gORG_NAME
   Unload Frm
   
   If blnSelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   mOrgID = strOrgId
   If Not ListE3_Permission(mOrgID) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Function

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenNo = SCREENNO(MODULE_NAME) & "-P"
   Me.tag = mScreenNo
   cmdSearch.tag = "SELECT-ORG"
   cmdPermision.tag = "EMSS314A-P"

   Call InitForm_Style(Me)
   Call InitGrid
   
   If Not ListE3_Permission(gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
      cmdSearch.Visible = False
   Else
      cmdSearch.Visible = True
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS314 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชนิดมิเตอร์", 12, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "1", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "2", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "3", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "4", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "5", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "6", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "7", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "8", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "9", 2, jgexAlignCenter)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UPDATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UPDATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SP_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 46

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Public Function ListE3_Permission(pOrgID) As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim pRecordCount As Long
   Dim strStatus As String
   Dim strOrg As String

   ListE3_Permission = False
   
   strServiceName = "E3_LstPermission"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   mOrgID_List = pOrgID
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", pOrgID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   pRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To pRecordCount
   
      lngRow = i - 1
      
      pData(CONST_SP_DESC) = SASDGetValue_Array(gSASc, lngSout, "SP_DESC", lngRow)
      
      pData(CONST_CODE1_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE1_STATUS", lngRow))
      pData(CONST_CODE2_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE2_STATUS", lngRow))
      pData(CONST_CODE3_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE3_STATUS", lngRow))
      pData(CONST_CODE4_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE4_STATUS", lngRow))
      pData(CONST_CODE5_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE5_STATUS", lngRow))
      pData(CONST_CODE6_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE6_STATUS", lngRow))
      pData(CONST_CODE7_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE7_STATUS", lngRow))
      pData(CONST_CODE8_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE8_STATUS", lngRow))
      pData(CONST_CODE9_STATUS) = ReplaceChk(SASDGetValue_Array(gSASc, lngSout, "CODE9_STATUS", lngRow))
      
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATETIME", lngRow))
      
      pData(CONST_ORG_ID) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID", lngRow)
      pData(CONST_SP_ID) = SASDGetValue_Array(gSASc, lngSout, "SP_ID", lngRow)
      
      pData(CONST_ORG_CODE) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE", lngRow), True)
      pData(CONST_ORG_NAME) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME", lngRow)
      
      If ((i + 2) Mod 3) = 0 Then
         pData(CONST_ORG_CODE_SHOW) = pData(CONST_ORG_CODE)
         pData(CONST_ORG_NAME_SHOW) = pData(CONST_ORG_NAME)
      Else
         pData(CONST_ORG_CODE_SHOW) = ""
         pData(CONST_ORG_NAME_SHOW) = ""
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   ListE3_Permission = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListE3_Permission")
   err.Raise gErrhandler.LastErrNo, "ListE3_Permission", gErrhandler.LastErrMsg
End Function

Private Function ReplaceChk(pString As String) As String
   If pString = "Y" Then
      ReplaceChk = "1"
   Else
      ReplaceChk = "0"
   End If
End Function

Public Property Get Status1() As Variant
   
   Dim lngRow As Long
   Dim aData(9) As String
   
   lngRow = grdData.RowIndex(grdData.row)
   mRow1 = (3 * ((lngRow - 1) \ 3)) + 1
   If mCArray.Data(grdData.RowIndex(mRow1), CONST_ORG_ID) <> mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_ORG_ID) _
      Or _
      mCArray.Data(grdData.RowIndex(mRow1), CONST_ORG_ID) <> mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_ORG_ID) _
      Then
         Debug.Assert False
   End If
   
   aData(1) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE1_STATUS)
   aData(2) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE2_STATUS)
   aData(3) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE3_STATUS)
   aData(4) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE4_STATUS)
   aData(5) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE5_STATUS)
   aData(6) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE6_STATUS)
   aData(7) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE7_STATUS)
   aData(8) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE8_STATUS)
   aData(9) = mCArray.Data(grdData.RowIndex(mRow1), CONST_CODE9_STATUS)
   Status1 = aData
End Property

Public Property Get Status2() As Variant
   Dim aData(9) As String
   aData(1) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE1_STATUS)
   aData(2) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE2_STATUS)
   aData(3) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE3_STATUS)
   aData(4) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE4_STATUS)
   aData(5) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE5_STATUS)
   aData(6) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE6_STATUS)
   aData(7) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE7_STATUS)
   aData(8) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE8_STATUS)
   aData(9) = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_CODE9_STATUS)
   Status2 = aData
End Property

Public Property Get Status3() As Variant
   Dim aData(9) As String
   aData(1) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE1_STATUS)
   aData(2) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE2_STATUS)
   aData(3) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE3_STATUS)
   aData(4) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE4_STATUS)
   aData(5) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE5_STATUS)
   aData(6) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE6_STATUS)
   aData(7) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE7_STATUS)
   aData(8) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE8_STATUS)
   aData(9) = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_CODE9_STATUS)
   Status3 = aData
End Property

Public Property Get UpdateDate()
   UpdateDate = mCArray.Data(grdData.RowIndex(mRow1), CONST_UPDATE_DATETIME)
End Property

Public Property Get UpdateUser()
   UpdateUser = mCArray.Data(grdData.RowIndex(mRow1), CONST_UPDATE_USER)
End Property

Public Property Get OrgID()
   OrgID = mCArray.Data(grdData.RowIndex(mRow1), CONST_ORG_ID)
End Property

Public Property Get OrgID_List()
   OrgID_List = mOrgID_List
End Property

Public Property Get OrgName()
   OrgName = mCArray.Data(grdData.RowIndex(mRow1), CONST_ORG_CODE) & " : " & mCArray.Data(grdData.RowIndex(mRow1), CONST_ORG_NAME)
End Property

Public Property Get SP_DESC1() As String
   SP_DESC1 = mCArray.Data(grdData.RowIndex(mRow1), CONST_SP_DESC)
End Property

Public Property Get SP_DESC2() As String
   SP_DESC2 = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_SP_DESC)
End Property

Public Property Get SP_DESC3() As String
   SP_DESC3 = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_SP_DESC)
End Property

Public Property Get SP_ID1() As String
   SP_ID1 = mCArray.Data(grdData.RowIndex(mRow1), CONST_SP_ID)
End Property

Public Property Get SP_ID2() As String
   SP_ID2 = mCArray.Data(grdData.RowIndex(mRow1 + 1), CONST_SP_ID)
End Property

Public Property Get SP_ID3() As String
   SP_ID3 = mCArray.Data(grdData.RowIndex(mRow1 + 2), CONST_SP_ID)
End Property

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim blnEdit As Boolean

   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   Me.enabled = True
   'blnEdit = (gUser.Org_Level = gOrgLevel.Region And (gUser.Org_Task = gOrgTask.Support Or gUser.Org_Task = gOrgTask.Maintenance)) Or _
   '   (gUser.Org_Level = gOrgLevel.Province And gUser.Org_Task = gOrgTask.Constract)
   blnEdit = cmdPermision.enabled
   If Not blnEdit Then
      GoTo BEFORE_EXIT
   End If
   Call Openform_Child(frmEMSS314a, , True)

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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Dim strOrgId As String
   Dim blnOrgFlag As Boolean
   Dim blnOwnOrg As Boolean

   blnOrgFlag = ( _
                  (gUser.Org_Level = gOrgLevel.Region) _
                  And _
                  (gUser.ORG_TASK = gOrgTask.Maintenance Or gUser.ORG_TASK = gOrgTask.Support) _
                Or _
                  (gUser.Org_Level = gOrgLevel.Province And gUser.ORG_TASK = gOrgTask.Constract) _
                )
   blnOwnOrg = (gUser.ORG_ID = mOrgID_List)
      
   If blnOrgFlag And blnOwnOrg Then
      cmdPermision.enabled = cBoolTag(cmdPermision.tag)
   Else
      cmdPermision.enabled = False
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

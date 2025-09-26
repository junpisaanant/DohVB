VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPrintCheque2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsPrintCheque2"
Private Const SCREEN_ID = "PrintCheque"
Private Const TITLE_NAME = "จัดพิมพ์เช็ค"
Private Const C_ORIENTATION = orLandscape

Private Const C_FONT_16_HEIGHT = 0.3
Private Const C_FONT_12_HEIGHT = 0.2

Private Const C_TWIPS_IN_INCH As Single = 1440
Private Const C_TWIPS_IN_CENT As Single = 567

' MEASURE in INCH
Private Const C_SIZE_HEIGHT_ENV10 As Single = 9.5
Private Const C_SIZE_WIDTH_ENV10 As Single = 4.13


' MEASURE in CENTIMETRE
Private Const C_SIZE_WIDTH_CHEQUE As Single = 24.5
Private Const C_SIZE_HEIGHT_CHEQUE As Single = 9
Private Const C_SIZE_WIDTH_STUB As Single = 6.5
Private Const C_HEIGHT_STUB_LINE As Single = 0.6
Private Const C_POS_STUB_DETAIL_X As Single = 2
Private Const C_POS_STUB_DETAIL_Y As Single = 0.7
Private Const C_POS_STUB_BALANCE_X As Single = 3.2
Private Const C_POS_STUB_BALANCE_Y As Single = 2.7
Private Const C_POS_CHEQUE_DATE_X As Single = 18.8
Private Const C_POS_CHEQUE_DATE_Y As Single = 1
Private Const C_WIDTH_CHEQUE_DATE_BOX As Single = 0.65
Private Const C_POS_PAYEE_X As Single = 8.5
Private Const C_POS_PAYEE_Y As Single = 2.7
Private Const C_POS_PAYEE_MARK_X As Single = 22.8
Private Const C_POS_PAYEE_MARK_Y As Single = 2.7
Private Const C_POS_CHEQUE_AMT_X As Single = 18
Private Const C_POS_CHEQUE_AMT_Y As Single = 4.5
Private Const C_POS_CHEQUE_AMT_TH_X As Single = 9.5
Private Const C_POS_CHEQUE_AMT_TH_Y As Single = 3.6



Private height_stub_line As Single
Private pos_X_stub As Single
Private pos_Y_stub As Single
Private pos_X_stub_balance As Single
Private pos_Y_stub_balance As Single
Private pos_X_ChequeDate As Single
Private pos_Y_ChequeDate As Single
Private width_ChequeDate_box As Single
Private pos_X_Payee As Single
Private pos_Y_Payee As Single
Private pos_X_PayeeOnlyMark As Single
Private pos_Y_PayeeOnlyMark As Single
Private pos_X_ChequeAmt As Single
Private pos_Y_ChequeAmt As Single
Private pos_X_ChequeAmtThai As Single
Private pos_Y_ChequeAmtThai As Single
Private minusStub As Single ' ตัวลบต้นขั้ว ถ้าพิมพ์ มีค่าเป็น 0
Private minusDiffWidth As Single
Private minusDiffHeight As Single
Private realPageWidth As Single
Private realPageHeight As Single

Private unit As String
Private width_stub As Single
Private size_width_cheque As Single
Private size_height_cheque As Single


Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String
Private mPrinterSetting() As String

Private Enum COL
   bf_amt
   CF_AMT
   CHEQUE_AMT
   CHEQUE_DATE
   CHEQUE_NO
   PAYEE
   update_datetime
   Update_User
   count
End Enum

Private Enum COL_SETTING
   C_NO = 0
   C_PRINTER_MODEL
   C_TRAY_FEED_CENTER
   C_CHEQUE_SIZE
   C_STUB_SIZE
   C_STATUS
   C_CHEQUE_W
   C_CHEQUE_H
   C_CHEQUE_STUB_W
   C_STUB_DETAIL_X
   C_STUB_DETAIL_Y
   C_STUB_BALANCE_X
   C_STUB_BALANCE_Y
   C_STUB_LINE_H
   C_CHEQUE_DATE_X
   C_CHEQUE_DATE_Y
   C_CHEQUE_DATE_BOX_W
   C_CHEQUE_PAYEE_X
   C_CHEQUE_PAYEE_Y
   C_CHEQUE_PAYEE_MARK_X
   C_CHEQUE_PAYEE_MARK_Y
   C_CHEQUE_AMT_TH_X
   C_CHEQUE_AMT_TH_Y
   C_CHEQUE_AMT_X
   C_CHEQUE_AMT_Y
   C_ORG_ID
   C_PRINT_SETTING_ID
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum



Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mCArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub
Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Previews = False
'   Set mcgrdArray = New CgrdArray
   
   If mParam("SAMPLE") <> "" Then
      Call GetDataSampler(errCode)
   Else
      Call GetData(errCode)
   End If
   If errCode = RET_OK Or errCode = RET_DATA_NOT_FOUND Then
      If Not PrintChequeSetting(errCode) Then GoTo BEFORE_EXIT
      Call PrintDetail
      Previews = True
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetPrintSetting(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim rowCount As Long
   
   GetPrintSetting = False
   

   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PRINT_SETTING_ID", mParam("PRINT_SETTING_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", ACTIVE_CODE) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_LstPrintChequeSetting", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   '   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   If rowCount > 1 Then
      MsgBox GetMsg(No_Data_Match, "เครื่องพิมพ์"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
      
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL_SETTING.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL_SETTING.C_PRINTER_MODEL, "PRINTER_MODEL")
   Call cls.SetValue(COL_SETTING.C_TRAY_FEED_CENTER, "TRAY_FEED_CENTER")
   Call cls.SetValue(COL_SETTING.C_STATUS, "STATUS")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_W, "CHEQUE_W")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_H, "CHEQUE_H")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_STUB_W, "CHEQUE_STUB_W")
   Call cls.SetValue(COL_SETTING.C_STUB_DETAIL_X, "STUB_DETAIL_X")
   Call cls.SetValue(COL_SETTING.C_STUB_DETAIL_Y, "STUB_DETAIL_Y")
   Call cls.SetValue(COL_SETTING.C_STUB_BALANCE_X, "STUB_BALANCE_X")
   Call cls.SetValue(COL_SETTING.C_STUB_BALANCE_Y, "STUB_BALANCE_Y")
   Call cls.SetValue(COL_SETTING.C_STUB_LINE_H, "STUB_LINE_H")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_DATE_X, "CHEQUE_DATE_X")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_DATE_Y, "CHEQUE_DATE_Y")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_DATE_BOX_W, "CHEQUE_DATE_BOX_W")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_PAYEE_X, "CHEQUE_PAYEE_X")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_PAYEE_Y, "CHEQUE_PAYEE_Y")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_PAYEE_MARK_X, "CHEQUE_PAYEE_MARK_X")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_PAYEE_MARK_Y, "CHEQUE_PAYEE_MARK_Y")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_AMT_TH_X, "CHEQUE_AMT_TH_X")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_AMT_TH_Y, "CHEQUE_AMT_TH_Y")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_AMT_X, "CHEQUE_AMT_X")
   Call cls.SetValue(COL_SETTING.C_CHEQUE_AMT_Y, "CHEQUE_AMT_Y")
   Call cls.SetValue(COL_SETTING.C_ORG_ID, "ORG_ID")
   Call cls.SetValue(COL_SETTING.C_PRINT_SETTING_ID, "PRINT_SETTING_ID")
     
   ReDim mPrinterSetting(COL_SETTING.C_COUNT)
   mPrinterSetting(COL_SETTING.C_PRINTER_MODEL) = cls.GetValue(COL_SETTING.C_PRINTER_MODEL)
   mPrinterSetting(COL_SETTING.C_TRAY_FEED_CENTER) = cls.GetValue(COL_SETTING.C_TRAY_FEED_CENTER)
   mPrinterSetting(COL_SETTING.C_STATUS) = cls.GetValue(COL_SETTING.C_STATUS)
   mPrinterSetting(COL_SETTING.C_CHEQUE_W) = cls.GetValue(COL_SETTING.C_CHEQUE_W)
   mPrinterSetting(COL_SETTING.C_CHEQUE_H) = cls.GetValue(COL_SETTING.C_CHEQUE_H)
   mPrinterSetting(COL_SETTING.C_CHEQUE_STUB_W) = cls.GetValue(COL_SETTING.C_CHEQUE_STUB_W)
   mPrinterSetting(COL_SETTING.C_STUB_DETAIL_X) = cls.GetValue(COL_SETTING.C_STUB_DETAIL_X)
   mPrinterSetting(COL_SETTING.C_STUB_DETAIL_Y) = cls.GetValue(COL_SETTING.C_STUB_DETAIL_Y)
   mPrinterSetting(COL_SETTING.C_STUB_BALANCE_X) = cls.GetValue(COL_SETTING.C_STUB_BALANCE_X)
   mPrinterSetting(COL_SETTING.C_STUB_BALANCE_Y) = cls.GetValue(COL_SETTING.C_STUB_BALANCE_Y)
   mPrinterSetting(COL_SETTING.C_STUB_LINE_H) = cls.GetValue(COL_SETTING.C_STUB_LINE_H)
   mPrinterSetting(COL_SETTING.C_CHEQUE_DATE_X) = cls.GetValue(COL_SETTING.C_CHEQUE_DATE_X)
   mPrinterSetting(COL_SETTING.C_CHEQUE_DATE_Y) = cls.GetValue(COL_SETTING.C_CHEQUE_DATE_Y)
   mPrinterSetting(COL_SETTING.C_CHEQUE_DATE_BOX_W) = cls.GetValue(COL_SETTING.C_CHEQUE_DATE_BOX_W)
   mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_X) = cls.GetValue(COL_SETTING.C_CHEQUE_PAYEE_X)
   mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_Y) = cls.GetValue(COL_SETTING.C_CHEQUE_PAYEE_Y)
   mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_MARK_X) = cls.GetValue(COL_SETTING.C_CHEQUE_PAYEE_MARK_X)
   mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_MARK_Y) = cls.GetValue(COL_SETTING.C_CHEQUE_PAYEE_MARK_Y)
   mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_TH_X) = cls.GetValue(COL_SETTING.C_CHEQUE_AMT_TH_X)
   mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_TH_Y) = cls.GetValue(COL_SETTING.C_CHEQUE_AMT_TH_Y)
   mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_X) = cls.GetValue(COL_SETTING.C_CHEQUE_AMT_X)
   mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_Y) = cls.GetValue(COL_SETTING.C_CHEQUE_AMT_Y)
   mPrinterSetting(COL_SETTING.C_ORG_ID) = cls.GetValue(COL_SETTING.C_ORG_ID)
   mPrinterSetting(COL_SETTING.C_PRINT_SETTING_ID) = cls.GetValue(COL_SETTING.C_PRINT_SETTING_ID)
   
   GetPrintSetting = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetPrintSetting")
   Err.Raise gErrhandler.LastErrNo, "GetPrintSetting", gErrhandler.LastErrMsg
End Function

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim rowCount As Long
   
   GetData = False
   

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", mParam("CHEQUE_ID")) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_UpdPrintCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   '   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.bf_amt, "BF_AMT")
   Call cls.SetValue(COL.CF_AMT, "CF_AMT")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.update_datetime, "UPDATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   
'    'Output
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.bf_amt) = cls.GetValue(COL.bf_amt)
      pData(COL.CF_AMT) = cls.GetValue(COL.CF_AMT)
      pData(COL.CHEQUE_AMT) = cls.GetValue(COL.CHEQUE_AMT)
      pData(COL.CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.PAYEE) = cls.GetValue(COL.PAYEE)
      pData(COL.update_datetime) = cls.GetValue(COL.update_datetime)
      pData(COL.Update_User) = cls.GetValue(COL.Update_User)
      mCArray.Add pData
   Next i
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function GetDataSampler(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim rowCount As Long
   
   GetDataSampler = False
   

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   
'    'Output
   ReDim pData(COL.count) As String
   ReDim pData(0 To COL.count) As String
   pData(COL.bf_amt) = "100000"
   pData(COL.CF_AMT) = "99000"
   pData(COL.CHEQUE_AMT) = "1000"
   pData(COL.CHEQUE_DATE) = "01/10/2555"
   pData(COL.CHEQUE_NO) = "9876543"
   pData(COL.PAYEE) = "บัญชีออมทรัพย์งานเงินทุนหมุนเวียนค่าเครื่องจักรกล กรมทางหลวง"
   pData(COL.update_datetime) = ""
   pData(COL.Update_User) = ""
   mCArray.Add pData
   
   GetDataSampler = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataSampler")
   Err.Raise gErrhandler.LastErrNo, "GetDataSampler", gErrhandler.LastErrMsg
End Function


Private Function PrintChequeSetting(errCode As Long) As Boolean
On Error GoTo ErrHandle
    
   PrintChequeSetting = False
   If Len(mParam("PRINT_SETTING_ID")) > 0 Then
      If GetPrintSetting(errCode) Then
             ' papersize ที่ใช้วาด
         realPageWidth = C_SIZE_HEIGHT_ENV10 * C_TWIPS_IN_INCH
         realPageHeight = C_SIZE_WIDTH_ENV10 * C_TWIPS_IN_INCH
         
         ' papersize ของ cheque ที่จะพิมพ์
         size_width_cheque = CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_W)) * C_TWIPS_IN_CENT
         size_height_cheque = CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_H)) * C_TWIPS_IN_CENT
         
         ' ขนาดที่ต่างกันของ cheque กับ papersize
         minusDiffWidth = realPageWidth - size_width_cheque
         If mPrinterSetting(COL_SETTING.C_TRAY_FEED_CENTER) = ACTIVE_CODE Then
            minusDiffHeight = (realPageHeight - size_height_cheque) / 2
         Else
            minusDiffHeight = (realPageHeight - size_height_cheque)
         End If
         
         width_stub = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_STUB_W)) * C_TWIPS_IN_CENT)
         height_stub_line = (CSng(mPrinterSetting(COL_SETTING.C_STUB_LINE_H)) * C_TWIPS_IN_CENT)
         pos_X_stub = (CSng(mPrinterSetting(COL_SETTING.C_STUB_DETAIL_X)) * C_TWIPS_IN_CENT) + minusDiffWidth
         pos_Y_stub = (CSng(mPrinterSetting(COL_SETTING.C_STUB_DETAIL_Y)) * C_TWIPS_IN_CENT) - (C_FONT_12_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
         pos_X_stub_balance = (CSng(mPrinterSetting(COL_SETTING.C_STUB_BALANCE_X)) * C_TWIPS_IN_CENT) + minusDiffWidth
         pos_Y_stub_balance = (CSng(mPrinterSetting(COL_SETTING.C_STUB_BALANCE_Y)) * C_TWIPS_IN_CENT) - (C_FONT_12_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
         pos_X_ChequeDate = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_DATE_X)) * C_TWIPS_IN_CENT) + minusDiffWidth
         pos_Y_ChequeDate = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_DATE_Y)) * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
         width_ChequeDate_box = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_DATE_BOX_W)) * C_TWIPS_IN_CENT)
         pos_X_Payee = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_X)) * C_TWIPS_IN_CENT) + minusDiffWidth
         pos_Y_Payee = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_Y)) * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
         pos_X_PayeeOnlyMark = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_MARK_X)) * C_TWIPS_IN_CENT) + minusDiffWidth
         pos_Y_PayeeOnlyMark = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_PAYEE_MARK_Y)) * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
         pos_X_ChequeAmt = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_X)) * C_TWIPS_IN_CENT) + minusDiffWidth
         pos_Y_ChequeAmt = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_Y)) * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
         pos_X_ChequeAmtThai = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_TH_X)) * C_TWIPS_IN_CENT) + minusDiffWidth
         pos_Y_ChequeAmtThai = (CSng(mPrinterSetting(COL_SETTING.C_CHEQUE_AMT_TH_Y)) * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
      End If
   Else
          ' papersize ที่ใช้วาด
      realPageWidth = C_SIZE_HEIGHT_ENV10 * C_TWIPS_IN_INCH
      realPageHeight = C_SIZE_WIDTH_ENV10 * C_TWIPS_IN_INCH
      
      ' papersize ของ cheque ที่จะพิมพ์
      size_width_cheque = C_SIZE_WIDTH_CHEQUE * C_TWIPS_IN_CENT
      size_height_cheque = C_SIZE_HEIGHT_CHEQUE * C_TWIPS_IN_CENT
      
      ' ขนาดที่ต่างกันของ cheque กับ papersize
      minusDiffWidth = realPageWidth - size_width_cheque
      minusDiffHeight = (realPageHeight - size_height_cheque) / 2
      
      width_stub = (C_SIZE_WIDTH_STUB * C_TWIPS_IN_CENT)
      height_stub_line = (C_HEIGHT_STUB_LINE * C_TWIPS_IN_CENT)
      pos_X_stub = (C_POS_STUB_DETAIL_X * C_TWIPS_IN_CENT) + minusDiffWidth
      pos_Y_stub = (C_POS_STUB_DETAIL_Y * C_TWIPS_IN_CENT) - (C_FONT_12_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
      pos_X_stub_balance = (C_POS_STUB_BALANCE_X * C_TWIPS_IN_CENT) + minusDiffWidth
      pos_Y_stub_balance = (C_POS_STUB_BALANCE_Y * C_TWIPS_IN_CENT) - (C_FONT_12_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
      pos_X_ChequeDate = (C_POS_CHEQUE_DATE_X * C_TWIPS_IN_CENT) + minusDiffWidth
      pos_Y_ChequeDate = (C_POS_CHEQUE_DATE_Y * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
      width_ChequeDate_box = (C_WIDTH_CHEQUE_DATE_BOX * C_TWIPS_IN_CENT)
      pos_X_Payee = (C_POS_PAYEE_X * C_TWIPS_IN_CENT) + minusDiffWidth
      pos_Y_Payee = (C_POS_PAYEE_Y * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
      pos_X_PayeeOnlyMark = (C_POS_PAYEE_MARK_X * C_TWIPS_IN_CENT) + minusDiffWidth
      pos_Y_PayeeOnlyMark = (C_POS_PAYEE_MARK_Y * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
      pos_X_ChequeAmt = (C_POS_CHEQUE_AMT_X * C_TWIPS_IN_CENT) + minusDiffWidth
      pos_Y_ChequeAmt = (C_POS_CHEQUE_AMT_Y * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
      pos_X_ChequeAmtThai = (C_POS_CHEQUE_AMT_TH_X * C_TWIPS_IN_CENT) + minusDiffWidth
      pos_Y_ChequeAmtThai = (C_POS_CHEQUE_AMT_TH_Y * C_TWIPS_IN_CENT) - (C_FONT_16_HEIGHT * C_TWIPS_IN_CENT) + minusDiffHeight
   End If
    

   If mParam("STUB") = "NO" Then
      minusStub = width_stub
   Else
      minusStub = 0
   End If
   
   PrintChequeSetting = True
    
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "PrintChequeSetting")
    Err.Raise gErrhandler.LastErrNo, "PrintChequeSetting", gErrhandler.LastErrMsg
End Function


Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim tmpDate As String
Dim strDate As String


Dim tmpCHQ_DATE As String
Dim tmpPayee As String
Dim tmpCHQ_ATM As String
Dim tmpBF As String
Dim tmpCF As String
Dim tmpN As String

   
   With mvsp
      .PhysicalPage = True
      .PaperSize = pprEnv10
      
      .Orientation = C_ORIENTATION
      
      .MarginTop = 0
      .MarginBottom = 0
      .MarginLeft = 0
      .MarginRight = 0

'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDDETAIL

      tmpCHQ_DATE = mCArray(1, CHEQUE_DATE)
      tmpPayee = mCArray(1, COL.PAYEE)
      tmpCHQ_ATM = Format_Money(mCArray(1, COL.CHEQUE_AMT))
      tmpBF = Format_Money(mCArray(1, COL.bf_amt))
      tmpCF = Format_Money(mCArray(1, COL.CF_AMT))
      tmpN = " - "


      If mParam("STUB") = "YES" Then
         .FontSize = G_SRH_FONTSIZEDETAIL
         'ส่วนต้นขั้ว พิพม์รายละเอียดเช็ค
         .currentX = pos_X_stub
         .currentY = pos_Y_stub
         .Text = tmpCHQ_DATE
         
         .currentX = pos_X_stub
         .currentY = .currentY + height_stub_line
         .Text = Left(tmpPayee, 25)
         
         .currentX = pos_X_stub
         .currentY = .currentY + height_stub_line
         .Text = tmpCHQ_ATM
         
         ' ส่วนต้นขั้ว ที่พิมพ์ยอดยกมา-ยกไป
         .currentX = pos_X_stub_balance
         .currentY = pos_Y_stub_balance
         .Text = tmpBF

         .currentX = pos_X_stub_balance
         .currentY = .currentY + height_stub_line
         .Text = tmpN

         .currentX = pos_X_stub_balance
         .currentY = .currentY + height_stub_line
         .Text = tmpBF

         .currentX = pos_X_stub_balance
         .currentY = .currentY + height_stub_line
         .Text = tmpCHQ_ATM

         .currentX = pos_X_stub_balance
         .currentY = .currentY + height_stub_line
         .Text = tmpN

         .currentX = pos_X_stub_balance
         .currentY = .currentY + height_stub_line
         .Text = tmpCF

      End If
      .FontSize = G_SRH_FONTSIZETOP
      .currentX = pos_X_Payee
      .currentY = pos_Y_Payee
      .Text = tmpPayee
      
      If mParam("SLASH") = "YES" Then
         .currentX = pos_X_PayeeOnlyMark
         .currentY = pos_Y_PayeeOnlyMark
         .Text = "\\\\\"
      End If
      
      .currentX = pos_X_ChequeAmt
      .currentY = pos_Y_ChequeAmt
      .Text = "*" & tmpCHQ_ATM & "*"
      
      .currentX = pos_X_ChequeAmtThai
      .currentY = pos_Y_ChequeAmtThai
      .Text = "*" & ConvertBathtoString(mCArray(1, COL.CHEQUE_AMT)) & "*"
          
      ' พิมพ์วันที่เช็คในกล่องวันที่
      .currentY = pos_Y_ChequeDate
      
      tmpCHQ_DATE = Replace(tmpCHQ_DATE, "/", "")
      i = 1
      For i = 0 To Len(tmpCHQ_DATE) - 1
         .currentX = (pos_X_ChequeDate + (i * width_ChequeDate_box))
         .Text = Mid$(tmpCHQ_DATE, i + 1, 1)
      Next i
      
      
      
    .EndDoc

      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
   'Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

'Private Sub mvsp_NewPage()
'On Error GoTo ErrHandle
'   Dim TextAlign As TextAlignSettings
'   Dim blnFItalic As Boolean
'   Dim blnFUnderLine As Boolean
'   Dim blnFBold As Boolean
'   Dim intFSize As Integer
'   Dim tblBorder As TableBorderSettings
'   Dim strBudget As String
'   Dim strDate As String
'   Dim pcol() As Long
'   Dim strFormat As String
'
'   With mvsp
'      blnFBold = .FontBold
'      intFSize = .FontSize
'      tblBorder = tbNone
'      .TableBorder = tblBorder
'      .FontSize = intFSize
'      .FontBold = blnFBold
'
'   End With
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
'   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
'End Sub

'Private Sub PrintHeader()
'On Error GoTo ErrHandle
'
'
'Dim pcol() As Long
'Dim tbdTemp As TableBorderSettings
'Dim strprint  As String
'Dim sTableHead As String
'
'Dim i As Long
'   If Not mblnPrintHeader Then Exit Sub
'
'
'   mvsp.FontName = G_FONTNAMEHEADER
'   mvsp.FontSize = G_FONTSIZEHEADER
'   mvsp.FontBold = True
'
'
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
'   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
'End Sub






VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF202"
Private Const SCREEN_ID = "EMSF202"
Private Const TITLE_NAME = "บัญชีอัตราค่าเช่าเครื่องจักรกล"
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<42|<38|>20;"
Private Const lngTotal_column As Long = 8
Private Const COLUMN_FORMAT  As String = "^6|^9|^7|^35|^10|^11|^11|^11;"
Private Const DETAIL_FORMAT  As String = ">6|^9|^7|<35|^10|^11|>11|>11;"

Private Const CONST_COL_COUNT = 11
Private Const CONST_EQ_TYPE_CODE = 0
Private Const CONST_EQ_TYPE_NAME = 1
Private Const CONST_RENT_GROUP_CODE = 2
Private Const CONST_RENT_GROUP_NAME = 3
Private Const CONST_RENT_JOB_CODE = 4
Private Const CONST_RENT_JOB_NAME = 5
Private Const CONST_RENT_TYPE_CODE = 6
Private Const CONST_RENT_TYPE_NAME = 7
Private Const CONST_RENT_WORK_RATE = 8
Private Const CONST_RENT_WAIT_RATE = 9


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean

Private mRate_id As String
Private APPR_DATE As String
Private EFF_DATE As String
Private Remark As String
Dim strprint As String
Dim pCol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String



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
'Set mcgrdArray = RHS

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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function






Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      
      Call printfooter

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strformat As String
   With mVSP
      
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      
      
      If mParam("BUDGET_EQUIP_TYPE") = gBudgetEquipType.NonGov_Code Then
         strBudget = gBudgetEquipType.NonGov_Desc
      Else
         strBudget = gBudgetEquipType.Gov_Desc
      End If
      
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP

                   
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & strBudget, pCol())
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL

      Call .AddTable(C_HEAD_FILE_FORMAT1, "", "เลขที่ " & mParam("DOC_NO") & " ลงวันที่ " & APPR_DATE & "|" & "เริ่มใช้วันที่" & ThaiLongDate(DateDMY2YMD(EFF_DATE)) & "|" & "หน้าที่ : " & mVSP.CurrentPage, pCol())
      strformat = "<75|>25;"
      strDate = GetServerUserDate(True)
      Call .AddTable(strformat, "", "หมายเหตุ : " & Remark & "|" & "วันที่พิมพ์ : " & strDate, pCol())
      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle


Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim dbstart_Y As Double
Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   dbstart_Y = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 8)
   sTableHead = "ที่|กลุ่ม|กลุ่ม|รายละเอียด|รหัสค่าเช่า|ประเภท|อัตรา|อัตรารองาน;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   sTableHead = "|เครื่องจักร|ค่าเช่า|||ค่าเช่า|ปฏิบัติงาน|;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 8)
   For i = 1 To lngTotal_column
      Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, i, mVSP.currentY, dbstart_Y)
   Next i
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dbstart_Y)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim strprint As String
Dim pCol() As Long
   GetData = False
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", mParam("ORG_CENTER")) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E2_LstGenRate", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_LstGenRate" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_LstGenRate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , "Label3.Caption") Then GoTo BEFORE_EXIT

   'Output Data
   
      mRate_id = gSASc.SASDGetValue(rcode, "RATE_ID")
      APPR_DATE = UserDateToThai(gSASc.SASDGetValue(rcode, "APPR_DATE"))
      EFF_DATE = UserDateToThai(gSASc.SASDGetValue(rcode, "EFF_DATE"))
      Remark = gSASc.SASDGetValue(rcode, "REMARK")
   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   Set mArray = New CgrdArray
   mArray.Init (CONST_COL_COUNT)
   mArray.Clear
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_EQ_TYPE_CODE) = pDataReturn(0)
      pData(CONST_EQ_TYPE_NAME) = pDataReturn(1)
      pData(CONST_RENT_GROUP_CODE) = pDataReturn(2)
      pData(CONST_RENT_GROUP_NAME) = pDataReturn(3)
      pData(CONST_RENT_JOB_CODE) = pDataReturn(4)
      pData(CONST_RENT_JOB_NAME) = pDataReturn(5)
      pData(CONST_RENT_TYPE_NAME) = pDataReturn(6) & Space$(1) & pDataReturn(7)
      pData(CONST_RENT_WORK_RATE) = pDataReturn(8)
      pData(CONST_RENT_WAIT_RATE) = pDataReturn(9)
      mArray.Add pData
   Next i


   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long

   Operate = False
      With mVSP

      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION
'      ReDim sum_tot(CONST_SUM_RENT) As Double
      If Not GetData(errcode) Then Exit Function
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
         For i = 1 To mArray.ItemCount
            
            strprint = Format(i, "#,##0") & "|"
            If OldEQTypeCode <> mArray(i, CONST_EQ_TYPE_CODE) Then
               strprint = strprint & mArray(i, CONST_EQ_TYPE_CODE) & "|"
               OldEQTypeCode = mArray(i, CONST_EQ_TYPE_CODE)
               OldRentCode = ""
            Else
               strprint = strprint & "|"
            End If
            If OldRentCode <> mArray(i, CONST_RENT_GROUP_CODE) Then
               strprint = strprint & mArray(i, CONST_RENT_GROUP_CODE) & "|"
               strprint = strprint & mArray(i, CONST_RENT_GROUP_NAME) & "|"
               OldRentCode = mArray(i, CONST_RENT_GROUP_CODE)
            Else
               strprint = strprint & "|"
               strprint = strprint & "|"
            End If
            
            strprint = strprint & mArray(i, CONST_RENT_JOB_NAME) & "|"
            strprint = strprint & mArray(i, CONST_RENT_TYPE_NAME) & "|"
            strprint = strprint & Format(mArray(i, CONST_RENT_WORK_RATE), "#,##0.00") & "|"
            strprint = strprint & Format(mArray(i, CONST_RENT_WAIT_RATE), "#,##0.00") & ";"
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol)
         Next i
      
      .EndDoc
      
      
      End With
         

      
      
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim oldsize As Long
   oldsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUserName
   mVSP.currentX = XX
   mVSP.currentY = yy
    mVSP.FontSize = oldsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub






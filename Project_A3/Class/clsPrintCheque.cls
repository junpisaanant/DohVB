VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPrintCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsPrintCheque"
Private Const SCREEN_ID = "PrintCheque"
Private Const TITLE_NAME = "จัดพิมพ์เช็ค"
Private Const C_ORIENTATION = orLandscape


Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2 As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^30|^!15|^!10|<!30|^!15;"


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

   
'   Set mcgrdArray = New CgrdArray
   
      Call GetData(errCode)
   If errCode = RET_OK Or errCode = RET_DATA_NOT_FOUND Then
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


Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim Rowcount As Long
   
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
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.bf_amt, "BF_AMT")
   Call cls.SetValue(COL.CF_AMT, "CF_AMT")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.update_datetime, "UPDATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   
'    'Output
   For i = 0 To Rowcount - 1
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


      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "^10|^10|^42|^20|^18;"
      COLUMN_FORMAT2 = "^10|^10|^42|^20|^18;"
      DETAIL_FORMAT = "^10|^10|<42|>20|>18;"

     With mvsp
      
      .Orientation = C_ORIENTATION
      .MarginTop = 150
      .MarginBottom = G_MARGINBOTTOM
       .MarginLeft = 2707.5
      .MarginRight = 0
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      

'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = True  'G_FONTBOLDDETAIL
         .TableBorder = tbNone
         
         
         tmpCHQ_DATE = mCArray(1, CHEQUE_DATE)
         tmpPayee = mCArray(1, COL.PAYEE)
         tmpCHQ_ATM = Format_Money(mCArray(1, COL.CHEQUE_AMT))
         tmpBF = Format_Money(mCArray(1, COL.bf_amt))
         tmpCF = Format_Money(mCArray(1, COL.CF_AMT))
         tmpN = " - "
         
         If mParam("HEADER") = "NO" Then
         tmpCHQ_DATE = ""
         tmpPayee = ""
         tmpCHQ_ATM = ""
         tmpBF = ""
         tmpCF = ""
         tmpN = ""
         End If
                  
            tmpDate = mCArray(1, COL.CHEQUE_DATE)
            strprint = "|| " & Mid(tmpDate, 1, 1) & "      " & Mid(tmpDate, 2, 1) & "      " & Mid(tmpDate, 4, 1) & "     " & _
                              Mid(tmpDate, 5, 1) & "     " & Mid(tmpDate, 7, 1) & "     " & Mid(tmpDate, 8, 1) & "     " & _
                              Mid(tmpDate, 9, 1) & "     " & Mid(tmpDate, 10, 1) & "|;"
         .StartTable

               Call .AddTable("^10|<25|^40|<25|;", "", "|" & tmpCHQ_DATE & strprint, pcol())
               Call .AddTable("^10|<25|^40|<25|;", "", "|" & tmpPayee & "|||;", pcol())
               
               Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
               Call .TableCell(taLeftMiddle, tcAlign, 1, 4)

         .EndTable

            strprint = "|" & tmpCHQ_ATM & "||;"
            Call .AddTable_MAdj(">10|<15|^75;", strprint, pcol(), "")
            
            strprint = ""
            If mParam("SLASH") = "YES" Then strprint = "\\\\\\\  "
            
            .StartTable
               Call .AddTable("<10|^15|5|^45|25;", "", "|" & tmpBF & "||" & mCArray(1, COL.PAYEE) & "|" & strprint & "|;", pcol())
               Call .TableCell(19, tcFontSize, 1, 4)
               
               Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
               
               Call .AddTable("<10|^15|5|^45|25;", "", "|" & tmpN & "||* " & ConvertBathtoString(mCArray(1, COL.CHEQUE_AMT)) & " *||;", pcol())
               Call .AddTable("<10|^15|5|^45|25;", "", "|" & tmpBF & "|||;", pcol())
               
               Call .TableCell(2, tcRowSpan, 2, 4, 3, 4)
               Call .TableCell(taCenterMiddle, tcAlign, 2, 4)
               Call .TableCell(19, tcFontSize, 2, 4)
               
               Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
               Call .TableCell(taRightMiddle, tcAlign, 1, 5)
               Call .TableCell(30, tcFontSize, 1, 5)
               
               Call .AddTable("<10|^15|5|^45|25;", "", "|" & tmpCHQ_ATM & "|||* " & Format_Money(mCArray(1, COL.CHEQUE_AMT)) & " *|;", pcol())
               Call .TableCell(19, tcFontSize, 4, 5)
               Call .TableCell(taCenterMiddle, tcAlign, 4, 2)
               Call .AddTable("<10|^15|5|^45|25;", "", "|" & tmpN & "||||;", pcol())
               Call .TableCell(2, tcRowSpan, 4, 5, 5, 5)
            .EndTable
               
            
'            strprint = "|" & tmpCHQ_ATM & "||* " & Format_Money(mCArray(1, COL.CHEQUE_AMT)) & " *|;"
'            Call .AddTable_MAdj("<10|^15|^50|<25;", strprint, pcol(), "")
'            strprint = "|" & tmpN & "||;"
'            Call .AddTable_MAdj("<10|^15|^75;", strprint, pcol(), "")
            strprint = "|" & tmpCF & "||;"
            Call .AddTable_MAdj("<10|^15|^75;", strprint, pcol(), "")
            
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

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   
   With mvsp
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = tbNone
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim strprint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub




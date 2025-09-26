VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS611"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSS611"
Private Const C_REPORT_NO As String = "EMSS611"
Private Const mSERVICE_OPTION As String = "2"   ' not check limit
Private mAgrd As CgrdArray

Private Const C_COLUMN = 3
Private Const C_MAKE_CODE = 0
Private Const C_MAKE_NAME = 1
Private Const C_REMARK = 2

'20/10/2004
Private Const C_M_Column = 4
Private Const C_M_MAKE_ID = 0
Private Const C_M_MAKE_CODE = 1
Private Const C_M_MAKE_NAME = 2
Private Const C_M_REMARK = 3
'20/10/2004

Private mMAKE_CODE_FROM As String
Private mMAKE_CODE_TO As String
Private mMAKE_NAME As String
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private flagLastRec As Boolean

Public Property Let LET_VSP(pValue As SVSP)
   Set mvsp = pValue
End Property

Public Property Let MAKE_CODE_FR(pValue As String)
   mMAKE_CODE_FROM = pValue
End Property

Public Property Let MAKE_CODE_TO(pValue As String)
   mMAKE_CODE_TO = pValue
End Property

Public Property Let MAKE_NAME(pValue As String)
   mMAKE_NAME = pValue
End Property

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim pCol() As Long
Dim pformat As String
Dim pData As String
Dim i As Long

With mvsp

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .FontBold = False
   pData = "รหัสยี่ห้อพัสดุ|ชื่อยี่ห้อพัสดุ|หมายเหตุ"
   pformat = "^2|^4|^4" & VSP_NEW_LINE
   Call .AddTable(pformat, "", pData, pCol)

   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
   Set mAgrd = New CgrdArray
   Call mAgrd.init(C_COLUMN)
End Sub

Private Sub Class_Terminate()
   Set mAgrd = Nothing
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle


      If flagLastRec = True Then
         mvsp.CancelPrintFile = False
      Else
         mvsp.CancelPrintFile = True
      End If
      
      Call PrintFooterGlobal(mvsp, C_REPORT_NO)

      mvsp.CancelPrintFile = False
     

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim REPORT_NAME As String
Dim pCol() As Long
Dim tbbordor As TableBorderSettings
   
   If mvsp.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mvsp.SaveFile Then
         If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
      End If
   End If
   
   tbbordor = mvsp.TableBorder
   mvsp.TableBorder = tbNone

   mvsp.FontBold = G_FONTBOLDTOP
   mvsp.FontName = G_FONTNAMETOP
   mvsp.FontSize = G_FONTSIZETOP
   mvsp.FontBold = True

   
   mvsp.FontBold = True
   REPORT_NAME = "รายงานข้อมูลยี่ห้อพัสดุ"
   Call mvsp.AddTable("^20|^60|>20" & VSP_NEW_LINE, "", "|" & REPORT_NAME & "|หน้าที่ : " & mvsp.CurrentPage & VSP_NEW_LINE, pCol)

   mvsp.FontBold = False
   mvsp.TableBorder = tbbordor
   Call PrintHeaderTable

   
   mvsp.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E6_RepEMSS611() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sOutput As String
Dim sRow As Long
Dim i As Long
Dim pData() As String
Dim pMsg As String
Dim blnMName As String
Dim blnEOF As Boolean
Dim blnFlagOverLimitRows As Boolean
Dim pData2() As String

Dim out_MAKE_CODE As String
Dim out_MAKE_NAME As String
Dim out_REMARK As String

Dim lng_MAKE_CODE As Long
Dim lng_MAKE_NAME As Long
Dim lng_REMARK As Long

   E6_RepEMSS611 = False
   pSASDIN = gSASc.SASDAlloc
      
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION", mSERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Len(Trim$(mMAKE_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_CODE", mMAKE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mMAKE_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_CODE_TO", mMAKE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mMAKE_NAME)) > 0 Then
      Call ReplaceStarWithPercent(mMAKE_NAME, blnMName)
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_NAME", mMAKE_NAME) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_NAME_LIKE", blnMName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   
   End If
   ' If Not AddEXtra_Var(gSASc, pSASDIN) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_LstMake", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
'''   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   
   '20/10/2004
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

      blnFlagOverLimitRows = True
   
   ElseIf Not SASDShow_Return_Get(gSASc, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If
   '20/10/2004
   
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
'''   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROWS"))
   mAgrd.Clear

'''ReDim pData(C_COLUMN - 1) As String
'''
'''   For i = 0 To sRow - 1
'''      pData(C_MAKE_CODE) = gSASc.SASDGetValue(pSASDOUT, "MAKE_CODE" & "[" & i & "]")
'''      pData(C_MAKE_NAME) = gSASc.SASDGetValue(pSASDOUT, "MAKE_NAME" & "[" & i & "]")
'''      pData(C_REMARK) = gSASc.SASDGetValue(pSASDOUT, "REMARK" & "[" & i & "]")
'''      mAgrd.Add pData
'''   Next i

'20/10/2004
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   ReDim pData(C_COLUMN - 1) As String

   out_MAKE_CODE = gSASc.SASDGetValue(pSASDOUT, "MAKE_CODE")
   out_MAKE_NAME = gSASc.SASDGetValue(pSASDOUT, "MAKE_NAME")
   out_REMARK = gSASc.SASDGetValue(pSASDOUT, "REMARK")
      
   lng_MAKE_CODE = 1
   lng_MAKE_NAME = 1
   lng_REMARK = 1
      
   For i = 0 To sRow - 1
      pData(C_MAKE_CODE) = Trim$(GetParam(out_MAKE_CODE, lng_MAKE_CODE, blnEOF))
      pData(C_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
      pData(C_REMARK) = Trim$(GetParam(out_REMARK, lng_REMARK, blnEOF))
      mAgrd.Add pData
   Next i
   '20/10/2004

   E6_RepEMSS611 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_RepEMSS611")
   Err.Raise gErrhandler.LastErrNo, "E6_RepEMSS611", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim pformat As String
   Dim pData As String
   Dim pCol() As Long
   Dim pDOHCount As Long
   PrintReport = False
   
   Call E6_RepEMSS611
    
   With mvsp
   .Orientation = orPortrait
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .FontSize = G_FONTSIZEDETAIL
   .TableBorder = tbAll
   flagLastRec = False
   .StartDoc
   For i = 1 To mAgrd.ItemCount
      
      pformat = "^2|<4|<4" & VSP_NEW_LINE
      pData = mAgrd.data(i, C_MAKE_CODE) & "|" & _
      mAgrd.data(i, C_MAKE_NAME) & "|" & _
      mAgrd.data(i, C_REMARK) & "|" & VSP_NEW_LINE

      .TableBorder = tbAll
      mvsp.FontBold = False
      Call mvsp.AddTable(pformat, "", pData, pCol())
      pDOHCount = pDOHCount + 1
   Next i
   mvsp.FontBold = True
   .TableBorder = tbNone
   Call mvsp.AddTable("<20|<80" & VSP_NEW_LINE, "", "รวมรหัสยี่ห้อพัสดุ" & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pCol())
   flagLastRec = True
   .EndDoc
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


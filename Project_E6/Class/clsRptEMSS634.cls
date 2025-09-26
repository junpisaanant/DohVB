VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS634"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSS634"
Private Const C_REPORT_NO As String = "EMSS634"
Private Const mSERVICE_OPTION As String = "2"   ' not check limit
Private mAgrd As CgrdArray

Private Const C_COLUMN = 11
Private Const C_PART_CODE = 0
Private Const C_PART_NAME = 1
Private Const C_PART_TYPE_CODE = 2
Private Const C_PART_TYPE_NAME = 3
Private Const C_UNIT_SHORT_NAME = 4
Private Const C_MAKE_CODE = 5
Private Const C_MAKE_NAME = 6
Private Const C_PART_SIZE = 7
Private Const C_PART_MODEL = 8
Private Const C_REMARK = 9
Private Const C_STATUS = 10
Private retCode As String
Private mMAKE_CODE As String
Private mMAKE_NAME As String
Private mPART_CODE As String
Private mPART_NAME As String
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private flagLastRec As Boolean


Public Property Let LET_VSP(pValue As SVSP)
   Set mvsp = pValue
End Property

Public Property Let make_code(pValue As String)
   mMAKE_CODE = pValue
End Property

Public Property Let MAKE_NAME(pValue As String)
   mMAKE_NAME = pValue
End Property
Public Property Let PART_CODE(pValue As String)
   mPART_CODE = pValue
End Property

Public Property Let PART_NAME(pValue As String)
   mPART_NAME = pValue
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
   pData = "รหัสยี่ห้อ|ชื่อยี่ห้อพัสดุ|หมายเลขพัสดุ|ชื่อพัสดุ|ประเภทพัสดุ|หน่วยนับ|ขนาดพัสดุ|รุ่น|หมายเหตุ|สถานะ" & VSP_NEW_LINE
   pformat = "^6|^14|^19|^14|^8|^7|^9|^10|^8|^5" & VSP_NEW_LINE
   Call .AddTable(pformat, "", pData, pCol, , , , , , , , , True)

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
   
   If flagLastRec = True Then mvsp.CancelPrintFile = False
   
   tbbordor = mvsp.TableBorder
   mvsp.TableBorder = tbNone

   mvsp.FontBold = G_FONTBOLDTOP
   mvsp.FontName = G_FONTNAMETOP
   mvsp.FontSize = G_FONTSIZETOP
   mvsp.FontBold = True

   mvsp.FontBold = True
   REPORT_NAME = "รายงานข้อมูลรหัสพัสดุ"
   Call mvsp.AddTable("^20|^60|>20" & VSP_NEW_LINE, "", "|" & REPORT_NAME & "|" & VSP_NEW_LINE, pCol)
   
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

Private Function E6_RepEMSS634() As Boolean
On Error GoTo ErrHandle
Dim blnPCode As String, blnPName As String, blnMCode As String, blnMName As String
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sOutput As String
Dim sRow As Long
Dim i As Long
Dim pData() As String
Dim pMsg As String

Dim out_PART_CODE As String
Dim out_PART_NAME As String
Dim out_PART_TYPE_CODE As String
Dim out_PART_TYPE_NAME As String
Dim out_UNIT_SHORT_NAME As String
Dim out_PART_SIZE As String
Dim out_PART_MODEL As String
Dim out_REMARK As String
Dim out_Status As String
Dim out_MAKE_CODE As String
Dim out_MAKE_NAME As String

Dim lng_PART_CODE As Long
Dim lng_PART_NAME As Long
Dim lng_PART_TYPE_CODE As Long
Dim lng_PART_TYPE_NAME As Long
Dim lng_UNIT_SHORT_NAME As Long
Dim lng_PART_SIZE As Long
Dim lng_PART_MODEL As Long
Dim lng_REMARK As Long
Dim lng_Status As Long
Dim lng_MAKE_CODE As Long
Dim lng_MAKE_NAME As Long


Dim blnEOF As Boolean
   E6_RepEMSS634 = False
   pSASDIN = gSASc.SASDAlloc
      
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION", mSERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "PART_TYPE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   
   
   If Len(Trim$(mMAKE_CODE)) > 0 Then
      Call ReplaceStarWithPercent(mMAKE_CODE, blnMCode)
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_CODE", mMAKE_CODE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_CODE_LIKE", blnMCode) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   
   
   If Len(Trim$(mMAKE_NAME)) > 0 Then
      Call ReplaceStarWithPercent(mMAKE_NAME, blnMName)
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_NAME", mMAKE_NAME) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_NAME_LIKE", blnMName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASDIN, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   
   End If
   
   If Len(Trim$(mPART_CODE)) > 0 Then
      Call ReplaceStarWithPercent(mPART_CODE, blnPCode)
      If Not SASDAddVar(gSASc, pSASDIN, "PART_CODE", mPART_CODE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASDIN, "PART_CODE_LIKE", blnPCode) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASDIN, "PART_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mPART_NAME)) > 0 Then
      Call ReplaceStarWithPercent(mPART_NAME, blnPName)
      If Not SASDAddVar(gSASc, pSASDIN, "PART_NAME", mPART_NAME) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASDIN, "PART_NAME_LIKE", blnPName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASDIN, "PART_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   
   ' If Not AddEXtra_Var(gSASc, pSASDIN) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_LstPart", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   retCode = sData
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not modUtil.SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mAgrd.Clear
   ReDim pData(C_COLUMN - 1) As String
   

   out_PART_CODE = SASDGetValue(gSASc, pSASDOUT, "PART_CODE")
   out_PART_NAME = SASDGetValue(gSASc, pSASDOUT, "PART_NAME")
   out_MAKE_CODE = SASDGetValue(gSASc, pSASDOUT, "MAKE_CODE")
   out_MAKE_NAME = SASDGetValue(gSASc, pSASDOUT, "MAKE_NAME")
   'out_PART_TYPE_ID = SASDGetValue(gSASc, pSASDOUT, "PART_TYPE_ID")
   out_PART_TYPE_CODE = SASDGetValue(gSASc, pSASDOUT, "PART_TYPE_CODE")
   out_PART_TYPE_NAME = SASDGetValue(gSASc, pSASDOUT, "PART_TYPE_NAME")
   out_UNIT_SHORT_NAME = SASDGetValue(gSASc, pSASDOUT, "UNIT_SHORT_NAME")
   out_PART_SIZE = SASDGetValue(gSASc, pSASDOUT, "PART_SIZE")
   out_PART_MODEL = SASDGetValue(gSASc, pSASDOUT, "PART_MODEL")
   out_REMARK = SASDGetValue(gSASc, pSASDOUT, "REMARK")
   out_Status = SASDGetValue(gSASc, pSASDOUT, "STATUS")
   
   lng_PART_CODE = 1: lng_PART_NAME = 1
   lng_PART_TYPE_CODE = 1: lng_PART_TYPE_NAME = 1
   lng_UNIT_SHORT_NAME = 1:    lng_PART_SIZE = 1
   lng_PART_MODEL = 1:   lng_REMARK = 1
   lng_Status = 1: lng_MAKE_CODE = 1
   lng_MAKE_NAME = 1

   
   
   
   For i = 0 To sRow - 1
      pData(C_PART_CODE) = Trim$(GetParam(out_PART_CODE, lng_PART_CODE, blnEOF))
      pData(C_PART_NAME) = Trim$(GetParam(out_PART_NAME, lng_PART_NAME, blnEOF))
      pData(C_PART_TYPE_CODE) = Trim$(GetParam(out_PART_TYPE_CODE, lng_PART_TYPE_CODE, blnEOF))
      pData(C_PART_TYPE_NAME) = Trim$(GetParam(out_PART_TYPE_NAME, lng_PART_TYPE_NAME, blnEOF))
      pData(C_UNIT_SHORT_NAME) = Trim$(GetParam(out_UNIT_SHORT_NAME, lng_UNIT_SHORT_NAME, blnEOF))
      pData(C_PART_SIZE) = Trim$(GetParam(out_PART_SIZE, lng_PART_SIZE, blnEOF))
      pData(C_PART_MODEL) = Trim$(GetParam(out_PART_MODEL, lng_PART_MODEL, blnEOF))
      pData(C_REMARK) = Trim$(GetParam(out_REMARK, lng_REMARK, blnEOF))
      
      If Trim$(GetParam(out_Status, lng_Status, blnEOF)) = "Y" Then
         pData(C_STATUS) = "ใช้งาน"
      Else
         pData(C_STATUS) = "ยกเลิก"
      End If
      
      pData(C_MAKE_CODE) = Trim$(GetParam(out_MAKE_CODE, lng_MAKE_CODE, blnEOF))
      pData(C_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
      mAgrd.Add pData
   Next i
   E6_RepEMSS634 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_RepEMSS634")
   Err.Raise gErrhandler.LastErrNo, "E6_RepEMSS634", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim pformat As String
   Dim pData As String
   Dim pCol() As Long
   Dim pDOHCount As Long
   PrintReport = False
   
   Call E6_RepEMSS634
   If retCode = RET_OBJECT_IS_TOO_BIG Then Exit Function
   With mvsp
   .Orientation = orLandscape
   .MarginLeft = 500
   .MarginRight = 500
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .FontSize = G_FONTSIZEDETAIL
   .TableBorder = tbAll
   .StartDoc
   For i = 1 To mAgrd.ItemCount
      
      pformat = "^6|<14|<19|<14|^8|<7|<9|<10|<8|<5" & VSP_NEW_LINE
      pData = mAgrd.data(i, C_MAKE_CODE) & "|" & _
               mAgrd.data(i, C_MAKE_NAME) & "|" & _
               mAgrd.data(i, C_PART_CODE) & "|" & _
               mAgrd.data(i, C_PART_NAME) & "|" & _
               mAgrd.data(i, C_PART_TYPE_CODE) & "|" & _
               mAgrd.data(i, C_UNIT_SHORT_NAME) & "|" & _
               mAgrd.data(i, C_PART_SIZE) & "|" & _
               mAgrd.data(i, C_PART_MODEL) & "|" & _
               mAgrd.data(i, C_REMARK) & "|" & _
               mAgrd.data(i, C_STATUS) & VSP_NEW_LINE

      .TableBorder = tbAll
      mvsp.FontBold = False
      Call mvsp.AddTable(pformat, "", pData, pCol(), , , , , , , , , True)
      pDOHCount = pDOHCount + 1
   Next i
   mvsp.FontBold = True
   .TableBorder = tbNone
   Call mvsp.AddTable("<20|<80" & VSP_NEW_LINE, "", "รวมรหัสพัสดุ" & "|" & Format$(pDOHCount, "#,##0" & "    รายการ"), pCol())
   .EndDoc
   End With
   Call PrintOverlayPageNo(mvsp, , 0)
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function




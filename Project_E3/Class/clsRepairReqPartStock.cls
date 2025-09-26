VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepairReqPartStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRepairReqPartStock"

Private mPartReqID As String    ' HEADER
Private mDocDate As String
Private mDocNo As String
Private mSumExpense As String
Private mRemainExpense As String
Private mUseExpense As String

Private mDetailCArray As CGrdArray ' DETAIL

'PartID          ' DATA IN GRID DETAIL
'PartCode        '
'PartName        '
'UnitID          '
'UnitCode        '
'UnitShortName   '
'Quantity        '
'UnitPrice       '
'Price           '


Public Property Get PartReqID() As String
   PartReqID = mPartReqID
End Property

Public Property Let PartReqID(val As String)
   mPartReqID = val
End Property

Public Property Get DocDate() As String
   DocDate = mDocDate
End Property

Public Property Let DocDate(val As String)
   mDocDate = val
End Property

Public Property Get DocNo() As String
   DocNo = mDocNo
End Property

Public Property Let DocNo(val As String)
   mDocNo = val
End Property

Public Property Get SumExpense() As String
   SumExpense = mSumExpense
End Property

Public Property Let SumExpense(val As String)
   mSumExpense = val
End Property

Public Property Get RemainExpense() As String
   RemainExpense = mRemainExpense
End Property

Public Property Let RemainExpense(val As String)
   mRemainExpense = val
End Property

Public Property Get UseExpense() As String
   UseExpense = mUseExpense
End Property

Public Property Let UseExpense(val As String)
   mUseExpense = val
End Property

Public Property Get DetailCArray() As CGrdArray
   Set DetailCArray = mDetailCArray
End Property

Public Property Let DetailCArray(val As CGrdArray)
   Set mDetailCArray = val
End Property

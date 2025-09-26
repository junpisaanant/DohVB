VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsCommitte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "Committe"

Private sInform As String
Private sCommitteTypeName As String
Private sResult As String
Private sFind As String
Private sQuantity As String
Private sDocNo As String
Private sComName1 As String
Private sComName2 As String
Private sComName3 As String
Private sSignName As String
Private sSignPos As String

Public Property Get Result() As String
   Result = sResult
End Property
Public Property Let Result(value As String)
   sResult = value
End Property
Public Property Get SignPos() As String
   SignPos = sSignPos
End Property
Public Property Let SignPos(value As String)
   sSignPos = value
End Property
Public Property Get SignName() As String
   SignName = sSignName
End Property
Public Property Let SignName(value As String)
   sSignName = value
End Property
Public Property Get Inform() As String
   Inform = sInform
End Property
Public Property Let Inform(value As String)
   sInform = value
End Property
Public Property Get CommitteTypeName() As String
   CommitteTypeName = sCommitteTypeName
End Property
Public Property Let CommitteTypeName(value As String)
   sCommitteTypeName = value
End Property
Public Property Get Find() As String
   Find = sFind
End Property
Public Property Let Find(value As String)
   sFind = value
End Property
Public Property Get Quantity() As String
   Quantity = sQuantity
End Property
Public Property Let Quantity(value As String)
   sQuantity = value
End Property
Public Property Get DocNo() As String
   DocNo = sDocNo
End Property
Public Property Let DocNo(value As String)
   sDocNo = value
End Property
Public Property Get ComName1() As String
   ComName1 = sComName1
End Property
Public Property Let ComName1(value As String)
   sComName1 = value
End Property
Public Property Get ComName2() As String
   ComName2 = sComName2
End Property
Public Property Let ComName2(value As String)
   sComName2 = value
End Property
Public Property Get ComName3() As String
   ComName3 = sComName3
End Property
Public Property Let ComName3(value As String)
   sComName3 = value
End Property


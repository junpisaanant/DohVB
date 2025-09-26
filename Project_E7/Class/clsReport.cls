VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Public SelectCase As String

'16/4/2004 support more than one CGridArray
Public Property Let CGridArrayIndex(NewVal As Long)
   'Don't implement this property in class if have only one CGridArray
End Property
'*/

Public Property Set VSPrinter(NewVal As SVSP)

End Property

Public Function Previews(Errcode As Long) As Boolean

End Function

Public Function Prints(Errcode As Long) As Boolean

End Function

Public Function ExcelPrint(Errcode As Long) As Boolean

End Function

Public Sub AddParam(ByVal Item As Variant, ByVal Key As String)

End Sub

Public Property Set CGridArray(NewVal As CgrdArray)

End Property

Public Sub ClearParam()
   
End Sub



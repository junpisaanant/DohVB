VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsNoteHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "NoteHeader"

Private org_name As String
Private org_tel As String
Private org_fax As String
Private doc_no As String
Private doc_date As String
Private doc_subject As String

Public Property Get OrgName() As String
   OrgName = org_name
End Property
Public Property Let OrgName(value As String)
   org_name = value
End Property
Public Property Get OrgTel() As String
   OrgTel = org_tel
End Property
Public Property Let OrgTel(value As String)
   org_tel = value
End Property
Public Property Get OrgFax() As String
   OrgFax = org_fax
End Property
Public Property Let OrgFax(value As String)
   org_fax = value
End Property
Public Property Get DocNo() As String
   DocNo = doc_no
End Property
Public Property Let DocNo(value As String)
   doc_no = value
End Property
Public Property Get DocDate() As String
   DocDate = doc_date
End Property
Public Property Let DocDate(value As String)
   doc_date = value
End Property
Public Property Get Subject() As String
   Subject = doc_subject
End Property
Public Property Let Subject(value As String)
   doc_subject = value
End Property

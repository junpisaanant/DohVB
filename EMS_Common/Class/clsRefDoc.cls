VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDebitRefDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_strBUDGET_YEAR As String
Private m_strDEBID_ID As String
Private m_strDEBIT_DATE As String
Private m_strDOC_REQ_TYPE As String
Private m_strF128_1_PAY_AMT As String
Private m_strORG_CODE As String
Private m_strORG_ID As String
Private m_strORG_NAME As String
Private m_strPAY_PERIOD_NO As String
Private m_strPAY_TYPE As String
Private m_strPAY_TYPE_P_AMT As String
Private m_strPAYEE As String
Private m_strREF_DOC_AMT As String
Private m_strREF_DOC_DATE As String
Private m_strREF_DOC_ID As String
Private m_strREF_DOC_NO As String
Private m_strREF_DOC_TYPE As String
Private m_strREF_E11_F109_ID As String
Private m_strREF_E11_F128_ID As String
Private m_strRESERVE_ID As String
Private m_strREF_DOC_NO_TYPE_P As String
Private m_strMAP_ACC_CODE As String

Public Property Get REF_DOC_NO_TYPE_P() As String
   REF_DOC_NO_TYPE_P = m_strREF_DOC_NO_TYPE_P
End Property

Public Property Let REF_DOC_NO_TYPE_P(ByVal strValue As String)
   m_strREF_DOC_NO_TYPE_P = strValue
End Property

Public Property Get BUDGET_YEAR() As String
   BUDGET_YEAR = m_strBUDGET_YEAR
End Property

Public Property Let BUDGET_YEAR(ByVal strValue As String)
   m_strBUDGET_YEAR = strValue
End Property

Public Property Get DEBID_ID() As String
   DEBID_ID = m_strDEBID_ID
End Property

Public Property Let DEBID_ID(ByVal strValue As String)
   m_strDEBID_ID = strValue
End Property

Public Property Get DEBIT_DATE() As String
   DEBIT_DATE = m_strDEBIT_DATE
End Property

Public Property Let DEBIT_DATE(ByVal strValue As String)
   m_strDEBIT_DATE = strValue
End Property

Public Property Get MAP_ACC_CODE() As String
   MAP_ACC_CODE = m_strMAP_ACC_CODE
End Property

Public Property Let MAP_ACC_CODE(ByVal strValue As String)
   m_strMAP_ACC_CODE = strValue
End Property

Public Property Get DOC_REQ_TYPE() As String
   DOC_REQ_TYPE = m_strDOC_REQ_TYPE
End Property

Public Property Let DOC_REQ_TYPE(ByVal strValue As String)
   m_strDOC_REQ_TYPE = strValue
End Property

Public Property Get F128_1_PAY_AMT() As String
   F128_1_PAY_AMT = m_strF128_1_PAY_AMT
End Property

Public Property Let F128_1_PAY_AMT(ByVal strValue As String)
   m_strF128_1_PAY_AMT = strValue
End Property

Public Property Get ORG_CODE() As String
   ORG_CODE = m_strORG_CODE
End Property

Public Property Let ORG_CODE(ByVal strValue As String)
   m_strORG_CODE = strValue
End Property

Public Property Get ORG_ID() As String
   ORG_ID = m_strORG_ID
End Property

Public Property Let ORG_ID(ByVal strValue As String)
   m_strORG_ID = strValue
End Property

Public Property Get ORG_NAME() As String
   ORG_NAME = m_strORG_NAME
End Property

Public Property Let ORG_NAME(ByVal strValue As String)
   m_strORG_NAME = strValue
End Property

Public Property Get PAYEE() As String
   PAYEE = m_strPAYEE
End Property

Public Property Let PAYEE(ByVal strValue As String)
   m_strPAYEE = strValue
End Property

Public Property Get PAY_PERIOD_NO() As String
   PAY_PERIOD_NO = m_strPAY_PERIOD_NO
End Property

Public Property Let PAY_PERIOD_NO(ByVal strValue As String)
   m_strPAY_PERIOD_NO = strValue
End Property

Public Property Get PAY_TYPE() As String
   PAY_TYPE = m_strPAY_TYPE
End Property

Public Property Let PAY_TYPE(ByVal strValue As String)
   m_strPAY_TYPE = strValue
End Property

Public Property Get PAY_TYPE_P_AMT() As String
   PAY_TYPE_P_AMT = m_strPAY_TYPE_P_AMT
End Property

Public Property Let PAY_TYPE_P_AMT(ByVal strValue As String)
   m_strPAY_TYPE_P_AMT = strValue
End Property

Public Property Get REF_DOC_AMT() As String
   REF_DOC_AMT = m_strREF_DOC_AMT
End Property

Public Property Let REF_DOC_AMT(ByVal strValue As String)
   m_strREF_DOC_AMT = strValue
End Property

Public Property Get REF_DOC_DATE() As String
   REF_DOC_DATE = m_strREF_DOC_DATE
End Property

Public Property Let REF_DOC_DATE(ByVal strValue As String)
   m_strREF_DOC_DATE = strValue
End Property

Public Property Get REF_DOC_ID() As String
   REF_DOC_ID = m_strREF_DOC_ID
End Property

Public Property Let REF_DOC_ID(ByVal strValue As String)
   m_strREF_DOC_ID = strValue
End Property

Public Property Get REF_DOC_NO() As String
   REF_DOC_NO = m_strREF_DOC_NO
End Property

Public Property Let REF_DOC_NO(ByVal strValue As String)
   m_strREF_DOC_NO = strValue
End Property

Public Property Get REF_DOC_TYPE() As String
   REF_DOC_TYPE = m_strREF_DOC_TYPE
End Property

Public Property Let REF_DOC_TYPE(ByVal strValue As String)
   m_strREF_DOC_TYPE = strValue
End Property

Public Property Get REF_E11_F109_ID() As String
   REF_E11_F109_ID = m_strREF_E11_F109_ID
End Property

Public Property Let REF_E11_F109_ID(ByVal strValue As String)
   m_strREF_E11_F109_ID = strValue
End Property

Public Property Get REF_E11_F128_ID() As String
   REF_E11_F128_ID = m_strREF_E11_F128_ID
End Property

Public Property Let REF_E11_F128_ID(ByVal strValue As String)
   m_strREF_E11_F128_ID = strValue
End Property

Public Property Get RESERVE_ID() As String
   RESERVE_ID = m_strRESERVE_ID
End Property

Public Property Let RESERVE_ID(ByVal strValue As String)
   m_strRESERVE_ID = strValue
End Property

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsE1Service_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsE1Service"

Private eq_make_code As String
Private eq_make_name As String
Private eq_make_name_like As String
Private eq_make_name_en As String
Private eq_make_name_en_like As String
Private eq_make_remark As String
Private eq_make_status As String
Private eq_make_create_user As String
Private eq_make_create_datetime As String
Private eq_make_update_user As String
Private eq_make_update_datetime As String

Private eq_model_code As String
Private eq_model_code_like As String
Private eq_model_name As String
Private eq_model_name_like As String
Private eq_model_remark As String
Private eq_model_status As String
Private eq_model_create_user As String
Private eq_model_create_datetime As String
Private eq_model_update_user As String
Private eq_model_update_datetime As String

Public Property Get GET_EQ_MAKE_CODE() As String
   GET_EQ_MAKE_CODE = eq_make_code
End Property

Public Property Let SET_EQ_MAKE_CODE(ByVal val As String)
   eq_make_code = val
End Property

Public Property Get GET_EQ_MAKE_NAME() As String
   GET_EQ_MAKE_NAME = eq_make_name
End Property

Public Property Let SET_EQ_MAKE_NAME(ByVal val As String)
   eq_make_name = val
End Property

Public Property Get GET_EQ_MAKE_NAME_LIKE() As String
   GET_EQ_MAKE_NAME_LIKE = eq_make_name_like
End Property

Public Property Let SET_EQ_MAKE_NAME_LIKE(ByVal val As String)
   eq_make_name_like = val
End Property

Public Property Get GET_EQ_MAKE_NAME_EN() As String
   GET_EQ_MAKE_NAME_EN = eq_make_name_en
End Property

Public Property Let SET_EQ_MAKE_NAME_EN(ByVal val As String)
   eq_make_name_en = val
End Property

Public Property Get GET_EQ_MAKE_NAME_EN_LIKE() As String
   GET_EQ_MAKE_NAME_EN_LIKE = eq_make_name_en_like
End Property

Public Property Let SET_EQ_MAKE_NAME_EN_LIKE(ByVal val As String)
   eq_make_name_en_like = val
End Property

Public Property Get GET_EQ_MAKE_REMARK() As String
   GET_EQ_MAKE_REMARK = eq_make_remark
End Property

Public Property Let SET_EQ_MAKE_REMARK(ByVal val As String)
   eq_make_remark = val
End Property

Public Property Get GET_EQ_MAKE_STATUS() As String
   GET_EQ_MAKE_STATUS = eq_make_status
End Property

Public Property Let SET_EQ_MAKE_STATUS(ByVal val As String)
   eq_make_status = val
End Property

Public Property Get GET_EQ_MAKE_CREATE_USER() As String
   GET_EQ_MAKE_CREATE_USER = eq_make_create_user
End Property

Public Property Let SET_EQ_MAKE_CREATE_USER(ByVal val As String)
   eq_make_create_user = val
End Property

Public Property Get GET_EQ_MAKE_CREATE_DATETIME() As String
   GET_EQ_MAKE_CREATE_DATETIME = eq_make_create_datetime
End Property

Public Property Let SET_EQ_MAKE_CREATE_DATETIME(ByVal val As String)
   eq_make_create_datetime = val
End Property

Public Property Get GET_EQ_MAKE_UPDATE_USER() As String
   GET_EQ_MAKE_UPDATE_USER = eq_make_update_user
End Property

Public Property Let SET_EQ_MAKE_UPDATE_USER(ByVal val As String)
   eq_make_update_user = val
End Property

Public Property Get GET_EQ_MAKE_UPDATE_DATETIME() As String
   GET_EQ_MAKE_UPDATE_DATETIME = eq_make_update_datetime
End Property

Public Property Let SET_EQ_MAKE_UPDATE_DATETIME(ByVal val As String)
   eq_make_update_datetime = val
End Property

Public Property Get GET_EQ_MODEL_CODE() As String
   GET_EQ_MODEL_CODE = eq_model_code
End Property

Public Property Let SET_EQ_MODEL_CODE(ByVal val As String)
   eq_model_code = val
End Property

Public Property Get GET_EQ_MODEL_CODE_LIKE() As String
   GET_EQ_MODEL_CODE_LIKE = eq_model_code_like
End Property

Public Property Let SET_EQ_MODEL_CODE_LIKE(ByVal val As String)
   eq_model_code_like = val
End Property

Public Property Get GET_EQ_MODEL_NAME() As String
   GET_EQ_MODEL_NAME = eq_model_name
End Property

Public Property Let SET_EQ_MODEL_NAME(ByVal val As String)
   eq_model_name = val
End Property

Public Property Get GET_EQ_MODEL_NAME_LIKE() As String
   GET_EQ_MODEL_NAME_LIKE = eq_model_name_like
End Property

Public Property Let SET_EQ_MODEL_NAME_LIKE(ByVal val As String)
   eq_model_name_like = val
End Property

Public Property Get GET_EQ_MODEL_REMARK() As String
   GET_EQ_MODEL_REMARK = eq_model_remark
End Property

Public Property Let SET_EQ_MODEL_REMARK(ByVal val As String)
   eq_model_remark = val
End Property

Public Property Get GET_EQ_MODEL_STATUS() As String
   GET_EQ_MODEL_STATUS = eq_model_status
End Property

Public Property Let SET_EQ_MODEL_STATUS(ByVal val As String)
   eq_model_status = val
End Property

Public Property Get GET_EQ_MODEL_CREATE_USER() As String
   GET_EQ_MODEL_CREATE_USER = eq_model_create_user
End Property

Public Property Let SET_EQ_MODEL_CREATE_USER(ByVal val As String)
   eq_model_create_user = val
End Property

Public Property Get GET_EQ_MODEL_CREATE_DATETIME() As String
   GET_EQ_MODEL_CREATE_DATETIME = eq_model_create_datetime
End Property

Public Property Let SET_EQ_MODEL_CREATE_DATETIME(ByVal val As String)
   eq_model_create_datetime = val
End Property

Public Property Get GET_EQ_MODEL_UPDATE_USER() As String
   GET_EQ_MODEL_UPDATE_USER = eq_model_update_user
End Property

Public Property Let SET_EQ_MODEL_UPDATE_USER(ByVal val As String)
   eq_model_update_user = val
End Property

Public Property Get GET_EQ_MODEL_UPDATE_DATETIME() As String
   GET_EQ_MODEL_UPDATE_DATETIME = eq_model_update_datetime
End Property

Public Property Let SET_EQ_MODEL_UPDATE_DATETIME(ByVal val As String)
   eq_model_update_datetime = val
End Property



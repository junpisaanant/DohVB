Attribute VB_Name = "modSmart"
Option Explicit

Public gErrhandler As ErrorHandler
Public Enum eBorderStyle
   eNone = 0
   e3DStyle = 1
End Enum
Public Enum eInputStyle
   eNormal = 0
   eNumberOnly = 1
   eCurrency = 2
   eFloating = 3
   eUpperCase = 4
   eCurrency3Degit = 5
   eNumberHasComma = 6
   eMeter = 7
   ePetrol = 8
End Enum

'modSkin
Global gTerminate As Boolean

'Global gObjColl As Collection
'Global gObjHwnd As Collection

'Global gFObjColl As Collection
'Global gFObjHwnd As Collection

Public gGrdHitTest As Boolean


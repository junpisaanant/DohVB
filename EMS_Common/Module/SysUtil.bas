Attribute VB_Name = "modSysUtil"
Option Explicit

Private Const MODULE_NAME = "modSysUtil"

Private Const DM_BITSPERPEL = &H40000
Private Const DM_PELSWIDTH = &H80000
Private Const DM_PELSHEIGHT = &H100000

Public Enum eLOCALE
   LOCALE_NOUSEROVERRIDE = &H80000000      ' OR in to avoid user override
   LOCALE_ILANGUAGE = &H1&                 ' language id
   LOCALE_SLANGUAGE = &H2&                 ' localized name of language
   LOCALE_SENGLANGUAGE = &H1001&           ' English name of language
   LOCALE_SABBREVLANGNAME = &H3&           ' abbreviated language name
   LOCALE_SNATIVELANGNAME = &H4&           ' native name of language
   LOCALE_ICOUNTRY = &H5&                  ' country code
   LOCALE_SCOUNTRY = &H6&                  ' localized name of country
   LOCALE_SENGCOUNTRY = &H1002&            ' English name of country
   LOCALE_SABBREVCTRYNAME = &H7&           ' abbreviated country name
   LOCALE_SNATIVECTRYNAME = &H8&           ' native name of country
   LOCALE_IDEFAULTLANGUAGE = &H9&          ' default language id
   LOCALE_IDEFAULTCOUNTRY = &HA&           ' default country code
   LOCALE_IDEFAULTCODEPAGE = &HB&          ' default oem code page
   LOCALE_IDEFAULTANSICODEPAGE = &H1004&   ' default ansi code page
   LOCALE_SLIST = &HC&                     ' list item separator
   LOCALE_IMEASURE = &HD&                  ' 0 = metric& 1 = US
   LOCALE_SDECIMAL = &HE&                  ' decimal separator
   LOCALE_STHOUSAND = &HF&                 ' thousand separator
   LOCALE_SGROUPING = &H10&                ' digit grouping
   LOCALE_IDIGITS = &H11&                  ' number of fractional digits
   LOCALE_ILZERO = &H12&                   ' leading zeros for decimal
   LOCALE_INEGNUMBER = &H1010&             ' negative number mode
   LOCALE_SNATIVEDIGITS = &H13&            ' native ascii 0-9
   LOCALE_SCURRENCY = &H14&                ' local monetary symbol
   LOCALE_SINTLSYMBOL = &H15&              ' intl monetary symbol
   LOCALE_SMONDECIMALSEP = &H16&           ' monetary decimal separator
   LOCALE_SMONTHOUSANDSEP = &H17&          ' monetary thousand separator
   LOCALE_SMONGROUPING = &H18&             ' monetary grouping
   LOCALE_ICURRDIGITS = &H19&              ' # local monetary digits
   LOCALE_IINTLCURRDIGITS = &H1A&          ' # intl monetary digits
   LOCALE_ICURRENCY = &H1B&                ' positive currency mode
   LOCALE_INEGCURR = &H1C&                 ' negative currency mode
   LOCALE_SDATE = &H1D&                    ' date separator
   LOCALE_STIME = &H1E&                    ' time separator
   LOCALE_SSHORTDATE = &H1F&               ' short date-time separator
   LOCALE_SLONGDATE = &H20&                ' long date-time separator
   LOCALE_STIMEFORMAT = &H1003&            ' time format string
   LOCALE_IDATE = &H21&                    ' short date format ordering
   LOCALE_ILDATE = &H22&                   ' long date format ordering
   LOCALE_ITIME = &H23&                    ' time format specifier
   LOCALE_ITIMEMARKPOSN = &H1005&          ' time marker position
   LOCALE_ICENTURY = &H24&                 ' century format specifier
   LOCALE_ITLZERO = &H25&                  ' leading zeros in time field
   LOCALE_IDAYLZERO = &H26&                ' leading zeros in day field
   LOCALE_IMONLZERO = &H27&                ' leading zeros in month field
   LOCALE_S1159 = &H28&                    ' AM designator
   LOCALE_S2359 = &H29&                    ' PM designator
   LOCALE_ICALENDARTYPE = &H1009&          ' type of calendar specifier
   LOCALE_IOPTIONALCALENDAR = &H100B&      ' additional calendar types specifier
   LOCALE_IFIRSTDAYOFWEEK = &H100C&        ' first day of week specifier
   LOCALE_IFIRSTWEEKOFYEAR = &H100D&       ' first week of year specifier
   LOCALE_SDAYNAME1 = &H2A&                ' long name for Monday
   LOCALE_SDAYNAME2 = &H2B&                ' long name for Tuesday
   LOCALE_SDAYNAME3 = &H2C&                ' long name for Wednesday
   LOCALE_SDAYNAME4 = &H2D&                ' long name for Thursday
   LOCALE_SDAYNAME5 = &H2E&                ' long name for Friday
   LOCALE_SDAYNAME6 = &H2F&                ' long name for Saturday
   LOCALE_SDAYNAME7 = &H30&                ' long name for Sunday
   LOCALE_SABBREVDAYNAME1 = &H31&          ' abbreviated name for Monday
   LOCALE_SABBREVDAYNAME2 = &H32&          ' abbreviated name for Tuesday
   LOCALE_SABBREVDAYNAME3 = &H33&          ' abbreviated name for Wednesday
   LOCALE_SABBREVDAYNAME4 = &H34&          ' abbreviated name for Thursday
   LOCALE_SABBREVDAYNAME5 = &H35&          ' abbreviated name for Friday
   LOCALE_SABBREVDAYNAME6 = &H36&          ' abbreviated name for Saturday
   LOCALE_SABBREVDAYNAME7 = &H37&          ' abbreviated name for Sunday
   LOCALE_SMONTHNAME1 = &H38&              ' long name for January
   LOCALE_SMONTHNAME2 = &H39&              ' long name for February
   LOCALE_SMONTHNAME3 = &H3A&              ' long name for March
   LOCALE_SMONTHNAME4 = &H3B&              ' long name for April
   LOCALE_SMONTHNAME5 = &H3C&              ' long name for May
   LOCALE_SMONTHNAME6 = &H3D&              ' long name for June
   LOCALE_SMONTHNAME7 = &H3E&              ' long name for July
   LOCALE_SMONTHNAME8 = &H3F&              ' long name for August
   LOCALE_SMONTHNAME9 = &H40&              ' long name for September
   LOCALE_SMONTHNAME10 = &H41&             ' long name for October
   LOCALE_SMONTHNAME11 = &H42&             ' long name for November
   LOCALE_SMONTHNAME12 = &H43&             ' long name for December
   LOCALE_SMONTHNAME13 = &H100E&           ' long name for 13th month (if exists)
   LOCALE_SABBREVMONTHNAME1 = &H44&        ' abbreviated name for January
   LOCALE_SABBREVMONTHNAME2 = &H45&        ' abbreviated name for February
   LOCALE_SABBREVMONTHNAME3 = &H46&        ' abbreviated name for March
   LOCALE_SABBREVMONTHNAME4 = &H47&        ' abbreviated name for April
   LOCALE_SABBREVMONTHNAME5 = &H48&        ' abbreviated name for May
   LOCALE_SABBREVMONTHNAME6 = &H49&        ' abbreviated name for June
   LOCALE_SABBREVMONTHNAME7 = &H4A&        ' abbreviated name for July
   LOCALE_SABBREVMONTHNAME8 = &H4B&        ' abbreviated name for August
   LOCALE_SABBREVMONTHNAME9 = &H4C&        ' abbreviated name for September
   LOCALE_SABBREVMONTHNAME10 = &H4D&       ' abbreviated name for October
   LOCALE_SABBREVMONTHNAME11 = &H4E&       ' abbreviated name for November
   LOCALE_SABBREVMONTHNAME12 = &H4F&       ' abbreviated name for December
   LOCALE_SABBREVMONTHNAME13 = &H100F&     ' abbreviated name for 13th month (if exists)
   LOCALE_SPOSITIVESIGN = &H50&            ' positive sign
   LOCALE_SNEGATIVESIGN = &H51&            ' negative sign
   LOCALE_IPOSSIGNPOSN = &H52&             ' positive sign position
   LOCALE_INEGSIGNPOSN = &H53&             ' negative sign position
   LOCALE_IPOSSYMPRECEDES = &H54&          ' mon sym precedes pos amt
   LOCALE_IPOSSEPBYSPACE = &H55&           ' mon sym sep by space from pos
   LOCALE_INEGSYMPRECEDES = &H56&          ' mon sym precedes neg amt
   LOCALE_INEGSEPBYSPACE = &H57&           ' mon sym sep by space from neg
   LOCALE_FONTSIGNATURE = &H58&            ' font signature
   LOCALE_SISO639LANGNAME = &H59&          ' ISO abbreviated language name
   LOCALE_SISO3166CTRYNAME = &H5A&         ' ISO abbreviated country name
   LOCALE_IDEFAULTEBCDICCODEPAGE = &H1012& ' default ebcdic code page
   LOCALE_IPAPERSIZE = &H100A&             ' 0 = letter& 1 = a4& 2 = legal& 3 = a3
   LOCALE_SENGCURRNAME = &H1007&           ' english name of currency
   LOCALE_SNATIVECURRNAME = &H1008&        ' native name of currency
   LOCALE_SYEARMONTH = &H1006&             ' year month format string
   LOCALE_SSORTNAME = &H1013&              ' sort name
   LOCALE_IDIGITSUBSTITUTION = &H1014      ' 0 = none& 1 = context& 2 = native digit
End Enum

Private Declare Function GetKeyboardLayout Lib "user32" ( _
   ByVal dwLayout As Long) As Long
Private Declare Function apiGetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoA" ( _
   ByVal Locale As Long, _
   ByVal LCType As Long, _
   ByVal lpLCData As String, _
   ByVal cchData As Long) As Long


Private Const MAX_ADAPTER_DESCRIPTION_LENGTH As Long = 128
Private Const MAX_ADAPTER_DESCRIPTION_LENGTH_p As Long = MAX_ADAPTER_DESCRIPTION_LENGTH + 4
Private Const MAX_ADAPTER_NAME_LENGTH As Long = 256
Private Const MAX_ADAPTER_NAME_LENGTH_p As Long = MAX_ADAPTER_NAME_LENGTH + 4
Private Const MAX_ADAPTER_ADDRESS_LENGTH As Long = 8


Private Type TIME_t
   aTime As Long
End Type

Private Type IP_ADDRESS_STRING
   IPadrString As String * 16
End Type

Private Type IP_ADDR_STRING
   AdrNext As Long
   IpAddress As IP_ADDRESS_STRING
   IpMask As IP_ADDRESS_STRING
   NTEcontext As Long
End Type

Private Type IP_ADAPTER_INFO
   Next As Long
   ComboIndex As Long
   AdapterName As String * MAX_ADAPTER_NAME_LENGTH_p
   Description As String * MAX_ADAPTER_DESCRIPTION_LENGTH_p
   MACadrLength As Long
   MACaddress(0 To MAX_ADAPTER_ADDRESS_LENGTH - 1) As Byte
   AdapterIndex As Long
   AdapterType As Long             ' MSDN Docs say "UInt", but is 4 bytes
   DhcpEnabled As Long             ' MSDN Docs say "UInt", but is 4 bytes
   CurrentIpAddress As Long
   IpAddressList As IP_ADDR_STRING
   GatewayList As IP_ADDR_STRING
   DhcpServer As IP_ADDR_STRING
   HaveWins  As Long             ' MSDN Docs say "Bool", but is 4 bytes
   PrimaryWinsServer As IP_ADDR_STRING
   SecondaryWinsServer As IP_ADDR_STRING
   LeaseObtained As TIME_t
   LeaseExpires As TIME_t
End Type

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
   ByRef Destination As Any, _
   ByRef Source As Any, _
   ByVal numbytes As Long)

Private Declare Function GetAdaptersInfo Lib "iphlpapi.dll" ( _
   ByRef pAdapterInfo As Any, _
   ByRef pOutBufLen As Long) As Long
   




Private Const MAX_COMPUTERNAME_LENGTH As Long = 31

Private Declare Function win32_GetComputerName Lib "kernel32" Alias "GetComputerNameA" ( _
   ByVal lpBuffer As String, _
   ByRef nSize As Long) As Long

Function GetKeyboardLocaleID() As Long
   On Error GoTo ErrHan
   Const FUNC_NAME = "GetKeyboardLocaleID"
   Dim r As Long
   
   r = GetKeyboardLayout(0)
   If r = 0 Then
      Err.Raise vbObjectError, , "API GetKeyboardLayout failed:" & Err.LastDllError
   End If
   GetKeyboardLocaleID = r And &HFFFF&
   
   Exit Function
ErrHan:
   Call gErrhandler.LogError(MODULE_NAME, FUNC_NAME)
   Err.Raise gErrhandler.LastErrNo, FUNC_NAME, gErrhandler.LastErrMsg
End Function

Function GetLocaleInfo(ByVal LocID As Long, ByVal LCType As eLOCALE) As String
   On Error GoTo ErrHan
   Const FUNC_NAME = "GetLocaleInfo"
   Dim s As String
   Dim r As Long
   
   s = Space$(128)
   r = apiGetLocaleInfo(LocID, LCType, s, Len(s))
   If r = 0 Then
      Err.Raise vbObjectError, , "API apiGetLocaleInfo failed:" & Err.LastDllError
   End If
   If r > 0 Then
      GetLocaleInfo = Left$(s, r - 1)
   End If
   
   Exit Function
ErrHan:
   Call gErrhandler.LogError(MODULE_NAME, FUNC_NAME)
   Err.Raise gErrhandler.LastErrNo, FUNC_NAME, gErrhandler.LastErrMsg
End Function

Public Function GetMacAddress() As String
Dim pAdapInfo As IP_ADAPTER_INFO
Dim bufLen As Long
Dim srcPtr As Long
Dim r As Long
Dim i As Integer

   'Get needed buffer size
   r = GetAdaptersInfo(pAdapInfo, bufLen)
   If bufLen = 0 Then Exit Function
   
   'Allocate buffer and call GetAdaptersInfo
   ReDim buff(0 To bufLen - 1) As Byte
   r = GetAdaptersInfo(buff(0), bufLen)
   If r <> 0 Then Exit Function
   
Dim lAdapterIndex As Long
Dim sTempMacAddress As String
Dim sMacAddress As String
   lAdapterIndex = 2147483647
   srcPtr = VarPtr(buff(0))
   Do While srcPtr > 0
      CopyMemory pAdapInfo, ByVal srcPtr, Len(pAdapInfo)
      If pAdapInfo.AdapterIndex < lAdapterIndex Then
         sTempMacAddress = ToMacAddress(pAdapInfo.MACaddress)
         If sTempMacAddress = "00-00-00-00-00-00" Then
            'Invalid MAC Address
         Else
            lAdapterIndex = pAdapInfo.AdapterIndex
            sMacAddress = ToMacAddress(pAdapInfo.MACaddress)
         End If
      End If
      srcPtr = pAdapInfo.Next
   Loop
   GetMacAddress = sMacAddress
End Function

Private Function ToMacAddress(a() As Byte) As String
Dim hexStr As String
Dim i As Integer
   For i = 0 To 5
      If i > UBound(a) Then
         hexStr = "00"
      Else
         hexStr = Hex$(a(i))
         If Len(hexStr) < 2 Then hexStr = "0" & hexStr
      End If
      If i > 0 Then
         ToMacAddress = ToMacAddress & "-" & hexStr
      Else
         ToMacAddress = hexStr
      End If
   Next
End Function

Private Function TrimNull(s As String) As String
Dim k As Integer
   k = InStr(s, vbNullChar)
   If k >= 0 Then
      TrimNull = Left$(s, k - 1)
      Exit Function
   End If
   TrimNull = s
End Function



Public Function GetComputerName() As String
Dim dwLen As Long
Dim tempString As String
Dim r As Long
   dwLen = MAX_COMPUTERNAME_LENGTH + 1
   tempString = String(dwLen, " ")
   r = win32_GetComputerName(tempString, dwLen)
   If r = 0 Or dwLen <= 0 Then
      'Error
      GetComputerName = ""
      Exit Function
   End If
   GetComputerName = Left$(tempString, dwLen)
End Function




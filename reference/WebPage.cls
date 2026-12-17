VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "WebPage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Compare Text
Option Explicit

#Const WITH_KEY = False

Private Const eObjectError = vbObjectError + 999

'Class properties
Private peSiteConnectionString As String 'Data source containing site structure and navigation

'Global variables
Private esite As Boolean, eSiteSN As String, eSiteMsg As String, eSiteKeyLess As String, eSiteIsKeyLess As Boolean
Private peSiteConnections As Collection 'Collection of opened connections
Private pContentLayout As LayoutFormat
Private pRS As ADODB.Recordset
Private peSiteConnectionStrings As String
Private peSiteForm As ADODB.Recordset
Private pCurrentContent As Long
Private pCurrentRenderAs As Long
Private pSecured As Collection
Private pLastVisibleSequence As Single
Private pCurrentSequence As Single
Private peSiteLoginId As Long
Private peSiteExpiredLoginId As String
Private pProcessPage As Long
Private pScript As MSScriptControl.ScriptControl
Private pLoginRemember As Boolean
Private pQueryString As String
Private pURL As String
Private pCurrentContentAttributes As String

'ASP instrinsic objects
Private pASPRequest As ASPTypeLibrary.Request
Private pASPResponse As ASPTypeLibrary.Response
Private pASPServer As ASPTypeLibrary.Server
Private pASPSession As ASPTypeLibrary.Session
Private pASPApplication As ASPTypeLibrary.Application

'Attributes constants
Public Enum AttributeEnum
  eAttributeSiteName
  eAttributeSiteIcon
  eAttributeSiteImage
  eAttributeSiteInfo
  eAttributeAreaName
  eAttributeAreaIcon
  eAttributeAreaImage
  eAttributePageTitle
  eAttributePageIcon
End Enum

'Content LayoutString constants
Private Enum LayoutTypeEnum
  eLayoutTypeNone = &H0
  eLayoutTypeInvisible = &H1 'Used for page destinations that are not visible
  eLayoutTypeHTab = &H9 '\t
  eLayoutTypeCR = &HD '\r
  eLayoutTypeNewLine = &HA '\n
  
  eLayoutTypeSettings = &H53 '\s
  
  eLayoutTypeBackup = &H3C '<
  eLayoutTypeSkip = &H3E '>
  
  eLayoutTypeFormatTypes = &H100 'All layout types less than this value
  
  eLayoutTypeText = &H1000000 't
  eLayoutTypeJavascript 'j
  eLayoutTypeLabel 'l
  eLayoutTypeField 'f
  eLayoutTypeKey ' k
  eLayoutTypeValue 'v
  eLayoutTypeSelectNth 'n
  eLayoutTypeImage 'i
  eLayoutTypeAnchor 'a
  eLayoutTypeParameter 'p
  eLayoutTypeObject 'o
  eLayoutTypeDynamicLayout 'q

  eLayoutTypeForm = &H4000000
  eLayoutTypeButton 'b
  eLayoutTypeHidden 'h

  eLayoutTypeLabelledFormFields = &H6000000
  eLayoutTypeEditBox 'e
  eLayoutTypePwdBox 'w
  eLayoutTypeMemoBox 'm
  eLayoutTypeCheckBox 'c
  eLayoutTypeMultiselection 's
  eLayoutTypeRadioButton 'r
  eLayoutTypeDropdown 'd
  eLayoutTypeURISelectionBox 'u

  eLayoutTypeGraph = &H8000000
  eLayoutTypeXAxis = &H8000078 'x
  eLayoutTypeYAxis = &H8000079 'y
End Enum

Private Enum LayoutSettingEnum 'Used with the Settings element of LayoutFormat
  eSettings 'Contains the settings string
  
  'Expression
  eSetErr 'error=
  eSetCaption 'caption=
  eSetFrame 'frame=
  eSetBreak 'break=
  eSetNoData 'nodata=
  eSetHeader 'header=
  eSetFooter 'footer=
  eSetMode 'period=
  eSetDisabled 'disabled=
  eSetEnabled 'enabled=
  eSetImage 'image=
  eSetAttributes 'attributes=
  eSetRowNumber 'rownumber=
  eSetCols 'cols=
  eSetKey 'key=
  eSetRows 'rows=
  eSetShort 'short=
  eSetTranspose 'transpose=
  eSetGrid 'grid=
  eSetReload 'reload=
  eSetPages 'pages=
  eSetCollapsible 'collapsible=
  eSetId 'id=
  eSetRefresh 'refresh=
  eSetForm 'form=
  eSetLive 'live=
  
  eSetVisible 'visible=
  
  LayoutSettingsCount
End Enum

Private Enum FormActionEnum
  eActionDestinationPage = 0
  eActionLabel
  eActionImage
  eActionObject 'esite, database, dll, script
  eActionRoutine 'A table, a stored procedure, a method name or a query
  eActionParameter 'There maybe more than one parameter
End Enum

Private Enum FormButtonEnum
  eButtonSubmit = &H1
  eButtonReset = &H2
  eButtonFind = &H4
  eButtonFilter = &H8
  
  eButtonCube = &H10
  eButtonInsert = &H20
  eButtonUpdate = &H40
  eButtonDelete = &H80
  
  eButtonOSLogon = &H100
  eButtonDSLogon = &H200
  eButtonGo = &H400
  eButtonNone = &H800
  
  eButtonLogon = &H1000
  eButtonSetPwd = &H2000
  eButtonChangePwd = &H4000
  eButtonCheckPwd = &H8000

  eButtonSearchMask = &HC 'Find and Filter
  eButtonInsertDelete = &HA0 'Insert and Delete
  eButtonEditMask = &HE0 'Insert Update and Delete
End Enum

Private Type LayoutFormat
  Settings(LayoutSettingsCount) As String 'Note: See Enum LayoutSettingEnum and MoveContentLayout
  FormButtons As Long 'Note: See Sub ParseAction

  Elements As Integer
  LayoutType() As LayoutTypeEnum
  RowAttributes() As String
  Attributes() As String
  Param() As String
  Special() As Boolean
  
  Upload As Boolean
  MaxRows As Integer 'Maximum number of records in lists, tables and multi-forms
End Type

'Content rendering constants
Private Enum RenderAsEnum
  eRenderAsRecord = 0
  eRenderAsText = -100
  eRenderAsAreaLinks = -101
  eRenderAsPageLinks = -102
  eRenderAsIndexedLinks = -103
  eRenderAsPathLinks = -104
  eRenderAsTabs = -105 ' Refreshable *
  eRenderAsList = -200 ' Refreshable
  eRenderAsTable = -300 ' Refreshable in post *
  eRenderAsCube = -301 ' Refreshable *
  eRenderAsTree = -400 ' Refreshable
  eRenderAsForm = -500 ' Refreshable in post *
  eRenderAsGraph = -600
  eRenderAsImageMap = -601
  eRenderAsShortcut = -700
  eRenderAsCalendar = -800 ' Refreshable
  eRenderAsObject = -900
  eRenderAsServerCode = -901
  eRenderAsClientCode = -902
End Enum

Private Enum LinkEnum
  eLinkFromContent = 0
  eLinkToPage = 1
  eLinkTemplate = 2
  eLinkParameters = 3
  eLinkLinkTitle = 4
  eLinkTitle = 5
  eLinkIcon = 6
  eLinkPageSettings = 7
  eLinkSequence = 8
End Enum

Private Enum ContentEnum
  eContentId = 0
  eContentSiteId = 1
  eContentLanguage = 2
  eContentAreaId = 3
  eContentPageId = 5
  eContentSectionId = 6
  eContentSequence = 7
  eContentRenderAs = 8
  eContentCSSClass = 9
  eContentDataSource = 10
  eContentQuery = 11
  eContentLayout = 12
  eContentParameters = 13
  eContentIdRef = 14
End Enum

Private Enum TextsEnum
  'Errors
  eErrStringSyntax = -1000
  eErrSQLSyntax = -1001
  eErrNotDate = -1002
  eErrHierarchySQL = -1003
  eErrTooDeep = -1004
  eErrIncorrectCredentials = -1005
  eErrActionSyntax = -1006
  eErrImageMap = -1007
  eErrTableKey = -1008
  eErrFile = -1009
  eErrNotComplex = -1010
  eErrPwdIncorrect = -1011
  eErrPwdNotIdentical = -1012
  eErrPwdSimilar = -1013
  eErrPwdExpired = -1014
  eErrPwdChanged = -1015
  eErrPatch = -1016
  eErrNotAuthorized = -1017
  eErrSessionExpired = -1018

  'Strings
  eLocalizePages = -2000
  eLocalizeFirst = -2001
  eLocalizePrevious = -2002
  eLocalizeNext = -2003
  eLocalizeToday = -2004
End Enum

'Tree constants
Const MAX_DEPTH = 32, PARENT_FIELD = 0, CHILD_FIELD = 1

'Localization declarations
Private Declare Function GetLocaleInfo Lib "KERNEL32" Alias "GetLocaleInfoA" (ByVal locale As Long, ByVal lcType As Long, ByVal lpLCData As String, ByVal cchData As Long) As Long
Private Declare Function GetDateFormat Lib "KERNEL32" Alias "GetDateFormatA" (ByVal locale As Long, ByVal dwFlags As Long, lpDate As SYSTEMTIME, ByVal lpFormat As String, ByVal lpDateStr As String, ByVal cchDate As Long) As Long
Private Declare Function GetTimeFormat Lib "KERNEL32" Alias "GetTimeFormatA" (ByVal locale As Long, ByVal dwFlags As Long, lpTime As SYSTEMTIME, ByVal lpFormat As String, ByVal lpTimeStr As String, ByVal cchTime As Long) As Long
Private Declare Function GetThreadLocale Lib "KERNEL32" () As Long

Private Enum LocaleInfoEnum
  LOCALE_ICENTURY = &H24 'century format specifier
  LOCALE_ICOUNTRY = &H5 'country code
  LOCALE_ICURRDIGITS = &H19 '# local monetary digits
  LOCALE_ICURRENCY = &H1B 'positive currency mode
  LOCALE_IDATE = &H21 'short date format ordering
  LOCALE_IDAYLZERO = &H26 'leading zeros in day field
  LOCALE_IDEFAULTCODEPAGE = &HB 'default code page
  LOCALE_IDEFAULTCOUNTRY = &HA 'default country code
  LOCALE_IDEFAULTLANGUAGE = &H9 'default language id
  LOCALE_IDIGITS = &H11 'number of fractional digits
  LOCALE_IFIRSTDAYOFWEEK = &H55 'or &H87 first day of week
  LOCALE_IINTLCURRDIGITS = &H1A '# intl monetary digits
  LOCALE_ILANGUAGE = &H1 'language id
  LOCALE_ILDATE = &H22 'long date format ordering
  LOCALE_ILZERO = &H12 'leading zeros for decimal
  LOCALE_IMEASURE = &HD '0 = metric, 1 = US
  LOCALE_IMONLZERO = &H27 'leading zeros in month field
  LOCALE_INEGCURR = &H1C 'negative currency mode
  LOCALE_INEGSEPBYSPACE = &H57 'mon sym sep by space from neg amt
  LOCALE_INEGSIGNPOSN = &H53 'negative sign position
  LOCALE_INEGSYMPRECEDES = &H56 'mon sym precedes neg amt
  LOCALE_IPOSSEPBYSPACE = &H55 'mon sym sep by space from pos amt
  LOCALE_IPOSSIGNPOSN = &H52 'positive sign position
  LOCALE_IPOSSYMPRECEDES = &H54 'mon sym precedes pos amt
  LOCALE_ITIME = &H23 'time format specifier
  LOCALE_ITLZERO = &H25 'leading zeros in time field
  LOCALE_NOUSEROVERRIDE = &H80000000 'do not use user overrides
  LOCALE_S1159 = &H28 'AM designator
  LOCALE_S2359 = &H29 'PM designator
  LOCALE_SABBREVCTRYNAME = &H7 'abbreviated country name
  LOCALE_SABBREVDAYNAME1 = &H31 'abbreviated name for Monday
  LOCALE_SABBREVDAYNAME2 = &H32 'abbreviated name for Tuesday
  LOCALE_SABBREVDAYNAME3 = &H33 'abbreviated name for Wednesday
  LOCALE_SABBREVDAYNAME4 = &H34 'abbreviated name for Thursday
  LOCALE_SABBREVDAYNAME5 = &H35 'abbreviated name for Friday
  LOCALE_SABBREVDAYNAME6 = &H36 'abbreviated name for Saturday
  LOCALE_SABBREVDAYNAME7 = &H37 'abbreviated name for Sunday
  LOCALE_SABBREVLANGNAME = &H3 'abbreviated language name
  LOCALE_SABBREVMONTHNAME1 = &H44 'abbreviated name for January
  LOCALE_SABBREVMONTHNAME10 = &H4D 'abbreviated name for October
  LOCALE_SABBREVMONTHNAME11 = &H4E 'abbreviated name for November
  LOCALE_SABBREVMONTHNAME12 = &H4F 'abbreviated name for December
  LOCALE_SABBREVMONTHNAME13 = &H100F
  LOCALE_SABBREVMONTHNAME2 = &H45 'abbreviated name for February
  LOCALE_SABBREVMONTHNAME3 = &H46 'abbreviated name for March
  LOCALE_SABBREVMONTHNAME4 = &H47 'abbreviated name for April
  LOCALE_SABBREVMONTHNAME5 = &H48 'abbreviated name for May
  LOCALE_SABBREVMONTHNAME6 = &H49 'abbreviated name for June
  LOCALE_SABBREVMONTHNAME7 = &H4A 'abbreviated name for July
  LOCALE_SABBREVMONTHNAME8 = &H4B 'abbreviated name for August
  LOCALE_SABBREVMONTHNAME9 = &H4C 'abbreviated name for September
  LOCALE_SCOUNTRY = &H6 'localized name of country
  LOCALE_SCURRENCY = &H14 'local monetary symbol
  LOCALE_SDATE = &H1D 'date separator
  LOCALE_SDAYNAME1 = &H2A 'long name for Monday
  LOCALE_SDAYNAME2 = &H2B 'long name for Tuesday
  LOCALE_SDAYNAME3 = &H2C 'long name for Wednesday
  LOCALE_SDAYNAME4 = &H2D 'long name for Thursday
  LOCALE_SDAYNAME5 = &H2E 'long name for Friday
  LOCALE_SDAYNAME6 = &H2F 'long name for Saturday
  LOCALE_SDAYNAME7 = &H30 'long name for Sunday
  LOCALE_SDECIMAL = &HE 'decimal separator
  LOCALE_SENGCOUNTRY = &H1002 'English name of country
  LOCALE_SENGLANGUAGE = &H1001 'English name of language
  LOCALE_SGROUPING = &H10 'digit grouping
  LOCALE_SINTLSYMBOL = &H15 'intl monetary symbol
  LOCALE_SLANGUAGE = &H2 'localized name of language
  LOCALE_SLIST = &HC 'list item separator
  LOCALE_SLONGDATE = &H20 'long date format string
  LOCALE_SMONDECIMALSEP = &H16 'monetary decimal separator
  LOCALE_SMONGROUPING = &H18 'monetary grouping
  LOCALE_SMONTHNAME1 = &H38 'long name for January
  LOCALE_SMONTHNAME10 = &H41 'long name for October
  LOCALE_SMONTHNAME11 = &H42 'long name for November
  LOCALE_SMONTHNAME12 = &H43 'long name for December
  LOCALE_SMONTHNAME2 = &H39 'long name for February
  LOCALE_SMONTHNAME3 = &H3A 'long name for March
  LOCALE_SMONTHNAME4 = &H3B 'long name for April
  LOCALE_SMONTHNAME5 = &H3C 'long name for May
  LOCALE_SMONTHNAME6 = &H3D 'long name for June
  LOCALE_SMONTHNAME7 = &H3E 'long name for July
  LOCALE_SMONTHNAME8 = &H3F 'long name for August
  LOCALE_SMONTHNAME9 = &H40 'long name for September
  LOCALE_SMONTHOUSANDSEP = &H17 'monetary thousand separator
  LOCALE_SNATIVECTRYNAME = &H8 'native name of country
  LOCALE_SNATIVEDIGITS = &H13 'native ascii 0-9
  LOCALE_SNATIVELANGNAME = &H4 'native name of language
  LOCALE_SNEGATIVESIGN = &H51 'negative sign
  LOCALE_SPOSITIVESIGN = &H50 'positive sign
  LOCALE_SSHORTDATE = &H1F 'short date format string
  LOCALE_STHOUSAND = &HF 'thousand separator
  LOCALE_STIME = &H1E 'time separator
  LOCALE_STIMEFORMAT = &H1003 'time format string
  LOCALE_SYEARMONTH = &H1006 'The Year/Month formatting string for the locale
End Enum

Private Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Integer
End Type

Private Const cSEPARATOR = "", cSPACER = "", cATSIGN = "" '&H1, &H2, &H3
Private Const cWHITESPACE = " " & vbCr & vbLf & vbTab & cSPACER

'Registry functions
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegEnumValue Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, lpData As Any, lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long

Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const HKEY_USERS = &H80000003

Const ERROR_SUCCESS = 0&

Const SYNCHRONIZE = &H100000
Const STANDARD_RIGHTS_READ = &H20000
Const STANDARD_RIGHTS_WRITE = &H20000
Const STANDARD_RIGHTS_EXECUTE = &H20000
Const STANDARD_RIGHTS_REQUIRED = &HF0000
Const STANDARD_RIGHTS_ALL = &H1F0000
Const KEY_QUERY_VALUE = &H1
Const KEY_SET_VALUE = &H2
Const KEY_CREATE_SUB_KEY = &H4
Const KEY_ENUMERATE_SUB_KEYS = &H8
Const KEY_NOTIFY = &H10
Const KEY_CREATE_LINK = &H20
Const KEY_READ = ((STANDARD_RIGHTS_READ Or KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY) And (Not SYNCHRONIZE))

Const REG_DWORD = 4
Const REG_BINARY = 3
Const REG_SZ = 1

Private Declare Sub CopyMemory Lib "KERNEL32" Alias "RtlMoveMemory" (Destination As Any, source As Any, ByVal length As Long)

Private Declare Function LogonUser Lib "Advapi32" Alias "LogonUserA" (ByVal lpszUsername As String, ByVal lpszDomain As String, ByVal lpszPassword As String, ByVal dwLogonType As Long, ByVal dwLogonProvider As Long, phToken As Long) As Long
Private Const LOGON32_PROVIDER_DEFAULT = 0
Private Const LOGON32_LOGON_NETWORK = 3&

Private Declare Function CoCreateGuid Lib "OLE32.DLL" (pGUID As GUID) As Long
Private Declare Function StringFromGUID2 Lib "OLE32.DLL" (pGUID As GUID, ByVal PointerToString As Long, ByVal MaxLength As Long) As Long
Private Type GUID
    Guid1 As Long
    Guid2 As Long
    Guid3 As Long
    Guid4(0 To 7) As Byte
End Type

Public Sub Content(ContentId As Long, Optional Parameters As String)
  RenderContent (ContentId), Parameters
End Sub

Private Function FileExists(path As String, Optional map As Boolean = True) As Boolean
  On Error Resume Next
  
  If LTrim(Left(path, 4)) = "http" Then
    FileExists = True
  Else
    If map Then
      FileExists = (GetAttr(pASPServer.MapPath(path)) And vbDirectory) = 0
    Else
      FileExists = (GetAttr(path) And vbDirectory) = 0
    End If
    
    If Err <> 0 Then FileExists = False
  End If
End Function

Private Function LoadScripts(Optional pageId As Variant) As String
  Dim areaId As Variant, filter As String
  
  If IsMissing(pageId) Then
    filter = pProcessPage
  Else
    filter = pageId & " AND fRenderAs<>" & eRenderAsShortcut
  End If
  
  With Connect.Execute("SELECT fCodeBehind, fPageId, fRenderAs, fParameters FROM eSiteContents WHERE fPageId=" & filter)
    While Not .EOF
      If .Fields("fRenderAs").value = eRenderAsShortcut Then
        LoadScripts = LoadScripts & _
          LoadScripts(Connect.Execute("SELECT fPageId FROM eSiteContents WHERE fId=" & Val(.Fields("fParameters").value)).Fields(0).value)
      Else
        If .Fields(0).value < 0 Then LoadScripts = LoadScripts & "," & .Fields(0).value
      End If
      .MoveNext
    Wend
  End With
  
  areaId = Null
  With Connect.Execute("SELECT fCodeBehind, fAreaId FROM eSitePages WHERE fId=" & IIf(IsMissing(pageId), pProcessPage, pageId))
    If Not .EOF Then
      If .Fields(0).value < 0 Then LoadScripts = LoadScripts & "," & .Fields(0).value
      areaId = .Fields(1).value
    End If
  End With
  
  While Not IsNull(areaId)
    With Connect.Execute("SELECT fCodeBehind, fParentArea FROM eSiteAreas WHERE fId=" & areaId)
      If Not .EOF Then
        If .Fields(0).value < 0 Then LoadScripts = LoadScripts & "," & .Fields(0).value
        areaId = .Fields(1).value
      Else
        areaId = Null
      End If
    End With
  Wend
  
  If IsMissing(pageId) Then
  With Connect.Execute("SELECT fCodeBehind FROM eSiteSites")
    If .Fields(0).value < 0 Then
      LoadScripts = .Fields(0).value & LoadScripts
    Else
      LoadScripts = Mid(LoadScripts, 2)
    End If
  End With
  End If
End Function

Private Sub LoadVBScript(Optional reload As Boolean = False)
  Static timeStamp As Double

  With Connect.Execute("SELECT MAX(fModified) FROM eSiteTexts WHERE fLanguage='vbscript' AND fModified>" & Replace(timeStamp, ",", "."))
    If reload Or Not IsNull(.Fields(0).value) Then
      If pScript.Language <> "" Then pScript.reset
      
      pScript.Language = "vbscript"
      pScript.ExecuteStatement "SetLocale " & pASPSession.LCID
      pScript.AllowUI = False
      
      If pRS Is Nothing Then Set pRS = New ADODB.Recordset
      pScript.AddObject "eSiteRecordSet", pRS, True
      
      pScript.AddObject "ASPRequest", GetObjectContext("Request")
      pScript.AddObject "ASPResponse", GetObjectContext("Response")
      pScript.AddObject "ASPServer", GetObjectContext("Server")
      pScript.AddObject "ASPSession", GetObjectContext("Session")
      pScript.AddObject "ASPApplication", GetObjectContext("Application")
      
      If IsNumeric(pASPApplication("eSiteScriptTimeout")) Then pScript.Timeout = pASPApplication("eSiteScriptTimeout")
      
      'Set VBScript connections
      peSiteConnectionStrings = "Const cnneSite=""" & Replace(eSiteConnectionString, """", """""") & """" & vbCrLf
      With peSiteConnections("esite").Execute("SELECT fName, fConnectionString FROM eSiteDataSources WHERE fName <> 'eSite'")
        While Not .EOF
          peSiteConnectionStrings = peSiteConnectionStrings & "Const cnn" & .Fields(0).value & "=""" & Replace(.Fields(1).value, """", """""") & """" & vbCrLf
          .MoveNext
        Wend
      End With
      pScript.AddCode peSiteConnectionStrings
      
      'Add VBScript
      With Connect.Execute("SELECT fText, fId FROM eSiteTexts WHERE fLanguage='vbscript'")
        On Error Resume Next
        While Not .EOF
          pScript.AddCode .Fields(0).value
          
          If Err.number <> 0 Then
            Dim number As Integer, source As String, obj As String, description As String
            
            number = pScript.Error.number
            source = pScript.Error.source
            
            With Connect.Execute("SELECT fId FROM eSiteSites WHERE fCodeBehind=" & .Fields(1).value)
              If Not .EOF Then obj = "S" & .Fields(0).value
            End With
            With Connect.Execute("SELECT fId FROM eSiteAreas WHERE fCodeBehind=" & .Fields(1).value)
              If Not .EOF Then obj = "A" & .Fields(0).value
            End With
            With Connect.Execute("SELECT fId FROM eSitePages WHERE fCodeBehind=" & .Fields(1).value)
              If Not .EOF Then obj = "P" & .Fields(0).value
            End With
            With Connect.Execute("SELECT fId FROM eSiteContents WHERE fCodeBehind=" & .Fields(1).value)
              If Not .EOF Then obj = "C" & .Fields(0).value
            End With
            
            description = pScript.Error.description & "... in code behind of " & obj & " Ln " & pScript.Error.Line & " Col " & pScript.Error.Column
            
            pScript.Error.Clear
            On Error GoTo 0
            
            timeStamp = 0#
            
            Err.Raise number, source, description
          End If
          
          .MoveNext
        Wend
      End With
    
      'eSiteLocalizeDate
      pScript.AddCode _
        "Function eSiteLocalizeDate(value, fromLocale, toLocale)" & vbCrLf & _
        "  Dim currentLocale " & vbCrLf & _
        "  currentLocale = GetLocale()" & vbCrLf & _
        "  SetLocale(fromLocale): eSiteLocalizeDate = CDate(value)" & vbCrLf & _
        "  SetLocale(toLocale): eSiteLocalizeDate = FormatDateTime(eSiteLocalizeDate)" & vbCrLf & _
        "  SetLocale(currentLocale)" & vbCrLf & _
        "End Function"
    
      timeStamp = .Fields(0).value
    End If
  End With
End Sub

Private Sub PathLinks(refid As Long, cssClass As String, LayoutString As String)
  Dim template As String, areaId As Variant, rs As ADODB.Recordset, separator As String

  ParseLayoutString LayoutString
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence
  
  pASPResponse.Write "<nav" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSitePathLinks", cssClass) & "'>"
  
  SetupContent refid

  If pContentLayout.Settings(eSetImage) <> "" Then
    separator = "<img src='" & pContentLayout.Settings(eSetImage) & "' alt=''/>"
  Else
    separator = "/"
  End If

  With Connect.Execute("SELECT fAreaId, fTitle FROM eSitePages WHERE fId=" & RequestQueryString("*p"))
    template = LocalizedText(.Fields(1).value)
    areaId = .Fields(0).value
  End With
  
  While IsNumeric(areaId)
    Set rs = Connect.Execute("SELECT fParentArea, fTemplate, fMainPage, fName FROM eSiteViewAreas WHERE fId=" & areaId)
    If rs.EOF Then
      Set rs = Connect.Execute("SELECT fParentArea, fName FROM eSiteAreas WHERE fId=" & areaId)
      If MyBool(pContentLayout.Settings(eSetShort)) = 0 Then template = LocalizedText(rs.Fields(1).value) & separator & template
    Else
      template = "<a href='" & rs.Fields(1).value & "?*p=" & rs.Fields(2).value & "'>" & LocalizedText(rs.Fields(3).value) & "</a>" & separator & template
    End If
    areaId = rs.Fields(0).value
  Wend
  
  With Connect.Execute("SELECT P.fTemplate, P.fId, S.fName FROM eSiteSites S, eSiteViewPages P WHERE S.fHomePage=P.fId")
    template = "<a href='" & .Fields(0).value & "?*p=" & .Fields(1).value & "'>" & LocalizedText(.Fields(2).value) & "</a>" & separator & template
  End With

  pASPResponse.Write template

  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></nav>"
End Sub

'Replace or Remove a request string argument
Private Function ProcessRequest(Argument As String, Optional value As String = "", Optional info As Variant, Optional crypted As Boolean = False) As String
  Dim i As Integer, InfoCopy As String

  If crypted Then
    Argument = Argument & "*"
    value = Crypt(value)
  End If

  If IsMissing(info) Then InfoCopy = Request Else InfoCopy = CStr(info)

  i = InStr(1, InfoCopy, Argument & "=", vbTextCompare)
  If i = 1 Then
    If value <> "" Then ProcessRequest = Argument & "=" & pASPServer.URLEncode(value) 'Update
    i = InStr(2, InfoCopy, "&") 'Skip to &
    If i > 0 Then ProcessRequest = ProcessRequest & Mid(InfoCopy, i)
    Exit Function
  End If

  i = InStr(1, InfoCopy, "&" & Argument & "=", vbTextCompare)
  If i > 0 Then
    If value <> "" Then
      ProcessRequest = Left(InfoCopy, i) & Argument & "=" & pASPServer.URLEncode(value) 'Update
    Else
      ProcessRequest = Left(InfoCopy, i - 1)
    End If
    i = InStr(i + 1, InfoCopy, "&") 'Skip to &
    If i > 0 Then ProcessRequest = ProcessRequest & Mid(InfoCopy, i)
  Else
    If Argument = "." Then
      Dim regex As New RegExp, ma As Match
      
      regex.pattern = ".+&?"
      regex.Global = True
      
      ProcessRequest = RequestQueryString
      For Each ma In regex.Execute(InfoCopy)
        ProcessRequest = ProcessRequest(Left(ma.value, InStr(ma.value, "=") - 1), Mid(ma.value, InStr(ma.value, "=") + 1), ProcessRequest)
      Next
    ElseIf value <> "" Then
      ProcessRequest = IIf(InfoCopy = "", "", InfoCopy & "&") & Argument & "=" & pASPServer.URLEncode(value)
    Else
      ProcessRequest = InfoCopy 'Do nothing
    End If
  End If
End Function

Private Sub ParseLayoutString(LayoutString As String)
  Dim i As Integer, j As Integer, k As Long, row As Integer, c As Long, tmpStr As String
  Dim activeType As LayoutTypeEnum, arg As Integer, a As Integer, save As Boolean, multiDestination As Boolean
  Dim rs As ADODB.Recordset

  save = False
  GoSub checkIt
  GoSub saveIt
  
  ' Disable all forms
  If CBool(pASPSession("eSiteDisableForms")) = True Then pContentLayout.Settings(eSetDisabled) = True
  
  If eSiteIsKeyLess Then
    pContentLayout.MaxRows = 5
    If Second(Now) Mod 5 = 0 Then pContentLayout.Settings(eSetDisabled) = True
  End If
  Exit Sub

saveIt:
  save = True
  ReDim pContentLayout.LayoutType(pContentLayout.Elements)
  ReDim pContentLayout.RowAttributes(pContentLayout.Elements)
  ReDim pContentLayout.Attributes(pContentLayout.Elements)
  ReDim pContentLayout.Param(pContentLayout.Elements)
  ReDim pContentLayout.Special(pContentLayout.Elements)

  Erase pContentLayout.Settings
  pContentLayout.MaxRows = 25
  pContentLayout.FormButtons = 0
  multiDestination = False

  pContentLayout.Settings(eSetRowNumber) = "False"
  pContentLayout.Settings(eSetShort) = "True"
  pContentLayout.Settings(eSetTranspose) = "False"
  pContentLayout.Settings(eSetDisabled) = "False"
  pContentLayout.Settings(eSetId) = pCurrentContent
  pContentLayout.Settings(eSetPages) = 5
  pContentLayout.Upload = False

checkIt:
  With pContentLayout
    row = 1
    .Elements = 1

    If save Then
      .LayoutType(0) = eLayoutTypeNewLine
      .Param(0) = "<tr><td>"
      a = 0
    End If

    arg = 0
    activeType = eLayoutTypeNone
    For i = 1 To Len(LayoutString)
      c = Asc(Mid(LayoutString, i, 1))

      Select Case c
      Case &H20, &HD, &HA, &H9 'Space, CR, LF, TAB
      Case &H2F '/*
        If Mid(LayoutString, i + 1, 1) = "*" Then
          j = InStr(i + 2, LayoutString, "*/")
          If j = 0 Then i = i + 1: GoTo syntaxError
          i = j + 1
        ElseIf Mid(LayoutString, i + 1, 1) = "/" Then
          j = InStr(i + 2, LayoutString, vbCrLf)
          If j = 0 Then
            i = Len(LayoutString)
          Else
            i = j + 1
          End If
        Else
          GoTo syntaxError
        End If
        
      Case &H5C '\'
        c = Asc(Mid(LayoutString, i + 1, 1))
      
        If c = &H61 Or c = &H41 Then 'a | A' Attributes
          If Mid(LayoutString, i + 2, 2) <> "('" Then i = i + 1: GoTo syntaxError
          arg = IIf(c = &H61, 2, 3)
        Else
          If activeType = eLayoutTypeAnchor Then i = i + 1: GoTo syntaxError
          
          arg = 0
          activeType = eLayoutTypeNone
          Select Case c
          Case &H72 'r' New line within a cell
            If save Then
              .LayoutType(.Elements) = eLayoutTypeCR
              .Param(.Elements) = "<br/>"
            End If
          Case &H6E 'n' New row
            row = row + 1
            If save Then
              .LayoutType(.Elements) = eLayoutTypeNewLine
              .Param(.Elements) = "<tr><td>"
              a = .Elements
            End If
          Case &H74 't' New column
            If save Then
              .LayoutType(.Elements) = eLayoutTypeHTab
              .Param(.Elements) = " <td>"
              a = .Elements
            End If
          Case &H73 's' Settings
            If Mid(LayoutString, i + 2, 2) <> "('" Then i = i + 1: GoTo syntaxError
            arg = 1
            If save Then .LayoutType(.Elements) = eLayoutTypeSettings
          Case Else
             i = i + 1
             GoTo syntaxError
          End Select
        
          .Elements = .Elements + 1
        End If
        i = i + 1
      Case &H3C '<' Backup to the previous field
        arg = 0
        If save Then .LayoutType(.Elements) = eLayoutTypeBackup
        .Elements = .Elements + 1
      Case &H3E '>' Skip the current field
        arg = 0
        If save Then .LayoutType(.Elements) = eLayoutTypeSkip
        .Elements = .Elements + 1
      Case &H69, &H49 'i | I' Image
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeImage: .Special(.Elements) = (c = &H49): a = .Elements
        .Elements = .Elements + 1
      Case &H74, &H54 't | T' Text
        If Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeText: .Special(.Elements) = (c = &H54)
        .Elements = .Elements + 1
      Case &H6A 'j' Javascript
        If activeType = eLayoutTypeAnchor Or Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeJavascript
        .Elements = .Elements + 1
      Case &H6C, &H4C 'l | L' Field label
        If activeType = eLayoutTypeAnchor Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeLabel: .Special(.Elements) = (c = &H4C): a = .Elements
        .Elements = .Elements + 1
      Case &H66, &H46 'f | F' Field
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeField: .Special(.Elements) = (c = &H46)
        .Elements = .Elements + 1
      Case &H76, &H56 'v | V' Value
        If Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeValue: .Special(.Elements) = (c = &H56)
        .Elements = .Elements + 1
      Case &H4E, &H6E 'n | N'  Select Nth value
        If Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeSelectNth: .Special(.Elements) = (c = &H4E)
        .Elements = .Elements + 1
      Case &H61, &H41 'a | A' Anchor
        If activeType = eLayoutTypeAnchor Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeAnchor
        If save Then .LayoutType(.Elements) = eLayoutTypeAnchor: .Special(.Elements) = (c = &H41): a = .Elements
        .Elements = .Elements + 1
      Case &H70, &H50 'p | P' Parameter
        If activeType = eLayoutTypeNone Then GoTo syntaxError
        arg = 1
        If save Then .LayoutType(.Elements) = eLayoutTypeParameter: .Special(.Elements) = (c = &H50)
        .Elements = .Elements + 1
      Case &H6F, &H4F  'o | O' Content
        If activeType = eLayoutTypeAnchor Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeObject
        If save Then .LayoutType(.Elements) = eLayoutTypeObject: .Special(.Elements) = (c = &H4F): a = .Elements
        .Elements = .Elements + 1
      Case &H71 'q' Dynamic form
        If activeType = eLayoutTypeAnchor Or Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        .Elements = .Elements + 1
      Case &H68, &H6B 'h | k' Hidden or Key
        If activeType = eLayoutTypeAnchor Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = IIf(c = &H68, eLayoutTypeHidden, eLayoutTypeKey): a = .Elements
        .Elements = .Elements + 1
      Case &H65, &H45 'e | E' Edit box
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeEditBox: .Special(.Elements) = (c = &H45): a = .Elements
        .Elements = .Elements + 1
      Case &H77, &H57 'w | W' Password box
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypePwdBox: .Special(.Elements) = (c = &H57): a = .Elements
        .Elements = .Elements + 1
      Case &H75, &H55 'u | U' URI selection box
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeURISelectionBox: .Upload = True: .Special(.Elements) = (c = &H55): a = .Elements
        .Elements = .Elements + 1
      Case &H6D, &H4D 'm | M' Multiline edit box or memo box
        If activeType = eLayoutTypeAnchor Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then
          .LayoutType(.Elements) = eLayoutTypeMemoBox: .Special(.Elements) = (c = &H4D): a = .Elements
          .Attributes(.Elements) = "rows='5' cols='50'"
        End If
        .Elements = .Elements + 1
      Case &H72, &H52 'r | R' Radio button
        If activeType = eLayoutTypeAnchor Or Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeRadioButton: .Special(.Elements) = (c = &H52): a = .Elements
        .Elements = .Elements + 1
      Case &H63, &H43 'c | C' Check box
        If activeType = eLayoutTypeAnchor Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeCheckBox: .Special(.Elements) = (c = &H43): a = .Elements
        .Elements = .Elements + 1
      Case &H73, &H53 's | S' Multiselection box
        If activeType = eLayoutTypeAnchor Or Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeMultiselection: .Special(.Elements) = (c = &H53): a = .Elements
        .Elements = .Elements + 1
      Case &H64, &H44 'd | D' Drop down
        If Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeDropdown: .Special(.Elements) = (c = &H44): a = .Elements
        .Elements = .Elements + 1
      Case &H62 'b' Button
        If activeType = eLayoutTypeAnchor Or Mid(LayoutString, i + 1, 2) <> "('" Then GoTo syntaxError
        arg = 1
        activeType = eLayoutTypeButton
        ' First button is considered the default button: 'b' becomes 'B'
        If save Then .LayoutType(.Elements) = eLayoutTypeButton: .Special(.Elements) = (pContentLayout.FormButtons = 0): a = .Elements
        .Elements = .Elements + 1
      Case &H78 To &H7A 'x, y, z' Coordinates
        arg = 1
        activeType = eLayoutTypeNone
        If save Then .LayoutType(.Elements) = eLayoutTypeGraph + c: a = .Elements
        .Elements = .Elements + 1
        
      Case &H28 '(' Arguments
        If arg = 0 Then GoTo syntaxError
        If Mid(LayoutString, i + 1, 1) <> "'" Then GoTo syntaxError
        
        j = i + 2
        
        Select Case Mid(LayoutString, i - 1, 1)
        Case "q" 'Dynamic forms
          k = InStr(j, LayoutString, "('")
          Do While k <> 0 And k < InStr(i, LayoutString, "')")
            i = InStr(k, LayoutString, "')") + 2
            k = InStr(i, LayoutString, "('")
          Loop
          i = InStr(i, LayoutString, "')") + 1
          
          ParseLayoutString Left(LayoutString, j - 4) & Evaluate(Mid(LayoutString, j, i - j - 1)) & Mid(LayoutString, i + 1)
          Exit Sub
        Case Else
          i = InStr(j, LayoutString, "')") + 1
        End Select
          
        If i = 1 Then
          i = j - 2
          GoTo syntaxError
        End If

        k = 0
        If save And arg > 1 Then
          If .LayoutType(a) = eLayoutTypeNewLine And arg = 3 Then
            .RowAttributes(a) = Mid(LayoutString, j, i - 1 - j)
          Else
            .Attributes(a) = Mid(LayoutString, j, i - 1 - j) 'Set attributes
          End If
        Else
          If save Then
            c = .LayoutType(.Elements - 1)
  
            'Expand a('<page>') to ap('*p=<page>')
            If c = eLayoutTypeAnchor Then
              tmpStr = Evaluate(Mid(LayoutString, j, i - 1 - j))
              
              If tmpStr = "." Then tmpStr = RequestQueryString("*p")
              
              If IsNumeric(tmpStr) Then
                Set rs = peSiteConnections("esite").Execute("SELECT fTemplate FROM eSitePages WHERE fId=" & tmpStr)
                If Not rs.EOF Then
                  .Param(.Elements - 1) = rs.Fields(0).value
                Else
                  .Param(.Elements - 1) = "default.asp"
                End If
                Set rs = Nothing
  
                .LayoutType(.Elements) = eLayoutTypeParameter
                .Param(.Elements) = "*p;" & tmpStr
                k = 1
              Else
                .Param(.Elements - 1) = Mid(LayoutString, j, i - 1 - j)
              End If
            Else 'Assign parameters
              .Param(.Elements - 1) = Mid(LayoutString, j, i - 1 - j)
            End If
  
            If c = eLayoutTypeLabel And .Param(.Elements - 1) = "" Then
              .Param(.Elements - 1) = "('')"
  
            ElseIf c = eLayoutTypeParameter Or c = eLayoutTypeHidden Or c = eLayoutTypeKey Then
              If Extract(.Param(.Elements - 1), 1) = "" Then i = InStrRev(LayoutString, "('", i) + 1: GoTo syntaxError
  
            'Check value: syntax there must be at least two semicolin
            ElseIf c = eLayoutTypeValue Or (c >= eLayoutTypeMultiselection And c <= eLayoutTypeDropdown) Then
              If InStr(.Param(.Elements - 1), ";") = InStrRev(.Param(.Elements - 1), ";") Then i = i - 2: GoTo syntaxError
            
            ElseIf c = eLayoutTypeImage Or c = eLayoutTypeSelectNth Then
              .Param(.Elements - 1) = ";;" & .Param(.Elements - 1)
            
            'Check action button
            ElseIf c = eLayoutTypeButton Then
              ParseAction .Elements - 1
  
            'Save settings
            ElseIf c = eLayoutTypeSettings Then
              .Elements = .Elements - 1
              ParseSettings (.Param(.Elements))
              .Param(.Elements) = ""
              .Special(.Elements) = False
            End If
          End If

          'Increment Elements by one since a('<page>') is expanded to ap('*p;<page>')
          If activeType = eLayoutTypeAnchor Then
            If IsNumeric(Mid(LayoutString, j, i - 1 - j)) Or (Mid(LayoutString, j, i - 1 - j) = "." And Mid(LayoutString, j - 3, i - 1 - j + 5) <> "p('.')") Or k = 1 Then
              .Elements = .Elements + 1
            End If
          End If
        End If
        
        arg = 0
      Case Else
        GoTo syntaxError
      End Select
    Next i

    If save Then .LayoutType(.Elements) = eLayoutTypeSkip
    .Elements = .Elements + 1
  End With
  
  'Check for unclosed activeType
  If activeType = eLayoutTypeAnchor Then GoTo syntaxError
  
  Return

syntaxError:
  If Not rs Is Nothing Then Set rs = Nothing
  
  pContentLayout.Elements = 0
  If Err = 0 Then
    Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", _
     LoadErrString(eErrStringSyntax) & ": " & Left(LayoutString, i) & "..."
  Else
    Err.Raise Err.number, "eSite.WebPage", _
     LocalizedText(eErrSQLSyntax) & ": " & Left(LayoutString, i) & ".... " & Err.description
  End If
End Sub

Private Function RenderContent(ContentId As Integer, Parameters As String) As Boolean
  Dim j As Integer, Content As Variant, refContent As Variant, tmpStr As String, tmpRS As ADODB.Recordset, tmpContentLayout As LayoutFormat, copyId As Integer, cQueryString As String
  
  RenderContent = False
  
  On Error GoTo handleError
  
  copyId = pCurrentContent
  pCurrentContent = ContentId
  pASPSession("eSiteCurrentContent") = pCurrentContent
  cQueryString = pQueryString
  
  pQueryString = Parameters
  
  Set tmpRS = pRS
  MoveContentLayout pContentLayout, tmpContentLayout
  
  'Retrieve content
  Set pRS = Connect.Execute("SELECT * FROM eSiteViewContents WHERE fId=" & pCurrentContent)
  If pRS.EOF Then
    Set pRS = Nothing
    GoTo handleError
  End If
  Content = pRS.GetRows(1)
  Set pRS = Nothing

  pCurrentRenderAs = Content(eContentRenderAs, 0)

  'Verify if record references another content
  If Content(eContentRenderAs, 0) = eRenderAsShortcut Then
    Content(eContentLayout, 0) = Content(eContentIdRef, 0)
  
    If IsNumeric(Content(eContentLayout, 0)) Then
      Set pRS = Connect.Execute("SELECT * FROM eSiteViewContents WHERE fId=" & Content(eContentLayout, 0))
      If Not pRS.EOF Then
        refContent = pRS.GetRows(1)
        For j = 0 To UBound(refContent, 1)
          If j <> eContentSectionId And j <> eContentSequence And j <> eContentCSSClass Then Content(j, 0) = refContent(j, 0)
        Next j
        Erase refContent
      End If
      Set pRS = Nothing
    End If
  End If

  'Make sure that there are no nulls
  For j = 0 To UBound(Content, 1)
    If IsNull(Content(j, 0)) Then Content(j, 0) = ""
  Next j

  Content(eContentLayout, 0) = LocalizedText((Content(eContentId, 0)))
  pProcessPage = (Content(eContentPageId, 0))

  Content(eContentCSSClass, 0) = Evaluate((Content(eContentCSSClass, 0)))

  'Render content
  Select Case Content(eContentRenderAs, 0)
  Case eRenderAsPageLinks
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = New ADODB.Recordset
      SetpRS Content, 0, True
    End If
    PageLinks (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), (Content(eContentLayout, 0)), RequestQueryString("*p")

  Case eRenderAsAreaLinks
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = New ADODB.Recordset
      SetpRS Content, 0, True
    End If
    AreaLinks RequestQueryString("*p"), (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), (Content(eContentLayout, 0)), (Content(eContentIdRef, 0))

  Case eRenderAsIndexedLinks
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = New ADODB.Recordset
      SetpRS Content, 0, True
    End If
    IndexedLinks (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), (Content(eContentLayout, 0))

  Case eRenderAsPathLinks
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = New ADODB.Recordset
      SetpRS Content, 0, True
    End If
    PathLinks (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), (Content(eContentLayout, 0))

  Case eRenderAsTabs
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = New ADODB.Recordset
      SetpRS Content, 0, True
    End If
    Tabs (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), (Content(eContentLayout, 0))

  Case eRenderAsForm
    ParseLayoutString (Content(eContentLayout, 0))
    
    Set pRS = New ADODB.Recordset
    If Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "" Then 'Fieldless form, open dummy record set
      pRS.Fields.Append "x", adChar, 1
      Form (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0)), (Content(eContentParameters, 0)), True
    ElseIf (pContentLayout.FormButtons And eButtonSearchMask) > 0 Then 'Search form, there is no need to open the record set
      pRS.ActiveConnection = Connect((Content(eContentDataSource, 0)))
'      pRS.Open ProcessQuery((content(eContentId, 0)), (content(eContentQuery, 0)), Connect((content(eContentDataSource, 0))), (content(eContentParameters, 0)))
      SetpRS Content, 0
      Form (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0)), (Content(eContentParameters, 0))
    Else
'      pRS.Open ProcessQuery((content(eContentId, 0)), (content(eContentQuery, 0)), Connect((content(eContentDataSource, 0))), (content(eContentParameters, 0))), Connect((content(eContentDataSource, 0))), adOpenStatic, , adCmdText
      SetpRS Content, 0, True
      If pRS.State <> adStateClosed Then
        Form (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0)), (Content(eContentParameters, 0))
      End If
    End If

  Case eRenderAsList
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = New ADODB.Recordset
'      pRS.Open ProcessQuery((content(eContentId, 0)), (content(eContentQuery, 0)), Connect((content(eContentDataSource, 0))), (content(eContentParameters, 0))), Connect((content(eContentDataSource, 0))), adOpenStatic, , adCmdText
      SetpRS Content, 0, True
      If pRS.State <> adStateClosed Then
        List (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0)), CInt(Val(RequestQueryString("*s" & Content(eContentId, 0))))
      End If
    End If
  
  Case eRenderAsTable
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = New ADODB.Recordset
'      pRS.Open ProcessQuery((content(eContentId, 0)), (content(eContentQuery, 0)), Connect((content(eContentDataSource, 0))), (content(eContentParameters, 0))), Connect((content(eContentDataSource, 0))), adOpenStatic, , adCmdText
      SetpRS Content, 0, True
      ParseLayoutString (Content(eContentLayout, 0))
      
      If pRS.State <> adStateClosed Then
        Table (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0)), CInt(Val(RequestQueryString("*s" & Content(eContentId, 0)))), (Content(eContentParameters, 0))
      End If
    End If

'      Case eRenderAsCube
'        If content(eContentDataSource, 0) <> "" Then
'          CubeSettings (content(eContentId, 0)), (content(eContentCSSClass, 0)), Connect((content(eContentDataSource, 0))), (content(eContentQuery, 0)), (content(eContentLayout, 0))
'        End If

  Case eRenderAsTree
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      ParseLayoutString (Content(eContentLayout, 0))

      Set pRS = New ADODB.Recordset
'      pRS.Open ProcessQuery((content(eContentId, 0)), (content(eContentQuery, 0)), Connect((content(eContentDataSource, 0))), (content(eContentParameters, 0))), Connect((content(eContentDataSource, 0))), adOpenStatic, , adCmdText
      SetpRS Content, 0, True
      If pRS.State <> adStateClosed Then
        Tree (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0))
      End If
    End If

  Case eRenderAsText
    If IsVisible(-1, pCurrentContent) Then
      If Content(eContentCSSClass, 0) = "" Then
        pASPResponse.Write "<div class='eSiteText'>" & Content(eContentLayout, 0) & "</div>"
      Else
        pASPResponse.Write "<div class='" & Content(eContentCSSClass, 0) & "'>" & Content(eContentLayout, 0) & "</div>"
      End If
    End If

  Case eRenderAsCalendar
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = Connect((Content(eContentDataSource, 0))).Execute(ProcessQuery((Content(eContentId, 0)), (Content(eContentQuery, 0)), Connect((Content(eContentDataSource, 0))), (Content(eContentParameters, 0))))
    Else
      Set pRS = Nothing
    End If
    Calendars (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0))
    
  Case eRenderAsImageMap
    If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
      Set pRS = Connect((Content(eContentDataSource, 0))).Execute(ProcessQuery((Content(eContentId, 0)), (Content(eContentQuery, 0)), Connect((Content(eContentDataSource, 0))), (Content(eContentParameters, 0))))
    End If
    ImageMap (Content(eContentId, 0)), (Content(eContentCSSClass, 0)), pRS, (Content(eContentLayout, 0))
    
  Case eRenderAsObject
    If IsVisible(-1, pCurrentContent) Then
      If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
        Set pRS = Connect((Content(eContentDataSource, 0))).Execute(ProcessQuery((Content(eContentId, 0)), (Content(eContentQuery, 0)), Connect((Content(eContentDataSource, 0))), (Content(eContentParameters, 0))))
      End If
      
      On Error Resume Next
      
      If pRS Is Nothing Then
        If Content(eContentCSSClass, 0) <> "" Then pASPResponse.Write "<div class='" & Content(eContentCSSClass, 0) & "'>"
        tmpStr = Evaluate((Content(eContentLayout, 0)))
        If Err.number <> 0 Then tmpStr = ExpParse((Content(eContentLayout, 0)), "")
        pASPResponse.Write tmpStr
        If Content(eContentCSSClass, 0) <> "" Then pASPResponse.Write "</div>"
      ElseIf Not pRS.EOF Then
        If Content(eContentCSSClass, 0) <> "" Then pASPResponse.Write "<div class='" & Content(eContentCSSClass, 0) & "'>"
        While Not pRS.EOF
          tmpStr = Evaluate((Content(eContentLayout, 0)))
          If Err.number <> 0 Then tmpStr = ExpParse((Content(eContentLayout, 0)), "")
          pASPResponse.Write tmpStr
          pRS.MoveNext
        Wend
        If Content(eContentCSSClass, 0) <> "" Then pASPResponse.Write "</div>"
      End If
      
      On Error GoTo handleError
    End If
    
  Case eRenderAsClientCode
    If IsVisible(-1, pCurrentContent) Then
      If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
        Set pRS = Connect((Content(eContentDataSource, 0))).Execute(ProcessQuery((Content(eContentId, 0)), (Content(eContentQuery, 0)), Connect((Content(eContentDataSource, 0))), (Content(eContentParameters, 0))))
      Else
        Set pRS = Connect.Execute("SELECT * FROM eSiteSites WHERE fProtocol=''")
      End If
    
      If Not pRS.EOF And Trim((Content(eContentLayout, 0))) = "" Then
        pASPResponse.Write pRS.Fields(0).value
      ElseIf Left((Content(eContentLayout, 0)), 1) = "=" Then
        pASPResponse.Write Evaluate((Content(eContentLayout, 0)))
      Else
        pASPResponse.Write ExpParse((Content(eContentLayout, 0)), "")
      End If
    End If
  
  Case eRenderAsServerCode
    If IsVisible(-1, pCurrentContent) Then
      If Not (Content(eContentDataSource, 0) = "" Or Content(eContentQuery, 0) = "") Then
        Set pRS = Connect((Content(eContentDataSource, 0))).Execute(ProcessQuery((Content(eContentId, 0)), (Content(eContentQuery, 0)), Connect((Content(eContentDataSource, 0))), (Content(eContentParameters, 0))))
      Else
        Set pRS = Connect.Execute("SELECT * FROM eSiteSites WHERE fProtocol=''")
      End If
      
      If Not pRS.EOF And Trim((Content(eContentLayout, 0))) = "" Then
        pASPResponse.Write pRS.Fields(0).value
      Else
        Evaluate "eSiteServerSideCode;" & (Content(eContentLayout, 0))
        pASPResponse.Write pASPSession("eSiteServerSideCode")
      End If
    End If
  End Select

  If Not pRS Is Nothing And (Content(eContentDataSource, 0) <> "" And Content(eContentQuery, 0) <> "") Then
    If pRS.State <> adStateClosed Then pRS.Close
    
    pRS.Open
    RenderContent = IsVisible(-1, pCurrentContent)
    pRS.Close
    
    Set pRS = Nothing
  Else
    RenderContent = IsVisible(-1, pCurrentContent)
  End If
  
  If RenderContent Then
      'Error
      If pContentLayout.Settings(eSetErr) <> "" Then
        pASPResponse.Write "<div class='eSiteErr'>" & pContentLayout.Settings(eSetErr) & "</div>"
        pASPSession("eSiteErr") = 0
        pASPSession("eSiteErrDescription") = ""
      End If
  End If
  
handleError:
  pCurrentContentAttributes = ""

  If Not IsEmpty(Content) And pASPSession("eSiteManage") And pASPSession("eSiteVerbose") Then
    tmpStr = "V" & Mid(CStr(Rnd()), 3)
    pASPResponse.Write "<img src='images/esite/info.gif' style='border:0px' alt='Verbose' alt='Verbose' onclick=""document.all['" & tmpStr & "'].style.display = ('none' == document.all['" & tmpStr & "'].style.display) ? '' : 'none'""/><code class='eSiteVerbose' id='" & tmpStr & "' style='display:none'><dl><dt>PRODUCT</dt><dd>" & eSiteMsg & "</dd>"
          
    j = Content(eContentRenderAs, 0)
    pASPResponse.Write _
     "<dt>CONTENT</dt><dd>Page: " & Content(eContentPageId, 0) & " §" & Content(eContentSectionId, 0) & "." & Content(eContentSequence, 0) & _
      " [" & Switch(j = eRenderAsText, "Text", j = eRenderAsAreaLinks, "Area Links", j = eRenderAsPageLinks, "Page Links", j = eRenderAsIndexedLinks, "Indexed Links", j = eRenderAsPathLinks, "Path Links", j = eRenderAsTabs, "Tabs", _
      j = eRenderAsList, "List", j = eRenderAsTable, "Table", j = eRenderAsCube, "Cube", j = eRenderAsTree, "Tree", j = eRenderAsForm, "Form", _
      j = eRenderAsImageMap, "Image Map", j = eRenderAsShortcut, "Content", j = eRenderAsCalendar, "Calendar", j = eRenderAsObject, "Dynamic Text", _
      j = eRenderAsClientCode, "Client side code", j = eRenderAsServerCode, "Server side code", True, "Unknown") & "]</dd>"

    If Content(eContentDataSource, 0) <> "" Then pASPResponse.Write "<dt>CONNECTION</dt><dd>" & Mid(pASPSession("eSiteVerboseStr"), InStrRev(pASPSession("eSiteVerboseStr"), "</dd> ") + 6) & "</dd>"
    If Content(eContentLayout, 0) <> "" Then pASPResponse.Write "<dt>LAYOUT</dt><dd>" & Replace(AttributeEncode(Content(eContentLayout, 0)), vbCrLf, "<br/>") & "</dd>"
  
    If Err.number <> 0 Then pASPResponse.Write "<dt>ERROR</dt><dd>[" & Err.number & "] " & AttributeEncode(Err.description) & "</dd>"
    
    pASPResponse.Write "</code><br/>"
    RenderContent = True
  End If

  If Not IsEmpty(Content) Then Erase Content

  Set pRS = tmpRS
  MoveContentLayout tmpContentLayout, pContentLayout
  pCurrentContent = copyId
  pASPSession("eSiteCurrentContent") = pCurrentContent
  pQueryString = cQueryString
End Function

Private Function RenderAnchor(html As String) As String
  If MyBool(pASPApplication("eSiteAuthorizedLinks")) = 1 Then
    Dim i As Integer, Param As String

    i = InStr(html, "*p=") + 3
    If i > 3 And Not IsVisible(Val(Mid(html, i)), -1) Then Exit Function
  End If

'  If InStr(html, "*r=") <> 0 Then
'    i = InStr(html, ")?")
'    If i > 0 Then
'      param = Mid(html, i + 1, InStr(i, html, """>") - i - 1) & "&"
'      Mid(html, i + 1, InStr(i, html, """>") - i - 1) = Space(InStr(i, html, """>") - i - 1)
'      html = Replace(html, "§", param)
'    Else
'      html = Replace(html, "§", "?")
'    End If
'  End If

  RenderAnchor = html
End Function

Private Function RequestQueryString(Optional Param As Variant) As Variant
  If pQueryString <> "" Then ' Refresh: UTF-8
    Dim p As Variant

    If IsMissing(Param) Then
      RequestQueryString = pQueryString
    Else
      For Each p In Split(pQueryString, "&")
        If p Like (Param & "=*") Then
          RequestQueryString = URLDecode(Mid(p, Len(Param) + 2))
          Exit Function
        End If
      Next
    End If
  Else
    If IsMissing(Param) Then
      RequestQueryString = pASPRequest.QueryString
    Else
      If pASPRequest.QueryString.key(Param) <> "" Then
        RequestQueryString = pASPRequest.QueryString(Param) & ""
      ElseIf pASPRequest.QueryString.key(Param & "*") <> "" Then
        RequestQueryString = DeCrypt(pASPRequest.QueryString(Param & "*") & "")
      ElseIf Param = "*p" Then
        RequestQueryString = Connect.Execute("SELECT TOP 1 fHomePage FROM eSiteSites").Fields(0).value
      End If
    End If
  End If
End Function

Private Sub SetpRS(Content As Variant, index As Integer, Optional edit As Boolean = False)
  If LCase(Content(eContentDataSource, index)) = "vbscript" Then
    Evaluate "eSiteRecordSet;" & (Content(eContentQuery, index))
  ElseIf edit Then
    pRS.Open ProcessQuery((Content(eContentId, index)), (Content(eContentQuery, index)), Connect((Content(eContentDataSource, index))), (Content(eContentParameters, index))), Connect((Content(eContentDataSource, index))), adOpenStatic, , adCmdText
  Else
    pRS.Open ProcessQuery((Content(eContentId, index)), (Content(eContentQuery, index)), Connect((Content(eContentDataSource, index))), (Content(eContentParameters, index)))
  End If
End Sub

Private Sub Table(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String, Optional scrollTo As Long = 1, Optional params As String)
  Dim d As Integer, i As Integer, j As Integer, r As Integer, c As Integer, o As Integer, k As Integer, itm As Variant, LayoutType As LayoutTypeEnum, buttons As String, cols As Integer, col As Integer, distribute As Boolean, e As String
  Dim activeType As LayoutTypeEnum, strAnchor As String
  Dim formFields As String, fldValue As Variant, fldName As String, fldType As ADODB.DataTypeEnum, alias As String
  Dim arg As String, tmpStr As String, rowClass As String
  Dim labels As Boolean, top As Boolean, selection As Boolean, tmpAttributes As String, tmpRowAttributes As String
  Dim rsQPages As ADODB.Recordset
  Dim result As String, currentGroup As String, selector As Boolean
  Dim closeTag As String, button As Integer, flag As Boolean, bit As Long, checked As Boolean
  Dim executebtn As String, subcontents As New Collection

  If pContentLayout.Elements = 2 Then
    For c = 1 To rs.Fields.count
      LayoutString = LayoutString & "lf"
    Next c
    ParseLayoutString LayoutString
  End If
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence

  If MyBool(pContentLayout.Settings(eSetDisabled)) = 1 Then pContentLayout.FormButtons = 0
  
  If rs.EOF And (pContentLayout.FormButtons And (eButtonInsert Or eButtonSearchMask)) = 0 Then
    If pContentLayout.Settings(eSetNoData) <> "" Then EmbedContent "eSiteNoData " & SetCSSClass("eSiteTable", cssClass), pContentLayout.Settings(eSetNoData)
    Exit Sub
  End If

  If MyBool(pContentLayout.Settings(eSetGrid)) = 1 And (pContentLayout.FormButtons And eButtonSearchMask) <> 0 Then pContentLayout.Settings(eSetGrid) = False

  If (MyBool(pContentLayout.Settings(eSetGrid)) = 1 Or (pContentLayout.FormButtons And eButtonEditMask) <> 0) And pContentLayout.Settings(eSetKey) = "" Then
    Err.Raise eObjectError + eErrTableKey, "eSite.WebPage", LoadErrString(eErrTableKey) & ": " & LayoutString
    Exit Sub
  End If
  
  'Group field exists?
  If pContentLayout.Settings(eSetBreak) <> "" Then
    On Error Resume Next
    tmpStr = rs.Fields(pContentLayout.Settings(eSetBreak)).value & ""
    If Err <> 0 Then pContentLayout.Settings(eSetBreak) = ""
    On Error GoTo 0
  End If
  
  'Table heading
  pASPResponse.Write "<article" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteTable", cssClass) & "'>"
  
  SetupContent refid
  
  If pContentLayout.FormButtons <> 0 Then
    tmpStr = pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*r", "", RequestQueryString)
  
    pASPResponse.Write "<form " & pContentLayout.Settings(eSetForm) & " " & IIf(MyBool(pContentLayout.Settings(eSetRefresh)), " class='eSiteRefreshable' ", "") & "id='CF" & pContentLayout.Settings(eSetId) & "' method='post' action=""" & tmpStr & """"
    If pContentLayout.Upload Then
      pASPResponse.Write " enctype='multipart/form-data' >"
    Else
      pASPResponse.Write " enctype='multipart/form-data;accept-charset=UTF-8'>"
      If MyBool(pContentLayout.Settings(eSetRefresh)) Then
        pASPResponse.Write "<input type='hidden' name='*aAJAX' value='1'/>"
      End If
    End If
    pASPResponse.Write "<input type='hidden' name='*i' value='" & refid & "'/>" & _
      "<input type='hidden' name='*pp' value='" & pProcessPage & "'/>" & _
      "<input type='hidden' name='eSiteKeyValue' value='" & pContentLayout.Settings(eSetKey) & "'/>"
  End If
  pASPResponse.Write "<table>"

  labels = False
  For i = 1 To pContentLayout.Elements - 1
    labels = labels Or pContentLayout.LayoutType(i) = eLayoutTypeLabel
  Next
  
  If labels Then
    pASPResponse.Write "<thead><tr>"
    If MyBool(pContentLayout.Settings(eSetGrid)) = 0 And (pContentLayout.FormButtons And eButtonEditMask) <> 0 Then
      pASPResponse.Write "<th></th>"
    End If
  End If
  
  cols = 1
  c = 0
  For i = 1 To pContentLayout.Elements - 1
    If c >= rs.Fields.count Then
      fldName = ""
    Else
      fldName = rs(c).Name
    End If

    tmpStr = pContentLayout.Param(i)

    Select Case pContentLayout.LayoutType(i)
    Case eLayoutTypeLabel
      If tmpStr = "('')" Then
        pASPResponse.Write closeTag & "<th> ": closeTag = "</th>"
      Else
        'Make the column heading a link that sorts the column
        itm = Split(tmpStr & ";", ";")
        
        If itm(1) <> "" Then fldName = Evaluate((itm(1)), , params)
        
        'Single image map for controlling ordering
        arg = Request("*o" & refid)
        If arg = fldName & " desc" Then
          arg = "desc"
        ElseIf arg = fldName & " asc" Then
          arg = "asc"
        Else
          arg = "updown"
        End If
        pASPResponse.Write closeTag & "<th>" & IIf(itm(0) = "", fldName, Evaluate((itm(0))))
        If pContentLayout.Special(i) And InStr(1, rs.source, " AS " & fldName, vbTextCompare) = 0 Then
          strAnchor = ProcessRequest("*r", IIf(MyBool(pContentLayout.Settings(eSetRefresh)), refid, ""))
          strAnchor = ProcessRequest("*s" & refid, "", strAnchor)
          pASPResponse.Write " <map class='eSiteOrderBy' name='KVMap" & i & "'>" & _
            "<area href='" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*o" & refid, IIf(arg = "asc", "", fldName & " asc"), strAnchor) & "' shape='rect' coords='0, 0, 11, 7'>" & _
            "<area href='" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*o" & refid, IIf(arg = "desc", "", fldName & " desc"), strAnchor) & "' shape='rect' coords='0, 8, 11, 14'>" & _
            "</map><img border='0' src='images/esite/" & arg & ".gif' usemap='#KVMap" & i & "'>"
        End If
        closeTag = "</th>"

        Erase itm
      End If
      
      'Transform the label into a tab
      pContentLayout.LayoutType(i) = eLayoutTypeHTab
      If Not labels Then
        If (pContentLayout.FormButtons And Not eButtonSearchMask) = 0 Then
          pContentLayout.Attributes(0) = pContentLayout.Attributes(i)
          pContentLayout.RowAttributes(i) = cSPACER
        End If
      End If
      
      If cols = 1 Then pContentLayout.Attributes(0) = pContentLayout.Attributes(i)
      
      c = c - 1
      cols = cols + 1
    Case eLayoutTypeHTab
      If labels Then
        pASPResponse.Write closeTag & "<th> "
        closeTag = "</th>"
      End If

      If cols = 1 Then pContentLayout.Attributes(0) = pContentLayout.Attributes(i)
      
      c = c - 1
      cols = cols + 1
    Case eLayoutTypeImage
      If Not pContentLayout.Special(i) And tmpStr <> "" And InStr(3, tmpStr, ";") = 0 Then c = c - 1
    Case eLayoutTypeAnchor
      If tmpStr <> "" Then c = c - 1
    Case eLayoutTypeParameter
      If Extract(tmpStr, 2) <> "" Then c = c - 1
    Case eLayoutTypeNewLine, eLayoutTypeCR, eLayoutTypeText, eLayoutTypeValue, eLayoutTypeJavascript
      c = c - 1
    Case eLayoutTypeBackup
      c = IIf(c = 0, -1, c - 2)
    Case eLayoutTypeHidden, eLayoutTypeKey
      alias = Extract(tmpStr, 1)
      result = Extract(tmpStr, 2, True)
      
      'If the name and value of the field are set than do not skip field
      If alias <> "" And result <> "" Then c = c - 1
    End Select

scanHeading:
    c = c + 1
  Next i

  If cols <= 1 And Not labels Then
    cols = Val(pContentLayout.Settings(eSetCols))
    distribute = True
    pContentLayout.FormButtons = eButtonNone
  Else
    distribute = False
  End If
  
  'If pContentLayout.FormButtons & eButtonEditMask = 0 Then cols = cols - 1
  
  If cols <= 0 Then cols = 1
  
  'Move to the requested record in the record set
  If rs.EOF Then
    top = True
  Else
    scrollTo = IIf(scrollTo < 1, 1, scrollTo)
    If scrollTo > 1 Then rs.Move (scrollTo - 1) * pContentLayout.MaxRows
    If rs.EOF Then rs.MoveFirst: scrollTo = 1

    If rs.CursorType = adOpenForwardOnly Then
      top = True
    Else
      rs.MovePrevious
      top = rs.BOF
    End If
    If top Then rs.MoveFirst Else rs.MoveNext

'    rs.PageSize = pContentLayout.MaxRows
'    rs.AbsolutePage = scrollTo
'    top = (rs.AbsolutePage = 1)
  End If

  If closeTag <> "" Then
    pASPResponse.Write closeTag & "</tr>"
    closeTag = ""
  End If
  If labels Then pASPResponse.Write "</thead>"
  pASPResponse.Write "<tbody>"

  'Table cells
  rowClass = "eSiteTableOddRow"
  arg = ""
  r = 0
  Do While r < pContentLayout.MaxRows
    buttons = ""
    
    If r > 0 And rs.EOF = True Then Exit Do
    
    tmpRowAttributes = Evaluate(pContentLayout.RowAttributes(0))
    tmpAttributes = Evaluate(pContentLayout.Attributes(0))
    
    'Row selector button
    selector = False
      
    If MyBool(pContentLayout.Settings(eSetGrid)) = 1 Then
      'Do nothing
    ElseIf (pContentLayout.FormButtons And eButtonEditMask) <> 0 Then
      e = ""
      
      'Add new record if button eButtonAdd is present and we are not already adding a record
      If r = 0 And (pContentLayout.FormButtons And eButtonInsert) <> 0 Then
        If RequestQueryString("*e" & refid) <> "*" Then
          pASPResponse.Write "<tr " & tmpStr & " class='eSiteTableNewRow'><td style='width:16px;text-align:center'>" & _
            "<input class='button image' type='image' name='*a;;*' src='images/esite/selector.gif'/>" & _
            "</td><td colspan='" & cols & "'>...</td></tr>"
          rowClass = "eSiteTableEvenRow"
        Else
          pContentLayout.MaxRows = pContentLayout.MaxRows + 1
          tmpRowAttributes = "class='eSiteTableNewRow'"
          e = "*"
'          rs.filter = pContentLayout.Settings(eSetKey) & "=null"
        End If
      End If
        
      If e <> "*" And rs.EOF Then Exit Do
      
      If e = "" Then
        itm = Split(pContentLayout.Settings(eSetKey), ";")
        For j = 0 To UBound(itm)
          e = e & itm(j) & rs.Fields(Mid(itm(j), InStr(itm(j), ".") + 1)).value
        Next j
        Erase itm
      End If
      
      selector = True
    
      'Row number
    ElseIf r = 0 And (pContentLayout.FormButtons And eButtonSearchMask) <> 0 Then
      pContentLayout.MaxRows = pContentLayout.MaxRows + 1
      tmpRowAttributes = "class='eSiteTableNewRow'"
      e = "%"
    End If

'    If tmpRowAttributes = "" Then tmpRowAttributes = "class='" & rowClass & "'"
    tmpRowAttributes = tmpRowAttributes & " class='" & rowClass & "'"
    
    If rs.EOF And (e <> "*" And e <> "%") Then Exit Do
    
    'Group by...
    If pContentLayout.Settings(eSetBreak) <> "" And e <> "*" And Not (r = 0 And (pContentLayout.FormButtons And eButtonSearchMask) <> 0) Then
      If rs.Fields(pContentLayout.Settings(eSetBreak)).value <> currentGroup Then
        If closeTag = "</td>" And Val(pContentLayout.Settings(eSetCols)) - col > 0 Then
          closeTag = closeTag & "<td colspan='" & Val(pContentLayout.Settings(eSetCols)) - col & "'></td>"
        End If
        pASPResponse.Write IIf(closeTag = "", "", closeTag & "</tr>") & "<tr class='eSiteTableBreakRow'><td colspan='" & cols & "'>" & rs.Fields(pContentLayout.Settings(eSetBreak)).value & "</td></tr>"
        currentGroup = rs.Fields(pContentLayout.Settings(eSetBreak)).value
        closeTag = ""
        col = 0
      End If
    End If
    If Not distribute And col > 0 And r > 0 Then pASPResponse.Write closeTag & "</tr>": closeTag = ""
  
    c = 0
    i = 0
    While i <= pContentLayout.Elements - 1
      tmpStr = pContentLayout.Param(i)
      tmpAttributes = Evaluate(pContentLayout.Attributes(i))
      
      alias = ""
      If c < rs.Fields.count Then
        If pContentLayout.FormButtons > 0 And MyBool(pContentLayout.Settings(eSetGrid)) = 1 Then
          alias = rs(c).Name
          fldName = rs(c).Name & rs.Fields(pContentLayout.Settings(eSetKey)).value
        Else
          fldName = rs(c).Name
        End If
        fldType = rs(c).Type
        
        If Not (rs.EOF Or rs.BOF) And Not (e = "%" And r = 0) And (e <> "*" And pContentLayout.LayoutType(i) > eLayoutTypeFormatTypes) Then
          Select Case fldType
          Case adDate, adDBDate, adDBTime, adDBTimeStamp
            If Not IsNull(rs(c).value) Then fldValue = rs(c).value Else fldValue = ""
          Case Else
            fldValue = rs(c).value & ""
          End Select
        Else
          fldValue = ""
        End If
      Else
        fldValue = ""
        fldName = "Fld" & refid & "_" & c
        fldType = -1
      End If

      LayoutType = pContentLayout.LayoutType(i)
      If (LCase(RequestQueryString("*e" & refid)) <> LCase(e) And e <> "%") Or _
          pContentLayout.FormButtons = 0 Or pContentLayout.FormButtons = eButtonNone Or _
          ((pContentLayout.FormButtons And Not eButtonInsertDelete) = 0 And RequestQueryString("*e" & refid) <> "*") Or _
          ((pContentLayout.FormButtons And eButtonSearchMask) <> 0 And r <> 0) Or _
          (MyBool(pContentLayout.Settings(eSetGrid)) = 1 And fldName = alias) Then
        Select Case LayoutType
        Case eLayoutTypeEditBox, eLayoutTypeMemoBox: LayoutType = eLayoutTypeField
        Case eLayoutTypeURISelectionBox: LayoutType = eLayoutTypeNone
        Case eLayoutTypePwdBox: LayoutType = eLayoutTypeField: If fldValue <> "" Then fldValue = "*****"
        Case eLayoutTypeCheckBox: tmpAttributes = tmpAttributes & " disabled='disabled'"
        Case eLayoutTypeMultiselection: tmpAttributes = tmpAttributes & " disabled='disabled'"
        Case eLayoutTypeRadioButton: tmpAttributes = tmpAttributes & " disabled='disabled'"
        Case eLayoutTypeDropdown: LayoutType = eLayoutTypeSelectNth
        End Select
      End If
      d = (InStr(tmpAttributes, "disabled") > 0)

      If alias <> "" And (LayoutType And (eLayoutTypeLabelledFormFields Or eLayoutTypeForm)) = 0 Then fldName = alias

      If selection = True And LayoutType <> eLayoutTypeParameter Then
        If arg = "" Then pASPResponse.Write "'>" Else pASPResponse.Write "&" & arg & "'>"
        selection = False
      End If

      Select Case LayoutType
      Case eLayoutTypeHTab
        If cols > 0 And pContentLayout.RowAttributes(i) <> cSPACER Then
          pASPResponse.Write IIf(flag Or closeTag = "" Or Not labels, " " & closeTag & "<td " & tmpAttributes & ">", ""): closeTag = "</td>"
          flag = True
        End If
        c = c - 1

      Case eLayoutTypeNewLine
        If i <> 0 Then
            pASPResponse.Write "<p/>"
        Else
          flag = False
          If Not distribute Or (distribute And (col Mod cols) = 0) Then
            If selector And pContentLayout.FormButtons <> eButtonNone Then
              If RequestQueryString("*e" & refid) <> e Then
                pASPResponse.Write IIf(closeTag <> "", closeTag & "</tr>", "") & "<tr " & tmpRowAttributes & "><td style='width:16px;text-align:center'>" & _
                  "<input class='button image' type='image' name='*a;;" & e & "' src='images/esite/selector.gif'/></td>"
              Else
                pASPResponse.Write IIf(closeTag <> "", closeTag & "</tr>", "") & "<tr " & tmpRowAttributes & "><td style='width:16px;text-align:center'>" & _
                  "<input class='button image' type='image' name='*a;;' src='images/esite/selector.gif'/></td>"
              End If
            ElseIf Not (r = 0 And e = "*") Then
              pASPResponse.Write IIf(closeTag <> "", closeTag & "</tr>", "") & "<tr " & tmpRowAttributes & ">"
            End If
            
            If pContentLayout.LayoutType(i + 1) <> eLayoutTypeHTab Then
              pASPResponse.Write "<td " & tmpAttributes & ">"
              closeTag = "</td>"
            End If
            col = 0
            
            rowClass = IIf(rowClass = "eSiteTableEvenRow", "eSiteTableOddRow", "eSiteTableEvenRow")
          Else
            pASPResponse.Write closeTag & "<td " & tmpAttributes & ">"
            closeTag = "</td>"
          End If
        End If
        c = c - 1

      Case eLayoutTypeText, eLayoutTypeCR
        If pContentLayout.Special(i) Then tmpStr = AttributeEncode(tmpStr)
        
        If e = "%" And r = 0 Then
          'Do nothing
          activeType = eLayoutTypeNone
        ElseIf activeType = eLayoutTypeAnchor Then
          pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
          activeType = eLayoutTypeNone
        Else
          pASPResponse.Write tmpStr
        End If
        c = c - 1

      Case eLayoutTypeJavascript ' Not applicable, recursive rendering
        c = c - 1
      
      Case eLayoutTypeField
'        tmpStr = FormatField(fldValue, Extract(pContentLayout.param(i), 1), fldType)
        tmpStr = FormatField(fldValue, FormatType(False, fldType, Extract(pContentLayout.Param(i), 1)), fldType)
        
        If pContentLayout.Special(i) Then
          tmpStr = Replace(AttributeEncode(tmpStr), vbCrLf, "<br/>")
        End If
        
        If e = "%" And r = 0 Then
          'Do nothing
          activeType = eLayoutTypeNone
        ElseIf activeType = eLayoutTypeAnchor Then
          pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
          activeType = eLayoutTypeNone
        Else
          If LayoutType <> eLayoutTypeHidden And LayoutType <> eLayoutTypeKey Then pASPResponse.Write tmpStr & " "
        End If

      Case eLayoutTypeValue
        alias = Extract(tmpStr, 2)
        result = Evaluate(Extract(tmpStr, 3, True))
        tmpStr = Evaluate(Extract(tmpStr, 1))
        
        If e = "%" And r = 0 Then
          'Do nothing
        ElseIf tmpStr <> "hidden" Then
          If pContentLayout.Special(i) Then
            tmpStr = Replace(AttributeEncode(FormatField(result, tmpStr, fldType)), vbCrLf, "<br/>")
          Else
            tmpStr = FormatField(result, tmpStr, fldType)
          End If
          
          If activeType = eLayoutTypeAnchor Then
            pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
          Else
            pASPResponse.Write tmpStr
          End If
        End If
        activeType = eLayoutTypeNone
        
        'If name was specified save in session variable
        If alias <> "" Then
          If Left(alias, 2) = "@@" Then alias = Mid(alias, 3)
          pASPSession(alias) = result
        End If
        
        c = c - 1
        
      Case eLayoutTypeSelectNth
        If pContentLayout.Special(i) Then tmpStr = AttributeEncode(GetSelection(True, i, (fldValue))) Else tmpStr = GetSelection(True, i, (fldValue))
        
        If e = "%" And r = 0 Then
          'Do nothing
          activeType = eLayoutTypeNone
        ElseIf activeType = eLayoutTypeAnchor Then
          pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
          activeType = eLayoutTypeNone
        Else
          pASPResponse.Write tmpStr
        End If
         
        If e = "%" And r = 0 Then
          'Do nothing
          activeType = eLayoutTypeNone
        ElseIf LayoutType <> pContentLayout.LayoutType(i) And RequestQueryString("*e" & refid) = e Then
          pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & AttributeEncode((fldValue)) & "'/>"
        End If
        
        If LayoutType <> pContentLayout.LayoutType(i) And Extract(pContentLayout.Param(i), 1) <> "" Then c = c - 1
      
      Case eLayoutTypeImage
        result = Evaluate(GetSelection(True, i, (fldValue)))
        
        If pContentLayout.Special(i) Then
          If fldValue <> "" And FileExists((fldValue)) Then result = fldValue
        End If
        
        If e = "%" And r = 0 Then
          'Do nothing
        ElseIf result <> "" And FileExists((result)) Then
          If activeType = eLayoutTypeAnchor Then
            pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """><img " & tmpAttributes & " src='" & result & "'/></a>")
          Else
            pASPResponse.Write "<img " & tmpAttributes & " src='" & result & "'/>"
          End If
        End If
        activeType = eLayoutTypeNone
        If Not pContentLayout.Special(i) And tmpStr <> "" And InStr(3, tmpStr, ";") = 0 Then c = c - 1

      Case eLayoutTypeAnchor
        If RequestQueryString("*e" & refid) = e And Left(arg, 4) = "*aQS" Then
          j = InStr(arg, cSEPARATOR)
          If j > 0 Then pASPResponse.Write "<input type='hidden' name='" & Left(arg, j - 1) & "' value='" & AttributeEncode(Mid(arg, j + 1)) & "'/>"
        End If
      
        arg = ""
        
        If tmpStr = "" And IsNumeric(fldValue) Then tmpStr = "*p"
        
        activeType = eLayoutTypeAnchor
        If tmpStr = "" Then
          strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & fldValue
        Else
          If tmpStr = "*p" And IsNumeric((fldValue) & "") Then
            Set rsQPages = peSiteConnections("esite").Execute("SELECT fTemplate FROM eSitePages WHERE fId=" & fldValue)
            If Not rsQPages.EOF Then
              strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & rsQPages.Fields(0).value
            Else
              strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""default.asp"
            End If
            Set rsQPages = Nothing
            arg = "*p=" & fldValue
            c = c + 1
          Else
            strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & Evaluate(tmpStr, , , True)
          End If
          c = c - 1
        End If

      Case eLayoutTypeObject
        itm = Evaluate(pContentLayout.Param(i))
        If IsNumeric(itm) And Not IsEmpty(itm) Then
          o = itm
          c = c - 1
        Else
          o = Val(fldValue)
        End If
        arg = pASPRequest.QueryString
        pCurrentContentAttributes = pContentLayout.Attributes(i)
        activeType = eLayoutTypeObject * IIf(pContentLayout.Special(i), -1, 1)
      
      Case eLayoutTypeXAxis, eLayoutTypeYAxis
        If Extract(tmpStr, 2, True) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2, True)): c = c - 1
        j = Abs(Val(fldValue))
          
        If e = "%" And r = 0 Then
          'Do nothing
          activeType = eLayoutTypeNone
        ElseIf j > 0 Then
          If LayoutType = eLayoutTypeXAxis Then
'            tmpAttributes = "width='" & j & "px' " & tmpAttributes & " height='8px'"
            tmpAttributes = "style='width:" & j & "px;height:8px' " & tmpAttributes
          Else
'            tmpAttributes = "height='" & j & "px' " & tmpAttributes & " width='8px'"
            tmpAttributes = "style='height:" & j & "px;width:8px' " & tmpAttributes
          End If
            
          tmpStr = Extract(tmpStr, 1)
          If tmpStr = "" Then tmpStr = "images/esite/blue.gif"
          
          If activeType = eLayoutTypeAnchor Then
            pASPResponse.Write strAnchor & IIf(arg = "", "", "?" & arg) & """><img " & tmpAttributes & " src='" & tmpStr & "'/></a>"
            activeType = eLayoutTypeNone
          Else
            pASPResponse.Write "<img " & tmpAttributes & " src='" & tmpStr & "'/>"
          End If
        End If

      Case eLayoutTypeParameter
        If pContentLayout.Param(i) = "." Then
          If Left(arg, 4) = "*aQS" Then
            arg = arg & Replace(Replace(ProcessRequest("*p", , Request), "&", cSEPARATOR), "=", ";")
          Else
            arg = arg & ProcessRequest("*p", , Request)
          End If
          c = c - 1
        Else
          fldValue = FormatField(fldValue, "", fldType)
          tmpStr = Extract(pContentLayout.Param(i), 1): If tmpStr <> "" Then fldName = tmpStr
          
          If (RequestQueryString("*e" & refid) = e Or (e = "%" And r = 0)) And Left(arg, 4) = "*aQS" Then
            tmpStr = Extract(pContentLayout.Param(i), 2): If tmpStr <> "" Then fldValue = tmpStr: c = c - 1
            arg = Replace(Replace(arg, cSEPARATOR, "&"), ";", "=")
            arg = ProcessRequest(fldName, (fldValue), arg)
            arg = Replace(Replace(ProcessRequest("*p", , arg), "&", cSEPARATOR), "=", ";")
          Else
            tmpStr = Extract(pContentLayout.Param(i), 2): If tmpStr <> "" Then fldValue = Evaluate(tmpStr, , (fldValue)): c = c - 1
            arg = ProcessRequest(fldName, (fldValue), arg, pContentLayout.Special(i))
          End If
        End If

      Case eLayoutTypeBackup
        c = IIf(c = 0, -1, c - 2)

      Case eLayoutTypeHidden, eLayoutTypeKey
        alias = Extract(tmpStr, 1)
        result = Extract(tmpStr, 2, True)
        
        'If the name and value of the field are set than do not skip field
        If alias <> "" And result <> "" Then c = c - 1
        
        If Not (LCase(RequestQueryString("*e" & refid)) <> LCase(e) Or pContentLayout.FormButtons = 0) Or (e = "%" And r = 0) Then
          If alias <> "" Then fldName = alias
          If result <> "" Then fldValue = Evaluate(result)
          fldType = Switch(IsDate(fldValue), adDate, IsNumeric(fldValue), adDouble, True, adChar)
    
          If LayoutType = eLayoutTypeKey Then
            pASPSession(fldName) = fldValue
          Else
            pASPResponse.Write "<input " & tmpAttributes & " type='hidden' name='" & fldName & "' value='" & AttributeEncode(fldValue) & "'/>"
          End If
        End If

      Case eLayoutTypeEditBox, eLayoutTypePwdBox
        activeType = eLayoutTypeNone

        j = IIf(LayoutType = eLayoutTypeEditBox, 0, -1)
        If Extract(tmpStr, 2 + j) <> "" Then fldName = Extract(tmpStr, 2 + j): c = c - 1 'Field name
        If Extract(tmpStr, 3 + j, True) <> "" And (e = "*" Or (pContentLayout.FormButtons And eButtonSearchMask) > 0) Then fldValue = Evaluate(Extract(tmpStr, 3 + j, True)) 'Default value

'        tmpStr = IIf(LayoutType = eLayoutTypeEditBox, "text", "password")
        If LayoutType = eLayoutTypeEditBox Then
          tmpStr = FormatType(True, fldType, Evaluate(Extract(pContentLayout.Param(i), 1)))
        Else
          tmpStr = "password"
        End If
        formFields = formFields & ";" & fldName & ";"

        Select Case IIf(Extract(tmpStr, 2 + j) <> "", 0, 1) * fldType
        Case adChar, adWChar, adBSTR, adVarChar, adVarWChar
          pASPResponse.Write "<input " & tmpAttributes & " class='text' type='" & tmpStr & "' name='" & fldName & "' value='" & AttributeEncode(fldValue) & "'/>"
        Case Else
          If tmpStr = "password" Then
            fldValue = FormatField(fldValue, "", fldType)
          Else
            fldValue = FormatField(fldValue, Evaluate(Extract(pContentLayout.Param(i), 1)), fldType)
          End If
          pASPResponse.Write "<input " & tmpAttributes & " class='text' type='" & tmpStr & "' name='" & fldName & "' value='" & AttributeEncode(fldValue) & "'/>"
        End Select

      Case eLayoutTypeURISelectionBox
        If Extract(tmpStr, 1) <> "" Then fldName = Extract(tmpStr, 1): c = c - 1
        
        formFields = formFields & ";" & fldName & ";"
        pASPResponse.Write "<input " & tmpAttributes & " class='file' type='file' name='" & fldName & "'/>"
        pASPResponse.Write "<input type='hidden' name='~" & fldName & "' value='" & AttributeEncode(Extract(tmpStr, 2, True)) & "'/>"
        
      Case eLayoutTypeMemoBox
        If Extract(tmpStr, 1) <> "" Then fldName = Extract(tmpStr, 1): c = c - 1 'Field name
        If Extract(tmpStr, 2, True) <> "" And (e = "*" Or (pContentLayout.FormButtons And eButtonSearchMask) > 0) Then fldValue = Evaluate(Extract(tmpStr, 2, True))  'Default value
      
        formFields = formFields & ";" & fldName & ";"
        If pContentLayout.Special(i) = True Then
          pASPResponse.Write "<textarea " & tmpAttributes & " class='text' name='" & fldName & "'>" & fldValue & "</textarea>"
        Else
          pASPResponse.Write "<textarea " & tmpAttributes & " class='text' name='" & fldName & "'>" & AttributeEncode(fldValue) & "</textarea>"
        End If

      Case eLayoutTypeCheckBox
        If Extract(tmpStr, 1) <> "" Then fldName = Extract(tmpStr, 1): c = c - 1
        If Extract(tmpStr, 2) <> "" And (e = "*" Or (pContentLayout.FormButtons And eButtonSearchMask) > 0) Then fldValue = Evaluate(Extract(tmpStr, 2))
        
        formFields = formFields & ";" & fldName & ";"
        
        itm = Split(GetSelection(False, i), ";")
        If UBound(itm) > 0 Then
          If d = 0 Then
            'Bit wise multi-selection check boxes
            If Val(itm(0)) = 1 Then
              fldValue = Val(fldValue)
              tmpStr = " onclick='eSiteCK(this)'"
            Else
'              If fldValue = "" Then fldValue = " "
              tmpStr = " onclick='eSiteCKV(this)'"
            End If
            pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & fldValue & "'/>"
            fldName = " name='_" & fldName & "'"
          Else
            If Val(itm(0)) = 1 Then fldValue = Val(fldValue)
            tmpStr = ""
            fldName = ""
          End If
            
          'Number of checkboxes per row
          d = Val(Mid(itm(0), 3))
          If d <= 0 Then d = 5
          
          pASPResponse.Write "<table style='display:inline' class='eSiteMultiSelection'><tbody><tr>"
          bit = 1
          k = 1
          For j = 1 To UBound(itm) Step Val(itm(0))
            If Val(itm(0)) = 2 Then
              bit = itm(j)
              checked = (InStr(", " & Trim(fldValue) & ",", ", " & bit & ",") > 0)
            Else
              checked = (CLng(fldValue) And bit) <> 0
            End If
            
            pASPResponse.Write "<td class='eSiteSelection'><input " & tmpAttributes & tmpStr & " class='checkbox' type='checkbox'" & fldName & _
              " value='" & bit & IIf(checked, "' checked='checked'", "' ") & "/></td>"
            If itm(j + Val(itm(0)) - 1) <> "" Then pASPResponse.Write "<td class='eSiteSelectionText'>" & itm(j + Val(itm(0)) - 1) & "</td>"
            
            If k Mod d = 0 And k * Val(itm(0)) < UBound(itm) Then pASPResponse.Write "</tr><tr>"
            k = k + 1
            
            bit = 2 * bit
          Next
          pASPResponse.Write "</tr></tbody></table>"
        Else 'Check box
          If d = 0 Then
            pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & MyBool(fldValue) & "'/>"
            pASPResponse.Write "<input " & tmpAttributes & " class='checkbox' type='checkbox' name='_" & fldName & "' " & _
              IIf(MyBool(fldValue) = 1, "checked='checked' ", "") & " onclick='document.getElementsByName(this.name.slice(1))[0].value=this.checked?1:0'/>"
          Else
            pASPResponse.Write "<input " & tmpAttributes & " class='checkbox' type='checkbox' " & IIf(MyBool(fldValue) = 1, "checked='checked' ", "") & "/>"
          End If
        End If
        Erase itm
       
      Case eLayoutTypeMultiselection
        itm = Split(GetSelection(False, i), ";")
        If UBound(itm) > 0 Then
          formFields = formFields & ";" & fldName & ";"
          
          If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" And (e = "*" Or (pContentLayout.FormButtons And eButtonSearchMask) > 0) Then fldValue = Evaluate(Extract(tmpStr, 2))
              
          tmpStr = ""
          If d = 0 Then
            If Val(itm(0)) = 1 Then
              fldValue = Val(fldValue)
              tmpStr = " onchange='eSiteS(this)'"
              pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & fldValue & "'/>"
            Else
              fldValue = Trim(fldValue)
              pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & fldValue & "'/>"
              fldValue = ", " & fldValue & ","
              tmpStr = " onchange='eSiteSV(this)'"
            End If
            fldName = "*" & fldName
            pASPResponse.Write "<select " & tmpAttributes & tmpStr & " class='list' name='" & fldName & "' multiple='multiple' size='" & UBound(itm) / Val(itm(0)) & "'>"
          ElseIf Val(itm(0)) = 1 Then
            fldValue = Val(fldValue)
          Else
            fldValue = ", " & Trim(fldValue) & ","
          End If
          
          result = ""
          bit = 1
          For j = 1 To UBound(itm) Step Val(itm(0))
            If Val(itm(0)) = 1 Then
              checked = (fldValue And bit) > 0
              bit = bit * 2
            Else
              checked = InStr(fldValue, ", " & itm(j) & ",")
            End If
            
            If d = 0 And itm(0) = 3 And result <> itm(j + Val(itm(0)) - 2) Then
              If result <> "" Then pASPResponse.Write "</optgroup>"
              result = itm(j + Val(itm(0)) - 2)
              pASPResponse.Write "<optgroup label='" & result & "'>"
            End If
          
            If d Then
              If checked Then
                If result <> "" Then pASPResponse.Write ", "
                pASPResponse.Write itm(j + Val(itm(0)) - 1)
                result = "*"
              End If
            ElseIf Val(itm(0)) = 1 Then
                pASPResponse.Write "<option value='" & bit / 2 & IIf(checked, "' selected='selected'>", "'>") & itm(j + Val(itm(0)) - 1) & "</option>"
            Else
                pASPResponse.Write "<option value='" & AttributeEncode(itm(j)) & IIf(checked, "' selected='selected'>", "'>") & itm(j + Val(itm(0)) - 1) & "</option>"
            End If
          Next j
          
          If d = 0 Then pASPResponse.Write "</select>"
        End If
        Erase itm
        
      Case eLayoutTypeRadioButton
        itm = Split(GetSelection(False, i), ";")
        If UBound(itm) > 0 Then
          formFields = formFields & ";" & fldName & ";"
    
          If d = 0 Then fldName = "name='" & fldName & "' " Else fldName = ""
    
          If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" And (e = "*" Or (pContentLayout.FormButtons And eButtonSearchMask) > 0) Then fldValue = Evaluate(Extract(tmpStr, 2))
          
          'Number of radiobox per row
          d = Val(Mid(itm(0), 3))
          If d <= 0 Then d = 5
          
          pASPResponse.Write "<table style='display:inline' class='eSiteMultiSelection'><tbody><tr>"
          k = 1
          For j = 1 To UBound(itm) Step Val(itm(0))
            pASPResponse.Write "<td class='eSiteSelection'><input " & tmpAttributes & " class='radio' type='radio' value='" & AttributeEncode(itm(j)) & "' " & fldName & _
              IIf(fldValue = itm(j), "checked='checked' ", "") & "/></td>"
            If itm(j + Val(itm(0)) - 1) <> "" Then pASPResponse.Write "<td class='eSiteSelectionText'>" & itm(j + Val(itm(0)) - 1) & "</td>"
          
            If k Mod d = 0 And k * Val(itm(0)) < UBound(itm) Then pASPResponse.Write "</tr><tr>"
            k = k + 1
          Next j
          pASPResponse.Write "</tr></tbody></table>"
        End If
        Erase itm

      Case eLayoutTypeDropdown
        itm = Split(GetSelection(False, i), ";")
        If UBound(itm) > 0 Then
          If Extract(tmpStr, 1) <> "" Then fldName = Extract(tmpStr, 1): c = c - 1
          If Extract(tmpStr, 2) <> "" And (e = "*" Or (pContentLayout.FormButtons And eButtonSearchMask) > 0) Then fldValue = Evaluate(Extract(tmpStr, 2))
          
          formFields = formFields & ";" & fldName & ";"
          pASPResponse.Write "<select " & tmpAttributes & " class='list' name='" & fldName & "' >"
          If Not pContentLayout.Special(i) Then pASPResponse.Write "<option></option>"
  
          result = ""
          For j = 1 To UBound(itm) Step Val(itm(0))
            If itm(0) = 3 And result <> itm(j + Val(itm(0)) - 2) Then
              If result <> "" Then pASPResponse.Write "</optgroup>"
              result = itm(j + Val(itm(0)) - 2)
              pASPResponse.Write "<optgroup label='" & result & "'>"
            End If
          
            pASPResponse.Write "<option value='" & AttributeEncode(itm(j)) & IIf(fldValue = itm(j), "' selected='selected'>", "'>") & itm(j + Val(itm(0)) - 1) & "</option>"
          Next j
      
          pASPResponse.Write "</select>"
        End If
        Erase itm
  
        activeType = eLayoutTypeNone

      Case eLayoutTypeButton
        Dim action As Variant, key As Variant

        If RequestQueryString("*e" & refid) = e And Left(arg, 4) = "*aQS" Then
          j = InStr(arg, cSEPARATOR)
          If j > 0 Then pASPResponse.Write "<input type='hidden' name='" & Left(arg, j - 1) & "' value='" & AttributeEncode(Mid(arg, j + 1)) & "'/>"
        End If
      
        arg = ""
        action = Split(tmpStr, ";")
        action(eActionLabel) = Evaluate((action(eActionLabel)))
        
        'Tab index order
        button = button + 1
  
        Dim buttonName As String
        If action(eActionObject) = "esite" Then
          buttonName = action(eActionRoutine)
        Else
          buttonName = "btn"
        End If
        buttonName = buttonName & "-" & button
        
        Select Case action(eActionRoutine)
        Case eButtonReset
          buttons = buttons & "<input class='button' type='reset' value='" & AttributeEncode(action(eActionLabel)) & "'/>"
        Case Else
          If e = "*" Eqv Val(action(eActionRoutine)) = eButtonInsert Then
            If buttons = "" Then buttons = "<input type='hidden' name='*aDef' value=' " & buttonName & " '/>"

            result = Evaluate((action(eActionImage)))
            If result = "" Then
              buttons = buttons & "<input " & tmpAttributes & " class='button' type='submit' name='*a" & buttonName & "' value=' " & AttributeEncode(action(eActionLabel)) & " '/> "
            Else
              buttons = buttons & "<input " & tmpAttributes & " class='button image' type='image' name='*a; " & buttonName & " ;' src='" & result & _
               "' alt='" & AttributeEncode(action(eActionLabel)) & "'/> "
            End If

            buttons = buttons & "<input type='hidden' name=' " & buttonName & " ' value='" & Crypt(tmpStr) & "'/>"
          
            executebtn = buttons
          End If
          
        End Select
        arg = "*aQS" & buttonName
        Erase action
        c = c - 1
      End Select
      
advance:
      i = i + 1
      c = c + 1
    
      If Abs(activeType) = eLayoutTypeObject And _
          (pContentLayout.LayoutType(i) <> eLayoutTypeSkip And _
          pContentLayout.LayoutType(i) <> eLayoutTypeBackup And _
          pContentLayout.LayoutType(i) <> eLayoutTypeParameter) Then
        If r = 0 And (pContentLayout.FormButtons And eButtonSearchMask) <> 0 Then
          ' Skip
        ElseIf activeType > 0 Then
          RenderContent o, arg
        Else
          subcontents.Add o & ";" & arg
        End If
        activeType = eLayoutTypeNone
      End If
    Wend

    If (RequestQueryString("*e" & refid) = e Or (e = "%" And r = 0)) And Left(arg, 4) = "*aQS" Then
      j = InStr(arg, cSEPARATOR)
      If j > 0 Then pASPResponse.Write "<input type='hidden' name='" & Left(arg, j - 1) & "' value='" & AttributeEncode(Mid(arg, j + 1)) & "'/>"
    End If
      
    arg = ""
    If MyBool(pContentLayout.Settings(eSetGrid)) = 1 Then
      'Do nothing
    ElseIf r = 0 And (pContentLayout.FormButtons And eButtonSearchMask) <> 0 Then
      pASPResponse.Write IIf(closeTag <> "", closeTag & "</tr>", "") & "<tr " & tmpRowAttributes & "><td colspan='" & cols & "'>" & buttons: closeTag = "</td>"
    ElseIf buttons <> "" And (pContentLayout.FormButtons And eButtonEditMask) <> 0 And RequestQueryString("*e" & refid) = e Then
      pASPResponse.Write IIf(closeTag <> "", closeTag & "</tr>", "") & "<tr " & tmpRowAttributes & "><td></td><td colspan='" & cols & "'>" & buttons: closeTag = "</td>"
    End If

'    If rs.filter <> 0 Then rs.filter = 0
    
    If rs.EOF Then Exit Do

    If Not (r = 0 And (e = "*" Or e = "%")) Then rs.MoveNext
    
    r = r + 1
      
    col = col + 1
  
    'Insert subcontents
    While subcontents.count > 0
      pASPResponse.Write closeTag & "</tr><tr><td colspan='" & cols & "'>"
      RenderContent Val(subcontents.Item(1)), Mid(subcontents.Item(1), InStr(subcontents.Item(1), ";") + 1)
      pASPResponse.Write "</td>"
      subcontents.Remove (1)
      closeTag = ""
    Wend
  Loop

  If Val(pContentLayout.Settings(eSetCols)) - col > 0 Then
    closeTag = closeTag & "<td colspan='" & Val(pContentLayout.Settings(eSetCols)) - col & "'></td>"
  End If

  pASPResponse.Write closeTag & "</tr></tbody>"
  
  If Not (pContentLayout.FormButtons = 0 Or pContentLayout.FormButtons = eButtonNone) Then
    If MyBool(pContentLayout.Settings(eSetGrid)) = 1 And r > 0 Then
      pASPResponse.Write "<tfoot><tr><td colspan='" & cols - 1 & "'>" & executebtn & "</td></tr></tfoot>"
    End If
    pASPResponse.Write "</table></form>"
  Else
    pASPResponse.Write "</table>"
  End If

  If rs.EOF = True And rs.BOF = True And pContentLayout.Settings(eSetNoData) <> "" Then
    If pContentLayout.Settings(eSetNoData) <> "" Then EmbedContent "eSiteNoData", pContentLayout.Settings(eSetNoData), False
  End If

  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  
  ScrollLinks refid, rs, (pContentLayout.MaxRows), top, scrollTo
  
  pASPResponse.Write "</div></div></article>"
End Sub

'Render record as number or bulleted list
Private Sub List(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String, Optional scrollTo As Long = 1)
  Dim r As Integer

  ParseLayoutString LayoutString
  If pContentLayout.Elements = 2 Then ParseLayoutString LayoutString & String(rs.Fields.count, "f")
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence

  If rs.EOF Then
    If pContentLayout.Settings(eSetNoData) <> "" Then EmbedContent "eSiteNoData " & SetCSSClass("eSiteList", cssClass), pContentLayout.Settings(eSetNoData)
    Exit Sub
  End If

  'Move to the appropriate record in the record set
  scrollTo = IIf(scrollTo < 1, 1, scrollTo)
  If scrollTo > 1 Then rs.Move (scrollTo - 1) * pContentLayout.MaxRows
  If rs.EOF Then rs.MoveFirst: scrollTo = 1

  pASPResponse.Write "<article" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteList", cssClass) & "'>"
  
  SetupContent refid
  
  pASPResponse.Write IIf(pContentLayout.Settings(eSetRowNumber) <> True, "<ul>", "<ol start='" & (scrollTo - 1) * pContentLayout.MaxRows + 1 & "'>")

  'Render list records
  r = 0
  While Not rs.EOF And r < pContentLayout.MaxRows
    pASPResponse.Write "<li " & Evaluate(pContentLayout.RowAttributes(0)) & ">"
    pASPResponse.Write RenderRecord(refid, rs, eRenderAsList, r)
    pASPResponse.Write "</li>"
    rs.MoveNext
    r = r + 1
  Wend

  pASPResponse.Write IIf(pContentLayout.Settings(eSetRowNumber) <> True, "</ul>", "</ol>")
  
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  
  ScrollLinks refid, rs, (pContentLayout.MaxRows), MyBool(scrollTo = 1), scrollTo
  
  pASPResponse.Write "</div></div></article>"
End Sub

Private Sub Graph(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String)
  Dim svg As String
  
  If pCurrentContent <> 0 And Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence
  
  ParseLayoutString LayoutString
  
  If rs.EOF Then
    If pContentLayout.Settings(eSetNoData) <> "" Then EmbedContent "eSiteNoData " & SetCSSClass("eSiteList", cssClass), pContentLayout.Settings(eSetNoData)
    Exit Sub
  End If

  pASPResponse.Write "<article" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteList", cssClass) & "'>"
  
  SetupContent refid
  
  ' Render in SVG
  Select Case pContentLayout.Settings(eSetMode)
    Case 1 ' pie
      pASPResponse.Write "pie"
    Case 2 ' histogram
      pASPResponse.Write "histogram"
    Case 3 ' line
      pASPResponse.Write "line"
  End Select
  
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  
  pASPResponse.Write "</div></div></article>"
End Sub

Private Function Form(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String, Parameters As String, Optional dummy As Boolean = False, Optional col As Integer = 1) As String
  Dim d As Integer, i As Integer, j As Integer, k As Integer, c As Integer, itm As Variant, button As Integer, action As Variant, bit As Long, fldCounter As Integer, o As Integer
  Dim activeType As LayoutTypeEnum, strAnchor As String, tmpAttributes As String, tmpRowAttributes As String
  Dim formFields As String, fldValue As Variant, fldName As String, fldType As ADODB.DataTypeEnum, alias As String
  Dim arg As String, tmpStr As String, label As String
  Dim tmpRS As ADODB.Recordset
  Dim result As String
  Dim buttons As String, LayoutType As LayoutTypeEnum
  Dim checked As Boolean, keyIsNull As Variant

  If pCurrentContent <> 0 And Not IsVisible(-1, pCurrentContent) Then Exit Function
  pLastVisibleSequence = pCurrentSequence
  
  If MyBool(pContentLayout.Settings(eSetDisabled)) = 1 Then pContentLayout.FormButtons = 0
  
  If rs.State = adStateOpen Then
    'Set default layout string
    If pContentLayout.Elements = 2 Then
      For c = 1 To rs.Fields.count
        LayoutString = LayoutString & "l\tf\n"
      Next c
    End If

    If rs.EOF And pContentLayout.FormButtons = 0 Then
      If pContentLayout.Settings(eSetNoData) <> "" Then EmbedContent "eSiteNoData " & SetCSSClass("eSiteForm", cssClass), pContentLayout.Settings(eSetNoData)
      Exit Function
    End If

    If LayoutString <> "*" Then
      ParseLayoutString LayoutString
      If Val(pContentLayout.Settings(eSetCols)) > 0 Then
        Forms refid, cssClass, rs, "*", Parameters, CInt(pContentLayout.Settings(eSetCols)), CInt(Val(RequestQueryString("*s" & refid)))
        Exit Function
      End If
    End If
  End If

  If MyBool(pContentLayout.Settings(eSetDisabled)) = 1 Then pContentLayout.FormButtons = 0
  
  If LayoutString <> "*" Then
    pASPResponse.Write "<article" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
    pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteForm", cssClass) & "'>"
    SetupContent refid
  End If
    
  If pContentLayout.FormButtons <> 0 Then
    tmpStr = pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*r", "", RequestQueryString)
    
    pASPResponse.Write "<form " & pContentLayout.Settings(eSetForm) & " " & IIf(MyBool(pContentLayout.Settings(eSetRefresh)), " class='eSiteRefreshable' ", "") & _
      "id='CF" & pContentLayout.Settings(eSetId) & IIf(LayoutString = "*", "_" & col, "") & "' method='post' action=""" & tmpStr & """"
    If pContentLayout.Upload Then
      pASPResponse.Write " enctype='multipart/form-data'>"
    Else
      pASPResponse.Write " enctype='multipart/form-data;accept-charset=UTF-8'>"
      If MyBool(pContentLayout.Settings(eSetRefresh)) Then
        pASPResponse.Write "<input type='hidden' name='*aAJAX' value='1'/>"
      End If
    End If
    pASPResponse.Write "<input type='hidden' name='*i' value='" & refid & "'/>" & _
      "<input type='hidden' name='*pp' value='" & pProcessPage & "'/>" & _
      "<input type='hidden' name='eSiteKeyValue' value='" & pContentLayout.Settings(eSetKey) & "'/>"
  End If
  
  If pContentLayout.Settings(eSetImage) <> "" Then
    pASPResponse.Write "<div style='position:relative;'><table><tbody>"
  Else
    pASPResponse.Write "<div><table><tbody>"
  End If

  'Record with key field set to null, allows use of record data for new insert
  keyIsNull = Null
  If rs.State = adStateOpen Then
    If Not rs.EOF And pContentLayout.Settings(eSetKey) <> "" Then
      On Error Resume Next
      keyIsNull = IsNull(rs.Fields(pContentLayout.Settings(eSetKey)).value)
      
'      If Err.Number <> 0 Then
'        On Error GoTo 0
'        Err.Raise eObjectError + eErrTableKey, "eSite.WebPage", LoadErrString(eErrTableKey) & ": " & LayoutString
'      End If
      
      On Error GoTo 0
    End If
  End If
  
  'Render form
  c = 0: i = 0
  While i < pContentLayout.Elements
    fldName = "Fld" & refid & "_" & c
    fldType = -1
    fldValue = ""
    
    If pContentLayout.Settings(eSetTranspose) = "true" Then
      If rs.State = adStateOpen And rs.Fields.count > col Then
        On Error Resume Next
        rs.MoveFirst
        rs.Move c ', adBookmarkFirst
        If Not rs.EOF Then
          fldName = rs(0).value
          fldValue = rs(col).value & ""
          fldType = rs(col).Type
        End If
        On Error GoTo 0
      End If
    ElseIf Not dummy And c < rs.Fields.count Then
      fldName = rs(c).Name
      fldType = rs(c).Type
      
      If rs.State = adStateOpen Then
        If Not rs.EOF Then
          Select Case fldType
          Case adDate, adDBDate, adDBTime, adDBTimeStamp
            If Not IsNull(rs(c).value) Then fldValue = rs(c).value Else fldValue = ""
          Case Else
            fldValue = rs(c).value & ""
          End Select
        End If
      End If
    End If
    
    If (pContentLayout.FormButtons And eButtonSearchMask) > 0 Then
      fldValue = RequestQueryString(fldName)
    End If
    
    If i = pContentLayout.Elements Then i = pContentLayout.Elements - 1

    tmpRowAttributes = Evaluate(pContentLayout.RowAttributes(i)) 'Determine <tr> attributes
    tmpAttributes = Evaluate(pContentLayout.Attributes(i)) 'Determine tag attributes
    
    tmpStr = pContentLayout.Param(i)

    LayoutType = pContentLayout.LayoutType(i)
    
    If (LayoutType And eLayoutTypeLabelledFormFields) = eLayoutTypeLabelledFormFields Then
      j = IIf(LayoutType = eLayoutTypeEditBox, 0, -1)
      If Extract(tmpStr, 2 + j) <> "" Then fldName = Extract(tmpStr, 2 + j): If c >= 0 Then c = c - 1 'Field name
      If MyBool(pContentLayout.Settings(eSetReload)) = 1 Then fldValue = eSiteForm(fldName, (fldValue), refid) & ""
    End If
    
    If MyBool(pContentLayout.Settings(eSetDisabled)) = 1 Then
      Select Case LayoutType
      Case eLayoutTypeEditBox, eLayoutTypeMemoBox: LayoutType = eLayoutTypeField
      Case eLayoutTypeURISelectionBox: LayoutType = eLayoutTypeNone
      Case eLayoutTypePwdBox: LayoutType = eLayoutTypeField: fldValue = "*****"
      Case eLayoutTypeCheckBox: tmpAttributes = tmpAttributes & " disabled='disabled'"
      Case eLayoutTypeMultiselection: tmpAttributes = tmpAttributes & " disabled='disabled'"
      Case eLayoutTypeRadioButton: tmpAttributes = tmpAttributes & " disabled='disabled'"
      Case eLayoutTypeDropdown: LayoutType = eLayoutTypeSelectNth
      End Select
    End If
    d = (InStr(tmpAttributes, "disabled") > 0)

    'Image form
    If (LayoutType And eLayoutTypeLabelledFormFields) = eLayoutTypeLabelledFormFields Then
'      j = IIf(LayoutType = eLayoutTypeEditBox, 0, -1)
'      If Extract(tmpStr, 2 + j) <> "" Then fldName = Extract(tmpStr, 2 + j): If c >= 0 Then c = c - 1 'Field name
'      If MyBool(pContentLayout.Settings(eSetReload)) = 1 Then fldValue = eSiteForm(fldName, (fldValue), refid) & ""
      If LayoutType <> eLayoutTypeURISelectionBox Then
        If fldValue = "" And Extract(tmpStr, 3 + j) <> "" Then 'NOTE: The value should be null but fldValue is a string!
          fldValue = Evaluate(Extract(tmpStr, 3 + j, (LayoutType = eLayoutTypeEditBox Or LayoutType = eLayoutTypePwdBox Or LayoutType = eLayoutTypeMemoBox) <> 0), , (fldValue)) 'Default value
        End If
      End If
    
      If pContentLayout.Settings(eSetImage) <> "" Then
        Set tmpRS = Connect.Execute("SELECT fCoords FROM eSiteImageMaps WHERE fImage='" & pContentLayout.Settings(eSetImage) & "' AND fKeyValue='" & fldName & "'")
        If Not tmpRS.EOF Then
          itm = Split(tmpRS.Fields(0).value, ",")
          tmpAttributes = tmpAttributes & " style='position:absolute; left:" & itm(0) & "px; top:" & itm(1) & "px; width:" & Abs(Val(itm(2)) - Val(itm(0))) & "px; height:" & Abs(Val(itm(1)) - Val(itm(3))) & "px;'"
          Erase itm
        End If
        tmpRS.Close
        Set tmpRS = Nothing
      End If
    End If

    Select Case LayoutType
    Case eLayoutTypeNewLine
      j = InStr(tmpStr, Chr(0))
      Do While j > 0
        If rs.State = adStateOpen Then fldValue = "class='" & rs.Fields(Asc(Mid(tmpStr, j + 1, 3))).value & "'" Else fldValue = ""
        tmpStr = Left(tmpStr, j - 1) & fldValue & Mid(tmpStr, j + 4)
        j = InStr(tmpStr, Chr(0))
      Loop
      pASPResponse.Write IIf(i = 0, "", "</td></tr>") & "<tr " & tmpRowAttributes & "><td " & tmpAttributes & ">" ' tmpStr
      c = c - 1
      
      If i = 0 And pContentLayout.Settings(eSetImage) <> "" Then
        pASPResponse.Write "<img src='" & pContentLayout.Settings(eSetImage) & "' alt=''/>"
      End If

    Case eLayoutTypeCR
      pASPResponse.Write tmpStr
      c = c - 1
    
    Case eLayoutTypeHTab
      pASPResponse.Write "</td><td " & tmpAttributes & ">" 'tmpStr
      c = c - 1

    Case eLayoutTypeText
      If pContentLayout.Special(i) Then tmpStr = AttributeEncode(tmpStr)
      
      If activeType = eLayoutTypeAnchor Then
        pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
        activeType = eLayoutTypeNone
      Else
        pASPResponse.Write tmpStr
      End If
      c = c - 1
      
    Case eLayoutTypeJavascript
      If LayoutString <> "*" Then ' Not applicable, recursive rendering
        tmpStr = ExpParse(tmpStr, Parameters)
        If tmpStr <> "" Or tmpAttributes <> "" Then pASPResponse.Write "<script " & tmpAttributes & " type='text/javascript'>" & tmpStr & "</script>"
      End If
      c = c - 1

    Case eLayoutTypeLabel
      If tmpStr <> "('')" Then
        If (pContentLayout.LayoutType(i + 1) And eLayoutTypeLabelledFormFields) = eLayoutTypeLabelledFormFields Then
          label = "<label " & tmpAttributes & " for='F" & refid & "_" & fldCounter & "'>" & IIf(tmpStr = "", fldName, tmpStr) & "</label>"
        Else
          label = ""
          pASPResponse.Write "<label " & tmpAttributes & " for='F" & refid & "_" & fldCounter & "'>" & IIf(tmpStr = "", fldName, tmpStr) & "</label> "
        End If
      End If
      c = c - 1

    Case eLayoutTypeField
      pASPResponse.Write IIf(label = "", "", label & " ")
      label = ""
    
      If pContentLayout.LayoutType(i) = eLayoutTypePwdBox Then
        tmpStr = "*****"
      Else
'        tmpStr = FormatField(fldValue, Evaluate(Extract(pContentLayout.param(i), 1)), fldType)
        tmpStr = FormatField(fldValue, Evaluate(FormatType(False, fldType, Extract(pContentLayout.Param(i), 1))), fldType)
      End If
      
      If pContentLayout.Special(i) Then
        tmpStr = Replace(AttributeEncode(tmpStr), vbCrLf, "<br/>")
      End If
      
      If activeType = eLayoutTypeAnchor Then
        pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
        activeType = eLayoutTypeNone
      Else
        pASPResponse.Write tmpStr
      End If
      pASPResponse.Write IIf(pContentLayout.LayoutType(i + 1) = eLayoutTypeText, "", " ")

    Case eLayoutTypeValue
      alias = Extract(tmpStr, 2)
      result = Evaluate(Extract(tmpStr, 3, True))
      tmpStr = Evaluate(Extract(tmpStr, 1))
      
      If tmpStr <> "hidden" Then
        If pContentLayout.Special(i) Then
          tmpStr = Replace(AttributeEncode(FormatField(result, tmpStr, fldType)), vbCrLf, "<br/>")
        Else
          tmpStr = FormatField(result, tmpStr, fldType)
        End If
        
        If activeType = eLayoutTypeAnchor Then
          pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
        Else
          pASPResponse.Write tmpStr
        End If
      End If
      activeType = eLayoutTypeNone
      
      'If name was specified save in session variable
      If alias <> "" Then
        If Left(alias, 2) = "@@" Then alias = Mid(alias, 3)
        pASPSession(alias) = result
      End If
      c = c - 1
    
    Case eLayoutTypeObject
      If Left(arg, 4) = "*aQS" Then
        j = InStr(arg, cSEPARATOR)
        If j > 0 Then pASPResponse.Write "<input type='hidden' name='" & Left(arg, j - 1) & "' value='" & AttributeEncode(Mid(arg, j + 1)) & "'/>"
      End If
          
      itm = Evaluate(pContentLayout.Param(i))
      If IsNumeric(itm) And Not IsEmpty(itm) Then
        o = itm
        c = c - 1
      Else
        o = Val(fldValue)
      End If
      arg = pASPRequest.QueryString
      pCurrentContentAttributes = pContentLayout.Attributes(i)
      activeType = eLayoutTypeObject
    
    Case eLayoutTypeXAxis, eLayoutTypeYAxis
      If Extract(tmpStr, 2, True) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2, True)): c = c - 1
      j = Abs(Val(fldValue))
      
      If j > 0 Then
        If LayoutType = eLayoutTypeXAxis Then
'          tmpAttributes = "width='" & j & "px' " & tmpAttributes & " height='8px'"
          tmpAttributes = "style='width:" & j & "px;height:8px' " & tmpAttributes
        Else
'          tmpAttributes = "height='" & j & "px' " & tmpAttributes & " width='8px'"
          tmpAttributes = "style='height:" & j & "px;width:8px' " & tmpAttributes
        End If
        
        pASPResponse.Write IIf(label = "", "", label & " "): label = ""
        
        tmpStr = Extract(tmpStr, 1)
        If tmpStr = "" Then tmpStr = "images/esite/blue.gif"
        
        If activeType = eLayoutTypeAnchor Then
          pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """><img " & tmpAttributes & " src='" & tmpStr & "'/></a>")
          activeType = eLayoutTypeNone
        Else
          pASPResponse.Write "<img " & tmpAttributes & " src='" & tmpStr & "'/>"
        End If
      End If

    Case eLayoutTypeSelectNth
      pASPResponse.Write IIf(label = "", "", label & " ")
      label = ""
      
      If pContentLayout.Special(i) Then tmpStr = AttributeEncode(GetSelection(True, i, (fldValue))) Else tmpStr = GetSelection(True, i, (fldValue))
      If activeType = eLayoutTypeAnchor Then
        pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
        activeType = eLayoutTypeNone
      Else
        pASPResponse.Write tmpStr
      End If
      pASPResponse.Write IIf(pContentLayout.LayoutType(i + 1) = eLayoutTypeText, "", " ")
    
    Case eLayoutTypeImage
      result = Evaluate(GetSelection(True, i, (fldValue)))
      
      If pContentLayout.Special(i) Then
        If fldValue <> "" And FileExists((fldValue)) Then result = fldValue
      End If
      
      If result <> "" And FileExists((result)) Then
        If activeType = eLayoutTypeAnchor Then
          pASPResponse.Write RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """><img " & tmpAttributes & " src='" & result & "'/></a>")
        Else
          pASPResponse.Write "<img " & tmpAttributes & " src='" & result & "'/>"
        End If
      End If
      activeType = eLayoutTypeNone
      If Not pContentLayout.Special(i) And tmpStr <> "" And InStr(3, tmpStr, ";") = 0 Then c = c - 1

    Case eLayoutTypeAnchor
      If Left(arg, 4) = "*aQS" Then
        j = InStr(arg, cSEPARATOR)
        If j > 0 Then pASPResponse.Write "<input type='hidden' name='" & Left(arg, j - 1) & "' value='" & AttributeEncode(Mid(arg, j + 1)) & "'/>"
      End If

      arg = ""
      
      If tmpStr = "" And IsNumeric(fldValue) Then tmpStr = "*p"
      
      If tmpStr = "" Then
        strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & fldValue
      Else
        If tmpStr = "*p" And IsNumeric(fldValue & "") Then
          Set tmpRS = peSiteConnections("esite").Execute("SELECT fTemplate FROM eSitePages WHERE fId=" & fldValue)
          If Not tmpRS.EOF Then
            strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & tmpRS.Fields(0).value
          Else
            strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""default.asp"
          End If
          Set tmpRS = Nothing
          arg = "*p=" & fldValue
          c = c + 1
        Else
          strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & Evaluate(tmpStr, , , True)
        End If
        c = c - 1
      End If
      activeType = eLayoutTypeAnchor

    Case eLayoutTypeHidden, eLayoutTypeKey
      alias = Extract(tmpStr, 1)
      result = Extract(tmpStr, 2, True)

      'If the name and value of the field are set than do not skip field
      If alias <> "" And result <> "" Then c = c - 1

      If alias <> "" Then fldName = alias
      If result <> "" Then fldValue = Evaluate(result)

      If MyBool(pContentLayout.Settings(eSetReload)) = 1 Then fldValue = eSiteForm(fldName, (fldValue), refid) & ""
      
      If LayoutType = eLayoutTypeKey Then
        pASPSession(fldName) = fldValue
      Else
        pASPResponse.Write "<input " & tmpAttributes & " type='hidden' name='" & fldName & "' value='" & AttributeEncode(fldValue) & "'/>"
      End If

    Case eLayoutTypeEditBox, eLayoutTypePwdBox
      activeType = eLayoutTypeNone
      
      formFields = formFields & ";" & fldName & ";"
      If j = 0 Then
        If Extract(tmpStr, 2) <> "" And Extract(tmpStr, 3) <> "" Then fldValue = Evaluate(Extract(tmpStr, 3, True))
      Else
        If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2))
      End If
      
'      tmpStr = IIf(j = 0, "text", "password")
      If j = 0 Then
        tmpStr = FormatType(True, fldType, Evaluate(Extract(pContentLayout.Param(i), 1)))
      Else
        tmpStr = "password"
      End If

      pASPResponse.Write IIf(label = "", "", label & " ")
      Select Case IIf((pContentLayout.FormButtons And eButtonFilter) <> 0 Or Extract(tmpStr, 2 + j) <> "", 0, 1) * fldType
      Case adChar, adWChar, adBSTR, adVarChar, adVarWChar
        If c >= 0 And pContentLayout.Settings(eSetTranspose) <> "true" Then
          pASPResponse.Write "<input " & tmpAttributes & " class='text' type='" & tmpStr & "' name='" & fldName & "' id='F" & refid & "_" & fldCounter & "' value='" & AttributeEncode(fldValue) & "'/>"
        Else
          pASPResponse.Write "<input " & tmpAttributes & " class='text' type='" & tmpStr & "' name='" & fldName & "' id='F" & refid & "_" & fldCounter & "' value='" & AttributeEncode(fldValue) & "'/>"
        End If
      Case Else
        If tmpStr = "password" Then
          fldValue = FormatField(fldValue, "", fldType)
        Else
          fldValue = FormatField(fldValue, Evaluate(Extract(pContentLayout.Param(i), 1)), fldType)
        End If
        pASPResponse.Write "<input " & tmpAttributes & " class='text' type='" & tmpStr & "' name='" & fldName & "' id='F" & refid & "_" & fldCounter & "' value='" & AttributeEncode(fldValue) & "'/>"
      End Select
      label = ""

    Case eLayoutTypeURISelectionBox
      formFields = formFields & ";" & fldName & ";"
      pASPResponse.Write IIf(label = "", "", label & " ") & "<input " & tmpAttributes & " class='file' type='file' name='" & fldName & "' id='F" & refid & "_" & fldCounter & "'/>"
      pASPResponse.Write "<input type='hidden' name='~" & fldName & "' value='" & AttributeEncode(Extract(tmpStr, 2, True)) & "'/>"
      
      label = ""

    Case eLayoutTypeMemoBox
      formFields = formFields & ";" & fldName & ";"
      
      If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2))
      
      pASPResponse.Write IIf(label = "", "", label & " "): label = ""
      If fldName <> "" Then
        If pContentLayout.Special(i) = True Then
          pASPResponse.Write "<textarea " & tmpAttributes & " class='text' name='" & fldName & "'>" & fldValue & "</textarea>"
        Else
          pASPResponse.Write "<textarea " & tmpAttributes & " class='text' name='" & fldName & "'>" & AttributeEncode(fldValue) & "</textarea>"
        End If
      End If

    Case eLayoutTypeCheckBox
      formFields = formFields & ";" & fldName & ";"
      
      If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2))
      
      itm = Split(GetSelection(False, i), ";")
      If UBound(itm) > 0 Then
        If d = 0 Then
          'Bit wise multi-selection check boxes
          If Val(itm(0)) = 1 Then
            fldValue = Val(fldValue)
            tmpStr = " onclick='eSiteCK(this)'"
          Else
'            If fldValue = "" Then fldValue = " "
            tmpStr = " onclick='eSiteCKV(this)'"
          End If
          pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & fldValue & "'/>"
          fldName = "_" & fldName
        Else
          If Val(itm(0)) = 1 Then fldValue = Val(fldValue)
          tmpStr = ""
          fldName = ""
        End If
        
        'Number of checkboxes per row
        d = Val(Mid(itm(0), 3))
        If d <= 0 Then d = 5
        
        pASPResponse.Write IIf(label = "", "", label & " ")
        
        pASPResponse.Write "<table style='display:inline' class='eSiteMultiSelection'><tbody><tr>"
        bit = 1
        k = 1
        For j = 1 To UBound(itm) Step Val(itm(0))
          If Val(itm(0)) = 2 Then
            bit = itm(j)
            checked = (InStr(", " & Trim(fldValue) & ",", ", " & bit & ",") > 0)
          Else
            checked = (CLng(fldValue) And bit) <> 0
          End If
          
          pASPResponse.Write "<td class='eSiteSelection'><input " & tmpAttributes & tmpStr & " class='checkbox' type='checkbox' name='" & fldName & _
            "' value='" & bit & IIf(checked, "' checked='checked'", "' ") & _
            " id='F" & refid & "_" & fldCounter & "'/></td>"
          If itm(j + Val(itm(0)) - 1) <> "" Then pASPResponse.Write "<td class='eSiteSelectionText'>" & itm(j + Val(itm(0)) - 1) & "</td>"
          
          If k Mod d = 0 And k * Val(itm(0)) < UBound(itm) Then pASPResponse.Write "</tr><tr>"
          
          fldCounter = fldCounter + 1
          bit = 2 * bit
          
          k = k + 1
        Next
        pASPResponse.Write "</tr></tbody></table>"
        
      Else 'Check box
        If d = 0 Then
          pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & MyBool(fldValue) & "'/>"
          pASPResponse.Write "<input " & tmpAttributes & " class='checkbox' type='checkbox' name='_" & fldName & "' " & _
            IIf(MyBool(fldValue) = 1, "checked='checked' ", "") & "id='F" & refid & "_" & fldCounter & "' onclick='document.getElementsByName(this.name.slice(1))[0].value=this.checked?1:0'/>" & _
            label
        Else
          pASPResponse.Write "<input " & tmpAttributes & " class='checkbox' type='checkbox' " & IIf(MyBool(fldValue) = 1, "checked='checked' ", "") & "/>" & label
        End If
      End If
      Erase itm
      label = ""

    Case eLayoutTypeMultiselection
      itm = Split(GetSelection(False, i), ";")
      If UBound(itm) > 0 Then
        formFields = formFields & ";" & fldName & ";"
        
        If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2))
        If Val(itm(0)) = 1 Then
          fldValue = Val(fldValue)
          tmpStr = " onchange='eSiteS(this)'"
          pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & fldValue & "'/>"
        Else
          fldValue = Trim(fldValue)
          pASPResponse.Write "<input type='hidden' name='" & fldName & "' value='" & fldValue & "'/>"
          fldValue = ", " & fldValue & ","
          tmpStr = " onchange='eSiteSV(this)'"
        End If
        fldName = "*" & fldName
        
        pASPResponse.Write IIf(label = "", "", label & " ")
        If d = 0 Then
          pASPResponse.Write "<select " & tmpAttributes & tmpStr & " class='list' name='" & fldName & "' id='F" & refid & "_" & fldCounter & "' multiple='multiple' size='" & UBound(itm) / Val(itm(0)) & "'>"
        End If
        
        result = ""
        bit = 1
        For j = 1 To UBound(itm) Step Val(itm(0))
          If Val(itm(0)) = 1 Then
            checked = (fldValue And bit) > 0
            bit = bit * 2
          Else
            checked = InStr(fldValue, ", " & itm(j) & ",")
          End If
          
          If d = 0 And itm(0) = 3 And result <> itm(j + Val(itm(0)) - 2) Then
            If result <> "" Then pASPResponse.Write "</optgroup>"
            result = itm(j + Val(itm(0)) - 2)
            pASPResponse.Write "<optgroup label='" & result & "'>"
          End If
        
          If d Then
            If checked Then
              If result <> "" Then pASPResponse.Write ", "
              pASPResponse.Write itm(j + Val(itm(0)) - 1)
              result = "*"
            End If
          ElseIf Val(itm(0)) = 1 Then
            pASPResponse.Write "<option value='" & bit / 2 & IIf(checked, "' selected='selected'>", "'>") & itm(j + Val(itm(0)) - 1) & "</option>"
          Else
            pASPResponse.Write "<option value='" & AttributeEncode(itm(j)) & IIf(checked, "' selected='selected'>", "'>") & itm(j + Val(itm(0)) - 1) & "</option>"
          End If
        Next j
        
        If d = 0 Then pASPResponse.Write "</select>"
      End If
      Erase itm
      
      label = ""

    Case eLayoutTypeRadioButton
      itm = Split(GetSelection(False, i), ";")
      If UBound(itm) > 0 Then
        formFields = formFields & ";" & fldName & ";"
        pASPResponse.Write IIf(label = "", "", label & " ")
  
        If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2))
        
        'Number of radiobox per row
        d = Val(Mid(itm(0), 3))
        If d <= 0 Then d = 5
        
        pASPResponse.Write "<table style='display:inline' class='eSiteMultiSelection'><tbody><tr>"
        k = 1
        For j = 1 To UBound(itm) Step Val(itm(0))
          pASPResponse.Write "<td class='eSiteSelection'><input " & tmpAttributes & " class='radio' type='radio' value='" & AttributeEncode(itm(j)) & "' name='" & fldName & "' " & _
            IIf(fldValue = itm(j), "checked='checked' ", "") & "id='R" & fldCounter & "_" & j & "'/></td>"
          If itm(j + Val(itm(0)) - 1) <> "" Then pASPResponse.Write "<td class='eSiteSelectionText'>" & itm(j + Val(itm(0)) - 1) & "</td>"
        
          If k Mod d = 0 And k * Val(itm(0)) < UBound(itm) Then pASPResponse.Write "</tr><tr>"
          k = k + 1
        Next j
        pASPResponse.Write "</tr></tbody></table>"
      End If
      Erase itm

      label = ""

    Case eLayoutTypeDropdown
      itm = Split(GetSelection(False, i), ";")
      If UBound(itm) > 0 Then
        formFields = formFields & ";" & fldName & ";"
        pASPResponse.Write IIf(label = "", "", label & " ")
  
        If Extract(tmpStr, 1) <> "" And Extract(tmpStr, 2) <> "" Then fldValue = Evaluate(Extract(tmpStr, 2))
  
        pASPResponse.Write "<select " & tmpAttributes & " class='list' name='" & fldName & "' id='F" & refid & "_" & fldCounter & "'>"
        If Not pContentLayout.Special(i) Then pASPResponse.Write "<option></option>"
  
        result = ""
        For j = 1 To UBound(itm) Step Val(itm(0))
          If itm(0) = 3 And result <> itm(j + Val(itm(0)) - 2) Then
            If result <> "" Then pASPResponse.Write "</optgroup>"
            result = itm(j + Val(itm(0)) - 2)
            pASPResponse.Write "<optgroup label='" & result & "'>"
          End If
          
          pASPResponse.Write "<option value='" & AttributeEncode(itm(j)) & IIf(fldValue = itm(j), "' selected='selected'>", "'>") & itm(j + Val(itm(0)) - 1) & "</option>"
        Next j
      
        pASPResponse.Write "</select>"
      End If
      Erase itm
    
      label = ""

      activeType = eLayoutTypeNone
    
    Case eLayoutTypeButton
      If pContentLayout.FormButtons <> 0 Then GoSub handleFormButton
      c = c - 1

    Case eLayoutTypeParameter
      If pContentLayout.Param(i) = "." Then
        If Left(arg, 4) = "*aQS" Then
          arg = arg & Replace(Replace(ProcessRequest("*p", , Request), "&", cSEPARATOR), "=", ";")
        Else
          arg = arg & ProcessRequest("*p", , Request)
        End If
        c = c - 1
      Else
        fldValue = FormatField(fldValue, "", fldType)
        tmpStr = Extract(pContentLayout.Param(i), 1): If tmpStr <> "" Then fldName = tmpStr
        
        If Left(arg, 4) = "*aQS" Then
          tmpStr = Extract(pContentLayout.Param(i), 2): If tmpStr <> "" Then fldValue = tmpStr: c = c - 1
          arg = Replace(Replace(arg, cSEPARATOR, "&"), ";", "=")
          arg = ProcessRequest(fldName, (fldValue), arg)
          arg = Replace(Replace(ProcessRequest("*p", , arg), "&", cSEPARATOR), "=", ";")
        Else
          tmpStr = Extract(pContentLayout.Param(i), 2): If tmpStr <> "" Then fldValue = Evaluate(tmpStr, , (fldValue)): c = c - 1
          arg = ProcessRequest(fldName, (fldValue), arg, pContentLayout.Special(i))
        End If
      End If
      'Extract page number, verify if page is visible

    Case eLayoutTypeBackup
      c = IIf(c = 0, -1, c - 2)
    End Select

advance:
    If (LayoutType And eLayoutTypeLabelledFormFields) <> 0 Then fldCounter = fldCounter + 1

    c = c + 1
    i = i + 1
    
    If activeType = eLayoutTypeObject And _
        (pContentLayout.LayoutType(i) <> eLayoutTypeSkip And _
        pContentLayout.LayoutType(i) <> eLayoutTypeBackup And _
        pContentLayout.LayoutType(i) <> eLayoutTypeParameter) Then
      RenderContent o, arg
      activeType = eLayoutTypeNone
    End If
  Wend

  If Left(arg, 4) = "*aQS" Then
    j = InStr(arg, cSEPARATOR)
    If j > 0 Then pASPResponse.Write "<input type='hidden' name='" & Left(arg, j - 1) & "' value='" & AttributeEncode(Mid(arg, j + 1)) & "'/>"
  End If

  pASPResponse.Write "</td></tr></tbody></table></div>"
  
  If pContentLayout.FormButtons <> 0 Then pASPResponse.Write "</form>"

  If LayoutString <> "*" Then
    pASPResponse.Write "</div>"
    If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
    If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
    pASPResponse.Write "</div></div></article>"
  End If
  
  Form = buttons
  Exit Function
  
handleFormButton:
  action = Split(tmpStr, ";")
  action(eActionLabel) = Evaluate((action(eActionLabel)))

  If Left(arg, 4) = "*aQS" Then
    j = InStr(arg, cSEPARATOR)
    If j > 0 Then pASPResponse.Write "<input type='hidden' name='" & Left(arg, j - 1) & "' value='" & AttributeEncode(Mid(arg, j + 1)) & "'/>"
  End If
  arg = ""
  
  If action(3) = "esite" And rs.State <> adStateClosed And pASPApplication("eSiteShowFormButtons") = False Then
    If action(4) = eButtonInsert And Not rs.EOF And (keyIsNull = False Or IsNull(keyIsNull)) Then Return
    If (action(4) = eButtonUpdate Or action(4) = eButtonDelete) And (rs.EOF Or keyIsNull = True) Then Return
  End If

  button = button + 1

  Dim buttonName As String
  If action(eActionObject) = "esite" Then
    buttonName = action(eActionRoutine)
  Else
    buttonName = "btn"
  End If
  buttonName = buttonName & "-" & button

  activeType = eLayoutTypeButton
  
  If action(eActionObject) = "esite" And action(eActionRoutine) = eButtonReset Then
    pASPResponse.Write "<input " & tmpAttributes & " class='button' type='reset' value='" & AttributeEncode(action(eActionLabel)) & "'/> "
  Else
    If rs.State = adStateClosed Then rs.Open
    
    result = Evaluate((action(eActionImage)))
    If result = "" Then
      pASPResponse.Write "<input " & tmpAttributes & " class='button' type='submit' name='*a" & buttonName & "' value=' " & AttributeEncode(action(eActionLabel)) & " '/> "
    Else
      pASPResponse.Write "<input " & tmpAttributes & " class='button image' type='image' name='*a; " & buttonName & " ;' src='" & result & _
       "' alt='" & AttributeEncode(action(eActionLabel)) & "'/> "
    End If
    
    pASPResponse.Write "<input type='hidden' name=' " & buttonName & " ' value='" & Crypt(tmpStr) & "'/>"
    arg = "*aQS" & buttonName

    If pContentLayout.Special(i) Then
      pContentLayout.Special(i) = False
      pASPResponse.Write "<input type='hidden' name='*aDef' value=' " & buttonName & " '/>"
    End If
  End If
  Erase action
  
  Return
End Function

'Output: eLocalizePages eLocalizeFirst eLocalizePrevious 1 | 2 | 3 ... PAGING eLocalizeNext
Private Sub ScrollLinks(refid As Long, rs As ADODB.Recordset, rows As Long, top As Boolean, scrollTo As Long)
  Dim paging As Integer
  Dim i As Long, startPage As Long, info As String, href As String

  If rs.EOF And top Then Exit Sub

  paging = Val(pContentLayout.Settings(eSetPages))
  If paging = 0 Then paging = 5

  If top Then
    info = ProcessRequest("*l" & refid)
  Else
    info = Request
  End If

  pASPResponse.Write "<div class='eSiteScroll'><table><tr><td class='eSiteMarginLeft'></td><td class='eSiteScrollLabel'>" & LocalizedText(eLocalizePages) & "</td>"
  
  If scrollTo <= 0 Then scrollTo = 1
  startPage = ((scrollTo - 1) \ paging) * paging
  
  info = ProcessRequest("*r", "", info)
  If MyBool(pContentLayout.Settings(eSetRefresh)) = 1 Then
    href = pASPRequest.ServerVariables("URL") & "?@@what&*r=" & refid
  Else
    href = pASPRequest.ServerVariables("URL") & "?@@what"
  End If
  
  If startPage >= paging Then
    pASPResponse.Write "<td class='eSiteScrollMove'><a href=""" & Replace(href, "@@what", ProcessRequest("*s" & refid, "1", info)) & """>" & LocalizedText(eLocalizeFirst) & "</a></td>" & _
      "<td class='eSiteScrollMove'><a href=""" & Replace(href, "@@what", ProcessRequest("*s" & refid, CStr(startPage), info)) & """>" & LocalizedText(eLocalizePrevious) & "</a></td>"
  End If
  
  For i = 1 To paging
    If i > 1 Then pASPResponse.Write "<td><img src='images\esite\separator.gif' alt=''/></td>"
    
    If scrollTo = startPage + i Then
      pASPResponse.Write "<th>" & startPage + i & "</th>"
    Else
      pASPResponse.Write "<td><a href=""" & Replace(href, "@@what", ProcessRequest("*s" & refid, CStr(startPage + i), info)) & """>" & startPage + i & "</a></td>"
    End If
    
    If scrollTo <= startPage + i Then
      If rs.EOF Then Exit For
      If i = paging Then rs.MoveNext Else rs.Move rows
    End If
  Next
  
  If Not rs.EOF Then
    pASPResponse.Write "<td class='eSiteScrollMove'><a href=""" & Replace(href, "@@what", ProcessRequest("*s" & refid, CStr(startPage + i), info)) & """>" & LocalizedText(eLocalizeNext) & "</a></td>"
  End If
  
  pASPResponse.Write "<td class='eSiteMarginRight'></td></tr></table></div>"
End Sub


Public Sub Section(SectionId As Long, Optional pageId As Variant)
  Dim i As Integer, j As Integer, Content As Variant, refContent As Variant, tmpStr As String, manage As Boolean, rtime As Double, qtime As Double
  
'  If Not IsMissing(pageId) Then If CStr(pageId) <> RequestQueryString("*p") Then Section SectionId
  
  pQueryString = ""
  
  Dim currentPage As Integer
  currentPage = Val(RequestQueryString("*p"))
  
  On Error GoTo handleError

  pASPSession("eSiteManage") = pASPSession("eSiteManage") Or MyBool(pASPRequest.ServerVariables("HTTP_MANAGE"))
  manage = pASPSession("eSiteManage")
  
  If pASPRequest.ServerVariables("REQUEST_METHOD") = "POST" Then
    Dim url As String
    url = ProcessAction
    If url <> "" Then
      pASPResponse.Clear
      If InStr(url, "*r=-1") Then
        pASPResponse.Write url
        pASPResponse.End
      Else
'        pASPResponse.Status = "301 Moved Permanently"
'        pASPResponse.AddHeader "Location", url
'        pASPResponse.End
        pASPResponse.Redirect url
      End If
    End If
    Exit Sub
  End If
  
  Localize RequestQueryString("*lang")
  pASPResponse.Cookies("SESSIONLANGUAGE") = pASPSession("eSiteSessionLanguage")
  
  If Not pLoginRemember Then Evaluate "esite;logon;eSiteLoginRemember;" 'Auto logon Remember me

  'Show SN, key and home page link
  If RequestQueryString("*rk") = "?" Then
    With Connect.Execute("SELECT eSiteViewPages.fTemplate AS fURI, fHomePage, fUrl, fKey FROM eSiteViewPages, eSiteSites WHERE eSiteViewPages.fId = eSiteSites.fHomePage")
      If Not .EOF Then
        pASPResponse.Clear
        
        pASPResponse.Write "<?xml version='1.0' encoding='UTF-8'?>" & vbLf & _
          "<signature sn='" & .Fields("fURL").value & eSiteSN & "' key='" & .Fields("fKey").value & "' homepage='" & .Fields("fURI").value & "?*p=" & .Fields("fHomePage").value & "' revision='" & App.Revision & "'></signature>"
        
        pASPResponse.End
        Exit Sub
      End If
    End With
  End If
  
  If IsMissing(pageId) Then
    pageId = RequestQueryString("*p")
    If IsEmpty(pageId) Then pageId = 0
  ElseIf Not IsVisible((pageId), -1) Then
    pageId = RequestQueryString("*p")
    If IsEmpty(pageId) Then pageId = 0
'    Exit Sub
  End If
  
  If Not peSiteForm Is Nothing Then
    If peSiteForm.State = adStateOpen Then peSiteForm.Close
    Set peSiteForm = Nothing
  End If

  pageId = CLng(Val(pageId))

  If RequestQueryString("*v") <> "" Then pASPSession("eSiteVerbose") = (RequestQueryString("*v") = "on")
  
#If WITH_KEY Then
  'Update site key directly from the web
  If RequestQueryString("*wk") <> "" Then
    If OpenSite(pASPRequest.ServerVariables("HTTP_HOST") & "/" & eSiteSN, RequestQueryString("*wk")) Then
      Connect.Execute "UPDATE eSiteSites SET fKey='" & RequestQueryString("*wk") & "' WHERE fHomePage=" & pageId
      
      pASPResponse.Clear
      pASPSession.Abandon
      pASPResponse.End
'      pASPResponse.Status = "301 Moved Permanently"
'      pASPResponse.AddHeader "Location", pASPRequest.ServerVariables("URL")
'      pASPResponse.End
      pASPResponse.Redirect pASPRequest.ServerVariables("URL")
      Exit Sub
    End If
  End If
#End If

  'Verify that the page exists
  If Not IsVisible((pageId), -1) Then
    With Connect.Execute("SELECT eSiteViewPages.fTemplate AS fURI, fHomePage FROM eSiteViewPages, eSiteSites WHERE eSiteViewPages.fId = eSiteSites.fHomePage")
      pASPResponse.Clear
      If .EOF Then
        pASPSession.Abandon
        pASPResponse.End
      Else
'        pASPResponse.Status = "301 Moved Permanently"
'        pASPResponse.AddHeader "Location", .Fields("fURI").value & "?*p=" & .Fields("fHomePage").value
'        pASPResponse.End
        pASPResponse.Redirect .Fields("fURI").value & "?*p=" & .Fields("fHomePage").value
      End If
    End With
    Exit Sub
  End If
  
  'Retrieve section contents
  If currentPage > pageId Then tmpStr = " DESC" Else tmpStr = ""
  Set pRS = Connect.Execute("SELECT * FROM eSiteViewContents WHERE (fPageId=" & pageId & " OR fPageId=" & currentPage & ") AND fSection=" & SectionId & " ORDER BY fSequence, fPageId" & tmpStr)
  If pRS.EOF Then
    Set pRS = Nothing
    Exit Sub
  End If
  Content = pRS.GetRows
  Set pRS = Nothing

  pLastVisibleSequence = 314159265358979#
  
  For i = 0 To UBound(Content, 2)
    pCurrentSequence = Content(eContentSequence, i)
    If Fix(pLastVisibleSequence) <> Fix(pCurrentSequence) Then
      pCurrentContent = Content(eContentId, i)
      pCurrentRenderAs = Content(eContentRenderAs, i)
      pASPSession("eSiteCurrentContent") = pCurrentContent
      
      'Verify if record references another content
      If Content(eContentRenderAs, i) = eRenderAsShortcut Then
        Content(eContentLayout, i) = Content(eContentIdRef, i)
      
        If IsNumeric(Content(eContentLayout, i)) Then
          Set pRS = Connect.Execute("SELECT * FROM eSiteViewContents WHERE fId=" & Content(eContentLayout, i))
          If Not pRS.EOF Then
            refContent = pRS.GetRows(1)
            For j = 0 To UBound(refContent, 1)
              If j <> eContentSectionId And j <> eContentSequence And j <> eContentCSSClass Then Content(j, i) = refContent(j, 0)
            Next j
            Erase refContent
          End If
          Set pRS = Nothing
        End If
      End If
  
      'Make sure that there are no nulls
      For j = 0 To UBound(Content, 1)
        If IsNull(Content(j, i)) Then Content(j, i) = ""
      Next j
  
      Content(eContentLayout, i) = LocalizedText((Content(eContentId, i)))
      pProcessPage = (Content(eContentPageId, i))
  
      'Verbose content
      If manage And pASPSession("eSiteVerbose") Then
        tmpStr = "V" & Content(eContentPageId, i) & "_" & Content(eContentSectionId, i) & "_" & Content(eContentId, i)
        pASPSession("eSiteVerboseStr") = "<img src='images/esite/info.gif' border='0' alt='Verbose' onclick=""document.all['" & tmpStr & "'].style.display = ('none' == document.all['" & tmpStr & "'].style.display) ? '' : 'none'""/>" & _
         "<code class='eSiteVerbose' id='" & tmpStr & "' style='display:none;'><dl><dt>PRODUCT</dt><dd>" & eSiteMsg & "</dd>"
         
        j = Content(eContentRenderAs, i)
        pASPSession("eSiteVerboseStr") = pASPSession("eSiteVerboseStr") & _
         "<dt>CONTENT</dt><dd>Page: " & Content(eContentPageId, i) & " §" & Content(eContentSectionId, i) & "." & Content(eContentSequence, i) & _
          " [" & Switch(j = eRenderAsText, "Text", j = eRenderAsAreaLinks, "Area Links", j = eRenderAsPageLinks, "Page Links", j = eRenderAsIndexedLinks, "Indexed Links", j = eRenderAsPathLinks, "Path Links", j = eRenderAsTabs, "Tabs", _
          j = eRenderAsList, "List", j = eRenderAsTable, "Table", j = eRenderAsCube, "Cube", j = eRenderAsTree, "Tree", j = eRenderAsForm, "Form", _
          j = eRenderAsImageMap, "Image Map", j = eRenderAsShortcut, "Content", j = eRenderAsCalendar, "Calendar", j = eRenderAsObject, "Dynamic Text", _
          j = eRenderAsClientCode, "Client side code", j = eRenderAsServerCode, "Server side code", True, "Unknown") & " Id: " & Content(eContentId, i) & "]</dd>"
  
        If Content(eContentDataSource, i) <> "" Then pASPSession("eSiteVerboseStr") = pASPSession("eSiteVerboseStr") & "<dt>CONNECTION</dt><dd>" & AttributeEncode(Content(eContentDataSource, i)) & "</dd>"
      End If
  
      'Tag content for eSite Manager
      If manage And Content(eContentRenderAs, i) > eRenderAsObject Then
        pASPResponse.Write "<eSiteContent id='C" & Content(eContentId, i) & "'/>"
      End If
        
      Erase pContentLayout.Settings
  
      Content(eContentCSSClass, i) = Evaluate((Content(eContentCSSClass, i)))
  
      'Render content
      qtime = 0
      rtime = 0
      Select Case Content(eContentRenderAs, i)
      Case eRenderAsPageLinks
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          SetpRS Content, i, True
        End If
        rtime = Timer
        PageLinks (Content(eContentId, i)), (Content(eContentCSSClass, i)), (Content(eContentLayout, i)), RequestQueryString("*p") '(pageId)
        rtime = Timer - rtime
  
      Case eRenderAsAreaLinks
        If RequestQueryString("*p") <> "" Then
          rtime = Timer
          AreaLinks RequestQueryString("*p"), (Content(eContentId, i)), (Content(eContentCSSClass, i)), (Content(eContentLayout, i)), (Content(eContentIdRef, i))
          rtime = Timer - rtime
        End If
  
      Case eRenderAsIndexedLinks
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          SetpRS Content, i, True
        End If
        rtime = Timer
        IndexedLinks (Content(eContentId, i)), (Content(eContentCSSClass, i)), (Content(eContentLayout, i))
        rtime = Timer - rtime
  
      Case eRenderAsPathLinks
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          SetpRS Content, i, True
        End If
        rtime = Timer
        PathLinks (Content(eContentId, i)), (Content(eContentCSSClass, i)), (Content(eContentLayout, i))
        rtime = Timer - rtime
  
      Case eRenderAsTabs
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          SetpRS Content, i, True
        End If
        rtime = Timer
        Tabs (Content(eContentId, i)), (Content(eContentCSSClass, i)), (Content(eContentLayout, i))
        rtime = Timer - rtime
    
      Case eRenderAsForm
        Set pRS = New ADODB.Recordset
        If Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "" Then 'Fieldless form, open dummy record set
          pRS.Fields.Append "x", adChar, 1
          rtime = Timer
          ParseLayoutString (Content(eContentLayout, i))
          Form (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i)), (Content(eContentParameters, i)), True
          rtime = Timer - rtime
        ElseIf (pContentLayout.FormButtons And eButtonSearchMask) > 0 Then 'Search form, there is no need to open the record set
          pRS.ActiveConnection = Connect((Content(eContentDataSource, i)))
'          pRS.Open ProcessQuery((content(eContentId, i)), (content(eContentQuery, i)), Connect((content(eContentDataSource, i))), (content(eContentParameters, i)))
          SetpRS Content, i
          rtime = Timer
          ParseLayoutString (Content(eContentLayout, i))
          Form (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i)), (Content(eContentParameters, i))
          rtime = Timer - rtime
        Else
          qtime = Timer
'          pRS.Open ProcessQuery((content(eContentId, i)), (content(eContentQuery, i)), Connect((content(eContentDataSource, i))), (content(eContentParameters, i))), Connect((content(eContentDataSource, i))), adOpenStatic, , adCmdText
          SetpRS Content, i, True
          qtime = Timer - qtime
          If pRS.State <> adStateClosed Then
            rtime = Timer
            ParseLayoutString (Content(eContentLayout, i))
            Form (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i)), (Content(eContentParameters, i))
            rtime = Timer - rtime
          End If
        End If
  
      Case eRenderAsList
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          qtime = Timer
'          pRS.Open ProcessQuery((content(eContentId, i)), (content(eContentQuery, i)), Connect((content(eContentDataSource, i))), (content(eContentParameters, i))), Connect((content(eContentDataSource, i))), adOpenStatic, , adCmdText
          SetpRS Content, i, True
          qtime = Timer - qtime
          If pRS.State <> adStateClosed Then
            rtime = Timer
            List (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i)), CInt(Val(RequestQueryString("*s" & Content(eContentId, i))))
            rtime = Timer - rtime
          End If
        End If
      
      Case eRenderAsTable
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          qtime = Timer
'          pRS.Open ProcessQuery((content(eContentId, i)), (content(eContentQuery, i)), Connect((content(eContentDataSource, i))), (content(eContentParameters, i))), Connect((content(eContentDataSource, i))), adOpenStatic, , adCmdText
          SetpRS Content, i, True
          qtime = Timer - qtime
          
          ParseLayoutString (Content(eContentLayout, i))
          
          If pRS.State <> adStateClosed Then
            rtime = Timer
            Table (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i)), CInt(Val(RequestQueryString("*s" & Content(eContentId, i)))), (Content(eContentParameters, i))
            rtime = Timer - rtime
          End If
        End If
  
'      Case eRenderAsCube
'        If content(eContentDataSource, i) <> "" Then
'          CubeSettings (content(eContentId, i)), (content(eContentCSSClass, i)), Connect((content(eContentDataSource, i))), (content(eContentQuery, i)), (content(eContentLayout, i))
'        End If
  
      Case eRenderAsGraph
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          qtime = Timer
'          pRS.Open ProcessQuery((content(eContentId, i)), (content(eContentQuery, i)), Connect((content(eContentDataSource, i))), (content(eContentParameters, i))), Connect((content(eContentDataSource, i))), adOpenStatic, , adCmdText
          SetpRS Content, i, True
          qtime = Timer - qtime
          If pRS.State <> adStateClosed Then
            rtime = Timer
            Graph (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i))
            rtime = Timer - rtime
          End If
        End If
  
      Case eRenderAsTree
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          Set pRS = New ADODB.Recordset
          qtime = Timer
'          pRS.Open ProcessQuery((content(eContentId, i)), (content(eContentQuery, i)), Connect((content(eContentDataSource, i))), (content(eContentParameters, i))), Connect((content(eContentDataSource, i))), adOpenStatic, , adCmdText
          SetpRS Content, i, True
          qtime = Timer - qtime
          If pRS.State <> adStateClosed Then
            rtime = Timer
            ParseLayoutString (Content(eContentLayout, i))
            Tree (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i))
            rtime = Timer - rtime
          End If
        End If
  
      Case eRenderAsText
        If IsVisible(-1, pCurrentContent) Then
          pLastVisibleSequence = pCurrentSequence
          
          pASPResponse.Write "<article id='CC" & Content(eContentId, i) & "' " & pCurrentContentAttributes & ">"
          If Content(eContentCSSClass, i) = "" Then
            pASPResponse.Write "<div id='CD" & Content(eContentId, i) & "' class='eSiteText'>" & Content(eContentLayout, i) & "</div>"
          Else
            pASPResponse.Write "<div class='" & Content(eContentCSSClass, i) & "'>" & Content(eContentLayout, i) & "</div>"
          End If
          pASPResponse.Write "</article>"
        End If
  
      Case eRenderAsCalendar
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          qtime = Timer
          Set pRS = Connect((Content(eContentDataSource, i))).Execute(ProcessQuery((Content(eContentId, i)), (Content(eContentQuery, i)), Connect((Content(eContentDataSource, i))), (Content(eContentParameters, i))))
          qtime = Timer - qtime
        Else
          Set pRS = Nothing
        End If
        rtime = Timer
        Calendars (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i))
        rtime = Timer - rtime
        
      Case eRenderAsImageMap
        If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
          qtime = Timer
          Set pRS = Connect((Content(eContentDataSource, i))).Execute(ProcessQuery((Content(eContentId, i)), (Content(eContentQuery, i)), Connect((Content(eContentDataSource, i))), (Content(eContentParameters, i))))
          qtime = Timer - qtime
        End If
        rtime = Timer
        ImageMap (Content(eContentId, i)), (Content(eContentCSSClass, i)), pRS, (Content(eContentLayout, i))
        rtime = Timer - rtime
        
      Case eRenderAsObject
        If IsVisible(-1, pCurrentContent) Then
        
          If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
            qtime = Timer
            Set pRS = Connect((Content(eContentDataSource, i))).Execute(ProcessQuery((Content(eContentId, i)), (Content(eContentQuery, i)), Connect((Content(eContentDataSource, i))), (Content(eContentParameters, i))))
            qtime = Timer - qtime
          End If
          
          On Error Resume Next ' If there is an error print parsed text anyway
          
          If pRS Is Nothing Then
            pLastVisibleSequence = pCurrentSequence
            
            If Content(eContentCSSClass, i) <> "" Then pASPResponse.Write "<div class='" & Content(eContentCSSClass, i) & "'>"
            rtime = Timer
            tmpStr = Evaluate((Content(eContentLayout, i)))
            If Err.number <> 0 Then tmpStr = ExpParse((Content(eContentLayout, i)), "")
            pASPResponse.Write tmpStr
            rtime = Timer - rtime
            If Content(eContentCSSClass, i) <> "" Then pASPResponse.Write "</div>"
          ElseIf Not pRS.EOF Then
            pLastVisibleSequence = pCurrentSequence

            If Content(eContentCSSClass, i) <> "" Then pASPResponse.Write "<div class='" & Content(eContentCSSClass, i) & "'>"
            rtime = Timer
            
            If (Content(eContentLayout, i)) = "" Then
              Dim separator As String
              separator = ","
              GetLocaleInfo pASPSession.LCID, LOCALE_SLIST, separator, 1
            
              For j = 0 To pRS.Fields.count - 1
                If j > 0 Then pASPResponse.Write separator
                pASPResponse.Write """" & pRS.Fields(j).Name & """"
              Next
              pASPResponse.Write vbCrLf
              
              While Not pRS.EOF
                For j = 0 To pRS.Fields.count - 1
                  If j > 0 Then pASPResponse.Write separator
                  Select Case pRS.Fields(j).Type
                  Case adBSTR, adChar, adLongVarChar, adLongVarWChar, adVarChar, adVarWChar, adWChar
                    pASPResponse.Write """" & Replace(pRS.Fields(j).value, """", """""") & """"
                  Case Else
                    pASPResponse.Write FormatField(pRS.Fields(j).value, "", pRS.Fields(j).Type)
                  End Select
                Next
                pASPResponse.Write vbCrLf
                
                pRS.MoveNext
              Wend
            Else
              While Not pRS.EOF
                tmpStr = Evaluate((Content(eContentLayout, i)))
                
                If Err.number <> 0 Then tmpStr = ExpParse((Content(eContentLayout, i)), "")
                pASPResponse.Write tmpStr
                pRS.MoveNext
              Wend
            End If
            rtime = Timer - rtime
            If Content(eContentCSSClass, i) <> "" Then pASPResponse.Write "</div>"
          End If
        
          On Error GoTo handleError
        End If
        
      Case eRenderAsClientCode
        If IsVisible(-1, pCurrentContent) Then
          pLastVisibleSequence = pCurrentSequence
        
          If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
            qtime = Timer
            Set pRS = Connect((Content(eContentDataSource, i))).Execute(ProcessQuery((Content(eContentId, i)), (Content(eContentQuery, i)), Connect((Content(eContentDataSource, i))), (Content(eContentParameters, i))))
            qtime = Timer - qtime
          Else
            Set pRS = Connect.Execute("SELECT * FROM eSiteSites WHERE fProtocol=''")
          End If
        
          rtime = Timer
          If Not pRS.EOF And Trim((Content(eContentLayout, i))) = "" Then
            pASPResponse.Write pRS.Fields(0).value
          ElseIf Left((Content(eContentLayout, i)), 1) = "=" Then
            pASPResponse.Write Evaluate((Content(eContentLayout, i)))
          Else
            pASPResponse.Write ExpParse((Content(eContentLayout, i)), "")
          End If
          rtime = Timer - rtime
        End If
      
      Case eRenderAsServerCode
        If IsVisible(-1, pCurrentContent) Then
          pLastVisibleSequence = pCurrentSequence
          
          If Not (Content(eContentDataSource, i) = "" Or Content(eContentQuery, i) = "") Then
            qtime = Timer
            Set pRS = Connect((Content(eContentDataSource, i))).Execute(ProcessQuery((Content(eContentId, i)), (Content(eContentQuery, i)), Connect((Content(eContentDataSource, i))), (Content(eContentParameters, i))))
            qtime = Timer - qtime
          Else
            Set pRS = Connect.Execute("SELECT * FROM eSiteSites WHERE fProtocol=''")
          End If
          
          rtime = Timer
          If Not pRS.EOF And Trim((Content(eContentLayout, i))) = "" Then
            pASPResponse.Write pRS.Fields(0).value
          Else
            Evaluate "eSiteServerSideCode;" & (Content(eContentLayout, i))
            pASPResponse.Write pASPSession("eSiteServerSideCode")
          End If
          rtime = Timer - rtime
        End If
      End Select
  
      'Error
      If pContentLayout.Settings(eSetErr) <> "" Then
        pASPResponse.Write "<div class='eSiteErr'>" & pContentLayout.Settings(eSetErr) & "</div>"
        pASPSession("eSiteErr") = 0
        pASPSession("eSiteErrDescription") = ""
      End If
      
      'Insert verbose info
      If manage And Content(eContentRenderAs, i) > eRenderAsObject And pASPSession("eSiteVerbose") And IsVisible(-1, pCurrentContent) Then
        If Content(eContentLayout, i) <> "" Then pASPSession("eSiteVerboseStr") = pASPSession("eSiteVerboseStr") & "<dt>LAYOUT</dt><dd>" & Replace(AttributeEncode(Content(eContentLayout, i)), vbCrLf, "<br/>") & "</dd>"
        pASPResponse.Write pASPSession("eSiteVerboseStr") & "<dt>QUERY TIME</dt><dd>" & format(qtime, "0.0000") & " sec</dd><dt>RENDERING TIME</dt><dd>" & format(rtime, "0.0000") & " sec</dd></dl></code>"
      End If
      
      If Not pRS Is Nothing Then
        If pRS.State <> adStateClosed Then pRS.Close
        Set pRS = Nothing
      End If
    End If
  Next i
  
  Erase Content

  'Close all connections
  Dim connection As ADODB.connection
  If pASPApplication("eSiteCloseConnections") <> False Then
    For Each connection In peSiteConnections
      If connection.State = adStateOpen Then connection.Close
    Next
  End If

#If WITH_KEY Then
  If Not esite Then
    esite = True
    pASPResponse.Clear
    pASPResponse.Write eSiteKeyLess
    pASPResponse.End
  End If
#End If
  Exit Sub

handleError:
  If Not pRS Is Nothing Then
    If pRS.State <> adStateClosed Then pRS.Close
    Set pRS = Nothing
  End If

  If TypeName(Content) = "Variant()" Then Erase Content

  pASPSession("eSiteErr") = Err.number
  pASPSession("eSiteErrDescription") = Err.description

  If manage And pASPRequest.ServerVariables("REQUEST_METHOD") = "POST" Then
    pASPResponse.Clear
'    pASPResponse.Status = "301 Moved Permanently"
'    pASPResponse.AddHeader "Location", "state.asp?err=" & Err.number & "&description=" & pASPServer.URLEncode(Err.description)
'    pASPResponse.End
    pASPResponse.Redirect "state.asp?err=" & Err.number & "&description=" & pASPServer.URLEncode(Err.description)
  ElseIf manage And pASPSession("eSiteVerbose") Then
    pASPResponse.Write pASPSession("eSiteVerboseStr") & "<dt>ERROR</dt><dd>[" & Err.number & "] " & AttributeEncode(Err.description) & "</dd></dl></code><br/>"
  End If
End Sub

Private Function ProcessQuery(refid As Long, sql As String, connection As ADODB.connection, Optional params As String = "") As String
  ProcessQuery = ExpParse(sql, params, True)
    
  'Ouptput verbose information if requested
  If pASPSession("eSiteVerbose") And refid <> 0 Then pASPSession("eSiteVerboseStr") = pASPSession("eSiteVerboseStr") & " (" & UCase(connection.Provider) & ")<dt>QUERY</dt><dd>" & AttributeEncode(ProcessQuery) & "</dd>"
End Function


Private Sub PageLinks(refid As Long, cssClass As String, LayoutString As String, Parameters As String)
  Dim links As Variant, r As Integer
  Dim info As String, cellType As String
  Dim Param As Variant, fldName As String, equal As Integer, fldValue As Variant
  Dim tmpStr As String, tagAttributes As String, separator As String, href As String
  Dim levelMenu(4) As String, menu(4) As String, level As Long

  ParseLayoutString LayoutString
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence
 
  Dim rs As New ADODB.Recordset
  rs.Open "SELECT fFromContent, fToPage, fTemplate, fParameters, fLinkTitle, fTitle, fIcon, fPageSettings, fSequence FROM eSiteViewLinks WHERE fFromContent=" & refid & " ORDER BY fSequence", Connect
  If rs.EOF Then Exit Sub
  tmpStr = ""
  links = rs.GetRows()
  rs.Close
    
  For r = 0 To UBound(links, 2)
    If Not IsVisible((links(eLinkToPage, r)), -1) Then
      level = PageLinksLevel((links(eLinkSequence, r)))
      Do While r <= UBound(links, 2)
        tmpStr = tmpStr & ", " & links(eLinkToPage, r)
        If r + 1 <= UBound(links, 2) Then
          If PageLinksLevel((links(eLinkSequence, r + 1))) <= level Then Exit Do
        End If
        r = r + 1
      Loop
    End If
  Next
    
  If tmpStr <> "" Then
    tmpStr = " AND NOT fToPage IN (" & Mid(tmpStr, 2) & ")"
    rs.Open "SELECT fFromContent, fToPage, fTemplate, fParameters, fLinkTitle, fTitle, fIcon, fPageSettings, fSequence FROM eSiteViewLinks WHERE fFromContent=" & refid & tmpStr & " ORDER BY fSequence", Connect
    If rs.EOF Then Exit Sub
    
    Erase links
    links = rs.GetRows()
    rs.Close
  
    ' Resequence
    level = 0
    For r = 0 To UBound(links, 2)
      If Not IsNull(links(eLinkToPage, r)) Then
        If (links(eLinkSequence, r) And &H3F) <> 0 Then
          level = level + &H1
        ElseIf (links(eLinkSequence, r) And &HFC0) <> 0 Then
          level = (level And &HFFFFFFC0) + &H40
        ElseIf (links(eLinkSequence, r) And &H3F000) <> 0 Then
          level = (level And &HFFFFF000) + &H1000
        ElseIf (links(eLinkSequence, r) And &HFC0000) <> 0 Then
          level = (level And &HFFFC0000) + &H40000
        ElseIf (links(eLinkSequence, r) And &HFF000000) <> 0 Then
          level = (level And &HFF000000) + &H1000000
        End If
      
        links(eLinkSequence, r) = level
      End If
    Next
  End If
  
  pASPResponse.Write "<nav" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSitePageLinks", cssClass) & "'>"
  
  SetupContent refid
  
  If pContentLayout.Settings(eSetImage) <> "" Then separator = "<td class='eSiteSeparator'><img src='" & pContentLayout.Settings(eSetImage) & "' alt=''/></td>"

  pASPResponse.Write "<table><tbody><tr>"
  
  If pContentLayout.Elements = 2 Then
    LayoutString = LayoutString & "f\n"
    ParseLayoutString LayoutString
  End If

  'Check LayoutString: f|i[\n]
  If Not ((pContentLayout.LayoutType(1) = eLayoutTypeField Or pContentLayout.LayoutType(1) = eLayoutTypeImage) And _
   (pContentLayout.Elements = 3 Or (pContentLayout.Elements = 4 And pContentLayout.LayoutType(2) = eLayoutTypeNewLine))) Then
    Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", LoadErrString(eErrStringSyntax) & ": " & LayoutString
    Exit Sub
  End If

  If pContentLayout.Elements <> 4 Then pASPResponse.Write "<td class='eSiteMarginLeft'></td>"
  
  level = 0
  For r = 0 To UBound(links, 2)
'    If IsVisible((links(eLinkToPage, r)), -1) Then
    If Not IsNull(links(eLinkToPage, r)) Then
    
      If PageLinksLevel((links(eLinkSequence, r))) > 0 Then
        If level < PageLinksLevel((links(eLinkSequence, r))) Then
          level = level + 1
          
          If menu(level) <> "" Then menu(level) = menu(level) & "</table></div>"

          levelMenu(level) = "PLM" & refid & "_" & links(eLinkSequence, r - 1)
          menu(level) = menu(level) & "<div id='" & levelMenu(level) & "' class='eSiteMenu' onmousemove='javascript:eSiteShowMenu(this, null)' onmouseout='javascript:eSiteShowMenu(this, null)'><table>"
        
        ElseIf level > PageLinksLevel((links(eLinkSequence, r))) Then
          level = PageLinksLevel((links(eLinkSequence, r)))
        End If
      Else
        level = 0
      End If
      
      'Insert separator, only menubar!
      If level = 0 And separator <> "" And r > 0 Then
        pASPResponse.Write separator
        If pContentLayout.Elements = 4 Then pASPResponse.Write "</tr><tr>"
      End If
    
      href = Evaluate((links(eLinkTemplate, r)))
      
      info = ProcessRequest("*p", (links(eLinkToPage, r)), "")
      If Not FileExists(href) Then info = ""

      If IsNull(links(eLinkLinkTitle, r)) Then
        tmpStr = LocalizedText(links(eLinkTitle, r))
      Else
        tmpStr = Evaluate(LocalizedText(links(eLinkLinkTitle, r)))
      End If

      'Set parameters
      For Each Param In Split(Replace((links(eLinkParameters, r)) & "", "\;", cSPACER), ";")
        equal = InStr(Param, "=")
        If equal = 0 Then
          fldName = Param
          info = ProcessRequest((fldName), (RequestQueryString(fldName)), info)
        Else
          fldName = Left(Param, equal - 1)
          fldValue = Evaluate(Replace(Mid(Param, equal + 1), cSPACER, ";"))
          info = ProcessRequest(fldName, (fldValue), info)
        End If
      Next

      If links(eLinkToPage, r) = Val(Parameters) Then cellType = " eSiteSelected" Else cellType = " eSiteDeselected"

      tagAttributes = Evaluate(pContentLayout.Attributes(0))
      If pContentLayout.Attributes(0) = "" Then tagAttributes = "class='PL" & links(eLinkToPage, r) & cellType & "'"

      If tmpStr = "-" Then
        If level > 0 Then menu(level) = menu(level) & "<tr><td class='eSiteLinkSeparator'></td></tr>" Else pASPResponse.Write "<td class='eSiteLinkSeparator'></td>"
      Else
        If level > 0 Then
          If level >= PageLinksLevel((links(eLinkSequence, r + IIf(r < UBound(links, 2), 1, 0)))) Then
            tagAttributes = "onmousemove='javascript:eSiteHideMenu(" & levelMenu(level) & ", true)' " & tagAttributes
          Else
            tagAttributes = "id='PLO" & refid & "_" & links(eLinkSequence, r) & "' onkeyup='javascript:eSiteShowMenu(this, null)' onmousemove='javascript:eSiteShowMenu(this, null)' " & tagAttributes
          End If
          
          menu(level) = menu(level) & "<tr><td " & tagAttributes & ">"
          
          ' For short version no hyperlink
          If Left(tagAttributes, 1) = "o" Or MyBool(pContentLayout.Settings(eSetShort)) = 0 Then menu(level) = menu(level) & "<a href='" & AttributeEncode(href & IIf(info <> "", "?" & info, "")) & "'>"
        Else
          If PageLinksLevel((links(eLinkSequence, r + IIf(r < UBound(links, 2), 1, 0)))) > 0 Then
            tagAttributes = "id='PLO" & refid & "_" & links(eLinkSequence, r) & "' " & _
              "onkeyup='javascript:eSiteShowMenu(this, " & LCase(pContentLayout.Elements <> 4) & ")' " & _
              "onmousemove='javascript:eSiteShowMenu(this, " & LCase(pContentLayout.Elements <> 4) & ")' " & _
              tagAttributes
          Else
            tagAttributes = "onmousemove='javascript:eSiteHideMenu(null, null)' " & tagAttributes
          End If
          
          pASPResponse.Write "<td " & tagAttributes & ">"
          
          ' For short version no hyperlink
          If Left(tagAttributes, 1) = "o" Or MyBool(pContentLayout.Settings(eSetShort)) = 0 Then pASPResponse.Write "<a href='" & AttributeEncode(href & IIf(info <> "", "?" & info, "")) & "'>"
        End If
        
        If pContentLayout.LayoutType(1) = eLayoutTypeField Or IsNull(LocalizedText(links(eLinkIcon, r))) Then
          If level > 0 Then menu(level) = menu(level) & tmpStr Else pASPResponse.Write tmpStr
        Else
          If level > 0 Then
            menu(level) = menu(level) & "<img src='" & LocalizedText(links(eLinkIcon, r)) & "' alt='" & tmpStr & "' " & pContentLayout.Attributes(1) & "/>"
          Else
            pASPResponse.Write "<img src='" & LocalizedText(links(eLinkIcon, r)) & "' alt='" & tmpStr & "' " & pContentLayout.Attributes(1) & "/>"
          End If
        End If
        
        If level > 0 Then
          ' For short version no hyperlink
          If Left(tagAttributes, 1) = "o" Or MyBool(pContentLayout.Settings(eSetShort)) = 0 Then menu(level) = menu(level) & "</a>"
          
          If level < PageLinksLevel((links(eLinkSequence, r + IIf(r < UBound(links, 2), 1, 0)))) Then
            menu(level) = menu(level) & "<img src='images/esite/menu.gif' alt='&gt;'/></td></tr>"
          Else
            menu(level) = menu(level) & "</td></tr>"
          End If
        Else
          ' For short version no hyperlink
          If Left(tagAttributes, 1) = "o" Or MyBool(pContentLayout.Settings(eSetShort)) = 0 Then pASPResponse.Write "</a>"
          
          If level < PageLinksLevel((links(eLinkSequence, r + IIf(r < UBound(links, 2), 1, 0)))) Then
            pASPResponse.Write "<img src='images/esite/menu.gif' alt='&gt;'/></td>"
          Else
            pASPResponse.Write "</td>"
          End If
        End If
      End If
      If level = 0 And pContentLayout.Elements = 4 Then
        pASPResponse.Write "</tr><tr>"
      End If
    End If
  Next

  Erase links

  If pContentLayout.Elements <> 4 Then pASPResponse.Write "<td class='eSiteMarginRight'></td>"
  
  pASPResponse.Write "</tr></tbody></table>"
  
  For level = 0 To 4
    If menu(level) <> "" Then pASPResponse.Write menu(level) & "</table></div>"
  Next
  
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></nav>"
End Sub

Private Function PageLinksLevel(sequence As Long) As Long
  If sequence < &H1000000 Then ' Take care of old sequencing
    PageLinksLevel = 0
  ElseIf sequence And &H3F Then
    PageLinksLevel = 4
  ElseIf sequence And &HFC0 Then
    PageLinksLevel = 3
  ElseIf sequence And &H3F000 Then
    PageLinksLevel = 2
  ElseIf sequence And &HFC0000 Then
    PageLinksLevel = 1
  Else
    PageLinksLevel = 0
  End If
End Function

Private Sub Tabs(refid As Long, cssClass As String, LayoutString As String)
  Dim rs As ADODB.Recordset
  Dim info As String, cellType As String, refresh As String
  Dim Param As Variant, fldName As String, equal As Integer, fldValue As Variant
  Dim tmpStr As String, css As String, separator As String, page As Integer, links As String
  Dim copy_page As Integer, copy_info As String

  ParseLayoutString LayoutString
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence
 
  pASPResponse.Write "<article" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteTabs", cssClass) & "'>"
  
  If pASPRequest.QueryString("*tp" & refid) <> "" Then pASPResponse.Cookies("TP" & refid) = Val(pASPRequest.QueryString("*tp" & refid))
  
  SetupContent refid
  
  If pContentLayout.Settings(eSetImage) <> "" Then separator = "<td class='eSiteSeparator'><img src='" & pContentLayout.Settings(eSetImage) & "' alt=''/></td>"

  If pContentLayout.Elements = 2 Then
    LayoutString = LayoutString & "f"
    ParseLayoutString LayoutString
  End If

  'Check LayoutString: f[\n]
  If Not (pContentLayout.LayoutType(1) = eLayoutTypeField And _
   (pContentLayout.Elements = 3 Or (pContentLayout.Elements = 4 And pContentLayout.LayoutType(2) = eLayoutTypeNewLine))) Then
    Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", LoadErrString(eErrStringSyntax) & ": " & LayoutString
    Exit Sub
  End If

  If pContentLayout.Elements = 4 Then
    links = "<div class='eSiteTab' style='float:left'><table style='border-collapse:collapse'><tbody><tr>"
  Else
    links = "<div class='eSiteTab'><table style='border-collapse:collapse'><tbody><tr><td class='eSiteMarginLeft'></td>"
  End If
  
  Set rs = Connect.Execute("SELECT L.*, C.fDescription FROM eSiteLinks L, eSiteContents C WHERE C.fId=L.fToPage AND L.fFromContent=" & refid & " ORDER BY L.fSequence")
  
  ' Multiple tabs
  page = Connect.Execute("SELECT COUNT(*) FROM eSiteLinks WHERE fFromContent=" & refid).Fields(0).value
  If page = 1 And Not pRS Is Nothing Then
    Dim fToPage As Integer, fLinkTitle As Integer, fParameters As String, fDescription As String
  
    fToPage = rs.Fields("fToPage").value
    If Not IsNull(rs.Fields("fLinkTitle").value) Then fLinkTitle = rs.Fields("fLinkTitle").value
    If Not IsNull(rs.Fields("fParameters").value) Then fParameters = rs.Fields("fParameters").value
    If Not IsNull(rs.Fields("fDescription").value) Then fDescription = rs.Fields("fDescription").value
  
    rs.Close
    Set rs = Nothing
    Set rs = CreateObject("ADODB.RecordSet")
    rs.Fields.Append "fToPage", adInteger
    rs.Fields.Append "fLinkTitle", adInteger, , adFldIsNullable
    rs.Fields.Append "fParameters", adVarWChar, 255, adFldIsNullable
    rs.Fields.Append "fDescription", adVarWChar, 50, adFldIsNullable
    rs.Open , , adOpenDynamic, adLockOptimistic
    
    Do While Not pRS.EOF And page <= Val(pContentLayout.Settings(eSetPages))
      If fLinkTitle = 0 Then
        rs.AddNew Array("fToPage", "fParameters", "fDescription"), _
          Array(fToPage, Evaluate(fParameters), fDescription)
      Else
        rs.AddNew Array("fToPage", "fParameters", "fDescription"), _
          Array(fToPage, Evaluate(fParameters), Evaluate(LocalizedText(fLinkTitle)))
      End If
      
      pRS.MoveNext
      page = page + 1
    Loop
    
    If Not rs.EOF Then
      rs.MoveFirst
      pContentLayout.Settings(eSetRefresh) = True ' Force refresh
    End If
  End If
  
  ' Make sure that the last tab page is visible
  page = 0
  If IsNumeric(pASPRequest.Cookies("TP" & refid)) Then
    While Not rs.EOF
      If IsVisible(-1, (rs.Fields("ftopage").value)) Then page = page + 1
      rs.MoveNext
    Wend
    rs.MoveFirst
    If CInt(pASPRequest.Cookies("TP" & refid)) > page Then pASPResponse.Cookies("TP" & refid) = ""
  End If
  
  page = 1
  Do Until rs.EOF
    If IsVisible(-1, (rs.Fields("ftopage").value)) Then
      'Insert separator
      If separator <> "" And page > 1 Then
        links = links & separator
        If pContentLayout.Elements = 4 Then links = links & "</tr><tr>"
      End If
    
      If IsNull(rs.Fields("fLinkTitle").value) Then
        tmpStr = rs.Fields("fDescription").value '"Tab" & page
      Else
        tmpStr = Evaluate(LocalizedText(rs.Fields("fLinkTitle").value))
      End If

      ' Tab page is visible?
      If (pASPRequest.Cookies("TP" & refid) = "" And page = 1) Or (pASPRequest.Cookies("TP" & refid) = page) Then cellType = "eSiteSelected" Else cellType = "eSiteDeselected"

      css = Evaluate(pContentLayout.Attributes(0))
      If pContentLayout.Attributes(0) = "" Then css = "class='" & cellType & "' style='white-space:nowrap'"

      If MyBool(pContentLayout.Settings(eSetRefresh)) = 1 Then
        'Set parameters
        info = pASPRequest.QueryString ' ""
        For Each Param In Split((rs.Fields("fParameters").value) & "", ";")
          equal = InStr(Param, "=")
          If equal = 0 Then
            fldName = Param
            info = ProcessRequest((fldName), (RequestQueryString(fldName)), info)
          Else
            fldName = Left(Param, equal - 1)
            fldValue = Evaluate(Mid(Param, equal + 1))
            info = ProcessRequest(fldName, (fldValue), info)
          End If
        Next
        
        If cellType = "eSiteSelected" Then
          copy_page = rs.Fields("fToPage").value
          copy_info = info
        End If
        
        refresh = "eSiteLoad('" & pASPRequest.ServerVariables("URL") & "?" & info & "&*r=" & rs.Fields("fToPage").value & ">_" & refid & "')"

        links = links & "<td id='TB" & refid & "_" & page & "' " & css & " onclick=""javascript:eSiteT(" & refid & "," & page & ");" & refresh & """>" & tmpStr & "</td>"
      Else
        links = links & "<td id='TB" & refid & "_" & page & "' " & css & " onclick='javascript:eSiteT(" & refid & "," & page & ")'>" & tmpStr & "</td>"
      End If
      
      If pContentLayout.Elements = 4 Then links = links & "</tr><tr>"
      
      page = page + 1
    End If
    
    rs.MoveNext
  Loop
  
  ' If there is only a tab page do not show tabs in the short version
  If page = 2 And MyBool(pContentLayout.Settings(eSetShort)) = 1 Then
    pASPResponse.Write "<div id='CC_" & refid & "' class='eSiteTabPage'>"
  Else
    If pContentLayout.Elements = 4 Then
      pASPResponse.Write links & "</tr></tbody></table></div><div id='CC_" & refid & "' class='eSiteTabPage' style='float:left'>"
    Else
      pASPResponse.Write links & "<td class='eSiteMarginRight'></td></tr></tbody></table></div><div id='CC_" & refid & "' class='eSiteTabPage'>"
    End If
  End If
  
  If MyBool(pContentLayout.Settings(eSetRefresh)) = 1 Then
    RenderContent copy_page, copy_info
  ElseIf Not rs.BOF Then
    rs.MoveFirst
    page = 1
    Do While Not rs.EOF
      If IsVisible(-1, (rs.Fields("ftopage").value)) Then
        'Set parameters
        info = pASPRequest.QueryString ' ""
        For Each Param In Split((rs.Fields("fParameters").value) & "", ";")
          equal = InStr(Param, "=")
          If equal = 0 Then
            fldName = Param
            info = ProcessRequest((fldName), (RequestQueryString(fldName)), info)
          Else
            fldName = Left(Param, equal - 1)
            fldValue = Evaluate(Mid(Param, equal + 1))
            info = ProcessRequest(fldName, (fldValue), info)
          End If
        Next
        
        ' Tab page is visible?
        If (pASPRequest.Cookies("TP" & refid) = "" And page = 1) Or (pASPRequest.Cookies("TP" & refid) = page) Then cellType = "" Else cellType = "style='display:none' "
        
        pASPResponse.Write "<div id='TP" & refid & "_" & page & "' " & cellType & ">"
        If Not RenderContent(rs.Fields("ftopage").value, info) Then
          pASPResponse.Write "<script language='javascript' type='text/javascript'>document.getElementById('TB" & refid & "_" & page & "').style.display='none';</script>"
        End If
        pASPResponse.Write "</div>"
      
        page = page + 1
      End If
      rs.MoveNext
    Loop
  End If
  Set rs = Nothing

  pASPResponse.Write "</div></div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></article>"
End Sub


Private Sub Localize(lang As String)
  If lang <> "" Or IsEmpty(pASPApplication("eSiteLanguage")) Or pASPApplication("eSiteLanguage") = "" Then
    On Error GoTo handleError
    
    pASPApplication("eSiteLanguage") = Connect.Execute("SELECT fLanguage FROM eSiteSites").Fields(0).value
    pASPSession("eSiteSessionLanguage") = pASPApplication("eSiteLanguage")
    GetLCID pASPSession("eSiteSessionLanguage")
    
    Dim regex As New RegExp, ma As Match
    
    regex.pattern = "[a-z][a-z](-[a-z][a-z])?"
    regex.Global = True
    
    For Each ma In regex.Execute(lang & ";" & pASPRequest.ServerVariables("HTTP_ACCEPT_LANGUAGE") & ";" & pASPApplication("eSiteLanguage"))
      pASPSession("eSiteSessionLanguage") = ma.value
      If Not Connect.Execute("SELECT fLanguage FROM eSiteTexts WHERE fLanguage='" & pASPSession("eSiteSessionLanguage") & "' GROUP BY fLanguage").EOF Then Exit For
      
      With Connect.Execute("SELECT TOP 1 fLanguage FROM eSiteTexts WHERE fLanguage LIKE '" & Left(pASPSession("eSiteSessionLanguage"), 2) & "%' GROUP BY fLanguage")
        If Not .EOF Then
          pASPSession("eSiteSessionLanguage") = .Fields(0).value
          Exit For
        End If
      End With
    Next
    
    GetLCID pASPSession("eSiteSessionLanguage")
    
    pASPSession("eSiteSessionDecimalSeparator") = LocalizeInfo(pASPSession.LCID, LOCALE_SDECIMAL)
  End If
  Exit Sub
  
handleError:
  If IsEmpty(pASPApplication("eSiteLanguage")) Or pASPApplication("eSiteLanguage") = "" Then
    pASPApplication("eSiteLanguage") = "en"
    pASPSession("eSiteSessionLanguage") = pASPApplication("eSiteLanguage")
    GetLCID pASPSession("eSiteSessionLanguage")
  End If
  
  App.LogEvent "Unable to Localize: Microsoft VBScript 5.5 or better not available on this machine or incorrectly registered.", vbLogEventTypeWarning
End Sub

Private Function ParentArea(ByVal pageAreaId As Long, currentAreaId As Long) As Boolean
  Do
    ParentArea = (pageAreaId = currentAreaId)
    If ParentArea Then Exit Function
    
    With Connect.Execute("SELECT fParentArea FROM eSiteAreas WHERE NOT fParentArea IS NULL AND fid=" & pageAreaId)
      If .EOF Then Exit Function
      pageAreaId = .Fields(0).value
    End With
  Loop While True
End Function

Private Sub AreaLinks(pageId As Long, refid As Long, cssClass As String, LayoutString As String, Optional Parameters As String)
  Dim rs As ADODB.Recordset, cellType As String, currentArea As Long, tmpStr As String, css As String, separator As String, flag As Boolean
  Dim href As String
  
  With Connect.Execute("SELECT fSiteId, fAreaId FROM eSiteViewPages WHERE fid=" & pageId)
    If .EOF Then Exit Sub
  
    currentArea = .Fields(1).value
    tmpStr = "SELECT fMainPage, fId, fName, fTemplate, fIcon FROM eSiteViewAreas WHERE fsiteid=" & .Fields(0).value & " AND fParentArea" & IIf(Parameters = "", " IS NULL", "=" & Parameters) & " ORDER BY fSequence"
  End With

  ParseLayoutString LayoutString
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence
  
  pASPResponse.Write "<nav" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteAreaLinks", cssClass) & "'>"

  SetupContent refid
  
  If pContentLayout.Settings(eSetImage) <> "" Then separator = "<td class='eSiteSeparator'><img src='" & pContentLayout.Settings(eSetImage) & "' alt=''/></td>"

  pASPResponse.Write "<table><tbody><tr>"
  
  If pContentLayout.Elements = 2 Then
    LayoutString = LayoutString & "f"
    ParseLayoutString LayoutString
  End If

  'Check LayoutString: [\a('...')]f|i[\a('...')][\n]
  If Not ((pContentLayout.LayoutType(1) = eLayoutTypeField Or pContentLayout.LayoutType(1) = eLayoutTypeImage) And _
   (pContentLayout.Elements = 3 Or (pContentLayout.Elements = 4 And pContentLayout.LayoutType(2) = eLayoutTypeNewLine))) Then
    Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", LoadErrString(eErrStringSyntax) & ": " & LayoutString
    Exit Sub
  End If

  If pContentLayout.Elements <> 4 Then pASPResponse.Write "<td class='eSiteMarginLeft'></td>"
  
  Set rs = Connect.Execute(tmpStr)
  tmpStr = ""
  flag = False
  
  Do Until rs.EOF
    If IsVisible(rs.Fields(0).value, -1) Then
      'Insert separator
      If separator <> "" And flag Then
        pASPResponse.Write separator
        If pContentLayout.Elements = 4 Then pASPResponse.Write "</tr><tr>"
      End If
    
      If ParentArea(currentArea, rs.Fields(1).value) Then cellType = " eSiteSelected" Else cellType = " eSiteDeselected"
      
      tmpStr = LocalizedText(rs.Fields(2).value)

      css = Evaluate(pContentLayout.Attributes(0))
      If pContentLayout.Attributes(0) = "" Then css = " class='AL" & rs.Fields(1).value & cellType & "' style='white-space:nowrap'"

      href = Evaluate(rs.Fields(3).value)
      If Not FileExists(href) Then
        pASPResponse.Write "<td " & css & "><a href='" & AttributeEncode(href) & "'>"
      Else
        pASPResponse.Write "<td " & css & "><a href='" & AttributeEncode(href & "?" & ProcessRequest("*p", CStr(rs.Fields(0).value), "")) & "'>"
      End If
      
      If pContentLayout.LayoutType(1) = eLayoutTypeField Then
        pASPResponse.Write tmpStr
      Else
        pASPResponse.Write "<img src='" & LocalizedText(rs.Fields(4).value) & "' alt='" & tmpStr & "'" & pContentLayout.Attributes(1) & "/>"
      End If
      pASPResponse.Write "</a></td>"
      If pContentLayout.Elements = 4 Then pASPResponse.Write "</tr><tr>"
      
      flag = True
    End If
    
    rs.MoveNext
  Loop
  Set rs = Nothing
  
  If pContentLayout.Elements <> 4 Then pASPResponse.Write "<td class='eSiteMarginRight'></td>"
  
  pASPResponse.Write "</tr></tbody></table>"
    
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></nav>"
End Sub

Private Sub Tree(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String)
  Dim maxDepth As Integer, depth As Integer, child As Variant, parent As Variant, visibleBranch As String

  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence

  If pContentLayout.Elements = 2 Then ParseLayoutString LayoutString & String(rs.Fields.count, "f")
  
  If rs.EOF Then
    If pContentLayout.Settings(eSetNoData) <> "" Then EmbedContent "eSiteNoData " & SetCSSClass("eSiteTree", cssClass), pContentLayout.Settings(eSetNoData)
    Exit Sub
  End If

  If rs.Fields.count < 2 Then GoTo syntaxError
  If rs.Fields(CHILD_FIELD).Type <> rs.Fields(PARENT_FIELD).Type Then GoTo syntaxError

  If pContentLayout.Settings(eSetShort) = "" Then pContentLayout.Settings(eSetShort) = "True"

  ' Ensure visible *t<refid> = id node
  If MyBool(pContentLayout.Settings(eSetShort)) = 1 And pASPRequest.QueryString("*t" & refid) <> "" Then
    depth = 0
    visibleBranch = cSEPARATOR & pASPRequest.QueryString("*t" & refid)
    rs.Find rs.Fields(CHILD_FIELD).Name & "='" & pASPRequest.QueryString("*t" & refid) & "'", , , 1
    Do While Not rs.EOF And depth < MAX_DEPTH
      If IsNull(rs.Fields(PARENT_FIELD).value) Then Exit Do
      visibleBranch = visibleBranch & cSEPARATOR & rs.Fields(PARENT_FIELD).value
      rs.Find rs.Fields(CHILD_FIELD).Name & "='" & rs.Fields(PARENT_FIELD).value & "'", , , 1
      depth = depth + 1
    Loop
    visibleBranch = visibleBranch & cSEPARATOR
  End If

  pASPResponse.Write "<nav" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteTree", cssClass) & "'>"
  SetupContent refid
  pASPResponse.Write "<table style='border-collapse:collapse'><tbody>" & ExplodedTree(refid, rs, Null, 0, visibleBranch) & "</tbody></table>"
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></nav>"
  
  Exit Sub

syntaxError:
  Err.Raise eObjectError + eErrHierarchySQL, "eSite.WebPage", LoadErrString(eErrHierarchySQL)
End Sub

Private Function ExplodedTree(refid As Long, rs As ADODB.Recordset, parent As Variant, depth As Long, ByRef visibleBranch As String) As String
  Dim branch As New ADODB.Recordset, subTree As String, id As String, short As Boolean
  
  ExplodedTree = ""
  
  If rs.EOF Then Exit Function

  If depth > MAX_DEPTH Then
    Err.Raise eObjectError + eErrTooDeep, "eSite.WebPage", LoadErrString(eErrTooDeep)
    Exit Function
  End If

  With branch
    .source = rs.source
    .filter = rs.Fields(PARENT_FIELD).Name & "=" & ProcessQueryValue(parent, rs.Fields(PARENT_FIELD).Type, rs.ActiveConnection)
    .ActiveConnection = rs.ActiveConnection
    .Open
    
    short = MyBool(pContentLayout.Settings(eSetShort))
    
    Do Until .EOF
      id = refid & "_" & branch.Fields(PARENT_FIELD).value
      If _
        (depth = 0) Or _
        Not short Or _
        (InStr(pASPRequest.Cookies("eSiteCS"), "TI" & id & ",") > 0) Or _
        (InStr(visibleBranch, cSEPARATOR & branch.Fields(PARENT_FIELD).value & cSEPARATOR) > 0) _
      Then
        subTree = ExplodedTree(refid, branch, branch.Fields(CHILD_FIELD).value, depth + 1, visibleBranch)
      End If
      
      If subTree = "" Then
        ExplodedTree = ExplodedTree & "<tr><th><img src='images/esite/blank.gif' alt='blank'/></th><td>" & RenderRecord(0, branch, eRenderAsTree) & "</td></tr>"
      Else
        id = refid & "_" & branch.Fields(CHILD_FIELD).value
        If _
          Not short Or _
          (InStr(pASPRequest.Cookies("eSiteCS"), "TI" & id & ",") > 0) Or _
          (InStr(visibleBranch, cSEPARATOR & branch.Fields(CHILD_FIELD).value & cSEPARATOR) > 0) _
        Then
          If short Or InStr(pASPRequest.Cookies("eSiteCS"), "TI" & id & ",") > 0 Then
            ExplodedTree = ExplodedTree & "<tr><th style='width:1px'><img src='images/esite/minus.gif' onclick='eSiteCS(this, ""TI" & id & """);' alt=''/></th><td>" & RenderRecord(0, branch, eRenderAsTree) & "</td></tr>" & _
              "<tr id='TI" & id & "'><th></th><td><table>" & subTree & "</table></td></tr>"
          Else
            ExplodedTree = ExplodedTree & "<tr><th style='width:1px'><img src='images/esite/plus.gif' onclick='eSiteCS(this, ""TI" & id & """);' alt=''/></th><td>" & RenderRecord(0, branch, eRenderAsTree) & "</td></tr>" & _
              "<tr id='TI" & id & "' style='display:none'><th></th><td><table>" & subTree & "</table></td></tr>"
          End If
        Else
          If MyBool(pContentLayout.Settings(eSetRefresh)) = 1 Then
            ExplodedTree = ExplodedTree & _
              "<tr><th style='width:1px'><img src='images/esite/plus.gif' onclick='eSiteCS(this, ""TI" & id & """);eSiteLoad(""" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*r", CStr(refid)) & """)' alt=''/></th><td>" & _
              RenderRecord(0, branch, eRenderAsTree) & "</td></tr>" & _
              "<tr id='TI" & id & "' style='display:none'><th></th><td><table>" & subTree & "</table></td></tr>"
          Else
            ExplodedTree = ExplodedTree & "<tr><th style='width:1px'><img src='images/esite/plus.gif' onclick='eSiteCS(this, ""TI" & id & """);window.location.reload();' alt=''/></th><td>" & _
              RenderRecord(0, branch, eRenderAsTree) & "</td></tr>" & _
              "<tr id='TI" & id & "' style='display:none'><th></th><td><table>" & subTree & "</table></td></tr>"
          End If
        End If
      End If
      .MoveNext
    Loop
  End With
  Exit Function

syntaxError:
  Err.Raise eObjectError + eErrHierarchySQL, "eSite.WebPage", LoadErrString(eErrHierarchySQL)
End Function
Public Function Attributes(AttributeNum As AttributeEnum, Optional pageId As Variant, Optional standard As Boolean = False) As String
  Dim rs As ADODB.Recordset, manage As Boolean

  On Error GoTo handleError

  pASPSession("eSiteManage") = pASPSession("eSiteManage") Or MyBool(pASPRequest.ServerVariables("HTTP_MANAGE"))
  manage = pASPSession("eSiteManage")

  If pASPRequest.ServerVariables("REQUEST_METHOD") = "POST" Then
    Dim url As String
    url = ProcessAction
    If url <> "" Then
      pASPResponse.Clear
      If InStr(url, "*r=") Then
        pASPResponse.Write url
        pASPResponse.End
      Else
'        pASPResponse.Status = "301 Moved Permanently"
'        pASPResponse.AddHeader "Location", url
'        pASPResponse.End
        pASPResponse.Redirect url
      End If
    End If
    Exit Function
  End If

  Localize RequestQueryString("*lang")
  pASPResponse.Cookies("SESSIONLANGUAGE") = pASPSession("eSiteSessionLanguage")
  
  'AJAX replace a content with a content
  If pASPRequest.QueryString("*r") <> "" And IsNumeric(pASPRequest.QueryString("*r")) Then
    pASPResponse.Clear
    
    pASPResponse.ContentType = "text/html"
    pASPResponse.Charset = "UTF-8" ' "ISO-8859-1" '
    
    If IsMissing(pageId) Then
      pageId = Val(RequestQueryString("*p"))
      If pageId = 0 Then
        With Connect().Execute("SELECT TOP 1 fPageId FROM eSiteViewContents WHERE fId=" & pASPRequest.QueryString("*r"))
          If Not .EOF Then pageId = .Fields(0).value
        End With
      End If
    End If
    
    If pageId > 0 And IsVisible((pageId), -1) Then
      manage = RenderContent(CInt(pASPRequest.QueryString("*r")), pASPRequest.QueryString)
    Else
      manage = False
    End If
      
    If Not manage Then pASPResponse.Write "<div id='CC" & pASPRequest.QueryString("*r") & "'></div>"
    
    pASPResponse.End
    Exit Function
  End If

  If Not pLoginRemember Then Evaluate "esite;logon;eSiteLoginRemember;" 'Auto logon Remember me

  If RequestQueryString("*v") <> "" Then pASPSession("eSiteVerbose") = (RequestQueryString("*v") = "on")
    
  If IsMissing(pageId) Then pageId = Val(RequestQueryString("*p"))

  If pageId > 0 And IsVisible((pageId), -1) Then
    Set rs = Connect(pageId:=CLng(pageId)).Execute("SELECT * FROM eSiteViewProperties WHERE fPageid=" & pageId)

    If rs.EOF Then
      Set rs = Nothing
      Exit Function
    End If

    With rs
      If Not .EOF Then
        Select Case AttributeNum
        Case eAttributeSiteName
          Attributes = LocalizedText(.Fields("fSiteName").value)
          If standard Then
            Attributes = "<div class='eSiteSiteName'>" & Attributes & "</div>"
          End If
        
        Case eAttributeSiteIcon
          Attributes = LocalizedText(.Fields("fSiteIcon").value)
          If Attributes <> "" And standard Then
            Attributes = "<img class='eSiteSiteIcon' src='" & Attributes & "' alt='" & LocalizedText(.Fields("fSiteName").value) & "'/>"
          End If
        
        Case eAttributeSiteImage
          Attributes = LocalizedText(.Fields("fSiteImage").value)
          If Attributes <> "" And standard Then
            Attributes = "<img class='eSiteSiteImage' src='" & Attributes & "' alt='" & LocalizedText(.Fields("fSiteName").value) & "'/>"
          End If
        
        Case eAttributeSiteInfo
          Attributes = "<meta name='generator' content='KeyVisions (TM) eSite'/>" & vbCrLf
          If Not standard Then
            Attributes = Attributes & "<meta name='keywords' lang='" & pASPSession("eSiteSessionLanguage") & _
              "' content=""" & pASPServer.HTMLEncode(LocalizedText(.Fields("fKeywords").value)) & """/>" & vbCrLf & _
              "<meta name='description' lang='" & pASPSession("eSiteSessionLanguage") & _
              "' content=""" & pASPServer.HTMLEncode(LocalizedText(.Fields("fDescription").value)) & """/>"
          End If

          If manage Then
            Attributes = Attributes & _
              "<meta name='eSiteDir' content='" & pASPRequest.ServerVariables("APPL_PHYSICAL_PATH") & "'/>" & vbCrLf & _
              "<meta name='eSiteWebbase' content=""" & pASPServer.HTMLEncode(eSiteConnectionString) & """/>" & vbCrLf & _
              "<meta name='eSitePage' content='" & pageId & "'/>" & vbCrLf & _
              "<meta name='eSiteVerbose' content='" & IIf(MyBool(pASPSession("eSiteVerbose")) = 1, 1, 0) & "'/>" & vbCrLf
          End If

        Case eAttributeAreaName
          Attributes = LocalizedText(.Fields("fAreaName").value)
          If standard Then
            Attributes = "<div class='eSiteAreaName'>" & Attributes & "</div>"
          End If
        
        Case eAttributeAreaIcon
          Attributes = LocalizedText(.Fields("fAreaIcon").value)
          If Attributes <> "" And standard Then
            Attributes = "<img class='eSiteAreaIcon' src='" & Attributes & "' alt='" & LocalizedText(.Fields("fAreaName").value) & "'/>"
          End If
        
        Case eAttributeAreaImage
          Attributes = LocalizedText(.Fields("fAreaImage").value)
          If Attributes <> "" And standard Then
            Attributes = "<img class='eSiteAreaImage' src='" & Attributes & "' alt='" & LocalizedText(.Fields("fAreaName").value) & "'/>"
          End If
        
        Case eAttributePageTitle
          Attributes = LocalizedText(.Fields("fPageTitle").value)
          If standard Then
            Attributes = "<div class='eSitePageTitle'>" & Attributes & "</div>"
          End If
        
        Case eAttributePageIcon
          Attributes = LocalizedText(.Fields("fPageIcon").value)
          If Attributes <> "" And standard Then
            Attributes = "<img class='eSitePageIcon' src='" & Attributes & "' alt='" & LocalizedText(.Fields("fPageTitle").value) & "'/>"
          End If
        
        End Select
      End If
    End With
    Set rs = Nothing
  End If

  'Close all connections
  Dim connection As ADODB.connection
  If pASPApplication("eSiteCloseConnections") <> False Then
    For Each connection In peSiteConnections
      If connection.State = adStateOpen Then connection.Close
    Next
  End If

  Exit Function

handleError:
  Set rs = Nothing

  Select Case Err.number
  Case -2147467259: 'Invalid password
  Case Else
    pASPSession("eSiteErr") = Err.number
    pASPSession("eSiteErrDescription") = Err.description
  
    If manage And pASPRequest.ServerVariables("REQUEST_METHOD") = "POST" Then
      pASPResponse.Clear
'      pASPResponse.Status = "301 Moved Permanently"
'      pASPResponse.AddHeader "Location", "state.asp?err=" & Err.number & "&description=" & pASPServer.URLEncode(Err.description)
'      pASPResponse.End
      pASPResponse.Redirect "state.asp?err=" & Err.number & "&description=" & pASPServer.URLEncode(Err.description)
    ElseIf manage And pASPSession("eSiteVerbose") Then
      pASPResponse.Write pASPSession("eSiteVerboseStr") & "<dt>ERROR</dt><dd>[" & Err.number & "] " & AttributeEncode(Err.description) & "</dd></dl><br/>"
    End If
  End Select
End Function

Private Sub IndexedLinks(refid As Long, cssClass As String, LayoutString As String)
  Dim c As Integer, template As String, info As String

  ParseLayoutString LayoutString
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence
  
  template = "<a href='" & pASPRequest.ServerVariables("URL") & "?"
  info = ProcessRequest("*s" & refid)

  pASPResponse.Write "<nav" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteIndexedLinks", cssClass) & "'>"
  
  SetupContent refid

  pASPResponse.Write "<table><tbody><tr><td class='eSiteMarginLeft'></td><td>" & template & ProcessRequest("*l" & refid, "", info) & "'>" & LocalizedText(eLocalizeFirst) & "</a></td>"
  For c = 65 To 90 'A-Z
    If c > 65 And pContentLayout.Settings(eSetImage) <> "" Then
      pASPResponse.Write "<td><img src='" & pContentLayout.Settings(eSetImage) & "' alt=''/></td>"
    End If
    If Chr(c) = RequestQueryString("*l" & refid) Then
      pASPResponse.Write "<th>" & Chr(c) & "</th>"
    Else
      pASPResponse.Write "<td>" & template & ProcessRequest("*l" & refid, Chr(c), info) & "'>" & Chr(c) & "</a></td>"
    End If
  Next
  pASPResponse.Write "<td class='eSiteMarginRight'></td></tr></tbody></table>"
  
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></nav>"
End Sub


Private Sub ParseAction(element As Integer)
  Dim actionParam As Variant, rs As ADODB.Recordset

  On Error GoTo syntaxError
  
  actionParam = Split(pContentLayout.Param(element), ";")

  'Minimun syntax for a button action b('destination;label;image;object;routine')
  If UBound(actionParam) < eActionRoutine Then GoTo syntaxError
  If actionParam(eActionLabel) = "" Or actionParam(eActionObject) = "" Or actionParam(eActionRoutine) = "" Then GoTo syntaxError

  'Determine destination URL include parameters that may follow button
  If actionParam(eActionDestinationPage) = "" Then actionParam(eActionDestinationPage) = RequestQueryString("*p")
  
  If IsNumeric(actionParam(eActionDestinationPage)) Then
    Set rs = peSiteConnections("esite").Execute("SELECT fTemplate, fid FROM eSitePages" & _
      " WHERE fId=" & Val(actionParam(eActionDestinationPage)) & " OR fId=" & Val(RequestQueryString("*p")) & _
      " ORDER BY 2 " & IIf(Val(actionParam(eActionDestinationPage)) > Val(RequestQueryString("*p")), "DESC", ""))
    With rs
      If Not .EOF Then actionParam(eActionDestinationPage) = .Fields(0).value & "?*p=" & rs.Fields(1).value
      .Close
    End With
    Set rs = Nothing
  ElseIf actionParam(eActionDestinationPage) = "*" Then
    actionParam(eActionDestinationPage) = pURL & pASPRequest.ServerVariables("URL") & "?*p=" & RequestQueryString("*p")
  ElseIf actionParam(eActionDestinationPage) = "" Then
    'No destination
  Else
    actionParam(eActionDestinationPage) = LTrim(actionParam(eActionDestinationPage))
    If Asc(actionParam(eActionDestinationPage)) <> 61 Then 'Asc("=") = 61
      actionParam(eActionDestinationPage) = actionParam(eActionDestinationPage) & "?"
    End If
  End If

  'Internal routines
  If actionParam(eActionObject) = "esite" Then
    Select Case actionParam(eActionRoutine)
      Case "reset": actionParam(eActionRoutine) = eButtonReset
      Case "search": actionParam(eActionRoutine) = eButtonFind
      Case "filter": actionParam(eActionRoutine) = eButtonFilter
      Case "dslogon": actionParam(eActionRoutine) = eButtonDSLogon: If UBound(actionParam) - eActionParameter <> 2 Then GoTo syntaxError 'dsn;usr;pwd
      Case "oslogon": actionParam(eActionRoutine) = eButtonOSLogon: If UBound(actionParam) - eActionParameter <> 2 Then GoTo syntaxError 'usr;pwd;domain
      Case "logon": actionParam(eActionRoutine) = eButtonLogon: If UBound(actionParam) - eActionParameter <> 1 Then GoTo syntaxError 'usr;pwd
      Case "setpwd": actionParam(eActionRoutine) = eButtonSetPwd: If UBound(actionParam) - eActionParameter <> 2 Then GoTo syntaxError 'old;new1;new2
      Case "changepwd": actionParam(eActionRoutine) = eButtonChangePwd: If UBound(actionParam) - eActionParameter <> 2 Then GoTo syntaxError 'old;new1;new2
      Case "checkpwd": actionParam(eActionRoutine) = eButtonCheckPwd: If UBound(actionParam) - eActionParameter <> 1 Then GoTo syntaxError 'usr;pwd
      Case "go": actionParam(eActionRoutine) = eButtonGo
      Case "insert": actionParam(eActionRoutine) = eButtonInsert
      Case "update": actionParam(eActionRoutine) = eButtonUpdate
      Case "delete": actionParam(eActionRoutine) = eButtonDelete
      Case Else: GoTo syntaxError
    End Select
    
    pContentLayout.FormButtons = pContentLayout.FormButtons Or actionParam(eActionRoutine)
  Else
    pContentLayout.FormButtons = pContentLayout.FormButtons Or eButtonSubmit
  End If
  
  pContentLayout.Param(element) = Join(actionParam, ";")
  
  Erase actionParam
  Exit Sub

syntaxError:
  Erase actionParam

  Err.Raise eObjectError + eErrActionSyntax, "eSite.WebPage", _
   LoadErrString(eErrActionSyntax) & " b('" & pContentLayout.Param(element) & "')"
End Sub

'Retrieve the value or collection of
Private Function Request(Optional Param As Variant) As Variant
  If IsMissing(Param) Then
    Request = RequestQueryString
  Else
    If IsEmpty(pASPSession(CStr(Param))) Then
      If RequestQueryString <> "" Then
        Request = RequestQueryString(CStr(Param))
      Else
        Request = eSiteForm(CStr(Param))
      End If
    Else
      Request = pASPSession(CStr(Param))
    End If
  End If
End Function

Private Function Connect(Optional DataSource As String = "esite", Optional uid As String = "_unknown", Optional pwd As String = "_undefined", Optional pageId As Long = 0) As ADODB.connection
  Dim rs As ADODB.Recordset
#If WITH_KEY Then
  Static counter As Long
#End If

  On Error Resume Next

  'Retrieve or add new connection
  Set Connect = peSiteConnections(DataSource)
  If Err <> 0 Then
    Err.Clear
    Set Connect = New ADODB.connection ' GetObjectContext.CreateInstance("ADODB.Connection")
    If Connect Is Nothing Then App.LogEvent "Unable to create 'ADODB.Connection': not available on this machine or incorrectly registered.", vbLogEventTypeError
    peSiteConnections.Add Connect, DataSource
  End If

  On Error GoTo handleError

  'Open authorized connection
  If (uid <> "_unknown" Or pwd <> "_undefined") And Connect.State = adStateOpen Then Connect.Close
  If uid = "_unknown" Then uid = ""
  If pwd = "_undefined" Then pwd = ""

  If Connect.State = adStateClosed Then
    If DataSource = "esite" Or DataSource = "webbase" Then
      Connect.Open peSiteConnectionString, uid, pwd

      'Patch eSite webbase
      On Error Resume Next
      If Val(Connect.Execute("SELECT fText FROM eSiteTexts WHERE fLanguage IN ('xxxx', '****')").Fields(0).value & "") < App.Revision Then
        Dim cmd As String, ln As String, flag As Boolean
        Open App.path & "\patch.sql" For Input As #1
        If Err.number = 0 And Connect.Provider Like "SQLOLEDB*" Then
          While Not EOF(1)
            Line Input #1, ln
            ln = Trim(ln)
            If LCase(ln) = "go" Then
              Connect.Execute cmd
              If Err.number <> 0 Then flag = True ' Unable to patch
              cmd = ""
            Else
              cmd = cmd & ln & vbCrLf
            End If
          Wend
          Close #1
        End If
        
        If flag Then
          If pASPSession("eSiteManage") Then
            pASPResponse.Clear
'            pASPResponse.Status = "301 Moved Permanently"
'            pASPResponse.AddHeader "Location", "state.asp?err=" & eObjectError + eErrPatch & "&description=" & pASPServer.URLEncode(LoadResString(-eErrPatch))
'            pASPResponse.End
            pASPResponse.Redirect "state.asp?err=" & eObjectError + eErrPatch & "&description=" & pASPServer.URLEncode(LoadResString(-eErrPatch))
          End If
        Else
          Connect.Execute "UPDATE eSiteTexts SET fLanguage='xxxx', fText='" & App.Revision & "' WHERE fLanguage IN ('xxxx', '****')"
        End If
      End If
      On Error GoTo handleError
      
      Localize ""

      'Version message
      eSiteMsg = LoadResString(1) & App.Revision
      eSiteKeyLess = LoadResString(2)
    Else
      Set rs = peSiteConnections("esite").Execute("SELECT fConnectionString FROM eSiteDataSources WHERE fName='" & DataSource & "'")
      If Not rs.EOF Then Connect.Open rs.Fields(0).value, uid, pwd
      Set rs = Nothing
    End If
  End If

  If Connect = "" Then
    Set Connect = Nothing
    peSiteConnections.Remove DataSource
  End If

#If WITH_KEY Then
  'Verify site key
  If counter > 1492 And pASPRequest.ServerVariables("REQUEST_METHOD") <> "POST" Then 'Anno scoperta dell'America
    counter = 0
    If pageId = 0 Then pageId = CLng(Val(RequestQueryString("*p")))
    Set rs = peSiteConnections("esite").Execute("SELECT eSiteSites.fKey" & _
      " FROM eSiteSites, eSiteAreas, eSitePages" & _
      " WHERE eSiteSites.fId = eSiteAreas.fSiteId AND eSiteAreas.fId = eSitePages.fAreaId AND eSitePages.fId=" & pageId)
    If Not rs.EOF Then
      esite = OpenSite(pASPRequest.ServerVariables("HTTP_HOST") & "/" & eSiteSN, rs.Fields("fKey").value & "")
      eSiteIsKeyLess = Not esite
    End If
    rs.Close
    Set rs = Nothing
  Else
    counter = counter + 1
  End If
#End If
  Exit Function

handleError:
  Set rs = Nothing

  If DataSource = "esite" And Err.number = -2147467259 Then 'Data source name not found and no default driver specified
    Err.Raise 2001, "eSite.WebPage", "Unable to access the eSite database: tech support should verify the connection string and that the database is not locked exclusively."
  Else
    If Connect.Errors.count > 0 Then
      Err.Raise Connect.Errors(0).number, Connect.Errors(0).source, Connect.Errors(0).description, Connect.Errors(0).HelpFile, Connect.Errors(0).HelpContext
      Connect.Errors.Clear
    Else
      Err.Raise Err.number, Err.source, Err.description, Err.HelpFile, Err.HelpContext
    End If
  End If
End Function

'Insert form data in a connectionless record set
Private Function eSiteForm(Optional key As String = "", Optional fieldName As String = "fValue", Optional reload As Long = 0) As Variant
  Dim bytes() As Byte, delimiter As String, i As Long, j As Long, k As Long, l As Long, flag As Boolean, tmpStr As String
  Dim file() As Byte, fileInfo As String, filename As String
  Dim rs As ADODB.Recordset, keep As Boolean
  
  If key = "" Then
    pASPSession("eSiteSessionID") = pASPSession.SessionID
    pASPSession("eSiteParameters") = ""
    Connect.Execute "DELETE FROM eSiteParameters WHERE fSession=" & pASPSession.SessionID
    
    If pASPRequest.TotalBytes = 0 Then Exit Function
    
    On Error Resume Next
    ReDim bytes(pASPRequest.TotalBytes)
    bytes = pASPRequest.BinaryRead(pASPRequest.TotalBytes)
    
    ' Too large
    If Err.number = -2147467259 Then
      On Error GoTo 0
      pASPSession("eSiteErr") = eErrFile
      pASPSession("eSiteErrDescription") = LoadErrString(eErrFile)
      pASPResponse.Clear
'      pASPResponse.Status = "301 Moved Permanently"
'      pASPResponse.AddHeader "Location", pASPRequest.ServerVariables("URL") & "?" & pASPRequest.QueryString
'      pASPResponse.End
      pASPResponse.Redirect pASPRequest.ServerVariables("URL") & "?" & pASPRequest.QueryString
      Exit Function
    End If
    On Error GoTo 0
    
    'delimiter ends at first CRLF
    For i = 0 To pASPRequest.TotalBytes - 1
      j = bytes(i)
      If j = 13 Then Exit For
      delimiter = delimiter & Chr(j)
    Next
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient ' Inserted to avoid Cursor operation conflict http://support.microsoft.com/default.aspx?scid=KB;EN-US;195491
    rs.Open "eSiteParameters", Connect, adOpenDynamic, adLockOptimistic
  
    Set peSiteForm = Nothing
    Set peSiteForm = New ADODB.Recordset
    peSiteForm.CursorLocation = adUseClient
    peSiteForm.Fields.Append "fKey", adBSTR
    peSiteForm.Fields.Append "fValue", adBSTR
    peSiteForm.Fields.Append "fFile", adLongVarBinary, 256, adFldLong
    peSiteForm.Fields.Append "fFlag", adBoolean
    peSiteForm.Open
    
    'Should be used by *r Load form UTF-8
    If i = pASPRequest.TotalBytes Then
      Dim params() As String, Param() As String
      
'      params = Split("*aAJAX=1&" + delimiter, "&")
      params = Split(delimiter, "&")
      For i = 0 To UBound(params)
        Param = Split(params(i), "=")
                
        Param(0) = URLDecode(Param(0))
        Param(1) = URLDecode(Param(1))
                
        If Param(0) = "" Then
          'Field with no name
        ElseIf Left(Param(0), 2) = "@@" Then 'Variable names preceeded by @@ are set as session variables
          pASPSession(Mid(Param(0), 3)) = Param(1)
        ElseIf Param(0) = "*i" Then
          pCurrentContent = Param(1)
          pASPSession("eSiteCurrentContent") = pCurrentContent
        ElseIf Asc(Param(0)) <> &H20 And Asc(Param(0)) <> &H2A And Asc(Param(0)) <> &H5F Then
          rs.AddNew
          rs.Fields("fSession").value = pASPSession.SessionID
          rs.Fields("fName").value = Param(0)
          rs.Fields("fValue").value = Param(1)
          rs.Fields("fTag").value = pCurrentContent
          rs.Fields("fModified").value = Now
          rs.Update
          
          pASPSession("eSiteParameters") = IIf(pASPSession("eSiteParameters") <> "", pASPSession("eSiteParameters") & ";", "") & _
            Param(0) & ";" & Replace(Param(1), ";", cSEPARATOR)
        End If
          
        With peSiteForm
          .AddNew
          .Fields("fKey").value = Param(0)
          .Fields("fValue").value = Param(1)
          .Update
        End With
      
        If Param(0) = "*pp" Then pProcessPage = Param(1)
      Next
    Else
      keep = True
      flag = False
      Do
        'Frame header
        j = InBytes(bytes, vbCrLf & vbCrLf, i)
        If j = -1 Then Exit Do
        
'        tmpStr = ConvertUtf8BytesToString(bytes, i + 2, j - i - 2)
        
        tmpStr = Space(j - i - 2)
        CopyMemory ByVal tmpStr, bytes(i + 2), j - i - 2

        'Frame value or file
        j = j + 4
        i = InBytes(bytes, delimiter, j) - 2
        
        'Extract data
        flag = True
        If Not peSiteForm.BOF Then
          If peSiteForm.Fields("fKey").value = Mid(tmpStr, 39, InStr(39, tmpStr, Chr(34)) - 39) Then
'            tmpStr = ConvertUtf8BytesToString(bytes, j, i - j)
            tmpStr = Space(i - j)
            CopyMemory ByVal tmpStr, bytes(j), i - j
            peSiteForm.Fields("fValue").value = peSiteForm.Fields("fValue").value & ", " & tmpStr
            rs.Fields("fValue").value = peSiteForm.Fields("fValue").value
            flag = False
          End If
        
          If peSiteForm.Fields("fKey").value = "*pp" Then pProcessPage = peSiteForm.Fields("fValue").value
        End If
  
        If flag Then
          If Not rs.BOF Then rs.Update
          
          If keep = True Then peSiteForm.AddNew
          keep = True
          peSiteForm.Fields("fKey").value = Mid(tmpStr, 39, InStr(39, tmpStr, Chr(34)) - 39)
          peSiteForm.Fields("fFlag").value = 0
          k = InStr(tmpStr, "filename=") + 10
          If k = 10 Then
'            tmpStr = ConvertUtf8BytesToString(bytes, j, i - j)
            tmpStr = Space(i - j)
            CopyMemory ByVal tmpStr, bytes(j), i - j
            peSiteForm.Fields("fValue").value = tmpStr
            
            'If requested write data in webbase
            If peSiteForm.Fields("fKey").value = "" Then
              'Field with no name
            ElseIf Left(peSiteForm.Fields("fKey").value, 2) = "@@" Then 'Variable names preceeded by @@ are set as session variables
              pASPSession(Mid(peSiteForm.Fields("fKey").value, 3)) = tmpStr
            ElseIf peSiteForm.Fields("fKey").value = "*i" Then
              pCurrentContent = tmpStr
              pASPSession("eSiteCurrentContent") = pCurrentContent
            ElseIf Asc(peSiteForm.Fields("fKey").value) <> &H20 And Asc(peSiteForm.Fields("fKey").value) <> &H2A Then
              rs.AddNew
              rs.Fields("fSession").value = pASPSession.SessionID
              rs.Fields("fName").value = peSiteForm.Fields("fKey").value
              rs.Fields("fValue").value = tmpStr
              rs.Fields("fTag").value = pCurrentContent
              rs.Fields("fModified").value = Now
              
              pASPSession("eSiteParameters") = IIf(pASPSession("eSiteParameters") <> "", pASPSession("eSiteParameters") & ";", "") & _
                peSiteForm.Fields("fKey").value & ";" & Replace(tmpStr, ";", cSEPARATOR)
            End If
            
            If peSiteForm.Fields("fKey").value Like "~*" Then
              peSiteForm.Fields("fValue").value = peSiteForm.Fields("fValue").value & cSEPARATOR & fileInfo
            End If
          Else
            'File name
            peSiteForm.Fields("fValue").value = Mid(tmpStr, k, InStr(k, tmpStr, """") - k)
            l = InStrRev(peSiteForm.Fields("fValue").value, "\")
            If l > 0 Then peSiteForm.Fields("fValue").value = Mid(peSiteForm.Fields("fValue").value, l + 1)
            
            'Save file as stream
            If i - j > 0 Then
              'File name, type and size
              fileInfo = Trim(Mid(tmpStr, InStr(tmpStr, "Content-Type: ") + 14)) & cSEPARATOR & (i - j)
              
              ReDim file(i - j)
              CopyMemory file(0), bytes(j), i - j
              peSiteForm.Fields("fFile").AppendChunk file
              Erase file
            Else
              peSiteForm.Fields("fValue").value = ""
            End If
          
            If peSiteForm.Fields("fValue").value <> "" Then
              rs.AddNew
              rs.Fields("fSession").value = pASPSession.SessionID
              rs.Fields("fName").value = peSiteForm.Fields("fKey").value
              rs.Fields("fValue").value = peSiteForm.Fields("fValue").value
              rs.Fields("fTag").value = pCurrentContent
              rs.Fields("fModified").value = Now
              rs.Update
            Else: keep = False
            End If
          End If
        End If
        If keep Then peSiteForm.Update
        
        i = i + 2 + Len(delimiter)
      Loop While i > 0
      
      If Not rs.BOF Then rs.Update
    End If
    
    If Not rs Is Nothing Then
      rs.Close
      Set rs = Nothing
    End If
    
    ' Upload location
    peSiteForm.filter = "fFile <> '' and fFlag=0"
    While Not peSiteForm.EOF
      tmpStr = Replace(peSiteForm.Fields("fKey").value, "'", "''")
      peSiteForm.Fields("fFlag").value = 1
      peSiteForm.Update
      
      filename = eSiteForm("~" & peSiteForm.Fields("fKey").value)
        
      ' Write filename in peSiteForm and eSiteParameters
      peSiteForm.filter = "fKey='" & tmpStr & "'"
      peSiteForm.Fields("fValue").value = peSiteForm.Fields("fValue").value & cSEPARATOR & filename
      peSiteForm.Update
    
      Connect.Execute "UPDATE eSiteParameters SET fValue='" & Replace(filename, "'", "''") & "'" & _
        " WHERE fSession=" & pASPSession.SessionID & " AND fName='" & tmpStr & "'"
    
      peSiteForm.filter = "fFile <> '' and fFlag=0"
    Wend
    peSiteForm.filter = ""
  ElseIf reload <> 0 Then
    With Connect.Execute("SELECT fValue FROM eSiteParameters WHERE fName='" & key & "' AND fSession=" & IIf(Val(pContentLayout.Settings(eSetReload)) > 1, pContentLayout.Settings(eSetReload), pASPSession.SessionID) & " AND fTag=" & reload)
      If .EOF Then eSiteForm = fieldName Else eSiteForm = .Fields(0).value
    End With
  ElseIf Not peSiteForm Is Nothing Then
    flag = (peSiteForm.filter = "fKey='" & key & "'")
    
    peSiteForm.filter = "fKey='" & key & "'"
    If Not peSiteForm.EOF Then
      If peSiteForm.Fields("fFlag").value Then
        Dim fileAttrib As Variant
        fileAttrib = Split(peSiteForm.Fields(fieldName).value, cSEPARATOR)
        eSiteForm = fileAttrib(0)
        
        If Not flag And UBound(fileAttrib) = 3 Then
          If fileAttrib(1) <> "" Then
            pASPSession("eSiteFileName") = eSiteForm
            pASPSession("eSiteFileType") = fileAttrib(2)
            pASPSession("eSiteFileSize") = fileAttrib(3)
            
            fileAttrib(0) = Evaluate((fileAttrib(1)))
            fileAttrib(1) = ""
            
            peSiteForm.filter = "fKey='" & key & "'"
            peSiteForm.Fields(fieldName).value = Join(fileAttrib, cSEPARATOR)
            peSiteForm.Update
          
            eSiteForm = fileAttrib(0)
          End If
        End If
        Erase fileAttrib
      Else
        eSiteForm = peSiteForm.Fields(fieldName).value
      End If
    End If
    peSiteForm.filter = ""
  End If
End Function

'Determine the first occurance of pattern in a byte stream
Private Function InBytes(bytes() As Byte, pattern As String, Optional start As Long = 0) As Long
  Dim i As Long, compare() As Byte

  compare() = pattern

  For InBytes = start To UBound(bytes()) - Len(pattern)
    If bytes(InBytes) = compare(0) Then
      For i = 2 To UBound(compare) Step 2
        If bytes(InBytes + i / 2) <> compare(i) Then Exit For
      Next

      If i = UBound(compare) + 1 Then Exit Function
    End If
  Next
  InBytes = -1
End Function

Private Function ProcessAction()
  Dim action As Variant, specs As Variant, qs As Variant, actionQS As String, actionStr As String, tmpStr As String, i As Long, ptr As Long
  Dim rs As ADODB.Recordset, file() As Byte
  
  ProcessAction = ""
  
  pASPSession("eSitePresetFileName") = "" ' Session variable that can be used freely to preset a filename in action, see wrapUp

  eSiteForm 'Capture form data in connectionless record set
  
  If peSiteForm Is Nothing Then Exit Function
  
'  If Not IsVisible(-1, pCurrentContent) Then
'    pASPSession("eSiteErr") = eErrSessionExpired
'    pASPSession("eSiteErrDescription") = LoadErrString(eErrSessionExpired)
'
'    Set rs = Connect.Execute("SELECT eSiteViewPages.fTemplate AS fURI, fHomePage FROM eSiteViewPages, eSiteSites WHERE eSiteViewPages.fId = eSiteSites.fHomePage")
'    pASPResponse.Clear
'    If Not rs.EOF Then
'      pASPResponse.Redirect rs.Fields("fURI").value & "?*p=" & rs.Fields("fHomePage").value
'    End If
'    pASPResponse.End
'    Set rs = Nothing
'
'    Exit Function
'  End If
  
  pProcessPage = eSiteForm("*pp")

  'Handle table row selectors and bit fields (see checkbox)
  Dim ajax As Boolean
  ajax = False
  peSiteForm.MoveFirst
  Do While Not peSiteForm.EOF
    tmpStr = peSiteForm.Fields("fKey").value
    
    If Left(tmpStr, 4) = "*a;;" Then
      ProcessAction = pASPRequest.ServerVariables("URL") & "?"
      If (pASPRequest.QueryString("*r") = -1) Then
        ProcessAction = ProcessAction & ProcessRequest("*e" & eSiteForm("*i"), Mid(tmpStr, 5, Len(tmpStr) - 4))
        ProcessAction = Replace(ProcessAction, "&*r=-1", "&*r=" & eSiteForm("*i"))
      Else
        ProcessAction = ProcessAction & ProcessRequest("*e" & eSiteForm("*i"), Mid(tmpStr, 5, Len(tmpStr) - 6))
      End If
      Exit Function
    ElseIf tmpStr = "*aAJAX" Then 'Behavior: Image buttons in AJAX call do not return coordinates
      ajax = True
'    ElseIf tmpStr Like "*a; * ;.x" Then 'Image buttons return x and y coordinates
''      actionStr = eSiteForm(Mid(tmpStr, 4, Len(tmpStr) - 6))
''      actionQS = eSiteForm("*aQS" & Mid(tmpStr, 5, Len(tmpStr) - 8))
'      actionStr = eSiteForm(Extract(tmpStr, 2))
'      actionQS = eSiteForm("*aQS" & Trim(Extract(tmpStr, 2)))
'      Exit Do
    ElseIf Left(tmpStr, 3) = "*a;" Then
'      actionStr = eSiteForm (Mid(tmpStr, 4, Len(tmpStr) - 6))
      actionStr = eSiteForm(Extract(tmpStr, 2))
      actionQS = eSiteForm("*aQS" & Trim(Extract(tmpStr, 2)))
      Exit Do
    ElseIf tmpStr = "*aDef" Or Left(tmpStr, 4) = "*aQS" Then
    ElseIf Left(tmpStr, 2) = "*a" Then
      actionStr = eSiteForm(" " & Mid(tmpStr, 3) & " ")
      actionQS = eSiteForm("*aQS" & Mid(tmpStr, 3))
      Exit Do
    End If
    peSiteForm.MoveNext
  Loop

  'Account for semicolin escape \; sequence
  If actionStr = "" Then
    actionStr = DeCrypt(eSiteForm(Replace(eSiteForm("*aDef"), "+", " ")))
'    If ajax = True Then
'      actionQS = eSiteForm("*aQS" & Mid(tmpStr, 5, Len(tmpStr) - 6)) ' This I do not understand!
'    Else
      actionQS = eSiteForm("*aQS" & Extract(actionStr, 5) & "-1")
'    End If
  Else
    actionStr = DeCrypt(actionStr)
  End If
  
  action = Split(Replace(actionStr, "\;", cSPACER), ";")
  For i = 0 To UBound(action)
    action(i) = Replace(action(i), cSPACER, "\;")
  Next

  On Error GoTo handleError
  
  'Handle internal routines
  If action(eActionObject) = "esite" Then
    Select Case CLng(action(eActionRoutine))
      Case eButtonInsert, eButtonUpdate, eButtonDelete
        Evaluate Extract(Replace(actionStr, "\;", cSPACER), 6, True), flags:=CLng(action(eActionRoutine))
        GoSub wrapUp

        If pASPSession("eSiteErr") = "" Then
          pASPSession("eSiteErr") = 200
          pASPSession("eSiteErrDescription") = "Ok"
        End If
        
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
      
      Case eButtonDSLogon
        pASPSession("eSiteParameters") = ""

        If Not pASPSession("eSiteVerbose") Then On Error Resume Next
        Connect (action(eActionParameter)), Evaluate((action(eActionParameter + 1))), Evaluate((action(eActionParameter + 2)))
        GoSub wrapUp
        
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")

      Case eButtonSetPwd
        pASPSession("eSiteParameters") = ""

        If Not Connect.Execute("SELECT * FROM eSiteRelations WHERE fParentId=-4 and fChildId=" & peSiteLoginId).EOF Then
          If Evaluate((action(eActionParameter + 1))) = Evaluate((action(eActionParameter + 2))) Then
            tmpStr = Cipher(Evaluate((action(eActionParameter + 1))))
            If pASPSession("eSiteErr") = 0 Then
              Connect.Execute "UPDATE eSiteEntities SET" & _
                " fPassword='" & Replace(tmpStr, "'", "''") & "'," & _
                " fPwdChanged=" & Replace(CStr(CDbl(Now)), ",", ".") & _
                " WHERE fId=" & Evaluate((action(eActionParameter)))
              pASPSession("eSiteErr") = eErrPwdChanged
              pASPSession("eSiteErrDescription") = LoadErrString(eErrPwdChanged)
            End If
          Else
            pASPSession("eSiteErr") = eErrPwdNotIdentical
            pASPSession("eSiteErrDescription") = LoadErrString(eErrPwdNotIdentical)
          End If
        Else
            pASPSession("eSiteErr") = eErrNotAuthorized
            pASPSession("eSiteErrDescription") = LoadErrString(eErrNotAuthorized)
        End If
        GoSub wrapUp
        
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
      
      Case eButtonChangePwd
        pASPSession("eSiteParameters") = ""

        Set rs = Connect.Execute("SELECT fName, fPassword, fPwdHistory, fId FROM eSiteEntities WHERE fId=" & IIf(peSiteExpiredLoginId <> "", peSiteExpiredLoginId, peSiteLoginId))
        peSiteExpiredLoginId = ""
        
        If MyBool(Cipher(Evaluate((action(eActionParameter))), rs.Fields(1).value)) Then
          tmpStr = Evaluate((action(eActionParameter + 1)))
          If tmpStr = Evaluate((action(eActionParameter + 2))) Then
            tmpStr = Cipher(tmpStr)
            If MyBool(pASPApplication("eSitePwdComplex")) = 1 Then PasswordComplex tmpStr
            
            If pASPSession("eSiteErr") <> 0 Then
              'Not complex
            ElseIf InStr(rs.Fields("fPwdHistory").value & "", tmpStr) = 0 Or Not pASPApplication("eSitePwdHistory") Then
              specs = Split(rs.Fields("fPwdHistory").value & cSEPARATOR, cSEPARATOR)
              specs(UBound(specs)) = tmpStr
              If UBound(specs) >= 10 Then specs(0) = "" Else specs(0) = " " & specs(0)
              
              Connect.Execute "UPDATE eSiteEntities SET" & _
                " fPassword='" & Replace(tmpStr, "'", "''") & "'," & _
                " fPwdHistory='" & Replace(Mid(Join(specs, cSEPARATOR), 2), "'", "''") & "'," & _
                " fPwdChanged=" & Replace(CStr(CDbl(Now)), ",", ".") & _
                " WHERE fId=" & rs.Fields("fId").value
              Erase specs
              pASPSession("eSiteErr") = eErrPwdChanged
              pASPSession("eSiteErrDescription") = LoadErrString(eErrPwdChanged)
            Else
              pASPSession("eSiteErr") = eErrPwdSimilar
              pASPSession("eSiteErrDescription") = LoadErrString(eErrPwdSimilar)
            End If
          Else
            pASPSession("eSiteErr") = eErrPwdNotIdentical
            pASPSession("eSiteErrDescription") = LoadErrString(eErrPwdNotIdentical)
          End If
        Else
          pASPSession("eSiteErr") = eErrPwdIncorrect
          pASPSession("eSiteErrDescription") = LoadErrString(eErrPwdIncorrect)
        End If
        Set rs = Nothing
        GoSub wrapUp
        
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
        
      Case eButtonCheckPwd
        pASPSession("eSiteParameters") = ""

        If Evaluate((action(eActionParameter))) = "" Or Evaluate((action(eActionParameter + 1))) = "" Then
          pASPSession("eSiteCheckPwd") = False
        Else
          Set rs = Connect.Execute( _
            "SELECT fId FROM eSiteEntities WHERE" & _
            " fGroup=0 AND fDisabled=0 AND fName='" & Replace(Evaluate((action(eActionParameter))), "'", "''") & "' AND fPassword='" & Replace(Cipher(Evaluate((action(eActionParameter + 1)))), "'", "''") & "'")
          pASPSession("eSiteCheckPwd") = Not rs.EOF
          Set rs = Nothing
        End If
        GoSub wrapUp
        
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
        
      Case eButtonOSLogon
        pASPSession("eSiteParameters") = ""

        On Error Resume Next
        peSiteLoginId = -3
        pASPSession("eSiteLoginId") = peSiteLoginId
        pASPSession("eSiteLogin") = "Guest"
        pASPSession("eSiteLoginFullName") = Empty

        i = LogonUser(Evaluate((action(eActionParameter))), _
          Evaluate((action(eActionParameter) + 2)), _
          Evaluate((action(eActionParameter) + 1)), _
          LOGON32_LOGON_NETWORK, _
          LOGON32_PROVIDER_DEFAULT, _
          ptr)
        If i > 0 Then
          peSiteLoginId = 0
          pASPSession("eSiteLoginId") = peSiteLoginId
          pASPSession("eSiteLogin") = Evaluate((action(eActionParameter)))
          pASPSession("eSiteLoginFullName") = Empty
        End If
        
        GoSub wrapUp
        
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
    
      Case eButtonLogon
        pASPSession("eSiteParameters") = ""

'        pASPSession("eSiteErr") = 0
'        pASPSession("eSiteErrDescription") = ""
        
        peSiteLoginId = -3
        pASPSession("eSiteLoginId") = peSiteLoginId
        pASPSession("eSiteLogin") = "Guest"
        pASPSession("eSiteLoginFullName") = Empty
        
        If Not (action(eActionParameter) = "" And action(eActionParameter + 1) = "") Then
          If Evaluate((action(eActionParameter))) = "" And Evaluate((action(eActionParameter + 1))) = "" Then
            pASPResponse.Clear
            pASPSession.Abandon 'Logoff
            pASPResponse.End
          Else
            Connect.Execute "UPDATE eSiteEntities SET fPwdChanged=" & Replace(CStr(CDbl(Now)), ",", ".") & " WHERE fGroup=0 AND fPwdChanged is Null"
          
            Set rs = Connect.Execute( _
              "SELECT fId, fName, fFullName, fPwdChanged, fPassword FROM eSiteEntities WHERE" & _
              " fGroup=0 AND fDisabled=0 AND fName='" & Replace(Evaluate((action(eActionParameter))), "'", "''") & _
              "' AND (fPassword='' OR fPassword IS NULL OR fPassword='" & Replace(Cipher(Evaluate((action(eActionParameter + 1)))), "'", "''") & "')")
            
            If rs.EOF Then
              pASPSession("eSiteErr") = eErrIncorrectCredentials
              pASPSession("eSiteErrDescription") = LoadErrString(eErrIncorrectCredentials)
            Else
              peSiteExpiredLoginId = ""
              
              ' If the administrator password is NULL set it to the typed value
              If IsNull(rs.Fields("fPassword").value) Or rs.Fields("fPassword").value = "" Then
                If rs.Fields(0).value = -5 Then
                  Connect.Execute "UPDATE eSiteEntities SET fPwdChanged=" & Replace(CStr(CDbl(Now)), ",", ".") & ", fPassword='" & Replace(Cipher(Evaluate((action(eActionParameter + 1)))), "'", "''") & "' WHERE fId=-5"
                Else
                  pASPSession("eSiteErr") = eErrIncorrectCredentials
                  pASPSession("eSiteErrDescription") = LoadErrString(eErrIncorrectCredentials)
                End If
              ElseIf rs.Fields(0).value <> -5 And Val(pASPApplication("eSitePwdAge")) > 0 And CDbl(Now - Val(pASPApplication("eSitePwdAge"))) > rs.Fields("fPwdChanged").value Then
                pASPSession("eSiteErr") = eErrPwdExpired
                pASPSession("eSiteErrDescription") = LoadErrString(eErrPwdExpired)
                peSiteExpiredLoginId = rs.Fields(0).value
              End If

              If pASPSession("eSiteErr") = 0 Then
                peSiteLoginId = CLng(rs.Fields(0).value)
                pASPSession("eSiteLoginId") = peSiteLoginId
                pASPSession("eSiteLogin") = CStr(rs.Fields(1).value)
                pASPSession("eSiteLoginFullName") = CStr(rs.Fields(2).value)
              End If
            End If
          End If
        End If
        
        If (eSiteForm("eSiteLoginRemember") = "1" Or eSiteForm("eSiteLoginRemember") = "on") And peSiteLoginId <> -3 Then
          pASPResponse.Cookies(pASPRequest.ServerVariables("HTTP_HOST")) = Cipher(pASPRequest.ServerVariables("HTTP_HOST") & "!" & peSiteLoginId, , True) & " " & peSiteLoginId & "@" & Replace(CDbl(Now), ",", ".")
          pASPResponse.Cookies(pASPRequest.ServerVariables("HTTP_HOST")).Expires = Now + 365
        ElseIf eSiteForm("eSiteLoginRemember") = "" Then
          pASPResponse.Cookies(pASPRequest.ServerVariables("HTTP_HOST")) = ""
          pASPResponse.Cookies(pASPRequest.ServerVariables("HTTP_HOST")).Expires = Now - 1
        End If
        
        GoSub wrapUp
         
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
      
      Case eButtonFind
        actionStr = "&*a=" & eButtonFind 'Set search action
        
        For i = 1 To pASPRequest.QueryString.count
          If Asc(pASPRequest.QueryString.key(i)) <> &H2A Then
            actionStr = ProcessRequest(pASPRequest.QueryString.key(i), eSiteForm(pASPRequest.QueryString.key(i)), actionStr)
          End If
        Next
        
        peSiteForm.MoveFirst
        While Not peSiteForm.EOF
          If Left(peSiteForm.Fields("fKey").value, 2) Like "[*]s#*" Or Not (Asc(peSiteForm.Fields("fKey").value) = &H2A Or Asc(peSiteForm.Fields("fKey").value) = &H20) Then
            actionStr = ProcessRequest(peSiteForm.Fields("fKey").value, peSiteForm.Fields("fValue").value, actionStr)
          End If
          peSiteForm.MoveNext
        Wend
        GoSub wrapUp
         
        ProcessAction = action(eActionDestinationPage) & actionStr & IIf(actionQS <> "", "&" & actionQS, "")
      
      Case eButtonFilter
        actionStr = ProcessRequest("*p") 'Remove page argument
        actionStr = ProcessRequest("*a", eButtonFilter, actionStr) 'Set filter action
        
        For i = 1 To pASPRequest.QueryString.count
         If Asc(pASPRequest.QueryString.key(i)) <> &H2A Then
           If Not IsEmpty(eSiteForm(pASPRequest.QueryString.key(i))) Then
             actionStr = ProcessRequest(pASPRequest.QueryString.key(i), eSiteForm(pASPRequest.QueryString.key(i)), actionStr)
           End If
         End If
        Next
      
        peSiteForm.MoveFirst
        While Not peSiteForm.EOF
          If Left(peSiteForm.Fields("fKey").value, 2) = "*s" Or Not (Asc(peSiteForm.Fields("fKey").value) = &H2A Or Asc(peSiteForm.Fields("fKey").value) = &H20) Then
            actionStr = ProcessRequest(peSiteForm.Fields("fKey").value, peSiteForm.Fields("fValue").value, actionStr)
          End If
          peSiteForm.MoveNext
        Wend
        GoSub wrapUp
         
        ProcessAction = action(eActionDestinationPage) & IIf(Asc(actionStr) = 38, "", "&") & actionStr & IIf(actionQS <> "", "&" & actionQS, "")
      
      Case eButtonGo
        'Assign form field values to session variables
        peSiteForm.MoveFirst
        While Not peSiteForm.EOF
          If InStr(peSiteForm.Fields("fKey").value, "*") = 0 And InStr(" ~", Left(peSiteForm.Fields("fKey").value, 1)) = 0 Then pASPSession(peSiteForm.Fields("fKey").value) = peSiteForm.Fields("fValue").value
          peSiteForm.MoveNext
        Wend

        Evaluate Extract(Replace(actionStr, "\;", cSPACER), 6, True)
        GoSub wrapUp
         
        ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
        
    End Select
  Else 'Handle external routines
    Evaluate actionStr, ""

    GoSub wrapUp
     
    ProcessAction = action(eActionDestinationPage) & IIf(actionQS <> "", "&" & actionQS, "")
  End If

  Erase action
  Set peSiteForm = Nothing
  Exit Function

wrapUp:
  'Upload file
  If pASPSession("eSiteFileName") <> "~eSiteAutomaticDelete" Then
    peSiteForm.filter = "fFile <> ''"
    While Not peSiteForm.EOF
      specs = Split(peSiteForm.Fields("fValue").value, cSEPARATOR)
      
      pASPSession("eSiteFileName") = specs(0)
      pASPSession("eSiteFileType") = specs(2)
      pASPSession("eSiteFileSize") = specs(3)
      
      file = peSiteForm.Fields("fFile").GetChunk(specs(3))
      peSiteForm.Fields("fFile").value = "" 'Remove bytes!
      peSiteForm.Update
      
      If pASPSession("eSitePresetFileName") <> "" Then ' Name file with session variable for presetting filename
        pASPSession("eSiteFileName") = pASPSession("eSitePresetFileName")
      ElseIf specs(1) <> "" Then ' Name file
        pASPSession("eSiteFileName") = Evaluate((specs(1)))
      End If
      Erase specs
      
      If FileExists(pASPSession("eSiteFileName")) Then Kill pASPServer.MapPath(pASPSession("eSiteFileName"))
      If pASPSession("eSiteFileName") <> "" Then
        i = FreeFile
        Open pASPServer.MapPath(pASPSession("eSiteFileName")) For Binary Access Write As #i
        Put #i, , file
        Close #i
      End If
     
      file = ""
      peSiteForm.filter = "fFile <> ''"
    Wend
    peSiteForm.filter = ""
  Else
    pASPSession("eSiteFileName") = ""
    pASPSession("eSiteFileType") = ""
    pASPSession("eSiteFileSize") = ""
  End If
  
  'Determine URL parameters
  i = 0
  qs = Split(URLDecode(actionQS), cSEPARATOR)
  If UBound(qs) <> -1 Then
    For i = 0 To UBound(qs)
      actionQS = IIf(i = 0, "", actionQS & "&") & Extract((qs(i)), 1) & "=" & Evaluate(Extract((qs(i)), 2))
    Next
  End If

  'Handle refresh
  If pASPRequest.QueryString("*r") = "-1" Then
    If actionQS = "" And InStr(pASPRequest.QueryString, "*e" & eSiteForm("*i")) <> 0 Then
      actionQS = pASPRequest.QueryString
      actionQS = ProcessRequest("*e" & eSiteForm("*i"), "", actionQS)
    ElseIf actionQS = "" Then
      actionQS = "*r=" & eSiteForm("*i")
    End If
    If InStr(actionQS, "*r=-1") <> 0 Then
      actionQS = ProcessRequest("*r", eSiteForm("*i"), actionQS)
    ElseIf InStr(actionQS, "*r=") = 0 Then
      actionQS = ProcessRequest("*r", eSiteForm("*i"), actionQS)
    End If
  End If

  'Handle computed destination
  If Asc(action(eActionDestinationPage)) = 61 Then 'Asc("=") = 61
    tmpStr = Evaluate((action(eActionDestinationPage)))

    If IsNumeric(tmpStr) Or tmpStr = "" Then
      Set rs = peSiteConnections("esite").Execute("SELECT fTemplate, fid FROM eSitePages" & _
        " WHERE fId=" & Val(tmpStr) & " OR fId=" & Val(RequestQueryString("*p")) & _
        " ORDER BY 2 " & IIf(Val(tmpStr) > Val(RequestQueryString("*p")), "DESC", ""))
      If Not rs.EOF Then action(eActionDestinationPage) = rs.Fields(0).value & "?*p=" & rs.Fields(1).value
      Set rs = Nothing
    Else
      action(eActionDestinationPage) = tmpStr
    End If
  End If
  Return

handleError:
  Erase action
  
  Err.Raise Err.number, "eSite.WebPage", Err.description & "<br/>" & actionStr
End Function

Private Function URLDecode(sEncodedURL As String) As String
  Dim sT As String, i As Integer, j As Integer, buffer() As Byte
  
  ReDim buffer(Len(sEncodedURL))
  
  sEncodedURL = Replace(sEncodedURL, "%2540", "%40") ' Double encoding bug: @ -> %2540, this is a bad fix!
  sEncodedURL = Replace(sEncodedURL, "+", " ")
  j = 0
  For i = 1 To Len(sEncodedURL)
      sT = Mid(sEncodedURL, i, 1)
      If sT = "%" And i + 2 <= Len(sEncodedURL) Then
        buffer(j) = CInt("&H" & Mid(sEncodedURL, i + 1, 2))
        i = i + 2
      Else
        buffer(j) = AscB(sT)
      End If
      j = j + 1
  Next
  
  URLDecode = ConvertUtf8BytesToString(buffer, 0, j)
End Function

Private Function ProcessQueryValue(ByRef value As Variant, dataType As ADODB.DataTypeEnum, ByRef connection As ADODB.connection) As String
  ProcessQueryValue = "NULL"

  If Not IsNull(value) And value <> "" Then
    Select Case dataType
    Case adChar, adBSTR, adVarChar, adVarWChar, adWChar, adLongVarChar, adLongVarWChar
      ProcessQueryValue = "'" & Replace(value, "'", "''") & "'"

    Case adDate, adDBDate, adDBTime, adDBTimeStamp
      Select Case UCase(connection.Properties("DBMS Name"))
      Case "ORACLE"
        ProcessQueryValue = "#" & CDate(value) & "#" 'Format(value, "mm/dd/yyyy h:mm:ss AM/PM") & "#"
      Case "MICROSOFT SQL SERVER" 'Tested SQL Server 2000, 2005
'        ProcessQueryValue = "CONVERT(nvarchar(30), '" & Year(value) & "/" & Month(value) & "/" & Day(value) & " " & Hour(value) & ":" & Minute(value) & ":" & Second(value) & "', 112)"
        ProcessQueryValue = "CONVERT(nvarchar(30), '" & Right("000" & Year(value), 4) & "-" & Right("0" & Month(value), 2) & "-" & Right("0" & Day(value), 2) & " " & _
          Right("0" & Hour(value), 2) & ":" & Right("0" & Minute(value), 2) & ":" & Right("0" & Second(value), 2) & "', 120)"
        ProcessQueryValue = "'" & connection.Execute("SELECT " & ProcessQueryValue).Fields(0).value & "'"
      Case Else
         ProcessQueryValue = "#" & CDate(value) & "#"
      End Select

    Case adBoolean
      On Error Resume Next
      ProcessQueryValue = MyBool(value)
      If Err <> 0 Then ProcessQueryValue = IIf(value = "on" Or LCase(value) = "true", 1, 0)

    Case Else
      If Not IsNumeric(value) Then value = 1
      ProcessQueryValue = Replace(value, ",", ".")
    End Select
  End If
End Function

Public Property Let eSiteConnectionString(ByVal vNewValue As String)
  peSiteConnectionString = IIf(vNewValue = "", "esite", vNewValue)
  
  On Error Resume Next

  Dim cnn As ADODB.connection
  Set cnn = peSiteConnections("esite")
  If Err.number = 0 Then
    If cnn.State = adStateOpen Then cnn.Close
    Set cnn = Nothing
    peSiteConnections.Remove "esite"
  End If

  LoadVBScript True
'  eSiteForm
End Property


Private Sub Forms(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String, Parameters As String, Columns As Integer, Optional scrollTo As Long = 1)
  Dim r As Integer, buttons As String, tmpStr As String

  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  
  If rs.EOF Then
    If pContentLayout.Settings(eSetNoData) <> "" Then EmbedContent "eSiteNoData " & SetCSSClass("eSiteForm", cssClass), pContentLayout.Settings(eSetNoData)
    Exit Sub
  End If

  'Move to the appropriate record in the record set
  scrollTo = IIf(scrollTo < 1, 1, scrollTo)
  rs.Move (scrollTo - 1) * (pContentLayout.MaxRows * Columns)
  If rs.EOF Then rs.MoveFirst: scrollTo = 1
    
  pASPResponse.Write "<article" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteForm", cssClass) & "'>"

  SetupContent refid
  
  If Columns <> 101 Then
    If Columns = 1 Then
      pASPResponse.Write "<table style='border-collapse:collapse'><tbody>"
    Else
      pASPResponse.Write "<table style='width:100%; border-collapse:collapse'><tbody>"
    End If
  End If
  
  r = 0
  While Not rs.EOF And r < pContentLayout.MaxRows * Columns
    If Columns = 1 Then
      pASPResponse.Write "<tr><td>"
    ElseIf Columns = 101 Then
      pASPResponse.Write "<div class='eSiteFormTile'>"
    Else
      pASPResponse.Write IIf(r Mod Columns = 0, "<tr>", "") & "<td style='width:" & 100 / Columns & "%'>"
    End If
    
    buttons = Form(refid, cssClass, rs, "*", Parameters, False, r + 1)
    rs.MoveNext
    r = r + 1
    
    If Columns <> 101 Then
      pASPResponse.Write "</td>"
      If r Mod Columns = 0 Then pASPResponse.Write "</tr>"
    Else
      pASPResponse.Write "</div>"
    End If
  Wend
  If Columns <> 101 Then pASPResponse.Write "</tbody></table>"

  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  
  ScrollLinks refid, rs, (pContentLayout.MaxRows * Columns), MyBool(scrollTo = 1), scrollTo
  
  pASPResponse.Write "</div></div></article>"
End Sub

Private Function FormatField(Expression As Variant, formatting As String, fldType As ADODB.DataTypeEnum) As String
  FormatField = Expression & ""
  
  If FormatField = "" Then Exit Function
  
  formatting = Split(formatting & "|", "|")(0)
  
  If formatting = "" Then
    Select Case fldType
    Case adDate, adDBDate, adDBTime, adDBTimeStamp, adFileTime
      If IsDate(Expression) Then
        FormatField = LocalizeDate((Expression), GetThreadLocale, pASPSession.LCID)
      End If

    Case adBSTR, adChar, adLongVarChar, adLongVarWChar, adVarChar, adVarWChar, adWChar

    Case adArray, adChapter, adEmpty, adError, adGUID, adIDispatch, adIUnknown, adPropVariant, adUserDefined

    Case Else 'Numeric
      If IsNumeric(Expression) Then
        FormatField = Replace(FormatField, LocalizeInfo(GetThreadLocale, LOCALE_SDECIMAL), Chr(1))
        FormatField = Replace(FormatField, LocalizeInfo(GetThreadLocale, LOCALE_STHOUSAND), LocalizeInfo(pASPSession.LCID, LOCALE_STHOUSAND))
        FormatField = Replace(FormatField, Chr(1), LocalizeInfo(pASPSession.LCID, LOCALE_SDECIMAL))
      ElseIf IsDate(Expression) Then
        FormatField = LocalizeDate((Expression), GetThreadLocale, pASPSession.LCID)
      End If
    End Select
  Else
    Select Case fldType
    Case adDate, adDBDate, adDBTime, adDBTimeStamp, adFileTime
      If IsDate(Expression) Then
        FormatField = LocalizeInfo(pASPSession.LCID, 0, CDate(Expression), formatting)
      End If
    Case adBSTR, adChar, adLongVarChar, adLongVarWChar, adVarChar, adVarWChar, adWChar
      FormatField = format(Expression, formatting)
    Case adArray, adChapter, adEmpty, adError, adGUID, adIDispatch, adIUnknown, adPropVariant, adUserDefined

    Case Else 'Numeric
      If IsNumeric(Expression) Then
        Expression = CDbl(Expression)
        FormatField = format(Expression, formatting)
  
        FormatField = Replace(FormatField, LocalizeInfo(GetThreadLocale, LOCALE_SDECIMAL), Chr(1))
        FormatField = Replace(FormatField, LocalizeInfo(GetThreadLocale, LOCALE_STHOUSAND), LocalizeInfo(pASPSession.LCID, LOCALE_STHOUSAND))
        FormatField = Replace(FormatField, Chr(1), LocalizeInfo(pASPSession.LCID, LOCALE_SDECIMAL))
      ElseIf IsDate(Expression) Then
        FormatField = LocalizeInfo(pASPSession.LCID, 0, CDate(Expression), formatting)
      End If
    End Select
  End If
End Function

Private Sub Class_Initialize()
  Dim wshShell As Object
  
  App.StartLogging App.path & "\esite.log", vbLogToNT
  eSiteIsKeyLess = False
  
  'Reference intrinsic ASP objects
  Set pASPRequest = GetObjectContext("Request")
  Set pASPResponse = GetObjectContext("Response")
  Set pASPServer = GetObjectContext("Server")
  Set pASPSession = GetObjectContext("Session")
  Set pASPApplication = GetObjectContext("Application")
  
  peSiteConnectionString = "esite" 'Default DSN

  'Retrieve Serial Number from HKEY_LOCAL_MACHINE
  On Error Resume Next
  Set wshShell = CreateObject("WScript.Shell")
  If wshShell Is Nothing Then
    App.LogEvent "Unable to create 'WScript.Shell': not available on this machine or incorrectly registered.", vbLogEventTypeError
  Else
    eSiteSN = wshShell.RegRead("HKLM\SOFTWARE\KeyVisions\eSite\SN")
    Set wshShell = Nothing
  End If

  pASPSession.CodePage = 65001 'UTF-8
  Set peSiteConnections = New Collection
  Set pSecured = New Collection
  pLoginRemember = False
  
  pASPSession("eSiteErr") = 0
  pASPSession("eSiteErrDescription") = ""
  
  pASPSession("eSiteManage") = False
  pASPSession("eSiteVerbose") = False
  peSiteLoginId = -3
  peSiteExpiredLoginId = ""
  pASPSession("eSiteLoginId") = peSiteLoginId
  pASPSession("eSiteLogin") = "Guest"
  pASPSession("eSiteLoginFullName") = Empty
  pASPSession("eSiteSessionID") = pASPSession.SessionID
  
  If IsEmpty(pASPApplication("eSitePwdHistory")) Then pASPApplication("eSitePwdHistory") = False  'Enforce password history
  If IsEmpty(pASPApplication("eSitePwdAge")) Then pASPApplication("eSitePwdAge") = 0 'Days before password expires
  If IsEmpty(pASPApplication("eSitePwdComplex")) Then pASPApplication("eSitePwdComplex") = False 'Enforce complexity
  If IsEmpty(pASPApplication("eSitePwdCipher")) Then pASPApplication("eSitePwdCipher") = False 'Cipher password
  
  If IsEmpty(pASPApplication("eSiteShowFormButtons")) Then pASPApplication("eSiteShowFormButtons") = False 'Always show editing form buttons
  If IsEmpty(pASPApplication("eSiteAuthorizedLinks")) Then pASPApplication("eSiteAuthorizedLinks") = False ' Do not show links to pages that the current user is not authorized
  If IsEmpty(pASPApplication("eSiteSetInputType")) Then pASPApplication("eSiteSetInputType") = True ' Set HTML5 input type based on field type
'  If IsEmpty(pASPApplication("eSitePreloadFilename")) Then pASPApplication("eSitePreloadFilename") = True 'Compute an uploaded filename before calling the button action

  pASPApplication("eSiteEngine") = App.Revision

  Set pScript = New MSScriptControl.ScriptControl
  If pScript Is Nothing Then App.LogEvent "Unable to create 'MSScriptControl.ScriptControl': not available on this machine or incorrectly registered.", vbLogEventTypeError

  pURL = IIf(pASPRequest.ServerVariables("HTTPS") = "off", "http://", "https://") & _
    pASPRequest.ServerVariables("HTTP_HOST")

  esite = True
End Sub

Private Sub Class_Terminate()
  Dim itm As Variant

  While pSecured.count > 0
    pSecured.Remove 1
  Wend
  Set pSecured = Nothing

  Set pASPRequest = Nothing
  Set pASPResponse = Nothing
  Set pASPServer = Nothing
  Set pASPSession = Nothing
  Set pASPApplication = Nothing

  For Each itm In peSiteConnections
    If itm.State = adStateOpen Then itm.Close
    Set itm = Nothing
  Next itm
  Set peSiteConnections = Nothing

  Set peSiteForm = Nothing

  Erase pContentLayout.LayoutType
  Erase pContentLayout.Attributes
  Erase pContentLayout.RowAttributes
  Erase pContentLayout.Special
  Erase pContentLayout.Param
End Sub

Private Sub ParseSettings(text As String)
  Dim s As Integer, c As Long, q As Long, token As String, i As Integer, esc As Boolean

  Erase pContentLayout.Settings
  
  text = Replace(text, vbCrLf, " ")
  
  pContentLayout.Settings(eSettings) = text
  text = text & " "

  esc = False
  s = -1
  For i = 1 To Len(text)
    c = Asc(Mid(text, i, 1))
    
    If s > 0 And q <> &H0 And c = &H5C Then 'Esc character \ inside quotes
      If Asc(Mid(text, i + 1, 1)) = &H22 Or Asc(Mid(text, i + 1, 1)) = &H27 Then
        i = i + 1
        esc = True
      End If
      c = Asc(Mid(text, i, 1))
    End If

    If s = -1 And (c <> &H20 And c <> &H3D) Then '<space> and =
      token = token & Chr(c)
    ElseIf s = -1 And c = &H20 Then '<space>
      s = -3
    ElseIf (s = -1 Or s = -3) And c = &H3D Then '=
      s = -2
    ElseIf s = -2 And (c = &H22 Or c = &H27) And q = &H0 Then '<quotes>
      q = c
    ElseIf (s = -2 Or s = -3) And (c <> &H20 Or q <> &H0) Then
      token = Switch(token = "error", eSetErr, _
       token = "caption", eSetCaption, _
       token = "frame", eSetFrame, _
       token = "short", eSetShort, _
       token = "cols", eSetCols, _
       token = "rows", eSetRows, _
       token = "rownumber", eSetRowNumber, _
       token = "nodata", eSetNoData, token = "header", eSetHeader, token = "footer", eSetFooter, _
       token = "disabled", eSetDisabled, token = "enabled", eSetEnabled, _
       token = "visible", eSetVisible, _
       token = "period", eSetMode, token = "mode", eSetMode, _
       token = "break", eSetBreak, _
       token = "key", eSetKey, _
       token = "image", eSetImage, _
       token = "attributes", eSetAttributes, _
       token = "transpose", eSetTranspose, _
       token = "grid", eSetGrid, _
       token = "pages", eSetPages, _
       token = "reload", eSetReload, token = "live", eSetLive, _
       token = "collapsible", eSetCollapsible, _
       token = "id", eSetId, _
       token = "refresh", eSetRefresh, _
       token = "form", eSetForm, _
       token = "", -2, True, -1)
      If token = "-1" Then
        GoTo syntaxError
      ElseIf token = "-2" Then
        s = -1
        token = Chr(c)
      ElseIf s = -3 Then
        pContentLayout.Settings(CInt(token)) = "true"
        s = -1
        token = Chr(c)
      Else
        s = CInt(token)
        pContentLayout.Settings(s) = ""
      End If
    ElseIf s >= 0 And (c = &H20 And q = &H0) Then
      If pContentLayout.Settings(s) = "" Then pContentLayout.Settings(s) = "true"
      s = -1
      token = ""
    End If

    If s >= 0 And c = q And Not esc Then
      If Asc(Mid(text, i + 1, 1)) = q Then
        i = i + 1
      Else
        q = &H0
        s = -1
        token = ""
      End If
    End If

    If s >= 0 And c <> &H0 Then pContentLayout.Settings(s) = pContentLayout.Settings(s) & Chr(c)
    
    esc = False
  Next i

  If s >= 0 And q <> &H0 Then
    GoTo syntaxError
  ElseIf s = -1 Or s = -3 Then
    s = Switch(token = "error", eSetErr, _
     token = "caption", eSetCaption, _
     token = "frame", eSetFrame, _
     token = "short", eSetShort, _
     token = "cols", eSetCols, _
     token = "rows", eSetRows, _
     token = "rownumber", eSetRowNumber, _
     token = "nodata", eSetNoData, token = "header", eSetHeader, token = "footer", eSetFooter, _
     token = "disabled", eSetDisabled, token = "enabled", eSetEnabled, _
     token = "visible", eSetVisible, _
     token = "period", eSetMode, token = "mode", eSetMode, _
     token = "break", eSetBreak, _
     token = "key", eSetKey, _
     token = "image", eSetImage, _
     token = "attributes", eSetAttributes, _
     token = "transpose", eSetTranspose, _
     token = "grid", eSetGrid, _
     token = "pages", eSetPages, _
     token = "reload", eSetReload, token = "live", eSetLive, _
     token = "collapsible", eSetCollapsible, _
     token = "id", eSetId, _
     token = "refresh", eSetRefresh, _
     token = "form", eSetForm, _
     token = "", -2, True, -1)
    If s = -1 Then
      GoTo syntaxError
    ElseIf s <> -2 Then
      pContentLayout.Settings(s) = "true"
    End If
  End If

  'Potentially need to evaluate: eSetVisible not included handled by IsVisible
  For i = 1 To eSetVisible - 1
    If pContentLayout.Settings(i) <> "" Then
      pContentLayout.Settings(i) = Evaluate(pContentLayout.Settings(i))
    End If
  Next

  'Verify
  pContentLayout.Settings(eSetImage) = Replace(pContentLayout.Settings(eSetImage), "\", "/")
  
  If IsNumeric(pContentLayout.Settings(eSetRows)) Then
    pContentLayout.MaxRows = CLng(pContentLayout.Settings(eSetRows))
    If pContentLayout.MaxRows <= 0 Then pContentLayout.MaxRows = 25
  Else
    pContentLayout.MaxRows = 25
  End If

  pContentLayout.Settings(eSetRowNumber) = MyBool(pContentLayout.Settings(eSetRowNumber))

  token = pContentLayout.Settings(eSetMode)
    
  ' Graph content
  If pCurrentRenderAs = eRenderAsGraph Then
    pContentLayout.Settings(eSetMode) = Switch(token = "" Or token = "line", "3", token = "histogram", "2", token = "pie", "1", True, "")
  Else
    ' Calendar content
    pContentLayout.Settings(eSetMode) = Switch(token = "" Or token = "month", "3", token = "week", "2", token = "day", "1", token Like "day:##-##", "1:" & Right(token, 5), True, "")
  End If
  
  If pContentLayout.Settings(eSetMode) = "" Then GoTo syntaxError

  If IsNumeric(pContentLayout.Settings(eSetCols)) Then
    c = pContentLayout.Settings(eSetCols)
    If c < 2 Or c > 100 Then c = 1
    pContentLayout.Settings(eSetCols) = CStr(c)
  ElseIf pContentLayout.Settings(eSetCols) = "*" Then
    pContentLayout.Settings(eSetCols) = 101
  Else
    pContentLayout.Settings(eSetCols) = ""
  End If

  If IsNumeric(pContentLayout.Settings(eSetErr)) Then
    pContentLayout.Settings(eSetErr) = LocalizedText(CLng(pContentLayout.Settings(eSetErr)))
  End If
  
  pContentLayout.Settings(eSetGrid) = MyBool(pContentLayout.Settings(eSetGrid))
  
  i = Val(pContentLayout.Settings(eSetPages))
  If i < 2 Or i > 20 Then pContentLayout.Settings(eSetPages) = "5"
  
  If pContentLayout.Settings(eSetDisabled) = "" Then pContentLayout.Settings(eSetDisabled) = False
  If pContentLayout.Settings(eSetEnabled) <> "" Then pContentLayout.Settings(eSetDisabled) = Not CBool(MyBool(pContentLayout.Settings(eSetEnabled)))
  
  If pContentLayout.Settings(eSetId) = "" Then pContentLayout.Settings(eSetId) = pCurrentContent
  
  If MyBool(pContentLayout.Settings(eSetReload)) = 0 And IsNumeric(pCurrentContent) Then
    Connect.Execute "DELETE FROM eSiteParameters WHERE fSession=" & pASPSession.SessionID & " and fTag=" & pCurrentContent
  End If
  
  If pContentLayout.Settings(eSetRefresh) = "" Then pContentLayout.Settings(eSetRefresh) = False
  
  If MyBool(pContentLayout.Settings(eSetLive)) Then
    pContentLayout.Settings(eSetLive) = " data-live='" & pContentLayout.Settings(eSetLive) & "'"
  Else
    pContentLayout.Settings(eSetLive) = ""
  End If
  Exit Sub

syntaxError:
  Erase pContentLayout.Settings

  Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", _
   LoadErrString(eErrStringSyntax) & ": " & Left(text, i - 2) & "..."
End Sub

Private Function RunStoredProcedure(cnn As ADODB.connection, procedure As String, action As Variant) As Boolean
  Dim i As Integer, j As Integer, cmd As ADODB.Command, itm As ADODB.Parameter, parameterSet As String, Param As String, rsValue As Variant

  On Error GoTo handleError

  Set cmd = New ADODB.Command
  If cmd Is Nothing Then App.LogEvent "Unable to create 'ADODB.Command': not available on this machine or incorrectly registered.", vbLogEventTypeError
  cmd.ActiveConnection = cnn
  cmd.CommandText = procedure
  cmd.CommandType = adCmdStoredProc
  cmd.Parameters.refresh

  If cmd.Parameters.count = 0 Then
    Set cmd = Nothing
    Exit Function
  End If

  'Initialize parameters
  j = 0
  On Error Resume Next
  For i = 0 To cmd.Parameters.count - 1
    Set itm = cmd.Parameters(i)
    If itm.Direction = adParamInput Or itm.Direction = adParamInputOutput Then
      
      If eActionParameter + j > UBound(action) Then Err.Raise 450  'Wrong number of arguments
      
      itm.value = ExpParse((action(eActionParameter + j)), "")
      itm.Size = -1
      If Err.number <> 0 Then
        itm.value = Null
        Err.Clear
      End If
      
      parameterSet = parameterSet & ", " & itm.value
      
      j = j + 1
    End If
  Next i
  On Error GoTo handleError

  cmd.Execute

  'Get output parameters
  j = 0
  For Each itm In cmd.Parameters
    If itm.Direction = adParamReturnValue Then
      pASPSession(procedure) = itm.value
      j = j - 1
    ElseIf itm.Direction = adParamOutput Or itm.Direction = adParamInputOutput Then
      Param = Replace(Trim(action(eActionParameter + j)), "@", "")
      pASPSession(Param) = itm.value
    End If
    j = j + 1
  Next itm

  RunStoredProcedure = True

  Set cmd = Nothing
  
'  pASPSession("eSiteErr") = 0
'  pASPSession("eSiteErrDescription") = ""
  Exit Function

handleError:
  pASPSession("eSiteErr") = Err.number
  pASPSession("eSiteErrDescription") = Err.description
  
  Set cmd = Nothing

  Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", _
   "'" & cnn.DefaultDatabase & "." & procedure & "(" & Mid(parameterSet, 3) & ")' " & Err.description
End Function


'TLI library not supported my Microsoft
Private Sub RunObjectMethod(action As Variant)
  Dim i As Integer, j As Integer
  Dim TLI As TLIApplication, obj As Object, interface As InterfaceInfo
  Dim args() As Variant, Param As String, parameterSet As String, rsValue As Variant

  On Error GoTo handleError

  Set TLI = CreateObject("TLI.TLIApplication")
  If TLI Is Nothing Then App.LogEvent "Unable to create 'TLI.TLIApplication': not available on this machine or incorrectly registered.", vbLogEventTypeError
  Set obj = CreateObject((action(eActionObject)))
  If obj Is Nothing Then App.LogEvent "Unable to create '" & action(eActionObject) & "': not available on this machine or incorrectly registered.", vbLogEventTypeError
  Set interface = TLI.InterfaceInfoFromObject(obj)

  With interface.Members
    For i = 1 To .count
      If .Item(i).InvokeKind = INVOKE_FUNC Then
        If LCase(.Item(i).Name) = LCase(action(eActionRoutine)) Then
          ReDim args(1 To .Item(i).Parameters.count)
          
          If UBound(args) <> UBound(action) - eActionParameter + 1 Then Err.Raise 450  'Wrong number of arguments
          
          For j = 1 To UBound(args)
            args(UBound(args) - j + 1) = ExpParse(eSiteForm(Mid(Param, 3)), "")
          Next j

          If .Item(i).ReturnType = VT_VOID Then
            TLI.InvokeHookArraySub obj, (action(eActionRoutine)), INVOKE_FUNC, args
          Else
            pASPSession((action(eActionRoutine))) = TLI.InvokeHookArray(obj, (action(eActionRoutine)), INVOKE_FUNC, args)
          End If

          Exit For
        End If
      End If
    Next i
    
    If i > .count Then Err.Raise 438 'Object doesn't support this property or method
    
  End With

  Erase args
  Set interface = Nothing
  Set obj = Nothing
  Set TLI = Nothing

'  pASPSession("eSiteErr") = 0
'  pASPSession("eSiteErrDescription") = ""
  Exit Sub

handleError:
  pASPSession("eSiteErr") = Err.number
  pASPSession("eSiteErrDescription") = Err.description
  
  If TypeName(args) = "Variant()" Then parameterSet = Join(args, ", "): Erase args
  
  Set interface = Nothing
  Set obj = Nothing
  Set TLI = Nothing

  Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", _
   "'" & (action(eActionObject)) & "." & (action(eActionRoutine)) & "(" & parameterSet & ")' " & Err.description
End Sub

Public Property Get eSiteConnectionString() As String
  eSiteConnectionString = peSiteConnectionString
End Property

Private Sub Calendar(refid As Long, rs As ADODB.Recordset, currentDay As Date, mode As Integer, short As Boolean)
  Dim i As Integer, c As Integer, tmpStr As String, j As Integer
  
  Select Case mode
  Case 1 'Day
    'Filter record set
    If Not rs Is Nothing Then
      rs.filter = rs.Fields(0).Name & " >= " & ProcessQueryValue(currentDay, adDate, rs.ActiveConnection) & " AND " & rs.Fields(0).Name & " < " & ProcessQueryValue(currentDay + 1, adDate, rs.ActiveConnection)
    End If
  
    ' Show partial day, example, day:09-17
    Dim sh As Integer, eh As Integer
    tmpStr = pContentLayout.Settings(eSetMode)
    If IsNumeric(Mid(tmpStr, 3, 2)) Then sh = CInt(Mid(tmpStr, 3, 2)) Else sh = 0
    If IsNumeric(Mid(tmpStr, 6, 2)) Then eh = CInt(Mid(tmpStr, 6, 2)) Else eh = 23
    If sh >= eh Or sh > 23 Or eh > 23 Then sh = 0: eh = 23
  
    pASPResponse.Write "<table><caption>" & LocalizeInfo(pASPSession.LCID, LOCALE_SLONGDATE, currentDay) & "</caption><tbody>"
    For i = sh To eh
      pASPSession("eSiteCurrent") = LocalizeDate(currentDay + i / 24#, GetThreadLocale, pASPSession.LCID)
      
      'CSS class setup
      If pContentLayout.RowAttributes(0) = "" Then
        If Hour(Time) = i Then tmpStr = "class='eSiteNow'" Else tmpStr = "class='eSiteIn'"
      Else
        tmpStr = Evaluate(pContentLayout.RowAttributes(0))
      End If
      
      pASPResponse.Write "<tr><th style='width:1%;white-space:nowrap'>"
      If pContentLayout.LayoutType(1) = eLayoutTypeAnchor Then
        pASPResponse.Write RenderRecord(refid, Nothing, eRenderAsCalendar)
      Else
        pASPResponse.Write LocalizeInfo(pASPSession.LCID, LOCALE_STIMEFORMAT, i / 24#)
      End If
      pASPResponse.Write "</th><td " & tmpStr & " style='width:99%'>"

      If Not rs Is Nothing Then
        j = 0
        Do Until rs.EOF
          If Hour(rs.Fields(0).value) <> i Then Exit Do
          pASPResponse.Write RenderRecord(refid, rs, eRenderAsCalendar, j)
          j = j + 1
          rs.MoveNext
        Loop
      End If

      pASPResponse.Write "&#160;</td></tr>"
    Next i
    pASPResponse.Write "</tbody></table>"
    currentDay = currentDay + 1

  Case 2 'Week
    currentDay = currentDay - Weekday(currentDay, CInt(LocalizeInfo(pASPSession.LCID, LOCALE_IFIRSTDAYOFWEEK)) + 1) + 1
    
    'Filter record set
    If Not rs Is Nothing Then
      rs.filter = rs.Fields(0).Name & " >= " & ProcessQueryValue(currentDay, adDate, rs.ActiveConnection) & " AND " & rs.Fields(0).Name & " < " & ProcessQueryValue(currentDay + 6, adDate, rs.ActiveConnection)
    End If
    
    pASPResponse.Write "<table><caption>" & LocalizeInfo(pASPSession.LCID, LOCALE_SYEARMONTH, currentDay) & "</caption><tbody>"
    For i = 1 To 7
      pASPSession("eSiteCurrent") = LocalizeDate((currentDay), GetThreadLocale, pASPSession.LCID)
      
      'CSS class setup
      If Weekday(currentDay) = vbSunday Or Weekday(currentDay) = vbSaturday Then tmpStr = "eSiteWeekend" Else tmpStr = ""
      
      If pContentLayout.RowAttributes(0) = "" Then
        If Date = currentDay Then
          tmpStr = "class='eSiteNow " & tmpStr & "'"
        Else
          tmpStr = "class='eSiteIn " & tmpStr & "'"
        End If
      Else
        tmpStr = Evaluate(pContentLayout.RowAttributes(0))
      End If
      
      pASPResponse.Write "<tr " & tmpStr & "><th style='width:1%;white-space:nowrap'>" & LocalizeInfo(pASPSession.LCID, 0, currentDay, IIf(short, "ddd", "dddd")) & "</th><th style='width:1%;white-space:nowrap'>"
      If pContentLayout.LayoutType(1) = eLayoutTypeAnchor Then
        pASPResponse.Write RenderRecord(refid, Nothing, eRenderAsCalendar)
      Else
        pASPResponse.Write Day(currentDay)
      End If
      pASPResponse.Write "</th><td " & tmpStr & " style='width:98%'>"

      If Not rs Is Nothing Then
        j = 0
        Do Until rs.EOF
          If Weekday(rs.Fields(0).value, CInt(LocalizeInfo(pASPSession.LCID, LOCALE_IFIRSTDAYOFWEEK)) + 1) <> i Then Exit Do
          pASPResponse.Write RenderRecord(refid, rs, eRenderAsCalendar, j)
          j = j + 1
          rs.MoveNext
        Loop
      End If

      pASPResponse.Write "&#160;</td></tr>"

      currentDay = currentDay + 1
    Next i
    pASPResponse.Write "</tbody></table>"

  Case 3 'Month
    pASPResponse.Write "<table><caption>" & LocalizeInfo(pASPSession.LCID, LOCALE_SYEARMONTH, currentDay) & "</caption><tbody><tr>"

    currentDay = DateSerial(Year(currentDay), Month(currentDay), 1)
    currentDay = currentDay - Weekday(currentDay, CInt(LocalizeInfo(pASPSession.LCID, LOCALE_IFIRSTDAYOFWEEK)) + 1) + 1
    For i = 0 To 6
      If Weekday(currentDay + i) = vbSunday Or Weekday(currentDay + i) = vbSaturday Then tmpStr = "class='eSiteWeekend'" Else tmpStr = ""
      pASPResponse.Write "<th " & tmpStr & " style='width:14.3%'>" & LocalizeInfo(pASPSession.LCID, 0, currentDay + i, IIf(short, "ddd", "dddd")) & "</th>"
    Next i
    pASPResponse.Write "</tr>"
    
    'Filter record set
    If Not rs Is Nothing Then
      rs.filter = rs.Fields(0).Name & " >= " & ProcessQueryValue(currentDay, adDate, rs.ActiveConnection) & " AND " & rs.Fields(0).Name & " < " & ProcessQueryValue(currentDay + 42, adDate, rs.ActiveConnection)
    End If
    
    For i = 1 To 6
      pASPResponse.Write "<tr>"
      For c = 0 To 6
        pASPSession("eSiteCurrent") = LocalizeDate((currentDay), GetThreadLocale, pASPSession.LCID)
        
        'CSS class setup
        If Weekday(currentDay) = vbSunday Or Weekday(currentDay) = vbSaturday Then tmpStr = "eSiteWeekend" Else tmpStr = ""
        
        If (i = 1 And Day(currentDay) > 7) Or (i > 3 And Day(currentDay) < 15) Then
          tmpStr = "class='eSiteOut " & tmpStr & "'"
        ElseIf pContentLayout.RowAttributes(0) = "" Then
          If Date = currentDay Then
            tmpStr = "class='eSiteNow " & tmpStr & "'"
          Else
            tmpStr = "class='eSiteIn " & tmpStr & "'"
          End If
        Else
          tmpStr = Evaluate(pContentLayout.RowAttributes(0))
        End If
        
        If pContentLayout.LayoutType(1) = eLayoutTypeAnchor Then
          pASPResponse.Write "<td " & tmpStr & ">"
          pASPResponse.Write RenderRecord(refid, Nothing, eRenderAsCalendar)
        Else
          pASPResponse.Write "<td " & tmpStr & "><div class='eSiteCalendarDay'>" & Day(currentDay) & "</div>"
        End If

        If Not rs Is Nothing Then
'          pASPResponse.Write "<br/>"
          j = 0
          Do Until rs.EOF
            If CDate(Fix(rs.Fields(0).value)) <> currentDay Then Exit Do
            pASPResponse.Write RenderRecord(refid, rs, eRenderAsCalendar, j)
            j = j + 1
            rs.MoveNext
          Loop
        End If

        pASPResponse.Write "</td>"
        currentDay = currentDay + 1
      Next c
      pASPResponse.Write "</tr>"
    Next i
    pASPResponse.Write "</tbody></table>"
  End Select
End Sub

'Renders the active record with layouts without any interaction
Private Function RenderRecord(refid As Long, rs As ADODB.Recordset, renderas As RenderAsEnum, Optional counter As Integer) As String
  Static lastPage As Long, lastAnchor As String
  Dim i As Integer, j As Integer, c As Integer, o As Integer, itm As Variant
  Dim activeType As LayoutTypeEnum, strAnchor As String, image As String
  Dim fldValue As Variant, fldName As String, fldType As ADODB.DataTypeEnum, alias As String
  Dim arg As String, tmpStr As String, tmpAttributes As String
  Dim tmpRS As ADODB.Recordset, swapRS As ADODB.Recordset
  Dim result As String, button As String, buttons As Integer, buttonName As String

  On Error GoTo handleError
  
  activeType = eLayoutTypeNone
  buttons = 0
  button = ""
  
  If MyBool(pContentLayout.Settings(eSetDisabled)) = 1 Then pContentLayout.FormButtons = 0
  
  If pContentLayout.FormButtons <> 0 Then
    RenderRecord = "<form id='SF" & refid & "-" & counter & "' " & _
      "method='post'" & IIf(MyBool(pContentLayout.Settings(eSetRefresh)), " class='eSiteRefreshable' ", "") & _
      "action='" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*r", "", RequestQueryString) & "' enctype='multipart/form-data;accept-charset=UTF-8'>" & _
      "<input type='hidden' name='*i' value='" & refid & "'/>"
    If MyBool(pContentLayout.Settings(eSetRefresh)) Then
      RenderRecord = RenderRecord & "<input type='hidden' name='*aAJAX' value='1'/>"
    End If
  End If
  
  While i < pContentLayout.Elements
    If Not rs Is Nothing And Not rs Is pRS Then Set swapRS = pRS: Set pRS = rs
    
    fldValue = ""
    fldName = "Fld" & refid & "_" & c
    fldType = -1
  
    If rs Is Nothing Then
      If renderas = eRenderAsCalendar And c = 0 Then
        fldValue = LocalizeDate(pASPSession("eSiteCurrent"), pASPSession.LCID, GetThreadLocale)
        fldName = "date"
        fldType = adDate
      End If
    ElseIf c < rs.Fields.count Then
      fldName = rs.Fields(c).Name
      fldType = rs.Fields(c).Type
      
      Select Case fldType
      Case adDate, adDBDate, adDBTime, adDBTimeStamp
        If Not IsNull(rs.Fields(c).value) Then fldValue = rs.Fields(c).value Else fldValue = ""
      Case Else
        fldValue = rs.Fields(c).value & ""
      End Select
    End If

    If i = pContentLayout.Elements Then i = pContentLayout.Elements - 1
    
    tmpAttributes = Evaluate(pContentLayout.Attributes(i))
    tmpStr = pContentLayout.Param(i)

    If button <> "" And pContentLayout.LayoutType(i) <> eLayoutTypeParameter Then
      If pContentLayout.FormButtons <> 0 Then
        RenderRecord = RenderRecord & button
        If arg <> "" Then RenderRecord = RenderRecord & "<input type='hidden' name='*aQS" & buttonName & "' value='" & Replace(AttributeEncode(Mid(arg, Len(buttonName) + 6)), "&", ";") & "'/>"
      End If
      button = ""
    End If

    Select Case pContentLayout.LayoutType(i)
    Case eLayoutTypeCR
      If Not rs Is Nothing Then RenderRecord = RenderRecord & tmpStr
      c = c - 1

    Case eLayoutTypeText
      If pContentLayout.Special(i) Then tmpStr = AttributeEncode(tmpStr)
    
      If activeType = eLayoutTypeAnchor Then
        RenderRecord = RenderRecord & RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
      Else
        RenderRecord = RenderRecord & tmpStr
      End If
      activeType = eLayoutTypeNone
      c = c - 1
      
    Case eLayoutTypeJavascript ' Not applicable, recursive rendering
      c = c - 1

    Case eLayoutTypeLabel
      If tmpStr <> "('')" Then
        tmpStr = Extract(tmpStr, 1)
        RenderRecord = RenderRecord & "<label " & tmpAttributes & ">" & IIf(tmpStr = "", fldName, tmpStr) & "</label>" & IIf(pContentLayout.LayoutType(i + 1) = eLayoutTypeText, "", " ")
      End If
      c = c - 1

    Case eLayoutTypeField
      If rs Is Nothing Or lastAnchor <> "-1" Then
'        tmpStr = FormatField((fldValue), Evaluate(pContentLayout.param(i)), fldType)
        tmpStr = FormatField((fldValue), Evaluate(FormatType(False, fldType, pContentLayout.Param(i))), fldType)
        If pContentLayout.Special(i) Then
          tmpStr = Replace(AttributeEncode(tmpStr), vbCrLf, "<br/>")
        End If
        
        If activeType = eLayoutTypeAnchor Then
          RenderRecord = RenderRecord & RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>") & IIf(pContentLayout.LayoutType(i + 1) = eLayoutTypeText, "", " ")
        Else
          RenderRecord = RenderRecord & tmpStr & IIf(pContentLayout.LayoutType(i + 1) = eLayoutTypeText, "", " ")
        End If
      End If
      lastAnchor = ""
      activeType = eLayoutTypeNone

    Case eLayoutTypeValue
      alias = Extract(tmpStr, 2)
      result = Evaluate(Extract(tmpStr, 3, True))
      tmpStr = Evaluate(Extract(tmpStr, 1))
      
      If tmpStr <> "hidden" Then
        If pContentLayout.Special(i) Then
          tmpStr = Replace(AttributeEncode(FormatField(result, tmpStr, fldType)), vbCrLf, "<br/>")
        Else
'          tmpStr = Replace(FormatField(result, tmpStr, fldType), vbCrLf, "<br/>")
          tmpStr = FormatField(result, tmpStr, fldType)
        End If
        
        If activeType = eLayoutTypeAnchor Then
          RenderRecord = RenderRecord & RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
        Else
          RenderRecord = RenderRecord & tmpStr
        End If
      End If
      activeType = eLayoutTypeNone
      
      'If name was specified save in session variable
      If alias <> "" Then
        If Left(alias, 2) = "@@" Then alias = Mid(alias, 3)
        pASPSession(alias) = result
      End If
      
      c = c - 1

    Case eLayoutTypeSelectNth
      If pContentLayout.Special(i) Then tmpStr = AttributeEncode(GetSelection(True, i, (fldValue))) Else tmpStr = GetSelection(True, i, (fldValue))
      If activeType = eLayoutTypeAnchor Then
        RenderRecord = RenderRecord & RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """>" & tmpStr & "</a>")
      Else
        RenderRecord = RenderRecord & tmpStr
      End If
      activeType = eLayoutTypeNone
    
    Case eLayoutTypeImage
      result = Evaluate(GetSelection(True, i, (fldValue)))
      
      If pContentLayout.Special(i) Then
        If fldValue <> "" And FileExists((fldValue)) Then result = fldValue
      End If
      
      If result <> "" And FileExists((result)) Then
        If activeType = eLayoutTypeAnchor Then
          RenderRecord = RenderRecord & RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """><img " & tmpAttributes & " src='" & result & "'/></a>")
        Else
          RenderRecord = RenderRecord & "<img " & tmpAttributes & " src='" & result & "'/>"
        End If
      End If
      activeType = eLayoutTypeNone
      If Not pContentLayout.Special(i) And tmpStr <> "" And InStr(3, tmpStr, ";") = 0 Then c = c - 1

    Case eLayoutTypeObject
      itm = Evaluate(pContentLayout.Param(i))
      If IsNumeric(itm) And Not IsEmpty(itm) Then
        o = itm
        c = c - 1
      Else
        o = Val(fldValue)
      End If
      arg = pASPRequest.QueryString
      pCurrentContentAttributes = pContentLayout.Attributes(i)
      activeType = eLayoutTypeObject
      
    Case eLayoutTypeXAxis, eLayoutTypeYAxis
      If Extract(tmpStr, 2, True) <> "" Then j = Evaluate(Extract(tmpStr, 2, True)): c = c - 1
      j = Abs(Val(fldValue))
      
      If j > 0 Then
        If pContentLayout.LayoutType(i) = eLayoutTypeXAxis Then
'          tmpAttributes = "width='" & j & "px' " & tmpAttributes & " height='8px'"
          tmpAttributes = "style='width:" & j & "px;height:8px' " & tmpAttributes
        Else
'          tmpAttributes = "height='" & j & "px' " & tmpAttributes & " width='8px'"
          tmpAttributes = "style='height:" & j & "px;width:8px' " & tmpAttributes
        End If
      
        tmpStr = Extract(tmpStr, 1)
        If tmpStr = "" Then tmpStr = "images/esite/blue.gif"
        
        If activeType = eLayoutTypeAnchor Then
          RenderRecord = RenderRecord & RenderAnchor(strAnchor & IIf(arg = "", "", "?" & arg) & """><img " & tmpAttributes & " src='" & tmpStr & "'/></a>")
        Else
          RenderRecord = RenderRecord & "<img " & tmpAttributes & " src='" & tmpStr & "'/>"
        End If
      End If
      activeType = eLayoutTypeNone

    Case eLayoutTypeAnchor
      activeType = eLayoutTypeAnchor
      arg = ""
      
      If tmpStr = "" And IsNumeric(fldValue) Then tmpStr = "*p"
      
      If tmpStr = "" Then
        strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & fldValue
      Else
        If tmpStr = "*p" And IsNumeric(fldValue & "") Then
          Set tmpRS = peSiteConnections("esite").Execute("SELECT fTemplate FROM eSitePages WHERE fId=" & fldValue)
          If Not tmpRS.EOF Then
            strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & tmpRS.Fields(0).value
          Else
            strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""default.asp"
          End If
          Set tmpRS = Nothing
          arg = "*p=" & fldValue
        Else
          strAnchor = "<a " & tmpAttributes & " " & IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & Evaluate(tmpStr, , , True)
          c = c - 1
        End If
      End If

      If renderas = eRenderAsCalendar Then lastAnchor = c

    Case eLayoutTypeHidden
      alias = Extract(tmpStr, 1)
      result = Extract(tmpStr, 2, True)

      'If the name and value of the field are set than do not skip field
      If alias <> "" And result <> "" Then c = c - 1

      If alias <> "" Then fldName = alias
      If result <> "" Then fldValue = Evaluate(result)
      
      RenderRecord = RenderRecord & "<input " & tmpAttributes & " type='hidden' name='" & fldName & "' value='" & AttributeEncode(fldValue) & "'/>"

    Case eLayoutTypeButton
      Dim action As Variant
      action = Split(tmpStr, ";")
      action(eActionLabel) = Evaluate((action(eActionLabel)))
    
      buttons = buttons + 1
    
      If action(eActionObject) = "esite" Then
        buttonName = action(eActionRoutine)
      Else
        buttonName = "btn"
      End If
      buttonName = buttonName & "-" & buttons
    
      activeType = eLayoutTypeButton
    
      button = ""
      If action(eActionObject) = "esite" And action(eActionRoutine) = eButtonReset Then
        button = button & "<input " & tmpAttributes & " class='button' type='reset' value='" & AttributeEncode(action(eActionLabel)) & "'/>"
      Else
        result = Evaluate((action(eActionImage)))
        If result = "" Then
          button = button & "<input " & tmpAttributes & " class='button' type='submit' name='*a" & buttonName & "' value=' " & AttributeEncode(action(eActionLabel)) & " '/>"
        Else
          button = button & "<input " & tmpAttributes & " class='button image' type='image' name='*a; " & buttonName & " ;' src='" & result & _
           "' alt='" & AttributeEncode(action(eActionLabel)) & "'/>"
        End If
        
        button = button & "<input type='hidden' name=' " & buttonName & " ' value='" & Crypt(tmpStr) & "'/>"
        arg = "*aQS" & buttonName
      End If
      
      Erase action
      c = c - 1

    Case eLayoutTypeParameter
      If pContentLayout.Param(i) = "." Then
        arg = ProcessRequest("*p", , Request)
        c = c - 1
      Else
        fldValue = FormatField(fldValue, "", fldType)
        tmpStr = Extract(pContentLayout.Param(i), 1): If tmpStr <> "" Then fldName = tmpStr
        
        If Left(arg, 4) = "*aQS" Then
          tmpStr = Extract(pContentLayout.Param(i), 2): If tmpStr <> "" Then fldValue = tmpStr: c = c - 1
          arg = Replace(Replace(arg, cSEPARATOR, "&"), ";", "=")
          arg = ProcessRequest(fldName, (fldValue), arg)
          arg = Replace(Replace(ProcessRequest("*p", , arg), "&", cSEPARATOR), "=", ";")
        Else
          tmpStr = Extract(pContentLayout.Param(i), 2): If tmpStr <> "" Then fldValue = Evaluate(tmpStr, , (fldValue)): c = c - 1
          arg = ProcessRequest(fldName, (fldValue), arg, pContentLayout.Special(i))
        End If
      End If

    Case eLayoutTypeBackup
      c = IIf(c = 0, -1, c - 2)

    Case eLayoutTypeSkip
    Case Else
      c = c - 1
    End Select

    c = c + 1
    i = i + 1
    
    If Not swapRS Is Nothing Then Set pRS = swapRS: Set swapRS = Nothing
    
    If activeType = eLayoutTypeObject And _
        (pContentLayout.LayoutType(i) <> eLayoutTypeSkip And _
        pContentLayout.LayoutType(i) <> eLayoutTypeBackup And _
        pContentLayout.LayoutType(i) <> eLayoutTypeParameter) Then
      If renderas <> eRenderAsTree Then
        pASPResponse.Write RenderRecord
        RenderContent o, arg
        RenderRecord = ""
      End If
      activeType = eLayoutTypeNone
    End If
  Wend
  
  If pContentLayout.FormButtons <> 0 Then
    If button <> "" And pContentLayout.LayoutType(i) <> eLayoutTypeParameter Then
      RenderRecord = RenderRecord & button
      If arg <> "" Then RenderRecord = RenderRecord & "<input type='hidden' name='*aQS" & buttonName & "' value='" & Replace(AttributeEncode(Mid(arg, Len(buttonName) + 6)), "&", ";") & "'/>"
    End If
    
    RenderRecord = RenderRecord & "</form>"
  End If
  
  Exit Function
  
handleError:
  If Not swapRS Is Nothing Then Set pRS = swapRS: Set swapRS = Nothing
  Err.Raise Err.number, Err.source, Err.description, Err.HelpFile, Err.HelpContext
End Function

'Determine localized text in the session language
Private Function LocalizedText(id As Variant) As String
  Dim rs As ADODB.Recordset

  If Not IsNull(id) Then
    Set rs = peSiteConnections("esite").Execute("SELECT fText FROM eSiteTexts WHERE" & _
      " fLanguage IN ('" & pASPSession("eSiteSessionLanguage") & "', '" & Left(pASPSession("eSiteSessionLanguage"), 2) & "') AND fId=" & id & _
      " ORDER BY fLanguage DESC")
    If rs.EOF Then
      Set rs = Nothing
      Set rs = peSiteConnections("esite").Execute("SELECT fText FROM eSiteTexts WHERE fLanguage='" & pASPApplication("eSiteLanguage") & "' AND fId=" & id)
      If Not rs.EOF Then LocalizedText = rs.Fields(0).value & ""
    Else
      LocalizedText = rs.Fields(0).value & ""
    End If
    Set rs = Nothing
  End If
End Function

Private Function LocalizeInfo(locale As Long, lcType As LocaleInfoEnum, Optional dDate As Date, Optional sFormat As String) As String
  Dim tDate As SYSTEMTIME, lLen As Long, tmp As String
  
  If lcType <> 0 Then
    lLen = GetLocaleInfo(locale, lcType, 0, 0)
    sFormat = Space(lLen)
    GetLocaleInfo locale, lcType, sFormat, lLen
  End If
  
  Select Case lcType
  Case LOCALE_IFIRSTDAYOFWEEK, LOCALE_SDECIMAL, LOCALE_STHOUSAND
    LocalizeInfo = Left(sFormat, lLen - 1)
    Exit Function
    
  Case LOCALE_SLONGDATE, LOCALE_SYEARMONTH, LOCALE_STIMEFORMAT, LOCALE_SSHORTDATE
    sFormat = Left(sFormat, lLen - 1)
  End Select
  
  With tDate
    .wYear = Year(dDate)
    .wMonth = Month(dDate)
    .wDayOfWeek = Weekday(dDate)
    .wDay = Day(dDate)
    .wHour = Hour(dDate)
    .wMinute = Minute(dDate)
    .wSecond = Second(dDate)
    .wMilliseconds = 0
  End With
    
  LocalizeInfo = Space(255)
  lLen = GetTimeFormat(locale, 0, tDate, sFormat, LocalizeInfo, 255)
  tmp = Left(LocalizeInfo, lLen - 1)
  tmp = Replace(tmp, "AM", "'AM'")
  tmp = Replace(tmp, "PM", "'PM'")
  lLen = GetDateFormat(locale, 0, tDate, tmp, LocalizeInfo, 255)
  LocalizeInfo = Left(LocalizeInfo, lLen - 1)
End Function

Private Function LocalizeDate(value As String, fromLocale As Long, toLocale As Long) As String
  If IsDate(value) Then LocalizeDate = pScript.Run("eSiteLocalizeDate", value, fromLocale, toLocale)
End Function


Private Sub RunScript(action As Variant)
  Dim rs As New ADODB.Recordset
  Dim i As Integer, Param As String, params() As Variant
  
  On Error GoTo handleError
  LoadVBScript
  
  If UBound(action) - eActionParameter >= 0 Then
    ReDim params(UBound(action) - eActionParameter)
    
    'Query string variables begin with the @ character, form variables, server, application and session variables with @@
    For i = eActionParameter To UBound(action)
      params(i - eActionParameter) = ExpParse((action(i)), "")
    Next i
    
    Param = ""
    'Avoid double quotes script error
    For i = 0 To UBound(params)
      Param = Param & ",""" & Replace(Replace(params(i), """", """"""), vbCrLf, """ & chr(13) & chr(10) & """) & """"
    Next
    pASPSession(action(eActionRoutine)) = pScript.Eval(action(eActionRoutine) & "(" & Mid(Param, 2) & ")")
    
    Erase params
  ElseIf action(eActionRoutine) = "eSiteServerSideCode" Then
    pScript.AddCode action(eActionObject)
  ElseIf action(eActionRoutine) = "eSiteRecordSet" Then
    If pScript.CodeObject.eSiteRecordSet.State <> adStateClosed Then pScript.CodeObject.eSiteRecordSet.Close
    pScript.AddCode action(eActionObject)
    Set pRS = Nothing ' Clean up
    Set pRS = pScript.CodeObject.eSiteRecordSet
  Else
    pASPSession(action(eActionRoutine)) = pScript.Run(action(eActionRoutine))
  End If
  
'  pASPSession("eSiteErr") = 0
'  pASPSession("eSiteErrDescription") = ""
  Exit Sub

handleError:
  pASPSession("eSiteErr") = Err.number
  pASPSession("eSiteErrDescription") = Err.description

  If TypeName(params) = "Variant()" Then Erase params
  Set rs = Nothing
  
  If pScript.Error.number <> 0 Then
    Err.Raise pScript.Error.number, pScript.Error.source, _
     action(eActionRoutine) & "(" & Mid(Param, 2) & ") " & Err.description & " Ln " & pScript.Error.Line & ", Col " & pScript.Error.Column & "<br/>", _
     pScript.Error.HelpFile, pScript.Error.HelpContext
  Else
    Err.Raise eObjectError + eErrStringSyntax, "eSite.WebPage", _
     action(eActionRoutine) & "(" & Mid(Param, 2) & ") " & Err.description & "<br/>"
  End If
End Sub

Private Function Evaluate(originalCode As String, Optional codePrefix As String = ";;;", Optional params As String, Optional flags As Integer = 0) As Variant
  Dim i As Long, code As String, action As Variant, rs As ADODB.Recordset, fld As ADODB.Field, scripts As String, var As Variant
  Dim Param As String
  
  If originalCode = "" Then Exit Function

  If Left(originalCode, 20) = "eSiteServerSideCode;" Then
    action = Array("", "", "", ExpParse(Mid(originalCode, 21), params), "eSiteServerSideCode")
    RunScript action
    Erase action
    Exit Function
  ElseIf Left(originalCode, 15) = "eSiteRecordSet;" Then
    action = Array("", "", "", ExpParse(Mid(originalCode, 16), params), "eSiteRecordSet")
    RunScript action
    Erase action
    Exit Function
  End If
  
  'Escape sequence for semicolin
  code = Replace(originalCode, "\;", cSPACER)
  
  If InStr(code, ";") = 0 Then
    code = LTrim(Replace(code, cSPACER, ";"))
    
    If Left(code, 1) <> "=" Then
      If flags <> 0 Then
        Evaluate = code
      Else
        Evaluate = ExpParse(code, params)
      End If
    Else
      On Error GoTo handleError
      LoadVBScript
      Evaluate = pScript.Eval(ExpParse(Mid(code, 2), params))
    End If
  Else
    action = Split(codePrefix & code, ";")
    For i = 1 To UBound(action)
      action(i) = Replace(action(i), cSPACER, ";")
    Next
    
    If action(eActionObject) = "vbscript" Then
      RunScript action
      Evaluate = pASPSession(action(eActionRoutine))
    ElseIf action(eActionObject) = "esite" And action(eActionRoutine) = "dslogon" Then
      If Not pASPSession("eSiteVerbose") Then On Error Resume Next
      Connect (action(eActionParameter)), Evaluate((action(eActionParameter + 1))), Evaluate((action(eActionParameter + 2)))
    ElseIf action(eActionObject) = "esite" And action(eActionRoutine) = "logon" Then
      Dim tmpStr As String
      
      tmpStr = pASPRequest.Cookies(pASPRequest.ServerVariables("HTTP_HOST"))
      If action(eActionParameter) = "eSiteLoginRemember" Then
        pLoginRemember = True
      
        var = Val(Mid(tmpStr, InStr(tmpStr & "@", "@") + 1))
        tmpStr = Left(tmpStr, InStr(tmpStr & "@", "@") - 1)
        
        If peSiteLoginId = -3 And Cipher(pASPRequest.ServerVariables("HTTP_HOST") & "!" & Mid(tmpStr, InStr(tmpStr, " ") + 1), , True) & " " & Mid(tmpStr, InStr(tmpStr, " ") + 1) = tmpStr Then
          Set rs = Connect.Execute("SELECT fName, fPassword FROM eSiteEntities WHERE fDisabled=0 AND (fPwdChanged is null or fPwdChanged < " & Replace(var, ",", ".") & ") AND fId=" & Mid(tmpStr, InStr(tmpStr, " ")))
        
          If Not rs.EOF Then
            action(eActionParameter) = rs.Fields(0).value
            action(eActionParameter + 1) = rs.Fields(1).value
          End If
        Else
          GoTo exitFunction
        End If
      Else
        action(eActionParameter) = Evaluate((action(eActionParameter)))
        action(eActionParameter + 1) = Evaluate((action(eActionParameter + 1)))
      End If
    
      On Error Resume Next
      peSiteLoginId = -3
      pASPSession("eSiteLoginId") = peSiteLoginId
      pASPSession("eSiteLogin") = "Guest"
      pASPSession("eSiteLoginFullName") = Empty
      
      If Not (action(eActionParameter) = "" And action(eActionParameter + 1) = "") Then
        Set rs = Connect.Execute( _
          "SELECT fId, fName, fFullName FROM eSiteEntities WHERE" & _
          " fGroup=0 AND fDisabled=0 AND fName='" & action(eActionParameter) & "' AND fPassword='" & action(eActionParameter + 1) & "'")
        
        peSiteLoginId = CLng(rs.Fields(0).value)
        pASPSession("eSiteLoginId") = peSiteLoginId
        pASPSession("eSiteLogin") = CStr(rs.Fields(1).value)
        pASPSession("eSiteLoginFullName") = CStr(rs.Fields(2).value)
      End If
        
'      If Err.Number = 0 Then
'        pASPSession("eSiteErr") = 0
'        pASPSession("eSiteErrDescription") = ""
'      Else
      If Err.number <> 0 Then
        pASPSession("eSiteErr") = eErrIncorrectCredentials
        pASPSession("eSiteErrDescription") = LoadErrString(eErrIncorrectCredentials)
      End If
      
      If peSiteLoginId = -3 And action(eActionParameter) = "eSiteLoginRemember" Then
        pASPResponse.Cookies(pASPRequest.ServerVariables("HTTP_HOST")) = ""
        pASPResponse.Cookies(pASPRequest.ServerVariables("HTTP_HOST")).Expires = Now - 1
      End If
      
      On Error GoTo handleError
    
    ElseIf action(eActionObject) = "esite" And action(eActionRoutine) = "setpwd" Then
      Const symbols = "ab0cd1ef2gh3ij4kl5mn6op7qr8st9uv0wxyz"
      
      Evaluate = ""
      If UBound(action) = 5 Then
        If IsNumeric(action(eActionParameter)) Then
          For i = 1 To 8
            Evaluate = Evaluate & Mid(symbols, 36 * Rnd(), 1)
          Next
          
          var = Connect.Execute("UPDATE eSiteEntities SET" & _
            " fPassword='" & Cipher(Evaluate) & "'," & _
            " fPwdChanged=" & Replace(CStr(CDbl(Now)), ",", ".") & _
            " WHERE fGroup=0 AND fDisabled=0 AND fId=" & action(eActionParameter))
            
          If var.count = 0 Then Evaluate = ""
        End If
      End If
    
    ElseIf action(eActionObject) = "esite" And (action(eActionRoutine) = "ismember" Or action(eActionRoutine) = "isnotmember") Then
      If UBound(action) <> 5 Then
        Evaluate = False
      Else
        'Determine if current user is part of groups
        Evaluate = (Connect.Execute( _
          "SELECT COUNT(*)" & _
          " FROM eSiteRelations R, eSiteEntities E" & _
          " WHERE R.fParentId=E.fId AND R.fChildId=" & pASPSession("eSiteLoginId") & " AND ('," & action(eActionParameter) & ",') LIKE ('%,' + E.fName + ',%')" _
          ).Fields(0).value > 0)
          
        If action(eActionRoutine) = "isnotmember" Then Evaluate = Not Evaluate
      End If
    
    ElseIf action(eActionObject) <> "" Then
      code = Trim((action(eActionRoutine)))
    
      With Connect.Execute("SELECT fId FROM eSiteDataSources WHERE fName='" & (action(eActionObject)) & "'")
        If .EOF Then
          RunObjectMethod action
          Evaluate = pASPSession(action(eActionRoutine))
        Else
          If InStr(code, " ") = 0 Then 'A query has more than one word
            RunStoredProcedure Connect((action(eActionObject))), code, action 'Stored procedure
            Evaluate = pASPSession(action(eActionRoutine))
          Else
            Set rs = New ADODB.Recordset
            
'            Dim cmd As New ADODB.Command, ret As ADODB.Parameter
'            cmd.ActiveConnection = Connect((action(eActionObject)))
'            cmd.CommandText = ProcessQuery(0, code, Connect((action(eActionObject))))
'            Set ret = cmd.CreateParameter("return", 3, 4, 4)
'            cmd.Parameters.Append ret
'            cmd.Execute
          
            rs.Open ProcessQuery(0, code, Connect((action(eActionObject)))), Connect((action(eActionObject))), adOpenKeyset, adLockOptimistic
          
            pASPSession("eSiteKeyValue") = ""
            If flags <> 0 And rs.State = adStateOpen Then
              On Error Resume Next
              Select Case flags
              Case eButtonInsert
                rs.AddNew
                For Each fld In rs.Fields
                  If IsEmpty(eSiteForm("~" & fld.Name)) Then ' Exclude file uploads, see below
                    If Not IsEmpty(eSiteForm(fld.Name)) And fld.Properties.Item("ISAUTOINCREMENT").value = False Then
                      fld.value = FormatField(eSiteForm(fld.Name), "", fld.Type)
                      ' Type mismatch = -2147352571
                      If (Err.number = -2147352571 Or fld.Type = adVariant) Then fld.value = Null
                      Err.Clear
                    End If
                  End If
                Next
                rs.Update
                
                If eSiteForm("eSiteKeyValue") <> "" Then pASPSession("eSiteKeyValue") = rs.Fields(eSiteForm("eSiteKeyValue")).value
                
                ' Include file uploads
                rs.MoveLast ' SQL Server gives Identity cannot be determined for newly inserted rows. without it
                For Each fld In rs.Fields
                  If eSiteForm("~" & fld.Name) <> "" Then
                    fld.value = eSiteForm(fld.Name)
                  End If
                Next
                rs.Update
                
              Case eButtonUpdate
                If Not rs.EOF Then
                  If eSiteForm("eSiteKeyValue") <> "" Then pASPSession("eSiteKeyValue") = rs.Fields(eSiteForm("eSiteKeyValue")).value
                  For Each fld In rs.Fields
                    var = eSiteForm(fld.Name)
                    If Not IsEmpty(var) Then
                      If Not IsEmpty(eSiteForm("~" & fld.Name)) And Not IsNull(fld.value) Then
                        If FileExists(pASPServer.MapPath(fld.value), False) Then Kill pASPServer.MapPath(fld.value)
                      End If
                      fld.value = FormatField(var, "", fld.Type)
                      ' Type mismatch = -2147352571
                      If (Err.number = -2147352571 Or fld.Type = adVariant) And var = "" Then fld.value = Null
                      Err.Clear
                    End If
                  Next
                  rs.Update
                End If
              Case eButtonDelete
                pASPSession("eSiteFileName") = "~eSiteAutomaticDelete"
                If eSiteForm("eSiteKeyValue") <> "" Then pASPSession("eSiteKeyValue") = rs.Fields(eSiteForm("eSiteKeyValue")).value
                If Not rs.EOF Then
                  For Each fld In rs.Fields
                    If Not IsEmpty(eSiteForm("~" & fld.Name)) And Not IsNull(fld.value) Then
                      If FileExists(pASPServer.MapPath(fld.value), False) Then Kill pASPServer.MapPath(fld.value)
                    End If
                  Next
                  rs.Delete
                  rs.Update
                End If
              End Select

              If Err.number <> 0 Then
                pASPSession("eSiteErr") = Err.number
                pASPSession("eSiteErrDescription") = Err.description
              End If

            Else
              If rs.State = adStateOpen Then
                If Not rs.EOF Then Evaluate = rs.Fields(0).value & ""
              End If
            End If
            
            If rs.State = adStateOpen Then rs.Close
            Set rs = Nothing
          End If
        End If
      End With
    End If
    
exitFunction:
    Erase action
  End If
  Exit Function
  
handleError:
  If pScript.Error.number = 0 Then
    pASPSession("eSiteErr") = Err.number
    pASPSession("eSiteErrDescription") = Err.description
    Err.Raise Err.number, Err.source, Err.description & " '" & ExpParse(Mid(originalCode, 2), params) & "'"
  Else
    pASPSession("eSiteErr") = pScript.Error.number
    pASPSession("eSiteErrDescription") = pScript.Error.description
    Err.Raise pScript.Error.number, pScript.Error.source, pScript.Error.description & " '" & pScript.Error.text & "'"
  End If
End Function

Private Function GetSelection(singleValue As Boolean, element As Integer, Optional value As String = "") As String
  Dim action() As String, i As Integer, strSQL As String, Param As String, rs As ADODB.Recordset, d As Integer
  
  On Error GoTo handleError
  
  'Syntax example: {c | C}[('[name];[default];selection expression')]
  'Operate on the third element onward of the layout symbol argument
  action = Split(Extract(pContentLayout.Param(element), 3, True), ";")
  
  Select Case UBound(action)
  Case -1
    GetSelection = value
  Case 0
    GetSelection = action(0)
  Case Else
    action(0) = Trim(action(0))
    d = Val(Mid(action(0), InStr(action(0) & ":", ":") + 1))
    action(0) = Left(action(0), InStr(action(0) & ":", ":") - 1)
  
    If action(0) = "1" Then
      If singleValue Then
        If IsNumeric(value) Then GetSelection = action(value) Else GetSelection = value
      Else
        GetSelection = Extract(pContentLayout.Param(element), 3, True)
      End If
    ElseIf action(0) = "2" Then
      If singleValue Then
        For i = 1 To UBound(action) Step 2
          If action(i) = value Then GetSelection = action(i + 1): Exit For
        Next i
      ElseIf UBound(action) Mod 2 = 0 Then
        GetSelection = Extract(pContentLayout.Param(element), 3, True)
      End If
    ElseIf action(0) = "3" Then
      If singleValue Then
        For i = 1 To UBound(action) Step 3
          If action(i) = value Then GetSelection = action(i + 1): Exit For
        Next i
      ElseIf UBound(action) Mod 3 = 0 Then
        GetSelection = Extract(pContentLayout.Param(element), 3, True)
      End If
    ElseIf action(0) = "vbscript" Then
      GetSelection = Evaluate(Extract(pContentLayout.Param(element), 3, True))
    Else
      Set rs = New ADODB.Recordset
      rs.ActiveConnection = Connect(action(0))
      
      strSQL = ProcessQuery(0, action(1), rs.ActiveConnection)
      rs.source = strSQL
    
      If singleValue Then
        GetSelection = value
        With rs
          If .Fields.count = 1 Then
            If IsNumeric(value) Then
              .Open
              .Move Val(value)
              If Not .EOF Then GetSelection = .Fields(0).value
            End If
          Else
            .filter = .Fields(0).Name & "=" & ProcessQueryValue(value, .Fields(0).Type, .ActiveConnection)
            .Open
            If Not .EOF Then GetSelection = .Fields(1).value
          End If
        End With
      Else
        With rs
          .Open
          Do Until .EOF
            If .Fields.count = 1 Then
              GetSelection = GetSelection & ";" & .Fields(0).value
            ElseIf .Fields.count = 2 Then
              GetSelection = GetSelection & ";" & .Fields(0).value & ";" & .Fields(1).value
            Else
              GetSelection = GetSelection & ";" & .Fields(0).value & ";" & .Fields(1).value & ";" & .Fields(2).value
            End If
            i = i + 1
            .MoveNext
          Loop
          If d <= 0 Then
            GetSelection = IIf(.Fields.count > 3, 3, .Fields.count) & GetSelection
          Else
            GetSelection = IIf(.Fields.count > 3, 3, .Fields.count) & ":" & d & GetSelection
          End If
        End With
      End If
    End If
  End Select
  
handleError:
  Erase action
  
  'Ouptput verbose information if requested
  If pASPSession("eSiteVerbose") And strSQL <> "" Then
    pASPSession("eSiteVerboseStr") = pASPSession("eSiteVerboseStr") & "<dt>LAYOUT QUERY</dt><dd>" & AttributeEncode(strSQL) & IIf(rs.filter <> 0, "<br/> FILTER: " & rs.filter, "") & "</dd>"
    Set rs = Nothing
    If Err.number <> 0 Then pASPSession("eSiteVerboseStr") = pASPSession("eSiteVerboseStr") & "<dt>ERROR</dt><dd>[" & Err.number & "] " & AttributeEncode(Err.description) & "</dd>"
  End If
End Function

#If WITH_KEY Then
'Verify site key
Private Function OpenSite(ByVal Site As String, ByVal key As String, Optional ByVal CheckDay As Date) As Boolean
  Dim i As Long, c As Long, x As Long, y As Long, z As Long, w As Long, t As String, l As Long
  
  OpenSite = (Site Like "l?c?l?o?t/???????")
  
  If Not OpenSite Then
    If Not Site Like "l?c?l?o?t/*" Then Site = Left(Site, InStr(Site, "/")) & Right(Site, 7)
  
    If CheckDay = 0 Then CheckDay = Date
    t = Chr(65 + format(CheckDay, "yy") - 1) & Chr(64 + Month(CheckDay)) & format(Day(CheckDay), "00")
    
    Site = Site & Right$(key, 4)
    l = Len(Site)
    If l >= 10 And l <= 100 And Len(key) = 24 Then
      For i = 1 To l
        c = Asc(LCase(Mid$(Site, i, 1)))
      
        x = x + IIf(i Mod 4 = 0, c, (y * z) Mod 1000)
        y = y + IIf(i Mod 4 = 1, c, (z * w) Mod 1000)
        z = z + IIf(i Mod 4 = 2, c, (w * x) Mod 1000)
        w = w + IIf(i Mod 4 = 3, c, (x * y) Mod 1000)
      Next
    
      OpenSite = (key = Right$(CStr(x + w), 4) & "-" & Right$(CStr(y + x), 4) & "-" & Right$(CStr(z + y), 4) & "-" & Right$(CStr(w + z), 4) & "-" & Right$(key, 4)) And _
        t <= Right$(key, 4)
    End If
  End If
End Function
#End If
'Check for complexity: must be 8 or more characters and include at least 2 of the following groups [a-z] [A-Z] [0-9] [any symbol]
Private Function PasswordComplex(ByRef password As String) As Boolean
    Dim i As Long, complex As Long
  
    PasswordComplex = False
    
    If Len(password) >= 8 Then
      complex = 0
      For i = 1 To Len(password)
        Select Case Asc(Mid$(password, i, 1))
        Case 97 To 122: complex = complex Or 1 'a-z
        Case 65 To 90: complex = complex Or 2 'A-Z
        Case 48 To 57: complex = complex Or 4 '0-9
        Case Else: complex = complex Or 8
        End Select
      Next
  
      If complex < 3 Or complex = 4 Or complex = 8 Then GoTo handleError
    
      PasswordComplex = True
      Exit Function
    End If
  
handleError:
    pASPSession("eSiteErr") = eErrNotComplex
    pASPSession("eSiteErrDescription") = LoadErrString(eErrNotComplex)
End Function

'Cipher or verify cipher
Private Function Cipher(ByVal unciphered As String, Optional ByRef ciphered As String = "", Optional ByVal force As Boolean = False) As String
  If MyBool(pASPApplication("eSitePwdCipher")) = 0 And Not force Then
    If ciphered <> "" Then
      Cipher = (unciphered = ciphered)
    Else
      Cipher = unciphered
    End If
  Else
    Dim i As Long, c As Long, x As Long, y As Long, z As Long, w As Long, n As Long, complex As Long
  
    n = Len(unciphered)
    If n >= 8 Then
      For i = 1 To n
        c = Asc(Mid$(unciphered, i, 1))
  
        If MyBool(pASPApplication("eSitePwdComplex")) = 1 Then
          Select Case c
          Case 97 To 122: complex = complex Or 1 'a-z
          Case 65 To 90: complex = complex Or 2 'A-Z
          Case 48 To 57: complex = complex Or 4 '0-9
          Case Else: complex = complex Or 8
          End Select
        Else
          complex = 15
        End If
  
        x = x + IIf(i Mod 4 = 0, c, (y * z) Mod 1000)
        y = y + IIf(i Mod 4 = 1, c, (z * w) Mod 1000)
        z = z + IIf(i Mod 4 = 2, c, (w * x) Mod 1000)
        w = w + IIf(i Mod 4 = 3, c, (x * y) Mod 1000)
      Next
  
      If complex < 3 Or complex = 4 Or complex = 8 Then GoTo handleError
  
      Cipher = Right$(CStr(x + w), 4) & Right$(CStr(y + x), 4) & Right$(CStr(z + y), 4) & Right$(CStr(w + z), 4)
  
      If ciphered <> "" Then Cipher = (Cipher = ciphered)
    Else
handleError:
      Cipher = False
      pASPSession("eSiteErr") = eErrNotComplex
      pASPSession("eSiteErrDescription") = LoadErrString(eErrNotComplex)
    End If
  End If
End Function



Private Function ExpParse(code As String, params As String, Optional IsSQL As Boolean = False) As String
  Dim i As Long, j As Long, k As Long, c As String, valueList As Boolean, valueDelimiter As String, Param As String
  
  code = Replace(code, "...", "…")
  code = Replace(code, "\@", cATSIGN)
  
  i = InStr(code, "@")
  While i > 0
    'Search for end of variable
    For j = i + 1 To Len(code)
      c = LCase(Mid$(code, j, 1))
      If Not (c Like "#" Or c Like "[a-z]" Or c = "_" Or c = "*" Or c = "." Or ((c = "@" Or c = "*") And j = i + 1)) Then Exit For
    Next
    
    'Delimit and insert value
    If i - k - 1 > 0 Then ExpParse = ExpParse & Mid$(code, k + 1, i - k - 1)
    
    k = j - 1
    
    valueList = False
    valueDelimiter = ""
    If Mid$(code, j, 1) = "…" Then
      valueList = True: k = k + 1
    ElseIf Mid$(code, j + 1, 1) = "…" Then
      valueList = True: valueDelimiter = Mid$(code, j, 1): k = k + 2
    End If
    
    Param = Mid(code, i, j - i)
    If IsSQL Then
      If valueDelimiter = "'" Then
        ExpParse = ExpParse & cSEPARATOR & ExpValue(Param, valueList, valueDelimiter, params, IsSQL) & cSEPARATOR
        ExpParse = Replace(ExpParse, valueDelimiter & cSEPARATOR & valueDelimiter & cSEPARATOR, cSEPARATOR & cSEPARATOR)
      Else
        ' If parameter is delimited by | then don't double single quotes
        If InStr(i - 1, code, "|" & Param & "|") = i - 1 Then
          k = k + 1
          ExpParse = Left(ExpParse, Len(ExpParse) - 1) & cSEPARATOR & ExpValue(Param, valueList, valueDelimiter, params) & cSEPARATOR
        Else
          ExpParse = ExpParse & cSEPARATOR & Replace(ExpValue(Param, valueList, valueDelimiter, params) & "", "'", "''") & cSEPARATOR
        End If
      End If
    Else
      ExpParse = ExpParse & cSEPARATOR & ExpValue(Param, valueList, valueDelimiter, params) & cSEPARATOR
    End If
    
    i = InStr(j, code, "@")
  Wend
  ExpParse = ExpParse & Mid$(code, k + 1)
  
  'Remove unwanted
  i = 1
  Do
    i = InStr(i, ExpParse, cSEPARATOR)
    If i = 0 Then Exit Do
    ExpClean ExpParse, i, (Mid(ExpParse, i + 1, 1) <> cSEPARATOR)
  Loop While True
      
  ExpParse = Replace(ExpParse, cSEPARATOR, "")
  ExpParse = Replace(ExpParse, cSPACER, "")
  ExpParse = Replace(ExpParse, cATSIGN, "@")
End Function

Private Function ExpValue(varName As String, valueList As Boolean, valueDelimiter As String, params As String, Optional IsSQL As Boolean = False) As Variant
  Dim i As Long, k As Long, List As Variant, s As String
  
  On Error Resume Next
  
  If Left(varName, 2) = "@@" Then 'Form, Record, Session, Application, or Server variable
    varName = Mid(varName, 3)
    
    Select Case varName
    Case "eSiteKeyValue"
      ExpValue = pASPSession("eSiteKeyValue")
    Case "eSiteQueryColumns"
      If pRS Is Nothing Then ExpValue = 0 Else ExpValue = pRS.Fields.count
    Case "eSiteKeyExpires"
      s = Connect.Execute("SELECT fKey FROM eSiteSites").Fields(0).value
      ExpValue = FormatField(DateSerial(2000 + Asc(Mid(s, 21, 1)) - 64, Asc(Mid(s, 22, 1)) - 64, Val(Right(s, 2))) + 1, "", adDate)
    Case "eAttributeSiteName"
      ExpValue = Attributes(eAttributeSiteName)
    Case "eAttributeSiteIcon"
      ExpValue = Attributes(eAttributeSiteIcon)
    Case "eAttributeSiteImage"
      ExpValue = Attributes(eAttributeSiteImage)
    Case "eAttributeSiteInfo"
      ExpValue = Attributes(eAttributeSiteInfo)
    Case "eAttributeAreaName"
      ExpValue = Attributes(eAttributeAreaName)
    Case "eAttributeAreaIcon"
      ExpValue = Attributes(eAttributeAreaIcon)
    Case "eAttributeAreaImage"
      ExpValue = Attributes(eAttributeAreaImage)
    Case "eAttributePageTitle"
      ExpValue = Attributes(eAttributePageTitle)
    Case "eAttributePageIcon"
      ExpValue = Attributes(eAttributePageIcon)
    Case Else
      ExpValue = eSiteForm(varName)
    End Select
    If IsEmpty(ExpValue) And Not pRS Is Nothing Then
      If pContentLayout.Settings(eSetTranspose) <> "true" Then
        ExpValue = pRS.Fields(varName).value
      Else
        pRS.filter = pRS.Fields(0).Name & "='" & varName & "'"
        ExpValue = pRS.Fields(1).value
        pRS.filter = ""
      End If
      Err.Clear 'Current record set
    End If
    
    If IsEmpty(ExpValue) Then ExpValue = pASPSession.Contents(varName)
    If IsEmpty(ExpValue) Then ExpValue = pASPApplication.value(varName)
    If IsEmpty(ExpValue) Then ExpValue = pASPRequest.ServerVariables(varName)
  Else 'Query string variable or cookie
    ExpValue = RequestQueryString(Mid(varName, 2))
  
    If ExpValue = "" Then
      ExpValue = pASPRequest.Cookies(Mid(varName, 2))
    End If
  End If
  
  'Check for default value
  If (ExpValue = "" Or IsEmpty(ExpValue)) And params <> "" Then
    ExpValue = params
  
    i = InStr(";" & LCase(params), ";" & LCase(varName) & "=")
    If i > 0 Then
      i = InStr(i + 1, params, "=")
      k = InStr(i + 1, params, ";")
      If k = 0 Then ExpValue = Mid(params, i + 1) Else ExpValue = Mid(params, i + 1, k - i - 1)
      ExpValue = Evaluate("=" & ExpValue, , params)
    Else
      ExpValue = ""
    End If
  End If
  
  If valueList Then
    If Not (RTrim(ExpValue) = "" Or IsEmpty(ExpValue)) Then
      List = Split(ExpValue, ",")
      ExpValue = ""
      For i = 0 To UBound(List)
        If IsSQL Then
          ExpValue = IIf(ExpValue = "", "", ExpValue & ", " & valueDelimiter) & Replace(Trim(List(i)), "'", "''") & valueDelimiter
        Else
          ExpValue = IIf(ExpValue = "", "", ExpValue & ", " & valueDelimiter) & Trim(List(i)) & valueDelimiter
        End If
      Next
      Erase List
    Else
      ExpValue = valueDelimiter
    End If
  End If
End Function



Private Sub ExpClean(ByRef txt As String, ByRef i As Long, onlyDelimiters As Boolean)
  Dim s As Long, e As Long, l As Long, c As String, leftDelimiter As String, rightDelimiter As String

  leftDelimiter = "[": rightDelimiter = "]": GoSub cleanIt
  leftDelimiter = "{": rightDelimiter = "}": GoSub cleanIt
  Exit Sub
  
cleanIt:
  For e = i + 1 To Len(txt)
    c = Mid(txt, e, 1)
    
    If leftDelimiter = "{" And c = cSEPARATOR And e <> i + 1 Then Exit For
    
    If c = rightDelimiter Then
      If l = 0 Then
        For s = i To 1 Step -1
          c = Mid(txt, s, 1)
          
          If rightDelimiter = "}" And c = cSEPARATOR Then onlyDelimiters = True
          
          If c = leftDelimiter Then
            If l = 0 Then
              If onlyDelimiters Then
                Mid(txt, s, 1) = cSPACER: Mid(txt, e, 1) = cSPACER: i = e
              ElseIf e = Len(txt) Then
                txt = Left(txt, s - 1): i = s - 1: If rightDelimiter <> "}" Then ExpOperator txt, i
              Else
                txt = Left(txt, s - 1) & cSPACER & Mid(txt, e + 1): i = s: If rightDelimiter <> "}" Then ExpOperator txt, i
              End If
              Return
            End If
            l = l - 1
          ElseIf c = rightDelimiter Then
            l = l + 1
          End If
        Next
        Exit For
      End If
      l = l - 1
    ElseIf c = leftDelimiter Then
      l = l + 1
    End If
  Next
  
  If rightDelimiter = "}" And (s = 0 Or e = Len(txt)) Then i = i + 2 'There are no braces, skip delimiters
  
  Return
End Sub

Private Sub ExpOperator(ByRef txt As String, ByRef i As Long)
  Dim s As Long, e As Long
  
  If txt = "" Then Exit Sub
  
  'Try eliminating operator on the right
  For s = i To Len(txt)
    If InStr(")]}", Mid(txt, s, 1)) > 0 Then
      Exit For
    ElseIf InStr(cWHITESPACE, Mid(txt, s, 1)) = 0 Then
      For e = s To Len(txt)
        If InStr("{[(" & cWHITESPACE, Mid(txt, e, 1)) > 0 Then txt = Left(txt, s - 1) & Mid(txt, e): Exit Sub
      Next
      Exit For
    End If
  Next
  
  'Try eliminating operator on the left
  For e = i - 1 To 1 Step -1
    If InStr("{[(", Mid(txt, e, 1)) > 0 Then
      Exit For
    ElseIf InStr(cWHITESPACE, Mid(txt, e, 1)) = 0 Then
      For s = e To 1 Step -1
        If InStr("{[()]}" & cWHITESPACE, Mid(txt, s, 1)) > 0 Then txt = Left(txt, s) & Mid(txt, e + 1): i = s + 1: Exit Sub
      Next
      Exit For
    End If
  Next
End Sub


'Move layout content structure from a to b and clear a
Private Sub MoveContentLayout(ByRef a As LayoutFormat, ByRef b As LayoutFormat)
  Dim i As Long
  
  For i = 0 To UBound(a.Settings)
    b.Settings(i) = a.Settings(i)
    a.Settings(i) = ""
  Next
  b.FormButtons = a.FormButtons
  b.MaxRows = a.MaxRows
  
  b.Elements = a.Elements
  ReDim b.LayoutType(b.Elements)
  ReDim b.RowAttributes(b.Elements)
  ReDim b.Attributes(b.Elements)
  ReDim b.Param(b.Elements)
  ReDim b.Special(b.Elements)
  
  For i = 0 To b.Elements - 1
    b.LayoutType(i) = a.LayoutType(i)
    b.RowAttributes(i) = a.RowAttributes(i)
    b.Attributes(i) = a.Attributes(i)
    b.Param(i) = a.Param(i)
    b.Special(i) = a.Special(i)
  Next
  
  a.Elements = 0
  a.FormButtons = 0
  Erase a.LayoutType
  Erase a.RowAttributes
  Erase a.Attributes
  Erase a.Param
  Erase a.Special
End Sub

'Extract an element or elements from the string delimited expression
'Private Function Extract(Expression As String, Element As Long, Optional Onward As Boolean = False, Optional DELIMITER As String = ";") As String
Private Function Extract(Expression As String, element As Long, Optional Onward As Boolean = False) As String
  Dim i As Long, j As Long
  Expression = Replace(Expression, "\;", cSPACER)

  i = 1
  Do While element > 0
    j = InStr(i, Expression, ";")

    If j > 0 Then
      If element = 1 Then
        If Onward Then Extract = Mid(Expression, i) Else Extract = Mid(Expression, i, j - i)
        Exit Do
      End If
    ElseIf element = 1 Then
      Extract = Mid(Expression, i): Exit Do
    Else
      Extract = Empty: Exit Do
    End If

    i = j + 1
    element = element - 1
  Loop

  Extract = Replace(Extract, cSPACER, "\;")
End Function

Private Function ExtractRegEx(Expression As String, element As Long, Optional Onward As Boolean = False) As String
  Dim i As Long, regex As New RegExp, mc As MatchCollection, Elements() As String
  
  regex.Global = True
  regex.MultiLine = True
  regex.pattern = "(\s*""(?:[^""]|"""")*""\s*|\s*[^;]*)"
  
  Set mc = regex.Execute(Trim(";" & Expression))
  If element <= mc.count Then
    ReDim Elements(mc.count)
    For i = 1 To mc.count - 1 Step 2
      Elements(i \ 2) = mc.Item(i).value
    Next
    ExtractRegEx = Trim(Elements(element - 1))
    
    If Onward Then
          
    Else
      If Left(ExtractRegEx, 1) = """" Then ExtractRegEx = Mid(ExtractRegEx, 2, Len(ExtractRegEx) - 2)
    End If
  Else
    ExtractRegEx = ""
  End If
End Function

Private Sub ImageMap(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String)
  Dim i As Integer, c As Integer
  Dim anchor As Boolean
  Dim fldValue As Variant, fldName As String, fldType As ADODB.DataTypeEnum
  Dim arg As String, tmpStr As String, tmpRS As ADODB.Recordset
  Dim htmlHref As String, htmlAlt As String
  
  ParseLayoutString LayoutString
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence

  If pContentLayout.Settings(eSetImage) = "" Or (pContentLayout.Settings(eSetKey) = "" And Not rs Is Nothing) Then
    Err.Raise eObjectError + eErrImageMap, "eSite.WebPage", LoadErrString(eErrImageMap)
    Exit Sub
  End If

  pASPResponse.Write "<nav" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteImageMap", cssClass) & "'>"
  
  SetupContent refid
  
  'Insert map
  pASPResponse.Write "<img style='border:0px' src='" & pContentLayout.Settings(eSetImage) & "' usemap='#map" & refid & "' alt='map'/><map name='map" & refid & "'>"
  
  With Connect.Execute("SELECT fKeyValue, fShape, fCoords FROM eSiteImageMaps WHERE fImage='" & Replace(pContentLayout.Settings(eSetImage), "'", "''") & "'")
    Do Until .EOF
      If rs Is Nothing Then
        htmlHref = .Fields(0).value
        
        If IsNumeric(htmlHref) Then
          Set tmpRS = peSiteConnections("esite").Execute("SELECT fTemplate FROM eSitePages WHERE fId=" & htmlHref)
          If Not tmpRS.EOF Then
            htmlHref = "href='" & tmpRS.Fields(0).value & "?*p=" & htmlHref & "'"
          Else
            htmlHref = "href='default.asp?*p=" & htmlHref & "'"
          End If
          Set tmpRS = Nothing
        Else
          htmlHref = "href='" & AttributeEncode(Evaluate(htmlHref)) & "'"
        End If
        
        pASPResponse.Write "<area " & htmlHref & " shape='" & .Fields(1).value & "' coords='" & .Fields(2).value & "'/>"
      Else
        rs.MoveFirst
        Do Until rs.EOF
          If CStr(rs.Fields(pContentLayout.Settings(eSetKey)).value) = .Fields(0).value Then Exit Do
          rs.MoveNext
        Loop
      
        If Not rs.EOF Then
          i = 0
          c = 0
          
          htmlHref = ""
          htmlAlt = ""
          
          While i < pContentLayout.Elements
            If c < rs.Fields.count Then
              fldName = rs.Fields(c).Name
              fldType = rs.Fields(c).Type
              
              Select Case fldType
              Case adDate, adDBDate, adDBTime, adDBTimeStamp
                If Not IsNull(rs.Fields(c).value) Then fldValue = rs.Fields(c).value Else fldValue = ""
              Case Else
                fldValue = rs.Fields(c).value & ""
              End Select
            Else
              fldValue = ""
              fldName = "Fld" & refid & "_" & c
              fldType = -1
            End If
        
            If i = pContentLayout.Elements Then i = pContentLayout.Elements - 1
            
            tmpStr = pContentLayout.Param(i)
        
            Select Case pContentLayout.LayoutType(i)
            Case eLayoutTypeText
              If pContentLayout.Special(i) Then tmpStr = AttributeEncode(tmpStr)
              If anchor Then
                htmlHref = htmlHref & IIf(arg = "", "", "?" & arg) & """"
                htmlAlt = tmpStr
              End If
              anchor = False
              c = c - 1
        
            Case eLayoutTypeField
              tmpStr = FormatField(fldValue, Evaluate(pContentLayout.Param(i)), fldType)
              If pContentLayout.Special(i) Then tmpStr = AttributeEncode(tmpStr)
            
              If anchor Then
                htmlHref = htmlHref & IIf(arg = "", "", "?" & arg) & """"
                htmlAlt = tmpStr
              End If
              anchor = False
        
            Case eLayoutTypeAnchor
              arg = ""
              
              If tmpStr = "" And IsNumeric(fldValue) Then tmpStr = "*p"
              
              If tmpStr = "" Then
                htmlHref = IIf(pContentLayout.Special(i), "target='_blank'", "") & " href=""" & fldValue
              Else
                If tmpStr = "*p" And IsNumeric(fldValue & "") Then
                  Set tmpRS = peSiteConnections("esite").Execute("SELECT fTemplate FROM eSitePages WHERE fId=" & fldValue)
                  If Not tmpRS.EOF Then
                    htmlHref = IIf(pContentLayout.Special(i), "target='_blank' ", "") & "href=""" & tmpRS.Fields(0).value
                  Else
                    htmlHref = IIf(pContentLayout.Special(i), "target='_blank' ", "") & "href=""default.asp"
                  End If
                  Set tmpRS = Nothing
                  arg = "*p=" & fldValue
                  c = c + 1
'                ElseIf Left(fldValue, 8) = "refresh:" Then
'                  htmlHref = fldValue
                Else
                  htmlHref = IIf(pContentLayout.Special(i), "target='_blank' ", "") & "href=""" & Evaluate(tmpStr, , , True)
                End If
                c = c - 1
              End If
              anchor = True
        
            Case eLayoutTypeParameter
              If pContentLayout.Param(i) = "." Then
                arg = ProcessRequest("*p", , Request)
                c = c - 1
              Else
                fldValue = FormatField(fldValue, "", fldType)
                tmpStr = Extract(pContentLayout.Param(i), 1): If tmpStr <> "" Then fldName = tmpStr
                tmpStr = Extract(pContentLayout.Param(i), 2): If tmpStr <> "" Then fldValue = Evaluate(tmpStr, , , True): c = c - 1
                arg = ProcessRequest(fldName, (fldValue), arg, pContentLayout.Special(i))
              End If
        
            Case eLayoutTypeBackup
              c = IIf(c = 0, -1, c - 2)
        
            Case eLayoutTypeSkip
            Case Else
              c = c - 1
            End Select
        
            c = c + 1
            i = i + 1
          Wend
          
          'Insert image map hot spot
          If htmlHref <> "" Then
            pASPResponse.Write "<area " & htmlHref & IIf(htmlAlt = "", "", " alt='" & htmlAlt & "'") & " shape='" & .Fields(1).value & "' coords='" & .Fields(2).value & "'/>"
          End If
        End If
      End If
        
      .MoveNext
    Loop
  End With
  
  pASPResponse.Write "</map>"
  
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></nav>"
End Sub

Private Sub GetLCID(lang As String)
  Dim lngKeyHandle As Long
  Dim lngCurIdx As Long
  Dim strValue As String
  Dim lngValueLen As Long
  Dim strData As String
  Dim lngDataLen As Long

  On Error Resume Next
  
  If RegOpenKeyEx(HKEY_CLASSES_ROOT, "MIME\Database\Rfc1766", 0&, KEY_READ, lngKeyHandle) = ERROR_SUCCESS Then
    lngCurIdx = 0
    
    Do While True
      lngValueLen = 128
      strValue = String(lngValueLen, 0)
      
      lngDataLen = 128
      strData = String(lngDataLen, 0)
      
      If RegEnumValue(lngKeyHandle, lngCurIdx, ByVal strValue, lngValueLen, 0&, REG_DWORD, ByVal strData, lngDataLen) = ERROR_SUCCESS Then
        If lang = Left(strData, IIf(Err.number = 0, InStr(strData, ";") - 1, 2)) Then
          Err.Clear
          pASPSession.LCID = CLng("&H0" & Left(strValue, lngValueLen))
          If Err.number = 0 Then Exit Sub
        End If
      Else
        Exit Do
      End If
    
      lngCurIdx = lngCurIdx + 1
    Loop
     
    RegCloseKey lngKeyHandle
  End If
End Sub



Private Function MyBool(v As Variant) As Integer
  On Error Resume Next
  MyBool = CBool(v)
  If MyBool Then MyBool = 1 Else MyBool = 0
End Function

Private Function IsVisible(pageId As Long, ContentId As Long) As Boolean
  Dim siteId As Long, areaId As Long, check As Variant, entity As Long, homepage As Boolean, qry As String, forcedVisibility As String
  
  If ContentId = -1 Then
    qry = "SELECT eSiteAreas.fSiteId, eSitePages.fAreaId, eSitePages.fId, eSiteSites.fHomePage, eSitePages.fSettings" & _
    " FROM eSiteSites, eSiteAreas, eSitePages" & _
    " WHERE eSiteSites.fId = eSiteAreas.fSiteId AND eSiteAreas.fId = eSitePages.fAreaId AND eSitePages.fId = " & pageId
  Else
    qry = "SELECT eSiteAreas.fSiteId, eSitePages.fAreaId, eSitePages.fId, eSiteSites.fHomePage" & _
    " FROM eSiteSites, eSiteAreas, eSitePages, eSiteContents" & _
    " WHERE eSiteSites.fId = eSiteAreas.fSiteId AND eSiteAreas.fId = eSitePages.fAreaId AND eSitePages.fId = eSiteContents.fPageId AND eSiteContents.fId = " & ContentId
  End If
  
  'Home page always visible
  With Connect.Execute(qry)
    If .EOF Then GoTo checkSetting
      
    siteId = .Fields(0).value
    areaId = .Fields(1).value
    pageId = .Fields(2).value
    If pageId = .Fields(3).value Then homepage = True
    
    If ContentId = -1 Then
      forcedVisibility = LocalizedText(.Fields(4).value) 'Page visible setting
    Else
      forcedVisibility = pContentLayout.Settings(eSetVisible) 'Content visible setting
    End If
  End With
  
  entity = peSiteLoginId

  If ContentId <> -1 Then check = CheckVisibility(entity, "fContentId", ContentId)
  
  If homepage Then GoTo checkSetting
  
  If IsEmpty(check) Then
    check = CheckVisibility(entity, "fPageId", pageId)
    If IsEmpty(check) Then
      check = CheckVisibility(entity, "fAreaId", areaId)
      If IsEmpty(check) Then
        check = CheckVisibility(entity, "fSiteId", siteId)
      End If
    End If
  End If

checkSetting:
  If IsEmpty(check) Then IsVisible = homepage Else IsVisible = check
  
  'If the page or content is visible then consider the object visible setting
  If IsVisible And forcedVisibility <> "" Then IsVisible = MyBool(Evaluate(forcedVisibility))
End Function

Private Function CheckVisibility(entity As Long, fieldName As String, fieldValue As Long) As Variant
  If fieldName = "fAreaId" Then
    Do While fieldValue > 0
      With Connect.Execute("SELECT fVisibility FROM eSiteAuthorizations WHERE fEntityId IN (SELECT fParentId FROM eSiteRelations WHERE fChildId=" & entity & ") AND fAreaId=" & fieldValue)
        While Not .EOF
          If IsEmpty(CheckVisibility) Then
            CheckVisibility = CBool(.Fields(0).value)
          Else
            CheckVisibility = CheckVisibility Or CBool(.Fields(0).value)
          End If
          .MoveNext
        Wend
        
        If Not IsEmpty(CheckVisibility) Then Exit Do
      End With
  
      With Connect.Execute("SELECT fParentArea FROM eSiteAreas WHERE fId=" & fieldValue)
        If IsNull(.Fields(0).value) Then Exit Do
        fieldValue = .Fields(0).value
      End With
    Loop
  Else
    With Connect.Execute("SELECT fVisibility FROM eSiteAuthorizations WHERE fEntityId IN (SELECT fParentId FROM eSiteRelations WHERE fChildId=" & entity & ") AND " & fieldName & "=" & fieldValue)
      While Not .EOF
        If IsEmpty(CheckVisibility) Then
          CheckVisibility = CBool(.Fields(0).value)
        Else
          CheckVisibility = CheckVisibility Or CBool(.Fields(0).value)
        End If
        .MoveNext
      Wend
    End With
  End If
End Function


Private Sub Calendars(refid As Long, cssClass As String, rs As ADODB.Recordset, LayoutString As String)
  Dim startDay As Date, currentDay As Date, i As Integer, c As Integer, short As Boolean, mode As Integer
  
  ParseLayoutString LayoutString
  If Not rs Is Nothing And pContentLayout.Elements = 2 Then ParseLayoutString LayoutString & "\r" & String(rs.Fields.count, "f")
  
  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
  pLastVisibleSequence = pCurrentSequence

  If Not rs Is Nothing Then
    If Not rs.EOF Then
      If Not IsDate(rs.Fields(0).value) Then
        Err.Raise eObjectError + eErrNotDate, "eSite.WebPage", LoadErrString(eErrNotDate)
        Exit Sub
      End If
    End If
  End If

  pASPResponse.Write "<article" & pContentLayout.Settings(eSetLive) & " id='CC" & pContentLayout.Settings(eSetId) & "' " & pCurrentContentAttributes & ">"
  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & SetCSSClass("eSiteCalendar", cssClass) & "'>"
  SetupContent refid

  If IsDate(RequestQueryString("*d" & refid)) Then
    currentDay = CDate(LocalizeDate(RequestQueryString("*d" & refid), pASPSession.LCID, GetThreadLocale))
  Else
    currentDay = Date
  End If
  
  If pContentLayout.Settings(eSetMode) = "" Then pContentLayout.Settings(eSetMode) = 3
  mode = CInt(Left(pContentLayout.Settings(eSetMode), 1))
  short = MyBool(pContentLayout.Settings(eSetShort))
  
  If Not IsNumeric(pContentLayout.Settings(eSetCols)) Then pContentLayout.Settings(eSetCols) = 1
  If Not IsNumeric(pContentLayout.Settings(eSetRows)) Then pContentLayout.Settings(eSetRows) = 1
  
  Select Case mode
  Case 1 'Day
    startDay = currentDay
  Case 2 'Week
    startDay = currentDay - Weekday(currentDay, CInt(LocalizeInfo(pASPSession.LCID, LOCALE_IFIRSTDAYOFWEEK)) + 1) + 1
  Case Else 'Month
    startDay = DateSerial(Year(currentDay), Month(currentDay), 1)
  End Select

  'Grid
  pASPResponse.Write "<table style='width:100%'><tbody>"
  For c = 1 To pContentLayout.Settings(eSetRows)
    pASPResponse.Write "<tr>"
    For i = 1 To pContentLayout.Settings(eSetCols)
      pASPResponse.Write "<td>"
      Calendar refid, rs, currentDay, mode, short
      pASPResponse.Write "</td>"
    Next
    pASPResponse.Write "</tr>"
  Next
  pASPResponse.Write "</tbody></table>"
  
  'Scroll by month, week or day
  i = pContentLayout.Settings(eSetRows) * pContentLayout.Settings(eSetCols)
  startDay = startDay - Choose(mode, i, i * 7, currentDay - startDay - 15)
  
  
  If MyBool(pContentLayout.Settings(eSetRefresh)) = 1 Then
    Dim href As String
    href = pASPRequest.ServerVariables("URL") & "?*p=" & pASPRequest.QueryString("*p") & "&*r=" & refid & "&@@when"
  
    pASPResponse.Write "<div class='eSiteScroll'><table><tbody><tr><td>"
    pASPResponse.Write "<a href=""" & Replace(href, "@@when", ProcessRequest("*d" & refid, LocalizeDate(CStr(startDay), GetThreadLocale, pASPSession.LCID), "")) & """>" & LocalizedText(eLocalizePrevious) & "</a> "
    pASPResponse.Write "<a href=""" & Replace(href, "@@when", ProcessRequest("*d" & refid, LocalizeDate(CStr(Date), GetThreadLocale, pASPSession.LCID), "")) & """>" & LocalizedText(eLocalizeToday) & "</a> "
    pASPResponse.Write "<a href=""" & Replace(href, "@@when", ProcessRequest("*d" & refid, LocalizeDate(CStr(currentDay), GetThreadLocale, pASPSession.LCID), "")) & """>" & LocalizedText(eLocalizeNext) & "</a>"
    pASPResponse.Write "</td></tr></tbody></table></div>"
  Else
    pASPResponse.Write "<div class='eSiteScroll'><table><tbody><tr><td>" & _
      "<a href='" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*d" & refid, LocalizeDate(CStr(startDay), GetThreadLocale, pASPSession.LCID)) & "'>" & LocalizedText(eLocalizePrevious) & "</a> " & _
      "<a href='" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*d" & refid, LocalizeDate(CStr(Date), GetThreadLocale, pASPSession.LCID)) & "'>" & LocalizedText(eLocalizeToday) & "</a> " & _
      "<a href='" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*d" & refid, LocalizeDate(CStr(currentDay), GetThreadLocale, pASPSession.LCID)) & "'>" & LocalizedText(eLocalizeNext) & "</a>" & _
      "</td></tr></tbody></table></div>"
  End If
  
  pASPResponse.Write "</div>"
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
  pASPResponse.Write "</div></div></article>"
  
'  pASPSession("eSiteCurrent") = Empty
End Sub


Private Function Secure(iGUID As String, value As String, Optional reset As Boolean = False) As String
  Dim udtGUID As GUID, sGUID As String
  
  If reset Then
    While pSecured.count > 0
      pSecured.Remove 1
    Wend
  End If
  
  On Error Resume Next
  
  If iGUID <> "" Then
    Secure = pSecured(iGUID)
  ElseIf CoCreateGuid(udtGUID) = 0 Then
    sGUID = String$(38, 0)
    StringFromGUID2 udtGUID, StrPtr(sGUID), 39
    pSecured.Add value, sGUID
    Secure = sGUID
  End If
End Function


Private Function LoadErrString(errNumber As Long) As String
  With Connect.Execute("SELECT fText FROM eSiteTexts WHERE fId=" & errNumber & " AND fLanguage='" & pASPSession("eSiteSessionLanguage") & "'")
    If .EOF Then
      LoadErrString = LoadResString(-errNumber)
    Else
      LoadErrString = .Fields(0).value
    End If
  End With
End Function

'Private Sub CubeSettings(refid As Long, CSSClass As String, cnn As ADODB.Connection, Cube As String, LayoutString As String)
'  Dim layout As String, rs As ADODB.Recordset, i As Integer, url As String
'
'  ParseLayoutString LayoutString
'
'  If Not IsVisible(-1, pCurrentContent) Then Exit Sub
'  pLastVisibleSequence = pCurrentSequence
'
'  pASPResponse.Write "<div " & pContentLayout.Settings(eSetAttributes) & " id='CD" & pContentLayout.Settings(eSetId) & "' class='" & IIf(CSSClass = "", "eSiteCubeSettings", CSSClass) & "'>"
'
'  SetupContent refid
'
'  'Database: Cubes, dimensions, levels, measures
'  'adSchemaCubes [CUBE_NAME]
'  'adSchemaDimensions [DIMENSION_NAME, DIMENSION_UNIQUE_NAME]
'  'adSchemaLevels [LEVEL_NAME, LEVEL_UNIQUE_NAME]
'  'adSchemaMeasures [MEASURE_NAME, MEASURE_UNIQUE_NAME]
'  'Cubes
'  pASPResponse.Write "<table><thead><tr><td colspan='2'><label>Cube:</label></td><td colspan='" & IIf(MyBool(pContentLayout.Settings(eSetShort))=1, 3, 4) & "'>"
'  If Cube = "" Then
'    Cube = RequestQueryString("*c" & refid)
'    url = "'" & pASPRequest.ServerVariables("URL") & "?" & ProcessRequest("*c" & refid) & "&*c" & refid & "='+this.options[this.selectedIndex].text"
'    pASPResponse.Write "<select name='eSiteCube' onchange='window.location=" & url & "'>"
'    With cnn.OpenSchema(adSchemaCubes)
'      Do Until .EOF
'        If Cube = "" Then Cube = .Fields("CUBE_NAME").value
'        pASPResponse.Write "<option " & IIf(Cube = .Fields("CUBE_NAME").value, "selected='selected'", "") & ">" & .Fields("CUBE_NAME").value & "</option>"
'        .MoveNext
'      Loop
'    End With
'    pASPResponse.Write "</select>"
'  Else
'    pASPResponse.Write Cube
'  End If
'  pASPResponse.Write "</td></tr>"
'
'  'Measures
'  pASPResponse.Write "<tr><td colspan='2'><label>Measures:</label></td><td colspan='" & IIf(MyBool(pContentLayout.Settings(eSetShort))=1, 3, 4) & "'><table><tr>"
'  Set rs = cnn.OpenSchema(adSchemaMeasures, Array(Empty, Empty, Cube))
'  With rs
'      i = 0
'      Do Until .EOF
'        If i <> 0 And i Mod 4 = 0 Then pASPResponse.Write "</tr><tr>"
'        pASPResponse.Write "<td><input type='checkbox' name='" & .Fields("MEASURE_UNIQUE_NAME").value & "'/>" & .Fields("MEASURE_NAME").value & "</td>"
'        .MoveNext
'        i = i + 1
'      Loop
'  End With
'  pASPResponse.Write "</tr></table></td></tr>"
'
'  'Dimensions
'  pASPResponse.Write "<tr><th></th><th>Show as</th><th>Dimension</th><th>Level</th>" & IIf(MyBool(pContentLayout.Settings(eSetShort))=1, "", "<th>Condition</th>") & "</tr>"
'  pASPResponse.Write "</thead><tbody>"
'  With cnn.OpenSchema(adSchemaDimensions, Array(Empty, Empty, Cube))
'    Do Until .EOF
'      If .Fields("DIMENSION_TYPE").value <> 2 Then 'MD_DIMTYPE_MEASURE
'        pASPResponse.Write "<tr><td><img src='images/esite/updown.gif'/><input type='hidden' name='eSiteCubeOrder' value='" & i & "'/></td>"
'        pASPResponse.Write "<td><select name='eSiteCubePosition'><option></option><option>Row</option><option>Column</option></select></td>"
'        pASPResponse.Write "<td>" & .Fields("DIMENSION_NAME").value & "</td>"
'
'        pASPResponse.Write "<td><select name='" & .Fields("DIMENSION_UNIQUE_NAME").value & "'>"
'        Set rs = cnn.OpenSchema(adSchemaLevels, Array(Empty, Empty, Cube, .Fields("DIMENSION_UNIQUE_NAME").value))
'        With rs
'          Do Until .EOF
'            pASPResponse.Write "<option value='" & .Fields("LEVEL_UNIQUE_NAME").value & "'>" & .Fields("LEVEL_NAME").value & "</option>"
'            .MoveNext
'          Loop
'        End With
'        pASPResponse.Write "</select></td>"
'
'        If MyBool(pContentLayout.Settings(eSetShort)) = 0 Then pASPResponse.Write "<td><input type='text' name='" & .Fields("DIMENSION_UNIQUE_NAME").value & "'/><td>"
'        pASPResponse.Write "</tr>"
'      End If
'      .MoveNext
'    Loop
'  End With
'  pASPResponse.Write "</tbody></table>"
'
'  pASPResponse.Write "</div>"
'  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "</fieldset>"
'  If pContentLayout.Settings(eSetFooter) <> "" Then EmbedContent "eSiteFooter", pContentLayout.Settings(eSetFooter)
'  pASPResponse.Write "</div></div>"
'End Sub
'
Private Function Crypt(msg As String) As String
    Dim i As Integer, seed As Integer, c As Integer, check As Integer
    
    seed = CInt(Rnd() * 89) + 10
    Crypt = seed
    check = 0
    For i = 1 To Len(msg)
        c = Asc(Mid(msg, i, 1)) Xor ((i + seed) Mod 255)
        check = (check Xor c) And 255
        Crypt = Crypt & format(c, "000")
    Next
    Crypt = Crypt & format(check, "000")
End Function

Private Function DeCrypt(msg As String) As String
    Dim i As Integer, seed As Integer, c As Integer, check As Integer
    
    If msg <> "" Then
      seed = CInt(Left(msg, 2))
      check = 0
      For i = 1 To Len(msg) \ 3 - 1
          c = CInt(Mid(msg, i * 3, 3))
          check = (check Xor c) And 255
          DeCrypt = DeCrypt & Chr(c Xor ((i + seed) Mod 255))
      Next
      If Right(msg, 3) <> format(check, "000") Then DeCrypt = ""
    End If
End Function


Private Sub EmbedContent(cssClass As String, txt As String, Optional wrap As Boolean = True)
  If Left(cssClass, 11) = "eSiteNoData" And wrap Then
    pASPResponse.Write "<div" & pContentLayout.Settings(eSetLive) & " id='CC" & pCurrentContent & "' " & pCurrentContentAttributes & ">"
    pASPResponse.Write "<div id='CD" & pCurrentContent & "' class='" & cssClass & "'>"
    If IsNumeric(txt) Then
      RenderContent CInt(txt), ""
    Else
      pASPResponse.Write txt
    End If
    pASPResponse.Write "</div></div>"
  Else
    Dim semantic As String
    semantic = "div"
    If cssClass = "eSiteHeader" Then
      semantic = "header"
    ElseIf cssClass = "eSiteFooter" Then
      semantic = "footer"
    End If
  
    pASPResponse.Write "<" & semantic & " class='" & cssClass & "'>"
    If IsNumeric(txt) Then
      RenderContent CInt(txt), ""
    Else
      pASPResponse.Write txt
    End If
    pASPResponse.Write "</" & semantic & ">"
  End If
End Sub


' Replace single and double quotes
Private Function AttributeEncode(ByVal code As String) As String
  ' Do not encode UTF &#0000; simply replace the & then put it back
  Dim regex As New RegExp, ma As Match, recode As String
  
  regex.pattern = "(&#\d+;)+?"
  regex.Global = True
  If regex.Test(code) Then
    recode = code
    For Each ma In regex.Execute(code)
      Mid$(recode, ma.FirstIndex + 1, 1) = cSEPARATOR
    Next
    recode = Replace(Replace(pASPServer.HTMLEncode(recode), "'", "&#39;"), """", "&#34;")
    AttributeEncode = Replace(recode, cSEPARATOR, "&")
  Else
    AttributeEncode = Replace(Replace(pASPServer.HTMLEncode(code), "'", "&#39;"), """", "&#34;")
  End If
End Function

Private Function SetupContent(ByVal refid As Integer) As String
  Dim tmpStr As String, flag As Boolean

  If pContentLayout.Settings(eSetCaption) <> "" Then
    flag = MyBool(pContentLayout.Settings(eSetCollapsible))
  
    ' Save display state in eSiteCS cookie
    If flag Then
      If InStr(pASPRequest.Cookies("eSiteCS"), "CS" & refid & ",") > 0 Then
        tmpStr = "<img src='images/esite/minus.gif' onclick='eSiteCS(this, ""CS" & refid & """)' alt=''/> "
      Else
        tmpStr = "<img src='images/esite/plus.gif' onclick='eSiteCS(this, ""CS" & refid & """)' alt=''/> "
      End If
    End If
  
    pASPResponse.Write "<h1 class='eSiteCaption'>" & tmpStr
    If IsNumeric(pContentLayout.Settings(eSetCaption)) Then
      RenderContent CInt(pContentLayout.Settings(eSetCaption)), ""
    Else
      pASPResponse.Write pContentLayout.Settings(eSetCaption)
    End If
    pASPResponse.Write "</h1>"
  End If
  
  If flag Then
    pASPResponse.Write "<div id='CS" & refid & "' style='display: " & _
      IIf(InStr(pASPRequest.Cookies("eSiteCS"), "CS" & refid & ",") > 0, "block", "none") & _
      "'>"
  Else
    pASPResponse.Write "<div>"
  End If
  
  If pContentLayout.Settings(eSetHeader) <> "" Then EmbedContent "eSiteHeader", pContentLayout.Settings(eSetHeader)
  If pContentLayout.Settings(eSetFrame) <> "" Then pASPResponse.Write "<fieldset><legend>" & pContentLayout.Settings(eSetFrame) & "</legend>"
 
  pASPResponse.Write "<div class='eSiteBody'>"
End Function

Private Function SetCSSClass(defaultCSSClass As String, cssClass As String)
  If (cssClass = "") Then SetCSSClass = defaultCSSClass Else SetCSSClass = cssClass
End Function

' Accept a byte array containing UTF-8 data and convert it to a string
Private Function ConvertUtf8BytesToString(ByRef data() As Byte, ByVal start As Integer, ByVal count As Integer) As String
    Dim objStream As ADODB.Stream, buffer() As Byte, i As Integer
    
    ConvertUtf8BytesToString = ""
    
    If count > 0 Then
      ReDim buffer(0 To count - 1)
      For i = start To start + count - 1
        buffer(i - start) = data(i)
      Next
      
      ' init stream
      Set objStream = New ADODB.Stream
      objStream.Charset = "UTF-8"
      objStream.mode = adModeReadWrite
      objStream.Type = adTypeBinary
      objStream.Open
      
      ' write bytes into stream
      objStream.Write buffer
      objStream.Flush
      
      ' rewind stream and read text
      objStream.Position = 0
      objStream.Type = adTypeText
      ConvertUtf8BytesToString = objStream.ReadText
      
      ' close up and return
      objStream.Close
    End If
End Function

Private Function FormatType(edit As Boolean, dataType As ADODB.DataTypeEnum, format As String) As String
  Dim formats() As String
  
  formats = Split(format & "|", "|")
  
  If edit Then
    FormatType = "text"
    If formats(1) = "" Then
      If Not pASPApplication("eSiteSetInputType") Then
        'Nop
      ElseIf dataType = adDate Or (adDBDate <= dataType And dataType <= adDBTimeStamp) Then
        FormatType = "datetime-local"
      ElseIf dataType = adNumeric Or (adSmallInt <= dataType And dataType <= adCurrency) Or (adDecimal <= dataType And dataType <= adUnsignedBigInt) Then
        FormatType = "number"
      End If
    ElseIf InStr(",color,date,datetime,datetime-local,email,image,month,number,range,search,tel,time,url,week,", "," & formats(1) & ",") > 0 Then
      FormatType = formats(1)
    End If
  Else
    FormatType = formats(0)
  End If
End Function

Attribute VB_Name = "modPower"
Option Explicit

'Keeping the PC awake (WORKPLAN T1.1) and reading when Windows would sleep, turn the display off or start
'the screensaver (T1.2).
'
'PowerHold never writes a system setting (CLAUDE.md): a hold is a power request of this process, and Windows
'drops it when the process ends, so PowerHold cannot leave the PC stuck awake.
'
'Windows 7 and later: one power request (PowerCreateRequest) with a reason that "powercfg /requests" shows.
'Older Windows: SetThreadExecutionState. VB6 resolves a Declare only when it is first called, so the
'functions Windows XP lacks are declared normally and only called after GetProcAddress has found them.

Private Const ES_CONTINUOUS As Long = &H80000000
Private Const ES_SYSTEM_REQUIRED As Long = &H1
Private Const ES_DISPLAY_REQUIRED As Long = &H2

Private Const POWER_REQUEST_CONTEXT_VERSION As Long = 0
Private Const POWER_REQUEST_CONTEXT_SIMPLE_STRING As Long = &H1
Private Const POWER_REQUEST_DISPLAY As Long = 0  'PowerRequestDisplayRequired
Private Const POWER_REQUEST_SYSTEM As Long = 1   'PowerRequestSystemRequired
Private Const INVALID_HANDLE_VALUE As Long = -1

Private Const SPI_GETSCREENSAVETIMEOUT As Long = 14
Private Const SPI_GETSCREENSAVEACTIVE As Long = 16

Private Const HKEY_CURRENT_USER As Long = &H80000001
Private Const KEY_QUERY_VALUE As Long = &H1
Private Const REG_SZ As Long = 1
Private Const REG_EXPAND_SZ As Long = 2

Private Const AC_LINE_OFFLINE As Byte = 0
Private Const BATTERY_FLAG_NONE As Byte = 128
Private Const BATTERY_FLAG_UNKNOWN As Byte = 255

Private Const HOLD_REASON As String = "PowerHold: keeping the PC awake for a stress run"

'The power plan settings (Windows Vista and later).
Private Const GUID_SLEEP_SUBGROUP As String = "{238C9FA8-0AAD-41ED-83F4-97BE242C8F20}"
Private Const GUID_STANDBY_TIMEOUT As String = "{29F6C1DB-86DA-48C5-9FDB-F2B67B1F44DA}"
Private Const GUID_VIDEO_SUBGROUP As String = "{7516B95F-F776-4464-8C53-06167F40CC99}"
Private Const GUID_VIDEO_POWERDOWN_TIMEOUT As String = "{3C0BC021-C8A8-4E07-A973-6B14CBCB2B7E}"

'Windows XP: offsets in POWER_POLICY, which starts with a USER_POWER_POLICY.
Private Const PP_IDLE_ACTION_AC As Long = 4     'IdleAc.Action (0 = PowerActionNone: never sleeps)
Private Const PP_IDLE_ACTION_DC As Long = 16
Private Const PP_IDLE_TIMEOUT_AC As Long = 28   'seconds
Private Const PP_IDLE_TIMEOUT_DC As Long = 32
Private Const PP_VIDEO_TIMEOUT_AC As Long = 56
Private Const PP_VIDEO_TIMEOUT_DC As Long = 60
Private Const POLICY_BUFFER As Long = 1023      'bytes - 1; both XP structures are well under 1 KB

Private Type REASON_CONTEXT
  Version As Long
  Flags As Long
  SimpleReasonString As Long  'pointer to a Unicode string: the first member of the union
  Padding(2) As Long          'the rest of the union (its detailed form is 16 bytes)
End Type

Private Type GUID
  Data1 As Long
  Data2 As Integer
  Data3 As Integer
  Data4(7) As Byte
End Type

Private Type SYSTEM_POWER_STATUS
  ACLineStatus As Byte
  BatteryFlag As Byte
  BatteryLifePercent As Byte
  SystemStatusFlag As Byte
  BatteryLifeTime As Long
  BatteryFullLifeTime As Long
End Type

Private Type LASTINPUTINFO
  cbSize As Long
  dwTime As Long
End Type

'What the window shows (frmMain, PowerStatus.ctl). Times in seconds.
Public Type POWER_INFO
  OnBattery As Boolean
  HasBattery As Boolean
  BatteryPercent As Long      '0 to 100, -1 if unknown
  IdleSeconds As Long         'since the last keyboard or mouse input
  SleepTimeout As Long        '0 = never, -1 = unknown
  DisplayTimeout As Long      '0 = never, -1 = unknown
  ScreensaverTimeout As Long  '0 = no screensaver
End Type

Private Declare Function SetThreadExecutionState Lib "kernel32" (ByVal esFlags As Long) As Long
Private Declare Function PowerCreateRequest Lib "kernel32" (Context As REASON_CONTEXT) As Long
Private Declare Function PowerSetRequest Lib "kernel32" (ByVal PowerRequest As Long, ByVal RequestType As Long) As Long
Private Declare Function PowerClearRequest Lib "kernel32" (ByVal PowerRequest As Long, ByVal RequestType As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function GetSystemPowerStatus Lib "kernel32" (lpSystemPowerStatus As SYSTEM_POWER_STATUS) As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function GetLastInputInfo Lib "user32" (plii As LASTINPUTINFO) As Long
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uAction As Long, ByVal uParam As Long, lpvParam As Any, ByVal fuWinIni As Long) As Long
Private Declare Function PowerGetActiveScheme Lib "powrprof" (ByVal UserRootPowerKey As Long, ActivePolicyGuid As Long) As Long
Private Declare Function PowerReadACValueIndex Lib "powrprof" (ByVal RootPowerKey As Long, ByVal SchemeGuid As Long, SubGroupOfPowerSettingsGuid As GUID, PowerSettingGuid As GUID, AcValueIndex As Long) As Long
Private Declare Function PowerReadDCValueIndex Lib "powrprof" (ByVal RootPowerKey As Long, ByVal SchemeGuid As Long, SubGroupOfPowerSettingsGuid As GUID, PowerSettingGuid As GUID, DcValueIndex As Long) As Long
Private Declare Function GetCurrentPowerPolicies Lib "powrprof" (pGlobalPowerPolicy As Any, pPowerPolicy As Any) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As Long, pclsid As GUID) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, lpData As Any, lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long

Dim m_Checked As Boolean       'CheckApis has run
Dim m_HasRequests As Boolean   'power requests (Windows 7 and later)
Dim m_HasScheme As Boolean     'power plans (Windows Vista and later)
Dim m_HasPolicies As Boolean   'GetCurrentPowerPolicies (Windows XP)
Dim m_SleepGroup As GUID
Dim m_SleepTimeout As GUID
Dim m_VideoGroup As GUID
Dim m_VideoTimeout As GUID

Dim m_Request As Long          'the power request, 0 = none
Dim m_Reason As String         'its reason; kept while the request exists
Dim m_HeldSystem As Boolean
Dim m_HeldDisplay As Boolean
Dim m_LastError As String

'--- Holding ---

'Turns each hold on or off. Returns False (and HoldLastError says why) if Windows refused; the holds that
'did change keep their new state.
Public Function HoldSet(ByVal System As Boolean, ByVal Display As Boolean) As Boolean
  Dim ctx As REASON_CONTEXT, h As Long, f As Long, ok As Boolean
  CheckApis
  m_LastError = ""
  If m_HasRequests Then
    If m_Request = 0 Then
      If Not (System Or Display) Then
        HoldSet = True
        Exit Function
      End If
      m_Reason = HOLD_REASON
      ctx.Version = POWER_REQUEST_CONTEXT_VERSION
      ctx.Flags = POWER_REQUEST_CONTEXT_SIMPLE_STRING
      ctx.SimpleReasonString = StrPtr(m_Reason)
      h = PowerCreateRequest(ctx)
      If (h = 0) Or (h = INVALID_HANDLE_VALUE) Then
        m_LastError = ("Windows refused the power request (error " & CStr(Err.LastDllError) & ").")
        Exit Function
      End If
      m_Request = h
    End If
    ok = SetRequest(POWER_REQUEST_SYSTEM, System, m_HeldSystem)
    If SetRequest(POWER_REQUEST_DISPLAY, Display, m_HeldDisplay) = False Then ok = False
    HoldSet = ok
  Else
    f = ES_CONTINUOUS
    If System Then f = (f Or ES_SYSTEM_REQUIRED)
    If Display Then f = (f Or ES_DISPLAY_REQUIRED)
    If SetThreadExecutionState(f) = 0 Then
      m_LastError = "Windows refused to keep the PC awake (SetThreadExecutionState)."
      Exit Function
    End If
    m_HeldSystem = System
    m_HeldDisplay = Display
    HoldSet = True
  End If
End Function

'Ends both holds and closes the power request. Call it before the program ends (Windows would do it too).
Public Sub HoldRelease()
  Call HoldSet(False, False)
  If m_Request <> 0 Then
    Call CloseHandle(m_Request)
    m_Request = 0
  End If
  m_HeldSystem = False
  m_HeldDisplay = False
End Sub

Public Function HoldsSystem() As Boolean
  HoldsSystem = m_HeldSystem
End Function

Public Function HoldsDisplay() As Boolean
  HoldsDisplay = m_HeldDisplay
End Function

'True if the display hold also keeps the screensaver from starting: only power requests (Windows 7 and
'later) do. SetThreadExecutionState (XP, Vista) "does not stop the screen saver from executing" (Microsoft;
'seen in the XP VM, WORKPLAN T2.1).
Public Function HoldStopsScreensaver() As Boolean
  CheckApis
  HoldStopsScreensaver = m_HasRequests
End Function

Public Function HoldLastError() As String
  HoldLastError = m_LastError
End Function

Private Function SetRequest(ByVal RequestType As Long, ByVal Want As Boolean, Held As Boolean) As Boolean
  Dim r As Long
  If Want = Held Then
    SetRequest = True
    Exit Function
  End If
  If Want Then r = PowerSetRequest(m_Request, RequestType) Else r = PowerClearRequest(m_Request, RequestType)
  If r = 0 Then
    If Len(m_LastError) = 0 Then m_LastError = ("Windows refused the power request (error " & CStr(Err.LastDllError) & ").")
    Exit Function
  End If
  Held = Want
  SetRequest = True
End Function

'--- What Windows would do ---

Public Sub ReadPowerInfo(Info As POWER_INFO)
  Dim ps As SYSTEM_POWER_STATUS
  CheckApis
  With Info
    .OnBattery = False
    .HasBattery = False
    .BatteryPercent = -1
    If GetSystemPowerStatus(ps) <> 0 Then
      .OnBattery = (ps.ACLineStatus = AC_LINE_OFFLINE)
      .HasBattery = (((ps.BatteryFlag And BATTERY_FLAG_NONE) = 0) And (ps.BatteryFlag <> BATTERY_FLAG_UNKNOWN))
      If ps.BatteryLifePercent <= 100 Then .BatteryPercent = ps.BatteryLifePercent
    End If
    .IdleSeconds = IdleSeconds()
    ReadTimeouts .OnBattery, .SleepTimeout, .DisplayTimeout
    .ScreensaverTimeout = ScreensaverTimeout()
  End With
End Sub

Private Function IdleSeconds() As Long
  Dim lii As LASTINPUTINFO, t As Double
  lii.cbSize = Len(lii)
  If GetLastInputInfo(lii) = 0 Then Exit Function
  t = (Unsigned(GetTickCount()) - Unsigned(lii.dwTime))
  If t < 0 Then t = (t + 4294967296#)  'the tick count wrapped (every 49.7 days)
  IdleSeconds = CLng(Int(t / 1000#))
End Function

Private Function Unsigned(ByVal Value As Long) As Double
  If Value < 0 Then Unsigned = (CDbl(Value) + 4294967296#) Else Unsigned = CDbl(Value)
End Function

'The sleep and display-off timeouts of the active power plan, for the current power source.
Private Sub ReadTimeouts(ByVal OnBattery As Boolean, SleepTimeout As Long, DisplayTimeout As Long)
  Dim pScheme As Long, gp(POLICY_BUFFER) As Byte, pp(POLICY_BUFFER) As Byte
  SleepTimeout = -1
  DisplayTimeout = -1
  If m_HasScheme Then
    If PowerGetActiveScheme(0, pScheme) = 0 Then
      SleepTimeout = ReadSchemeValue(pScheme, m_SleepGroup, m_SleepTimeout, OnBattery)
      DisplayTimeout = ReadSchemeValue(pScheme, m_VideoGroup, m_VideoTimeout, OnBattery)
      Call LocalFree(pScheme)
    End If
  ElseIf m_HasPolicies Then
    If (GetCurrentPowerPolicies(gp(0), pp(0)) And &HFF&) <> 0 Then
      If OnBattery Then
        If LongAt(pp, PP_IDLE_ACTION_DC) = 0 Then SleepTimeout = 0 Else SleepTimeout = LongAt(pp, PP_IDLE_TIMEOUT_DC)
        DisplayTimeout = LongAt(pp, PP_VIDEO_TIMEOUT_DC)
      Else
        If LongAt(pp, PP_IDLE_ACTION_AC) = 0 Then SleepTimeout = 0 Else SleepTimeout = LongAt(pp, PP_IDLE_TIMEOUT_AC)
        DisplayTimeout = LongAt(pp, PP_VIDEO_TIMEOUT_AC)
      End If
    End If
  End If
End Sub

Private Function ReadSchemeValue(ByVal pScheme As Long, Group As GUID, Setting As GUID, ByVal OnBattery As Boolean) As Long
  Dim v As Long, r As Long
  If OnBattery Then
    r = PowerReadDCValueIndex(0, pScheme, Group, Setting, v)
  Else
    r = PowerReadACValueIndex(0, pScheme, Group, Setting, v)
  End If
  If r = 0 Then ReadSchemeValue = v Else ReadSchemeValue = -1
End Function

Private Function LongAt(Bytes() As Byte, ByVal Offset As Long) As Long
  Call CopyMemory(LongAt, Bytes(Offset), 4)
End Function

'The screensaver's timeout in seconds, or 0 if none is set. Windows 10 and later keep "ScreenSaveActive"
'on when the screensaver is "(None)": then only SCRNSAVE.EXE is missing.
Private Function ScreensaverTimeout() As Long
  Dim a As Long, t As Long
  If SystemParametersInfo(SPI_GETSCREENSAVEACTIVE, 0, a, 0) = 0 Then Exit Function
  If a = 0 Then Exit Function
  If Len(RegString(HKEY_CURRENT_USER, "Control Panel\Desktop", "SCRNSAVE.EXE")) = 0 Then Exit Function
  If SystemParametersInfo(SPI_GETSCREENSAVETIMEOUT, 0, t, 0) = 0 Then Exit Function
  If t > 0 Then ScreensaverTimeout = t
End Function

Private Function RegString(ByVal Root As Long, KeyName As String, ValueName As String) As String
  Dim hKey As Long, t As Long, n As Long, s As String
  If RegOpenKeyEx(Root, KeyName, 0, KEY_QUERY_VALUE, hKey) <> 0 Then Exit Function
  n = 1024
  s = String$(n, vbNullChar)
  If RegQueryValueEx(hKey, ValueName, 0, t, ByVal s, n) = 0 Then
    If (t = REG_SZ) Or (t = REG_EXPAND_SZ) Then RegString = Left$(s, (InStr(s, vbNullChar) - 1))
  End If
  Call RegCloseKey(hKey)
End Function

'--- Which functions this Windows has ---

Private Sub CheckApis()
  If m_Checked Then Exit Sub
  m_Checked = True
  m_HasRequests = HasExport("kernel32", "PowerCreateRequest")
  m_HasScheme = HasExport("powrprof", "PowerGetActiveScheme")
  If Not m_HasScheme Then m_HasPolicies = HasExport("powrprof", "GetCurrentPowerPolicies")
  MakeGuid GUID_SLEEP_SUBGROUP, m_SleepGroup
  MakeGuid GUID_STANDBY_TIMEOUT, m_SleepTimeout
  MakeGuid GUID_VIDEO_SUBGROUP, m_VideoGroup
  MakeGuid GUID_VIDEO_POWERDOWN_TIMEOUT, m_VideoTimeout
End Sub

Private Sub MakeGuid(ByVal Text As String, Result As GUID)
  Call CLSIDFromString(StrPtr(Text), Result)
End Sub

'The DLL is loaded if it isn't yet, and stays loaded: the Declares above use it.
Private Function HasExport(DllName As String, FunctionName As String) As Boolean
  Dim h As Long
  h = GetModuleHandle(DllName)
  If h = 0 Then h = LoadLibrary(DllName)
  If h = 0 Then Exit Function
  HasExport = (GetProcAddress(h, FunctionName) <> 0)
End Function

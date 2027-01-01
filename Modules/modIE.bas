Attribute VB_Name = "modIE"

'==============================================================
' Cr4zy Uru5 Browser - modIE IE 配置与系统关于框
' Author: Cr4zy Uru5
'==============================================================
Option Explicit

' IE / Windows 系统配置与系统对话框封装。

Private Const IE_MAIN_KEY As String = "Software\Microsoft\Internet Explorer\Main"
Private Const HKEY_CURRENT_USER As Long = -2147483647
Private Const HKEY_LOCAL_MACHINE As Long = -2147483646
Private Const KEY_READ As Long = &H20019

Private Declare Function RegOpenKeyExW Lib "advapi32.dll" (ByVal hKey As Long, ByVal lpSubKey As Long, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As Long) As Long
Private Declare Function RegQueryValueExW Lib "advapi32.dll" (ByVal hKey As Long, ByVal lpValueName As Long, ByVal lpReserved As Long, ByRef lpType As Long, ByVal lpData As Long, ByRef lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function ExpandEnvironmentStringsW Lib "kernel32.dll" (ByVal lpSource As Long, ByVal lpDestination As Long, ByVal nSize As Long) As Long
Private Declare Function ShellAboutW Lib "shell32.dll" (ByVal hWnd As Long, ByVal szApp As Long, ByVal szOtherStuff As Long, ByVal hIcon As Long) As Long
Private Declare Function ExtractIconExW Lib "shell32.dll" (ByVal lpszFile As Long, ByVal nIconIndex As Long, ByRef phiconLarge As Long, ByRef phiconSmall As Long, ByVal nIcons As Long) As Long
Private Declare Function DestroyIcon Lib "user32.dll" (ByVal hIcon As Long) As Long

Public Function GetIEStartPage() As String
    Dim startPage As String

    startPage = ReadRegistryString(HKEY_CURRENT_USER, IE_MAIN_KEY, "Start Page")
    If LenB(startPage) = 0 Then
        startPage = ReadRegistryString(HKEY_LOCAL_MACHINE, IE_MAIN_KEY, "Start Page")
    End If
    If LenB(startPage) = 0 Then
        startPage = ReadRegistryString(HKEY_LOCAL_MACHINE, IE_MAIN_KEY, "Default_Page_URL")
    End If
    If LenB(startPage) = 0 Then startPage = "about:blank"

    GetIEStartPage = startPage
End Function

Public Sub ShowWindowsAbout(ByVal hWnd As Long, ByVal productName As String, ByVal productInfo As String)
    Dim hLarge As Long
    Dim hSmall As Long
    Dim iconFile As String
    Dim title As String

    iconFile = Environ$("WINDIR") & "\System32\ieframe.dll"
    If Len(Dir$(iconFile)) = 0 Then iconFile = Environ$("WINDIR") & "\System32\shdocvw.dll"

    If Len(iconFile) > 0 Then
        ExtractIconExW StrPtr(iconFile), 0, hLarge, hSmall, 1
    End If

    ' ShellAbout 的 szApp 中，# 前为窗口标题，# 后为首行产品名称。
    title = productName & "#" & productName
    ShellAboutW hWnd, StrPtr(title), StrPtr(productInfo), hLarge

    If hLarge <> 0 Then DestroyIcon hLarge
    If hSmall <> 0 Then DestroyIcon hSmall
End Sub

Private Function ReadRegistryString(ByVal hRoot As Long, ByVal subKey As String, ByVal valueName As String) As String
    Dim hKey As Long
    Dim rc As Long
    Dim valueType As Long
    Dim dataSize As Long
    Dim buffer As String
    Dim p As Long

    rc = RegOpenKeyExW(hRoot, StrPtr(subKey), 0, KEY_READ, hKey)
    If rc <> 0 Then Exit Function

    dataSize = 0
    rc = RegQueryValueExW(hKey, StrPtr(valueName), 0, valueType, 0, dataSize)
    If rc = 0 And dataSize > 0 And (valueType = 1 Or valueType = 2) Then
        buffer = String$(dataSize \ 2 + 2, Chr$(0))
        dataSize = LenB(buffer)
        rc = RegQueryValueExW(hKey, StrPtr(valueName), 0, valueType, StrPtr(buffer), dataSize)

        If rc = 0 Then
            p = InStr(buffer, Chr$(0))
            If p > 0 Then buffer = Left$(buffer, p - 1)
            If valueType = 2 Then buffer = ExpandEnvString(buffer)
            ReadRegistryString = buffer
        End If
    End If

    RegCloseKey hKey
End Function

Private Function ExpandEnvString(ByVal text As String) As String
    Dim buffer As String
    Dim n As Long
    Dim p As Long

    buffer = String$(1024, Chr$(0))
    n = ExpandEnvironmentStringsW(StrPtr(text), StrPtr(buffer), Len(buffer))

    If n > 0 And n <= Len(buffer) Then
        p = InStr(buffer, Chr$(0))
        If p > 0 Then
            ExpandEnvString = Left$(buffer, p - 1)
        Else
            ExpandEnvString = buffer
        End If
    Else
        ExpandEnvString = text
    End If
End Function

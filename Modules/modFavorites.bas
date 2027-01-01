Attribute VB_Name = "modFavorites"

'==============================================================
' Cr4zy Uru5 Browser - modFavorites 收藏夹菜单与快捷方式
' Author: Cr4zy Uru5
'==============================================================
Option Explicit

' IE 收藏夹：系统目录、原生级联菜单、系统添加/整理对话框。

Public Const FAV_ACTION_CANCEL As Long = 0
Public Const FAV_ACTION_URL As Long = 1
Public Const FAV_ACTION_ADD As Long = 2
Public Const FAV_ACTION_ORGANIZE As Long = 3
Public Const FAV_ACTION_OPEN_FOLDER As Long = 4

Private Const CSIDL_FAVORITES As Long = &H6
Private Const MAX_PATH As Long = 260
Private Const FAV_ID_BASE As Long = 100

Private Const MF_STRING As Long = &H0
Private Const MF_POPUP As Long = &H10
Private Const MF_SEPARATOR As Long = &H800
Private Const TPM_LEFTALIGN As Long = &H0
Private Const TPM_RIGHTBUTTON As Long = &H2
Private Const TPM_RETURNCMD As Long = &H100

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Type RECTAPI
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare Function SHGetSpecialFolderPathW Lib "shell32.dll" (ByVal hwndOwner As Long, ByVal lpszPath As Long, ByVal nFolder As Long, ByVal fCreate As Long) As Long
Private Declare Function DoOrganizeFavDlgW Lib "shdocvw.dll" (ByVal hWnd As Long, ByVal lpszRootFolder As Long) As Long
Private Declare Function GetPrivateProfileStringW Lib "kernel32.dll" (ByVal lpAppName As Long, ByVal lpKeyName As Long, ByVal lpDefault As Long, ByVal lpReturnedString As Long, ByVal nSize As Long, ByVal lpFileName As Long) As Long
Private Declare Function CreatePopupMenu Lib "user32.dll" () As Long
Private Declare Function AppendMenuW Lib "user32.dll" (ByVal hMenu As Long, ByVal wFlags As Long, ByVal wIDNewItem As Long, ByVal lpNewItem As Long) As Long
Private Declare Function DestroyMenu Lib "user32.dll" (ByVal hMenu As Long) As Long
Private Declare Function TrackPopupMenuEx Lib "user32.dll" (ByVal hMenu As Long, ByVal fuFlags As Long, ByVal x As Long, ByVal y As Long, ByVal hWnd As Long, ByVal lptpm As Long) As Long
Private Declare Function GetCursorPos Lib "user32.dll" (ByRef lpPoint As POINTAPI) As Long
Private Declare Function SetForegroundWindow Lib "user32.dll" (ByVal hWnd As Long) As Long
Private Declare Function GetMenu Lib "user32.dll" (ByVal hWnd As Long) As Long
Private Declare Function GetMenuItemRect Lib "user32.dll" (ByVal hWnd As Long, ByVal hMenu As Long, ByVal uItem As Long, ByRef lprcItem As RECTAPI) As Long

Public Function GetFavoritesFolder() As String
    Dim buffer As String
    Dim p As Long

    buffer = String$(MAX_PATH + 1, Chr$(0))
    If SHGetSpecialFolderPathW(0, StrPtr(buffer), CSIDL_FAVORITES, 1) <> 0 Then
        p = InStr(buffer, Chr$(0))
        If p > 1 Then GetFavoritesFolder = Left$(buffer, p - 1)
    End If

    If LenB(GetFavoritesFolder) = 0 Then
        GetFavoritesFolder = Environ$("USERPROFILE") & "\Favorites"
    End If
End Function

Public Sub OrganizeFavorites(ByVal hWnd As Long)
    Dim folder As String
    folder = GetFavoritesFolder()

    On Error Resume Next
    DoOrganizeFavDlgW hWnd, StrPtr(folder)
End Sub

Public Function AddFavoriteWithSystem(ByVal url As String, ByVal title As String) As Boolean
    On Error Resume Next

    Dim helper As Object
    Set helper = CreateObject("Shell.UIHelper")
    If helper Is Nothing Then Exit Function

    helper.AddFavorite url, title
    AddFavoriteWithSystem = (Err.Number = 0)
End Function

Public Sub SaveFavoriteShortcut(ByVal url As String, ByVal title As String)
    Dim folder As String
    Dim baseName As String
    Dim path As String
    Dim n As Long
    Dim fso As Object
    Dim ts As Object

    folder = GetFavoritesFolder()
    baseName = SafeFileName(title)
    path = folder & "\" & baseName & ".url"

    n = 1
    Do While Len(Dir$(path)) > 0
        path = folder & "\" & baseName & " (" & CStr(n) & ").url"
        n = n + 1
    Loop

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.CreateTextFile(path, True, True)
    ts.WriteLine "[InternetShortcut]"
    ts.WriteLine "URL=" & url
    ts.WriteLine "IconIndex=0"
    ts.Close

    MsgBox "已添加到收藏夹：" & vbCrLf & path, vbInformation, "添加收藏"
End Sub

Public Function ShowFavoritesMenuForBar(ByVal hWnd As Long, ByVal menuPosition As Long, ByRef selectedUrl As String) As Long
    Dim x As Long
    Dim y As Long

    If Not GetMenuDropPoint(hWnd, menuPosition, x, y) Then
        Dim pt As POINTAPI
        GetCursorPos pt
        x = pt.x
        y = pt.y
    End If

    ShowFavoritesMenuForBar = ShowFavoritesMenuAt(hWnd, x, y, selectedUrl)
End Function

Public Function ShowFavoritesMenuAt(ByVal hWnd As Long, ByVal x As Long, ByVal y As Long, ByRef selectedUrl As String) As Long
    Dim hMenu As Long
    Dim commandId As Long
    Dim nextId As Long
    Dim urls As Collection

    nextId = FAV_ID_BASE
    Set urls = New Collection
    hMenu = CreatePopupMenu()

    AppendItem hMenu, FAV_ACTION_ADD, "添加到收藏夹(&D)..."
    AppendItem hMenu, FAV_ACTION_ORGANIZE, "整理收藏夹(&O)..."
    AppendSeparator hMenu
    FillFolderItems hMenu, GetFavoritesFolder(), nextId, urls

    SetForegroundWindow hWnd
    commandId = TrackPopupMenuEx(hMenu, TPM_LEFTALIGN Or TPM_RIGHTBUTTON Or TPM_RETURNCMD, x, y, hWnd, 0)
    DestroyMenu hMenu

    If commandId >= FAV_ID_BASE Then
        On Error Resume Next
        selectedUrl = urls(CStr(commandId))
        If LenB(selectedUrl) > 0 Then
            ShowFavoritesMenuAt = FAV_ACTION_URL
        Else
            ShowFavoritesMenuAt = FAV_ACTION_CANCEL
        End If
    ElseIf commandId >= FAV_ACTION_ADD And commandId <= FAV_ACTION_OPEN_FOLDER Then
        ShowFavoritesMenuAt = commandId
    Else
        ShowFavoritesMenuAt = FAV_ACTION_CANCEL
    End If
End Function

Private Function GetMenuDropPoint(ByVal hWnd As Long, ByVal menuPosition As Long, ByRef x As Long, ByRef y As Long) As Boolean
    Dim hMenu As Long
    Dim rc As RECTAPI

    hMenu = GetMenu(hWnd)
    If hMenu = 0 Then Exit Function

    If GetMenuItemRect(hWnd, hMenu, menuPosition, rc) <> 0 Then
        x = rc.Left
        y = rc.Bottom - 1
        GetMenuDropPoint = True
    End If
End Function

Private Function BuildFolderMenu(ByVal folderPath As String, ByRef nextId As Long, ByVal urls As Collection) As Long
    Dim hMenu As Long

    hMenu = CreatePopupMenu()
    FillFolderItems hMenu, folderPath, nextId, urls
    BuildFolderMenu = hMenu
End Function

Private Sub FillFolderItems(ByVal hMenu As Long, ByVal folderPath As String, ByRef nextId As Long, ByVal urls As Collection)
    Dim fso As Object
    Dim folder As Object
    Dim subFolder As Object
    Dim file As Object
    Dim childMenu As Long
    Dim url As String
    Dim label As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then Exit Sub

    Set folder = fso.GetFolder(folderPath)

    For Each subFolder In folder.SubFolders
        childMenu = BuildFolderMenu(subFolder.Path, nextId, urls)
        AppendMenuW hMenu, MF_POPUP Or MF_STRING, childMenu, StrPtr(EscapeMenuText(subFolder.Name))
    Next subFolder

    For Each file In folder.Files
        If StrComp(fso.GetExtensionName(file.Name), "url", vbTextCompare) = 0 Then
            url = ReadInternetShortcut(file.Path)
            If LenB(url) > 0 Then
                nextId = nextId + 1
                urls.Add url, CStr(nextId)
                label = fso.GetBaseName(file.Name)
                AppendItem hMenu, nextId, label
            End If
        End If
    Next file
End Sub

Private Sub AppendItem(ByVal hMenu As Long, ByVal id As Long, ByVal caption As String)
    AppendMenuW hMenu, MF_STRING, id, StrPtr(EscapeMenuText(caption))
End Sub

Private Sub AppendSeparator(ByVal hMenu As Long)
    AppendMenuW hMenu, MF_SEPARATOR, 0, 0
End Sub

Private Function EscapeMenuText(ByVal text As String) As String
    EscapeMenuText = Replace(text, "&", "&&")
End Function

Private Function ReadInternetShortcut(ByVal path As String) As String
    Dim buffer As String
    Dim n As Long

    buffer = String$(2048, Chr$(0))
    n = GetPrivateProfileStringW(StrPtr("InternetShortcut"), StrPtr("URL"), StrPtr(""), StrPtr(buffer), Len(buffer), StrPtr(path))
    If n > 0 Then ReadInternetShortcut = Left$(buffer, n)
End Function

Private Function SafeFileName(ByVal text As String) As String
    Dim badChars As String
    Dim s As String
    Dim i As Long
    Dim ch As String

    badChars = "\/:*?" & Chr$(34) & "<>|"
    s = Trim$(text)

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(badChars, ch) > 0 Or AscW(ch) < 32 Then
            s = Left$(s, i - 1) & "_" & Mid$(s, i + 1)
        End If
    Next i

    s = Trim$(s)
    If Len(s) = 0 Then s = "网页"
    If Len(s) > 80 Then s = Left$(s, 80)
    SafeFileName = s
End Function

Attribute VB_Name = "modTools"
' The things the MCP tools actually do: run commands, start/kill programs,
' take screenshots, click, type and list windows.
Option Explicit

Private Type STARTUPINFO
    cb As Long
    lpReserved As String
    lpDesktop As String
    lpTitle As String
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Private Type PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessId As Long
    dwThreadId As Long
End Type

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare Function CreateProcessA Lib "kernel32" (ByVal lpApplicationName As String, ByVal lpCommandLine As String, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As String, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long

Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function GetDIBits Lib "gdi32" (ByVal aHDC As Long, ByVal hBitmap As Long, ByVal nStartScan As Long, ByVal nNumScans As Long, lpBits As Any, lpBI As BITMAPINFOHEADER, ByVal wUsage As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As Long)
Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetWindowTextA Lib "user32" (ByVal hwnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Private Declare Function GetClassNameA Lib "user32" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long

Private Const STARTF_USESHOWWINDOW As Long = &H1
Private Const SW_HIDE As Integer = 0
Private Const NORMAL_PRIORITY_CLASS As Long = &H20
Private Const WAIT_TIMEOUT As Long = &H102
Private Const PROCESS_TERMINATE As Long = &H1
Private Const SRCCOPY As Long = &HCC0020
Private Const CP_OEMCP As Long = 1
Private Const MAX_OUTPUT As Long = 200000

Private winList As String

Public Function DecodeBytes(b() As Byte, ByVal codePage As Long) As String
    Dim n As Long, chars As Long, out As String
    n = UBound(b) - LBound(b) + 1
    If n <= 0 Then Exit Function
    chars = MultiByteToWideChar(codePage, 0, VarPtr(b(LBound(b))), n, 0, 0)
    If chars <= 0 Then Exit Function
    out = String$(chars, vbNullChar)
    MultiByteToWideChar codePage, 0, VarPtr(b(LBound(b))), n, StrPtr(out), chars
    DecodeBytes = out
End Function

' cmd.exe /c <command>, output redirected to a temp file, waits up to timeoutMs.
Public Function RunCommand(ByVal cmdLine As String, ByVal workDir As String, ByVal timeoutMs As Long, ByRef exitCode As Long) As String
    Dim outFile As String, full As String, wd As String, note As String
    Dim si As STARTUPINFO, pi As PROCESS_INFORMATION
    Dim f As Integer, n As Long, b() As Byte, out As String

    outFile = Environ$("TEMP") & "\mcp32_" & Hex$(GetTickCount()) & ".txt"
    ' Outer quotes: cmd strips the first and last quote and keeps the rest intact.
    ' Parentheses: so the redirect covers every command in an "a & b" chain.
    full = Environ$("COMSPEC") & " /c ""(" & cmdLine & ") > """ & outFile & """ 2>&1"""
    If workDir <> "" Then wd = workDir ' an unassigned String is passed as NULL

    si.cb = Len(si)
    si.dwFlags = STARTF_USESHOWWINDOW
    si.wShowWindow = SW_HIDE
    If CreateProcessA(vbNullString, full, 0, 0, 0, NORMAL_PRIORITY_CLASS, 0, wd, si, pi) = 0 Then
        exitCode = -1
        RunCommand = "CreateProcess failed, Win32 error " & Err.LastDllError
        Exit Function
    End If
    If timeoutMs <= 0 Then timeoutMs = 120000
    If WaitForSingleObject(pi.hProcess, timeoutMs) = WAIT_TIMEOUT Then
        exitCode = -1
        note = "[timed out after " & timeoutMs & " ms; still running as pid " & pi.dwProcessId & "]" & vbCrLf
    Else
        GetExitCodeProcess pi.hProcess, exitCode
    End If
    CloseHandle pi.hThread
    CloseHandle pi.hProcess

    On Error Resume Next
    n = FileLen(outFile)
    If n > 0 Then
        ReDim b(n - 1)
        f = FreeFile
        Open outFile For Binary Access Read Shared As #f
        Get #f, , b
        Close #f
        out = DecodeBytes(b, CP_OEMCP)
    End If
    If note = "" Then Kill outFile
    On Error GoTo 0
    If Len(out) > MAX_OUTPUT Then out = Left$(out, MAX_OUTPUT) & vbCrLf & "[output truncated]"
    RunCommand = note & out
End Function

Public Function StartProgram(ByVal cmdLine As String, ByVal workDir As String) As String
    Dim pid As Double
    If workDir <> "" Then
        If Mid$(workDir, 2, 1) = ":" Then ChDrive Left$(workDir, 1)
        ChDir workDir
    End If
    pid = Shell(cmdLine, vbNormalFocus)
    StartProgram = "started pid " & pid
End Function

Public Function KillProcess(ByVal pid As Long) As String
    Dim h As Long
    h = OpenProcess(PROCESS_TERMINATE, 0, pid)
    If h = 0 Then
        KillProcess = "OpenProcess failed, Win32 error " & Err.LastDllError
        Exit Function
    End If
    If TerminateProcess(h, 1) <> 0 Then KillProcess = "terminated pid " & pid Else KillProcess = "TerminateProcess failed, Win32 error " & Err.LastDllError
    CloseHandle h
End Function

' Full screen to a 24-bit BMP file.
Public Function SaveScreenshot(ByVal path As String) As String
    Dim hdcScreen As Long, hdcMem As Long, hbm As Long, hOld As Long
    Dim w As Long, h As Long, stride As Long, bits() As Byte
    Dim bi As BITMAPINFOHEADER, f As Integer
    Dim bfType As Integer, bfSize As Long, bfReserved As Long, bfOffBits As Long

    w = GetSystemMetrics(0)
    h = GetSystemMetrics(1)
    hdcScreen = GetDC(0)
    hdcMem = CreateCompatibleDC(hdcScreen)
    hbm = CreateCompatibleBitmap(hdcScreen, w, h)
    hOld = SelectObject(hdcMem, hbm)
    BitBlt hdcMem, 0, 0, w, h, hdcScreen, 0, 0, SRCCOPY
    SelectObject hdcMem, hOld

    stride = ((w * 3 + 3) \ 4) * 4
    ReDim bits(stride * h - 1)
    bi.biSize = 40
    bi.biWidth = w
    bi.biHeight = h ' bottom-up, as BMP files expect
    bi.biPlanes = 1
    bi.biBitCount = 24
    GetDIBits hdcMem, hbm, 0, h, bits(0), bi, 0

    DeleteObject hbm
    DeleteDC hdcMem
    ReleaseDC 0, hdcScreen

    bfType = &H4D42 ' "BM"
    bfOffBits = 54
    bfSize = bfOffBits + stride * h
    bi.biSizeImage = stride * h
    If Dir$(path) <> "" Then Kill path
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , bfType
    Put #f, , bfSize
    Put #f, , bfReserved
    Put #f, , bfOffBits
    Put #f, , bi
    Put #f, , bits
    Close #f
    SaveScreenshot = "saved " & w & "x" & h & " screenshot to " & path
End Function

Public Function ClickAt(ByVal x As Long, ByVal y As Long, ByVal button As String, ByVal dbl As Boolean) As String
    Dim dn As Long, up As Long, i As Long, times As Long
    If LCase$(button) = "right" Then
        dn = &H8: up = &H10
    Else
        dn = &H2: up = &H4
    End If
    times = 1
    If dbl Then times = 2
    SetCursorPos x, y
    For i = 1 To times
        mouse_event dn, 0, 0, 0, 0
        mouse_event up, 0, 0, 0, 0
    Next
    ClickAt = "clicked " & x & "," & y
End Function

' Hold the left button at x1,y1, glide to x2,y2 in small steps, release.
Public Function DragTo(ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As String
    Dim i As Long, steps As Long
    steps = 12
    SetCursorPos x1, y1
    mouse_event &H2, 0, 0, 0, 0
    For i = 1 To steps
        SetCursorPos x1 + (x2 - x1) * i \ steps, y1 + (y2 - y1) * i \ steps
        DoEvents
        Sleep 15
    Next
    mouse_event &H4, 0, 0, 0, 0
    DragTo = "dragged " & x1 & "," & y1 & " to " & x2 & "," & y2
End Function

Public Function MoveTo(ByVal x As Long, ByVal y As Long) As String
    SetCursorPos x, y
    MoveTo = "moved to " & x & "," & y
End Function

Private Function EnumProc(ByVal hwnd As Long, ByVal lParam As Long) As Long
    Dim t As String, cls As String, n As Long, r As RECT
    If IsWindowVisible(hwnd) <> 0 Then
        t = String$(256, vbNullChar)
        n = GetWindowTextA(hwnd, t, 256)
        If n > 0 Then
            t = Left$(t, n)
            cls = String$(256, vbNullChar)
            n = GetClassNameA(hwnd, cls, 256)
            cls = Left$(cls, n)
            GetWindowRect hwnd, r
            winList = winList & "0x" & Hex$(hwnd) & "  [" & cls & "]  at " & r.Left & "," & r.Top & _
                "  size " & (r.Right - r.Left) & "x" & (r.Bottom - r.Top) & "  " & t & vbCrLf
        End If
    End If
    EnumProc = 1
End Function

Public Function ListWindows() As String
    winList = ""
    EnumWindows AddressOf EnumProc, 0
    ListWindows = winList
End Function

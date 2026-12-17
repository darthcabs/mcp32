VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form frmMain
   Caption         =   "mcp32"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   ScaleHeight     =   3600
   ScaleWidth      =   7200
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtLog
      Height          =   3375
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   120
      Width           =   6975
   End
   Begin MSWinsockLib.Winsock sckListen
      Left            =   6000
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin MSWinsockLib.Winsock sckConn
      Index           =   0
      Left            =   6600
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' mcp32: a tiny HTTP server (Winsock control) that speaks MCP, so Claude Code
' on the host can run commands, click, type and take screenshots on this machine.
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private bufs() As Variant ' bytes received so far, per connection

Private Sub Form_Load()
    ReDim bufs(0)
    Me.Caption = "mcp32 - MCP server on port " & SERVER_PORT
    On Error GoTo failed
    sckListen.LocalPort = SERVER_PORT
    sckListen.Listen
    LogLine "Listening on http://" & sckListen.LocalIP & ":" & SERVER_PORT & "/mcp"
    Exit Sub
failed:
    LogLine "Listen failed: " & Err.Description
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    txtLog.Move 120, 120, Me.ScaleWidth - 240, Me.ScaleHeight - 240
End Sub

Public Sub LogLine(ByVal text As String)
    Dim t As String
    t = txtLog.Text & Format$(Now, "hh:nn:ss") & "  " & text & vbCrLf
    If Len(t) > 30000 Then t = Right$(t, 20000)
    txtLog.Text = t
    txtLog.SelStart = Len(t)
End Sub

Private Sub sckListen_ConnectionRequest(ByVal requestID As Long)
    Dim i As Integer, n As Integer
    n = sckConn.UBound
    For i = 1 To n
        If sckConn(i).State = sckClosed Then Exit For
    Next
    If i > n Then
        Load sckConn(i)
        ReDim Preserve bufs(i)
    End If
    bufs(i) = Empty
    sckConn(i).Accept requestID
End Sub

Private Sub sckConn_DataArrival(Index As Integer, ByVal bytesTotal As Long)
    Dim chunk() As Byte
    sckConn(Index).GetData chunk, vbArray + vbByte, bytesTotal
    AppendBytes Index, chunk
    ProcessRequest Index
End Sub

Private Sub AppendBytes(ByVal Index As Integer, chunk() As Byte)
    Dim old() As Byte, n As Long, m As Long
    If IsEmpty(bufs(Index)) Then
        bufs(Index) = chunk
        Exit Sub
    End If
    old = bufs(Index)
    n = UBound(old) + 1
    m = UBound(chunk) + 1
    ReDim Preserve old(n + m - 1)
    CopyMemory old(n), chunk(0), m
    bufs(Index) = old
End Sub

Private Sub ProcessRequest(ByVal Index As Integer)
    Dim b() As Byte, raw As String, headers As String, reqLine As String, method As String
    Dim hdrEnd As Long, clen As Long, p As Long, body() As Byte, bodyText As String, resp As String

    If IsEmpty(bufs(Index)) Then Exit Sub
    b = bufs(Index)
    raw = StrConv(b, vbUnicode) ' one char per byte on a single-byte code page; fine for finding headers
    hdrEnd = InStr(raw, vbCrLf & vbCrLf)
    If hdrEnd = 0 Then Exit Sub
    headers = Left$(raw, hdrEnd - 1)
    p = InStr(1, headers, "content-length:", vbTextCompare)
    If p > 0 Then clen = Val(Mid$(headers, p + 15))
    If UBound(b) + 1 < hdrEnd + 3 + clen Then Exit Sub ' body not complete yet

    reqLine = Left$(headers, InStr(headers & vbCrLf, vbCrLf) - 1)
    method = UCase$(Left$(reqLine, InStr(reqLine & " ", " ") - 1))
    If clen > 0 Then
        ReDim body(clen - 1)
        CopyMemory body(0), b(hdrEnd + 3), clen
        bodyText = DecodeBytes(body, 65001) ' UTF-8
    End If
    bufs(Index) = Empty

    If method = "POST" Then
        LogLine "<- " & Left$(bodyText, 120)
        resp = HandleRpc(bodyText)
        If resp = "" Then
            SendHttp Index, "202 Accepted", ""
        Else
            SendHttp Index, "200 OK", resp
        End If
    Else
        LogLine "<- " & reqLine & " (405)"
        SendHttp Index, "405 Method Not Allowed", ""
    End If
End Sub

Private Sub SendHttp(ByVal Index As Integer, ByVal status As String, ByVal body As String)
    Dim head As String
    head = "HTTP/1.1 " & status & vbCrLf
    If body <> "" Then head = head & "Content-Type: application/json" & vbCrLf
    If Left$(status, 3) = "405" Then head = head & "Allow: POST" & vbCrLf
    head = head & "Content-Length: " & Len(body) & vbCrLf & "Connection: close" & vbCrLf & vbCrLf
    sckConn(Index).SendData head & body ' body is pure ASCII (see JsonQuote)
End Sub

Private Sub sckConn_SendComplete(Index As Integer)
    sckConn(Index).Close
    If QuitAfterSend Then Unload Me
End Sub

Private Sub sckConn_Close(Index As Integer)
    sckConn(Index).Close
End Sub

Private Sub sckConn_Error(Index As Integer, ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
    LogLine "socket " & Index & " error: " & Description
    CancelDisplay = True
    sckConn(Index).Close
End Sub

Attribute VB_Name = "modRpc"
' MCP over "Streamable HTTP": every JSON-RPC message arrives as one POST /mcp
' and gets a plain application/json answer. Notifications get 202 and no body.
Option Explicit

Public Const SERVER_PORT As Long = 8765
Public QuitAfterSend As Boolean

Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

Public Function HandleRpc(ByVal body As String) As String
    Dim req As Object, params As Object, method As String, id As String, result As String

    Set req = JsonParseObject(body)
    If req Is Nothing Then
        HandleRpc = RpcError("null", -32700, "Parse error")
        Exit Function
    End If
    method = JsonStr(req, "method")
    id = JsonIdText(req)
    If id = "" Then Exit Function ' notification, e.g. notifications/initialized
    Set params = JsonObj(req, "params")

    Select Case method
        Case "initialize"
            result = Q("{'protocolVersion':") & JsonQuote(JsonStr(params, "protocolVersion", "2025-06-18")) & _
                Q(",'capabilities':{'tools':{}},'serverInfo':{'name':'mcp32','version':'1.0'}") & _
                Q(",'instructions':") & JsonQuote("Tools that act on a Windows 2000 machine (VB6 era). " & _
                "The host's shared folder \\192.168.122.1\share holds the projects.") & "}"
        Case "ping"
            result = "{}"
        Case "tools/list"
            result = ToolList()
        Case "tools/call"
            result = CallTool(JsonStr(params, "name"), JsonObj(params, "arguments"))
        Case Else
            HandleRpc = RpcError(id, -32601, "Method not found: " & method)
            Exit Function
    End Select
    HandleRpc = Q("{'jsonrpc':'2.0','id':") & id & Q(",'result':") & result & "}"
End Function

Private Function RpcError(ByVal id As String, ByVal code As Long, ByVal msg As String) As String
    RpcError = Q("{'jsonrpc':'2.0','id':") & id & Q(",'error':{'code':") & code & Q(",'message':") & JsonQuote(msg) & "}}"
End Function

Private Function ToolDef(ByVal name As String, ByVal desc As String, ByVal schema As String) As String
    ToolDef = Q("{'name':") & JsonQuote(name) & Q(",'description':") & JsonQuote(desc) & Q(",'inputSchema':") & Q(schema) & "}"
End Function

Private Function ToolList() As String
    Dim t(10) As String
    t(0) = ToolDef("exec", "Run a command line with cmd.exe /c on the Windows 2000 machine and wait for it. " & _
        "Returns the exit code and combined stdout+stderr (OEM code page). The server is busy until it finishes or times out. " & _
        "To compile a VB6 project: ""<path to VB6.EXE>"" /make X.vbp /out build.log, then read build.log.", _
        "{'type':'object','properties':{'command':{'type':'string'},'cwd':{'type':'string','description':'Working directory'}," & _
        "'timeout_ms':{'type':'number','description':'Default 120000'}},'required':['command']}")
    t(1) = ToolDef("start", "Start a program without waiting (for GUI apps). Returns its process id.", _
        "{'type':'object','properties':{'command':{'type':'string'},'cwd':{'type':'string'}},'required':['command']}")
    t(2) = ToolDef("kill", "Terminate a process by id.", _
        "{'type':'object','properties':{'pid':{'type':'number'}},'required':['pid']}")
    t(3) = ToolDef("screenshot", "Save the whole screen as a 24-bit BMP. Default path: shot.bmp next to mcp32.exe.", _
        "{'type':'object','properties':{'path':{'type':'string'}}}")
    t(4) = ToolDef("click", "Move the mouse to screen pixel x,y and click.", _
        "{'type':'object','properties':{'x':{'type':'number'},'y':{'type':'number'}," & _
        "'button':{'type':'string','enum':['left','right']},'double':{'type':'boolean'}},'required':['x','y']}")
    t(5) = ToolDef("keys", "Type into the focused window using VB SendKeys syntax, e.g. %{F4} for Alt+F4, ~ for Enter, {TAB}.", _
        "{'type':'object','properties':{'keys':{'type':'string'}},'required':['keys']}")
    t(6) = ToolDef("activate", "Bring a top-level window to the front by (the start of) its title.", _
        "{'type':'object','properties':{'title':{'type':'string'}},'required':['title']}")
    t(7) = ToolDef("windows", "List visible top-level windows: handle, class, position, size and title.", _
        "{'type':'object','properties':{}}")
    t(8) = ToolDef("quit", "Exit mcp32 cleanly after this response is sent (used to upgrade it). Also reports its process id.", _
        "{'type':'object','properties':{}}")
    t(9) = ToolDef("move", "Move the mouse to screen pixel x,y without clicking (hover).", _
        "{'type':'object','properties':{'x':{'type':'number'},'y':{'type':'number'}},'required':['x','y']}")
    t(10) = ToolDef("drag", "Press the left button at x1,y1, move to x2,y2, release.", _
        "{'type':'object','properties':{'x1':{'type':'number'},'y1':{'type':'number'},'x2':{'type':'number'},'y2':{'type':'number'}},'required':['x1','y1','x2','y2']}")
    ToolList = Q("{'tools':[") & Join(t, ",") & "]}"
End Function

Private Function CallTool(ByVal name As String, ByVal args As Object) As String
    Dim out As String, code As Long, isErr As Boolean
    frmMain.LogLine "tool " & name
    On Error GoTo failed
    Select Case name
        Case "exec"
            out = RunCommand(JsonStr(args, "command"), JsonStr(args, "cwd"), CLng(JsonNum(args, "timeout_ms", 120000)), code)
            out = "exit code " & code & vbCrLf & out
        Case "start"
            out = StartProgram(JsonStr(args, "command"), JsonStr(args, "cwd"))
        Case "kill"
            out = KillProcess(CLng(JsonNum(args, "pid", 0)))
        Case "screenshot"
            out = SaveScreenshot(JsonStr(args, "path", App.Path & "\shot.bmp"))
        Case "click"
            out = ClickAt(CLng(JsonNum(args, "x", 0)), CLng(JsonNum(args, "y", 0)), JsonStr(args, "button", "left"), JsonBool(args, "double"))
        Case "keys"
            SendKeys JsonStr(args, "keys"), True
            out = "sent"
        Case "activate"
            AppActivate JsonStr(args, "title")
            out = "activated"
        Case "move"
            out = MoveTo(CLng(JsonNum(args, "x", 0)), CLng(JsonNum(args, "y", 0)))
        Case "drag"
            out = DragTo(CLng(JsonNum(args, "x1", 0)), CLng(JsonNum(args, "y1", 0)), CLng(JsonNum(args, "x2", 0)), CLng(JsonNum(args, "y2", 0)))
        Case "windows"
            out = ListWindows()
        Case "quit"
            QuitAfterSend = True
            out = "mcp32 (pid " & GetCurrentProcessId() & ") is exiting"
        Case Else
            out = "unknown tool: " & name
            isErr = True
    End Select
done:
    CallTool = Q("{'content':[{'type':'text','text':") & JsonQuote(out) & Q("}],'isError':") & IIf(isErr, "true", "false") & "}"
    Exit Function
failed:
    out = "VB error " & Err.Number & ": " & Err.Description
    isErr = True
    Resume done
End Function

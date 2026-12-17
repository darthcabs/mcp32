# mcp32

An [MCP](https://modelcontextprotocol.io) server for Windows, written in Visual
Basic 6. One small 32-bit EXE that runs on Windows 2000 through Windows 11 and
lets Claude Code (or any MCP client) work on that machine: run commands, start
programs, click, type, and take screenshots.

It was built to let Claude Code develop and test VB6 programs inside old
Windows virtual machines, such as
[ccdesk32](https://github.com/darthcabs/ccdesk/tree/ccdesk32).

> [!WARNING]
> mcp32 runs **any command it receives, with no authentication**. Only run it
> on a private, host-only network (for example libvirt's `virbr0`), never on a
> network other people can reach, and firewall port 8765 to the host's
> address.

## Tools

| Tool | What it does |
|---|---|
| `exec` | Run a command line with `cmd.exe /c`, wait, and return the exit code and output |
| `start` | Start a program without waiting (GUI apps); returns its process id |
| `kill` | End a process by id |
| `screenshot` | Save the whole screen as a 24-bit BMP |
| `click`, `move`, `drag` | Mouse input at screen coordinates |
| `keys` | Type into the focused window ([SendKeys](https://learn.microsoft.com/office/vba/language/reference/user-interface-help/sendkeys-statement) syntax: `%{F4}`, `~`, `{TAB}`) |
| `activate` | Bring a window to the front by the start of its title |
| `windows` | List the visible top-level windows |
| `quit` | Exit cleanly after replying (used for upgrades) |

It speaks MCP's Streamable HTTP transport at `http://<machine>:8765/mcp` in its
simplest form: one JSON response per request (no SSE), one request at a time.

## Setup

1. **Build** (needs Visual Basic 6): open `mcp32.vbp` and use File > Make
   mcp32.exe, or run `VB6.EXE /make mcp32.vbp`.
2. **Winsock control:** on a machine without VB6, `MSWINSCK.OCX` has to be
   registered. It belongs to Microsoft and is not in this repository; copy it
   from a VB6 installation next to `mcp32.exe`, then run `instalar-xp.cmd`,
   which registers it, adds mcp32 to the user's startup programs
   (`autostart.reg`) and starts it. On 64-bit Windows, put it in `SysWOW64`
   and register it with `%SystemRoot%\SysWOW64\regsvr32.exe`.
3. `autostart.reg` and `intranet-zone.reg` assume the EXE runs from the host's
   share `\\192.168.122.1\share\mcp32`; the second marks that share as Local
   Intranet so Windows doesn't ask about an unknown publisher. Adjust them to
   your setup.
4. **Register it with Claude Code** on the host:

   ```sh
   claude mcp add --transport http --scope user win2k http://<vm-ip>:8765/mcp
   ```

## `tools/w2k`

A Linux helper that calls mcp32 with `curl`, for scripts and for when the MCP
connection isn't loaded:

```sh
W2K_MCP_URL=http://<vm-ip>:8765/mcp w2k exec 'ver'
w2k shot /tmp/screen.png     # screenshot as PNG
w2k build mcp32              # compile a VB6 project from the share
w2k swap                     # replace the running mcp32.exe with that build
```

It expects the share at `~/win2k-share` (mapped as `Z:` in Windows) and
ImageMagick for the screenshot conversion; `build` uses the VB6 path of a
Portuguese (Brazil) Windows 2000 install, set at the top of the script.

## Source

VB6 sources are ASCII with CRLF line endings (see `.gitattributes`).

- `frmMain.frm`: the window and the Winsock listener
- `modRpc.bas`: JSON-RPC and the MCP methods (`initialize`, `tools/list`, `tools/call`)
- `modTools.bas`: what the tools do (CreateProcess, BitBlt + GetDIBits, mouse_event, SendKeys, EnumWindows)
- `modJson.bas`: a small JSON reader and writer

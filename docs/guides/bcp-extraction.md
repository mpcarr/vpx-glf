# BCP separation and compatibility

BCP is available as a standalone VBScript client, `vpx-bcp.vbs`, without GLF game state, timers or event handlers. GLF uses it through `GlfVpxBcpController`, which retains the previous constructor, methods and behavior. This extraction targets GLF commit `4f7719f` and deliberately excludes the [follow-up bug fixes](bcp-follow-up-fixes.md).

## Installation choices

| Use case | Scripts to load exactly once |
| --- | --- |
| Existing GLF table | `vpx-glf.vbs` (includes the pinned BCP client) |
| GLF with separate components | `vpx-bcp.vbs` and `vpx-glf-core.vbs` |
| Table using BCP without GLF | `vpx-bcp.vbs` |
| GLF core with BCP disabled | `vpx-glf-core.vbs` |

The normal GLF distribution needs no table migration. Keep existing configuration globals, `Glf_Options`, timer and `Glf_Exit` hooks. For separate components:

```vbscript
ExecuteGlobal GetTextFile("vpx-bcp.vbs")
ExecuteGlobal GetTextFile("vpx-glf-core.vbs")
```

Either order works if both scripts are loaded before BCP starts. Do not load the standalone script alongside the full GLF bundle: the full bundle already contains it. Remove any separately pasted old controller implementation when upgrading. The COM transport remains a separately installed dependency (`vpx_bcp_controller.VpxBcpController`).

## Standalone use

```vbscript
ExecuteGlobal GetTextFile("vpx-bcp.vbs")

Dim media
Set media = CreateVpxBcpController()
' Port, build command, debug, Godot executable, project path.
media.Connect 5050, "", True, "", ""

' Call from your own game logic; player numbers are one-based.
media.Send "player_added?player_num=int:1"
media.SendPlayerVariable "score", 1000, 0, 1
media.PlaySlide "base", "base", "", "play", 0, 100, Null

' Call from your table's timer.
Sub PollMedia()
    Dim messages, message
    messages = media.GetMessages()
    If IsArray(messages) Then
        For Each message In messages
            Select Case message.Command
                Case "hello": media.Reset
                Case "trigger": HandleMediaEvent message.GetValue("name")
            End Select
        Next
    End If
End Sub

Sub HandleMediaEvent(name)
    ' Dispatch to your table's rules here.
End Sub

' Call from your table's exit handler.
Sub StopMedia()
    media.Disconnect
End Sub
```

The standalone repository includes `examples/minimal-table.vbs`, with VPX initialization, timer and exit hooks. The host handles incoming requests such as `monitor_start`, supplies snapshots when needed, and decides how to display connection errors. No GLF configuration or runtime is required.

## Ownership and API

| Area | Owner |
| --- | --- |
| COM creation, three connection paths, display registration, disconnect | Standalone client |
| Native `ReadMessage()` draining and legacy `GetMessages()` fallback | Standalone client |
| Media commands, typed variables/events, mode-list cache | Standalone client |
| `useBcp`, existing configuration globals and lifecycle | GLF wrapper and unchanged `_.main.vbs` |
| Player identity, snapshots, running modes and subscriptions | GLF |
| `hello`, `monitor_start`, `register_trigger`, inbound event dispatch | GLF adapter |
| Context transformation (`Replace(context, "mode_", "")`) | GLF wrapper |
| GLF debug monitor on port 5051 | Unchanged GLF-specific implementation |

`GlfVpxBcpController` delegates to `VpxBcpController`. GLF's three-argument `SendPlayerVariable` adds the current player number; its parameterless `ModeList` supplies the running-mode array; its media methods perform the original context conversion. `BcpDrainMessages` remains a compatibility alias for the namespaced standalone helper. Game, mode, slide, widget, show and sound callers retain their original signatures.

The standalone API v1 provides:

| Member | Contract |
| --- | --- |
| `CreateVpxBcpController()` | Create an unconnected client |
| `ApiVersion`, `Connected` | Script API version and local connection state |
| `Transport` | Optional compatible object injection before connection |
| `Connect(port, command, debug, godotPath, projectPath)` | Nonempty command selects build; otherwise debug or project startup |
| `RegisterDisplay(name, width, height, id, dmdstyle)` | Forward display registration |
| `Send(command)`, `GetMessages()`, `Disconnect()` | Transport operations |
| `Reset()` | Send `reset` and the window-title trigger |
| `PlaySlide(slide, context, calling_context, action, expire, priority, kwargs)`, `RemoveSlide(slide)` | Slide commands |
| `PlayWidget(widget, context, calling_context, priority, expire)` | Widget play at x=0/y=0 |
| `PlaySound(sound, context, calling_context, priority)`, `StopSound(sound)` | Sound commands |
| `ModeStart(name, priority)`, `ModeStop(name)`, `SlidesClear(context)` | Mode and context commands |
| `ModeStopWithContext(name, context)` | Stop a mode with a distinct context to clear |
| `ModeList(runningModes)` | Complete JSON array string, e.g. `[["base",100]]` |
| `SendPlayerVariable(name, value, previous, playerNum)` | Explicit one-based player identity |
| `SendMachineVariable(name, value, previous)`, `SendEvent(name, kwargs)` | Variable and trigger messages |

Contexts remain verbatim in the standalone client. Native empty queues return `Array()`; disconnected reads and legacy empty queues can return `Empty`. Only missing-member errors select the legacy read API; real read errors propagate. `Connected` reflects local setup, not remote health. The client owns no timers or automatic reconnection.

## Choosing a native transport

GLF tables can set `glf_bcpTransportFactory` to a `GetRef` callback before
`Glf_Init`, after GLF's top-level defaults run. The callback takes no arguments
and returns the native controller. GLF injects it into the standalone client's
`Transport` property before connecting:

```vbscript
Set glf_bcpTransportFactory = GetRef("CreateTableMediaTransport")

Function CreateTableMediaTransport()
    If glf_production_mode Then
        Set CreateTableMediaTransport = CreatePluginObject("GMC.Controller")
    Else
        Set CreateTableMediaTransport = CreatePluginObject("BCP.Controller")
    End If
End Function
```

The default is `Nothing`, which retains existing controller construction.
The hook affects only the media controller; the GLF debug monitor remains separate.
BCP messages, startup/polling timing and lifecycle behavior are unchanged.
With GMC, production's existing `bcpExeName` names the `.pck` beside the table.
The table's display links and release packaging must also select GMC; the example
does this when assembling its production table.

## Compatibility and deferred fixes

This is an extraction, including existing quirks. Message formatting, duplicate player announcements, current-player attribution of initial snapshots, all-occurrence context replacement, legacy empty polling, reset cache behavior and lifecycle/error behavior remain unchanged. The 500 ms startup delay, 300 ms polling interval and listener priorities remain in the original GLF source.

Serialization has not been modernized: JSON escaping, boolean/null formatting, decimal separators and query-string escaping have the baseline limitations. The standalone API takes valid caller-produced mode-list JSON; GLF's wrapper forwards its existing representation unchanged. See the [separate follow-up list](bcp-follow-up-fixes.md) before changing these behaviors.

## Build and dependency updates

The separate `vpx-bcp` repository is currently a local checkout. No published remote or tag is assumed. GLF vendors its compatibility release `1.0.0` as `scripts/vpx-bcp.vbs`; `scripts/bcp-dependency.json` pins the API, release and SHA-256 of LF-normalized source. A normal GLF checkout builds and tests without the sibling repository or network access.

From `scripts`:

```powershell
npm run build
npm run test:bcp
npm run test:ball-device
```

The build verifies the dependency checksum, then generates both `vpx-glf.vbs` and `vpx-glf-core.vbs`. Do not edit either generated file directly. For dependency updates, change and test the standalone repository first, copy its released script into `scripts/vpx-bcp.vbs`, update the version/checksum pin, and rebuild. Record a published tag or commit in the pin when one exists. Test an explicit dependency checkout with:

```powershell
npm run test:bcp -- C:\path\to\vpx-bcp
```

That also checks that the vendored script exactly matches the dependency and runs its own tests. Keep behavioral fixes in separate changes; do not update the frozen baseline fixture to conceal a difference.

## Verification

The suite loads the standalone client with no GLF, tests optional dependency loading/API rejection, and compares exact outbound messages and state with the frozen original BCP implementation. Only COM construction and modal error reporting are instrumented. GLF game, event, player, options, timer and media code execute in the test processes.

The comparisons cover the full bundle and both component include orders; four-player creation; scores and ball-start snapshots; subscriptions and inbound events; mode caching/reset; slides, widgets, show steps and sound buses; debug/project/build connections; display registration; native/legacy queues; startup delay; polling cadence; disable/reenable; exit; and connection/logging/display/disconnect failures. Windows CI runs the suite automatically using the pinned dependency.

These tests do not launch VPX, Godot or a real COM server. Before a release, smoke-test both an existing GLF table and the standalone example with the installed native and legacy transports, including all three startup paths, media playback, player changes and table exit.

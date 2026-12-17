# BCP fixes deferred from the extraction

These are separate behavior changes, not part of the BCP separation. The extraction deliberately preserves GLF commit `4f7719f`. The preceding draft was backed up before editing; its fixes are not enabled in the compatibility release.

| Follow-up change | Existing behavior retained | Acceptance test for a separate fix |
| --- | --- | --- |
| Give `player_added` one owner | Both the helper and event listener announce each player | Add four players through the real event queue; receive exactly four announcements |
| Attribute initial snapshots to the added player | Variables are sent using the current-player accessor | Add players 2–4 during player 1's turn; each snapshot carries its recipient's number |
| Enable only after successful startup | Failed setup can leave `useBcp` true and retain the wrapper/listeners | Fail COM creation, logging, connection and display registration; disable cleanly and allow retry |
| Cancel pending connection when disabled | A scheduled 500 ms connection can run after disabling | Enable, disable before the delay expires, tick the timer; no connection occurs |
| Clean subscriptions/listeners on disconnect | Player-variable subscription and listeners survive disconnect; queued callbacks can fail after the controller is nulled | Disable with callbacks queued; no exception or messages; reenable installs each listener once |
| Format mode lists as valid JSON | GLF's comma-terminated representation is sent unchanged | Parse zero, one and multiple modes with a strict JSON parser |
| Refresh cached modes after media reset | `Reset` retains the prior mode-list cache | Receive `hello` with unchanged modes; send the mode list again after reset |
| Update modes during legacy empty polls | `Empty` returns before updating modes | Change modes with no incoming messages on the legacy transport; send the new list |
| Correct JSON scalar/string encoding | Quotes, newlines, booleans, nulls and locale-sensitive numbers retain baseline formatting | Strictly parse all media commands, including decimal-comma locale tests |
| Normalize only the GLF context prefix | Every `mode_` occurrence is removed, including internal text | Keep `some_mode_name` intact when translating `mode_some_mode_name`; verify mode-stop cleanup matches |

Each fix should introduce its intended assertions and identify the exact baseline transcript differences. Keep unaffected scenarios under the existing parity checks. Do not change the frozen baseline source or its checksum for a bug fix.

Query-string percent encoding, nested event arguments, widget removal/positioning, automatic reconnection, remote health detection, full state replay and migrating the GLF monitor to the media transport API remain separate feature work.

## GMC production integration

The example selects the GMC plugin for production through GLF's optional transport
factory. GMC's existing `ConnectToBuild` falls back to `ConnectToDebug` when its
PCK is missing or cannot launch. A separate plugin change should report a clear
production startup failure instead. Test with a missing/invalid PCK and an
unrelated development server already listening; production must not attach to it.
The transport selection and release packaging changes do not alter this fallback.

# Changelog

All notable changes to this project are documented in this file.

## [Unreleased]

## [1.5.1] - 2026-12-02

### Added

- The status card shows whether TeamSpeak really sends right now. If not, it says why: not connected to a server, music only while you talk (with an `Always send` button), waiting for music, or TeamSpeak not sending.
- Mini mode has a `Send music all the time` switch, and its bottom line shows why nothing is sent.
- DatMayo is listed as co-author (TeamSpeak plugin info, sidebar, README).

### Fixed

- Music is sent reliably with voice activation: while MicMix forces transmission it now notices within 250 ms when TeamSpeak switches voice activation or the input back on and re-applies the forced state, instead of only every 12 seconds (music was only heard while speaking).
- With `Send music when mic is silent`, the microphone no longer stays open the whole time: in the default `auto_ts` gate mode MicMix gates the mic on its input level against your TeamSpeak voice activation level, because TeamSpeak's own talk status is meaningless while its voice activation is off. Muting the mic is no longer needed to avoid sending room noise.
- Sidebar and other buttons no longer flicker when the mouse moves over them.

## [1.5.0] - 2026-11-15

### Added

- Update notice: when the settings open, MicMix asks GitHub once per TeamSpeak session for the latest release of `DatMayo/MicMix`. If it is newer than the running version, a button in the sidebar links to the release page. Can be turned off on the `Appearance` page (`ui.update_check`). The repository is a CMake option (`MICMIX_UPDATE_REPO`).

## [1.4.0] - 2026-11-15

### Added

- Mini mode remembers its state: if MicMix was closed in mini mode it reopens in mini mode, at the last position and with the same pin state (`ui.mini.*` in the config). A saved position on a disconnected monitor is ignored.
- Translations: the settings window, mini mode and the TeamSpeak menu entry are available in English, German, French, Spanish, Italian, Portuguese, Dutch, Polish, Russian, Turkish, Czech and Chinese. By default MicMix follows the TeamSpeak client language (`settings.db`), then the Windows display language, then English. The `Appearance` page has a language selector that switches live (`ui.language` in the config).
- Faster repaints: one reused back buffer per window, painting clipped to the changed area, no per-call GDI objects; the status timer idles while no MicMix window is visible.
- `actions/checkout` updated to v7.0.1 (Node 24), removing the Node 20 deprecation warning.
- Every CI run attaches the built `.ts3_plugin` as a downloadable artifact (kept 14 days), so changes can be tested in TeamSpeak before merging.

### Fixed

- Settings and mini window now follow per-monitor DPI: moving a window to a monitor with a different scaling rescales fonts, layout and window size instead of staying blurry or cropped.
- The window is sized for the monitor's scaling when it opens; at 125 % or 150 % it was previously created too small for its content.

## [1.3.1] - 2026-11-15

### Fixed

- Stop the microphone dropdown from flickering (3c6b59c)

### Changed

- Remove orphaned vst3sdk submodule entry (0ab8aca)

## [1.3.0] - 2026-11-15

### Added

- Dark mode for the settings window with an `Appearance` selector (`System` / `Light` / `Dark`). `System` follows the Windows app theme live; the choice is saved as `ui.theme` in the config.
- Dark window title bar and matching caption colors (Windows 10 1809+ / Windows 11).
- One-shot build script `scripts/build.ps1` (plus `build.cmd` for double-click): fetches pinned dependencies, configures, builds, runs tests, packages the `.ts3_plugin` and can optionally install the plugin into the local TeamSpeak 3 client (`-Install`).

### Changed

- New settings window in the Windows 11 style: sidebar navigation (Source, Mix, Hotkeys, Appearance, Diagnostics), a status card with a master On/Off switch on every page, and settings grouped as rows in cards. The last open page is remembered.
- Mini mode: a compact, draggable window with a large power button, source chip, volume slider, music/mic meters and mute buttons. It can be pinned on top and expanded back into the full window.
- Anti-aliased drawing via GDI+, on/off switches instead of checkboxes, custom-painted dropdowns, slimmer slider with accent fill.
- CI and the release workflow now run `scripts/build.ps1`, so local and CI builds follow the same steps.
- Automated releases: `scripts/release.ps1` and the `Release` workflow (manual run or tag push) bump the version from the commits since the last tag, update the changelog, tag and publish the GitHub release.

### Fixed

- Added the missing `<cmath>` / `<array>` includes in the settings window (`std::floor`, `std::array`).
- Double clicks on owner-drawn toggles no longer swallow the second click.

## [1.2.11] - 2026-05-08

### Changed

- Improved forced transmission cleanup when stopping MicMix so TeamSpeak voice activation is released more predictably.
- Extended shutdown waiting for in-flight capture callbacks to reduce teardown race risk.
- Reduced duplicate source-stop notifications and related cleanup churn.

### Fixed

- Temporarily disables TeamSpeak automatic gain control while MicMix keeps transmission open, preventing microphone volume from randomly rising and falling during long music streams.
- Fixed cases where stopping MicMix could leave TeamSpeak in a continuous transmit-like state.
- Hardened TeamSpeak shutdown by suppressing late TeamSpeak API restore calls during client teardown.
- Fixed misleading forced-transmission release warnings caused by unsupported TeamSpeak preprocessor keys or unnecessary flush handling.

## [1.2.10] - 2026-03-19

### Changed

- Centralized active source-state detection with `IsSourceStateActive(...)` and reused it in core and settings UI paths.
- Tightened mute control behavior so inactive-source UI and runtime paths stay consistent.

### Fixed

- Fixed a regression where dry microphone pass-through could be unintentionally attenuated while MicMix source was inactive or no music was queued.
- Fixed `auto_ts` talk-gate stale-event fallback to fail open and prevent hard microphone dropouts.
- Fixed edge cases where transport mute restoration could become inconsistent across source-state transitions.

## [1.2.9] - 2026-03-18

### Changed

- Added `VERSIONING.md` as the canonical SemVer policy for release bump and reset rules.
- Updated the README screenshot asset.

### Fixed

- Fixed a regression where enabling mic-input mute could unintentionally stop expected music pass-through.

## [1.2.8] - 2026-03-16

### Added

- Added a dedicated microphone-input mute hotkey in the settings UI, including persisted binding support.

### Changed

- Moved MicMix mute control fully to internal/global hotkey handling and removed TeamSpeak plugin hotkey registration paths.
- Hardened CI/release workflow quality gates by running Release tests during both CI and tag-release pipelines.
- Updated pinned GitHub Action references and selected README sections.

### Fixed

- Fixed cases where mic-input mute did not reliably mute transmitted microphone audio, including transport-level mute fallback and safe state restore.
- Fixed false continuous-transmit behavior and improved disconnect/shutdown handling around forced TX and talk-mode restoration.
- Fixed race conditions and duplicate-toggle behavior in music/mic mute hotkey handling.
- Fixed audio format fallback handling for app-session capture to prevent wrong sample interpretation after fallback.
- Hardened release packaging path handling and config loading size enforcement to prevent unsafe file/path processing.

## [1.2.7] - 2026-03-14

### Added

- Added calibrated dB scale markers to the main music and microphone meters.
- Added runtime `tag.micmix_active=<0|1>` visibility in the bottom status log.

### Changed

- Improved meter responsiveness tuning while keeping UI overhead low.
- Refined settings UI status visibility and interaction polish, including slider thumb-only resize cursor behavior and gain slider alignment.
- Reduced UI flicker by introducing buffered rendering and repaint-on-change behavior for meter/clip visuals and status log rendering.
- Updated README wording in selected sections for clarity.

### Fixed

- Hardened hotkey handling against local thread-queue message injection attempts.
- Hardened plugin input validation and config parsing/loading behavior, with additional regression test coverage.

## [1.2.6] - 2026-03-13

### Added

- Added clip telemetry event counters and dedicated clip strip visuals in the settings UI for both source and microphone paths.
- Added source entry icons with fallback behavior to improve source selection clarity.

### Changed

- Polished settings window layout, spacing, control styling, and interaction feedback (including cursor behavior for interactive controls).
- Improved running-app source selection heuristics to prioritize more relevant app sessions.
- Improved release metadata/version handling by deriving build version from tag workflow and keeping local version files in sync.

### Fixed

- Fixed plugin ID lifetime handling and settings window refresh/save flow regressions that could cause instability.
- Hardened TeamSpeak lifecycle/shutdown paths to reduce teardown race risks (capture/meta/logging related paths).
- Fixed a potential source-combo text buffer overflow by switching to length-aware dynamic retrieval.
- Fixed a potential deadlock path when source thread startup fails.
- Fixed a potential hotkey thread shutdown hang by using explicit stop signaling and non-blocking message wait behavior.
- Fixed transient talk-gate dropouts on live settings apply by preserving runtime talk state.
- Fixed muted-buffer stale audio backlog by clearing/skipping queued music while muted.

## [1.2.5] - 2026-03-12

### Fixed

- Hotfix: prevented `CLIENT_META_DATA` updates during plugin shutdown to reduce TeamSpeak client teardown crashes caused by late metadata sync calls.

## [1.2.4] - 2026-03-12

### Added

- Added application icons for audio source entries with robust fallback behavior when icons are unavailable.
- Added MicMix activity publication via TeamSpeak client metadata with anti-spam throttling and synchronization guards.

### Changed

- Refined settings UI layout for better consistency, compactness, and safer control bounds.
- Improved app-session source selection to prefer processes with active audio sessions.
- Improved music meter behavior with a telemetry-based fallback so signal activity remains visible in more scenarios.

### Fixed

- Hardened plugin lifecycle and shutdown paths to reduce close-time crash risk.
- Improved thread safety around monitor enable/disable transitions and UI shutdown sequencing.
- Hardened core thread-safety and shutdown race handling in MicMix runtime paths.
- Improved shutdown cleanup and refresh-completion handling robustness.
- Improved safety/logging when posting source-refresh completion messages fails.
- Ensured `VERSION` updates trigger CMake reconfigure so generated version metadata stays in sync.

## [1.2.3] - 2026-03-08

### Added

- Added configurable resampler quality in settings with related runtime integration.
- Added inline UI hints for gain and force-transmission controls to improve discoverability.

### Changed

- Improved audio robustness and automatic resampler policy behavior for varying source rates.
- Refined settings UX and validation/sanitization paths for more predictable configuration handling.
- Streamlined README wording in selected sections for clearer guidance.

### Fixed

- Fixed app session ID candidate parsing to avoid invalid entries in edge cases.
- Improved directory creation error handling in configuration paths.

## [1.2.2] - 2026-03-06

### Changed

- Refined settings UI structure and labels for clarity (`MICMIX SETTINGS`, `AUDIO ROUTING`, `MIX BEHAVIOR`).
- Moved and rebalanced controls in the settings window with consistent spacing and cleaner meter/status alignment.
- Adjusted control styling toward a more native TeamSpeak-like feel (neutral themed controls, improved slider behavior, safer meter text rendering).

### Fixed

- Fixed regression where already-running music sometimes started sending only after first microphone activity.
- Improved force-TX transport stability by keeping the send path reliably active while MicMix is engaged.
- Stabilized force-send behavior for already-running music streams so transport activation no longer depends on a first mic trigger.
- Reduced periodic TS reapply pressure and softened capture watchdog behavior/timing to lower risk of intermittent robotic voice artifacts in long sessions.
- Fixed meter/status text overflow outside card bounds in the settings UI.
- Fixed release automation by fetching required third-party dependencies in CI/release workflows before CMake configure.

### Removed

- Removed unused config/UI leftovers introduced during prior iterations (dead helper wrappers and stale control state fields).

## [1.2.0] - 2026-03-05

### Added

- Local mix monitoring playback so users can monitor the mixed signal while connected.
- Improved microphone telemetry path and mic level meter integration in the settings UI.
- Additional UX controls around live monitoring and source behavior.

### Changed

- Refined settings window behavior and presentation for source selection, level feedback, and hotkey handling.
- Expanded and professionalized README documentation with clearer user guidance, requirements, and use cases.

### Fixed

- Stronger exception safety around plugin lifecycle and callback entry points.
- Improved error handling and stability in audio/core initialization and runtime paths.


<div align="center">

<img src="https://raw.githubusercontent.com/YounesBDz/YounesBDz/main/assets/profile-banner.png" width="100%" alt="YounesBDz — Windows Systems and Rust Developer" />

<br /><br />

![Rust](https://img.shields.io/badge/Rust-Systems%20%26%20Win32-dea584?style=flat&logo=rust&logoColor=white&labelColor=1E293B)
![egui](https://img.shields.io/badge/UI-egui%20%2F%20Tauri%20v2-24C8DB?style=flat&logo=rust&logoColor=white&labelColor=1E293B)
![Windows 10/11](https://img.shields.io/badge/Windows-10%20%2F%2011-0078D6?style=flat&logo=windows11&logoColor=white&labelColor=1E293B)
![Offline](https://img.shields.io/badge/Offline-Zero%20Telemetry-10B981?style=flat&labelColor=1E293B)
![License: MIT / Apache-2.0](https://img.shields.io/badge/Open%20Source-MIT%20%2F%20Apache--2.0-3B82F6?style=flat&logo=opensourceinitiative&logoColor=white&labelColor=1E293B)

<br />

[![Rustyard crew: Deckhand](https://rustyard.store/crew/deckhand.svg)](https://github.com/rustyardorg/rustyard/pulls?q=is%3Apr+is%3Amerged+author%3AYounesBDz)

</div>

---

### About

I build offline desktop tools and capture engines in Rust using Win32, Direct3D 11, `egui`, and Tauri v2.

How my projects are built:
- Offline with no telemetry, ads, or background update daemons.
- Reversible by default: per-machine backups, dry-run previews before deleting files, and no DLL injection.
- Built on GitHub Actions with `actions/attest-build-provenance` and `SHA256SUMS.txt` checksums.

---

### Projects

<table>
  <tr>
    <td colspan="2" valign="top">
      <h3><a href="https://github.com/YounesBDz/pulse-capture">Pulse Capture</a></h3>
      <p>
        <a href="https://github.com/YounesBDz/pulse-capture/releases/latest"><img src="https://img.shields.io/github/v/release/YounesBDz/pulse-capture?style=flat&color=7C5CFF&labelColor=1E293B" alt="Pulse Capture Release" /></a>
        <a href="https://github.com/YounesBDz/pulse-capture/stargazers"><img src="https://img.shields.io/github/stars/YounesBDz/pulse-capture?style=flat&color=FACC15&labelColor=1E293B" alt="Pulse Capture Stars" /></a>
        <a href="https://github.com/YounesBDz/pulse-capture/releases"><img src="https://img.shields.io/github/downloads/YounesBDz/pulse-capture/total?style=flat&color=22D3EE&labelColor=1E293B" alt="Pulse Capture Downloads" /></a>
      </p>
      <p>Pure Rust game and screen recorder for Windows and Linux with a native GPU UI (no WebView or Electron).</p>
      <ul>
        <li>Zero-copy NVENC D3D11 (<code>host_bytes = 0</code>) on NVIDIA, plus automatic AMD AMF, Intel Quick Sync, and software H.264 fallback</li>
        <li>Captures through <code>Windows.Graphics.Capture</code> (no DLL injection) with 120 FPS QPC pacing and drift-locked WASAPI AAC audio</li>
        <li>RAM-backed GOP Instant Replay (30s–20m, <code>Alt+F10</code>), lossless MP4 trimmer, in-app video preview, floating overlay, system tray, and global hotkeys</li>
      </ul>
      <p><a href="https://github.com/YounesBDz/pulse-capture"><strong>Repository &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://github.com/YounesBDz/pulse-capture/releases/latest"><strong>Installers (Windows &amp; Linux) &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://rustyard.store/apps/pulse-capture/"><strong>Rustyard &rarr;</strong></a></p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <h3><a href="https://github.com/YounesBDz/voltopt">VoltOpt</a></h3>
      <p>
        <a href="https://github.com/YounesBDz/voltopt/releases/latest"><img src="https://img.shields.io/github/v/release/YounesBDz/voltopt?style=flat&color=7C3AED&labelColor=1E293B" alt="VoltOpt Release" /></a>
        <a href="https://github.com/YounesBDz/voltopt/stargazers"><img src="https://img.shields.io/github/stars/YounesBDz/voltopt?style=flat&color=FACC15&labelColor=1E293B" alt="VoltOpt Stars" /></a>
        <a href="https://github.com/YounesBDz/voltopt/releases"><img src="https://img.shields.io/github/downloads/YounesBDz/voltopt/total?style=flat&color=10B981&labelColor=1E293B" alt="VoltOpt Downloads" /></a>
      </p>
      <p>Offline Windows 10/11 gaming laptop optimizer and hardware auditor in Rust (<code>egui</code> / <code>eframe</code>) for Intel, AMD, and NVIDIA systems.</p>
      <ul>
        <li>Live CPU, GPU, RAM, disk, network, and thermal charts with Steam and Epic game detection</li>
        <li>15 reversible laptop tweaks with verified atomic backups and external drift checks before Undo</li>
        <li>Local CPU, memory, and disk benchmarks, driver inventory, Windows Security overview, and Restore Points</li>
      </ul>
      <p><a href="https://github.com/YounesBDz/voltopt"><strong>Repository &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://github.com/YounesBDz/voltopt/releases/latest"><strong>Download .EXE &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://rustyard.store/apps/voltopt/"><strong>Rustyard &rarr;</strong></a></p>
    </td>
    <td width="50%" valign="top">
      <h3><a href="https://github.com/YounesBDz/voltcare">VoltCare</a></h3>
      <p>
        <a href="https://github.com/YounesBDz/voltcare/releases/latest"><img src="https://img.shields.io/github/v/release/YounesBDz/voltcare?style=flat&color=10B981&labelColor=1E293B" alt="VoltCare Release" /></a>
        <a href="https://github.com/YounesBDz/voltcare/stargazers"><img src="https://img.shields.io/github/stars/YounesBDz/voltcare?style=flat&color=FACC15&labelColor=1E293B" alt="VoltCare Stars" /></a>
        <a href="https://github.com/YounesBDz/voltcare/releases"><img src="https://img.shields.io/github/downloads/YounesBDz/voltcare/total?style=flat&color=38BDF8&labelColor=1E293B" alt="VoltCare Downloads" /></a>
      </p>
      <p>Offline Windows 10/11 PC cleaner, disk analyzer, and maintenance utility built with Rust and Tauri v2.</p>
      <ul>
        <li>Dry-run junk and browser cache cleaner, SHA-256 duplicate finder, and drill-down disk analyzer</li>
        <li>App uninstaller with leftover scanner, reversible startup toggles, and Win32 RAM working-set trim</li>
        <li>Microsoft Defender status and scans, Windows repair tools, offline WinRT OCR, and floating mini bar</li>
      </ul>
      <p><a href="https://github.com/YounesBDz/voltcare"><strong>Repository &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://github.com/YounesBDz/voltcare/releases/latest"><strong>Download .EXE &rarr;</strong></a></p>
    </td>
  </tr>
</table>

---

### Stack

<div align="center">

![Rust](https://img.shields.io/badge/Rust-000000?style=for-the-badge&logo=rust&logoColor=white)
![egui](https://img.shields.io/badge/egui%20%2F%20wgpu-7C5CFF?style=for-the-badge&logo=rust&logoColor=white)
![Tauri](https://img.shields.io/badge/Tauri%20v2-24C8DB?style=for-the-badge&logo=tauri&logoColor=0B0D18)
![Windows](https://img.shields.io/badge/Win32%20%2F%20D3D11-0078D6?style=for-the-badge&logo=windows11&logoColor=white)
![NVENC](https://img.shields.io/badge/NVENC%20%2F%20MediaFoundation-76B900?style=for-the-badge&logo=nvidia&logoColor=white)
![GitHub Actions](https://img.shields.io/badge/GitHub%20Actions-2088FF?style=for-the-badge&logo=githubactions&logoColor=white)

</div>

---

<div align="center">
  <sub>Open source software by <strong>YounesBDz</strong> · Releases include GitHub Actions build provenance attestations.</sub>
</div>

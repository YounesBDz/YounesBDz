<div align="center">

<img src="https://raw.githubusercontent.com/YounesBDz/YounesBDz/main/assets/profile-banner.png" width="100%" alt="YounesBDz — Windows Systems & Rust Developer" />

<br /><br />

![Rust](https://img.shields.io/badge/Rust-Systems%20%26%20Win32-dea584?style=flat&logo=rust&logoColor=white&labelColor=1E293B)
![Tauri v2](https://img.shields.io/badge/Tauri%20v2-Desktop%20Apps-24C8DB?style=flat&logo=tauri&logoColor=white&labelColor=1E293B)
![Windows 10/11](https://img.shields.io/badge/Windows-10%20%2F%2011-0078D6?style=flat&logo=windows11&logoColor=white&labelColor=1E293B)
![Philosophy: 100% Offline](https://img.shields.io/badge/Philosophy-100%25%20Offline%20%26%20Zero%20Telemetry-10B981?style=flat&labelColor=1E293B)
![License: MIT / Apache-2.0](https://img.shields.io/badge/Open%20Source-MIT%20%2F%20Apache--2.0-3B82F6?style=flat&logo=opensourceinitiative&logoColor=white&labelColor=1E293B)

<br />

[![Rustyard crew: Deckhand](https://rustyard.store/crew/deckhand.svg)](https://github.com/rustyardorg/rustyard/pulls?q=is%3Apr+is%3Amerged+author%3AYounesBDz)

</div>

---

### About Me

I build **fast, lightweight, 100% offline Windows 10/11 desktop utilities & multimedia engines** using **Rust**, **Tauri v2**, and native **Win32 / Direct3D 11 APIs**.

Every tool I publish follows three non-negotiable engineering principles:
- **Zero Telemetry & 100% Offline** — no ads, no background daemons, no hidden network calls.
- **Reversible & Safe by Design** — automatic per-machine backups, zero DLL injection, and dry-run previews before modifying or deleting files.
- **Cryptographically Verified Builds** — compiled directly on GitHub Actions with `actions/attest-build-provenance` and `SHA256SUMS.txt`.

---

### Featured Open-Source Projects

<table>
  <tr>
    <td colspan="2" valign="top">
      <h3><a href="https://github.com/YounesBDz/pulse-capture">Pulse Capture</a> — Zero-Copy Windows 10/11 Game Recorder</h3>
      <p>
        <a href="https://github.com/YounesBDz/pulse-capture/releases/latest"><img src="https://img.shields.io/github/v/release/YounesBDz/pulse-capture?style=flat&color=7C5CFF&labelColor=1E293B" alt="Pulse Capture Release" /></a>
        <a href="https://github.com/YounesBDz/pulse-capture/stargazers"><img src="https://img.shields.io/github/stars/YounesBDz/pulse-capture?style=flat&color=FACC15&labelColor=1E293B" alt="Pulse Capture Stars" /></a>
        <a href="https://github.com/YounesBDz/pulse-capture/releases"><img src="https://img.shields.io/github/downloads/YounesBDz/pulse-capture/total?style=flat&color=22D3EE&labelColor=1E293B" alt="Pulse Capture Downloads" /></a>
      </p>
      <p>A <strong>100% Pure Rust universal Windows 10/11 game &amp; screen recorder</strong> with a native GPU UI (zero WebView2 / zero Electron) and dark/light glass themes.</p>
      <ul>
        <li><strong>Zero-Copy NVENC D3D11</strong> (<code>host_bytes = 0</code>) on NVIDIA + automatic <strong>AMD AMF / Intel Quick Sync / Software H.264</strong> fallback for all PCs</li>
        <li><strong>Zero DLL Injection</strong> (<code>Windows.Graphics.Capture</code> Full Screen / Display / Window) + <strong>120 FPS</strong> 1 ms QPC pacing + QPC drift-locked WASAPI AAC audio</li>
        <li><strong>GOP Instant Replay in RAM</strong> (30s–20m, <code>Alt+F10</code>), in-app video preview gallery, draggable/compact floating overlay, System Tray &amp; Win32 global hotkeys</li>
      </ul>
      <p><a href="https://github.com/YounesBDz/pulse-capture"><strong>Explore Repo &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://github.com/YounesBDz/pulse-capture/releases/latest"><strong>Download Windows Installer (.EXE) &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://rustyard.store/apps/pulse-capture/"><strong>Listed on Rustyard &rarr;</strong></a></p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <h3><a href="https://github.com/YounesBDz/voltopt">VoltOpt</a> — Premium Windows PC &amp; Gaming Optimizer</h3>
      <p>
        <a href="https://github.com/YounesBDz/voltopt/releases/latest"><img src="https://img.shields.io/github/v/release/YounesBDz/voltopt?style=flat&color=7C3AED&labelColor=1E293B" alt="VoltOpt Release" /></a>
        <a href="https://github.com/YounesBDz/voltopt/stargazers"><img src="https://img.shields.io/github/stars/YounesBDz/voltopt?style=flat&color=FACC15&labelColor=1E293B" alt="VoltOpt Stars" /></a>
        <a href="https://github.com/YounesBDz/voltopt/releases"><img src="https://img.shields.io/github/downloads/YounesBDz/voltopt/total?style=flat&color=10B981&labelColor=1E293B" alt="VoltOpt Downloads" /></a>
      </p>
      <p>A <strong>20-page offline Windows 10/11 PC &amp; laptop gaming optimization suite</strong> in Rust + Tauri v2 (Intel, AMD &amp; NVIDIA).</p>
      <ul>
        <li>Live CPU/GPU/RAM/Disk/Network/Temp charts &amp; Gaming Center (Steam/Epic detection)</li>
        <li>15 reversible laptop tweaks with <strong>Per-Laptop Auto-Backup &amp; Diff-Before-Undo Drift Protection</strong></li>
        <li>Real CPU/Memory/Disk benchmarks, Driver Inventory, Security &amp; System Restore Center</li>
      </ul>
      <p><a href="https://github.com/YounesBDz/voltopt"><strong>Explore Repo &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://github.com/YounesBDz/voltopt/releases/latest"><strong>Download Portable .EXE &rarr;</strong></a></p>
    </td>
    <td width="50%" valign="top">
      <h3><a href="https://github.com/YounesBDz/voltcare">VoltCare</a> — Windows 11 PC Manager Alternative</h3>
      <p>
        <a href="https://github.com/YounesBDz/voltcare/releases/latest"><img src="https://img.shields.io/github/v/release/YounesBDz/voltcare?style=flat&color=10B981&labelColor=1E293B" alt="VoltCare Release" /></a>
        <a href="https://github.com/YounesBDz/voltcare/stargazers"><img src="https://img.shields.io/github/stars/YounesBDz/voltcare?style=flat&color=FACC15&labelColor=1E293B" alt="VoltCare Stars" /></a>
        <a href="https://github.com/YounesBDz/voltcare/releases"><img src="https://img.shields.io/github/downloads/YounesBDz/voltcare/total?style=flat&color=38BDF8&labelColor=1E293B" alt="VoltCare Downloads" /></a>
      </p>
      <p>A <strong>100% offline Windows 11 Fluent Design PC Manager</strong> (Dark &amp; Light themes) built in Rust + Tauri v2.</p>
      <ul>
        <li>Safe dry-run Junk &amp; Browser Cleaner, <strong>SHA-256 Duplicate Finder</strong> &amp; Disk Space Analyzer</li>
        <li>Installed Apps Uninstaller + Deep Leftover Scanner, Reversible Startup Switches &amp; Win32 RAM Boost</li>
        <li>Microsoft Defender integration, Windows Repair, Offline WinRT OCR Toolbox &amp; Floating Mini Bar</li>
      </ul>
      <p><a href="https://github.com/YounesBDz/voltcare"><strong>Explore Repo &rarr;</strong></a> &nbsp;·&nbsp; <a href="https://github.com/YounesBDz/voltcare/releases/latest"><strong>Download Portable .EXE &rarr;</strong></a></p>
    </td>
  </tr>
</table>

---

### Core Tech Stack

<div align="center">

![Rust](https://img.shields.io/badge/Rust-000000?style=for-the-badge&logo=rust&logoColor=white)
![Tauri](https://img.shields.io/badge/Tauri%20v2-24C8DB?style=for-the-badge&logo=tauri&logoColor=0B0D18)
![Windows](https://img.shields.io/badge/Win32%20%2F%20D3D11-0078D6?style=for-the-badge&logo=windows11&logoColor=white)
![NVENC](https://img.shields.io/badge/NVENC%20%2F%20MediaFoundation-76B900?style=for-the-badge&logo=nvidia&logoColor=white)
![TypeScript](https://img.shields.io/badge/React%20%2F%20TypeScript-3178C6?style=for-the-badge&logo=typescript&logoColor=white)
![GitHub Actions](https://img.shields.io/badge/GitHub%20Actions-2088FF?style=for-the-badge&logo=githubactions&logoColor=white)

</div>

---

<div align="center">
  <sub>Built with Rust &amp; Open Source by <strong>YounesBDz</strong> · All official releases include GitHub Actions Build Provenance Attestations.</sub>
</div>
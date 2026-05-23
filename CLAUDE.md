# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a **HyperFrames** video composition workspace. It creates HTML-based video content (vertical 1080x1920 format) using GSAP animations. The main artifact is `index.html`, which defines a seekable timeline composition that can be previewed and rendered into video frames.

## Architecture

### Composition Structure
- **Canvas size**: 1080x1920 (vertical/mobile format), defined in CSS on `body`
- **Scenes**: Each scene is an absolutely positioned `.scene` div with explicit `z-index` stacking
- **Timeline registration**: GSAP timelines are registered on `window.__timelines['composition-id']` where the composition ID comes from the root element's `data-composition-id` attribute
- **Seek-driven**: All animations must be deterministic and seekable via `tl.seek(time, false)` — no `setTimeout`, `requestAnimationFrame`, or CSS animations that can't be controlled by GSAP
- **Transitions**: Scene transitions are hand-animated (zoom through, blur crossfade, push slide) with explicit timing variables like `var T12 = 1.7`
- **Cleanup**: After a scene exits, `tl.set(..., { visibility: "hidden" })` is used to hard-kill visibility and prevent lingering elements from affecting performance or rendering

### Playwright Capture Scripts
Multiple capture scripts exist for different preview server setups. They share this pattern:
1. Launch Chromium with viewport 1080x1920
2. Navigate to a preview server (`localhost:3002` or `localhost:3003`)
3. Wait for `window.__timelines['mcp-explainer']` to exist
4. Seek to specific timestamps and screenshot

Scripts and their targets:
- `capture-direct.js` — Direct preview URL at `localhost:3002/api/projects/.../preview/comp/index.html`
- `capture-frames.js` — Studio iframe at `localhost:3002`, seeks via iframe content
- `capture-local.js` / `take-screenshots.js` / `take-shots.js` — `localhost:3003/`, with varying wait strategies
- `screenshot-frames.js` — Studio at `localhost:3002`, seeks via slider input or `window.__hyperframes.seek()`
- `debug-page.js` — Diagnostic script that checks `gsap` availability, timeline keys, and takes a screenshot

### HyperFrames Skills
The `.agents/skills/` directory contains installed skills from `heygen-com/hyperframes`. `skills-lock.json` tracks versions and hashes. Available skills include `hyperframes`, `hyperframes-cli`, `gsap`, `css-animations`, `animejs`, `lottie`, `tailwind`, `three`, `waapi`, and others related to video composition authoring.

## Common Commands

### Preview / Render
HyperFrames CLI commands (via `npx hyperframes`):
- `npx hyperframes preview` — Start preview server
- `npx hyperframes render` — Render composition to video
- `npx hyperframes lint` — Validate composition
- `npx hyperframes inspect` — Inspect composition structure

### Frame Capture
- `node capture-direct.js` — Capture frames from direct preview URL
- `node take-shots.js` — Capture frames from `localhost:3003/`
- `node debug-page.js` — Diagnostic capture to verify GSAP/timeline readiness

### Playwright MCP
The workspace has a Playwright MCP server configured in `.claude/mcp.json`. The `demo_playwright_mcp.js` script demonstrates manual JSON-RPC over stdio to the Playwright MCP server.

## Development Notes

- **Dependencies**: Only `playwright` is in `package.json`. HyperFrames CLI is used via `npx`.
- **Animation constraint**: Use only GSAP for motion. CSS `animation` and `transition` are avoided because they cannot be seeked deterministically during preview and rendering.
- **Chinese content**: Compositions target Chinese-speaking audiences; text content is in Chinese.
- **MCP experiments**: Several scripts (`search_mcp.js`, `demo_playwright_mcp.js`) are experiments around Model Context Protocol — they are not part of the video composition pipeline.

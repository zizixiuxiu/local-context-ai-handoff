---
version: alpha
name: WeChat Archive Ledger
description: >-
  High-density monochrome personal communication & archive workbench backed by
  local wx-cli SQLCipher data. Zinc structural hairlines, single deep botanical
  emerald accent, tabular monospace numerals, and native HTML platform controls.
colors:
  canvas: "#F4F4F5"
  surface: "#FFFFFF"
  surface-subtle: "#FAFAFA"
  hairline: "#E4E4E7"
  hairline-strong: "#D4D4D8"
  ink: "#18181B"
  ink-secondary: "#52525B"
  ink-muted: "#71717A"
  accent: "#166534"
  accent-hover: "#14532D"
  accent-tint: "#F0FDF4"
  warn: "#B45309"
  warn-tint: "#FEF3C7"
  danger: "#B91C1C"
  danger-tint: "#FEE2E2"
  ok: "#047857"
typography:
  ui:
    fontFamily: '-apple-system, BlinkMacSystemFont, "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif'
    fontSize: "13px"
    lineHeight: 1.45
  mono:
    fontFamily: "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace"
    fontSize: "12px"
    lineHeight: 1.4
rounded:
  none: "0px"
  sm: "4px"
  md: "6px"
---

# Design System: WeChat Archive Ledger (`wx-dashboard`)

## 1. Visual Theme & Concrete Reference

A quiet, high-density **personal communication & knowledge archive workbench** modeled after Linear, Teable, and Swiss editorial ledgers (`density: 8/10`, `variance: 2/10`, `motion: 2/10`). It turns local encrypted WeChat 4.x databases into an instant, keyboard-friendly analytical desk for triaging unread human conversations, auditing group activity, searching full-text archives, browsing official account articles, and decrypting local image attachments—strictly on `127.0.0.1` with zero external network transmission.

## 2. Color Palette & Restraint Rules

- **Zinc Surface Hierarchy**: `#FAFAFA` sidebar and chrome, `#FFFFFF` primary ledger tables and inspector panes, `#F4F4F5` sticky table headers and muted rails, separated exclusively by crisp `1px solid #E4E4E7` hairlines (never drop-shadow card walls).
- **Zinc-900 Ink (`#18181B`)**: Replaces pure `#000000` everywhere for crisp readability.
- **Single Accent (`#166534`, Deep Botanical Green)**: A restrained, desaturated forest green (WCAG AAA 7.1:1 on `#FFFFFF`) nodding subtly to WeChat without garish neon `#07C160`. Used strictly for active navigation selection, interactive primary action, active chart bar fill, and focused input rings.
- **Monochrome Type Tags**: Chat categories (`私聊`, `群聊`, `公众号`, `折叠`) and message types (`文本`, `图片`, `链接`, `语音`, `文件`) remain neutral Zinc monochrome so that real unread badges (`#B45309` amber) and diagnostic warnings (`#B91C1C` crimson) draw immediate attention.

## 3. Typography & Numeric Discipline

- CJK UI stack (`-apple-system, BlinkMacSystemFont, "PingFang SC"`) at `13px` base density.
- Every index `#`, timestamp, unread count, message total, percentage, hour axis label, and wxid uses `ui-monospace` with `font-variant-numeric: tabular-nums`.

## 4. Layout & Native Web Platform Rules

- Full-viewport shell uses `height: 100dvh` (`min-height: 100dvh`), never `100vh`.
- Top metrics use a **1px hairline structural ledger strip** rather than floating shadow cards.
- Data tables live inside `<div tabindex="0" role="region" aria-label="...">` with `position: sticky` headers and `@container` responsiveness.
- Chat Inspector drawer, System Doctor modal, and Image Lightbox use native `<dialog closedby="any">` opened via `.showModal()` with CSS `overscroll-behavior: contain` scroll containment.
- Loading states use subtle opacity shimmer skeletons and inline progress readouts—never circular spinners.
- Strictly zero `linear-gradient` accents, zero purple/neon glows, and zero emojis in UI chrome.

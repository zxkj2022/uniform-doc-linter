---
name: frontend-design-studio
description: End-to-end UI/UX design, refinement, and audit workflow that eliminates generic AI template aesthetics. Use whenever the user asks to design or build a landing page, web app, dashboard, or component, polish or redesign an existing interface, extract a DESIGN.md system, or review UI code for visual craft, typography, motion, and accessibility.
---
# Frontend Design Studio

A unified UI/UX design workflow combining token-first planning, anti-slop visual craft, precision interface refinement, and strict pre-ship quality auditing.

## When to Use

- Building a new landing page, marketing site, web app, dashboard, or UI component from scratch.
- Redesigning, polishing, or critiquing an existing interface that looks generic or cluttered.
- Auditing frontend code for layout, typography, motion, UX copy, and accessibility issues before shipping.
- Documenting an existing product's visual language into a reusable `DESIGN.md` design system.

## Step 1: Route by Task Mode

Classify the request into one primary mode before doing work so rules stay focused and never conflict:

- **Build New**: Creating a new page, app, or component from scratch. Run Steps 2, 3, and 5.
- **Refine & Redesign**: Improving an existing UI. Run Step 4 first, then verify with Step 5.
- **Audit Only**: Reviewing UI code without changing it (or only listing defects). Run Step 5 only and report findings in concise `file:line` format.
- **Extract Design System**: Standardizing an existing repo. Inspect current styles/components and produce a concise `DESIGN.md` covering colors, typography, spacing, radii, shadows, and component patterns.

## Step 2: Direction and Compact Token Plan (Build New)

Commit to a deliberate visual direction before writing markup or CSS. Doing this upfront prevents drifting into generic defaults.

1. **Choose one domain-fit aesthetic**: Match the visual language to the subject matter (for example: editorial publication, calm tactile minimal, high-density operational dashboard, Swiss grid, or warm hospitality). Never default to generic "clean modern SaaS".
2. **Define 4 to 6 semantic color tokens**: Specify `--bg`, `--surface`, `--ink`, `--muted`, `--accent`, and `--border` in CSS custom properties. Keep 90% of the canvas quiet and reserve the accent color for primary actions and key focal states.
3. **Select deliberate typography**: Pair a distinctive display font with a highly legible body font, plus a monospace font for code or metrics. Avoid overused defaults (Inter, Roboto, Arial, Poppins) for display headings unless the brief requires them. For Chinese or bilingual UIs, pair clean CJK sans/serif stacks (such as PingFang SC, Noto Sans SC, or Source Han Serif SC) with crisp Latin numerals and apply `font-variant-numeric: tabular-nums` on tables, counters, and prices.
4. **Match layout density to the job**:
   - Marketing and landing pages: give each section one clear role (Hero, Real Product/Proof, Deep Dive, Closing CTA) with generous breathing room and consistent left/right content edges.
   - Dashboards, admin panels, and forms: prioritize scannable hierarchy, crisp 1px borders, compact KPI bands, and fast task completion over decorative hero blocks.

## Step 3: Visual Craft and Anti-Slop Execution (Build New)

Execute the plan with agency-grade restraint and eliminate recognizable AI-generated patterns:

- **Avoid AI visual clichés**: Do not default to purple/indigo gradients on dark cards, neon glow shadows, symmetric 3-column icon-in-circle feature grids, ALL-CAPS eyebrow tags above every heading, or arrow icons (`->`) on every button.
- **Use concrete content**: Write specific, plain-language copy tailored to the product instead of filler slogans ("Revolutionize your workflow"). Show realistic product UI fragments, real data, or clean SVG icons rather than empty placeholder boxes.
- **Apply optical craft**:
  - Keep nested border radii concentric (`child radius <= parent radius`).
  - Combine subtle layered shadows with crisp semi-transparent borders for depth instead of heavy blur shadows.
  - Tint borders and shadows slightly toward the background hue on non-neutral surfaces.
- **Keep motion purposeful and fast**: Animate only compositor-friendly properties (`transform`, `opacity`), keep micro-interactions between 150ms and 250ms, honor `prefers-reduced-motion`, and never attach scroll fade-in animations to every element.

## Step 4: Critique and Precision Steering (Refine & Redesign)

When working on an existing interface, diagnose specific weaknesses before touching code and preserve the product's working logic and brand identity unless asked for a full overhaul.

1. **Critique first**: Identify the top 3 to 5 visual or UX bottlenecks (weak hierarchy, inconsistent spacing, low contrast, noisy chrome, or awkward responsive breakpoints).
2. **Apply targeted steering levers**:
   - **Bolder**: Increase headline-to-body contrast, widen focal scale, or introduce deliberate asymmetry when the page feels timid or flat.
   - **Quieter / Distill**: Remove redundant borders, badges, background fills, and competing CTAs when the screen feels busy.
   - **Polish**: Tighten spacing scale consistency, optical icon-text alignment, hover/active/focus contrast, and empty/loading/error states.
3. **Iterate cleanly**: Make focused edits to the target components rather than rewriting unrelated files.

## Step 5: Pre-Ship Quality and Accessibility Gate

Verify every build or audit against these concrete production checks:

- **Accessibility**: Use semantic HTML landmarks and native controls, provide visible `:focus-visible` states, ensure full keyboard operability, add `aria-label` to icon-only buttons, meet WCAG AA text contrast, and never communicate status by color alone.
- **Layout and responsiveness**: Confirm zero unintended horizontal overflow across mobile, laptop, and wide screens; wrap long URLs and tokens cleanly; use `h-dvh` instead of `h-screen` for full-height mobile sections; match loading skeletons to final content geometry to prevent layout shift.
- **Forms and UX copy**: Pair every input with a visible label, write specific action verbs on buttons ("Save API Key" instead of "Submit"), and make error messages explain how to fix the problem.
- **Browser check**: Whenever a live preview or browser tool is available, inspect the rendered output at desktop and mobile viewports and fix any clipping, crowding, or contrast defects before finishing.

## Gotchas

- **Brief overrides taste**: If the user explicitly requests a specific brand palette, font, or layout style, follow their brief rather than rejecting it as a cliché.
- **Do not over-design utility screens**: Data tables, checkout flows, and settings pages succeed through clarity and speed, not experimental art direction.
- **Keep planning lightweight**: Keep the Step 2 token plan concise so context stays focused on writing clean, complete code.

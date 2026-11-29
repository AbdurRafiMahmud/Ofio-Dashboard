---
name: Serene Commerce
colors:
  surface: '#f9f9f9'
  surface-dim: '#dadada'
  surface-bright: '#f9f9f9'
  surface-container-lowest: '#ffffff'
  surface-container-low: '#f3f3f3'
  surface-container: '#eeeeee'
  surface-container-high: '#e8e8e8'
  surface-container-highest: '#e2e2e2'
  on-surface: '#1a1c1c'
  on-surface-variant: '#52443c'
  inverse-surface: '#2f3131'
  inverse-on-surface: '#f0f1f1'
  outline: '#85746a'
  outline-variant: '#d7c2b7'
  surface-tint: '#895029'
  primary: '#895029'
  on-primary: '#ffffff'
  primary-container: '#f0a678'
  on-primary-container: '#6e3a15'
  inverse-primary: '#ffb68a'
  secondary: '#575e70'
  on-secondary: '#ffffff'
  secondary-container: '#d9dff5'
  on-secondary-container: '#5c6274'
  tertiary: '#5c5f62'
  on-tertiary: '#ffffff'
  tertiary-container: '#b4b7bb'
  on-tertiary-container: '#45484b'
  error: '#ba1a1a'
  on-error: '#ffffff'
  error-container: '#ffdad6'
  on-error-container: '#93000a'
  primary-fixed: '#ffdbc8'
  primary-fixed-dim: '#ffb68a'
  on-primary-fixed: '#321300'
  on-primary-fixed-variant: '#6d3914'
  secondary-fixed: '#dce2f7'
  secondary-fixed-dim: '#c0c6db'
  on-secondary-fixed: '#141b2b'
  on-secondary-fixed-variant: '#404758'
  tertiary-fixed: '#e0e2e6'
  tertiary-fixed-dim: '#c4c7ca'
  on-tertiary-fixed: '#191c1f'
  on-tertiary-fixed-variant: '#44474a'
  background: '#f9f9f9'
  on-background: '#1a1c1c'
  surface-variant: '#e2e2e2'
typography:
  headline-xl:
    fontFamily: Inter
    fontSize: 36px
    fontWeight: '600'
    lineHeight: 44px
    letterSpacing: -0.025em
  headline-xl-mobile:
    fontFamily: Inter
    fontSize: 28px
    fontWeight: '600'
    lineHeight: 36px
    letterSpacing: -0.02em
  headline-lg:
    fontFamily: Inter
    fontSize: 28px
    fontWeight: '600'
    lineHeight: 36px
    letterSpacing: -0.02em
  headline-lg-mobile:
    fontFamily: Inter
    fontSize: 22px
    fontWeight: '600'
    lineHeight: 30px
    letterSpacing: -0.015em
  headline-md:
    fontFamily: Inter
    fontSize: 20px
    fontWeight: '600'
    lineHeight: 28px
    letterSpacing: -0.015em
  headline-sm:
    fontFamily: Inter
    fontSize: 16px
    fontWeight: '600'
    lineHeight: 24px
    letterSpacing: -0.01em
  body-lg:
    fontFamily: Inter
    fontSize: 16px
    fontWeight: '400'
    lineHeight: 24px
    letterSpacing: 0em
  body-md:
    fontFamily: Inter
    fontSize: 14px
    fontWeight: '400'
    lineHeight: 20px
    letterSpacing: 0em
  body-sm:
    fontFamily: Inter
    fontSize: 12px
    fontWeight: '400'
    lineHeight: 16px
    letterSpacing: 0.01em
  label-lg:
    fontFamily: Inter
    fontSize: 14px
    fontWeight: '500'
    lineHeight: 20px
    letterSpacing: 0.01em
  label-md:
    fontFamily: Inter
    fontSize: 12px
    fontWeight: '500'
    lineHeight: 16px
    letterSpacing: 0.02em
  label-sm:
    fontFamily: Inter
    fontSize: 11px
    fontWeight: '600'
    lineHeight: 14px
    letterSpacing: 0.04em
  tabular-stat:
    fontFamily: Inter
    fontSize: 24px
    fontWeight: '600'
    lineHeight: 32px
    letterSpacing: -0.02em
rounded:
  sm: 0.25rem
  DEFAULT: 0.5rem
  md: 0.75rem
  lg: 1rem
  xl: 1.5rem
  full: 9999px
spacing:
  gutter: 1.5rem
  gutter-sm: 1rem
  margin: 2rem
  margin-mobile: 1rem
  space-xs: 0.25rem
  space-sm: 0.5rem
  space-md: 1rem
  space-lg: 1.5rem
  space-xl: 2rem
---

## Brand & Style

This design system delivers an ultra-calm, restrained, and utilitarian experience tailored for modern commerce management. Built to counter dashboard fatigue, the aesthetic merges Scandinavian minimalism with purposeful operational ergonomics. The interface exudes clarity, order, and quiet confidence—providing founders, operators, and inventory managers with an uncluttered workspace that reduces cognitive load during high-stakes store monitoring.

The style avoids superfluous decoration. Instead, it relies on expansive negative space, disciplined geometric proportions, feather-light borders, and subtle elevation changes. The warm terracotta accent—rooted in tactile, artisanal tones—is used sparingly to anchor user focus and identify active states, while leaving vital analytical signals to pure semantic colors.

## Colors

The palette balances airy, pristine backdrops with deliberate terracotta accents and disciplined neutral surfaces. 

- **Primary (`#F0A678`):** The signature terracotta tone. Reserved strictly for primary callouts, selected tabs, key active controls, and focused navigational items. It must not be overused across large continuous surfaces.
- **Secondary (`#111827`):** Deep charcoal neutral serving as the anchor for primary typography, dominant badges, and strong high-contrast interactions.
- **Tertiary (`#E5E7EB`):** Subtle structural gray used for hairline dividers, inactive borders, and quiet UI framework lines.
- **Neutral Canvas (`#FAFAFA` / `#FFFFFF`):** High-key, tranquil workspace surfaces that separate interactive cards from the base background layer.

### Functional & Semantic Roles
Functional semantics are strictly reserved and never co-opted for standard branding:
- **Success (`#10B981`):** Indicates positive margins, healthy inventory levels, and successful transactions.
- **Warning (`#F59E0B`):** Alerts operators to low-stock thresholds, pending verification, and delivery bottlenecks.
- **Critical / Alert (`#EF4444`):** Denotes unprofitable SKU runs, payment failures, or urgent stock depletion alerts.

### Dark Mode Adaptation
In dark mode, the canvas steps back into rich basalt tones (`#0B0F17` for base app surface, `#151B26` for card containers). The primary terracotta accent adjusts slightly in brightness to `#F5B892` to retain contrast, while hairline borders transition to low-opacity white (`rgba(255, 255, 255, 0.08)`).

## Typography

Typography prioritizes functional legibility, structural balance, and flawless data representation. Inter provides uniform metrics across desktop and compact viewports. 

### Tabular Formatting & Currency Standards
All financial metrics, quantities, and transactional tables must apply `font-variant-numeric: tabular-nums` to eliminate layout jitter during live-updating telemetry. 

The native currency token is the Bangladeshi Taka (`৳` / BDT). Currency symbols should be formatted as follows:
- The symbol precedes the figure with a non-breaking half-space (`৳ 12,450.00`).
- For compact dashboard overview metric cards, the currency mark shares the baseline with the numeral but uses a slightly desaturated weight (`label-md` or `body-md` attached to `tabular-stat`) to preserve numeric legibility.

## Layout & Spacing

The layout is built upon a flexible 12-column responsive grid underpinned by an 8px base rhythm. Large horizontal padding creates an open, uncluttered viewing field.

- **Desktop (1280px+):** 12-column layout with `2rem` outer page margins and `1.5rem` gutters. Metric overview cards are typically arranged in 3- or 4-column groupings.
- **Tablet (768px - 1279px):** 8-column layout with `1.5rem` outer margins and `1rem` gutters. Metric cards wrap into 2-column pairs.
- **Mobile (< 768px):** 4-column layout with `1rem` margins and `1rem` gutters. Metric cards stack single-file or employ horizontal swipe rails.

Section spacing strictly relies on the `space-*` scale. Component padding scales predictably: compact controls use `space-xs` and `space-sm`, standard inputs use `space-md`, and content cards use `space-lg` to `space-xl` for breathing room.

## Elevation & Depth

Visual hierarchy is maintained through delicate tonal stratification and ambient soft illumination rather than heavy dropshadows.

1. **Base Layer:** The global canvas renders in `#FAFAFA`, providing soft contrast against elevated panels.
2. **Card Surfaces:** Primary cards are pure `#FFFFFF`, outlined with a microscopic `1px` stroke in `#F3F4F6` (or `#E5E7EB` for table dividers).
3. **Ambient Shadows:** Standard surface elevation uses an ultra-diffused drop shadow: `0 1px 3px 0 rgba(0, 0, 0, 0.04), 0 1px 2px -1px rgba(0, 0, 0, 0.03)`. This subtle lift separates operational surfaces without visually breaking the plane.
4. **Active & Hover States:** Raised cards or floating overlays (e.g., date pickers, popovers) utilize `0 10px 15px -3px rgba(0, 0, 0, 0.05), 0 4px 6px -4px rgba(0, 0, 0, 0.02)`.
5. **Dark Mode Depth:** Dropshadows are neutralized, with separation driven entirely by surface tone shifts (`#0B0F17` vs `#151B26`) and hairline borders (`rgba(255, 255, 255, 0.08)`).

## Shapes

The interface employs a balanced corner radius scale (`roundedness: 2`) that pairs smooth curves with structural precision.

- **Primary Cards & Modals:** Standardized on `rounded-xl` (1.5rem / 24px) or `rounded-lg` (1rem / 16px) depending on surface hierarchy.
- **Interactive Elements (Buttons, Inputs, Selectors):** Standardized on `0.5rem` (8px), producing clean corners that integrate smoothly into dense data layouts.
- **Status Tags & Micro-Badges:** Use full pills (`9999px`) to immediately distinguish classification indicators from square interactive inputs.

## Components

### Buttons
- **Primary:** Background in `#F0A678` with crisp white text (`#FFFFFF`) or deep charcoal (`#111827`) depending on required contrast thresholds. Rounded to `0.5rem`. Smooth hover states soften by 6% brightness.
- **Secondary / Outline:** Background in `#FFFFFF`, with a 1px border in `#E5E7EB` and text in `#111827`. Hover shifts the background to `#F9FAFB`.
- **Tertiary / Ghost:** No border or fill; uses `#4B5563` text and applies `#F3F4F6` background padding on hover.

### Inputs & Selectors
- Height is fixed at `40px` (or `36px` for dense data filtering).
- Base container: `#FFFFFF` surface with `1px` border in `#E5E7EB` and `0.5rem` corner radius.
- Focus: Hairline focus ring tinted in primary terracotta (`#F0A678` at `35%` opacity) with an inner stroke transition to `#F0A678`.
- Placeholder text in `#9CA3AF`.

### Status Chips & Pills
- **Success (Profitable/In Stock):** Background `#ECFDF5`, text `#065F46`, leading circular dot `#10B981`.
- **Warning (Low Inventory):** Background `#FFFBEB`, text `#92400E`, leading circular dot `#F59E0B`.
- **Critical (Negative Margin/Out of Stock):** Background `#FEF2F2`, text `#991B1B`, leading circular dot `#EF4444`.
- Shape: Fully rounded (`9999px`), vertical padding `2px`, horizontal padding `10px`, typography `label-sm`.

### Metric Summary Cards
- White `#FFFFFF` surface with `1px` solid `#F3F4F6` perimeter border and `1.5rem` padding.
- Metric headline in `tabular-stat` styling (`#111827`), paired with an uppercase or medium label (`label-md` in `#6B7280`).
- Trailing status badge shows delta indicators (e.g., `+14.2%`) using semantic status colors.

### Tables & Data Lists
- Headers use `label-sm` in `#6B7280` with uppercase styling and a subtle background fill of `#FAFAFA`.
- Rows feature minimal `1px` bottom borders in `#F3F4F6` with an interactive hover state in `#FAFAFA`.
- Numbers and BDT currency columns are consistently right-aligned and set with tabular numerals.
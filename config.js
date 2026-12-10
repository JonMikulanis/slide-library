// ─────────────────────────────────────────────────────────────
// Graphic Library — settings you fill in once (see SETUP.md)
// ─────────────────────────────────────────────────────────────
export const CONFIG = {
  // From dropbox.com/developers/apps → your app → Settings → "App key"
  dropboxAppKey: "51bo6ib81ux1zym",

  // Default library folder, as the path appears in Dropbox (starts with "/").
  // Each person can change it in the add-in's Settings panel if their path differs.
  libraryPath: "/Marketing/Graphic Library",

  // Order of library collections in "All collections" (other folders follow A to Z).
  // Both spellings are listed so renames in Dropbox don't change the order.
  collectionOrder: ["Icons", "Bentgo - Icons", "Design Elements", "Bluey", "Labels", "Lables", "Logo"],

  // Read-only product folders searched by name/SKU (nothing is copied). Type 4+ characters, e.g. BGKDUTBX.
  // Archive and WIP folders inside them are skipped.
  productSources: [
    { name: "Bentgo Products", path: "/Products/Bentgo" },
  ],

  // Slide size in points (13.333" x 7.5" = 960 x 540). Used to center and size inserts.
  slideWidthPt: 960,
  slideHeightPt: 540,

  // Largest share of the slide a freshly inserted image may take (like paste does).
  maxInsertFraction: 0.8,

  // Recolor swatches for SVGs. Each set is its own brand — they are never mixed.
  // Bentgo values come from the Bentgo PPTX template's theme.
  palettes: {
    "Bentgo": [
      { name: "Bentgo Blue", hex: "#058BEB" },
      { name: "Bentgo Sunshine", hex: "#FFBD32" },
      { name: "Tealicious", hex: "#2E9B9B" },
      { name: "Desktop Blue", hex: "#5D89B4" },
      { name: "Berry Chia", hex: "#9972AB" },
      { name: "Guava Getaway", hex: "#E28876" },
      { name: "Orange Fields", hex: "#EC7700" },
      { name: "Matcha Latte", hex: "#7E9F78" },
      { name: "Bentgo Sesame 75%", hex: "#404040" },
      { name: "Bentgo Oatmeal", hex: "#F1ECE6" },
    ],
    // "Pure Enrichment": [ { name: "...", hex: "#......" } ],   ← add when ready
    "Basics": [
      { name: "Black", hex: "#000000" },
      { name: "White", hex: "#FFFFFF" },
    ],
  },
};

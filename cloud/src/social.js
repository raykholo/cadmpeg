// Social preview card tags (Open Graph + Twitter) for the progress pages. The image is built by the scoreboard
// publisher and served beside the scoreboard; every URL here is absolute because chat apps do not resolve relative ones.
const BASE = "https://progress.dutchmancad.xyz";
export const CARD_IMAGE = `${BASE}/scoreboard/og.png`;
const attr = (s) => String(s).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
export function socialTags({ title, description, path = "/" }) {
  const alt = "Dutchman progress: the Dutchman ship logo, the current fixture numbers and pictures of converted designs";
  const m = (k, v, name = "property") => `<meta ${name}="${k}" content="${attr(v)}">`;
  return [
    m("description", description, "name"),
    m("og:title", title), m("og:description", description), m("og:url", `${BASE}${path}`), m("og:type", "website"),
    m("og:site_name", "Dutchman progress"),
    m("og:image", CARD_IMAGE), m("og:image:type", "image/png"), m("og:image:width", "1200"), m("og:image:height", "630"), m("og:image:alt", alt),
    m("twitter:card", "summary_large_image", "name"), m("twitter:title", title, "name"),
    m("twitter:description", description, "name"), m("twitter:image", CARD_IMAGE, "name"), m("twitter:image:alt", alt, "name"),
  ].join("");
}
export const PAGE_CARDS = {
  designs: { title: "Dutchman progress: designs", description: "How well Dutchman turns real CAD designs into editable SolidCraft designs, design by design.", path: "/" },
  gallery: { title: "Dutchman progress: gallery", description: "Pictures of real public designs converted by Dutchman, next to the originals.", path: "/gallery" },
  fixtures: { title: "Dutchman progress: fixtures", description: "Small test designs built in each CAD program, and how Dutchman converts every one of them.", path: "/fixtures" },
};

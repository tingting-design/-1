import { mkdir, writeFile } from "fs/promises";

const outputDir = "assets";
const width = 1440;
const height = 900;

const escape = (value) =>
  String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");

const scenes = [
  {
    file: "pet-spa-reception.svg",
    title: "接待等候区",
    subtitle: "暖木、石材、猫犬分流",
    palette: ["#f6efe4", "#d7b98d", "#345c54", "#ef8f75"],
    elements: `
      <rect x="102" y="165" width="1236" height="602" rx="26" fill="#fbf7ee"/>
      <rect x="102" y="165" width="1236" height="120" rx="26" fill="#315b53"/>
      <rect x="180" y="338" width="390" height="315" rx="18" fill="#e7d6bd"/>
      <rect x="210" y="374" width="330" height="116" rx="14" fill="#fffaf1"/>
      <rect x="235" y="526" width="108" height="78" rx="18" fill="#f1977e"/>
      <rect x="369" y="526" width="108" height="78" rx="18" fill="#75b49e"/>
      <rect x="625" y="330" width="230" height="330" rx="20" fill="#efe4d2"/>
      <rect x="660" y="370" width="160" height="220" rx="18" fill="#ffffff"/>
      <path d="M708 462c13-38 58-38 72 0 20 56-92 56-72 0z" fill="#315b53" opacity=".88"/>
      <circle cx="710" cy="429" r="22" fill="#315b53" opacity=".88"/>
      <circle cx="778" cy="429" r="22" fill="#315b53" opacity=".88"/>
      <rect x="910" y="338" width="286" height="296" rx="22" fill="#f5ead7"/>
      <rect x="946" y="385" width="214" height="52" rx="12" fill="#d8bea0"/>
      <rect x="946" y="463" width="214" height="52" rx="12" fill="#d8bea0"/>
      <rect x="946" y="541" width="140" height="52" rx="12" fill="#d8bea0"/>
    `,
  },
  {
    file: "pet-spa-wash-bay.svg",
    title: "独立洗护区",
    subtitle: "低应激洗护台、柔和灯带",
    palette: ["#edf6f2", "#93cabb", "#2d6d63", "#cfc7bd"],
    elements: `
      <rect x="96" y="154" width="1248" height="624" rx="28" fill="#f2f8f5"/>
      <rect x="154" y="238" width="408" height="408" rx="24" fill="#d9e7e1"/>
      <rect x="202" y="330" width="312" height="196" rx="28" fill="#ffffff"/>
      <path d="M245 424c28-76 197-76 225 0 20 55-245 55-225 0z" fill="#8cc6b4"/>
      <circle cx="299" cy="378" r="42" fill="#8cc6b4"/>
      <circle cx="414" cy="378" r="42" fill="#8cc6b4"/>
      <path d="M708 260h360c84 0 152 68 152 152v72c0 84-68 152-152 152H708c-84 0-152-68-152-152v-72c0-84 68-152 152-152z" fill="#ffffff"/>
      <rect x="635" y="332" width="510" height="190" rx="24" fill="#d4e8e0"/>
      <rect x="682" y="366" width="146" height="122" rx="18" fill="#fdf8ef"/>
      <rect x="864" y="366" width="236" height="122" rx="18" fill="#fdf8ef"/>
      <path d="M1184 278v292" stroke="#2d6d63" stroke-width="14" stroke-linecap="round"/>
      <path d="M1136 308c48 0 48 62 0 62" fill="none" stroke="#2d6d63" stroke-width="12" stroke-linecap="round"/>
      <circle cx="1190" cy="618" r="20" fill="#ef9278"/>
    `,
  },
  {
    file: "pet-spa-grooming-suite.svg",
    title: "烘干美容区",
    subtitle: "透明隔间、专业修剪台",
    palette: ["#f7f1e8", "#dec49b", "#467a70", "#86b9d5"],
    elements: `
      <rect x="96" y="154" width="1248" height="624" rx="28" fill="#fff8ee"/>
      <rect x="156" y="244" width="420" height="386" rx="24" fill="#e7d4b6"/>
      <rect x="204" y="296" width="324" height="250" rx="22" fill="#fffdfa"/>
      <rect x="250" y="370" width="232" height="104" rx="28" fill="#77b69f"/>
      <circle cx="302" cy="352" r="38" fill="#77b69f"/>
      <circle cx="429" cy="352" r="38" fill="#77b69f"/>
      <rect x="642" y="240" width="240" height="390" rx="28" fill="#dcebec"/>
      <rect x="682" y="282" width="160" height="250" rx="20" fill="#ffffff" opacity=".9"/>
      <path d="M717 422c12-42 76-42 88 0 15 51-103 51-88 0z" fill="#467a70" opacity=".86"/>
      <rect x="940" y="254" width="258" height="360" rx="26" fill="#ffffff"/>
      <rect x="984" y="312" width="170" height="74" rx="16" fill="#86b9d5"/>
      <rect x="1012" y="428" width="116" height="116" rx="22" fill="#e8d3ac"/>
      <path d="M935 655h280" stroke="#467a70" stroke-width="16" stroke-linecap="round"/>
      <path d="M1070 546v110" stroke="#467a70" stroke-width="14" stroke-linecap="round"/>
    `,
  },
];

const makeSvg = (scene) => `
<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">
  <defs>
    <linearGradient id="bg" x1="0" x2="1" y1="0" y2="1">
      <stop offset="0" stop-color="${scene.palette[0]}"/>
      <stop offset=".58" stop-color="#fffdf8"/>
      <stop offset="1" stop-color="${scene.palette[1]}"/>
    </linearGradient>
    <filter id="shadow" x="-20%" y="-20%" width="140%" height="140%">
      <feDropShadow dx="0" dy="24" stdDeviation="24" flood-color="#26302e" flood-opacity=".18"/>
    </filter>
    <pattern id="floor" width="96" height="96" patternUnits="userSpaceOnUse">
      <path d="M0 96 96 0M-24 24 24-24M72 120 120 72" stroke="#d7c7af" stroke-width="2" opacity=".35"/>
    </pattern>
  </defs>
  <rect width="1440" height="900" fill="url(#bg)"/>
  <path d="M0 700h1440v200H0z" fill="url(#floor)" opacity=".7"/>
  <g filter="url(#shadow)">
    ${scene.elements}
  </g>
  <rect x="102" y="688" width="500" height="78" rx="18" fill="#26302e" opacity=".72"/>
  <text x="138" y="724" fill="#fffdf8" font-size="34" font-family="Microsoft YaHei, PingFang SC, sans-serif" font-weight="800">${escape(scene.title)}</text>
  <text x="138" y="754" fill="#e9f2ee" font-size="19" font-family="Microsoft YaHei, PingFang SC, sans-serif">${escape(scene.subtitle)}</text>
  <circle cx="1215" cy="222" r="34" fill="${scene.palette[2]}" opacity=".92"/>
  <path d="M1201 219c5-18 23-18 28 0 8 25-36 25-28 0z" fill="#fff"/>
  <circle cx="1197" cy="205" r="8" fill="#fff"/>
  <circle cx="1229" cy="205" r="8" fill="#fff"/>
  <circle cx="1203" cy="240" r="7" fill="#fff"/>
  <circle cx="1223" cy="240" r="7" fill="#fff"/>
</svg>`;

await mkdir(outputDir, { recursive: true });

for (const scene of scenes) {
  await writeFile(`${outputDir}/${scene.file}`, makeSvg(scene), "utf8");
}

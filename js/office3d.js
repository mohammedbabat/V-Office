// V-Office – 3D-Büro (Three.js)
// Stellt window.VO_Office3D.render(container, daten) bereit. Rückgabe: Funktion zum Aufräumen.
import * as THREE from "three";
import { OrbitControls } from "three/addons/controls/OrbitControls.js";

const RAUM_B = 7, RAUM_T = 6, WAND_H = 1.5;
const STATUS_FARBE = { arbeitet: "#d97706", wartet: "#ea580c", offen: "#4f46e5", frei: "#059669" };

function textSprite(zeilen, opt = {}) {
  const c = document.createElement("canvas"), w = opt.w || 512, h = opt.h || 160;
  c.width = w; c.height = h;
  const g = c.getContext("2d");
  const r = 28;
  g.fillStyle = opt.bg || "rgba(255,255,255,.95)";
  g.beginPath(); g.roundRect(4, 4, w - 8, h - 8, r); g.fill();
  if (opt.rand) { g.lineWidth = 6; g.strokeStyle = opt.rand; g.stroke(); }
  let y = 18;
  for (const z of zeilen) {
    g.font = `${z.bold ? 700 : 500} ${z.size || 40}px Outfit, system-ui, sans-serif`;
    g.fillStyle = z.color || "#1f1b2e"; g.textAlign = "center"; g.textBaseline = "top";
    g.fillText(z.text, w / 2, y); y += (z.size || 40) + 10;
  }
  const tex = new THREE.CanvasTexture(c); tex.colorSpace = THREE.SRGBColorSpace; tex.anisotropy = 4;
  const s = new THREE.Sprite(new THREE.SpriteMaterial({ map: tex, depthTest: opt.depthTest ?? true }));
  const scale = opt.scale || 1.6;
  s.scale.set(scale, scale * h / w, 1);
  return s;
}

const mat = (color, extra = {}) => new THREE.MeshStandardMaterial(Object.assign({ color, roughness: 0.75 }, extra));
function box(w, h, d, m) { const b = new THREE.Mesh(new THREE.BoxGeometry(w, h, d), m); b.castShadow = b.receiveShadow = true; return b; }
function zyl(rt, rb, h, m, seg = 20) { const z = new THREE.Mesh(new THREE.CylinderGeometry(rt, rb, h, seg), m); z.castShadow = z.receiveShadow = true; return z; }

function pflanze() {
  const g = new THREE.Group();
  const topf = zyl(0.22, 0.17, 0.4, mat("#c2410c")); topf.position.y = 0.2; g.add(topf);
  for (const [x, y, z, r] of [[0, 0.75, 0, 0.32], [0.15, 0.95, 0.05, 0.22], [-0.12, 0.9, -0.08, 0.24]]) {
    const b = new THREE.Mesh(new THREE.SphereGeometry(r, 16, 12), mat("#16a34a")); b.position.set(x, y, z); b.castShadow = true; g.add(b);
  }
  return g;
}

function stuhl(farbe = "#334155") {
  const g = new THREE.Group();
  const sitz = box(0.5, 0.08, 0.5, mat(farbe)); sitz.position.y = 0.45; g.add(sitz);
  const lehne = box(0.5, 0.5, 0.08, mat(farbe)); lehne.position.set(0, 0.72, 0.22); g.add(lehne);
  const fuss = zyl(0.04, 0.04, 0.45, mat("#94a3b8")); fuss.position.y = 0.22; g.add(fuss);
  return g;
}

function arbeitsplatz(p) {
  const g = new THREE.Group();
  // Schreibtisch
  const platte = box(1.7, 0.07, 0.85, mat("#a16207", { roughness: 0.6 })); platte.position.y = 0.76; g.add(platte);
  for (const [x, z] of [[-0.78, -0.36], [0.78, -0.36], [-0.78, 0.36], [0.78, 0.36]]) {
    const b = box(0.06, 0.74, 0.06, mat("#78350f")); b.position.set(x, 0.37, z); g.add(b);
  }
  // Monitor
  const bild = new THREE.MeshStandardMaterial({ color: "#0f172a", emissive: p.status.cls === "arbeitet" ? "#60a5fa" : "#1e293b", emissiveIntensity: 0.9 });
  const mon = box(0.8, 0.48, 0.05, [mat("#111827"), mat("#111827"), mat("#111827"), mat("#111827"), bild, mat("#111827")]);
  mon.position.set(0, 1.12, -0.25); g.add(mon);
  const arm = box(0.06, 0.25, 0.06, mat("#111827")); arm.position.set(0, 0.88, -0.27); g.add(arm);
  const tast = box(0.55, 0.03, 0.18, mat("#e5e7eb")); tast.position.set(0, 0.81, 0.08); g.add(tast);
  if (p.ich) { const tasse = zyl(0.06, 0.05, 0.12, mat("#f97316")); tasse.position.set(0.6, 0.86, 0.1); g.add(tasse); }
  // Stuhl
  const st = stuhl(p.farbe); st.position.set(0, 0, 0.75); g.add(st);

  // Person
  const person = new THREE.Group();
  const koerper = zyl(0.2, 0.26, 0.62, mat(p.farbe)); koerper.position.y = 0.82; person.add(koerper);
  let kopf;
  if (p.typ === "ki") {
    kopf = box(0.36, 0.32, 0.32, mat("#e2e8f0", { metalness: 0.3, roughness: 0.4 }));
    for (const x of [-0.08, 0.08]) {
      const auge = new THREE.Mesh(new THREE.SphereGeometry(0.035, 10, 8), new THREE.MeshStandardMaterial({ color: p.farbe, emissive: p.farbe, emissiveIntensity: 1.2 }));
      auge.position.set(x, 0.02, -0.165); kopf.add(auge);
    }
    const antenne = zyl(0.015, 0.015, 0.16, mat("#64748b")); antenne.position.y = 0.24; kopf.add(antenne);
    const kugel = new THREE.Mesh(new THREE.SphereGeometry(0.045, 10, 8), new THREE.MeshStandardMaterial({ color: p.farbe, emissive: p.farbe, emissiveIntensity: 1 }));
    kugel.position.y = 0.34; kopf.add(kugel);
  } else {
    kopf = new THREE.Mesh(new THREE.SphereGeometry(0.2, 20, 16), mat("#d6a77a"));
    const haar = new THREE.Mesh(new THREE.SphereGeometry(0.21, 20, 16, 0, Math.PI * 2, 0, Math.PI / 2.2), mat("#1f1b2e"));
    haar.position.y = 0.02; haar.rotation.x = 0.25; kopf.add(haar);
    kopf.castShadow = true;
  }
  kopf.position.y = 1.32; person.add(kopf);
  person.position.z = 0.7;
  person.rotation.y = Math.PI; // schaut zum Monitor
  g.add(person);

  // Namensschild
  const statusFarbe = STATUS_FARBE[p.status.cls] || "#475569";
  const schild = textSprite([
    { text: (p.typ === "ki" ? "🤖 " : "") + p.name + (p.ich ? " (du)" : ""), bold: true, size: 42 },
    { text: p.rolle, size: 28, color: "#6b6880" },
    { text: p.status.text, size: 28, color: statusFarbe, bold: true }
  ], { h: 190, scale: 2.1, rand: p.ich ? "#f97316" : null });
  schild.position.set(0, 2.4, 0.7); g.add(schild);

  // Ausrufezeichen bei Freigabe
  let hinweis = null;
  if (p.status.cls === "wartet") {
    hinweis = textSprite([{ text: "!", bold: true, size: 90, color: "#fff" }], { w: 128, h: 128, bg: "#ea580c", scale: 0.45 });
    hinweis.position.set(0.95, 3.1, 0.7); g.add(hinweis);
  }

  g.userData = { href: p.href, person, kopf, mon, bild, hinweis, arbeitet: p.status.cls === "arbeitet", phase: Math.random() * 6 };
  return g;
}

function besprechung(text, href) {
  const g = new THREE.Group();
  const tisch = zyl(1.1, 1.1, 0.08, mat("#92400e", { roughness: 0.5 }), 40); tisch.position.y = 0.76; g.add(tisch);
  const fuss = zyl(0.12, 0.3, 0.74, mat("#78350f")); fuss.position.y = 0.37; g.add(fuss);
  for (let i = 0; i < 6; i++) {
    const a = i / 6 * Math.PI * 2, s = stuhl("#64748b");
    s.position.set(Math.sin(a) * 1.55, 0, Math.cos(a) * 1.55); s.rotation.y = a; g.add(s);
  }
  const ordner = box(0.35, 0.12, 0.25, mat("#6d28d9")); ordner.position.y = 0.86; g.add(ordner);
  const kaffee = zyl(0.07, 0.06, 0.14, mat("#f97316")); kaffee.position.set(0.4, 0.87, 0.2); g.add(kaffee);
  const schild = textSprite([{ text: text, bold: true, size: 40 }, { text: "Antippen für alle Aufgaben", size: 28, color: "#6b6880" }], { h: 140, scale: 1.9 });
  schild.position.y = 2.1; g.add(schild);
  g.userData = { href };
  return g;
}

function render(container, daten) {
  const breite = () => container.clientWidth, hoehe = () => container.clientHeight;
  const renderer = new THREE.WebGLRenderer({ antialias: true, alpha: true });
  renderer.setPixelRatio(Math.min(window.devicePixelRatio, 2));
  renderer.setSize(breite(), hoehe());
  renderer.shadowMap.enabled = true; renderer.shadowMap.type = THREE.PCFSoftShadowMap;
  renderer.outputColorSpace = THREE.SRGBColorSpace;
  container.appendChild(renderer.domElement);

  const scene = new THREE.Scene();
  const camera = new THREE.PerspectiveCamera(45, breite() / hoehe(), 0.1, 200);
  const istHoch = breite() < 600;
  const COLS = istHoch ? 2 : 4;
  const rows = Math.ceil(daten.raeume.length / COLS);
  const GES_B = COLS * RAUM_B, GES_T = rows * RAUM_T;
  if (istHoch) camera.position.set(5, 27, 21); else camera.position.set(7, 17, 19);

  const controls = new OrbitControls(camera, renderer.domElement);
  controls.target.set(0, 0, 0); controls.enableDamping = true;
  controls.maxPolarAngle = Math.PI / 2.25; controls.minDistance = 6; controls.maxDistance = 55;
  controls.autoRotate = true; controls.autoRotateSpeed = 0.4;
  controls.addEventListener("start", () => controls.autoRotate = false);

  // Licht
  scene.add(new THREE.HemisphereLight("#ffffff", "#c7c2d6", 1.4));
  const sonne = new THREE.DirectionalLight("#fff7ed", 1.8);
  sonne.position.set(14, 26, 12); sonne.castShadow = true;
  sonne.shadow.mapSize.set(2048, 2048);
  Object.assign(sonne.shadow.camera, { left: -20, right: 20, top: 20, bottom: -20, near: 1, far: 70 });
  scene.add(sonne);

  // Sockel
  const sockel = box(GES_B + 1.2, 0.5, GES_T + 1.2, mat("#3b3552")); sockel.position.y = -0.26; scene.add(sockel);

  const klickbar = [], animiert = [];
  const wandMat = mat("#f8fafc", { roughness: 0.9 });

  daten.raeume.forEach((r, i) => {
    const col = i % COLS, row = Math.floor(i / COLS);
    // letzte Reihe: wenige Räume werden breiter, damit keine Lücke bleibt
    const inReihe = Math.min(COLS, daten.raeume.length - row * COLS);
    const RB = GES_B / inReihe;
    const cx = -GES_B / 2 + RB * (col + 0.5), cz = -GES_T / 2 + RAUM_T * (row + 0.5);
    const raum = new THREE.Group(); raum.position.set(cx, 0, cz); scene.add(raum);

    // Boden (Holz hell, Rand in Abteilungsfarbe)
    const boden = box(RB - 0.1, 0.04, RAUM_T - 0.1, mat(r.id === "meeting" ? "#e7e5e4" : "#f5e6d3", { roughness: 0.85 }));
    boden.position.y = 0.0; raum.add(boden);
    const teppich = box(RB - 1.6, 0.02, RAUM_T - 1.8, mat(r.farbe, { roughness: 1, transparent: true, opacity: 0.18 }));
    teppich.position.set(0, 0.05, 0.2); teppich.receiveShadow = true; raum.add(teppich);

    // Wände: hinten und links (+ rechts/vorn am Rand), vorne niedrig für freie Sicht
    const hinten = box(RB, WAND_H, 0.15, wandMat); hinten.position.set(0, WAND_H / 2, -RAUM_T / 2); raum.add(hinten);
    const streifen = box(RB, 0.18, 0.17, mat(r.farbe)); streifen.position.set(0, WAND_H - 0.09, -RAUM_T / 2); raum.add(streifen);
    const links = box(0.15, WAND_H, RAUM_T, wandMat); links.position.set(-RB / 2, WAND_H / 2, 0); raum.add(links);
    if (col === inReihe - 1) { const re = box(0.15, WAND_H, RAUM_T, wandMat); re.position.set(RB / 2, WAND_H / 2, 0); raum.add(re); }
    // vordere Glaswand mit Tür-Lücke
    const glas = new THREE.MeshStandardMaterial({ color: "#bae6fd", transparent: true, opacity: 0.25, roughness: 0.1 });
    for (const [x, w] of [[-RB / 2 + 1.5, 3], [RB / 2 - 1.25, 2.5]]) {
      const g = new THREE.Mesh(new THREE.BoxGeometry(w, 0.5, 0.06), glas); g.position.set(x, 0.25, RAUM_T / 2); raum.add(g);
    }

    // Raumschild an der Rückwand
    const schild = textSprite([{ text: `${r.icon}  ${r.name}`, bold: true, size: 46, color: "#fff" }], { bg: r.farbe, h: 96, scale: 3.2 });
    schild.position.set(0, WAND_H + 0.55, -RAUM_T / 2 + 0.1); raum.add(schild);

    // Deko
    const pf = pflanze(); pf.position.set(RB / 2 - 0.6, 0, -RAUM_T / 2 + 0.6); raum.add(pf);

    if (r.meeting) {
      const m = besprechung(r.meeting.text, r.meeting.href); m.position.z = 0.3; raum.add(m); klickbar.push(m);
      return;
    }
    const n = r.plaetze.length;
    r.plaetze.forEach((p, j) => {
      const ap = arbeitsplatz(p);
      const x = n === 1 ? 0 : (j - (n - 1) / 2) * 2.6;
      ap.position.set(x, 0, -0.6);
      raum.add(ap); animiert.push(ap);
      if (p.href) klickbar.push(ap);
      if (p.ich) {
        const spot = new THREE.Mesh(new THREE.RingGeometry(1.25, 1.4, 48), new THREE.MeshBasicMaterial({ color: "#f97316", side: THREE.DoubleSide }));
        spot.rotation.x = -Math.PI / 2; spot.position.set(x, 0.05, -0.2); raum.add(spot);
      }
    });
  });

  // Klick / Tippen
  const ray = new THREE.Raycaster(), maus = new THREE.Vector2();
  let downPos = null;
  function treffer(ev) {
    const rect = renderer.domElement.getBoundingClientRect();
    maus.set(((ev.clientX - rect.left) / rect.width) * 2 - 1, -((ev.clientY - rect.top) / rect.height) * 2 + 1);
    ray.setFromCamera(maus, camera);
    const hits = ray.intersectObjects(klickbar, true);
    if (!hits.length) return null;
    let o = hits[0].object; while (o && !o.userData.href) o = o.parent;
    return o;
  }
  const onDown = ev => downPos = [ev.clientX, ev.clientY];
  const onUp = ev => {
    if (!downPos || Math.hypot(ev.clientX - downPos[0], ev.clientY - downPos[1]) > 6) return;
    const o = treffer(ev); if (o && daten.onClick) daten.onClick(o.userData.href);
  };
  const onMove = ev => { if (ev.pointerType === "mouse") renderer.domElement.style.cursor = treffer(ev) ? "pointer" : "grab"; };
  renderer.domElement.addEventListener("pointerdown", onDown);
  renderer.domElement.addEventListener("pointerup", onUp);
  renderer.domElement.addEventListener("pointermove", onMove);

  // Größe anpassen
  const ro = new ResizeObserver(() => {
    camera.aspect = breite() / hoehe(); camera.updateProjectionMatrix(); renderer.setSize(breite(), hoehe());
  });
  ro.observe(container);

  // Animation
  const uhr = new THREE.Clock();
  let laeuft = true;
  (function loop() {
    if (!laeuft) return;
    const t = uhr.getElapsedTime();
    for (const ap of animiert) {
      const u = ap.userData;
      if (u.arbeitet) {
        u.person.position.y = Math.abs(Math.sin(t * 6 + u.phase)) * 0.04;
        u.kopf.rotation.x = Math.sin(t * 3 + u.phase) * 0.12;
        u.bild.emissiveIntensity = 0.7 + Math.sin(t * 9 + u.phase) * 0.3;
      } else {
        u.kopf.rotation.y = Math.sin(t * 0.7 + u.phase) * 0.25;
      }
      if (u.hinweis) u.hinweis.position.y = 3.1 + Math.sin(t * 3 + u.phase) * 0.12;
    }
    controls.update();
    renderer.render(scene, camera);
    requestAnimationFrame(loop);
  })();

  return function aufraeumen() {
    laeuft = false; ro.disconnect(); controls.dispose();
    scene.traverse(o => {
      if (o.geometry) o.geometry.dispose();
      const m = o.material; (Array.isArray(m) ? m : m ? [m] : []).forEach(x => { x.map && x.map.dispose(); x.dispose(); });
    });
    renderer.dispose(); renderer.domElement.remove();
  };
}

window.VO_Office3D = { render };
window.dispatchEvent(new Event("vo-3d-bereit"));

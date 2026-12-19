"""
Avangard Web - 3D Shaffof Shisha (Liquid Glass) UI CSS moduli.
wbot_v22.py faylidagi WEB_UI_CSS o'zgaruvchisini shu bilan almashtiring
yoki import qiling: from ui_v23_glass import WEB_UI_CSS
"""

WEB_UI_CSS = """/* ===== 3D SHAFFOF SHISHA (LIQUID GLASS) TUGMALAR VA RAMKALAR ===== */

.web-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  padding: 7px 12px;
  border-radius: 12px;
  background: linear-gradient(
    145deg,
    rgba(255, 255, 255, 0.24) 0%,
    rgba(255, 255, 255, 0.06) 48%,
    rgba(255, 255, 255, 0.14) 100%
  );
  border: 1px solid rgba(255, 255, 255, 0.42);
  border-bottom: 1.5px solid rgba(255, 255, 255, 0.16);
  backdrop-filter: blur(22px) saturate(190%);
  -webkit-backdrop-filter: blur(22px) saturate(190%);
  box-shadow:
    inset 0 1.5px 1px rgba(255, 255, 255, 0.72),
    inset 0 -2px 4px rgba(0, 0, 0, 0.22),
    inset 1px 0 2px rgba(255, 255, 255, 0.30),
    0 8px 20px rgba(0, 0, 0, 0.34),
    0 2px 4px rgba(0, 0, 0, 0.22);
  color: #ffffff;
  text-shadow: 0 1px 3px rgba(0, 0, 0, 0.45);
  text-decoration: none;
  font-size: 13px;
  font-weight: 700;
  cursor: pointer;
  transition: transform .14s ease, box-shadow .16s ease, background .16s ease;
}
.web-btn:hover {
  background: linear-gradient(
    145deg,
    rgba(255, 255, 255, 0.32) 0%,
    rgba(255, 255, 255, 0.10) 50%,
    rgba(255, 255, 255, 0.20) 100%
  );
  transform: translateY(-1px);
  box-shadow:
    inset 0 2px 1.5px rgba(255, 255, 255, 0.85),
    inset 0 -2px 5px rgba(0, 0, 0, 0.20),
    0 12px 24px rgba(0, 0, 0, 0.38);
}
.web-btn:active {
  transform: translateY(1px) scale(0.97);
  box-shadow:
    inset 0 2px 5px rgba(0, 0, 0, 0.30),
    inset 0 -1px 1px rgba(255, 255, 255, 0.40),
    0 3px 8px rgba(0, 0, 0, 0.26);
}

.card {
  background: linear-gradient(
    160deg,
    rgba(255, 255, 255, 0.10) 0%,
    rgba(8, 26, 44, 0.22) 55%,
    rgba(255, 255, 255, 0.06) 100%
  );
  border: 1.5px solid rgba(255, 255, 255, 0.34);
  border-bottom-color: rgba(255, 255, 255, 0.16);
  backdrop-filter: blur(20px) saturate(180%);
  -webkit-backdrop-filter: blur(20px) saturate(180%);
  box-shadow:
    inset 0 1.5px 1px rgba(255, 255, 255, 0.50),
    inset 0 -2px 6px rgba(0, 0, 0, 0.26),
    0 16px 38px rgba(0, 0, 0, 0.42);
  border-radius: 16px;
  padding: 12px;
  margin-bottom: 12px;
}

.slide-stage {
  position: relative;
  width: 100%;
  aspect-ratio: 210 / 297;
  max-height: 66vh;
  border-radius: 12px;
  overflow: hidden;
  border: 1.5px solid rgba(255, 255, 255, 0.48);
  box-shadow:
    inset 0 1.5px 1px rgba(255, 255, 255, 0.55),
    0 12px 30px rgba(0, 0, 0, 0.42);
  background: #020617;
}

.side-rail {
  width: 38px;
  border-radius: 12px;
  background: linear-gradient(
    180deg,
    rgba(255, 255, 255, 0.18) 0%,
    rgba(255, 255, 255, 0.05) 50%,
    rgba(255, 255, 255, 0.12) 100%
  );
  border: 1px solid rgba(255, 255, 255, 0.36);
  backdrop-filter: blur(22px) saturate(190%);
  -webkit-backdrop-filter: blur(22px) saturate(190%);
  box-shadow:
    inset 0 1.5px 1px rgba(255, 255, 255, 0.58),
    inset 0 -2px 5px rgba(0, 0, 0, 0.24),
    0 10px 22px rgba(0, 0, 0, 0.32);
}
.side-rail .num-btn {
  border-radius: 8px;
  background: linear-gradient(145deg, rgba(255, 255, 255, 0.16), rgba(255, 255, 255, 0.04));
  border: 1px solid rgba(255, 255, 255, 0.28);
  box-shadow:
    inset 0 1px 0.5px rgba(255, 255, 255, 0.50),
    0 2px 6px rgba(0, 0, 0, 0.22);
  color: #fff;
}
.side-rail .num-btn.active {
  background: linear-gradient(145deg, rgba(255, 255, 255, 0.42), rgba(255, 255, 255, 0.16));
  border-color: rgba(255, 255, 255, 0.85);
  box-shadow:
    inset 0 1.5px 1.5px rgba(255, 255, 255, 0.90),
    0 0 12px rgba(125, 211, 252, 0.45),
    0 4px 10px rgba(0, 0, 0, 0.30);
  transform: scale(1.08);
}

.nav-circle,
.nav-edge-btn {
  background: linear-gradient(
    145deg,
    rgba(255, 255, 255, 0.26) 0%,
    rgba(255, 255, 255, 0.07) 52%,
    rgba(255, 255, 255, 0.16) 100%
  );
  border: 1px solid rgba(255, 255, 255, 0.46);
  border-bottom: 1.5px solid rgba(255, 255, 255, 0.18);
  backdrop-filter: blur(24px) saturate(200%);
  -webkit-backdrop-filter: blur(24px) saturate(200%);
  box-shadow:
    inset 0 2px 1.2px rgba(255, 255, 255, 0.78),
    inset 0 -2px 5px rgba(0, 0, 0, 0.26),
    inset 1px 0 2px rgba(255, 255, 255, 0.32),
    0 10px 22px rgba(0, 0, 0, 0.36);
  color: #ffffff;
  text-shadow: 0 1px 4px rgba(0, 0, 0, 0.45);
  transition: transform .14s ease, box-shadow .16s ease;
}
.nav-circle {
  width: 52px;
  height: 46px;
  border-radius: 14px;
}
.nav-edge-btn {
  height: 42px;
  padding: 0 16px;
  border-radius: 12px;
}
.nav-circle:active,
.nav-edge-btn:active {
  transform: translateY(1px) scale(0.96);
  box-shadow:
    inset 0 2px 6px rgba(0, 0, 0, 0.34),
    0 3px 8px rgba(0, 0, 0, 0.25);
}

.zoom-controls {
  background: linear-gradient(145deg, rgba(255, 255, 255, 0.20), rgba(10, 25, 47, 0.38));
  border: 1px solid rgba(255, 255, 255, 0.40);
  backdrop-filter: blur(18px) saturate(180%);
  -webkit-backdrop-filter: blur(18px) saturate(180%);
  box-shadow:
    inset 0 1px 1px rgba(255, 255, 255, 0.60),
    0 8px 18px rgba(0, 0, 0, 0.36);
  border-radius: 11px;
}
"""

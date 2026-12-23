"""Builds static/models/human.json for the Gj02Mart 3D try-on.

Source: MakeHuman base mesh + macro targets + eye mesh (all CC0 1.0).
  git clone --depth 1 --filter=blob:none --sparse https://github.com/makehumancommunity/makehuman mh
  cd mh && git sparse-checkout set makehuman/data/3dobjs makehuman/data/eyes makehuman/data/targets/macrodetails
Usage: python3 build_human.py /path/to/mh/makehuman/data  out/human.json
"""
import sys, json, base64, collections, math
import numpy as np

MH = sys.argv[1] if len(sys.argv) > 1 else "/tmp/mh/makehuman/data"
OUT = sys.argv[2] if len(sys.argv) > 2 else "human.json"
SHIFT_Y = 0.010   # feet sit 1 cm above the platform so shoe soles fit

# ---------------- base mesh ----------------
V, VT, groups, cur = [], [], collections.OrderedDict(), None
for line in open(f"{MH}/3dobjs/base.obj"):
    p = line.split()
    if not p: continue
    if p[0] == "v": V.append([float(x) for x in p[1:4]])
    elif p[0] == "vt": VT.append([float(x) for x in p[1:3]])
    elif p[0] == "g": cur = p[1]; groups.setdefault(cur, [])
    elif p[0] == "f": groups[cur].append([tuple(int(i) for i in q.split("/")[:2]) for q in p[1:]])
V = np.array(V); VT = np.array(VT)

def target(name):
    d = np.zeros_like(V)
    for l in open(f"{MH}/targets/macrodetails/{name}.target"):
        if l.startswith("#") or not l.strip(): continue
        a = l.split(); d[int(a[0])] = [float(x) for x in a[1:4]]
    return d

MUSCLE = 0.62                       # 0.5 = average, 1.0 = very muscular
mx = (MUSCLE - 0.5) * 2
P = V + (1 - mx) * target("universal-male-young-averagemuscle-averageweight") \
      + mx * target("universal-male-young-maxmuscle-averageweight") \
      + 1.0 * target("caucasian-male-young")
P = P * 0.1                          # decimetres -> metres

tri_v, tri_t = [], []
for f in groups["body"]:
    for k in range(1, len(f) - 1):
        tri_v.append([f[0][0] - 1, f[k][0] - 1, f[k + 1][0] - 1]); tri_t.append([f[0][1] - 1, f[k][1] - 1, f[k + 1][1] - 1])
tri_v = np.array(tri_v); tri_t = np.array(tri_t)
bodyv = np.unique(tri_v)
P[:, 0] -= 0.0
P[:, 1] += -P[bodyv, 1].min() + SHIFT_Y
J = {n[6:]: P[sorted({q[0] - 1 for f in groups[n] for q in f})].mean(0) for n in groups if n.startswith("joint-")}
H = P[bodyv, 1].max() - SHIFT_Y
print("height m:", round(H, 3))

# smooth normals (by position)
fn = np.cross(P[tri_v[:, 1]] - P[tri_v[:, 0]], P[tri_v[:, 2]] - P[tri_v[:, 0]])
N = np.zeros_like(P)
for k in range(3): np.add.at(N, tri_v[:, k], fn)
N /= np.maximum(np.linalg.norm(N, axis=1, keepdims=True), 1e-12)

def b64(a): return base64.b64encode(np.ascontiguousarray(a).tobytes()).decode()

def pack(pos, nrm, uv=None, col=None, idx=None):
    m = {"p": b64(pos.astype(np.float32)), "n": b64((nrm * 127).round().astype(np.int8)), "count": int(len(pos))}
    if uv is not None: m["u"] = b64(uv.astype(np.float32))
    if col is not None: m["c"] = b64((np.clip(col, 0, 1) * 255).round().astype(np.uint8))
    dt = np.uint16 if len(pos) < 65535 else np.uint32
    m["i"] = b64(idx.astype(dt).ravel()); m["i32"] = dt is np.uint32; m["tris"] = int(len(idx))
    return m

meshes = {}

# ---------------- body (with painted lips / brows / short hair) ----------------
pairs = np.unique(np.stack([tri_v.ravel(), tri_t.ravel()], 1), axis=0)
lookup = {(a, b): i for i, (a, b) in enumerate(pairs)}
bidx = np.array([lookup[(a, b)] for a, b in zip(tri_v.ravel(), tri_t.ravel())]).reshape(-1, 3)
bpos, bnrm, buv = P[pairs[:, 0]], N[pairs[:, 0]], VT[pairs[:, 1]]
eyeL, eyeR = J["l-eye"], J["r-eye"]; eye = (eyeL + eyeR) / 2; mouth = J["mouth"]
col = np.ones((len(bpos), 3))
x, y, z = bpos[:, 0], bpos[:, 1], bpos[:, 2]
def mix(w, c): global col; col = col * (1 - w[:, None]) + (col * np.array(c)) * w[:, None]
w = np.clip(1 - (((x - mouth[0]) / 0.030) ** 2 + ((y - mouth[1]) / 0.0115) ** 2), 0, 1) ** 0.6 * (z > mouth[2] - 0.03)
mix(w * 0.85, (0.95, 0.52, 0.52))
for s in (-1, 1):
    cx = eye[0] + s * 0.032
    w = np.clip(1 - (((x - cx) / 0.029) ** 2 + ((y - (eye[1] + 0.034)) / 0.0075) ** 2), 0, 1) ** 0.5 * (z > eye[2] - 0.035)
    mix(w * 0.9, (0.42, 0.33, 0.28))
hc = np.array([0.0, eye[1], eye[2] - 0.085]); d = bpos - hc
phi = np.abs(np.arctan2(d[:, 0], d[:, 2])); th = eye[1] + np.interp(phi, [0, 0.7, 1.3, 1.9, 2.6, 3.15], [0.080, 0.072, 0.052, 0.022, -0.035, -0.045])
rh = np.hypot(d[:, 0], d[:, 2])
w = np.clip((y - th) / 0.012 + 0.5, 0, 1) * (rh < 0.100) * (y > eye[1] - 0.07)
mix(w * 0.88, (0.30, 0.24, 0.20))
meshes["body"] = pack(bpos, bnrm, buv, col, bidx)

# ---------------- eyes ----------------
ev, evt, ef = [], [], []
for line in open(f"{MH}/eyes/high-poly/high-poly.obj"):
    p = line.split()
    if not p: continue
    if p[0] == "v": ev.append([float(a) for a in p[1:4]])
    elif p[0] == "vt": evt.append([float(a) for a in p[1:3]])
    elif p[0] == "f": ef.append([tuple(int(i) for i in q.split("/")[:2]) for q in p[1:]])
ev = np.array(ev) * 0.1; evt = np.array(evt)
old = {n: V[sorted({q[0] - 1 for f in groups[n] for q in f})].mean(0) * 0.1 for n in ("joint-l-eye", "joint-r-eye")}
scale = np.linalg.norm(eyeL - eyeR) / np.linalg.norm(old["joint-l-eye"] - old["joint-r-eye"])
newp = ev.copy()
for nm, c_new in (("joint-l-eye", eyeL), ("joint-r-eye", eyeR)):
    sel = (ev[:, 0] - (old["joint-l-eye"][0] + old["joint-r-eye"][0]) / 2) * (old[nm][0] - (old["joint-l-eye"][0] + old["joint-r-eye"][0]) / 2) > 0
    newp[sel] = c_new + (ev[sel] - old[nm]) * scale
etri = []
for f in ef:
    for k in range(1, len(f) - 1): etri.append([f[0], f[k], f[k + 1]])
epairs = {}; eidx = []
for t in etri:
    for q in t: epairs.setdefault(q, len(epairs))
    eidx.append([epairs[q] for q in t])
keys = sorted(epairs, key=epairs.get)
epos = newp[[k[0] - 1 for k in keys]]; euv = evt[[k[1] - 1 for k in keys]]
eidx = np.array(eidx)
en = np.cross(epos[eidx[:, 1]] - epos[eidx[:, 0]], epos[eidx[:, 2]] - epos[eidx[:, 0]]); enrm = np.zeros_like(epos)
for k in range(3): np.add.at(enrm, eidx[:, k], en)
enrm /= np.maximum(np.linalg.norm(enrm, axis=1, keepdims=True), 1e-12)
meshes["eyes"] = pack(epos, enrm, euv, None, eidx)

# ---------------- garments by clipping + offsetting the body surface ----------------
SP = P[tri_v]; SN = N[tri_v]            # triangle soup (T,3,3)

def clip(pos, nrm, n, d, keep_le=True):
    n = np.asarray(n, float); s = pos @ n - d
    if not keep_le: s = -s
    ins = s <= 0; cnt = ins.sum(1)
    outp = [pos[cnt == 3]]; outn = [nrm[cnt == 3]]
    for i in np.where((cnt == 1) | (cnt == 2))[0]:
        poly_p, poly_n = [], []
        for a in range(3):
            b = (a + 1) % 3
            if ins[i, a]: poly_p.append(pos[i, a]); poly_n.append(nrm[i, a])
            if ins[i, a] != ins[i, b]:
                t = s[i, a] / (s[i, a] - s[i, b]); poly_p.append(pos[i, a] + t * (pos[i, b] - pos[i, a]))
                nn = nrm[i, a] + t * (nrm[i, b] - nrm[i, a]); poly_n.append(nn / np.linalg.norm(nn))
        for k in range(1, len(poly_p) - 1):
            outp.append(np.array([[poly_p[0], poly_p[k], poly_p[k + 1]]])); outn.append(np.array([[poly_n[0], poly_n[k], poly_n[k + 1]]]))
    return np.concatenate(outp), np.concatenate(outn)

def seg_dist(c, a, b):
    ab = b - a; t = np.clip(((c - a) @ ab) / (ab @ ab), 0, 1)
    return np.linalg.norm(c - (a + t[:, None] * ab), axis=1)

def arm_dist(c, side):
    S, E, W = J[f"{side}-shoulder"], J[f"{side}-elbow"], J[f"{side}-hand"]
    Wend = W + (W - E) / np.linalg.norm(W - E) * 0.24          # include the fingers
    return np.minimum(np.minimum(seg_dist(c, S, E), seg_dist(c, E, W)), seg_dist(c, W, Wend))

def forearm(cen):
    m = np.zeros(len(cen), bool)
    for side in ("l", "r"):
        E, W = J[f"{side}-elbow"], J[f"{side}-hand"]; d = (W - E) / np.linalg.norm(W - E)
        m |= (((cen - E) @ d) > -0.03) & (arm_dist(cen, side) < 0.14)
    return m

def smooth01(a, b, x): t = np.clip((x - a) / (b - a), 0, 1); return t * t * (3 - 2 * t)

def warp_legs(f_top, f_bot):
    def w(pos):
        out = pos.copy()
        for sgn, side in ((1, "l"), (-1, "r")):
            m = np.sign(pos[:, 0]) == sgn
            ys = [J[f"{side}-ankle"][1], J[f"{side}-knee"][1], J[f"{side}-upper-leg"][1]]
            ax = np.interp(pos[m, 1], ys, [J[f"{side}-ankle"][0], J[f"{side}-knee"][0], J[f"{side}-upper-leg"][0]])
            az = np.interp(pos[m, 1], ys, [J[f"{side}-ankle"][2], J[f"{side}-knee"][2], J[f"{side}-upper-leg"][2]])
            f = np.interp(pos[m, 1], [ys[0], ys[1], ys[2]], [f_bot, (f_bot + f_top) / 2, f_top])
            f = 1 + (f - 1) * smooth01(0.02, 0.09, np.abs(pos[m, 0]))
            out[m, 0] = ax + (pos[m, 0] - ax) * f; out[m, 2] = az + (pos[m, 2] - az) * f
        return out
    return w

def warp_torso(f):
    def w(pos):
        out = pos.copy(); out[:, 0] *= f; out[:, 2] = 0.015 + (pos[:, 2] - 0.015) * f; return out
    return w

def finish(name, pos, nrm, off, yr, warp=None):
    cen = pos.mean(1)
    uvx = np.arctan2(pos[..., 0], pos[..., 2] + 0.0) / (2 * math.pi) + 0.5
    uvy = (pos[..., 1] - yr[0]) / (yr[1] - yr[0])
    key = np.round(pos.reshape(-1, 3) * 1e4).astype(np.int64)
    _, first, inv = np.unique(key, axis=0, return_index=True, return_inverse=True)
    fp = pos.reshape(-1, 3)[first]; fn_ = nrm.reshape(-1, 3)[first]
    fuv = np.stack([uvx.reshape(-1)[first], uvy.reshape(-1)[first]], 1)
    fpo = fp + fn_ * off
    if warp is not None: fpo = warp(fpo)
    meshes[name] = pack(fpo, fn_, fuv, None, inv.reshape(-1, 3))
    print(f"{name:11s} tris={len(pos):6d} verts={len(fp):6d}")

def region(pred_keep, y0=None, y1=None):
    pos, nrm = SP, SN
    if y0 is not None: pos, nrm = clip(pos, nrm, (0, 1, 0), y0, keep_le=False)
    if y1 is not None: pos, nrm = clip(pos, nrm, (0, 1, 0), y1, keep_le=True)
    cen = pos.mean(1); k = pred_keep(pos, cen)
    return pos[k], nrm[k]

pel, neck, knee, ank = J["pelvis"][1], J["neck"][1], (J["l-knee"][1] + J["r-knee"][1]) / 2, (J["l-ankle"][1] + J["r-ankle"][1]) / 2
print({k: np.round(v, 3).tolist() for k, v in J.items() if k in ("pelvis", "neck", "head", "l-shoulder", "l-elbow", "l-hand", "l-knee", "l-ankle", "mouth", "l-eye")})

# --- T-shirt: torso + short sleeves (cut by a plane across the upper arm) ---
def shirt():
    pos, nrm = clip(SP, SN, (0, 1, 0), pel - 0.08, keep_le=False)
    pos, nrm = clip(pos, nrm, (0, 1, 0), neck + 0.01, keep_le=True)
    for side in ("l", "r"):
        S, E = J[f"{side}-shoulder"], J[f"{side}-elbow"]; d = (E - S) / np.linalg.norm(E - S)
        L = 0.50 * np.linalg.norm(E - S)
        tube = arm_dist(pos.mean(1), side) < 0.085
        tp, tn = clip(pos[tube], nrm[tube], d, float(S @ d) + L, keep_le=True)
        pos = np.concatenate([pos[~tube], tp]); nrm = np.concatenate([nrm[~tube], tn])
    k = ~forearm(pos.mean(1))
    return pos[k], nrm[k]
pos, nrm = shirt()
finish("top", pos, nrm, 0.012, (pel - 0.05, neck + 0.02), warp_torso(1.06))

# --- pants / shorts: torso below the waist + legs, arms excluded ---
def legs_keep(pos, cen):
    return (arm_dist(cen, "l") > 0.09) & (arm_dist(cen, "r") > 0.09) & ~forearm(cen)
waist = pel + 0.065
pos, nrm = region(legs_keep, ank + 0.012, waist); finish("pants_long", pos, nrm, 0.010, (ank, waist), warp_legs(1.03, 1.28))
pos, nrm = region(legs_keep, knee + 0.12, waist); finish("pants_short", pos, nrm, 0.010, (knee, waist), warp_legs(1.03, 1.16))
pos, nrm = region(legs_keep, knee + 0.17, waist - 0.01); finish("default_shorts", pos, nrm, 0.008, (knee, waist), warp_legs(1.03, 1.10))

# --- shoes: foot + ankle collar, upper and sole separately ---
top_y = ank + 0.045
pos, nrm = region(lambda p, c: np.ones(len(c), bool), None, top_y)
cy = pos.mean(1)[:, 1]
finish("shoe_upper", pos[cy >= 0.035], nrm[cy >= 0.035], 0.013, (0, top_y))
finish("shoe_sole", pos[cy < 0.035], nrm[cy < 0.035], 0.019, (0, top_y))

# --- mask: whole head from under the chin, with an eye opening ---
cut = mouth[1] - 0.085
def mask_keep(pos, cen):
    strip = (cen[:, 1] > eye[1] - 0.022) & (cen[:, 1] < eye[1] + 0.036) & (cen[:, 2] > eye[2] - 0.05) & (np.abs(cen[:, 0]) < 0.072)
    return ~strip
pos, nrm = region(mask_keep, cut, None)
pos, nrm = pos[pos.mean(1)[:, 1] > cut], nrm[pos.mean(1)[:, 1] > cut]
finish("mask", pos, nrm, 0.0045, (cut, eye[1] + 0.14))

json.dump({"height": float(H), "shiftY": SHIFT_Y, "meshes": meshes, "license": "CC0 1.0 (MakeHuman base mesh, targets, eyes)"}, open(OUT, "w"), separators=(",", ":"))
import os; print("wrote", OUT, os.path.getsize(OUT) // 1024, "KB")

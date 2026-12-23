"""Extrait rapide d'une vidéo YouTube (formats MP4 DASH) : on lit l'index (sidx) du fichier pour ne télécharger
que les morceaux qui couvrent la séquence, en plusieurs connexions à la fois (YouTube bride une connexion unique),
puis ffmpeg assemble et coupe sans réencoder."""
import os
import struct
import subprocess
import threading
from concurrent.futures import ThreadPoolExecutor

import requests

CHUNK = 2 * 1024 * 1024


def _get(sess, url, a, b, headers, tries=5):
    h = dict(headers or {})
    h["Range"] = f"bytes={a}-{b}"
    last = None
    for _ in range(tries):
        try:
            r = sess.get(url, headers=h, timeout=40)
            if r.status_code in (200, 206) and r.content:
                return r.content[: b - a + 1]
            last = RuntimeError(f"HTTP {r.status_code}")
        except Exception as e:  # réseau : on réessaie
            last = e
    raise last


def _boxes(data, start=0):
    pos = start
    while pos + 8 <= len(data):
        size, typ = struct.unpack(">I4s", data[pos:pos + 8])
        hdr = 8
        if size == 1:
            if pos + 16 > len(data):
                return
            size = struct.unpack(">Q", data[pos + 8:pos + 16])[0]
            hdr = 16
        if size < hdr:
            return
        yield typ.decode("latin1"), pos, size, hdr
        pos += size


def read_index(sess, url, headers):
    """Renvoie (fin de l'en-tête init, liste [(début_s, octet_début, octet_fin)])."""
    head = _get(sess, url, 0, 256 * 1024 - 1, headers)
    init_end, sidx = None, None
    for typ, pos, size, hdr in _boxes(head):
        if typ == "moov":
            init_end = pos + size
        if typ == "sidx":
            if pos + size > len(head):
                head += _get(sess, url, len(head), pos + size - 1, headers)
            sidx = (pos, size, hdr)
            break
    if not init_end or not sidx:
        raise RuntimeError("index introuvable")
    pos, size, hdr = sidx
    b = head[pos + hdr:pos + size]
    ver = b[0]
    timescale = struct.unpack(">I", b[8:12])[0]
    if ver == 0:
        ept, first = struct.unpack(">II", b[12:20])
        p = 20
    else:
        ept, first = struct.unpack(">QQ", b[12:28])
        p = 28
    count = struct.unpack(">H", b[p + 2:p + 4])[0]
    p += 4
    off = pos + size + first
    t = ept
    frags = []
    for _ in range(count):
        ref, dur, _sap = struct.unpack(">III", b[p:p + 12])
        p += 12
        sz = ref & 0x7FFFFFFF
        frags.append((t / timescale, off, off + sz - 1))
        off += sz
        t += dur
    frags.append((t / timescale, off, off))  # fin
    return init_end, frags


def fetch_part(url, headers, proxy, a, b, out, progress=None, workers=4):
    """Télécharge l'en-tête + les morceaux qui couvrent [a, b] secondes. Renvoie l'heure du premier morceau."""
    sess = requests.Session()
    if proxy:
        sess.proxies = {"http": proxy, "https": proxy}
    init_end, frags = read_index(sess, url, headers)
    i = max([k for k in range(len(frags) - 1) if frags[k][0] <= a] or [0])
    j = max([k for k in range(len(frags) - 1) if frags[k][0] < b] or [i])
    t0, lo, hi = frags[i][0], frags[i][1], frags[j][2]
    total = init_end + (hi - lo + 1)
    with open(out, "wb") as f:
        f.truncate(total)
    jobs = [(0, init_end - 1, 0)]
    x = lo
    while x <= hi:
        y = min(hi, x + CHUNK - 1)
        jobs.append((x, y, init_end + (x - lo)))
        x = y + 1
    lock = threading.Lock()
    done = [0]

    def run(job):
        s, e, at = job
        data = _get(sess, url, s, e, headers)
        with lock:
            with open(out, "r+b") as f:
                f.seek(at)
                f.write(data)
            done[0] += len(data)
            if progress:
                progress(done[0], total)

    with ThreadPoolExecutor(workers) as ex:
        list(ex.map(run, jobs))
    return t0


def fast_cut(vfmt, afmt, a, b, out, proxy=None, progress=None):
    """vfmt/afmt : formats yt-dlp (url, http_headers). Crée out (.mp4) avec la séquence [a, b]."""
    d = os.path.dirname(out)
    vpath, apath = os.path.join(d, "v.mp4"), os.path.join(d, "a.m4a")
    tot = {"v": (0, 1), "a": (0, 1)}

    def prog(k):
        def f(x, n):
            tot[k] = (x, n)
            if progress:
                progress(sum(v[0] for v in tot.values()), sum(v[1] for v in tot.values()))
        return f

    res = {}

    def one(k, fmt, path):
        res[k] = fetch_part(fmt["url"], fmt.get("http_headers"), proxy, a, b, path, prog(k))

    th = [threading.Thread(target=one, args=("v", vfmt, vpath))]
    if afmt:
        th.append(threading.Thread(target=one, args=("a", afmt, apath)))
    errs = []
    for t in th:
        t.start()
    for t in th:
        t.join()
    if "v" not in res or (afmt and "a" not in res):
        raise RuntimeError("téléchargement des morceaux incomplet")
    cmd = ["ffmpeg", "-y", "-loglevel", "error", "-ss", f"{max(0.0, a - res['v']):.3f}", "-i", vpath]
    if afmt:
        cmd += ["-ss", f"{max(0.0, a - res['a']):.3f}", "-i", apath, "-map", "0:v:0", "-map", "1:a:0"]
    cmd += ["-t", f"{b - a:.3f}", "-c", "copy", "-avoid_negative_ts", "make_zero", "-movflags", "+faststart", out]
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=900)
    for p in (vpath, apath):
        if os.path.exists(p):
            os.remove(p)
    if r.returncode != 0 or not os.path.exists(out) or os.path.getsize(out) < 20000:
        raise RuntimeError("assemblage impossible : " + (r.stderr or "")[-200:])
    del errs
    return out

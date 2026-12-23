"""Kopi — récupère la transcription de plusieurs vidéos TikTok / YouTube
et les rassemble dans un document Word (Script 1, Script 2, ...)."""
import os, sys, re, random, zipfile, json, time, uuid, glob, shutil, threading, tempfile, subprocess, datetime, html
from concurrent.futures import ThreadPoolExecutor

import requests
import yt_dlp
from flask import Flask, request, jsonify, send_file, render_template, session, redirect
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or uuid.uuid4().hex
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 ** 3  # 2 Go par fichier

def find_groq_key():
    """Trouve la clé Groq même si le nom de la variable est mal écrit
    (espaces, minuscules, guillemets) ou si la clé a été collée ailleurs."""
    def clean(v):
        return (v or "").strip().strip('"').strip("'").strip()
    for k, v in os.environ.items():
        if "GROQ" in k.strip().upper() and clean(v):
            return clean(v)
    for k, v in os.environ.items():
        if clean(v).startswith("gsk_"):
            return clean(v)
        if clean(k).startswith("gsk_"):  # clé collée dans la case du nom
            return clean(k)
    return ""


GROQ_KEY = find_groq_key()


def find_env_key(hint, prefix=None):
    """Clé tolérante : nom de variable approximatif accepté (espaces, minuscules, guillemets)."""
    for k, v in os.environ.items():
        v = (v or "").strip().strip('"').strip("'").strip()
        if hint in k.strip().upper() and v:
            return v
    if prefix:
        for v in os.environ.values():
            v = (v or "").strip().strip('"').strip("'")
            if v.startswith(prefix) and len(v) > 30:
                return v
    return ""


GEMINI_KEY = find_env_key("GEMINI") or find_env_key("GOOGLE") or find_env_key("NANO", "AIza")
PEXELS_KEY = find_env_key("PEXELS")
PIXABAY_KEY = find_env_key("PIXABAY")
def _cf_env():
    """Trouve l'Account ID et le jeton Cloudflare quel que soit le nom donné aux variables."""
    acc = tok = ""
    items = [(re.sub(r"[^A-Z0-9]", "", k.upper()), (v or "").strip().strip('"').strip("'").strip())
             for k, v in os.environ.items()]
    for n, v in items:
        if not v:
            continue
        cf = "CLOUDFLARE" in n or n.startswith("CF") or "WORKERS" in n or n in ("ACCOUNT", "ACCOUNTID", "JETON", "TOKEN", "APITOKEN")
        if cf and ("ACCOUNT" in n or n.endswith("ID") or "COMPTE" in n) and not acc:
            acc = v
        elif cf and ("TOKEN" in n or "JETON" in n or "KEY" in n or "CLE" in n) and not tok:
            tok = v
    if tok and re.search(r"\s", tok):  # commande curl collée en entier : on garde seulement le jeton
        cands = re.findall(r"Bearer\s+([A-Za-z0-9_\-\.]{20,})", tok) or \
            sorted(re.findall(r"[A-Za-z0-9_\-]{30,}", tok), key=len, reverse=True)
        tok = cands[-1] if cands else ""
    m = re.search(r"[0-9a-f]{32}", acc or "")
    if m:  # garde seulement l'identifiant si du texte a été collé autour
        acc = m.group(0)
    if not acc:  # un Account ID Cloudflare = 32 caractères hexadécimaux
        for n, v in items:
            if re.fullmatch(r"[0-9a-f]{32}", v):
                acc = v; break
    if not tok:  # le jeton est souvent le seul long texte restant collé près de l'Account ID
        for n, v in items:
            if ("CLOUDFLARE" in n or n.startswith("CF")) and v != acc and re.fullmatch(r"[A-Za-z0-9_\-]{35,60}", v):
                tok = v; break
    return acc, tok


CF_ACCOUNT, CF_TOKEN = _cf_env()
print("Images : Cloudflare", "oui" if CF_ACCOUNT and CF_TOKEN else "non", "| Google", "oui" if GEMINI_KEY else "non",
      "| Pexels", "oui" if PEXELS_KEY else "non",
      "| Pixabay", "oui" if PIXABAY_KEY else "non", flush=True)
def _cf_check():
    global CF_ACCOUNT
    if not CF_TOKEN:
        return
    m = re.search(r"(?<![0-9a-fA-F])([0-9a-fA-F]{32})(?![0-9a-fA-F])", CF_ACCOUNT or "")
    if m and not re.fullmatch(r"[0-9a-f]{32}", CF_ACCOUNT or ""):  # l'ID est dedans, entouré d'autre chose
        CF_ACCOUNT = m.group(1).lower()
        print("Cloudflare : Account ID extrait de la valeur collée", flush=True)
    if not re.fullmatch(r"[0-9a-f]{32}", CF_ACCOUNT or ""):  # mauvais Account ID : on le récupère avec le jeton
        for path in ("accounts", "memberships"):
            try:
                r = requests.get(f"https://api.cloudflare.com/client/v4/{path}",
                                 headers={"Authorization": f"Bearer {CF_TOKEN}"}, timeout=20)
                res = r.json().get("result") or []
                ids = [(a.get("account") or {}).get("id") if path == "memberships" else a.get("id") for a in res]
                ids = [i for i in ids if i]
                if ids:
                    CF_ACCOUNT = ids[0]
                    print(f"Cloudflare : Account ID retrouvé automatiquement ({path})", flush=True)
                    break
            except Exception:
                pass
        shape = "".join("h" if c in "0123456789abcdef" else "A" if c.isalnum() else c for c in (CF_ACCOUNT or ""))[:60]
        print(f"Cloudflare : forme de la valeur Account = {shape}", flush=True)
    if False:
        try:
            r = requests.get("https://api.cloudflare.com/client/v4/accounts",
                             headers={"Authorization": f"Bearer {CF_TOKEN}"}, timeout=20)
            ids = [a.get("id") for a in (r.json().get("result") or []) if a.get("id")]
            if ids:
                CF_ACCOUNT = ids[0]
                print("Cloudflare : Account ID retrouvé automatiquement", flush=True)
            else:
                print("Cloudflare : Account ID introuvable avec le jeton", r.status_code, flush=True)
        except Exception as e:
            print("Cloudflare : recherche Account ID impossible", type(e).__name__, flush=True)
    if not CF_ACCOUNT:
        return
    try:
        r = requests.get("https://api.cloudflare.com/client/v4/user/tokens/verify",
                         headers={"Authorization": f"Bearer {CF_TOKEN}"}, timeout=20)
        ok = r.status_code == 200 and (r.json().get("result") or {}).get("status") == "active"
        print("Cloudflare : jeton", "valide" if ok else f"REFUSÉ ({r.status_code})",
              "| Account ID", "format ok" if re.fullmatch(r"[0-9a-f]{32}", CF_ACCOUNT) else f"format inattendu ({len(CF_ACCOUNT)} caractères)", flush=True)
    except Exception as e:
        print("Cloudflare : vérification impossible", type(e).__name__, flush=True)


import store as STORE_MOD
ST = STORE_MOD.Store(os.path.join(tempfile.gettempdir(), "kopi_historique.sqlite"), cf=lambda: (CF_ACCOUNT, CF_TOKEN))


INSTANCE = os.environ.get("RENDER_INSTANCE_ID") or uuid.uuid4().hex


def migrate_from_old():
    """Mise à jour de Kopi : pendant quelques secondes, l'ancien serveur répond encore à l'adresse publique.
    Le nouveau lui reprend les copies de scripts (faites et en cours) pour que rien ne soit perdu ni recommencé."""
    base = (os.environ.get("RENDER_EXTERNAL_URL") or "").rstrip("/")
    if not base:
        return
    s = requests.Session()
    try:
        if APP_PASSWORD:
            s.post(base + "/login", data={"password": APP_PASSWORD}, timeout=8, allow_redirects=False)
        r = s.get(base + "/api/history", timeout=8)
        if r.headers.get("X-Kopi-Instance") == INSTANCE or r.status_code != 200:
            return
        rows = [x for x in (r.json().get("jobs") or []) if x.get("kind") == "scripts"
                and time.time() - (x.get("updated") or x.get("created") or 0) < 5 * 86400][:15]
    except Exception:
        return
    got = 0
    for x in rows:
        try:
            if ST.job(x["id"]):
                continue
            texts = {}
            t = s.get(f"{base}/api/history/{x['id']}/text", timeout=25)
            if t.status_code == 200 and t.headers.get("X-Kopi-Instance") != INSTANCE:
                for block in re.split(r"\n\n(?=Script \d+ — )", t.text):
                    lines = block.split("\n", 2)
                    if len(lines) == 3 and lines[1].startswith("http"):
                        texts[lines[1].strip()] = (lines[0].split(" — ", 1)[-1], lines[2].strip())
            items = []
            if x["status"] == "running":
                lj = s.get(f"{base}/api/job/{x['id']}", timeout=15)
                if lj.status_code == 200 and lj.headers.get("X-Kopi-Instance") != INSTANCE:
                    for it in lj.json().get("items") or []:
                        tx = texts.get(it["url"])
                        items.append({"n": it["n"], "url": it["url"], "title": it.get("title") or "",
                                      "status": "done" if tx else "pending", "method": "", "msg": "",
                                      "text": tx[1] if tx else ""})
            if not items:
                items = [{"n": n, "url": u, "title": v[0], "status": "done", "method": "", "msg": "", "text": v[1]}
                         for n, (u, v) in enumerate(texts.items(), 1)]
            if not items:
                continue
            job = {"id": x["id"], "platform": x.get("platform") or "youtube", "source_name": x.get("title") or "",
                   "source": x.get("url") or "", "url": x.get("url") or "", "created": x.get("created") or time.time(),
                   "items": items, "error": x.get("error") or ""}
            ST.save_job(job, "scripts", "running" if x["status"] == "running" else
                        ("done" if x["status"] == "done" else "error"), {})
            ST.save_items(job)
            got += 1
            print(f"Mise à jour : copie « {job['source_name'][:50]} » reprise de l'ancien serveur "
                  f"({sum(1 for i in items if i['status'] == 'done')}/{len(items)} scripts)", flush=True)
        except Exception as e:
            print(f"Mise à jour : reprise de {x.get('id')} impossible ({str(e)[:100]})", flush=True)
    if got:
        ST.flush()


MODULE_READY = threading.Event()


def _boot():
    """Au démarrage : Cloudflare, puis base de l'historique, puis reprise des copies interrompues."""
    MODULE_READY.wait(120)  # tout le code de Kopi doit être chargé avant de reprendre quoi que ce soit
    _cf_check()
    ST.connect(log=lambda m: print(m, flush=True))
    try:
        migrate_from_old()
    except Exception as e:
        print(f"Mise à jour : reprise impossible ({str(e)[:150]})", flush=True)
    try:
        resume_unfinished()
    except Exception as e:
        print(f"Historique : reprise impossible ({str(e)[:150]})", flush=True)


WARP = {"proxy": "", "http": "http://127.0.0.1:40001", "status": "off", "ready": threading.Event()}


def start_warp():
    """Tunnel Cloudflare WARP gratuit (wgcf + wireproxy) → proxy SOCKS local réservé à YouTube.
    Si quoi que ce soit échoue, Kopi continue en direct, comme avant."""
    try:
        if not (shutil.which("wgcf") and shutil.which("wireproxy")):
            WARP["status"] = "absent"
            return
        d = os.path.join(tempfile.gettempdir(), "warp")
        os.makedirs(d, exist_ok=True)
        acc = os.path.join(d, "wgcf-account.toml")
        saved = os.environ.get("WARP_ACCOUNT", "").strip()
        if saved and not os.path.exists(acc):  # compte WARP gardé dans Render : plus besoin de s'inscrire à chaque démarrage
            try:
                import base64 as _b
                with open(acc, "wb") as f:
                    f.write(_b.b64decode(saved))
            except Exception:
                pass
        prof_saved = os.environ.get("WARP_PROFILE", "").strip()
        if prof_saved and saved:   # profil déjà connu : démarrage du tunnel en quelques secondes, sans appel à Cloudflare
            try:
                import base64 as _b
                with open(os.path.join(d, "wgcf-profile.conf"), "wb") as f:
                    f.write(_b.b64decode(prof_saved))
            except Exception:
                pass
        for attempt in range(3):
            if os.path.exists(os.path.join(d, "wgcf-profile.conf")):
                break
            reg = None
            if not os.path.exists(os.path.join(d, "wgcf-account.toml")):
                reg = subprocess.run(["wgcf", "register", "--accept-tos"], cwd=d, capture_output=True, text=True,
                                     timeout=90)
            r = subprocess.run(["wgcf", "generate"], cwd=d, capture_output=True, text=True, timeout=90)
            if os.path.exists(os.path.join(d, "wgcf-profile.conf")):
                if saved and not prof_saved:
                    import base64 as _b
                    with open(os.path.join(d, "wgcf-profile.conf"), "rb") as f:
                        print("WARP : profil à garder dans Render (variable WARP_PROFILE) : "
                              + _b.b64encode(f.read()).decode(), flush=True)
                if reg is not None and not saved:
                    import base64 as _b
                    with open(acc, "rb") as f:
                        print("WARP : nouveau compte créé. À garder dans Render (variable WARP_ACCOUNT) : "
                              + _b.b64encode(f.read()).decode(), flush=True)
                break
            why = ((reg.stderr or reg.stdout or "") if reg else (r.stderr or "")).strip().replace("\n", " | ")
            print(f"WARP : inscription impossible (essai {attempt + 1}) {why[-220:]}", flush=True)
            for f in glob.glob(os.path.join(d, "wgcf-*")):
                os.remove(f)
            time.sleep(10)
        else:
            WARP["status"] = "erreur"
            return
        conf = os.path.join(d, "wireproxy.conf")
        with open(conf, "w") as f:
            f.write(f"WGConfig = {os.path.join(d, 'wgcf-profile.conf')}\n\n[Socks5]\nBindAddress = 127.0.0.1:40000\n"
                    "\n[http]\nBindAddress = 127.0.0.1:40001\n")
        WARP["conf"] = conf
        WARP["proc"] = subprocess.Popen(["wireproxy", "-c", conf], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        px = "socks5://127.0.0.1:40000"
        for k in range(20):
            time.sleep(3)
            if k and k % 5 == 0:  # wireproxy reste parfois bloqué au premier lancement : on le relance
                try:
                    WARP["proc"].kill()
                except Exception:
                    pass
                WARP["proc"] = subprocess.Popen(["wireproxy", "-c", conf], stdout=subprocess.DEVNULL,
                                                stderr=subprocess.DEVNULL)
            try:
                t = requests.get("https://www.cloudflare.com/cdn-cgi/trace", timeout=15,
                                 proxies={"https": "socks5h://127.0.0.1:40000"}).text
                if "warp=on" in t or "warp=plus" in t:
                    WARP.update(proxy=px, status="on", tested=True)
                    print("WARP : tunnel actif ✓ (YouTube passe par Cloudflare)", flush=True)
                    return
            except Exception:
                pass
        WARP["status"] = "erreur"
        print("WARP : le tunnel ne répond pas → YouTube en direct", flush=True)
    except Exception as e:
        WARP["status"] = "erreur"
        print(f"WARP : impossible ({str(e)[:150]})", flush=True)
    finally:
        WARP["ready"].set()


def warp_alive():
    try:
        t = requests.get("https://www.cloudflare.com/cdn-cgi/trace", timeout=12,
                         proxies={"https": "socks5h://127.0.0.1:40000"}).text
        return "warp=" in t
    except Exception:
        return False


def warp_watchdog():
    """Toutes les 4 min : si le tunnel YouTube ne répond plus, on le relance (sinon YouTube direct)."""
    WARP["ready"].wait(300)
    while True:
        time.sleep(60)
        if not WARP.get("conf"):
            # l'inscription Cloudflare a échoué au démarrage (refus passager) : on réessaie toutes les 4 min
            if WARP.get("status") in ("erreur", "off") and not WARP.get("retrying") \
                    and time.time() - WARP.get("last_try", 0) > 1200:   # Cloudflare limite les inscriptions
                WARP["last_try"] = time.time()
                WARP["retrying"] = True
                try:
                    print("WARP : nouvel essai d'inscription…", flush=True)
                    start_warp()
                finally:
                    WARP["retrying"] = False
            continue
        if warp_alive():
            if not WARP["proxy"]:
                WARP.update(proxy="socks5://127.0.0.1:40000", status="on")
                print("WARP : tunnel actif ✓ (a fini par répondre)", flush=True)
                if not WARP.get("tested"):
                    WARP["tested"] = True
                    threading.Thread(target=yt_selftest, daemon=True).start()
            continue
        print("WARP : le tunnel ne répond plus → relance", flush=True)
        WARP["proxy"] = ""
        try:
            if WARP.get("proc"):
                WARP["proc"].kill()
            WARP["proc"] = subprocess.Popen(["wireproxy", "-c", WARP["conf"]], stdout=subprocess.DEVNULL,
                                            stderr=subprocess.DEVNULL)
            for _ in range(8):
                time.sleep(3)
                if warp_alive():
                    WARP.update(proxy="socks5://127.0.0.1:40000", status="on")
                    print("WARP : tunnel relancé ✓", flush=True)
                    break
        except Exception as e:
            print(f"WARP : relance impossible ({str(e)[:100]})", flush=True)


def cut_selftest():
    """Test de l'Extrait rapide sur une vidéo très courte (journaux uniquement)."""
    j = {"id": "test", "url": "https://www.youtube.com/watch?v=jNQXAC9IVRw", "start": 3.0, "end": 9.0,
         "qual": "720", "pct": 0}
    t0 = time.time()
    try:
        run_cut(j)
        print(f"Test Extrait : {j['phase']} en {round(time.time() - t0)} s · {j.get('res')} {j.get('size_mb')} Mo "
              f"{j.get('error') or ''}", flush=True)
    finally:
        if j.get("dir"):
            shutil.rmtree(j["dir"], ignore_errors=True)


def yt_selftest():
    """Diagnostic au démarrage : YouTube donne-t-il encore le son et les sous-titres à ce serveur ?"""
    WARP["ready"].wait(180)
    time.sleep(3)
    if not os.environ.get("NO_CUT_TEST"):
        try:
            cut_selftest()
        except Exception as e:
            print(f"Test Extrait : échec {str(e)[:150]}", flush=True)
    try:
        t, _ = yt_transcript("https://www.youtube.com/watch?v=jNQXAC9IVRw")
        print(f"Test sous-titres directs YouTube : {len(t)} caractères « {t[:60]} »", flush=True)
    except Exception as e:
        print(f"Test sous-titres directs YouTube : échec {str(e)[:150]}", flush=True)
    import shutil as _sh

    class L:
        msgs = []

        def debug(self, m):
            if any(w in m.lower() for w in ("challenge", "deno", "ejs", "po token", "jsc", "runtime")):
                self.msgs.append(m)

        def info(self, m):
            pass

        def warning(self, m):
            self.msgs.append(m)

        def error(self, m):
            self.msgs.append(m)
    variants = [(True, None)] if COOKIES.get("YT_COOKIES") else [(False, None)]  # un seul essai : YouTube limite
    for cookies, clients in variants:
        lg = L()
        o = {"quiet": True, "skip_download": True, "ignore_no_formats_error": True, "logger": lg, "verbose": True}
        if WARP["proxy"]:
            o["proxy"] = WARP["proxy"]
        if cookies:
            o["cookiefile"] = private_cookies(COOKIES["YT_COOKIES"])
        if clients:
            o["extractor_args"] = {"youtube": {"player_client": clients}}
        print(f"Test YouTube variante : {'cookies' if cookies else 'sans cookies'} {clients or 'défaut'} "
              f"{'tunnel' if WARP['proxy'] else 'direct'}", flush=True)
        try:
            with YT_SEM, _YDL(o) as y:
                info = y.extract_info("https://www.youtube.com/watch?v=jNQXAC9IVRw", download=False)
            fm = info.get("formats") or []
            aud = [f for f in fm if f.get("acodec") not in (None, "none")]
            print(f"Test YouTube ({'avec' if cookies else 'sans'} cookies) : {len(fm)} formats, {len(aud)} audio, "
                  f"sous-titres auto {len(info.get('automatic_captions') or {})} | deno={_sh.which('deno')} | "
                  f"yt-dlp {yt_dlp.version.__version__}", flush=True)
        except Exception as e:
            print(f"Test YouTube ({'avec' if cookies else 'sans'} cookies) : échec {str(e)[:200]}", flush=True)
        for m in [x for x in lg.msgs if "ERROR" in x or "error" in x.lower() or "Sign in" in x][:3]:
            print("   yt-dlp » " + re.sub(r"\s+", " ", m)[:260], flush=True)


threading.Thread(target=_boot, daemon=True).start()
threading.Thread(target=start_warp, daemon=True).start()
threading.Thread(target=warp_watchdog, daemon=True).start()
threading.Thread(target=yt_selftest, daemon=True).start()
print("Clé Groq :", "trouvée" if GROQ_KEY else "ABSENTE", "| variables :",
      sorted(k for k in os.environ if not k.upper().startswith(("RENDER", "PYTHON", "PATH", "HOME", "LANG", "GPG", "HOSTNAME", "KUBERNETES"))), flush=True)
GROQ_MODEL = os.environ.get("GROQ_MODEL", "whisper-large-v3-turbo")
APP_PASSWORD = os.environ.get("APP_PASSWORD", "").strip()
WORKERS = int(os.environ.get("WORKERS", "1"))  # serveur gratuit : 512 Mo, une vidéo à la fois
BASE = os.path.join(tempfile.gettempdir(), "script-copier")
os.makedirs(BASE, exist_ok=True)

COOKIES = {}
# état des cookies YouTube : absent / ok / expired (+ d'où ils viennent)
YT = {"status": "absent", "source": "", "updated": None}


def valid_yt_cookies(text):
    lines = [l for l in text.splitlines() if l.strip() and not l.startswith("#")]
    return any("youtube.com" in l and len(l.split("\t")) >= 7 for l in lines)


def install_yt_cookies(text, source):
    p = os.path.join(BASE, "yt_cookies.txt")  # copie modifiable (yt-dlp la met à jour)
    with open(p, "w") as f:
        f.write(text if text.startswith("# Netscape") else "# Netscape HTTP Cookie File\n" + text)
    COOKIES["YT_COOKIES"] = p
    YT.update(status="ok", source=source, updated=time.time())


FB = {"status": "absent", "updated": None}


def valid_fb_cookies(text):
    lines = [l for l in text.splitlines() if l.strip() and not l.startswith("#")]
    return any("facebook.com" in l and len(l.split("\t")) >= 7 and l.split("\t")[5] in ("c_user", "xs") for l in lines)


def install_fb_cookies(text):
    p = os.path.join(BASE, "fb_cookies.txt")
    with open(p, "w") as f:
        f.write(text if text.startswith("# Netscape") else "# Netscape HTTP Cookie File\n" + text)
    COOKIES["FB_COOKIES"] = p
    FB.update(status="ok", updated=time.time())


IG = {"status": "absent", "updated": None}


def valid_ig_cookies(text):
    lines = [l for l in text.splitlines() if l.strip() and not l.startswith("#")]
    return any("instagram.com" in l and len(l.split("\t")) >= 7 and l.split("\t")[5] == "sessionid" for l in lines)


def install_ig_cookies(text):
    p = os.path.join(BASE, "ig_cookies.txt")
    with open(p, "w") as f:
        f.write(text if text.startswith("# Netscape") else "# Netscape HTTP Cookie File\n" + text)
    COOKIES["IG_COOKIES"] = p
    IG.update(status="ok", updated=time.time())


def fb_http():
    """Session HTTP vers Facebook, connectée si des cookies Facebook ont été déposés."""
    sess = requests.Session()
    p = COOKIES.get("FB_COOKIES")
    if p and os.path.exists(p):
        import http.cookiejar
        jar = http.cookiejar.MozillaCookieJar(p)
        try:
            jar.load(ignore_discard=True, ignore_expires=True)
            sess.cookies = jar
        except Exception as e:
            print("Cookies Facebook illisibles :", str(e)[:100], flush=True)
    return sess


def load_cookies():
    # 1) fichier secret Render (permanent) 2) variable d'environnement
    for p in sorted(glob.glob("/etc/secrets/*")):
        try:
            t = open(p, encoding="utf-8", errors="ignore").read()
        except OSError:
            continue
        if valid_fb_cookies(t):
            install_fb_cookies(t)
        if valid_ig_cookies(t):
            install_ig_cookies(t)
        if valid_yt_cookies(t) and YT["status"] != "ok":
            install_yt_cookies(t, "render")
    for k, v in os.environ.items():
        if "COOKIE" in k.upper() and valid_fb_cookies(v) and FB["status"] != "ok":
            install_fb_cookies(v)
        if "COOKIE" in k.upper() and valid_ig_cookies(v) and IG["status"] != "ok":
            install_ig_cookies(v)
        if "COOKIE" in k.upper() and "TT" not in k.upper() and valid_yt_cookies(v) and YT["status"] != "ok":
            install_yt_cookies(v, "render")


load_cookies()
if os.environ.get("TT_COOKIES"):
    _p = os.path.join(BASE, "tt_cookies.txt")
    with open(_p, "w") as f:
        f.write(os.environ["TT_COOKIES"])
    COOKIES["TT_COOKIES"] = _p
print("Cookies YouTube :", YT["status"], "| Facebook :", FB["status"], flush=True)

JOBS = {}
LOCK = threading.Lock()


# ---------------------------------------------------------------- helpers
_YDL = yt_dlp.YoutubeDL
YT_RETRY_RX = re.compile(r"requested format is not available|no video formats|po token|sign in to confirm|"
                         r"not a bot|http error 403|unable to download video data|precondition|socks|proxy|timed out", re.I)


YT_SEM = threading.BoundedSemaphore(1)   # 512 Mo : une seule lecture YouTube à la fois (le moteur JS est gourmand)


class KopiYDL(_YDL):
    """YouTube change souvent ce qu'il accepte : si un téléchargement échoue, on réessaie automatiquement
    avec d'autres « lecteurs » YouTube (TV, mobile, intégré…), avec puis sans les cookies."""

    def extract_info(self, url, download=True, *a, **k):
        if re.search(r"youtu\.?be", str(url)) and not self.params.get("extract_flat") and not self.params.get("_kopi_retry"):
            with YT_SEM:
                return self._kopi_extract(url, download, *a, **k)
        return self._kopi_extract(url, download, *a, **k)

    def _kopi_extract(self, url, download=True, *a, **k):
        try:
            return super().extract_info(url, download, *a, **k)
        except Exception as e:
            if self.params.get("_kopi_retry") or not re.search(r"youtu\.?be", str(url)) \
                    or not YT_RETRY_RX.search(str(e)):
                raise
            first = e
        base = {k2: v for k2, v in self.params.items() if k2 not in ("extractor_args",)}
        base["_kopi_retry"] = True
        if WARP["proxy"] and not base.get("proxy"):
            base["proxy"] = WARP["proxy"]  # lien YouTube passé hors de ydl_opts : on prend aussi le tunnel
        tries = [({"player_client": ["default", "web_safari", "mweb"]}, True),
                 ({"player_client": ["tv", "tv_simply", "web_embedded"]}, True),
                 ({"player_client": ["android_vr", "tv_simply", "web_embedded"]}, False),
                 ({"player_client": ["default"]}, False)]
        for n, (ea, keep_cookies) in enumerate(tries, 1):
            o = dict(base, extractor_args={"youtube": {k2: v for k2, v in ea.items()}})
            if not keep_cookies:
                o.pop("cookiefile", None)
            if not download:
                o["ignore_no_formats_error"] = True
            try:
                with _YDL(o) as y:
                    r = _YDL.extract_info(y, url, download, *a, **k)
                print(f"YouTube : réussi avec le lecteur de secours {n} ({'+'.join(ea['player_client'])})", flush=True)
                return r
            except Exception as e2:
                if not YT_RETRY_RX.search(str(e2)):
                    raise
        raise first


yt_dlp.YoutubeDL = KopiYDL


def private_cookies(path):
    """Copie des cookies pour chaque lecture : yt-dlp réécrit le fichier en fin de lecture, et deux lectures en même
    temps l'abîmaient (« does not look like a Netscape format cookies file »), ce qui bloquait tout ensuite."""
    d = os.path.join(tempfile.gettempdir(), "kopi_ck")
    os.makedirs(d, exist_ok=True)
    try:
        now = time.time()
        for f in os.listdir(d):   # ménage des vieilles copies
            fp = os.path.join(d, f)
            if now - os.path.getmtime(fp) > 3 * 3600:
                os.remove(fp)
    except OSError:
        pass
    dst = os.path.join(d, f"{os.path.basename(path)}.{uuid.uuid4().hex[:8]}")
    shutil.copyfile(path, dst)
    return dst


def ydl_opts(platform, **extra):
    o = {"quiet": True, "no_warnings": True, "noprogress": True,
         "socket_timeout": 30, "retries": 3}
    if extra.get("skip_download") and "format" not in extra:
        # on veut juste les infos (titre, sous-titres) : pas d'erreur si YouTube ne donne aucun format vidéo
        o["ignore_no_formats_error"] = True
    ck = COOKIES.get({"youtube": "YT_COOKIES", "tiktok": "TT_COOKIES", "facebook": "FB_COOKIES",
                      "instagram": "IG_COOKIES"}.get(platform, ""))
    if ck and os.path.exists(ck):
        o["cookiefile"] = private_cookies(ck)
    if platform == "youtube":
        if not WARP["ready"].is_set():  # le serveur vient de démarrer : on attend le tunnel (YouTube bloque le direct)
            WARP["ready"].wait(120)
        if not WARP["proxy"] and WARP.get("conf"):
            for _ in range(12):   # tunnel en cours de relance : on lui laisse une minute
                if WARP["proxy"] or warp_alive():
                    WARP.update(proxy="socks5://127.0.0.1:40000", status="on")
                    break
                time.sleep(5)
        if WARP["proxy"]:
            o["proxy"] = WARP["proxy"]
    o.update(extra)
    return o


def normalize_source(platform, raw, yt_tab):
    raw = raw.strip()
    if platform == "facebook":
        if raw.startswith("http"):
            return re.sub(r"^https?://(?:m|mbasic|web|fr-fr|fr)\.facebook\.com", "https://www.facebook.com", raw)
        if "facebook.com" in raw or "fb.com" in raw:
            return "https://" + raw.lstrip("/")
        return "https://www.facebook.com/" + raw.lstrip("@").strip().replace(" ", "")
    if platform == "tiktok":
        if raw.startswith("http"):
            return raw
        return "https://www.tiktok.com/@" + raw.lstrip("@").strip()
    if platform == "instagram":
        if raw.startswith("http"):
            return re.sub(r"^https?://(?:m\.)?instagram\.com", "https://www.instagram.com", raw.split("?")[0])
        return "https://www.instagram.com/" + raw.lstrip("@").strip().strip("/") + "/"
    # youtube
    tab = "shorts" if yt_tab == "shorts" else "videos"
    if not raw.startswith("http"):
        return f"https://www.youtube.com/@{raw.lstrip('@').strip()}/{tab}"
    m = re.match(r"^(https?://(?:www\.|m\.)?youtube\.com/(?:@[^/?#]+|channel/[^/?#]+|c/[^/?#]+|user/[^/?#]+))/?(?:featured)?/?$", raw)
    if m:
        return f"{m.group(1)}/{tab}"
    return raw


def flatten(info):
    out = []
    for e in info.get("entries") or []:
        if not e:
            continue
        if e.get("entries"):
            out += flatten(e)
        else:
            out.append(e)
    return out


def entry_url(e, platform):
    u = e.get("webpage_url") or e.get("url") or ""
    if u.startswith("http"):
        return u
    vid = e.get("id") or u
    if platform == "youtube":
        return "https://www.youtube.com/watch?v=" + vid
    return u


def list_videos(platform, url, limit, sort):
    if platform == "instagram":
        user = SOCIAL.ig_username(url)
        if user:  # un compte entier
            return SOCIAL.ig_profile_videos(user, limit, sort, COOKIES.get("IG_COOKIES"),
                                            log=lambda m: print(m, flush=True))
        if not re.search(r"instagram\.com/(?:[^/]+/)?(?:p|reels?|tv|stories)/", url):
            raise RuntimeError("Colle le lien d'un compte Instagram (instagram.com/nom) ou d'un reel.")
    opts = ydl_opts(platform, extract_flat="in_playlist", skip_download=True, ignoreerrors=True)
    if sort == "recent" and limit:
        opts["playlistend"] = limit
    with yt_dlp.YoutubeDL(opts) as y:
        info = y.extract_info(url, download=False)
    if not info:  # relancer sans ignoreerrors pour obtenir la vraie raison
        opts.pop("ignoreerrors")
        try:
            with yt_dlp.YoutubeDL(opts) as y:
                info = y.extract_info(url, download=False)
        except Exception as e:
            raise RuntimeError(f"Compte ou lien introuvable ({e})")
    if not info:
        raise RuntimeError("Compte ou lien introuvable.")
    entries = flatten(info) if info.get("entries") is not None else [info]
    source_name = info.get("uploader") or info.get("channel") or info.get("title") or url
    vids = [{"url": entry_url(e, platform), "title": e.get("title") or e.get("description") or "",
             "views": e.get("view_count") or 0, "duration": e.get("duration")} for e in entries]
    vids = [v for v in vids if v["url"]]
    if sort == "popular":
        vids.sort(key=lambda v: v["views"] or 0, reverse=True)
    if limit:
        vids = vids[:limit]
    return source_name, vids


def clean_caption_text(raw, ext):
    if ext == "json3":
        try:
            data = json.loads(raw)
            parts = []
            for ev in data.get("events", []):
                t = "".join(s.get("utf8", "") for s in ev.get("segs") or [])
                if t.strip():
                    parts.append(t.strip())
            return re.sub(r"\s+", " ", " ".join(parts)).strip()
        except Exception:
            pass
    lines, recent = [], []
    for line in raw.splitlines():
        s = line.strip()
        if not s or "-->" in s or s.isdigit() or s.startswith(("WEBVTT", "Kind:", "Language:", "NOTE", "STYLE")):
            continue
        s = re.sub(r"<[^>]+>", "", s)
        s = re.sub(r"\{[^}]*\}", "", s).strip()
        if not s or s in recent:
            continue
        lines.append(s)
        recent = (recent + [s])[-3:]
    return re.sub(r"\s+", " ", " ".join(lines)).strip()


def pick_caption(info, lang):
    """Choisit la meilleure piste de sous-titres. Retourne (url, ext) ou None."""
    def best_fmt(tracks):
        by = {t.get("ext"): t for t in tracks if t.get("url")}
        for ext in ("json3", "vtt", "srt", "srv3", "ttml"):
            if ext in by:
                return by[ext]["url"], ext
        if tracks and tracks[0].get("url"):
            return tracks[0]["url"], tracks[0].get("ext", "vtt")
        return None

    subs = info.get("subtitles") or {}
    auto = info.get("automatic_captions") or {}
    subs = {k: v for k, v in subs.items() if k != "live_chat"}
    orig_lang = (info.get("language") or "").split("-")[0]
    if not orig_lang:  # la piste auto « -orig » dit la vraie langue parlée dans la vidéo
        o = next((k for k in auto if k.endswith("-orig")), "")
        orig_lang = o[:-5].split("-")[0] if o else ""
    want = lang or orig_lang
    order = []
    if want:
        # seulement les sous-titres dans la langue parlée : jamais une traduction ajoutée par le créateur
        order += [k for k in subs if k.split("-")[0] == want]
    else:
        order += list(subs.keys())
    for k in order:
        r = best_fmt(subs[k])
        if r:
            return r
    # sous-titres auto : uniquement la langue d'origine (pas les traductions auto)
    keys = [k for k in auto if k.endswith("-orig")]
    if lang:
        keys += [k for k in auto if k.split("-")[0] == lang and not ("-" in k and not k.endswith("-orig"))]
    if orig_lang:
        keys += [k for k in auto if k == orig_lang]
    for k in keys:
        r = best_fmt(auto[k])
        if r:
            return r
    return None


GROQ_STT = {"blocked": {}}   # modèle Whisper -> heure jusqu'à laquelle Groq le refuse (quota gratuit)


def gemini_transcribe(path, lang):
    """Transcription de secours par Gemini quand les deux Whisper de Groq sont au maximum."""
    if not GEMINI_KEY or os.path.getsize(path) > 18 * 1024 * 1024:
        return None
    import base64 as _b64
    with open(path, "rb") as f:
        data = _b64.b64encode(f.read()).decode()
    prompt = ("Transcris mot pour mot tout ce qui est dit dans cet audio, dans la langue parlée"
              + (f" ({lang})" if lang else "") + ". Ne traduis pas, ne résume pas, n'ajoute aucun commentaire : "
              "seulement le texte prononcé, avec la ponctuation.")
    for model in GEMINI_TEXT_MODELS:
        try:
            r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                              params={"key": GEMINI_KEY}, timeout=300,
                              json={"contents": [{"parts": [{"text": prompt},
                                                            {"inline_data": {"mime_type": "audio/mp3", "data": data}}]}],
                                    "generationConfig": {"temperature": 0, "maxOutputTokens": 30000}})
            if r.status_code != 200:
                print(f"   Gemini transcription : {model} refusé ({r.status_code})", flush=True)
                continue
            parts = ((r.json().get("candidates") or [{}])[0].get("content") or {}).get("parts") or []
            text = " ".join(p.get("text", "") for p in parts).strip()
            if text:
                print(f"   transcription faite par Gemini ({model})", flush=True)
                return text
        except Exception as e:
            print(f"   Gemini transcription : {str(e)[:100]}", flush=True)
    return None


def _groq_stt_once(path, lang, model):
    data = {"model": model, "response_format": "text", "temperature": "0"}
    if lang:
        data["language"] = lang
    with open(path, "rb") as f:
        r = requests.post("https://api.groq.com/openai/v1/audio/transcriptions",
                          headers={"Authorization": f"Bearer {GROQ_KEY}"},
                          data=data, files={"file": (os.path.basename(path), f)}, timeout=300)
    return r


def groq_transcribe(path, lang):
    models = [GROQ_MODEL] + [m for m in ("whisper-large-v3-turbo", "whisper-large-v3") if m != GROQ_MODEL]
    for attempt in range(30):
        waits = []
        for model in models:  # chaque modèle Whisper a son propre quota : on passe à l'autre au lieu d'attendre
            until = GROQ_STT["blocked"].get(model, 0)
            if time.time() < until:
                waits.append(until - time.time())
                continue
            r = _groq_stt_once(path, lang, model)
            if r.status_code == 200:
                return r.text.strip()
            if r.status_code in (429, 500, 502, 503):
                try:
                    w = float(r.headers.get("retry-after"))
                except (TypeError, ValueError):
                    w = 30
                w = min(max(w, 5), 1800)
                GROQ_STT["blocked"][model] = time.time() + w
                print(f"   Groq {model} : limite atteinte, libre dans {int(w)} s", flush=True)
                waits.append(w)
                continue
            if r.status_code == 401:
                raise RuntimeError("Clé Groq invalide.")
            if r.status_code == 404 and model != GROQ_MODEL:
                models.remove(model)
                continue
            raise RuntimeError(f"Groq a répondu {r.status_code} : {r.text[:150]}")
        text = gemini_transcribe(path, lang)
        if text:
            return text
        w = min(waits or [30])
        print(f"   transcription : tous les quotas gratuits sont pris, attente {int(min(w, 120))} s", flush=True)
        time.sleep(min(max(w, 3), 120))
    raise RuntimeError("Limite Groq atteinte, réessaie plus tard.")


def free_memory():
    """Rend la mémoire au système entre deux vidéos (serveur gratuit : 512 Mo)."""
    import gc
    gc.collect()
    try:
        import ctypes
        ctypes.CDLL("libc.so.6").malloc_trim(0)
    except Exception:
        pass


def transcribe_audio(platform, url, lang, tmp, info=None):
    media = []
    if info and info.get("formats") and platform != "youtube":
        # on réutilise la lecture déjà faite : pas de 2e passage par le moteur JS de YouTube (gros consommateur de mémoire)
        try:
            opts = ydl_opts(platform, format="worstaudio[abr>=40]/worstaudio/bestaudio/worst[ext=mp4]/worst",
                            outtmpl=os.path.join(tmp, "media.%(ext)s"))
            with _YDL(opts) as y:
                y.process_ie_result(dict(info), download=True)
            media = [p for p in glob.glob(os.path.join(tmp, "media.*")) if not p.endswith(".part")]
        except Exception as e:
            print(f"   audio direct impossible ({str(e)[:120]}) → nouvelle lecture", flush=True)
            for p in glob.glob(os.path.join(tmp, "media.*")):
                os.remove(p)
            media = []
    if not media:
        opts = ydl_opts(platform, format="worstaudio[abr>=40]/bestaudio/worst[ext=mp4]/worst/best",
                        outtmpl=os.path.join(tmp, "media.%(ext)s"))
        with yt_dlp.YoutubeDL(opts) as y:
            y.extract_info(url, download=True)
        media = [p for p in glob.glob(os.path.join(tmp, "media.*")) if not p.endswith(".part")]
    if not media:
        raise RuntimeError("Téléchargement de l'audio impossible.")
    # audio mono 16 kHz très léger, découpé en morceaux de 20 min
    # son accéléré ×1,4 : la parole reste très claire pour l'IA et le quota gratuit dure 40 % plus longtemps
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", media[0], "-vn", "-af", "atempo=1.4",
                    "-ac", "1", "-ar", "16000",
                    "-b:a", "32k", "-f", "segment", "-segment_time", "1200",
                    os.path.join(tmp, "part_%03d.mp3")], check=True)
    parts = sorted(glob.glob(os.path.join(tmp, "part_*.mp3")))
    if not parts:
        raise RuntimeError("Cette vidéo n'a pas de son.")
    return " ".join(t for t in (groq_transcribe(p, lang) for p in parts) if t).strip()


def yt_transcript(url, lang=""):
    """Sous-titres YouTube lus directement (sans le moteur JS ni téléchargement du son) : rapide et léger.
    Renvoie (texte, méthode) ou ("", "")."""
    m = re.search(r"(?:v=|shorts/|live/|embed/|youtu\.be/)([A-Za-z0-9_-]{11})", url or "")
    if not m:
        return "", ""
    try:
        from youtube_transcript_api import YouTubeTranscriptApi
    except Exception:
        return "", ""
    vid = m.group(1)
    if time.time() < YTT_OFF["until"]:
        return "", ""
    proxies = ([WARP["proxy"].replace("socks5://", "socks5h://")] if WARP.get("proxy") else []) + [None]
    for proxy in proxies:
        try:
            sess = requests.Session()
            sess.headers.update({"User-Agent": SOCIAL.UA, "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.6"})
            if COOKIES.get("YT_COOKIES") and os.path.exists(COOKIES["YT_COOKIES"]):
                import http.cookiejar
                cj = http.cookiejar.MozillaCookieJar(COOKIES["YT_COOKIES"])
                try:
                    cj.load(ignore_discard=True, ignore_expires=True)
                    sess.cookies = cj
                except Exception:
                    pass
            if proxy:
                sess.proxies = {"http": proxy, "https": proxy}
            tl = list(YouTubeTranscriptApi(http_client=sess).list(vid))
            if not tl:
                return "", ""
            gen = [t for t in tl if t.is_generated]
            man = [t for t in tl if not t.is_generated]
            spoken = gen[0].language_code.split("-")[0] if gen else ""
            want = lang or spoken
            pick = None
            if want:  # jamais une traduction : la langue parlée (ou celle demandée)
                pick = next((t for t in man if t.language_code.split("-")[0] == want), None) or \
                       next((t for t in gen if t.language_code.split("-")[0] == want), None)
            if not pick:
                pick = (gen or man)[0] if not lang else None
            if not pick:
                return "", ""
            text = " ".join(x.text.replace("\n", " ") for x in pick.fetch())
            text = re.sub(r"\[(?:Musique|Music|Applaudissements|Applause|Rires|Laughter)\]", " ", text, flags=re.I)
            text = re.sub(r"\s+", " ", text).strip()
            if len(text) >= 20:
                return text, "sous-titres"
            return "", ""
        except Exception as e:
            print(f"   sous-titres directs {vid}{' (tunnel)' if proxy else ''} : {type(e).__name__} {str(e)[:90]}",
                  flush=True)
            if type(e).__name__ not in ("IpBlocked", "RequestBlocked"):
                return "", ""   # vidéo sans sous-titres : inutile d'essayer une autre route
            if proxy is None:
                YTT_OFF["until"] = time.time() + 900   # YouTube bloque : on passe par le son pendant 15 min
    return "", ""


YTT_OFF = {"until": 0}


def is_bot_block(msg):
    m = msg.lower()
    return "sign in to confirm" in m or "not a bot" in m or "cookies" in m and "youtube" in m


def bot_message():
    if YT["status"] == "absent":
        return "YouTube bloque le serveur : ajoute tes cookies YouTube (bouton en haut)."
    YT["status"] = "expired"
    return "Tes cookies YouTube ont expiré : refais l'export et recolle-les."


def vkey(url):
    """Identité d'une vidéo, quelle que soit la forme du lien."""
    u = url or ""
    m = re.search(r"(?:v=|shorts/|live/|embed/|youtu\.be/)([A-Za-z0-9_-]{11})", u)
    if m:
        return "yt:" + m.group(1)
    m = re.search(r"tiktok\.com/.*?/(?:video|photo)/(\d+)", u)
    if m:
        return "tt:" + m.group(1)
    m = re.search(r"instagram\.com/(?:p|reel|reels|tv)/([\w-]+)", u)
    if m:
        return "ig:" + m.group(1)
    return u.split("?")[0].rstrip("/")


def mark_seq(job, item):
    with LOCK:
        job["seq"] = job.get("seq", 0) + 1
        item["seq"] = job["seq"]


def apply_known(job, known, how="déjà fait"):
    """Marque comme faites les vidéos dont on a déjà le script (copie précédente, sauvegarde du téléphone/PC)."""
    n = 0
    for it in job["items"]:
        if it["status"] in ("done", "working"):
            continue
        k = known.get(vkey(it["url"]))
        if k and len(k[1]) >= 20:
            it["title"] = it["title"] or k[0]
            it["text"], it["status"], it["msg"], it["method"] = k[1], "done", "", how
            mark_seq(job, it)
            n += 1
    return n


def process_item(job, item):
    if item["status"] == "done":   # déjà récupéré depuis la sauvegarde entre-temps
        return
    P = item.get("platform") or ("tiktok" if "tiktok.com" in item["url"] else job["platform"])  # recherche mixte
    if job.get("blocked", 0) >= 3:  # YouTube bloque déjà : inutile d'insister
        item["status"], item["msg"] = "error", job["block_msg"]
        return
    item["status"] = "working"
    crash = item.get("crash", 0)
    if job.get("persist"):  # si le serveur tombe sur cette vidéo, la reprise le saura
        ST.save_item(job, item | {"msg": f"crash:{crash}"})
    tmp = tempfile.mkdtemp(dir=BASE)
    info = None
    try:
        if P == "youtube":
            text, how = yt_transcript(item["url"], job["lang"])
            if text:
                item["text"], item["status"], item["msg"], item["method"] = text, "done", "", how
                mark_seq(job, item)
                return
        with yt_dlp.YoutubeDL(ydl_opts(P, skip_download=True)) as y:
            info = y.extract_info(item["url"], download=False)
            item["title"] = info.get("title") or info.get("description") or item["title"]
            text = ""
            cap = pick_caption(info, job["lang"])
            if cap:
                try:
                    raw = y.urlopen(cap[0]).read().decode("utf-8", "ignore")
                    text = clean_caption_text(raw, cap[1])
                    item["method"] = "sous-titres"
                except Exception:
                    text = ""
        if len(text) < 20:
            if not GROQ_KEY:
                raise RuntimeError("Pas de sous-titres et aucune clé Groq configurée.")
            item["msg"] = "Transcription IA…"
            text = transcribe_audio(P, item["url"], job["lang"], tmp, info)
            item["method"] = "IA"
        if not text:
            item["status"], item["msg"] = "empty", "Aucune parole détectée"
        else:
            item["text"], item["status"], item["msg"] = text, "done", ""
            mark_seq(job, item)
        if P == "youtube" and YT["status"] != "absent":
            YT["status"] = "ok"
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        if P == "youtube" and is_bot_block(msg):
            msg = bot_message()
            job["blocked"] = job.get("blocked", 0) + 1
            job["block_msg"] = msg
        elif P == "instagram" and re.search(r"login|log in|rate.?limit|not available|cookies|401|403",
                                                          msg, re.I):
            msg = ("Instagram demande d'être connecté : connecte Instagram dans l'onglet Stories (une seule fois)."
                   if IG["status"] != "ok" else "Instagram refuse cette vidéo (privée ou limite atteinte).")
            job["blocked"] = job.get("blocked", 0) + (1 if IG["status"] != "ok" else 0)
            job["block_msg"] = msg
        item["status"], item["msg"] = "error", msg[:200]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        info = None
        if job.get("persist"):
            ST.save_item(job, item)
        free_memory()


def paragraphs(text, n=4):
    sentences = re.split(r"(?<=[.!?…])\s+", text.strip())
    if len(sentences) < 2:  # pas de ponctuation (sous-titres auto) : couper tous les ~70 mots
        words = text.split()
        return [" ".join(words[i:i + 70]) for i in range(0, len(words), 70)]
    return [" ".join(sentences[i:i + n]) for i in range(0, len(sentences), n)]


def build_docx(job, path):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Calibri", Pt(11)
    is_file = job["platform"] in ("file", "translate")
    kind = {"file": "Transcription", "translate": "Traduction"}.get(job["platform"], "Scripts")
    doc.add_heading(f"{kind} — {job['source_name']}", 0)
    done = [i for i in job["items"] if i["status"] == "done"]
    meta = doc.add_paragraph()
    label = {"tiktok": "TikTok", "youtube": "YouTube", "file": "Fichier importé",
             "translate": f"Traduit en {job.get('target', '')}"}.get(job["platform"], "")
    count = {"file": "transcription intégrale", "translate": f"{len(job['items'][0]['text'])} caractères"}.get(
        job["platform"], f"{len(done)} scripts")
    r = meta.add_run(f"{label} · {count} · "
                     f"{datetime.datetime.now().strftime('%d/%m/%Y')}")
    r.font.color.rgb, r.font.size = RGBColor(0x66, 0x66, 0x66), Pt(10)
    for n, it in enumerate(done, 1):
        if job["platform"] == "translate":  # garder les paragraphes du texte d'origine
            for p in [x.strip() for x in it["text"].split("\n") if x.strip()]:
                doc.add_paragraph(p)
            continue
        if is_file:
            for p in paragraphs(it["text"]):
                doc.add_paragraph(p)
            continue
        doc.add_heading(f"Script {n}", 1)
        info = doc.add_paragraph()
        t = info.add_run((it["title"] or "")[:200])
        t.italic = True
        info.add_run("\n" + it["url"]).font.size = Pt(9)
        for p in paragraphs(it["text"]):
            doc.add_paragraph(p)
    failed = [i for i in job["items"] if i["status"] != "done"]
    if failed:
        doc.add_page_break()
        doc.add_heading("Vidéos non transcrites", 1)
        for it in failed:
            doc.add_paragraph(f"{it['url']} — {it['msg']}", style="List Bullet")
    doc.save(path)


def run_job(job):
    print(f"[tâche {job['id']}] {job['platform']} {job['url']} (max {job['limit'] or 'toutes'})", flush=True)
    try:
        job["phase"] = "listing"
        if job.get("preset"):  # vidéos choisies dans une recherche par sujet
            name, vids = job["source_name"], job["preset"]
        else:
            name, vids = list_videos(job["platform"], job["url"], job["limit"], job["sort"])
        if not vids:
            raise RuntimeError("Aucune vidéo trouvée sur ce compte.")
        job["source_name"] = name
        job["items"] = [{"n": i + 1, "url": v["url"], "title": v["title"], "status": "pending",
                         "msg": "", "method": "", "text": ""} | ({"platform": v["platform"]} if v.get("platform") else {})
                        for i, v in enumerate(vids)]
        # 1) scripts déjà faits dans une copie précédente gardée par le serveur
        try:
            prev = ST.done_texts([it["url"] for it in job["items"]])
            got = apply_known(job, {vkey(u): v for u, v in prev.items()})
            if got:
                print(f"[tâche {job['id']}] {got} scripts repris d'une copie précédente", flush=True)
        except Exception as e:
            print(f"[tâche {job['id']}] reprise serveur : {str(e)[:100]}", flush=True)
        # 2) scripts gardés sur le téléphone/PC : la page les envoie dès qu'elle voit la liste
        if job.get("await_known"):
            job["step"] = "Kopi vérifie les scripts déjà faits…"
            job["known_evt"].wait(15)
            job["step"] = ""
        job["persist"] = True
        ST.save_job(job, "scripts", "running", job_params(job))
        ST.save_items(job)
        transcribe_and_finish(job)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        print(f"[tâche {job['id']}] erreur : {msg[:200]}", flush=True)
        if job["platform"] == "youtube" and is_bot_block(msg):
            msg = bot_message()
        job["phase"], job["error"] = "error", msg[:300]
        if job.get("persist"):
            ST.save_job(job, "scripts", "error", job_params(job))
    job["finished"] = time.time()


def job_params(job):
    return {k: job.get(k) for k in ("lang", "sort", "limit", "from_audit") if job.get(k) not in (None, "")}


def transcribe_and_finish(job, pdf=False):
    """Transcrit les vidéos encore à faire, puis fabrique le Word (et le PDF). Sert aussi à la reprise."""
    job["phase"] = "transcribing"
    todo = [it for it in job["items"] if it["status"] not in ("done", "empty")]
    with ThreadPoolExecutor(max_workers=WORKERS) as ex:
        list(ex.map(lambda it: process_item(job, it), todo))
    if not any(i["status"] == "done" for i in job["items"]):
        raise RuntimeError(job.get("block_msg") or "Aucune vidéo n'a pu être transcrite.")
    safe = re.sub(r"[^\w-]+", "_", job["source_name"])[:40].strip("_") or "scripts"
    job["filename"] = f"Scripts_{safe}.docx"
    job["file"] = os.path.join(BASE, job["id"] + ".docx")
    build_docx(job, job["file"])
    if pdf or job.get("from_audit"):
        job["pdf"] = os.path.join(BASE, job["id"] + ".pdf")
        try:
            build_scripts_pdf(job, job["pdf"])
        except Exception as e:
            job["pdf"] = ""
            print(f"[scripts {job['id']}] PDF impossible : {str(e)[:200]}", flush=True)
    job["phase"] = "done"
    ST.save_job(job, "scripts", "done", job_params(job))
    print(f"[tâche {job['id']}] terminée : {sum(i['status'] == 'done' for i in job['items'])}/{len(job['items'])} scripts", flush=True)


def resume_unfinished():
    """Reprend toutes les copies de scripts qui ont été coupées (redémarrage, mise en veille, mise à jour)."""
    rows = [r for r in ST.jobs(500) if r.get("status") == "running" and r.get("kind") == "scripts"]
    for r in rows:
        if r["id"] in JOBS:
            continue
        prm = json.loads(r.get("params") or "{}")
        items = [{"n": it["n"], "url": it["url"], "title": it["title"] or "", "status": it["status"] or "pending",
                  "msg": it.get("msg") or "", "method": it.get("method") or "", "text": it.get("text") or ""}
                 for it in ST.items(r["id"])]
        for it in items:
            if it["status"] == "working":  # le serveur est tombé pendant cette vidéo
                m = re.match(r"crash:(\d+)", it["msg"] or "")
                it["crash"] = (int(m.group(1)) if m else 0) + 1
                if it["crash"] >= 2:
                    it["status"], it["msg"] = "error", ("Vidéo trop lourde pour le serveur gratuit "
                                                        "(il a manqué de mémoire deux fois) : ignorée.")
                    ST.save_item({"id": r["id"], "items": []}, it)
                    continue
                it["status"], it["msg"] = "pending", ""
            elif it["status"] == "error":
                it["status"], it["msg"] = "pending", ""
        for k, it in enumerate(items, 1):
            if it["status"] == "done":
                it["seq"] = k
        job = {"id": r["id"], "platform": r["platform"], "source": r["source"], "url": r["url"], "seq": len(items),
               "limit": prm.get("limit", 0), "sort": prm.get("sort", "recent"), "lang": prm.get("lang", ""),
               "phase": "transcribing", "items": items, "source_name": r["title"] or r["source"], "error": "",
               "created": r["created"], "persist": True, "resumed": True, "from_audit": prm.get("from_audit")}
        with LOCK:
            JOBS[job["id"]] = job
        left = sum(1 for it in items if it["status"] not in ("done", "empty"))
        print(f"[tâche {job['id']}] reprise automatique : {len(items) - left}/{len(items)} déjà faits, {left} à faire", flush=True)

        def go(j=job):
            try:
                transcribe_and_finish(j)
            except Exception as e:
                j["phase"], j["error"] = "error", str(e)[:300]
                ST.save_job(j, "scripts", "error", job_params(j))
            j["finished"] = time.time()
        threading.Thread(target=go, daemon=True).start()


def cleanup():
    now = time.time()
    with LOCK:
        for jid in list(JOBS):
            j = JOBS[jid]
            keep = {"download": 2, "media": 2, "social": 3, "clip": 3, "montage": 3, "thumb": 12, "dub": 24}.get(j["platform"], 6) * 3600
            if j.get("finished") and now - j["finished"] > keep:
                if j.get("file") and os.path.exists(j["file"]):
                    os.remove(j["file"])
                if j.get("pdf") and os.path.exists(j["pdf"]):
                    os.remove(j["pdf"])
                if j.get("dir"):
                    shutil.rmtree(j["dir"], ignore_errors=True)
                del JOBS[jid]


# ---------------------------------------------------------------- routes
def authed():
    return not APP_PASSWORD or session.get("ok")


@app.route("/login", methods=["GET", "POST"])
def login():
    err = ""
    if request.method == "POST":
        if request.form.get("password") == APP_PASSWORD:
            session["ok"] = True
            session.permanent = True
            return redirect("/")
        err = "Mot de passe incorrect"
    return render_template("login.html", err=err)


@app.route("/")
def index():
    if not authed():
        return redirect("/login")
    return render_template("index.html", groq=bool(GROQ_KEY), cf=bool(CF_ACCOUNT and CF_TOKEN), yt=YT["status"], yt_src=YT["source"],
                           gemini=bool(GEMINI_KEY), pexels=bool(PEXELS_KEY or PIXABAY_KEY))


@app.post("/api/start")
def start():
    if not authed():
        return jsonify(error="Non connecté"), 401
    cleanup()
    d = request.get_json(force=True)
    platform = d.get("platform") if d.get("platform") in ("tiktok", "instagram") else "youtube"
    raw = (d.get("source") or "").strip()
    if not raw:
        return jsonify(error="Indique un compte ou un lien."), 400
    try:
        limit = int(d.get("limit") or 0)
    except ValueError:
        limit = 0
    job = {"id": uuid.uuid4().hex[:12], "platform": platform, "source": raw,
           "url": normalize_source(platform, raw, d.get("yt_tab")),
           "limit": max(0, min(limit, 1000)), "sort": "popular" if d.get("sort") == "popular" else "recent",
           "lang": (d.get("lang") or "").strip()[:5], "phase": "queued", "items": [],
           "source_name": raw, "error": "", "created": time.time(),
           "await_known": bool(d.get("has_cache")), "known_evt": threading.Event()}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_job, args=(job,), daemon=True).start()
    return jsonify(job_id=job["id"])


# ---------------------------------------------------------------- Recherche par sujet : les vidéos YouTube qui en parlent
RESEARCH_LANG = {"fr": "français", "en": "anglais", "es": "espagnol", "pt": "portugais", "ar": "arabe", "": ""}


def yt_search(q, n=30):
    o = ydl_opts("youtube", skip_download=True, extract_flat=True, socket_timeout=20)
    try:
        with yt_dlp.YoutubeDL(o) as y:
            info = y.extract_info(f"ytsearch{n}:{q}", download=False)
    except Exception as e:
        if not (o.get("proxy") and re.search(r"socks|proxy|timed out|connection", str(e), re.I)):
            raise
        o.pop("proxy", None)  # tunnel en panne : la recherche YouTube marche aussi en direct
        with yt_dlp.YoutubeDL(o) as y:
            info = y.extract_info(f"ytsearch{n}:{q}", download=False)
    out = []
    for e in info.get("entries") or []:
        vid = e.get("id")
        if not vid or len(vid) != 11:
            continue
        out.append({"id": vid, "url": f"https://www.youtube.com/watch?v={vid}", "title": e.get("title") or "",
                    "channel": e.get("channel") or e.get("uploader") or "", "duration": e.get("duration") or 0,
                    "views": e.get("view_count") or 0, "desc": (e.get("description") or "")[:300],
                    "thumb": f"https://i.ytimg.com/vi/{vid}/mqdefault.jpg", "site": "youtube"})
    return out


TT_VID_RX = re.compile(r"https?://(?:www\.)?tiktok\.com/@([\w.-]+)/video/(\d+)")


def _tt_api_search(q, n):
    """Recherche TikTok officielle du site web (marche surtout avec les cookies TikTok)."""
    out = []
    ck = COOKIES.get("TT_COOKIES")
    s = requests.Session()
    s.headers.update({"User-Agent": SOCIAL.UA, "Referer": "https://www.tiktok.com/search?q=" + requests.utils.quote(q),
                      "Accept": "application/json, text/plain, */*"})
    if ck:
        import http.cookiejar
        cj = http.cookiejar.MozillaCookieJar(ck)
        try:
            cj.load(ignore_discard=True, ignore_expires=True)
            s.cookies = cj
        except Exception:
            pass
    for off in range(0, n, 30):
        r = s.get("https://www.tiktok.com/api/search/item/full/", timeout=20,
                  params={"keyword": q, "offset": off, "count": 30, "aid": 1988, "app_language": "fr",
                          "device_platform": "web_pc", "region": "FR"})
        try:
            j = r.json()
        except ValueError:
            break
        for it in j.get("item_list") or []:
            a = it.get("author") or {}
            vid = it.get("id")
            if vid and a.get("uniqueId"):
                out.append({"id": "tt" + str(vid), "url": f"https://www.tiktok.com/@{a['uniqueId']}/video/{vid}",
                            "title": (it.get("desc") or "")[:200], "channel": "@" + a["uniqueId"],
                            "duration": (it.get("video") or {}).get("duration") or 0,
                            "views": (it.get("stats") or {}).get("playCount") or 0, "desc": "",
                            "thumb": (it.get("video") or {}).get("cover") or "", "site": "tiktok"})
        if not j.get("has_more"):
            break
    return out


def _web_search_tiktok(q):
    """Secours : moteurs de recherche (« site:tiktok.com ») → liens de vidéos TikTok."""
    import html as _h
    import urllib.parse as up
    urls = []
    px = WARP["proxy"].replace("socks5://", "socks5h://") if WARP["proxy"] else None
    hdr = {"User-Agent": SOCIAL.UA, "Accept-Language": "fr-FR,fr;q=0.9"}
    tries = [("POST", "https://html.duckduckgo.com/html/", {"data": {"q": f"site:tiktok.com {q}"}}),
             ("GET", "https://www.bing.com/search", {"params": {"q": f"site:tiktok.com {q}", "count": 50}})]
    for method, url, kw in tries:
        for proxy in (None, px):
            try:
                r = requests.request(method, url, headers=hdr, timeout=20,
                                     proxies={"https": proxy, "http": proxy} if proxy else None, **kw)
                txt = up.unquote(_h.unescape(r.text))
                for m in TT_VID_RX.finditer(txt):
                    u = f"https://www.tiktok.com/@{m.group(1)}/video/{m.group(2)}"
                    if u not in urls:
                        urls.append(u)
                if urls:
                    break
            except requests.RequestException:
                continue
    return urls


def _gemini_search_tiktok(q, log=print):
    """Recherche Google (via Gemini « google_search ») de vidéos TikTok sur le sujet → liens de vidéos."""
    if not GEMINI_KEY:
        return []
    urls = []
    prompt = (f"Fais plusieurs recherches Google pour trouver des vidéos TikTok (site tiktok.com) qui parlent de : "
              f"« {q} ». Trouve-en le plus possible (au moins 15), de créateurs différents, qui traitent vraiment "
              "le sujet. Donne uniquement la liste des liens complets des vidéos, au format "
              "https://www.tiktok.com/@compte/video/123…, un par ligne.")
    for model in [m for m in GEMINI_TEXT_MODELS][:3]:
        try:
            r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                              headers={"x-goog-api-key": GEMINI_KEY}, timeout=120,
                              json={"contents": [{"parts": [{"text": prompt}]}], "tools": [{"google_search": {}}]})
        except requests.RequestException:
            continue
        if r.status_code != 200:
            log(f"TikTok via Google : {model} refusé ({r.status_code})")
            continue
        j = r.json()
        cand = (j.get("candidates") or [{}])[0]
        text = "".join(p.get("text", "") for p in (cand.get("content") or {}).get("parts") or [])
        for m in TT_VID_RX.finditer(text):
            u = f"https://www.tiktok.com/@{m.group(1)}/video/{m.group(2)}"
            if u not in urls:
                urls.append(u)
        # les sources de la recherche Google (liens de redirection → vraie page TikTok)
        chunks = ((cand.get("groundingMetadata") or {}).get("groundingChunks") or [])
        for c in chunks[:40]:
            uri = (c.get("web") or {}).get("uri") or ""
            if not uri:
                continue
            try:
                rr = requests.get(uri, timeout=12, allow_redirects=False)
                loc = rr.headers.get("location") or uri
            except requests.RequestException:
                continue
            m = TT_VID_RX.search(loc)
            if m:
                u = f"https://www.tiktok.com/@{m.group(1)}/video/{m.group(2)}"
                if u not in urls:
                    urls.append(u)
        if urls:
            break
    log(f"TikTok via Google : {len(urls)} liens")
    return urls


def _tt_oembed(u):
    """Infos d'une vidéo TikTok sans la télécharger (titre, compte, miniature)."""
    try:
        r = requests.get("https://www.tiktok.com/oembed", params={"url": u}, timeout=15,
                         headers={"User-Agent": SOCIAL.UA})
        o = r.json()
        m = TT_VID_RX.search(u)
        return {"id": "tt" + m.group(2), "url": u, "title": (o.get("title") or "")[:200],
                "channel": "@" + (o.get("author_unique_id") or m.group(1)), "duration": 0, "views": 0, "desc": "",
                "thumb": o.get("thumbnail_url") or "", "site": "tiktok"}
    except Exception:
        return None


TIKWM = {"blocked_until": 0}


def _tikwm_search(q, n=30, log=print):
    """Recherche dans la base TikTok via TikWM (service public utilisé par les outils de téléchargement TikTok)."""
    out, cursor = [], 0
    if time.time() < TIKWM["blocked_until"]:
        return []
    px = WARP["proxy"].replace("socks5://", "socks5h://") if WARP["proxy"] else None
    while len(out) < n:
        j = None
        params = {"keywords": q, "count": 30, "cursor": cursor, "HD": 1}
        tries = [(host, meth, proxy) for proxy in (None, px) for host in ("www.tikwm.com", "tikwm.com")
                 for meth in ("post", "get")]
        for host, meth, proxy in tries:
            try:
                kw = dict(timeout=20, proxies={"https": proxy, "http": proxy} if proxy else None,
                          headers={"User-Agent": SOCIAL.UA, "Accept": "application/json, text/plain, */*",
                                   "Referer": f"https://{host}/", "Origin": f"https://{host}",
                                   "X-Requested-With": "XMLHttpRequest"})
                if meth == "post":
                    r = requests.post(f"https://{host}/api/feed/search", data=params, **kw)
                else:
                    r = requests.get(f"https://{host}/api/feed/search", params=params, **kw)
                try:
                    j = r.json()
                except Exception:
                    log(f"TikTok (TikWM {host} {meth}{' warp' if proxy else ''}) : HTTP {r.status_code} "
                        f"{r.text[:120]!r}")
                    j = None
                    continue
                if j.get("code") == 0:
                    break
                log(f"TikTok (TikWM) : {str(j.get('msg'))[:80]}")
                if "limit" in str(j.get("msg", "")).lower():
                    time.sleep(1.5)
            except Exception as e:
                log(f"TikTok (TikWM) injoignable : {str(e)[:80]}")
                j = None
        if not j or j.get("code") != 0:
            if j is None and not out:
                TIKWM["blocked_until"] = time.time() + 1800   # bloqué par Cloudflare : on réessaiera plus tard
            break
        d = j.get("data") or {}
        vids = d.get("videos") or []
        for v in vids:
            vid = str(v.get("video_id") or v.get("id") or "")
            user = ((v.get("author") or {}).get("unique_id") or "").strip()
            if not vid or not user:
                continue
            out.append({"id": "tt" + vid, "url": f"https://www.tiktok.com/@{user}/video/{vid}",
                        "title": (v.get("title") or "")[:200], "channel": "@" + user,
                        "duration": v.get("duration") or 0, "views": v.get("play_count") or 0, "desc": "",
                        "thumb": v.get("cover") or v.get("origin_cover") or "", "site": "tiktok"})
        if not d.get("hasMore") or not vids:
            break
        cursor = d.get("cursor") or (cursor + len(vids))
        time.sleep(1.2)  # TikWM : une requête par seconde
    return out[:n]


def _groq_search_tiktok(q, log=print):
    """Recherche web de Groq (Compound) limitée à tiktok.com : renvoie des liens de vidéos TikTok."""
    if not GROQ_KEY:
        return []
    urls = []
    for model in ("groq/compound", "groq/compound-mini"):
        try:
            r = requests.post("https://api.groq.com/openai/v1/chat/completions", timeout=90,
                              headers={"Authorization": f"Bearer {GROQ_KEY}"},
                              json={"model": model, "max_tokens": 2500,
                                    "search_settings": {"include_domains": ["tiktok.com", "*.tiktok.com"]},
                                    "messages": [{"role": "user", "content": (
                                        f"Cherche sur TikTok le plus possible de vidéos qui parlent de : « {q} ». "
                                        "Fais plusieurs recherches avec des mots-clés différents. Donne UNIQUEMENT la "
                                        "liste des liens des vidéos, au format https://www.tiktok.com/@compte/video/ID, "
                                        "un par ligne, au moins 20 si possible.")}]})
            if r.status_code != 200:
                log(f"TikTok via Groq : {model} refusé ({r.status_code}) {r.text[:100]}")
                continue
            blob = json.dumps(r.json(), ensure_ascii=False)
            for m in TT_VID_RX.finditer(blob):
                u = f"https://www.tiktok.com/@{m.group(1)}/video/{m.group(2)}"
                if u not in urls:
                    urls.append(u)
            log(f"TikTok via Groq ({model}) : {len(urls)} liens")
            if urls:
                break
        except Exception as e:
            log(f"TikTok via Groq : {str(e)[:100]}")
    return urls


def tt_search(q, n=30, log=print):
    try:
        res = _tikwm_search(q, n, log)
        if res:
            log(f"TikTok : {len(res)} vidéos (base TikTok)")
            return res
    except Exception as e:
        log(f"TikTok (TikWM) : {str(e)[:100]}")
    try:
        res = _tt_api_search(q, n)
        if res:
            log(f"TikTok : {len(res)} vidéos (recherche TikTok)")
            return res
    except Exception as e:
        log(f"TikTok recherche directe : {str(e)[:100]}")
    urls = _groq_search_tiktok(q, log)
    if len(urls) < 5:
        urls += [u for u in _gemini_search_tiktok(q, log) if u not in urls]
    if len(urls) < 5:
        more = _web_search_tiktok(q)
        log(f"TikTok : {len(more)} liens trouvés par les moteurs de recherche")
        urls += [u for u in more if u not in urls]
    urls = urls[:n]
    out = []

    def meta(u):
        o = _tt_oembed(u)
        if o and o["title"]:
            return o
        try:
            with yt_dlp.YoutubeDL(ydl_opts("tiktok", skip_download=True)) as y:
                i = y.extract_info(u, download=False)
            return {"id": "tt" + str(i.get("id")), "url": u, "title": (i.get("description") or i.get("title") or "")[:200],
                    "channel": "@" + (i.get("uploader") or i.get("channel") or ""), "duration": i.get("duration") or 0,
                    "views": i.get("view_count") or 0, "desc": "", "thumb": i.get("thumbnail") or "", "site": "tiktok"}
        except Exception:
            return None
    with ThreadPoolExecutor(max_workers=3) as ex:
        out = [r for r in ex.map(meta, urls) if r]
    return out


def run_research(job):
    q, lang = job["q"], job["lang"]
    lname = RESEARCH_LANG.get(lang, "")
    print(f"[recherche {job['id']}] « {q[:100]} » ({lang or 'toutes langues'})", flush=True)
    try:
        job["phase"], job["step"] = "listing", "L'IA prépare les recherches…"
        queries = [q]
        try:
            res = parse_json_obj(groq_chat([{"role": "user", "content": (
                "Tu aides à trouver sur YouTube les vidéos les plus complètes et concrètes sur un sujet.\n"
                f"Sujet / question : « {q} »\n"
                + (f"Les recherches doivent être écrites en {lname}.\n" if lname else "")
                + "Donne 6 recherches YouTube différentes et complémentaires (mots-clés courts, comme un humain "
                  "les taperait) : la question reformulée, des angles précis du sujet, et des formats approfondis "
                  "(explication complète, conférence, documentaire, témoignage, tutoriel pas à pas, interview "
                  "d'expert). Réponds en JSON : {\"q\": [\"...\"]}")}], max_tokens=600, json_mode=True,
                tag="recherche"))
            queries += [x for x in (res.get("q") or []) if isinstance(x, str) and x.strip()][:6]
        except Exception as e:
            print(f"[recherche {job['id']}] reformulation : {str(e)[:120]}", flush=True)
        seen, found = set(), []
        if "tiktok" in job["sites"] and job.get("tt_pre"):
            for v in job["tt_pre"]:
                if v["id"] not in seen:
                    seen.add(v["id"])
                    found.append(v)
            print(f"[recherche {job['id']}] TikTok : {len(found)} vidéos trouvées depuis le navigateur", flush=True)
        steps = ([("youtube", sq) for sq in queries] if "youtube" in job["sites"] else []) + \
                ([("tiktok", sq) for sq in queries[:(1 if len(job.get("tt_pre") or []) >= 20 else 4)]]
                 if "tiktok" in job["sites"] else [])
        for k, (site, sq) in enumerate(steps):
            job["step"] = f"Recherche sur {'YouTube' if site == 'youtube' else 'TikTok'} {k + 1}/{len(steps)} : « {sq[:60]} »"
            job["pct"] = 5 + 45 * k / len(steps)
            try:
                per = 30 if job["max"] else 60
                for v in (yt_search(sq, per) if site == "youtube" else
                          tt_search(sq, per, log=lambda m: print(f"[recherche {job['id']}] {m}", flush=True))):
                    if v["id"] not in seen:
                        seen.add(v["id"])
                        found.append(v)
            except Exception as e:
                print(f"[recherche {job['id']}] {site} « {sq[:50]} » : {str(e)[:120]}", flush=True)
        job["counts"] = {x: sum(1 for v in found if v["site"] == x) for x in ("youtube", "tiktok")}
        print(f"[recherche {job['id']}] trouvées : {job['counts']}", flush=True)
        if not found:
            names = " ni ".join({"youtube": "YouTube", "tiktok": "TikTok"}[x] for x in job["sites"])
            raise RuntimeError(f"{names} n'a renvoyé aucune vidéo pour ce sujet. Reformule ta question ou réessaie "
                               "dans un instant.")
        mind = job["min_dur"]
        pool = [v for v in found if ((v["duration"] or 0) >= max(mind, 90) if v["site"] == "youtube"
                                     else not v["duration"] or v["duration"] >= 15)] or found
        # l'IA note chaque vidéo : vraiment sur le sujet ? concrète et détaillée ?
        job["step"], job["pct"] = f"L'IA trie {len(pool)} vidéos (sujet, profondeur, concret)…", 55
        scores = {}
        B = 35
        for b0 in range(0, len(pool), B):
            batch = pool[b0:b0 + B]
            lines = "\n".join(f"{b0 + i}. [{v['site']}] {v['title']} | chaîne : {v['channel']} | {round((v['duration'] or 0) / 60, 1)} min"
                              f" | {v['views'] or 0} vues | {v['desc'][:160]}" for i, v in enumerate(batch))
            try:
                res = parse_json_obj(groq_chat([{"role": "user", "content": (
                    f"Question de l'utilisateur : « {q} »\n"
                    "Voici des vidéos YouTube trouvées. Note chacune de 0 à 10 : est-ce qu'elle traite VRAIMENT ce "
                    "sujet, de façon concrète, détaillée et approfondie (explications, exemples, méthodes, faits), "
                    "plutôt que du clickbait, un simple avis rapide, une musique ou un hors-sujet ? Une vidéo longue et "
                    "précise sur le sujet = 8 à 10. Une vidéo TikTok courte mais riche en conseils concrets sur le sujet "
                    "peut aussi avoir 7 à 9. Hors sujet = 0 à 3.\n"
                    "Pour chacune, donne aussi en 8 mots maximum, en français, ce qu'elle apporte.\n"
                    f"{lines}\n"
                    "Réponds en JSON : {\"r\": [{\"i\": 0, \"s\": 8, \"why\": \"...\"}]}")}], max_tokens=3500,
                    json_mode=True, tag="recherche"))
                for x in res.get("r") or []:
                    if isinstance(x, dict) and "i" in x:
                        scores[int(x["i"])] = (float(x.get("s") or 0), str(x.get("why") or "")[:120])
            except Exception as e:
                print(f"[recherche {job['id']}] tri : {str(e)[:120]}", flush=True)
            job["pct"] = 55 + 40 * min(len(pool), b0 + B) / len(pool)
        for i, v in enumerate(pool):
            v["score"], v["why"] = scores.get(i, (5.0, ""))
        ranked = sorted(pool, key=lambda v: (-v["score"], -(v["views"] or 0)))
        lim = job["max"] or 100000
        if not job["max"]:  # illimité : toutes les vidéos qui touchent au sujet, des meilleures aux moins bonnes
            good = [v for v in ranked if v["score"] >= 3] or ranked
        else:
            good = [v for v in ranked if v["score"] >= 6]
        want = min(lim, 15)
        if len(good) < want:  # trop sévère : on complète avec les suivantes les plus proches du sujet
            good += [v for v in ranked if 3 <= v["score"] < 6][:want - len(good)]
        print(f"[recherche {job['id']}] notées : {len(scores)}/{len(pool)}", flush=True)
        # mélange équitable : on garde aussi les meilleures TikTok même si YouTube domine
        yt = [v for v in good if v["site"] == "youtube"]
        tt = [v for v in good if v["site"] == "tiktok"]
        if yt and tt and job["max"]:
            nt = min(len(tt), max(lim // 3, lim - len(yt)))
            keep = sorted(yt[:lim - nt] + tt[:nt], key=lambda v: (-v["score"], -(v["views"] or 0)))
        else:
            keep = good[:lim]
        job["results"] = keep
        job["phase"], job["step"], job["pct"] = "done", "", 100
        print(f"[recherche {job['id']}] {len(found)} vidéos trouvées, {len(job['results'])} retenues", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        job["phase"], job["error"] = "error", msg[:300]
        print(f"[recherche {job['id']}] erreur : {msg[:200]}", flush=True)
    job["finished"] = time.time()


@app.post("/api/research")
def start_research():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY and not GEMINI_KEY:
        return jsonify(error="La clé Groq n'est pas configurée."), 500
    d = request.get_json(force=True, silent=True) or {}
    q = re.sub(r"\s+", " ", d.get("q") or "").strip()[:400]
    if len(q) < 3:
        return jsonify(error="Écris ta question ou ton sujet."), 400
    cleanup()
    try:
        mx = int(d.get("max") if d.get("max") is not None else 40)
        mx = 0 if mx <= 0 else max(5, min(mx, 1000))   # 0 = illimité
        mind = max(0, min(int(d.get("min_dur") or 0), 3600))
    except (TypeError, ValueError):
        mx, mind = 40, 0
    job = {"id": uuid.uuid4().hex[:12], "platform": "research", "source": q, "url": "", "q": q,
           "lang": d.get("lang") if d.get("lang") in RESEARCH_LANG else "", "max": mx, "min_dur": mind,
           "phase": "queued", "items": [], "source_name": q, "error": "", "created": time.time(),
           "step": "", "pct": 2, "results": [], "downloaded": True,
           "sites": [x for x in (d.get("sites") or ["youtube", "tiktok"]) if x in ("youtube", "tiktok")] or ["youtube"],
           "tt_pre": []}
    for v in (d.get("tt_items") or [])[:600] if isinstance(d.get("tt_items"), list) else []:
        try:
            vid, user = str(v.get("id") or ""), str(v.get("user") or "").strip().lstrip("@")
            if not vid.isdigit() or not re.fullmatch(r"[\w.-]{1,40}", user):
                continue
            cover = str(v.get("cover") or "")
            job["tt_pre"].append({"id": "tt" + vid, "url": f"https://www.tiktok.com/@{user}/video/{vid}",
                                  "title": str(v.get("title") or "")[:200], "channel": "@" + user,
                                  "duration": int(v.get("duration") or 0), "views": int(v.get("views") or 0),
                                  "desc": "", "thumb": cover if cover.startswith("https://") else "",
                                  "site": "tiktok"})
        except (TypeError, ValueError):
            continue
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_research, args=(job,), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.get("/api/research/<jid>")
def research_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "research":
        return jsonify(error="Recherche introuvable (le serveur a redémarré). Relance-la."), 404
    return jsonify(phase=j["phase"], error=j["error"], step=j.get("step", ""), pct=j.get("pct", 0), q=j["q"],
                   counts=j.get("counts") or {},
                   results=[{k: v.get(k) for k in ("id", "url", "title", "channel", "duration", "views", "score", "why",
                                                   "site")} | {"thumb": bool(v.get("thumb")),
                                                               "cover": v.get("thumb") if v.get("site") == "tiktok" else ""}
                            for v in j.get("results") or []])


@app.get("/api/research/<jid>/thumb/<vid>")
def research_thumb(jid, vid):
    if not authed():
        return "Non connecté", 401
    v = next((x for x in (JOBS.get(jid) or {}).get("results") or [] if x["id"] == vid), None)
    if not v or not v.get("thumb"):
        return "", 404
    if "thumb_img" not in v:
        v["thumb_img"] = None
        try:
            r = requests.get(v["thumb"], timeout=15, headers={"User-Agent": SOCIAL.UA,
                                                              "Referer": "https://www.tiktok.com/"})
            im = Image.open(io.BytesIO(r.content)).convert("RGB")
            im.thumbnail((360, 360))
            b = io.BytesIO()
            im.save(b, "JPEG", quality=78)
            v["thumb_img"] = b.getvalue()
        except Exception:
            pass
    if not v["thumb_img"]:
        return "", 404
    return send_file(io.BytesIO(v["thumb_img"]), mimetype="image/jpeg", max_age=3600)


@app.post("/api/research/<jid>/scripts")
def research_scripts(jid):
    """Lance la copie des scripts des vidéos cochées (une tâche Scripts normale : Word, historique, reprise)."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "research":
        return jsonify(error="Recherche introuvable (le serveur a redémarré). Relance-la."), 404
    d = request.get_json(force=True, silent=True) or {}
    ids = set(d.get("ids") or [])
    vids = [{"url": v["url"], "title": v["title"], "platform": v.get("site", "youtube")}
            for v in j.get("results") or [] if v["id"] in ids]
    if not vids:
        return jsonify(error="Coche au moins une vidéo."), 400
    job = {"id": uuid.uuid4().hex[:12], "platform": "youtube", "source": j["q"], "url": "recherche",
           "limit": len(vids), "sort": "recent", "lang": (d.get("lang") or "").strip()[:5], "phase": "queued",
           "items": [], "source_name": "Recherche : " + j["q"][:150], "error": "", "created": time.time(),
           "preset": vids}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_job, args=(job,), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.get("/api/job/<jid>")
def job_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j:
        return jsonify(error="Tâche introuvable (le serveur a peut-être redémarré)."), 404
    items = [{k: v for k, v in i.items() if k not in ("text", "path")} | {"chars": len(i["text"])} for i in j["items"]]
    return jsonify(id=j["id"], phase=j["phase"], error=j["error"], source_name=j["source_name"],
                   platform=j["platform"], items=items, has_file=bool(j.get("file")),
                   part=j.get("part", 0), parts=j.get("parts", 0), duration=j.get("duration", 0),
                   zip_size=j.get("zip_size", 0), step=j.get("step", ""), pct=j.get("pct", 0),
                   resumable=j.get("resumable", False), paused=j.get("paused", False),
                   written=_written(j), total_ch=len(((j.get("st") or {}).get("plan") or {}).get("chapitres") or []),
                   outs=sorted((j.get("out") or {}).keys()) if j.get("platform") == "clean" else [])


def _written(j):
    chs = ((j.get("st") or {}).get("plan") or {}).get("chapitres") or []
    return sum(1 for c in chs if c.get("texte"))


@app.post("/api/job/<jid>/known")
def job_known(jid):
    """La page envoie les scripts qu'elle a gardés (téléphone/PC) pour les vidéos de cette copie."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j:
        return jsonify(error="Tâche introuvable"), 404
    d = request.get_json(force=True, silent=True) or {}
    known = {}
    for x in (d.get("items") or [])[:3000]:
        try:
            k, t = str(x.get("k") or ""), str(x.get("text") or "")
            if k and len(t) >= 20:
                known[k] = (str(x.get("title") or "")[:300], t[:400000])
        except AttributeError:
            continue
    got = apply_known(j, known) if j.get("items") else 0
    if got:
        print(f"[tâche {jid}] {got} scripts repris de la sauvegarde du téléphone/PC", flush=True)
        if j.get("persist"):
            ST.save_items(j)
    if j.get("known_evt"):
        j["known_evt"].set()
    return jsonify(ok=True, applied=got)


@app.get("/api/job/<jid>/texts")
def job_texts(jid):
    """Scripts terminés depuis le dernier appel : la page les garde sur le téléphone/PC (rien n'est perdu)."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j:
        return jsonify(error="Tâche introuvable"), 404
    try:
        after = int(request.args.get("after") or 0)
    except ValueError:
        after = 0
    rows = [i for i in j["items"] if i["status"] == "done" and i.get("seq", 0) > after][:25]
    return jsonify(seq=max([after] + [i.get("seq", 0) for i in rows]),
                   items=[{"k": vkey(i["url"]), "url": i["url"], "title": i["title"], "text": i["text"]} for i in rows])


@app.get("/api/job/<jid>/text")
def job_text(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    if not j:
        return "Introuvable", 404
    done = [i for i in j["items"] if i["status"] == "done"]
    out = "\n\n".join(f"Script {n}\n{i['text']}" for n, i in enumerate(done, 1))
    return out, 200, {"Content-Type": "text/plain; charset=utf-8"}


@app.get("/api/job/<jid>/docx")
def job_docx(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    if j and j.get("file") and os.path.exists(j["file"]) and request.args.get("partial") != "1":
        return send_file(j["file"], as_attachment=True, download_name=j["filename"])
    return history_docx(jid)


def _history_job(jid):
    """La tâche, depuis la mémoire si elle y est encore, sinon depuis la sauvegarde."""
    j = JOBS.get(jid)
    if j and j.get("items"):
        return j
    r = ST.job(jid)
    if not r:
        return None
    items = [{"n": it["n"], "url": it["url"], "title": it["title"] or "", "status": it["status"],
              "msg": it.get("msg") or "", "method": it.get("method") or "", "text": it.get("text") or ""}
             for it in ST.items(jid)]
    return {"id": jid, "platform": r["platform"], "source_name": r["title"] or r["source"], "items": items}


@app.get("/api/history/<jid>/docx")
def history_docx(jid):
    """Word de tout ce qui est déjà fait (même au milieu d'une copie, même des jours après)."""
    if not authed():
        return "Non connecté", 401
    j = _history_job(jid)
    if not j or not any(i["status"] == "done" for i in j["items"]):
        return "Aucun script enregistré pour cette tâche.", 404
    done = sum(1 for i in j["items"] if i["status"] == "done")
    tmp = os.path.join(BASE, f"h_{jid}_{int(time.time())}.docx")
    build_docx(j, tmp)
    safe = re.sub(r"[^\w-]+", "_", j["source_name"] or "scripts")[:40].strip("_") or "scripts"
    name = f"Scripts_{safe}" + ("" if done == len(j["items"]) else f"_{done}_sur_{len(j['items'])}") + ".docx"
    resp = send_file(tmp, as_attachment=True, download_name=name)
    threading.Timer(120, lambda: os.path.exists(tmp) and os.remove(tmp)).start()
    return resp


@app.get("/api/history/<jid>/text")
def history_text(jid):
    if not authed():
        return "Non connecté", 401
    j = _history_job(jid)
    if not j:
        return "Introuvable", 404
    done = [i for i in j["items"] if i["status"] == "done"]
    out = "\n\n".join(f"Script {n} — {i['title']}\n{i['url']}\n{i['text']}" for n, i in enumerate(done, 1))
    safe = re.sub(r"[^\w-]+", "_", j["source_name"] or "scripts")[:40].strip("_") or "scripts"
    return out, 200, {"Content-Type": "text/plain; charset=utf-8",
                      "Content-Disposition": f'attachment; filename="Scripts_{safe}.txt"'}


@app.get("/api/history")
def history_list():
    if not authed():
        return jsonify(error="Non connecté"), 401
    try:
        rows = ST.jobs(300)
    except Exception as e:
        return jsonify(error=f"Historique illisible : {str(e)[:150]}", mode=ST.mode, note=ST.note), 500
    out = []
    for r in rows:
        live = JOBS.get(r["id"])
        st = r["status"]
        done, total = r.get("done") or 0, r.get("total") or 0
        if live:
            st = {"done": "done", "error": "error"}.get(live["phase"], "running")
            done = sum(1 for i in live.get("items") or [] if i["status"] == "done")
            total = len(live.get("items") or []) or total
        out.append({"id": r["id"], "kind": r["kind"], "platform": r["platform"], "title": r["title"], "url": r["url"],
                    "status": st, "created": r["created"], "updated": r["updated"], "done": done, "total": total,
                    "error": r.get("error") or ""})
    return jsonify(jobs=out, mode=ST.mode, note=ST.note)


@app.delete("/api/history/<jid>")
def history_delete(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    if jid in JOBS and JOBS[jid].get("phase") not in ("done", "error"):
        return jsonify(error="Cette copie est encore en cours."), 409
    ST.delete(jid)
    return jsonify(ok=True)


# ------------------------------------------------ transcription d'un fichier
def probe_duration(path):
    try:
        out = subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration",
                              "-of", "default=nw=1:nk=1", path], capture_output=True, text=True, timeout=60)
        return float(out.stdout.strip())
    except Exception:
        return 0.0


def run_file_job(job, src):
    print(f"[fichier {job['id']}] {job['source_name']}", flush=True)
    item = job["items"][0]
    tmp = os.path.dirname(src)
    try:
        job["phase"] = "transcribing"
        item["status"], item["msg"] = "working", "Extraction du son…"
        job["duration"] = probe_duration(src)
        # son mono 16 kHz léger, en morceaux de 10 min (bien sous la limite Groq)
        r = subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", src, "-vn", "-ac", "1", "-ar", "16000",
                            "-b:a", "32k", "-f", "segment", "-segment_time", "600",
                            os.path.join(tmp, "part_%03d.mp3")], capture_output=True, text=True)
        try:
            os.remove(src)  # libère le disque tout de suite
        except OSError:
            pass
        parts = sorted(glob.glob(os.path.join(tmp, "part_*.mp3")))
        if r.returncode != 0 or not parts:
            raise RuntimeError("Impossible de lire le son de ce fichier. Vérifie que c'est bien un audio ou une vidéo.")
        job["parts"] = len(parts)
        texts = []
        for i, p in enumerate(parts, 1):
            item["msg"] = f"Transcription IA · partie {i}/{len(parts)}"
            job["part"] = i - 1
            t = groq_transcribe(p, job["lang"])
            if t:
                texts.append(t)
            job["part"] = i
        text = " ".join(texts).strip()
        if not text:
            item["status"], item["msg"] = "empty", "Aucune parole détectée dans ce fichier."
            raise RuntimeError("Aucune parole détectée dans ce fichier.")
        item.update(text=text, status="done", msg="", method="IA")
        safe = re.sub(r"[^\w-]+", "_", os.path.splitext(job["source_name"])[0])[:40].strip("_") or "transcription"
        job["filename"] = f"Transcription_{safe}.docx"
        job["file"] = os.path.join(BASE, job["id"] + ".docx")
        build_docx(job, job["file"])
        job["phase"] = "done"
        print(f"[fichier {job['id']}] terminé : {len(text)} caractères", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e))
        print(f"[fichier {job['id']}] erreur : {msg[:200]}", flush=True)
        if item["status"] == "working":
            item["status"], item["msg"] = "error", msg[:200]
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        job["finished"] = time.time()


@app.post("/api/file")
def upload_file():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée : la transcription IA est impossible."), 400
    cleanup()
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify(error="Choisis un fichier audio ou vidéo."), 400
    jid = uuid.uuid4().hex[:12]
    tmp = tempfile.mkdtemp(dir=BASE)
    ext = os.path.splitext(f.filename)[1][:10] or ".bin"
    src = os.path.join(tmp, "input" + ext)
    f.save(src)
    name = os.path.basename(f.filename)[:120]
    job = {"id": jid, "platform": "file", "source": name, "url": "", "limit": 1, "sort": "",
           "lang": (request.form.get("lang") or "").strip()[:5], "phase": "queued", "error": "",
           "source_name": name, "created": time.time(), "part": 0, "parts": 0, "duration": 0,
           "items": [{"n": 1, "url": "", "title": name, "status": "pending", "msg": "En attente",
                      "method": "", "text": ""}]}
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_file_job, args=(job, src), daemon=True).start()
    return jsonify(job_id=jid)


# ------------------------------------------------ téléchargement de vidéos TikTok
def safe_name(t, n=60):
    t = re.sub(r"#\S+", "", t or "")
    t = re.sub(r'[\\/:*?"<>|\n\r\t]+', " ", t)
    return re.sub(r"\s+", " ", t).strip()[:n].strip(" .") or "video"


def run_download_job(job):
    print(f"[téléchargement {job['id']}] {job['url']} (max {job['limit'] or 'toutes'})", flush=True)
    tmp = tempfile.mkdtemp(dir=BASE)
    zpath = os.path.join(BASE, job["id"] + ".zip")
    try:
        job["phase"] = "listing"
        name, vids = list_videos("tiktok", job["url"], job["limit"], job["sort"])
        if not vids:
            raise RuntimeError("Aucune vidéo trouvée sur ce compte.")
        job["source_name"] = name
        job["items"] = [{"n": i + 1, "url": v["url"], "title": v["title"], "status": "pending", "msg": "",
                         "method": "", "text": "", "size": 0, "arc": ""} for i, v in enumerate(vids)]
        job["phase"] = "transcribing"
        width = len(str(len(vids)))
        for it in job["items"]:
            if shutil.disk_usage(BASE).free < 400 * 1024 ** 2:
                it["status"], it["msg"] = "error", "Serveur plein : télécharge ce lot puis relance la suite."
                continue
            it["status"], it["msg"] = "working", "Téléchargement…"
            d = tempfile.mkdtemp(dir=tmp)
            try:
                # formats sans filigrane uniquement (TikTok marque « watermarked » les autres)
                opts = ydl_opts("tiktok", outtmpl=os.path.join(d, "v.%(ext)s"),
                                format="best[format_note!*=?atermark][vcodec!=?none][acodec!=?none]/"
                                       "best[format_note!*=?atermark]/best",
                                format_sort=["vcodec:h264"])  # H.264 : lisible partout (PC, CapCut, téléphone)
                with yt_dlp.YoutubeDL(opts) as y:
                    info = y.extract_info(it["url"], download=True)
                files = [f for f in glob.glob(os.path.join(d, "v.*")) if not f.endswith(".part")]
                if not files:
                    raise RuntimeError("Pas de vidéo (c'est peut-être un diaporama photo).")
                it["title"] = info.get("title") or info.get("description") or it["title"]
                ext = os.path.splitext(files[0])[1] or ".mp4"
                arc = f"{str(it['n']).zfill(width)} - {safe_name(it['title'])}{ext}"
                with zipfile.ZipFile(zpath, "a", zipfile.ZIP_STORED, allowZip64=True) as z:
                    z.write(files[0], arc)
                wm = "atermark" in (info.get("format_note") or "")
                it.update(status="done", msg="", size=os.path.getsize(files[0]), arc=arc,
                          method="avec filigrane" if wm else "sans filigrane")
                job["zip_size"] = os.path.getsize(zpath)
            except Exception as e:
                msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
                if "photo" in msg.lower() or "slideshow" in msg.lower() or "requested format" in msg.lower():
                    msg = "Diaporama photo ou format indisponible : ignoré."
                it["status"], it["msg"] = "error", msg[:200]
            finally:
                shutil.rmtree(d, ignore_errors=True)
        ok = sum(i["status"] == "done" for i in job["items"])
        if not ok:
            raise RuntimeError(next((i["msg"] for i in job["items"] if i["msg"]), "Aucune vidéo n'a pu être téléchargée."))
        job["file"] = zpath
        job["filename"] = f"TikTok_{safe_name(name, 40).replace(' ', '_')}_{ok}_videos.zip"
        job["phase"] = "done"
        print(f"[téléchargement {job['id']}] terminé : {ok}/{len(job['items'])} vidéos, "
              f"{job.get('zip_size', 0) // 1024 ** 2} Mo", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        print(f"[téléchargement {job['id']}] erreur : {msg[:200]}", flush=True)
        job["phase"], job["error"] = "error", msg[:300]
        if not job.get("file") and os.path.exists(zpath):
            os.remove(zpath)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        job["finished"] = time.time()


@app.post("/api/download")
def start_download():
    if not authed():
        return jsonify(error="Non connecté"), 401
    cleanup()
    d = request.get_json(force=True)
    raw = (d.get("source") or "").strip()
    if not raw:
        return jsonify(error="Indique un compte TikTok ou un lien."), 400
    if any(j["platform"] == "download" and j["phase"] in ("queued", "listing", "transcribing") for j in JOBS.values()):
        return jsonify(error="Un téléchargement est déjà en cours. Attends qu'il se termine."), 409
    try:
        limit = int(d.get("limit") or 0)
    except ValueError:
        limit = 0
    job = {"id": uuid.uuid4().hex[:12], "platform": "download", "source": raw,
           "url": normalize_source("tiktok", raw, None), "limit": max(0, min(limit, 1000)),
           "sort": "popular" if d.get("sort") == "popular" else "recent", "lang": "",
           "phase": "queued", "items": [], "source_name": raw, "error": "", "created": time.time(), "zip_size": 0}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_download_job, args=(job,), daemon=True).start()
    return jsonify(job_id=job["id"])


# ------------------------------------------------ photos / médias d'un post (X, TikTok)
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/126.0.0.0 Safari/537.36")


def http_get(url, **kw):
    h = {"User-Agent": UA, "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8"}
    h.update(kw.pop("headers", {}))
    return requests.get(url, headers=h, timeout=kw.pop("timeout", 30), **kw)


def tw_orig(u):
    """pbs.twimg.com/media/XXX.jpg → version d'origine (pleine qualité)."""
    m = re.match(r"(https://pbs\.twimg\.com/media/[^.?]+)(?:\.(\w+))?", u or "")
    if not m:
        return u
    ext = m.group(2) or (re.search(r"format=(\w+)", u).group(1) if "format=" in u else "jpg")
    return f"{m.group(1)}?format={ext}&name=orig"


def extract_twitter(url):
    m = re.search(r"/status(?:es)?/(\d+)", url)
    if not m:
        raise RuntimeError("Ce lien X/Twitter ne contient pas de numéro de post.")
    tid, errors = m.group(1), []
    # 1) fxtwitter
    try:
        t = http_get(f"https://api.fxtwitter.com/status/{tid}").json()["tweet"]
        media = (t.get("media") or {})
        out = [{"kind": "photo", "url": tw_orig(p["url"])} for p in media.get("photos") or []]
        out += [{"kind": "video", "url": v["url"]} for v in media.get("videos") or []]
        if out:
            return (t.get("author") or {}).get("screen_name", ""), t.get("text", ""), out
    except Exception as e:
        errors.append(f"fx {e}")
    # 2) vxtwitter
    try:
        t = http_get(f"https://api.vxtwitter.com/Twitter/status/{tid}").json()
        out = []
        for x in t.get("media_extended") or []:
            if x.get("type") == "image":
                out.append({"kind": "photo", "url": tw_orig(x["url"])})
            elif x.get("type") in ("video", "gif"):
                out.append({"kind": "video", "url": x["url"]})
        if out:
            return t.get("user_screen_name", ""), t.get("text", ""), out
    except Exception as e:
        errors.append(f"vx {e}")
    # 3) syndication officielle
    try:
        t = http_get(f"https://cdn.syndication.twimg.com/tweet-result?id={tid}&lang=fr&token=a").json()
        out = []
        for x in t.get("mediaDetails") or []:
            if x.get("type") == "photo":
                out.append({"kind": "photo", "url": tw_orig(x["media_url_https"])})
            else:
                vs = [v for v in (x.get("video_info") or {}).get("variants", []) if v.get("content_type") == "video/mp4"]
                if vs:
                    out.append({"kind": "video", "url": max(vs, key=lambda v: v.get("bitrate", 0))["url"]})
        if out:
            return (t.get("user") or {}).get("screen_name", ""), t.get("text", ""), out
    except Exception as e:
        errors.append(f"syn {e}")
    print(f"[médias] X {tid} : rien trouvé ({'; '.join(errors)[:300]})", flush=True)
    raise RuntimeError("Aucune photo ni vidéo trouvée dans ce post (post supprimé, privé ou réservé aux abonnés ?).")


def pick_img(urls):
    urls = [u for u in urls or [] if u]

    def rank(u):
        for i, pat in enumerate((r"\.jpe?g|format=jpe?g", r"\.png", r"\.webp")):
            if re.search(pat, u, re.I):
                return i
        return 5 if re.search(r"\.hei[cf]|\.avif", u, re.I) else 4
    return min(urls, key=rank) if urls else None


def find_key(obj, key, depth=0):
    """Cherche récursivement un dict qui contient `key` (structure TikTok changeante)."""
    if depth > 12:
        return None
    if isinstance(obj, dict):
        if key in obj and obj[key]:
            return obj
        vals = obj.values()
    elif isinstance(obj, list):
        vals = obj
    else:
        return None
    for v in vals:
        r = find_key(v, key, depth + 1)
        if r is not None:
            return r
    return None


def tt_item_to_media(item):
    author = (item.get("author") or {})
    author = author.get("uniqueId") or author.get("unique_id") or "" if isinstance(author, dict) else str(author)
    desc = item.get("desc") or item.get("title") or ""
    imgs = (item.get("imagePost") or item.get("image_post_info") or {}).get("images") or []
    out = []
    for i in imgs:
        urls = ((i.get("imageURL") or i.get("display_image") or {}).get("urlList")
                or (i.get("display_image") or {}).get("url_list") or [])
        u = pick_img(urls)
        if u:
            out.append({"kind": "photo", "url": u})
    if out:
        music = (item.get("music") or {})
        music = music.get("playUrl") or ((music.get("play_url") or {}).get("url_list") or [None])[0]
        if music:
            out.append({"kind": "audio", "url": music})
    return author, desc, out


def extract_tiktok(url):
    errors = []
    sess = requests.Session()
    sess.headers.update({"User-Agent": UA, "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8",
                         "Referer": "https://www.tiktok.com/"})
    # 1) résoudre les liens courts (vt.tiktok.com, vm.tiktok.com)
    try:
        r = sess.get(url, timeout=30, allow_redirects=True)
        url = r.url.split("?")[0]
    except Exception as e:
        errors.append(f"résolution {e}")
        r = None
    m = re.search(r"/(?:photo|video)/(\d+)", url)
    pid = m.group(1) if m else None
    is_photo = "/photo/" in url
    pages = [(url, r)]
    if pid:
        pages.append((url.replace("/photo/", "/video/"), None))
    # 2) données intégrées à la page (lien d'origine, puis variante /video/)
    for u, resp in pages:
        try:
            resp = resp if resp is not None and resp.url.split("?")[0] == u else sess.get(u, timeout=30)
            mm = re.search(r'<script[^>]+id="__UNIVERSAL_DATA_FOR_REHYDRATION__"[^>]*>(.*?)</script>', resp.text, re.S)
            if not mm:
                errors.append(f"page {u[-30:]} : {resp.status_code}, {len(resp.text)} o, pas de données")
                continue
            data = json.loads(mm.group(1))
            holder = find_key(data, "imagePost") or find_key(data, "itemStruct")
            item = holder.get("itemStruct", holder) if holder else None
            if item:
                author, desc, out = tt_item_to_media(item)
                if out:
                    print(f"[médias] TikTok via page ({len(out)} fichiers)", flush=True)
                    return author, desc, out
                if item.get("video") and not is_photo:
                    return author, desc, [{"kind": "ytdlp", "url": url}]
            scope = data.get("__DEFAULT_SCOPE__", {})
            st = [(k, (v or {}).get("statusCode")) for k, v in scope.items() if isinstance(v, dict) and "statusCode" in v]
            errors.append(f"page {u[-30:]} : clés {list(scope)[:6]} statuts {st[:3]}")
        except Exception as e:
            errors.append(f"page {u[-30:]} : {type(e).__name__} {str(e)[:80]}")
    # 3) API web de TikTok (avec les cookies de la session)
    if pid:
        try:
            j = sess.get("https://www.tiktok.com/api/item/detail/",
                         params={"itemId": pid, "aid": "1988", "app_language": "fr"}, timeout=30)
            data = j.json() if j.text.strip() else {}
            holder = find_key(data, "imagePost") or find_key(data, "itemStruct")
            item = holder.get("itemStruct", holder) if holder else None
            if item:
                author, desc, out = tt_item_to_media(item)
                if out:
                    print(f"[médias] TikTok via API web ({len(out)} fichiers)", flush=True)
                    return author, desc, out
            errors.append(f"api : {j.status_code}, {len(j.text)} o, statut {data.get('statusCode')}")
        except Exception as e:
            errors.append(f"api : {type(e).__name__} {str(e)[:80]}")
    # 4) services de secours
    full = url if not pid else f"https://www.tiktok.com/@i/{'photo' if is_photo else 'video'}/{pid}"
    for name, call in (
        ("tikwm", lambda: requests.post("https://www.tikwm.com/api/", headers={"User-Agent": UA},
                                        data={"url": full, "hd": "1", "web": "1"}, timeout=30)),
        ("tiklydown", lambda: http_get("https://api.tiklydown.eu.org/api/download", params={"url": full})),
    ):
        try:
            resp = call()
            d = resp.json()
            d = d.get("data", d) if isinstance(d, dict) else {}
            imgs = d.get("images") or []
            urls = [(x if isinstance(x, str) else x.get("url")) for x in imgs]
            urls = [("https://www.tikwm.com" + u) if u and u.startswith("/") else u for u in urls if u]
            if urls:
                out = [{"kind": "photo", "url": u} for u in urls]
                music = d.get("music")
                music = music if isinstance(music, str) else (music or {}).get("play_url")
                if music:
                    out.append({"kind": "audio", "url": ("https://www.tikwm.com" + music) if music.startswith("/") else music})
                a = d.get("author") or {}
                print(f"[médias] TikTok via {name} ({len(out)} fichiers)", flush=True)
                return (a.get("unique_id") or a.get("unique_id") or "") if isinstance(a, dict) else "", d.get("title", ""), out
            errors.append(f"{name} : {resp.status_code}, pas d'images ({str(d)[:80]})")
        except Exception as e:
            errors.append(f"{name} : {type(e).__name__} {str(e)[:60]}")
    print(f"[médias] TikTok {url} : rien trouvé | " + " | ".join(errors)[:1500], flush=True)
    if is_photo:
        raise RuntimeError("TikTok n'a pas voulu donner les photos de ce post. Réessaie dans une minute ; "
                           "si ça bloque encore, préviens Claude.")
    return "", "", [{"kind": "ytdlp", "url": url.replace("/photo/", "/video/")}]


def extract_post(url):
    host = re.sub(r"^www\.|^m\.|^mobile\.", "", requests.utils.urlparse(url).netloc.lower())
    if host in ("x.com", "twitter.com", "fxtwitter.com", "vxtwitter.com", "fixupx.com", "t.co"):
        if host == "t.co":
            url = http_get(url, allow_redirects=True).url
        return "x", *extract_twitter(url)
    if host.endswith("tiktok.com"):
        return "tiktok", *extract_tiktok(url)
    return "autre", "", "", [{"kind": "ytdlp", "url": url}]


EXT = {"image/jpeg": ".jpg", "image/png": ".png", "image/webp": ".webp", "image/heic": ".heic",
       "image/heif": ".heic", "image/avif": ".avif",
       "video/mp4": ".mp4", "audio/mpeg": ".mp3", "audio/mp4": ".m4a", "audio/x-m4a": ".m4a"}


def fetch_media(it, d, referer):
    if it["kind"] == "ytdlp":
        opts = ydl_opts("tiktok" if "tiktok" in it["url"] else "other", outtmpl=os.path.join(d, f"{it['n']:02d}.%(ext)s"),
                        format="best[format_note!*=?atermark][vcodec!=?none][acodec!=?none]/best[format_note!*=?atermark]/best",
                        format_sort=["vcodec:h264"])
        with yt_dlp.YoutubeDL(opts) as y:
            y.extract_info(it["url"], download=True)
        files = [f for f in glob.glob(os.path.join(d, f"{it['n']:02d}.*")) if not f.endswith(".part")]
        if not files:
            raise RuntimeError("Aucun média téléchargeable à ce lien.")
        it["kind"] = "video"
        return files[0]
    with http_get(it["url"], headers={"Referer": referer}, stream=True, timeout=120) as r:
        r.raise_for_status()
        ctype = r.headers.get("content-type", "").split(";")[0].strip()
        ext = EXT.get(ctype) or os.path.splitext(requests.utils.urlparse(it["url"]).path)[1][:5] or \
            {"photo": ".jpg", "video": ".mp4", "audio": ".mp3"}[it["kind"]]
        path = os.path.join(d, f"{it['n']:02d}{ext}")
        with open(path, "wb") as f:
            for chunk in r.iter_content(256 * 1024):
                f.write(chunk)
    if it["kind"] == "photo":
        path = to_jpeg(path)
    return path


def img_kind(path):
    with open(path, "rb") as f:
        h = f.read(32)
    if h[:3] == b"\xff\xd8\xff":
        return "jpeg"
    if h[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if h[:4] == b"RIFF" and h[8:12] == b"WEBP":
        return "webp"
    if h[4:8] == b"ftyp":
        return "avif" if b"avi" in h[8:32] else "heic"
    return "autre"


def to_jpeg(path):
    """Photos en JPEG pleine taille : visibles dans tous les navigateurs et dans la galerie."""
    kind = img_kind(path)
    if kind in ("jpeg", "png"):
        good = os.path.splitext(path)[0] + (".jpg" if kind == "jpeg" else ".png")
        if good != path:
            os.replace(path, good)
        return good
    try:
        from PIL import Image
        try:
            import pillow_heif
            pillow_heif.register_heif_opener()
            if hasattr(pillow_heif, "register_avif_opener"):
                pillow_heif.register_avif_opener()
        except Exception:
            pass
        jpg = os.path.splitext(path)[0] + ".jpg"
        Image.open(path).convert("RGB").save(jpg, "JPEG", quality=95, subsampling=0)
        if jpg != path:
            os.remove(path)
        return jpg
    except Exception as e:
        print(f"[médias] conversion impossible ({kind}) : {e}", flush=True)
        return path


def run_media_job(job):
    print(f"[médias {job['id']}] {job['url']}", flush=True)
    d = os.path.join(BASE, "m_" + job["id"])
    os.makedirs(d, exist_ok=True)
    job["dir"] = d
    try:
        job["phase"] = "listing"
        site, author, text, media = extract_post(job["url"])
        job["site"] = site
        job["source_name"] = ("@" + author if author else "Post") + (f" · {re.sub(chr(10), ' ', text)[:60]}" if text else "")
        labels = {"photo": "Photo", "video": "Vidéo", "audio": "Musique", "ytdlp": "Vidéo"}
        job["items"] = [{"n": i + 1, "url": m["url"], "kind": m["kind"], "title": f"{labels[m['kind']]} {i + 1}",
                         "status": "pending", "msg": "", "method": "", "text": "", "size": 0, "name": ""}
                        for i, m in enumerate(media)]
        job["phase"] = "transcribing"
        referer = "https://www.tiktok.com/" if site == "tiktok" else "https://x.com/"
        base = re.sub(r"[^\w-]+", "_", author or site)[:30] or "post"
        for it in job["items"]:
            it["status"], it["msg"] = "working", "Téléchargement…"
            try:
                path = fetch_media(it, d, referer)
                it["title"] = f"{labels[it['kind']]} {it['n']}"
                it["name"] = f"{base}_{it['n']:02d}{os.path.splitext(path)[1]}"
                it.update(path=path, size=os.path.getsize(path), status="done", msg="",
                          method="qualité d'origine" if it["kind"] == "photo" else "")
            except Exception as e:
                msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
                it["status"], it["msg"] = "error", msg[:200]
        done = [i for i in job["items"] if i["status"] == "done"]
        if not done:
            raise RuntimeError(job["items"][0]["msg"] if job["items"] else "Rien à télécharger.")
        job["file"] = os.path.join(BASE, job["id"] + ".zip")
        with zipfile.ZipFile(job["file"], "w", zipfile.ZIP_STORED) as z:
            for it in done:
                z.write(it["path"], it["name"])
        job["filename"] = f"{base}_{len(done)}_medias.zip"
        job["zip_size"] = os.path.getsize(job["file"])
        job["phase"] = "done"
        print(f"[médias {job['id']}] terminé : {len(done)} fichiers ({site})", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        if "Unsupported URL" in msg:
            msg = "Lien non pris en charge. Colle un lien de post X/Twitter ou TikTok."
        print(f"[médias {job['id']}] erreur : {msg[:200]}", flush=True)
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        job["finished"] = time.time()


YT_VIDEO_RX = re.compile(r"(?:youtube\.com/(?:watch\?(?:[^ ]*&)?v=|shorts/|live/|embed/)|youtu\.be/)([A-Za-z0-9_-]{11})")


def yt_thumb_get(url):
    """Télécharge une image YouTube (direct, puis par le tunnel si YouTube refuse le serveur)."""
    for proxy in ([None] + ([WARP["proxy"].replace("socks5://", "socks5h://")] if WARP["proxy"] else [])):
        try:
            r = requests.get(url, timeout=20, headers={"User-Agent": SOCIAL.UA},
                             proxies={"https": proxy, "http": proxy} if proxy else None)
            if r.status_code == 200 and r.headers.get("content-type", "").startswith("image") and len(r.content) > 2000:
                return r.content
            if r.status_code == 404:
                return None
        except requests.RequestException:
            continue
    return None


def run_ytthumbs_job(job):
    """Miniatures YouTube en masse : plusieurs liens de vidéos, une chaîne ou une playlist."""
    text = job["text"]
    print(f"[miniatures-yt {job['id']}] {text[:120]}", flush=True)
    d = os.path.join(BASE, "m_" + job["id"])
    os.makedirs(d, exist_ok=True)
    job["dir"] = d
    try:
        job["phase"] = "listing"
        vids, seen, names = [], set(), []
        tokens = re.findall(r"https?://\S+|@[\w.-]+", text)
        for t in tokens:
            m = YT_VIDEO_RX.search(t)
            if m:
                if m.group(1) not in seen:
                    seen.add(m.group(1))
                    vids.append({"id": m.group(1), "title": ""})
                continue
            if not (t.startswith("@") or re.search(r"youtu\.?be", t)):
                continue
            src = normalize_source("youtube", t, "shorts" if "/shorts" in t else "videos")
            job["source_name"] = "Recherche des vidéos de la chaîne…"
            name, lst = list_videos("youtube", src, job["limit"], job["sort"])
            names.append(name)
            for v in lst:
                mm = YT_VIDEO_RX.search(v["url"]) or re.search(r"([A-Za-z0-9_-]{11})$", v["url"])
                if mm and mm.group(1) not in seen:
                    seen.add(mm.group(1))
                    vids.append({"id": mm.group(1), "title": v.get("title") or ""})
        if not vids:
            raise RuntimeError("Aucune vidéo YouTube trouvée. Colle des liens de vidéos YouTube, ou le lien d'une chaîne.")
        vids = vids[:1000]
        job["source_name"] = (names[0] if len(names) == 1 else "Miniatures YouTube") + f" · {len(vids)} vidéos"
        job["items"] = [{"n": i + 1, "url": v["id"], "kind": "photo", "title": v["title"] or f"Vidéo {i + 1}",
                         "status": "pending", "msg": "", "method": "", "text": "", "size": 0, "name": ""}
                        for i, v in enumerate(vids)]
        job["phase"] = "transcribing"

        def one(it):
            it["status"], it["msg"] = "working", "Téléchargement…"
            vid = it["url"]
            if it["title"].startswith("Vidéo ") and re.fullmatch(r"Vidéo \d+", it["title"]):
                try:  # titre de la vidéo (pour nommer le fichier)
                    px = WARP["proxy"].replace("socks5://", "socks5h://") if WARP["proxy"] else None
                    o = requests.get("https://www.youtube.com/oembed", params={
                        "url": f"https://www.youtube.com/watch?v={vid}", "format": "json"}, timeout=15,
                        proxies={"https": px} if px else None).json()
                    it["title"] = o.get("title") or it["title"]
                except Exception:
                    pass
            for q, label in (("maxresdefault", "HD 1280×720"), ("sddefault", "640×480"), ("hqdefault", "480×360")):
                data = yt_thumb_get(f"https://i.ytimg.com/vi/{vid}/{q}.jpg")
                if data:
                    break
            if not data:
                it["status"], it["msg"] = "error", "Miniature introuvable (vidéo supprimée ou privée ?)"
                return
            path = os.path.join(d, f"{it['n']:04d}.jpg")
            with open(path, "wb") as f:
                f.write(data)
            try:
                with Image.open(path) as im:
                    label = f"{im.width}×{im.height}"
            except Exception:
                pass
            it["name"] = f"{it['n']:03d} - {safe_name(it['title'], 70)}.jpg"
            it.update(path=path, size=len(data), status="done", msg="", method=label)

        with ThreadPoolExecutor(max_workers=6) as ex:
            list(ex.map(one, job["items"]))
        done = [i for i in job["items"] if i["status"] == "done"]
        if not done:
            raise RuntimeError(job["items"][0]["msg"] if job["items"] else "Rien à télécharger.")
        job["file"] = os.path.join(BASE, job["id"] + ".zip")
        with zipfile.ZipFile(job["file"], "w", zipfile.ZIP_STORED) as z:
            for it in done:
                z.write(it["path"], it["name"])
        base = safe_name(names[0] if len(names) == 1 else "miniatures_youtube", 40).replace(" ", "_")
        job["filename"] = f"{base}_{len(done)}_miniatures.zip"
        job["zip_size"] = os.path.getsize(job["file"])
        job["site"] = "youtube"
        job["phase"] = "done"
        print(f"[miniatures-yt {job['id']}] terminé : {len(done)}/{len(job['items'])}", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        print(f"[miniatures-yt {job['id']}] erreur : {msg[:200]}", flush=True)
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        job["finished"] = time.time()


@app.post("/api/media")
def start_media():
    if not authed():
        return jsonify(error="Non connecté"), 401
    cleanup()
    d = request.get_json(force=True) or {}
    url = (d.get("url") or "").strip()
    if re.search(r"youtu\.?be|^@[\w.-]+$", url):  # miniatures YouTube (une ou plusieurs vidéos, ou une chaîne)
        try:
            limit = max(0, min(int(d.get("limit") or 0), 1000))
        except (TypeError, ValueError):
            limit = 0
        job = {"id": uuid.uuid4().hex[:12], "platform": "media", "source": url[:300], "url": url[:300],
               "text": url[:20000], "limit": limit, "sort": "popular" if d.get("sort") == "popular" else "recent",
               "lang": "", "phase": "queued", "items": [], "source_name": "Miniatures YouTube", "error": "",
               "created": time.time(), "zip_size": 0}
        with LOCK:
            JOBS[job["id"]] = job
        threading.Thread(target=run_ytthumbs_job, args=(job,), daemon=True).start()
        return jsonify(job_id=job["id"])
    m = re.search(r"https?://\S+", url)
    if not m:
        return jsonify(error="Colle le lien complet du post (il commence par https://)."), 400
    job = {"id": uuid.uuid4().hex[:12], "platform": "media", "source": m.group(0), "url": m.group(0),
           "limit": 0, "sort": "", "lang": "", "phase": "queued", "items": [], "source_name": "Post",
           "error": "", "created": time.time(), "zip_size": 0}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_media_job, args=(job,), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.get("/api/job/<jid>/m/<int:n>")
def job_media(jid, n):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    it = next((i for i in (j or {}).get("items", []) if i["n"] == n and i["status"] == "done"), None)
    if not it or not os.path.exists(it.get("path", "")):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance.", 404
    return send_file(it["path"], as_attachment=request.args.get("dl") == "1", download_name=it["name"], max_age=3600)


@app.get("/api/job/<jid>/zipsel")
def job_zip_selection(jid):
    """ZIP des seules images cochées (?n=1,4,7)."""
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid) or {}
    want = {int(x) for x in re.findall(r"\d+", request.args.get("n", ""))}
    its = [i for i in j.get("items", []) if i["n"] in want and i["status"] == "done" and os.path.exists(i.get("path", ""))]
    if not its:
        return "Rien de coché, ou le serveur a redémarré (relance).", 404
    z = os.path.join(BASE, f"{jid}_sel_{uuid.uuid4().hex[:6]}.zip")
    with zipfile.ZipFile(z, "w", zipfile.ZIP_STORED) as zf:
        for it in its:
            zf.write(it["path"], it["name"])
    base = (j.get("filename") or "selection.zip").rsplit("_", 2)[0]
    return send_file(z, as_attachment=True, download_name=f"{base}_{len(its)}_choisies.zip", mimetype="application/zip")


@app.get("/api/job/<jid>/zip")
def job_zip(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    if not j or j.get("phase") != "done" or not os.path.exists(j.get("file", "")):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance le téléchargement.", 404
    return send_file(j["file"], as_attachment=True, download_name=j["filename"], mimetype="application/zip")


@app.get("/api/job/<jid>/video/<int:n>")
def job_video(jid, n):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    if not j or j.get("phase") != "done" or not os.path.exists(j.get("file", "")):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance le téléchargement.", 404
    it = next((i for i in j["items"] if i["n"] == n and i["status"] == "done"), None)
    if not it:
        return "Vidéo introuvable", 404
    z = zipfile.ZipFile(j["file"])
    return send_file(z.open(it["arc"]), as_attachment=True, download_name=it["arc"],
                     mimetype="video/mp4", max_age=0)


def media_duration(path):
    try:
        out = subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration",
                              "-of", "default=nw=1:nk=1", path], capture_output=True, text=True, timeout=60)
        return float(out.stdout.strip() or 0)
    except Exception:
        return 0.0


def ff(args, timeout=300):
    r = subprocess.run(["ffmpeg", "-hide_banner", "-loglevel", "error", "-y"] + args,
                       capture_output=True, text=True, timeout=timeout)
    if r.returncode != 0:
        raise RuntimeError("Conversion impossible : " + (r.stderr.strip().splitlines() or ["erreur ffmpeg"])[-1][:150])


# ------------------------------------------------ Miniatures
import base64
import io
import thumb as TH
from PIL import Image

VISION_MODELS = [m.strip() for m in os.environ.get(
    "GROQ_VISION_MODELS", "qwen/qwen3.8-27b,meta-llama/llama-4-scout-17b-16e-instruct").split(",") if m.strip()]


def cf_ready():
    return bool(CF_TOKEN and re.fullmatch(r"[0-9a-f]{32}", CF_ACCOUNT or ""))


def vision_json(img_path, prompt):
    """Fait « regarder » une image à l'IA (Groq, puis Gemini) et renvoie un JSON."""
    im = Image.open(img_path).convert("RGB")
    im.thumbnail((1024, 1024))
    b = io.BytesIO()
    im.save(b, "JPEG", quality=88)
    b64 = base64.b64encode(b.getvalue()).decode()
    for model in VISION_MODELS:
        try:
            r = requests.post("https://api.groq.com/openai/v1/chat/completions",
                              headers={"Authorization": f"Bearer {GROQ_KEY}"},
                              json={"model": model, "temperature": 0.3, "max_tokens": 1500,
                                    "response_format": {"type": "json_object"},
                                    "messages": [{"role": "user", "content": [
                                        {"type": "text", "text": prompt},
                                        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64}"}}]}]},
                              timeout=90)
            if r.status_code == 200:
                return parse_json_obj(r.json()["choices"][0]["message"]["content"])
            print(f"[miniature] vision {model} : {r.status_code} {r.text[:120]}", flush=True)
        except Exception as e:
            print(f"[miniature] vision {model} : {str(e)[:120]}", flush=True)
    if GEMINI_KEY:
        for model in GEMINI_TEXT_MODELS[:2]:
            try:
                r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                                  headers={"x-goog-api-key": GEMINI_KEY}, timeout=120,
                                  json={"contents": [{"role": "user", "parts": [
                                      {"text": prompt}, {"inline_data": {"mime_type": "image/jpeg", "data": b64}}]}],
                                        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.3}})
                if r.status_code == 200:
                    parts = r.json()["candidates"][0]["content"]["parts"]
                    return parse_json_obj("".join(p.get("text", "") for p in parts if not p.get("thought")))
            except Exception as e:
                print(f"[miniature] vision Gemini : {str(e)[:120]}", flush=True)
    return {}


def thumb_analyse_ref(path):
    keys = ", ".join(TH.STYLES)
    return vision_json(path, (
        "Tu es directeur artistique YouTube. Analyse cette miniature et décris COMMENT elle est construite pour que "
        "je puisse en créer une nouvelle dans le même esprit (sans la copier). Réponds en JSON : "
        '{"scene_en": "description en anglais du décor, du cadrage, de la lumière, des couleurs, des objets et de '
        'la composition, SANS décrire le texte ni l\'identité des personnes (60 mots max)", '
        f'"style": "le plus proche parmi : {keys}", '
        '"emotion": "choc|colere|peur|serieux|joie|mystere|triste|confiant", '
        '"position_texte": "left|right|top|bottom", "couleur_texte": "#RRGGBB", "couleur_accent": "#RRGGBB", '
        '"police": "impact|bebas|montserrat|archivo|gothic|unbounded|cinzel|serif|poppins|rond", '
        '"fleche": true/false, "cercle": true/false, "nb_mots_texte": 3, '
        '"pourquoi_ca_marche": "1 phrase en français"}'))


def doc_text(path):
    """Texte d'un script importé : PDF, Word, TXT, SRT…"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        try:
            from pypdf import PdfReader
            return "\n".join((p.extract_text() or "") for p in PdfReader(path).pages[:60])
        except Exception:
            return ""
    if ext in (".docx", ".docm"):
        try:
            d = Document(path)
            parts = [p.text for p in d.paragraphs]
            for t in d.tables:
                for row in t.rows:
                    parts += [c.text for c in row.cells]
            return "\n".join(parts)
        except Exception:
            return ""
    try:
        raw = open(path, "rb").read()
        txt = raw.decode("utf-8", errors="ignore")
        if ext in (".srt", ".vtt"):  # on enlève numéros et minutages des sous-titres
            txt = "\n".join(l for l in txt.splitlines()
                            if l.strip() and not re.match(r"^(\d+|WEBVTT|[\d:.,]+ --> [\d:.,]+.*)$", l.strip()))
        return txt
    except Exception:
        return ""


def thumb_transcribe(job, src):
    """Transcrit l'audio de la vidéo (les 30 premières minutes suffisent pour une miniature)."""
    tmp = os.path.join(job["dir"], "audio")
    os.makedirs(tmp, exist_ok=True)
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", src, "-vn", "-ac", "1", "-ar", "16000", "-b:a", "32k",
                    "-t", "1800", "-f", "segment", "-segment_time", "600", os.path.join(tmp, "part_%03d.mp3")],
                   capture_output=True, text=True)
    parts = sorted(glob.glob(os.path.join(tmp, "part_*.mp3")))
    if not parts:
        raise RuntimeError("Impossible de lire le son de ce fichier. Vérifie que c'est bien un audio ou une vidéo.")
    texts = []
    for i, p in enumerate(parts, 1):
        job["step"] = f"Écoute de ta vidéo · partie {i}/{len(parts)}…"
        t = groq_transcribe(p, "")
        if t:
            texts.append(t)
    shutil.rmtree(tmp, ignore_errors=True)
    try:
        os.remove(src)
    except OSError:
        pass
    return " ".join(texts).strip()


def thumb_brief(job, script):
    """Lit le script comme un stratège YouTube : l'angle qui fait cliquer, les mots, l'émotion, la scène."""
    s = re.sub(r"\s+", " ", script).strip()
    if len(s) > 14000:  # début (l'accroche) + extraits répartis dans toute la vidéo
        step = (len(s) - 6000) // 8
        s = s[:6000] + " […] " + " […] ".join(s[6000 + k * step: 6000 + k * step + 900] for k in range(8))
    keys = ", ".join(TH.STYLES)
    o = job["opts"]
    prompt = (
        "Tu es le meilleur stratège de miniatures YouTube (niveau MrBeast, Veritasium, Ali Abdaal) et tu connais "
        "parfaitement le public africain francophone. Voici le script (ou la transcription) d'une vidéo.\n"
        f"Niche indiquée : {o.get('niche') or 'à deviner'}. Sujet indiqué : {o.get('sujet') or 'à deviner'}.\n\n"
        f"SCRIPT :\n{s}\n\n"
        "Trouve ce qui fera cliquer : le moment le plus fort, la promesse, le mystère, le conflit, le chiffre "
        "choquant, la transformation. La miniature doit COMPLÉTER le titre, créer une question dans la tête, "
        "jamais résumer toute la vidéo ni mentir sur son contenu.\n"
        "Réponds en JSON :\n"
        "{\"resume\": \"la vidéo en 1 phrase\", \"angle\": \"l'angle le plus cliquable et pourquoi (1 phrase)\", "
        "\"textes\": [\"5 propositions de texte de miniature, 2 à 5 mots, en français, percutantes, différentes "
        "(choc, question, chiffre, mystère, avant/après), sans point final\"], "
        "\"mots_forts\": [\"pour chaque texte, le ou les 1-2 mots à mettre en couleur\"], "
        "\"badge\": \"étiquette courte optionnelle (ex. HISTOIRE VRAIE) ou vide\", "
        f"\"style\": \"le plus adapté parmi : {keys}\", "
        "\"emotion\": \"choc|colere|peur|serieux|joie|mystere|triste|confiant\", "
        "\"niche\": \"la niche\", "
        "\"scenes_en\": [\"4 idées de scène photo en ANGLAIS (décor, objets symboliques du sujet, ce que fait le "
        "personnage, lumière), 40 mots max chacune, sans texte écrit dans l'image\"], "
        "\"titres_youtube\": [\"3 titres YouTube accrocheurs qui vont avec la miniature\"]}")
    out = parse_json_obj(groq_chat([{"role": "user", "content": prompt}], max_tokens=3000, json_mode=True,
                                   tag="miniature"))
    return out if isinstance(out, dict) else {}


def thumb_plan(job, analysis):
    o = job["opts"]
    n = job["n"]
    user_text = o.get("texte", "").strip()
    prompt = (
        "Tu crées des miniatures YouTube virales pour un public africain francophone.\n"
        f"Niche : {o.get('niche') or 'non précisée'}\nSujet de la vidéo : {o.get('sujet') or user_text or 'non précisé'}\n"
        f"Style visuel : {TH.STYLES.get(job['style'], {}).get('label', job['style'])}\n"
        + (f"Analyse de la miniature modèle : {json.dumps(analysis, ensure_ascii=False)}\n" if analysis else "")
        + (f"Analyse du script de la vidéo (à utiliser en priorité pour le texte et les scènes) : "
           f"{json.dumps(job.get('brief'), ensure_ascii=False)[:3000]}\n" if job.get("brief") else "")
        + f"\nPropose {n} variantes DIFFÉRENTES (angle, décor, objets, cadrage) qui donnent très envie de cliquer.\n"
        "Pour chaque variante :\n"
        "- scene_en : description en ANGLAIS de la scène photo (décor, objets symboliques, lumière, cadrage, ce que fait "
        "le personnage), 45 mots max, sans aucun texte écrit dans l'image ;\n"
        + (f"- texte : EXACTEMENT « {user_text} » (ne change rien, garde accents et ponctuation) ;\n" if user_text else
           "- texte : 2 à 5 mots en français, percutants, en majuscules naturelles, qui créent la curiosité (pas un "
           "résumé, pas de point final) ;\n")
        + "- mot_fort : le ou les 1-2 mots du texte à mettre en couleur (copiés tels quels) ;\n"
        + "- police : la police la plus adaptée au sujet et à l'émotion, parmi : "
        + "; ".join(f"{k} = {v[2]}" for k, v in TH.FONTS.items()) + " ;\n"
        + "- flou : flou du décor de 0 à 3 (0 = net ; 1-2 = léger flou qui fait ressortir le personnage et le "
          "texte, idéal pour la plupart des sujets avec une personne ; 3 = fort, quand le décor est chargé) ;\n"
        + "- accent : couleur hexadécimale du mot fort, choisie par psychologie des couleurs et pour contraster avec "
          "le décor (jaune = attention, rouge = urgence/danger, vert = argent/réussite, or = luxe/sacré, "
          "cyan = tech/mystère froid, orange = énergie), ou \"auto\" ;\n"
        + ("- badge : " + (f"EXACTEMENT « {o['badge']} »" if o.get("badge") else
                          "2-3 mots courts optionnels (ex. « HISTOIRE VRAIE », « PARTIE 2 ») ou chaîne vide") + ".\n")
        + "Règles de psychologie du clic : texte de 2 à 4 mots (5 max), il crée une question ou une tension (écart de "
          "curiosité), il ne répète pas le titre ; un seul message par miniature ; contraste fort ; émotion visible ; "
          "un chiffre précis attire l'œil ; les mots négatifs ou interdits (JAMAIS, VÉRITÉ, CACHÉ, ERREUR) marchent "
          "quand c'est vrai. Les scènes contiennent des objets symboliques du sujet, reconnaissables en une seconde.\n"
        + 'Réponds en JSON : {"variantes": [{"scene_en": "", "texte": "", "mot_fort": "", "badge": "", '
          '"police": "", "flou": 1, "accent": "auto"}]}')
    try:
        out = parse_json_obj(groq_chat([{"role": "user", "content": prompt}], max_tokens=2500, json_mode=True,
                                       tag="miniature"))
        vs = [v for v in out.get("variantes") or [] if isinstance(v, dict) and v.get("scene_en")]
    except Exception as e:
        print(f"[miniature {job['id']}] plan IA impossible : {str(e)[:120]}", flush=True)
        vs = []
    base_scene = (analysis or {}).get("scene_en") or f"scene about {o.get('sujet') or o.get('niche') or 'a dramatic story'}"
    br = job.get("brief") or {}
    bt, bm, bs = br.get("textes") or [], br.get("mots_forts") or [], br.get("scenes_en") or []
    while len(vs) < n:
        k = len(vs)
        vs.append({"scene_en": bs[k] if k < len(bs) else base_scene,
                   "texte": user_text or (bt[k] if k < len(bt) else ""),
                   "mot_fort": o.get("mot_fort") or (bm[k] if k < len(bm) else ""),
                   "badge": o.get("badge") or br.get("badge", "")})
    for v in vs:
        if user_text:
            v["texte"] = user_text
        if o.get("mot_fort"):
            v["mot_fort"] = o["mot_fort"]
        if o.get("badge"):
            v["badge"] = o["badge"]
        v.setdefault("police", "")
        v.setdefault("flou", 1 if job["photos"] else 0)
        v.setdefault("accent", "auto")
        if not v.get("texte") and not o.get("sans_texte"):
            v["texte"] = " ".join((o.get("sujet") or o.get("niche") or "").split()[:5])
        if o.get("sans_texte"):
            v["texte"], v["badge"] = "", ""
    return vs[:n]


def thumb_spec(job, v, analysis):
    o, a = job["opts"], analysis or {}
    st = TH.STYLES.get(job["style"], TH.STYLES["viral"])
    pick = lambda key, ak, default: o.get(key) if o.get(key) not in (None, "", "auto") else (a.get(ak) or default)
    pol = o.get("police") if o.get("police") not in (None, "", "auto") else (v.get("police") or a.get("police") or st["font"])
    acc = o.get("accent") if o.get("accent") not in (None, "", "auto") else (
        v.get("accent") if re.fullmatch(r"#[0-9a-fA-F]{6}", str(v.get("accent") or "")) else (a.get("couleur_accent") or "auto"))
    try:
        flou = float(o.get("flou")) if o.get("flou") not in (None, "", "auto") else float(v.get("flou", 0))
    except (TypeError, ValueError):
        flou = 1.0 if job["photos"] else 0.0
    return {"texte": v.get("texte", ""), "mot_fort": v.get("mot_fort", ""), "badge": v.get("badge", ""),
            "position": job["pos"], "police": pol if pol in TH.FONTS else st["font"], "flou": max(0, min(3, flou)),
            "halo": True,
            "couleur": pick("couleur", "couleur_texte", "#FFFFFF"), "accent": acc,
            "fleche": o.get("fleche") == "1" or (o.get("fleche") == "auto" and bool(a.get("fleche"))),
            "cercle": o.get("cercle") == "1" or (o.get("cercle") == "auto" and bool(a.get("cercle"))),
            "style_mot": o.get("style_mot") or "couleur", "taille": float(o.get("taille") or 1),
            "contraste": True, "vignette": True}


def thumb_cutouts(job):
    """Détoure chaque photo de personne dans un processus à part (le visage n'est jamais redessiné)."""
    job["people"] = []
    for i, ph in enumerate(job["photos"]):
        out = os.path.join(job["dir"], f"detoure_{i}.png")
        try:
            r = subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "cutout.py"),
                                ph, out], capture_output=True, text=True, timeout=180)
            info = json.loads((r.stdout.strip().splitlines() or ["{}"])[-1])
        except Exception as e:
            info = {"error": f"Détourage impossible : {str(e)[:120]}"}
        if info.get("error") or not os.path.exists(out):
            raise RuntimeError((info.get("error") or "Détourage impossible.") +
                               " Essaie une photo nette où la personne est bien visible.")
        job["people"].append({"path": out, "face": info.get("face")})
        print(f"[miniature {job['id']}] personne {i + 1} détourée (visage {'trouvé' if info.get('face') else 'non trouvé'})",
              flush=True)


def thumb_people(job):
    return [{"img": Image.open(p["path"]).convert("RGBA"), "face": p.get("face")} for p in job.get("people") or []]


def thumb_render_one(job, k, new_seed=False):
    v = job["variants"][k]
    if new_seed or "seed" not in v:
        v["seed"] = random.randint(1, 2_000_000_000)
    prompt = TH.build_prompt(v["scene_en"], job["style"], job["emotion"], job["fmt"], bool(job["ref"]),
                             len(job.get("people") or []), v["spec"].get("position") or job["pos"],
                             african=job["opts"].get("africain") != "0")
    v["prompt"] = prompt
    refs = [job["ref"]] if job["ref"] else []  # la photo de la personne n'est JAMAIS envoyée à l'IA
    img = TH.generate(prompt, job["fmt"], CF_ACCOUNT, CF_TOKEN, refs, job["quality"], v["seed"],
                      log=lambda m: print(m, flush=True))
    raw = os.path.join(job["dir"], f"raw_{k}.jpg")
    TH.fit_cover(img, TH.FORMATS[job["fmt"]]).save(raw, "JPEG", quality=95)
    v["raw"] = raw
    thumb_compose_one(job, k)


def thumb_compose_one(job, k):
    v = job["variants"][k]
    out = TH.compose(Image.open(v["raw"]).convert("RGB"), v["spec"], job["fmt"], people=thumb_people(job))
    v["ver"] = v.get("ver", 0) + 1
    v["file"] = os.path.join(job["dir"], f"miniature_{k + 1}.jpg")
    TH.save(out, v["file"])
    v["status"] = "done"


def run_thumb_job(job):
    print(f"[miniature {job['id']}] {job['opts'].get('niche')} · {job['style']} · {job['fmt']} · "
          f"{job['n']} variante(s) · modèle={bool(job['ref'])} · photos={len(job['photos'])}", flush=True)
    try:
        job["phase"] = "transcribing"
        analysis = {}
        if job["photos"]:
            job["step"] = "Détourage de la photo (le visage reste intact)…"
            thumb_cutouts(job)
        if job.get("audio"):
            job["step"] = "Écoute de ta vidéo…"
            job["script"] = (job.get("script", "") + " " + thumb_transcribe(job, job["audio"])).strip()
        if job.get("script") and len(job["script"]) > 40:
            job["step"] = "Analyse de ton script…"
            try:
                job["brief"] = thumb_brief(job, job["script"])
                print(f"[miniature {job['id']}] script analysé : {len(job['script'])} caractères", flush=True)
            except Exception as e:
                print(f"[miniature {job['id']}] analyse du script impossible : {str(e)[:120]}", flush=True)
            br = job.get("brief") or {}
            if not job["opts"].get("niche") and br.get("niche"):
                job["opts"]["niche"] = br["niche"]
            if not job["opts"].get("sujet") and br.get("resume"):
                job["opts"]["sujet"] = br["resume"]
        if job["ref"]:
            job["step"] = "Analyse de la miniature modèle…"
            analysis = thumb_analyse_ref(job["ref"]) or {}
            job["analysis"] = analysis
            if job["style"] == "auto" and analysis.get("style") in TH.STYLES:
                job["style"] = analysis["style"]
            if job["emotion"] == "auto" and analysis.get("emotion") in TH.EMOTIONS:
                job["emotion"] = analysis["emotion"]
            if job["pos"] == "auto" and analysis.get("position_texte") in ("left", "right", "top", "bottom") \
                    and job["fmt"] == "16:9":
                job["pos"] = analysis["position_texte"]
        br = job.get("brief") or {}
        if job["style"] == "auto" and br.get("style") in TH.STYLES:
            job["style"] = br["style"]
        if job["emotion"] == "auto" and br.get("emotion") in TH.EMOTIONS:
            job["emotion"] = br["emotion"]
        if job["style"] == "auto":
            job["style"] = {"Football": "foot", "Spiritualité chrétienne": "spirituel", "Islam": "spirituel",
                            "Mystère / ésotérisme": "mystere", "Business / argent": "argent", "Histoire": "histoire",
                            "Faits divers / enquête": "documentaire", "Motivation": "viral"}.get(job["opts"].get("niche"), "viral")
        if job["emotion"] == "auto":
            job["emotion"] = {"mystere": "mystere", "documentaire": "serieux", "spirituel": "serieux",
                              "argent": "confiant", "histoire": "serieux"}.get(job["style"], "choc")
        if job["pos"] == "auto":
            job["pos"] = "left" if job["fmt"] == "16:9" else ("top" if job["fmt"] == "9:16" else "bottom")
        job["step"] = "Idées de miniatures…"
        plan = thumb_plan(job, analysis)
        job["variants"] = [{"scene_en": v["scene_en"], "status": "pending", "error": "",
                            "spec": thumb_spec(job, v, analysis)} for v in plan]
        for k in range(len(job["variants"])):
            job["step"] = f"Création de la miniature {k + 1} sur {len(job['variants'])}…"
            job["pct"] = round(10 + 85 * k / len(job["variants"]))
            try:
                thumb_render_one(job, k)
            except Exception as e:
                job["variants"][k].update(status="error", error=str(e)[:200])
                print(f"[miniature {job['id']}] variante {k + 1} : {str(e)[:150]}", flush=True)
                if "Quota" in str(e) or "refuse" in str(e):
                    for v in job["variants"][k + 1:]:
                        v.update(status="error", error=str(e)[:200])
                    break
        if not any(v["status"] == "done" for v in job["variants"]):
            raise RuntimeError(next((v["error"] for v in job["variants"] if v["error"]), "Aucune miniature créée."))
        job["phase"], job["pct"], job["step"] = "done", 100, ""
        print(f"[miniature {job['id']}] terminé : {sum(v['status'] == 'done' for v in job['variants'])} miniature(s)", flush=True)
    except Exception as e:
        job["phase"], job["error"] = "error", str(e)[:300]
        print(f"[miniature {job['id']}] erreur : {str(e)[:200]}", flush=True)
    finally:
        job["finished"] = time.time()


def _save_img_upload(f, d, name):
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in (".jpg", ".jpeg", ".png", ".webp", ".heic", ".avif", ".gif"):
        raise ValueError("Image non reconnue : utilise un JPG, PNG ou WEBP.")
    p = os.path.join(d, name + ext)
    f.save(p)
    if ext in (".heic", ".avif", ".gif", ".webp"):
        p = to_jpeg(p) if ext == ".heic" else _to_jpg(p)
    return p


def _to_jpg(p):
    out = os.path.splitext(p)[0] + ".jpg"
    Image.open(p).convert("RGB").save(out, "JPEG", quality=94)
    return out


@app.get("/api/thumb/status")
def thumb_status():
    if not authed():
        return jsonify(error="Non connecté"), 401
    return jsonify(cf=cf_ready(), token=bool(CF_TOKEN), styles=[[k, v["label"]] for k, v in TH.STYLES.items()],
                   fonts=[[k, v[2]] for k, v in TH.FONTS.items()],
                   niches=TH.NICHES)


@app.post("/api/cf-account")
def set_cf_account():
    """Account ID Cloudflare collé dans Kopi (gardé dans le navigateur et renvoyé après un redémarrage)."""
    global CF_ACCOUNT
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not CF_TOKEN:
        return jsonify(error="Le jeton Cloudflare n'est pas dans Render (variable « jeton »)."), 400
    acc = re.search(r"[0-9a-fA-F]{32}", (request.get_json(force=True, silent=True) or {}).get("account") or "")
    if not acc:
        return jsonify(error="Ce n'est pas un Account ID : il fait 32 caractères (chiffres et lettres de a à f)."), 400
    acc = acc.group(0).lower()
    try:
        r = requests.get(f"https://api.cloudflare.com/client/v4/accounts/{acc}/ai/models/search?per_page=1",
                         headers={"Authorization": f"Bearer {CF_TOKEN}"}, timeout=20)
    except requests.RequestException:
        return jsonify(error="Cloudflare ne répond pas, réessaie."), 502
    if r.status_code != 200:
        return jsonify(error="Cloudflare refuse cet Account ID avec ton jeton. Vérifie que tu as copié celui du même "
                             "compte."), 400
    CF_ACCOUNT = acc
    EB.DOWN.pop("cloudflare", None)
    print("Cloudflare : Account ID ajouté depuis Kopi ✓", flush=True)
    if ST.mode != "d1":
        def _later():
            if ST.connect(log=lambda m: print(m, flush=True)):
                resume_unfinished()
        threading.Thread(target=_later, daemon=True).start()
    return jsonify(ok=True)


@app.post("/api/thumb")
def start_thumb():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not cf_ready():
        return jsonify(error="Cloudflare n'est pas encore branché : colle ton Account ID dans le cadre en haut.",
                       need_cf=True), 400
    if any(j["platform"] == "thumb" and not j.get("finished") for j in JOBS.values()):
        return jsonify(error="Une création de miniatures est déjà en cours. Attends qu'elle se termine."), 409
    cleanup()
    fo = request.form
    jid = uuid.uuid4().hex[:12]
    d = os.path.join(BASE, "t_" + jid)
    os.makedirs(d, exist_ok=True)
    try:
        ref = request.files.get("ref")
        ref_p = _save_img_upload(ref, d, "modele") if ref and ref.filename else None
        photos = [_save_img_upload(f, d, f"perso{i}") for i, f in enumerate(request.files.getlist("photo")[:2])
                  if f and f.filename]
    except ValueError as e:
        shutil.rmtree(d, ignore_errors=True)
        return jsonify(error=str(e)), 400
    script = (fo.get("script") or "").strip()[:200000]
    audio_p = None
    try:
        sf = request.files.get("script_file")
        if sf and sf.filename:
            ext = os.path.splitext(sf.filename)[1].lower()
            if ext in (".pdf", ".docx", ".docm", ".txt", ".md", ".srt", ".vtt", ".rtf"):
                p_ = os.path.join(d, "script" + ext)
                sf.save(p_)
                txt = doc_text(p_)
                if len(txt.strip()) < 30:
                    raise ValueError("Je n'arrive pas à lire le texte de ce fichier. Copie-colle plutôt le script.")
                script = (script + "\n" + txt).strip()
            else:  # audio ou vidéo
                audio_p = os.path.join(d, "audio" + (ext or ".bin"))
                sf.save(audio_p)
    except ValueError as e:
        shutil.rmtree(d, ignore_errors=True)
        return jsonify(error=str(e)), 400
    opts = {k: (fo.get(k) or "").strip()[:300] for k in (
        "niche", "sujet", "texte", "mot_fort", "badge", "police", "couleur", "accent", "fleche", "cercle",
        "style_mot", "taille", "africain", "sans_texte", "flou")}
    if not (ref_p or opts["sujet"] or opts["texte"] or script or audio_p):
        shutil.rmtree(d, ignore_errors=True)
        return jsonify(error="Donne au moins un sujet, un script, l'audio de la vidéo ou une miniature modèle."), 400
    fmt = fo.get("format") if fo.get("format") in TH.FORMATS else "16:9"
    try:
        n = max(1, min(4, int(fo.get("n") or 2)))
    except ValueError:
        n = 2
    job = {"id": jid, "platform": "thumb", "source": opts["sujet"] or opts["texte"] or "Miniature",
           "source_name": opts["sujet"] or opts["texte"] or "Miniature", "url": "", "limit": 0, "sort": "",
           "lang": "", "phase": "queued", "items": [], "error": "", "created": time.time(), "step": "Préparation…",
           "pct": 3, "dir": d, "ref": ref_p, "photos": photos, "opts": opts, "fmt": fmt, "n": n,
           "style": fo.get("style") if fo.get("style") in TH.STYLES else "auto",
           "emotion": fo.get("emotion") if fo.get("emotion") in TH.EMOTIONS else "auto",
           "pos": fo.get("position") if fo.get("position") in ("left", "right", "top", "bottom") else "auto",
           "quality": "qualite" if fo.get("qualite") == "qualite" else "rapide", "variants": [],
           "script": script, "audio": audio_p}
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_thumb_job, args=(job,), daemon=True).start()
    return jsonify(job_id=jid)


def _thumb_job(jid):
    j = JOBS.get(jid)
    return j if j and j.get("platform") == "thumb" else None


@app.get("/api/thumb/<jid>")
def thumb_job_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = _thumb_job(jid)
    if not j:
        return jsonify(error="Création introuvable (le serveur a peut-être redémarré)."), 404
    return jsonify(phase=j["phase"], error=j["error"], step=j.get("step"), pct=j.get("pct", 0), fmt=j["fmt"],
                   style=j["style"], analysis=(j.get("analysis") or {}).get("pourquoi_ca_marche", ""),
                   brief={k: (j.get("brief") or {}).get(k) for k in ("resume", "angle", "textes", "mots_forts", "titres_youtube")}
                   if j.get("brief") else None,
                   variants=[{"status": v["status"], "error": v.get("error", ""), "ver": v.get("ver", 0),
                              "spec": v["spec"], "busy": v.get("busy", False)} for v in j.get("variants", [])])


@app.get("/api/thumb/<jid>/<int:k>")
def thumb_file(jid, k):
    if not authed():
        return "Non connecté", 401
    j = _thumb_job(jid)
    v = (j or {}).get("variants", [])[k] if j and 0 <= k < len(j.get("variants", [])) else None
    path = v and (v.get("raw") if request.args.get("raw") == "1" else v.get("file"))
    if not path or not os.path.exists(path):
        return "Image introuvable (le serveur a peut-être redémarré).", 404
    name = f"miniature_{k + 1}{'_sans_texte' if request.args.get('raw') == '1' else ''}.jpg"
    return send_file(path, mimetype="image/jpeg", as_attachment=request.args.get("dl") == "1", download_name=name,
                     max_age=0)


@app.post("/api/thumb/<jid>/<int:k>/edit")
def thumb_edit(jid, k):
    """Change le texte, les couleurs, la police… sans refaire l'image (instantané et gratuit)."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = _thumb_job(jid)
    if not j or not (0 <= k < len(j["variants"])) or not j["variants"][k].get("raw"):
        return jsonify(error="Miniature introuvable."), 404
    d = request.get_json(force=True, silent=True) or {}
    sp = j["variants"][k]["spec"]
    for key in ("texte", "mot_fort", "badge", "position", "police", "couleur", "accent", "style_mot"):
        if key in d:
            sp[key] = str(d[key])[:200]
    for key in ("fleche", "cercle", "halo"):
        if key in d:
            sp[key] = bool(d[key])
    if "flou" in d:
        try:
            sp["flou"] = max(0, min(3, float(d["flou"])))
        except (TypeError, ValueError):
            pass
    if "taille" in d:
        try:
            sp["taille"] = max(.6, min(1.5, float(d["taille"])))
        except (TypeError, ValueError):
            pass
    try:
        thumb_compose_one(j, k)
    except Exception as e:
        return jsonify(error=f"Retouche impossible : {str(e)[:150]}"), 500
    return jsonify(ok=True, ver=j["variants"][k]["ver"])


@app.post("/api/thumb/<jid>/<int:k>/redo")
def thumb_redo(jid, k):
    """Nouvelle image pour cette variante (même idée, autre rendu)."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = _thumb_job(jid)
    if not j or not (0 <= k < len(j["variants"])):
        return jsonify(error="Miniature introuvable."), 404
    v = j["variants"][k]
    if v.get("busy"):
        return jsonify(ok=True)
    v["busy"] = True

    def go():
        try:
            thumb_render_one(j, k, new_seed=True)
            v["error"] = ""
        except Exception as e:
            v["error"] = str(e)[:200]
        finally:
            v["busy"] = False
            j["finished"] = time.time()
    threading.Thread(target=go, daemon=True).start()
    return jsonify(ok=True)


# ------------------------------------------------ Montage auto : silences et répétitions
CUT_LEVELS = {  # pause gardée au maximum entre deux mots, marge avant / après la parole
    "leger": (0.60, 0.15, 0.20),
    "normal": (0.35, 0.08, 0.14),
    "dynamique": (0.18, 0.05, 0.09),
}
FILLERS = re.compile(r"^(euh+|heu+|hum+|hmm+|mmh+|bah|ben|uh+|um+|erm)[.,!?…]*$", re.I)


def video_fps(path):
    try:
        out = subprocess.run(["ffprobe", "-v", "error", "-select_streams", "v:0", "-show_entries",
                              "stream=avg_frame_rate", "-of", "default=nw=1:nk=1", path],
                             capture_output=True, text=True, timeout=60).stdout.strip()
        a, b = (out.split("/") + ["1"])[:2]
        f = float(a) / float(b or 1)
        return f if 10 <= f <= 61 else 30.0
    except Exception:
        return 30.0


def montage_words(job, src, tmp):
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", src, "-vn", "-ac", "1", "-ar", "16000",
                    "-b:a", "32k", "-f", "segment", "-segment_time", "600",
                    os.path.join(tmp, "part_%03d.mp3")], check=True)
    parts = sorted(glob.glob(os.path.join(tmp, "part_*.mp3")))
    if not parts:
        raise RuntimeError("Cette vidéo n'a pas de son.")
    words, offset = [], 0.0
    for i, p in enumerate(parts, 1):
        job["step"] = "Écoute de la vidéo…" + (f" · partie {i}/{len(parts)}" if len(parts) > 1 else "")
        words += [[a + offset, b + offset, w] for a, b, w in groq_words(p, job["lang"], job)]
        offset += probe_duration(p) or 600
        os.remove(p)
    return clean_words(words)


def montage_phrases(words):
    """Découpe en petites phrases numérotées (sur la ponctuation ou les pauses)."""
    phrases, i = [], 0
    for k, w in enumerate(words):
        gap = words[k + 1][0] - w[1] if k + 1 < len(words) else 99
        if re.search(r"[.!?…]$", w[2]) or gap >= 0.5 or k - i >= 25 or k == len(words) - 1:
            phrases.append({"id": len(phrases) + 1, "wi": i, "wj": k,
                            "text": " ".join(x[2] for x in words[i:k + 1])})
            i = k + 1
    return phrases


def montage_repeats(job, phrases):
    """L'IA repère les phrases répétées, faux départs et reprises à supprimer."""
    drop, notes = set(), []
    for b in range(0, len(phrases), 120):
        batch = phrases[max(0, b - 6):b + 120]  # un peu de recouvrement pour voir les répétitions en bordure
        job["step"] = "Recherche des répétitions…" + (f" · {b // 120 + 1}/{(len(phrases) + 119) // 120}" if len(phrases) > 120 else "")
        listing = "\n".join(f"[{p['id']}] {p['text']}" for p in batch)
        prompt = (
            "Voici la transcription d'une vidéo (morceaux numérotés, dans l'ordre).\n"
            "Je veux la même vidéo, mais avec une parole fluide, dynamique, sans temps mort : on garde seulement "
            "ce qui intéresse le spectateur. Repère les morceaux À SUPPRIMER :\n"
            "- une même idée ou phrase dite 2 ou 3 fois : garde la version la plus complète et la mieux dite "
            "(souvent la dernière), supprime les autres ;\n"
            "- les faux départs : phrase commencée puis abandonnée et reprise juste après ;\n"
            "- les bégaiements et hésitations (« euh », « donc donc », « en fait en fait », « comment dire ») ;\n"
            "- les passages sans intérêt : bavardage qui tourne en rond, digression hors sujet, la personne qui "
            "cherche ses mots, se parle à elle-même, parle à quelqu'un hors caméra, règle son matériel, "
            "« attends », « je reprends », « on coupe », « c'est bon ça tourne ? ».\n"
            "Règles strictes : ne supprime JAMAIS une information utile dite une seule fois, ni une étape, un "
            "chiffre, un exemple, une histoire, une chute ou un conseil. Garde l'introduction et la conclusion. "
            "En cas de doute, garde. Le texte gardé doit rester compréhensible et s'enchaîner naturellement.\n\n"
            f"{listing}\n\n"
            'Réponds uniquement en JSON : {"supprimer": [{"id": 3, "raison": "répétition de 5"}]} '
            '(raison courte : répétition, faux départ, hésitation, hors sujet, temps mort). '
            'Liste vide si rien à supprimer.')
        try:
            out = parse_json_obj(groq_chat([{"role": "user", "content": prompt}], max_tokens=3000,
                                           json_mode=True, tag="montage"))
        except Exception as e:
            print(f"[montage {job['id']}] analyse des répétitions impossible : {str(e)[:120]}", flush=True)
            job["warn"] = "Les répétitions n'ont pas pu être analysées (IA indisponible) : seuls les silences sont coupés."
            return set(), []
        ids = {p["id"] for p in batch}
        for x in out.get("supprimer") or []:
            try:
                pid = int(x.get("id") if isinstance(x, dict) else x)
            except (TypeError, ValueError):
                continue
            if pid in ids and pid not in drop:
                drop.add(pid)
                notes.append({"id": pid, "text": next(p["text"] for p in phrases if p["id"] == pid),
                              "why": (x.get("raison") if isinstance(x, dict) else "") or "répétition"})
    # garde-fou : jamais plus de 40 % du texte supprimé
    if len(drop) > len(phrases) * 0.4:
        keep_n = int(len(phrases) * 0.4)
        notes = notes[:keep_n]
        drop = {n["id"] for n in notes}
    notes.sort(key=lambda n: n["id"])
    return drop, notes


def montage_keep(words, phrases, drop, level, fillers, fps, total):
    maxgap, pre, post = CUT_LEVELS[level]
    kept = []  # (indice du mot, mot)
    for p in phrases:
        if p["id"] in drop:
            continue
        for k in range(p["wi"], p["wj"] + 1):
            if fillers and FILLERS.match(words[k][2]):
                continue
            kept.append((k, words[k]))
    spans, prev = [], None
    for k, w in kept:
        a, b = max(0.0, w[0] - pre), min(total, w[1] + post)
        # même passage si le mot suit directement le précédent avec une pause courte
        if spans and prev is not None and k == prev[0] + 1 and w[0] - prev[1][1] <= maxgap:
            spans[-1][1] = max(spans[-1][1], b)
        elif spans and a <= spans[-1][1]:
            spans[-1][1] = max(spans[-1][1], b)
        else:
            spans.append([a, b])
        prev = (k, w)
    # on cale chaque coupe sur une image pour garder le son et l'image synchronisés
    out = []
    for a, b in spans:
        a, b = round(a * fps) / fps, round(b * fps) / fps
        if b - a >= 1.5 / fps:
            out.append((a, b))
    return out


def _render_block(src, dst, spans, fps, t0, t1, scale):
    """Monte un bloc [t0, t1] : seules les parties gardées de ce bloc, réencodées légèrement."""
    rel = [(max(a, t0) - t0, min(b, t1) - t0) for a, b in spans if b > t0 and a < t1]
    rel = [(a, b) for a, b in rel if b - a >= 1.5 / fps]
    if not rel:
        return False
    expr = "+".join(f"between(t,{a:.4f},{b - 0.5 / fps:.4f})" for a, b in rel)
    aexpr = "+".join(f"between(t,{a:.4f},{b:.4f})" for a, b in rel)
    vf = f"fps={fps:.4f},select='{expr}',setpts=N/FRAME_RATE/TB" + (f",{scale}" if scale else "")
    with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False, dir=os.path.dirname(dst)) as f:
        f.write(f"[0:v]{vf}[v];[0:a]aselect='{aexpr}',asetpts=N/SR/TB,aresample=async=1[a]")
        graph = f.name
    try:
        ff(["-ss", f"{t0:.3f}", "-t", f"{t1 - t0:.3f}", "-i", src, "-filter_complex_script", graph,
            "-map", "[v]", "-map", "[a]", "-c:v", "libx264", "-preset", "superfast" if LIGHT else "veryfast",
            "-crf", "21", "-pix_fmt", "yuv420p", "-threads", FF_THREADS, "-g", str(int(fps * 4)),
            "-c:a", "aac", "-b:a", "160k", "-ar", "48000", "-ac", "2", dst], timeout=3600)
    finally:
        os.remove(graph)
    return os.path.exists(dst) and os.path.getsize(dst) > 0


def montage_render(src, dst, spans, fps, job=None):
    """Monte la vidéo par blocs de 2 minutes (léger en mémoire, avance visible), puis recolle sans réencoder."""
    total = max(b for a, b in spans)
    scale = "scale='if(gt(ih,iw),min(720,iw),-2)':'if(gt(ih,iw),-2,min(720,ih))'" if LIGHT else ""
    block = 120.0
    d = tempfile.mkdtemp(dir=os.path.dirname(dst))
    parts, t0, k, t_start = [], 0.0, 0, time.time()
    n_blocks = max(1, int(total // block) + 1)
    try:
        while t0 < total:
            t1 = min(total, t0 + block)
            # on coupe le bloc dans une pause : jamais au milieu d'un passage gardé
            inside = [b for a, b in spans if a < t1 < b]
            if inside:
                t1 = max(inside)
            out = os.path.join(d, f"b_{k:04d}.mp4")
            if HEAVY:
                HEAVY.acquire()
            try:
                ok = _render_block(src, out, spans, fps, t0, t1, scale)
            finally:
                if HEAVY:
                    HEAVY.release()
            if ok:
                parts.append(out)
            k += 1
            t0 = t1
            if job is not None:
                el = time.time() - t_start
                left = el / max(t0, 1) * (total - t0)
                job["step"] = (f"Montage de la vidéo… {min(99, int(t0 / total * 100))} %"
                               + (f" · encore environ {max(1, int(left // 60))} min" if t0 > 60 else ""))
        if not parts:
            raise RuntimeError("Rien à garder après le montage.")
        lst = os.path.join(d, "list.txt")
        with open(lst, "w") as f:
            f.write("".join(f"file '{p}'\n" for p in parts))
        ff(["-f", "concat", "-safe", "0", "-i", lst, "-c", "copy", "-movflags", "+faststart", dst], timeout=1800)
    finally:
        shutil.rmtree(d, ignore_errors=True)


def run_montage_job(job, upload=None):
    print(f"[montage {job['id']}] {job['url'] or job['source']} ({job['level']})", flush=True)
    d = os.path.join(BASE, "v_" + job["id"])
    os.makedirs(d, exist_ok=True)
    job["dir"] = d
    try:
        job["phase"] = "listing"
        if upload:
            src = upload
        else:
            job["step"] = "Téléchargement de la vidéo…"
            site, author, text, media = extract_post(job["url"])
            media = [m for m in media if m["kind"] in ("video", "ytdlp")]
            if not media:
                raise RuntimeError("Aucune vidéo à ce lien.")
            it = {"n": 1, "url": media[0]["url"], "kind": media[0]["kind"]}
            src = fetch_media(it, d, "https://www.tiktok.com/" if site == "tiktok" else "https://x.com/")
            job["source"] = ("@" + author) if author else "Vidéo"
        total = media_duration(src)
        if not total:
            raise RuntimeError("Vidéo illisible.")
        job["before"] = round(total, 1)
        job["phase"] = "transcribing"
        tmp = tempfile.mkdtemp(dir=d)
        words = montage_words(job, src, tmp)
        if len(words) < 3:
            raise RuntimeError("Aucune parole détectée dans cette vidéo : rien à couper.")
        phrases = montage_phrases(words)
        drop, notes = montage_repeats(job, phrases) if job["repeats"] else (set(), [])
        job["notes"] = notes
        fps = video_fps(src)
        spans = montage_keep(words, phrases, drop, job["level"], job["fillers"], fps, total)
        if not spans:
            raise RuntimeError("Rien à garder après le montage.")
        job["step"] = "Montage de la vidéo…"
        out = os.path.join(d, "montage.mp4")
        montage_render(src, out, spans, fps, job)
        after = media_duration(out)
        base = re.sub(r"[^\w-]+", "_", os.path.splitext(job["source"] or "video")[0])[:40].strip("_") or "video"
        job.update(file=out, filename=f"{base}_monte.mp4", after=round(after, 1), cuts=max(0, len(spans) - 1),
                   size=os.path.getsize(out), phase="done", step="")
        print(f"[montage {job['id']}] terminé : {total:.1f}s → {after:.1f}s, {len(spans)} morceaux, "
              f"{len(drop)} répétitions", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        if "Unsupported URL" in msg:
            msg = "Lien non pris en charge. Importe plutôt la vidéo depuis ta galerie."
        print(f"[montage {job['id']}] erreur : {msg[:200]}", flush=True)
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        job["finished"] = time.time()


@app.post("/api/montage")
def start_montage():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée : Kopi ne peut pas écouter la vidéo."), 400
    cleanup()
    form = request.form
    f = request.files.get("file")
    m = re.search(r"https?://\S+", (form.get("url") or "").strip())
    if not (f and f.filename) and not m:
        return jsonify(error="Importe une vidéo ou colle un lien."), 400
    jid = uuid.uuid4().hex[:12]
    job = {"id": jid, "platform": "montage", "source": "", "url": "" if f and f.filename else m.group(0),
           "limit": 0, "sort": "", "lang": (form.get("lang") or "").strip()[:5], "phase": "queued", "items": [],
           "source_name": "", "error": "", "created": time.time(), "step": "",
           "level": form.get("level") if form.get("level") in CUT_LEVELS else "normal",
           "repeats": form.get("repeats") != "0", "fillers": form.get("fillers") != "0",
           "notes": [], "warn": ""}
    upload = None
    if f and f.filename:
        os.makedirs(os.path.join(BASE, "v_" + jid), exist_ok=True)
        upload = os.path.join(BASE, "v_" + jid, "input" + (os.path.splitext(f.filename)[1][:10].lower() or ".mp4"))
        f.save(upload)
        job["source"] = os.path.basename(f.filename)[:120]
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_montage_job, args=(job, upload), daemon=True).start()
    return jsonify(job_id=jid)


@app.get("/api/montage/<jid>")
def montage_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "montage":
        return jsonify(error="Tâche introuvable (le serveur a peut-être redémarré)."), 404
    return jsonify({k: j.get(k) for k in ("phase", "error", "step", "before", "after", "cuts", "notes",
                                          "warn", "source", "size", "filename")})


@app.get("/api/montage/<jid>/video")
def montage_video(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    if not j or j.get("phase") != "done" or not os.path.exists(j.get("file", "")):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance.", 404
    return send_file(j["file"], as_attachment=request.args.get("dl") == "1", download_name=j["filename"],
                     mimetype="video/mp4", max_age=3600)


# ------------------------------------------------ traduction
CHAT_MODELS = [m.strip() for m in os.environ.get(
    "GROQ_CHAT_MODELS", "openai/gpt-oss-120b,llama-3.3-70b-versatile,openai/gpt-oss-20b,llama-3.1-8b-instant").split(",") if m.strip()]
GOOD_MODEL = {"name": None}


def groq_chat(messages, max_tokens=6000, json_mode=False, tag="traduction"):
    if GEMINI_KEY and time.time() < GROQ_OUT["until"]:
        try:
            return gemini_chat(messages, max_tokens, json_mode, tag)
        except Exception as e:
            print(f"[{tag}] Gemini en échec, nouvel essai Groq : {str(e)[:100]}", flush=True)
    models = ([GOOD_MODEL["name"]] if GOOD_MODEL["name"] else []) + [m for m in CHAT_MODELS if m != GOOD_MODEL["name"]]
    last = ""
    for model in models:
        body = {"model": model, "messages": messages, "temperature": 0.3 if json_mode else 0.2, "max_tokens": max_tokens}
        if json_mode:
            body["response_format"] = {"type": "json_object"}
        if model.startswith("openai/gpt-oss"):
            body["reasoning_effort"] = "low"  # moins de jetons consommés sur la limite gratuite
        for attempt in range(6):
            r = requests.post("https://api.groq.com/openai/v1/chat/completions",
                              headers={"Authorization": f"Bearer {GROQ_KEY}"}, json=body, timeout=240)
            if r.status_code == 200:
                GOOD_MODEL["name"] = model
                return (r.json()["choices"][0]["message"].get("content") or "").strip()
            if r.status_code in (429, 500, 502, 503):
                try:
                    wait = float(r.headers.get("retry-after"))
                except (TypeError, ValueError):
                    wait = 10 * (attempt + 1)
                daily = r.status_code == 429 and (wait > 120 or any(k in r.text.lower() for k in
                                                                    ("per day", "tokens per day", "tpd", "rpd", "daily")))
                if daily:  # quota du jour épuisé pour CE modèle : on passe au suivant (quota séparé)
                    last = f"{model} : limite du jour atteinte"
                    print(f"[{tag}] {model} : limite du jour atteinte, passage au modèle suivant", flush=True)
                    if GOOD_MODEL["name"] == model:
                        GOOD_MODEL["name"] = None
                    break
                time.sleep(min(max(wait, 2), 90))
                continue
            if r.status_code == 401:
                raise RuntimeError("Clé Groq invalide.")
            if r.status_code == 400 and ("response_format" in body or "reasoning_effort" in body) and \
                    any(k in r.text for k in ("response_format", "reasoning_effort", "json")):
                body.pop("response_format", None)
                body.pop("reasoning_effort", None)
                continue  # même modèle, sans les options qu'il refuse
            last = f"{model} : {r.status_code} {r.text[:120]}"
            print(f"[{tag}] modèle refusé {last}", flush=True)
            break  # modèle indisponible ou requête trop grosse : on essaie le suivant
        else:
            last = last if "limite du jour" in last else f"{model} : limite par minute"
            print(f"[{tag}] {model} : limite par minute toujours active, modèle suivant", flush=True)
    if "limite du jour" in last:
        GROQ_OUT["until"] = time.time() + 3600  # on laisse Groq se recharger une heure
    if GEMINI_KEY:
        print(f"[{tag}] Groq indisponible ({last[:80]}) : relais par Gemini", flush=True)
        return gemini_chat(messages, max_tokens, json_mode, tag)
    if "limite du jour" in last:
        raise RuntimeError("Limite Groq du jour atteinte sur tous les modèles. Réessaie dans quelques heures.")
    raise RuntimeError(f"Aucun modèle d'IA disponible chez Groq ({last}).")


GROQ_OUT = {"until": 0}
GEMINI_TEXT_MODELS = [m.strip() for m in os.environ.get(
    "GEMINI_TEXT_MODELS", "gemini-flash-latest,gemini-3.8-flash,gemini-3.6-flash,gemini-3.5-flash-lite,gemini-2.5-flash").split(",") if m.strip()]
GOOD_GEMINI = {"name": None}


def gemini_chat(messages, max_tokens=6000, json_mode=False, tag="ia"):
    """Relais Google Gemini (clé GOOGLE) quand Groq a atteint sa limite."""
    system = "\n\n".join(m["content"] for m in messages if m["role"] == "system")
    contents = [{"role": "model" if m["role"] == "assistant" else "user", "parts": [{"text": m["content"]}]}
                for m in messages if m["role"] != "system"]
    models = ([GOOD_GEMINI["name"]] if GOOD_GEMINI["name"] else []) + [m for m in GEMINI_TEXT_MODELS if m != GOOD_GEMINI["name"]]
    last = ""
    for model in models:
        cfg = {"temperature": 0.4 if json_mode else 0.6, "maxOutputTokens": int(max_tokens * 2) + 2048,
               "thinkingConfig": {"thinkingLevel": "low"}}
        if json_mode:
            cfg["responseMimeType"] = "application/json"
        body = {"contents": contents, "generationConfig": cfg}
        if system:
            body["systemInstruction"] = {"parts": [{"text": system}]}
        for attempt in range(5):
            try:
                r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                                  headers={"x-goog-api-key": GEMINI_KEY}, json=body, timeout=240)
            except requests.RequestException as e:
                last = f"{model} : {e}"; time.sleep(5); continue
            if r.status_code == 200:
                try:
                    parts = r.json()["candidates"][0]["content"]["parts"]
                    txt = "".join(p.get("text", "") for p in parts if not p.get("thought")).strip()
                except (KeyError, IndexError, ValueError):
                    txt = ""
                if txt:
                    if GOOD_GEMINI["name"] != model:
                        print(f"[{tag}] Gemini : modèle {model}", flush=True)
                    GOOD_GEMINI["name"] = model
                    return txt
                last = f"{model} : réponse vide {r.text[:120]}"
                break
            if r.status_code == 400 and "thinking" in r.text.lower() and "thinkingConfig" in cfg:
                cfg.pop("thinkingConfig"); continue
            if r.status_code in (429, 500, 503):
                per_day = "per day" in r.text.lower() or "perday" in r.text.lower()
                if r.status_code == 429 and per_day:
                    last = f"{model} : limite du jour"; break
                time.sleep(min(60, 8 * (attempt + 1))); last = f"{model} : {r.status_code}"; continue
            last = f"{model} : {r.status_code} {r.text[:160]}"
            print(f"[{tag}] Gemini refusé {last}", flush=True)
            if GOOD_GEMINI["name"] == model:
                GOOD_GEMINI["name"] = None
            break
    raise RuntimeError("Limite atteinte chez Groq et chez Google Gemini. Réessaie dans quelques heures.")


def chunk_text(text, size=2500):
    """Découpe en morceaux d'environ `size` caractères sans casser les paragraphes."""
    chunks, cur = [], ""
    for para in text.split("\n"):
        pieces = [para] if len(para) <= size else re.split(r"(?<=[.!?…])\s+", para)
        for i, piece in enumerate(pieces):
            sep = "\n" if i == 0 else " "
            if cur and len(cur) + len(piece) + 1 > size:
                chunks.append(cur)
                cur, sep = "", ""
            cur = (cur + sep + piece) if cur else piece
    if cur.strip():
        chunks.append(cur)
    return [c for c in chunks if c.strip()]


def run_translate_job(job, text):
    print(f"[traduction {job['id']}] {len(text)} caractères → {job['target']}", flush=True)
    item = job["items"][0]
    try:
        job["phase"] = "transcribing"
        chunks = chunk_text(text)
        job["parts"] = len(chunks)
        system = (f"Tu es un traducteur professionnel. Traduis le texte de l'utilisateur en {job['target']}. "
                  "Garde exactement le sens, le ton et l'émotion, ainsi que les retours à la ligne et la mise en forme. "
                  "Garde les noms propres, et traduis les citations religieuses avec leurs formulations reconnues "
                  "dans la langue cible quand elles existent. Si une partie est déjà dans la langue cible, laisse-la telle quelle. "
                  "Réponds uniquement avec la traduction, sans phrase d'introduction, sans note ni commentaire.")
        out = []
        for i, c in enumerate(chunks, 1):
            item["status"], item["msg"] = "working", f"Traduction · partie {i}/{len(chunks)}"
            job["part"] = i - 1
            out.append(groq_chat([{"role": "system", "content": system}, {"role": "user", "content": c}]))
            job["part"] = i
        result = "\n".join(out).strip()
        if not result:
            raise RuntimeError("La traduction est revenue vide. Réessaie.")
        item.update(text=result, status="done", msg="", method="IA")
        job["file"] = os.path.join(BASE, job["id"] + ".docx")
        safe = re.sub(r"[^\w-]+", "_", job["target"])[:20].strip("_") or "traduction"
        job["filename"] = f"Traduction_{safe}.docx"
        build_docx(job, job["file"])
        job["phase"] = "done"
        print(f"[traduction {job['id']}] terminée ({GOOD_MODEL['name']}) : {len(result)} caractères", flush=True)
    except Exception as e:
        msg = str(e)
        print(f"[traduction {job['id']}] erreur : {msg[:200]}", flush=True)
        item["status"], item["msg"] = "error", msg[:200]
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        job["finished"] = time.time()


@app.post("/api/translate")
def start_translate():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée : la traduction est impossible."), 400
    cleanup()
    d = request.get_json(force=True)
    text = (d.get("text") or "").replace("\r\n", "\n").strip()
    target = re.sub(r"\s+", " ", (d.get("target") or "")).strip()[:40]
    if not text:
        return jsonify(error="Colle d'abord un texte à traduire."), 400
    if not target:
        return jsonify(error="Choisis la langue de traduction."), 400
    if len(text) > 200000:
        return jsonify(error="Texte trop long (200 000 caractères maximum). Coupe-le en deux."), 400
    first = re.sub(r"\s+", " ", text)[:50].strip()
    job = {"id": uuid.uuid4().hex[:12], "platform": "translate", "source": first, "url": "", "limit": 1,
           "sort": "", "lang": "", "target": target, "phase": "queued", "error": "", "created": time.time(),
           "source_name": f"{first}…" if len(text) > 50 else first, "part": 0, "parts": 0,
           "items": [{"n": 1, "url": "", "title": first, "status": "pending", "msg": "En attente",
                      "method": "", "text": ""}]}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_translate_job, args=(job, text), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.post("/api/extract")
def extract_text():
    if not authed():
        return jsonify(error="Non connecté"), 401
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify(error="Choisis un fichier."), 400
    ext = os.path.splitext(f.filename)[1].lower()
    try:
        if ext == ".docx":
            text = "\n".join(p.text for p in Document(f.stream).paragraphs)
        elif ext in (".txt", ".md", ".srt", ".vtt", ""):
            raw = f.read()
            text = raw.decode("utf-8") if raw[:3] != b"\xef\xbb\xbf" else raw[3:].decode("utf-8")
        else:
            return jsonify(error="Format non pris en charge : utilise un fichier .txt ou .docx (Word)."), 400
    except UnicodeDecodeError:
        text = raw.decode("latin-1")
    except Exception:
        return jsonify(error="Impossible de lire ce fichier."), 400
    return jsonify(text=re.sub(r"\n{3,}", "\n\n", text).strip())


# ------------------------------------------------ analyse d'audience et monétisation
AUDIT_SCHEMA = """{
 "resume": "3 phrases : de quoi parle la chaîne, pour qui, et la meilleure opportunité de vente",
 "niche": {"principale": "", "sous_niches": [""], "positionnement": "ce qui rend cette chaîne unique"},
 "audience": {"profil": "qui regarde (âge estimé, situation, centres d'intérêt)", "langue_pays": "", "niveau": "débutant / intermédiaire / avancé", "motivations": [""], "pouvoir_achat": "estimation honnête et ce que ça implique pour les prix"},
 "douleurs": [{"probleme": "", "preuve": "titre, extrait de script ou commentaire réel qui le montre"}],
 "desirs": [{"desir": "", "preuve": ""}],
 "sujets_porteurs": [{"sujet": "", "pourquoi": "", "exemples": ["titres réels"]}],
 "produits": [{"nom": "", "format": "ebook, mini-formation vidéo, programme X jours, guide audio, templates, coaching, communauté payante…", "promesse": "le résultat concret promis", "pour_qui": "", "pourquoi_ca_marchera": "lien direct avec les preuves", "contenu": ["modules ou chapitres"], "prix_fcfa": "", "prix_eur": "", "difficulte": "facile / moyen / difficile", "premier_pas": "action concrète pour le valider cette semaine"}],
 "meilleur_premier_produit": {"nom": "", "raison": ""},
 "plan_lancement": [{"etape": "", "detail": ""}],
 "strategie_vente": ["conseils concrets pour vendre via les vidéos, la bio, les lives, les commentaires épinglés, WhatsApp…"],
 "idees_videos_pour_vendre": ["titres de vidéos qui amènent naturellement vers le produit"],
 "autres_revenus": ["affiliation, partenariats, dons en live, abonnements…, adaptés à cette chaîne"],
 "pieges_a_eviter": [""]
}"""


AUDIT_MAX = 3000  # « toutes les vidéos » : plafond de sécurité


def audit_listing(platform, url, limit, sort="recent"):
    # « les plus vues » : on lit toute la liste puis on trie ; « les plus récentes » : les N premières suffisent
    end = AUDIT_MAX if sort == "popular" else limit
    opts = ydl_opts(platform, extract_flat="in_playlist", skip_download=True, ignoreerrors=True, playlistend=end)
    with yt_dlp.YoutubeDL(opts) as y:
        info = y.extract_info(url, download=False)
    if not info:
        opts.pop("ignoreerrors")
        with yt_dlp.YoutubeDL(opts) as y:
            info = y.extract_info(url, download=False)
    entries = flatten(info) if info.get("entries") is not None else [info]
    vids = [{"url": entry_url(e, platform), "title": (e.get("title") or e.get("description") or "").strip(),
             "views": e.get("view_count") or 0, "duration": e.get("duration") or 0} for e in entries]
    vids = [v for v in vids if v["url"]]
    total = len(vids)
    if sort == "popular":
        vids = sorted(vids, key=lambda v: v["views"], reverse=True)
    vids = vids[:limit]
    meta = {"total": info.get("playlist_count") or total, "name": info.get("channel") or info.get("uploader") or info.get("title") or url,
            "followers": info.get("channel_follower_count") or 0,
            "description": (info.get("description") or "").strip()[:700]}
    return meta, vids


FB_LINK = re.compile(r"https?://(?:[\w-]+\.)?(?:facebook\.com|fb\.watch|fb\.com)/\S+")


def _fb_num(s):
    s = re.sub(r"^[^\d]+", "", (s or "").replace("\u202f", " ").replace("\xa0", " ")).strip().lower()
    m = re.match(r"([\d\s.,]+)\s*([km]|mil|million)?", s)
    if not m:
        return 0
    n = m.group(1).replace(" ", "")
    mult = {"k": 1e3, "mil": 1e3, "m": 1e6, "million": 1e6}.get(m.group(2) or "", 1)
    if mult > 1:
        n = n.replace(",", ".")
    else:
        n = n.replace(",", "").replace(".", "")
    try:
        return int(float(n) * mult)
    except ValueError:
        return 0


def fb_page_meta(url):
    """Nom, abonnés et présentation de la page via les balises publiques (aperçu de lien)."""
    meta = {"name": "", "followers": 0, "description": ""}
    for ua in ("facebookexternalhit/1.1 (+http://www.facebook.com/externalhit_uatext.php)",
               "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126 Safari/537.36"):
        try:
            r = fb_http().get(url, headers={"User-Agent": ua, "Accept-Language": "fr-FR,fr;q=0.9"}, timeout=20)
        except requests.RequestException:
            continue
        h = r.text
        def og(p):
            m = re.search(r'<meta[^>]+property="og:' + p + r'"[^>]+content="([^"]*)"', h) or \
                re.search(r'<meta[^>]+content="([^"]*)"[^>]+property="og:' + p + r'"', h)
            return html.unescape(m.group(1)).strip() if m else ""
        title, desc = og("title"), og("description")
        if title and title.lower() not in ("facebook", "log in or sign up to view", "connexion"):
            meta["name"] = title
        if desc:
            meta["description"] = desc[:700]
            for word in (r"(?:followers|abonnés|personnes suivent)", r"(?:J[’']aime|likes)"):
                m = re.search(r"(\d[\d\s.,\u202f\xa0]*\s*(?:[kKmM]|mil|million)?)\s*" + word, desc)
                if m:
                    meta["followers"] = _fb_num(m.group(1))
                    break
        if meta["name"]:
            break
    return meta


def fb_video_info(url):
    with yt_dlp.YoutubeDL(ydl_opts("facebook", skip_download=True)) as y:
        e = y.extract_info(url, download=False)
    return {"url": e.get("webpage_url") or url, "title": (e.get("title") or e.get("description") or "").strip()[:200],
            "views": e.get("view_count") or 0, "duration": e.get("duration") or 0,
            "uploader": e.get("uploader") or e.get("channel") or ""}


FB_UAS = ("facebookexternalhit/1.1 (+http://www.facebook.com/externalhit_uatext.php)",
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126 Safari/537.36")


def fb_resolve(url):
    """Lien de partage (facebook.com/share/…, fb.me, m.facebook…) → vraie adresse de la page, du profil ou de la vidéo."""
    if not re.search(r"/share/|fb\.me/|l\.facebook\.com|m\.facebook\.com", url):
        return url
    for ua in FB_UAS:
        try:
            r = fb_http().get(url, headers={"User-Agent": ua, "Accept-Language": "fr-FR,fr;q=0.9"}, timeout=20,
                              allow_redirects=True)
            fin = r.url
            if "login" in fin:  # Facebook renvoie vers la connexion : l'adresse finale est souvent dans « next »
                m = re.search(r"[?&]next=([^&]+)", fin)
                fin = requests.utils.unquote(m.group(1)) if m else ""
            if not fin or "/share/" in fin:
                m = re.search(r'<meta[^>]+property="og:url"[^>]+content="([^"]+)"', r.text) or \
                    re.search(r'<link[^>]+rel="canonical"[^>]+href="([^"]+)"', r.text)
                fin = html.unescape(m.group(1)) if m else fin
            if fin and "facebook.com" in fin and "/share/" not in fin:
                return fin
        except requests.RequestException:
            continue
    return url


FB_VID_RX = [
    (re.compile(r"(?:\\?/|%2F)reel(?:\\?/|%2F)(\d{9,})"), "reel"),
    (re.compile(r"(?:\\?/|%2F)videos(?:\\?/|%2F)(?:[\w.\-]+(?:\\?/|%2F))?(\d{9,})"), "watch"),
    (re.compile(r"watch(?:\\?/|%2F)?(?:\?|%3F)v(?:=|%3D)(\d{9,})"), "watch"),
    (re.compile(r'"(?:video_id|videoID|videoId)"\s*:\s*"?(\d{9,})'), "watch"),
]
FB_MOBILE_UA = "Mozilla/5.0 (Linux; Android 13; SM-A536B) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Mobile Safari/537.36"
FB_DESK_UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"


def fb_headers(ua):
    """En-têtes d'un vrai Chrome : sans eux, Facebook répond « Error » (code 400)."""
    mob = "Mobile" in ua
    h = {"User-Agent": ua, "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8",
         "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
         "Accept-Encoding": "gzip, deflate", "Upgrade-Insecure-Requests": "1", "Cache-Control": "max-age=0"}
    if "Chrome" in ua:
        h.update({"Sec-Fetch-Dest": "document", "Sec-Fetch-Mode": "navigate", "Sec-Fetch-Site": "none",
                  "Sec-Fetch-User": "?1",
                  "sec-ch-ua": '"Not/A)Brand";v="8", "Chromium";v="126", "Google Chrome";v="126"',
                  "sec-ch-ua-mobile": "?1" if mob else "?0",
                  "sec-ch-ua-platform": '"Android"' if mob else '"Windows"'})
    return h


def fb_page_videos(page, limit, log=None):
    """Liens de vidéos / reels présents dans le code de la page (version ordinateur et version mobile)."""
    found, name = [], ""
    pid = re.search(r"[?&]id=(\d+)", page)
    if pid:
        bases = [(f"https://www.facebook.com/profile.php?id={pid.group(1)}", "&sk="),
                 (f"https://m.facebook.com/profile.php?id={pid.group(1)}", "&v=")]
    else:
        bases = [(page, "/"), (page.replace("www.facebook.com", "m.facebook.com"), "/")]
    tries = []
    for base, sep in bases:
        mob = "m.facebook" in base
        for tab in (("videos", "reels", "") if mob else ("videos", "reels_tab", "")):
            tries.append((base + (sep + tab if tab else ""), FB_MOBILE_UA if mob else FB_DESK_UA))
    tries.append((bases[0][0], FB_UAS[0]))  # aperçu de lien (souvent accepté même quand le reste est refusé)
    sess = fb_http()
    for u, ua in tries:
        if len(found) >= limit:
            break
        try:
            r = sess.get(u, headers=fb_headers(ua), timeout=25)
            h = r.text
        except requests.RequestException as e:
            if log:
                log(f"Facebook {u[:70]} : {str(e)[:80]}")
            continue
        if not name:
            t = re.search(r"<title[^>]*>([^<]{2,120})</title>", h)
            if t:
                nm = html.unescape(t.group(1)).split("|")[0].strip()
                if nm.lower() not in ("facebook", "log in or sign up to view", "connexion", "se connecter à facebook",
                                      "log into facebook", "error"):
                    name = nm
        before = len(found)
        for rx, kind in FB_VID_RX:
            for vid in rx.findall(h):
                link = f"https://www.facebook.com/reel/{vid}" if kind == "reel" else f"https://www.facebook.com/watch/?v={vid}"
                if link not in found and not any(vid in f for f in found):
                    found.append(link)
        if log:
            log(f"Facebook {u.split('facebook.com')[1][:60]} → code {r.status_code}, {len(h) // 1000} ko, "
                f"connexion demandée={'login' in r.url or 'login_form' in h}, vidéos +{len(found) - before}"
                + (f", titre « {re.sub(r'<[^>]+>', '', (re.search(r'<title[^>]*>(.*?)</title>', h, re.S) or [None, ''])[1])[:60]} »"
                   if r.status_code >= 400 else ""))
    return found[:limit], name


def facebook_listing(job):
    """Page Facebook : infos publiques de la page + vidéos (onglets Vidéos/Reels si accessibles) + liens collés."""
    url, limit = job["url"], job["limit"]
    if url:
        res = fb_resolve(url)
        if res != url:
            print(f"[analyse {job['id']}] lien Facebook résolu : {res[:150]}", flush=True)
        url = res
    m = re.search(r"facebook\.com/people/[^/]+/(\d+)", url) or re.search(r"facebook\.com/p/[^/?]*?-?(\d{10,})/?", url)
    if m:  # profil « people » → adresse classique avec l'identifiant
        url = f"https://www.facebook.com/profile.php?id={m.group(1)}"
    pid = re.search(r"[?&]id=(\d+)", url)
    page = f"https://www.facebook.com/profile.php?id={pid.group(1)}" if pid else url.split("?")[0].rstrip("/")
    is_page = not re.search(r"/(videos?|reels?|watch|share|posts|story)/|fb\.watch|/watch$", page)
    if job["source"] == "Ma page Facebook":
        is_page = False
        url = ""
    meta = fb_page_meta(page) if is_page else {"name": "", "followers": 0, "description": ""}
    vids, seen = [], set()
    if is_page:
        for tab in ():  # yt-dlp ne sait pas lister les onglets d'une page Facebook : on lit la page nous-mêmes
            try:
                opts = ydl_opts("facebook", extract_flat="in_playlist", skip_download=True, ignoreerrors=True, playlistend=limit)
                with yt_dlp.YoutubeDL(opts) as y:
                    info = y.extract_info(page + tab, download=False)
                for e in (flatten(info) if info and info.get("entries") is not None else []):
                    u = entry_url(e, "facebook")
                    if u and u not in seen:
                        seen.add(u)
                        vids.append({"url": u, "title": (e.get("title") or e.get("description") or "").strip(),
                                     "views": e.get("view_count") or 0, "duration": e.get("duration") or 0})
            except Exception as e:
                print(f"[analyse {job['id']}] Facebook {tab} : {str(e)[:120]}", flush=True)
        if not vids:
            try:
                extra, nm = fb_page_videos(page, min(limit, 20), log=lambda m: print(f"[analyse {job['id']}] {m}", flush=True))
                meta["name"] = meta["name"] or nm
                print(f"[analyse {job['id']}] Facebook : page « {meta['name'] or '?'} », {len(extra)} vidéos trouvées dans la page", flush=True)
            except Exception as e:
                extra = []
                print(f"[analyse {job['id']}] Facebook page : {str(e)[:120]}", flush=True)
            job["links"] = (job.get("links") or "") + "\n" + "\n".join(extra)
    links = list(dict.fromkeys(FB_LINK.findall(job.get("links") or "")))
    if not is_page and url:
        links.insert(0, url)
    for k, u in enumerate(links[:15], 1):
        job["step"] = f"Lecture de tes vidéos Facebook · {k}/{min(len(links), 15)}"
        try:
            v = fb_video_info(u)
            if v["url"] not in seen:
                seen.add(v["url"]); vids.append(v)
                meta["name"] = meta["name"] or v["uploader"]
        except Exception as e:
            print(f"[analyse {job['id']}] vidéo Facebook illisible : {str(e)[:120]}", flush=True)
    meta["name"] = meta["name"] or job["source"]
    if job.get("about"):
        meta["description"] = (meta["description"] + "\n" if meta["description"] else "") + job["about"][:1500]
    if not vids and not job.get("about") and not meta["description"]:
        if FB["status"] != "ok":
            raise RuntimeError("Facebook demande d'être connecté pour lire cette page. Clique sur « Connecter Facebook » "
                               "juste au-dessus et dépose les cookies d'un compte Facebook secondaire, puis relance. "
                               "Ou colle 3 à 10 liens de vidéos de la page dans « Liens de tes meilleures vidéos ».")
        raise RuntimeError("Facebook bloque la lecture automatique de cette page. Pour que l'analyse marche : colle 3 à 10 liens "
                           "de tes vidéos ou reels publics dans « Liens de tes meilleures vidéos » (sur ta vidéo : Partager → Copier le lien), "
                           "et/ou écris 2-3 phrases dans « Décris ta page », puis relance.")
    return meta, vids[:limit]


def audit_transcript(platform, url, lang, tmp):
    """Début du script d'une vidéo (sous-titres, sinon IA sur les 6 premières minutes)."""
    with yt_dlp.YoutubeDL(ydl_opts(platform, skip_download=True)) as y:
        info = y.extract_info(url, download=False)
        cap = pick_caption(info, lang)
        if cap:
            try:
                t = clean_caption_text(y.urlopen(cap[0]).read().decode("utf-8", "ignore"), cap[1])
                if len(t) > 80:
                    return t
            except Exception:
                pass
    if not GROQ_KEY:
        return ""
    d = tempfile.mkdtemp(dir=tmp)
    with yt_dlp.YoutubeDL(ydl_opts(platform, format="bestaudio/worst[ext=mp4]/worst/best",
                                   outtmpl=os.path.join(d, "a.%(ext)s"))) as y:
        y.extract_info(url, download=True)
    media = [f for f in glob.glob(os.path.join(d, "a.*")) if not f.endswith(".part")]
    if not media:
        return ""
    out = os.path.join(d, "clip.mp3")
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", media[0], "-t", "360", "-vn", "-ac", "1",
                    "-ar", "16000", "-b:a", "32k", out], check=True)
    return groq_transcribe(out, lang)


def audit_comments(url, n=30):
    opts = ydl_opts("youtube", skip_download=True, getcomments=True,
                    extractor_args={"youtube": {"max_comments": [str(n), str(n), "0", "0"], "comment_sort": ["top"]}})
    with yt_dlp.YoutubeDL(opts) as y:
        info = y.extract_info(url, download=False)
    cs = sorted(info.get("comments") or [], key=lambda c: c.get("like_count") or 0, reverse=True)
    return [(c.get("text") or "").strip().replace("\n", " ")[:220] for c in cs[:n] if (c.get("text") or "").strip()]


def parse_json_loose(t):
    t = re.sub(r"^```(?:json)?|```$", "", t.strip(), flags=re.M).strip()
    try:
        return json.loads(t)
    except Exception:
        a, b = t.find("{"), t.rfind("}")
        if a >= 0 and b > a:
            return json.loads(t[a:b + 1])
        raise


def fmt_num(n):
    n = int(n or 0)
    return f"{n / 1e6:.1f} M".replace(".", ",") if n >= 1e6 else f"{n / 1e3:.0f} k" if n >= 1e4 else str(n)


PLAT_NAME = {"youtube": "YouTube", "tiktok": "TikTok", "facebook": "Facebook"}


def run_audit_job(job):
    print(f"[analyse {job['id']}] {job['src_platform']} {job['url']} ({'toutes' if job.get('all') else job['limit']} vidéos, tri={job.get('sort')}, approfondie={job['deep']})", flush=True)
    tmp = tempfile.mkdtemp(dir=BASE)
    try:
        job["phase"] = "listing"
        big = job.get("all") or job.get("sort") == "popular" or job["limit"] > 200
        job["step"], job["pct"] = ("Lecture de toutes les vidéos de la chaîne… (1 à 3 minutes pour une grosse chaîne)"
                                   if big else "Lecture des vidéos de la chaîne…"), 5
        if job["src_platform"] == "facebook":
            meta, vids = facebook_listing(job)
        else:
            meta, vids = audit_listing(job["src_platform"], job["url"], job["limit"], job.get("sort") or "recent")
        if not vids and job["src_platform"] != "facebook":
            raise RuntimeError("Aucune vidéo trouvée sur cette chaîne ou ce compte.")
        job["source_name"] = meta["name"]
        job["phase"] = "transcribing"
        by_views = sorted(vids, key=lambda v: v["views"], reverse=True)
        has_views = any(v["views"] for v in vids)
        views = [v["views"] for v in vids if v["views"]]
        stats = {"videos": len(vids), "followers": meta["followers"],
                 "moyenne_vues": int(sum(views) / len(views)) if views else 0,
                 "top": [{"title": v["title"][:120], "views": v["views"], "url": v["url"]} for v in by_views[:5]] if has_views else []}
        job["stats"] = stats
        ordered = (by_views if has_views else vids) if job.get("sort") == "popular" else vids
        job["vids"] = [{"url": v["url"], "title": v.get("title") or "", "views": v.get("views") or 0}
                       for v in ordered if v.get("url")]
        scripts, comments = [], []
        if job["deep"]:
            pick = (by_views if has_views else vids)[:5]
            for k, v in enumerate(pick, 1):
                job["step"], job["pct"] = f"Lecture des scripts · vidéo {k}/{len(pick)}", 10 + k * 9
                try:
                    t = audit_transcript(job["src_platform"], v["url"], job["lang"], tmp)
                    if t:
                        scripts.append((v["title"], t[:1100]))
                except Exception as e:
                    msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")[:120]
                    print(f"[analyse {job['id']}] script ignoré : {msg}", flush=True)
                    if job["src_platform"] == "youtube" and is_bot_block(msg):
                        break
            if job["src_platform"] == "youtube":
                for k, v in enumerate(pick[:3], 1):
                    job["step"], job["pct"] = f"Lecture des commentaires · vidéo {k}/3", 58 + k * 5
                    try:
                        comments += audit_comments(v["url"], 25)
                    except Exception as e:
                        print(f"[analyse {job['id']}] commentaires ignorés : {str(e)[:120]}", flush=True)
        job["step"], job["pct"] = "Analyse de l'audience par l'IA…", 78
        lines = [f"{v['title'][:110]} | {fmt_num(v['views']) + ' vues' if v['views'] else 'vues inconnues'}"
                 + (f" | {int(v['duration'] // 60)} min" if v["duration"] else "")
                 for v in ((by_views if has_views else vids) if job.get("sort") == "popular" else vids)[:80]]
        data = [f"PLATEFORME : {PLAT_NAME.get(job['src_platform'], 'TikTok')}",
                f"NOM : {meta['name']}",
                f"ABONNÉS : {fmt_num(meta['followers']) if meta['followers'] else 'inconnu'}",
                f"VUES MOYENNES : {fmt_num(stats['moyenne_vues']) if stats['moyenne_vues'] else 'inconnues'}"]
        if meta["description"]:
            data.append(f"DESCRIPTION DE LA CHAÎNE / PAGE : {meta['description']}")
        if not lines:
            data.append("\n(Aucune vidéo lisible publiquement : appuie-toi sur la description de la page fournie par le créateur, "
                        "sans inventer de chiffres ni de titres.)")
        else:
            order = "les plus vues d'abord" if job.get("sort") == "popular" else "les plus récentes d'abord"
            data.append(f"\nVIDÉOS ({len(vids)} analysées sur {meta.get('total') or len(vids)} au total ; voici {len(lines)} titres, "
                        f"{order}) :\n" + "\n".join(lines))
        if scripts:
            data.append("\nDÉBUT DES SCRIPTS DES VIDÉOS LES PLUS VUES :\n" + "\n\n".join(f"« {t[:90]} » : {x}" for t, x in scripts))
        if comments:
            data.append("\nCOMMENTAIRES LES PLUS AIMÉS :\n" + "\n".join(f"- {c}" for c in comments[:45]))
        system = (
            "Tu es un expert en monétisation d'audience et en création de produits digitaux pour les créateurs "
            "francophones (Afrique francophone et diaspora). On te donne les données réelles d'une chaîne. "
            "Analyse la niche, l'audience, ses problèmes et ses envies, puis propose des produits digitaux "
            "qu'elle achètera vraiment. Règles : appuie chaque affirmation sur les données fournies (cite des titres, "
            "des extraits ou des commentaires réels dans les champs « preuve » et « pourquoi_ca_marchera ») ; "
            "n'invente aucun chiffre ni aucun commentaire ; propose entre 7 et 10 produits variés, du plus simple "
            "au plus ambitieux ; donne des prix réalistes pour le pouvoir d'achat de l'audience (FCFA et euros) ; "
            "sois concret, direct et actionnable ; plan de lancement en 5 à 8 étapes ; écris tout en français. "
            "Réponds UNIQUEMENT avec un objet JSON valide qui suit exactement cette structure :\n" + AUDIT_SCHEMA)
        raw = groq_chat([{"role": "system", "content": system}, {"role": "user", "content": "\n".join(data)[:14000]}],
                        max_tokens=7000, json_mode=True, tag="analyse")
        try:
            report = parse_json_loose(raw)
        except Exception:
            job["step"] = "Mise en forme du rapport…"
            raw = groq_chat([{"role": "system", "content": "Corrige ce texte pour qu'il devienne un objet JSON valide. Réponds uniquement avec le JSON."},
                             {"role": "user", "content": raw[:12000]}], max_tokens=7000, json_mode=True, tag="analyse")
            report = parse_json_loose(raw)
        report["_sources"] = {"videos": len(vids), "scripts": len(scripts), "commentaires": len(comments)}
        job["step"], job["pct"] = "Recherche de toutes les idées de produits…", 90
        try:
            report["banque_idees"] = gen_idea_bank(report, vids, meta)
        except Exception as e:
            print(f"[analyse {job['id']}] banque d'idées ignorée : {str(e)[:150]}", flush=True)
        job["report"] = report
        job["file"] = os.path.join(BASE, job["id"] + ".docx")
        job["filename"] = f"Monetisation_{re.sub(r'[^\w-]+', '_', meta['name'])[:30].strip('_') or 'chaine'}.docx"
        build_audit_docx(job, job["file"])
        job["phase"], job["pct"], job["step"] = "done", 100, "Rapport prêt"
        print(f"[analyse {job['id']}] terminée ({GOOD_MODEL['name']}) : {len(report.get('produits') or [])} produits, "
              f"{sum(len(t['idees']) for t in report.get('banque_idees') or [])} idées, "
              f"{len(scripts)} scripts, {len(comments)} commentaires", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        if job["src_platform"] == "youtube" and is_bot_block(msg):
            msg = bot_message()
        print(f"[analyse {job['id']}] erreur : {msg[:200]}", flush=True)
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        job["finished"] = time.time()


def gen_idea_bank(report, vids, meta):
    """Deuxième passe : un maximum d'idées de produits, classées par thème, à partir de TOUS les sujets de la chaîne."""
    titles = [v["title"][:100] for v in vids if v.get("title")][:260]
    n, a = report.get("niche") or {}, report.get("audience") or {}
    ctx = [f"CHAÎNE : {meta.get('name')}", f"NICHE : {n.get('principale', '')} ({', '.join(n.get('sous_niches') or [])})",
           f"AUDIENCE : {a.get('profil', '')} · {a.get('langue_pays', '')} · pouvoir d'achat : {a.get('pouvoir_achat', '')}",
           "PROBLÈMES : " + " ; ".join(d.get("probleme", "") for d in report.get("douleurs") or []),
           "ENVIES : " + " ; ".join(d.get("desir", "") for d in report.get("desirs") or []),
           f"\nTITRES DES VIDÉOS ({len(titles)}) :\n" + "\n".join(titles)]
    system = ("Tu es un expert francophone des produits digitaux pour l'Afrique francophone et la diaspora. À partir des "
              "sujets réellement abordés par cette chaîne, trouve le PLUS GRAND NOMBRE possible d'idées de produits à vendre "
              "à son audience : ebooks surtout, mais aussi guides pratiques, programmes de X jours, checklists, mini-formations, "
              "packs de modèles, prières/rituels/méthodes selon la niche. Regroupe-les par thème (chaque thème vient des "
              "vidéos). Vise 8 à 12 thèmes et 5 à 8 idées par thème (50 idées ou plus au total), sans doublons, chacune "
              "précise et vendable, avec un titre accrocheur et naturel (majuscule au début). Prix réalistes en FCFA. "
              "Réponds UNIQUEMENT en JSON : {\"themes\": [{\"theme\": \"\", \"pourquoi\": \"1 phrase : ce qui montre "
              "que l'audience aime ce thème\", \"idees\": [{\"titre\": \"\", \"format\": \"ebook, guide, programme…\", "
              "\"promesse\": \"résultat concret en 1 phrase\", \"prix_fcfa\": \"\"}]}]}")
    raw = groq_chat([{"role": "system", "content": system}, {"role": "user", "content": "\n".join(ctx)[:16000]}],
                    max_tokens=9000, json_mode=True, tag="analyse")
    themes = (parse_json_loose(raw).get("themes") or [])
    out = []
    for t in themes:
        ids = [i for i in (t.get("idees") or []) if isinstance(i, dict) and i.get("titre")]
        if ids:
            out.append({"theme": t.get("theme", ""), "pourquoi": t.get("pourquoi", ""), "idees": ids})
    return out


def build_ideas_docx(report, name, path):
    """Document Word avec TOUTES les idées de produits (produits détaillés + banque d'idées par thème)."""
    doc = Document()
    doc.styles["Normal"].font.name, doc.styles["Normal"].font.size = "Calibri", Pt(11)
    doc.add_heading(f"Idées de produits — {name}", 0)
    bank = report.get("banque_idees") or []
    total = len(report.get("produits") or []) + sum(len(t["idees"]) for t in bank)
    p = doc.add_paragraph()
    r_ = p.add_run(f"{total} idées · {datetime.datetime.now().strftime('%d/%m/%Y')}")
    r_.font.color.rgb, r_.font.size = RGBColor(0x66, 0x66, 0x66), Pt(10)
    if report.get("produits"):
        doc.add_heading("Les produits recommandés (détaillés)", 1)
        for i, pr in enumerate(report["produits"], 1):
            q = doc.add_paragraph(style="List Number")
            q.add_run(pr.get("nom", "")).bold = True
            extra = " · ".join(x for x in (pr.get("format"), pr.get("prix_fcfa")) if x)
            if extra:
                q.add_run(f"  ({extra})")
            if pr.get("promesse"):
                doc.add_paragraph(pr["promesse"])
    k = 0
    for t in bank:
        doc.add_heading(t["theme"], 1)
        if t.get("pourquoi"):
            it = doc.add_paragraph().add_run(t["pourquoi"])
            it.italic = True
        for idea in t["idees"]:
            k += 1
            q = doc.add_paragraph()
            q.add_run(f"{k}. {idea.get('titre', '')}").bold = True
            extra = " · ".join(x for x in (idea.get("format"), idea.get("prix_fcfa")) if x)
            if extra:
                q.add_run(f"  ({extra})")
            if idea.get("promesse"):
                q.add_run("\n" + idea["promesse"])
    doc.save(path)


@app.post("/api/ideas/docx")
def ideas_docx():
    if not authed():
        return "Non connecté", 401
    d = request.get_json(force=True, silent=True) or {}
    rep = d.get("report") or {}
    if not isinstance(rep, dict) or not (rep.get("produits") or rep.get("banque_idees")):
        return "Aucune idée à exporter", 400
    name = (d.get("name") or "ma chaine")[:60]
    path = os.path.join(tempfile.mkdtemp(dir=BASE), "idees.docx")
    build_ideas_docx(rep, name, path)
    safe = re.sub(r"[^\w-]+", "_", name)[:30].strip("_") or "chaine"
    return send_file(path, as_attachment=True, download_name=f"Idees_produits_{safe}.docx")


def build_audit_docx(job, path):
    r = job["report"]
    doc = Document()
    doc.styles["Normal"].font.name, doc.styles["Normal"].font.size = "Calibri", Pt(11)
    doc.add_heading(f"Monétisation — {job['source_name']}", 0)
    meta = doc.add_paragraph()
    src = r.get("_sources", {})
    m = meta.add_run(f"{PLAT_NAME.get(job['src_platform'], 'TikTok')} · {src.get('videos', 0)} vidéos, "
                     f"{src.get('scripts', 0)} scripts, {src.get('commentaires', 0)} commentaires analysés · "
                     f"{datetime.datetime.now().strftime('%d/%m/%Y')}")
    m.font.color.rgb, m.font.size = RGBColor(0x66, 0x66, 0x66), Pt(10)

    def h(t):
        doc.add_heading(t, 1)

    def bullets(items):
        for x in items or []:
            if x:
                doc.add_paragraph(str(x), style="List Bullet")

    def kv(label, val):
        if val:
            p = doc.add_paragraph()
            p.add_run(label + " : ").bold = True
            p.add_run(", ".join(val) if isinstance(val, list) else str(val))

    if r.get("resume"):
        doc.add_paragraph(r["resume"])
    best = r.get("meilleur_premier_produit") or {}
    if best.get("nom"):
        h("Le produit à lancer en premier")
        p = doc.add_paragraph()
        p.add_run(best["nom"]).bold = True
        doc.add_paragraph(best.get("raison", ""))
    n, a = r.get("niche") or {}, r.get("audience") or {}
    h("Niche et audience")
    kv("Niche", n.get("principale")); kv("Sous-niches", n.get("sous_niches")); kv("Positionnement", n.get("positionnement"))
    kv("Profil", a.get("profil")); kv("Langue et pays", a.get("langue_pays")); kv("Niveau", a.get("niveau"))
    kv("Motivations", a.get("motivations")); kv("Pouvoir d'achat", a.get("pouvoir_achat"))
    for title, key, field in (("Ce qui fait mal à ton audience", "douleurs", "probleme"), ("Ce que ton audience veut", "desirs", "desir")):
        if r.get(key):
            h(title)
            for d in r[key]:
                p = doc.add_paragraph(style="List Bullet")
                p.add_run(d.get(field, "")).bold = True
                if d.get("preuve"):
                    p.add_run(f" — {d['preuve']}")
    if r.get("sujets_porteurs"):
        h("Les sujets qui marchent")
        for t in r["sujets_porteurs"]:
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(t.get("sujet", "")).bold = True
            p.add_run(f" — {t.get('pourquoi', '')}")
    if r.get("produits"):
        h("Produits digitaux recommandés")
        for i, pr in enumerate(r["produits"], 1):
            doc.add_heading(f"{i}. {pr.get('nom', '')}", 2)
            kv("Format", pr.get("format")); kv("Promesse", pr.get("promesse")); kv("Pour qui", pr.get("pour_qui"))
            kv("Pourquoi ça marchera", pr.get("pourquoi_ca_marchera"))
            kv("Prix conseillé", " / ".join(x for x in (pr.get("prix_fcfa"), pr.get("prix_eur")) if x))
            kv("Difficulté", pr.get("difficulte")); kv("Premier pas", pr.get("premier_pas"))
            if pr.get("contenu"):
                doc.add_paragraph().add_run("Contenu :").bold = True
                bullets(pr["contenu"])
    if r.get("banque_idees"):
        h(f"Toutes les idées de produits ({sum(len(t['idees']) for t in r['banque_idees'])})")
        k = 0
        for t in r["banque_idees"]:
            doc.add_heading(t["theme"], 2)
            for idea in t["idees"]:
                k += 1
                p = doc.add_paragraph()
                p.add_run(f"{k}. {idea.get('titre', '')}").bold = True
                if idea.get("promesse"):
                    p.add_run(f" — {idea['promesse']}")
                if idea.get("prix_fcfa"):
                    p.add_run(f" ({idea['prix_fcfa']})")
    if r.get("plan_lancement"):
        h("Plan de lancement")
        for i, st in enumerate(r["plan_lancement"], 1):
            p = doc.add_paragraph()
            p.add_run(f"{i}. {st.get('etape', '')} : ").bold = True
            p.add_run(st.get("detail", ""))
    for title, key in (("Comment vendre", "strategie_vente"), ("Idées de vidéos pour vendre", "idees_videos_pour_vendre"),
                       ("Autres sources de revenus", "autres_revenus"), ("Pièges à éviter", "pieges_a_eviter")):
        if r.get(key):
            h(title)
            bullets(r[key])
    doc.save(path)


@app.post("/api/audit")
def start_audit():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée : l'analyse est impossible."), 400
    cleanup()
    d = request.get_json(force=True)
    platform = d.get("platform") if d.get("platform") in ("tiktok", "facebook") else "youtube"
    raw = (d.get("source") or "").strip()
    links, about = (d.get("links") or "").strip()[:6000], (d.get("about") or "").strip()[:1500]
    if not raw and platform == "facebook":
        first = FB_LINK.search(links)
        raw = first.group(0) if first else ("Ma page Facebook" if about else "")
    if not raw:
        return jsonify(error="Colle le lien ou le nom de ta chaîne, de ton compte ou de ta page."), 400
    if any(j["platform"] == "audit" and j["phase"] in ("queued", "listing", "transcribing") for j in JOBS.values()):
        return jsonify(error="Une analyse est déjà en cours. Attends qu'elle se termine."), 409
    try:
        limit = AUDIT_MAX if d.get("all") else max(5, min(int(d.get("limit") or 40), AUDIT_MAX))
    except ValueError:
        limit = 40
    job = {"id": uuid.uuid4().hex[:12], "platform": "audit", "src_platform": platform, "source": raw,
           "url": normalize_source(platform, raw, "videos"), "limit": limit, "deep": bool(d.get("deep", True)),
           "sort": "popular" if d.get("sort") == "popular" else "recent", "all": bool(d.get("all")),
           "lang": (d.get("lang") or "").strip()[:5], "phase": "queued", "items": [], "source_name": raw,
           "links": links, "about": about,
           "error": "", "created": time.time(), "step": "En attente…", "pct": 0}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_audit_job, args=(job,), daemon=True).start()
    return jsonify(job_id=job["id"])


# ------------------------------------------------ tous les scripts des vidéos analysées (Monétiser)
def build_scripts_pdf(job, path):
    """PDF propre : page de titre, sommaire, puis chaque script complet."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import cm
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
    from xml.sax.saxutils import escape as x
    fd = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")
    for n, f in (("K-R", "DMSans-Regular.ttf"), ("K-B", "DMSans-Bold.ttf"), ("K-T", "Outfit-ExtraBold.ttf")):
        try:
            pdfmetrics.getFont(n)
        except KeyError:
            pdfmetrics.registerFont(TTFont(n, os.path.join(fd, f)))
    ink, acc, mute = colors.HexColor("#14161C"), colors.HexColor("#E8473B"), colors.HexColor("#6B7280")
    st = {"t": ParagraphStyle("t", fontName="K-T", fontSize=30, leading=36, textColor=ink, spaceAfter=10),
          "s": ParagraphStyle("s", fontName="K-R", fontSize=12, leading=17, textColor=mute, spaceAfter=4),
          "h": ParagraphStyle("h", fontName="K-T", fontSize=17, leading=22, textColor=ink, spaceBefore=6, spaceAfter=3),
          "m": ParagraphStyle("m", fontName="K-R", fontSize=8.5, leading=12, textColor=mute, spaceAfter=10),
          "b": ParagraphStyle("b", fontName="K-R", fontSize=10.5, leading=16, textColor=ink, spaceAfter=7),
          "i": ParagraphStyle("i", fontName="K-R", fontSize=9.5, leading=14, textColor=ink, leftIndent=8),
          "k": ParagraphStyle("k", fontName="K-B", fontSize=9, leading=12, textColor=acc, spaceAfter=2)}
    done = [i for i in job["items"] if i["status"] == "done"]
    els = [Spacer(1, 5 * cm), Paragraph("TOUS LES SCRIPTS", st["k"]), Paragraph(x(job["source_name"]), st["t"]),
           Paragraph(f"{len(done)} script{'s' if len(done) > 1 else ''} complet{'s' if len(done) > 1 else ''} · "
                     f"{'les plus vues d’abord' if job.get('sort') == 'popular' else 'les plus récentes d’abord'}", st["s"]),
           Paragraph(datetime.date.today().strftime("%d/%m/%Y") + " · Kopi", st["s"]), PageBreak(),
           Paragraph("Sommaire", st["h"]), Spacer(1, 6)]
    for n, it in enumerate(done, 1):
        v = f" · {fmt_num(it['views'])} vues" if it.get("views") else ""
        els.append(Paragraph(f"<font name='K-B'>{n}.</font> {x((it['title'] or '')[:110])}<font color='#6B7280'>{v}</font>", st["i"]))
    for n, it in enumerate(done, 1):
        els += [PageBreak(), Paragraph(f"SCRIPT {n}", st["k"]), Paragraph(x((it["title"] or "")[:200]), st["h"]),
                Paragraph(x(it["url"]) + (f" · {fmt_num(it['views'])} vues" if it.get("views") else "")
                          + (f" · {x(it['method'])}" if it.get("method") else ""), st["m"])]
        els += [Paragraph(x(p), st["b"]) for p in paragraphs(it["text"])]

    def foot(c, d):
        c.saveState()
        c.setFont("K-R", 8)
        c.setFillColor(mute)
        c.drawString(2 * cm, 1.2 * cm, (job["source_name"] or "")[:80])
        c.drawRightString(A4[0] - 2 * cm, 1.2 * cm, str(d.page))
        c.restoreState()
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=2.2 * cm, rightMargin=2.2 * cm, topMargin=2 * cm,
                            bottomMargin=2 * cm, title=f"Scripts — {job['source_name']}", author="Kopi")
    doc.build(els, onFirstPage=lambda c, d: None, onLaterPages=foot)


def run_scripts_list_job(job):
    print(f"[scripts {job['id']}] « {job['source_name']} » : {len(job['items'])} vidéos", flush=True)
    try:
        job["persist"] = True
        ST.save_job(job, "scripts", "running", job_params(job))
        ST.save_items(job)
        transcribe_and_finish(job, pdf=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        print(f"[scripts {job['id']}] erreur : {msg[:200]}", flush=True)
        job["phase"], job["error"] = "error", msg[:300]
        ST.save_job(job, "scripts", "error", job_params(job))
    job["finished"] = time.time()


@app.post("/api/job/<jid>/allscripts")
def audit_all_scripts(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    a = JOBS.get(jid)
    if not a or a.get("platform") != "audit" or not a.get("vids"):
        return jsonify(error="Analyse introuvable (le serveur a peut-être redémarré). Relance l'analyse."), 404
    run = next((j for j in JOBS.values() if j.get("from_audit") == jid and not j.get("finished")), None)
    if run:
        return jsonify(job_id=run["id"])
    d = request.get_json(force=True, silent=True) or {}
    try:
        n = int(d.get("count") or 0)
    except ValueError:
        n = 0
    vids = a["vids"][:n] if n > 0 else a["vids"]
    plat = a["src_platform"]
    job = {"id": uuid.uuid4().hex[:12], "platform": plat, "source": a["source"], "url": a["url"],
           "limit": len(vids), "sort": a.get("sort") or "recent", "lang": a.get("lang") or "", "phase": "queued",
           "error": "", "source_name": a.get("source_name") or a["source"], "created": time.time(), "from_audit": jid,
           "items": [{"n": i + 1, "url": v["url"], "title": v["title"], "views": v.get("views") or 0,
                      "status": "pending", "msg": "", "method": "", "text": ""} for i, v in enumerate(vids)]}
    with LOCK:
        JOBS[job["id"]] = job
    a["scripts_job"] = job["id"]
    threading.Thread(target=run_scripts_list_job, args=(job,), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.get("/api/job/<jid>/progress")
def job_progress(jid):
    """État léger (sans la liste des vidéos), pour les gros lots."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j:
        return jsonify(error="Tâche introuvable (le serveur a peut-être redémarré)."), 404
    its = j.get("items") or []
    cnt = {k: sum(1 for i in its if i["status"] == k) for k in ("done", "error", "empty", "working")}
    return jsonify(phase=j["phase"], error=j["error"], total=len(its), done=cnt["done"],
                   failed=cnt["error"] + cnt["empty"], working=cnt["working"], seq=j.get("seq", 0),
                   need_known=bool(j.get("await_known") and its and not j["known_evt"].is_set()),
                   step=j.get("step", ""),
                   has_pdf=bool(j.get("pdf")), source_name=j.get("source_name"))


@app.get("/api/job/<jid>/pdf")
def job_pdf(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    if not j or not j.get("pdf") or not os.path.exists(j["pdf"]):
        return "Fichier introuvable", 404
    return send_file(j["pdf"], as_attachment=True, download_name=(j.get("filename") or "Scripts.docx")[:-5] + ".pdf")


# ------------------------------------------------ créateur d'ebook
import ebook as EB


class EbookPaused(Exception):
    pass


def build_draft_pdf(st, ctx, out):
    """Construit un PDF « version inachevée » avec tout ce qui est déjà écrit."""
    plan = st.get("plan") or {}
    chs = []
    for c in plan.get("chapitres") or []:
        txt = c.get("texte") or "\n\n".join(c.get("parts") or [])
        if txt.strip():
            chs.append(dict(c, texte=txt, img=c.get("img") if c.get("img") and os.path.exists(c.get("img")) else None))
    if not chs and not st.get("intro"):
        raise RuntimeError("Rien n'est encore écrit : attends la fin du premier chapitre.")
    uni, pal = EB.resolve_design(plan.get("design"))
    cover = out + ".cover.jpg"
    cw, chh = EB.cover_size(uni)
    EB.make_art(pal, cover, cw, chh, 7)
    book = {"titre": plan.get("titre") or ctx.get("title") or "Ebook", "sous_titre": plan.get("sous_titre", ""),
            "pour_qui": plan.get("pour_qui", ""), "benefices": plan.get("ce_que_tu_vas_obtenir") or [],
            "avertissement": plan.get("avertissement", ""), "univers": uni, "colors": pal,
            "etiquette": "Version inachevée", "auteur": ctx.get("author") or "", "boutique": "",
            "cover_img": cover, "intro": st.get("intro") or "", "chapitres": chs,
            "bonus_titre": (plan.get("bonus") or {}).get("titre") if st.get("bonus") else None,
            "bonus_texte": st.get("bonus") or "", "conclusion": st.get("concl") or "",
            "autres_produits": [], "credits": []}
    EB.build_pdf(book, out)
    return book["titre"], len(chs)


@app.post("/api/job/<jid>/pause")
def pause_ebook(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "ebook" or j.get("phase") not in ("queued", "transcribing"):
        return jsonify(error="Aucune création en cours à mettre en pause."), 404
    j["pause_req"] = True
    j["step"] = "Mise en pause… (Kopi termine la partie en cours)"
    return jsonify(ok=True)


@app.route("/api/ebook/draft", methods=["POST"])
@app.route("/api/job/<jid>/draft", methods=["GET"])
def ebook_draft(jid=None):
    """PDF du livre tel qu'il est : depuis le serveur (jid) ou depuis la sauvegarde du navigateur (POST)."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    if jid:
        j = JOBS.get(jid)
        if not j or not (j.get("st") or {}).get("plan"):
            return jsonify(error="Ce livre n'est plus sur le serveur."), 404
        st, ctx = j["st"], j.get("ctx") or {}
    else:
        d = request.get_json(force=True, silent=True) or {}
        st, ctx = d.get("st") or {}, d.get("ctx") or {}
        if not isinstance(st.get("plan"), dict):
            return jsonify(error="Sauvegarde introuvable."), 400
    tmp = tempfile.mkdtemp(dir=BASE)
    out = os.path.join(tmp, "brouillon.pdf")
    try:
        title, n = build_draft_pdf(st, ctx, out)
    except Exception as e:
        return jsonify(error=str(e)[:200]), 400
    safe = re.sub(r"[^\w-]+", "_", title)[:50].strip("_") or "ebook"
    return send_file(out, as_attachment=True, download_name=f"{safe}_inacheve_{n}ch.pdf", mimetype="application/pdf", max_age=0)


def run_ebook_job(job, ctx):
    print(f"[ebook {job['id']}] « {ctx['title']} » · {job['pages']} pages · images={job['images']}", flush=True)
    d = os.path.join(BASE, "e_" + job["id"])
    os.makedirs(d, exist_ok=True)
    job["dir"] = d
    def chat(m, **k):
        if job.get("pause_req"):
            raise EbookPaused()
        return groq_chat(m, tag="ebook", **k)
    try:
        job["phase"], job["error"], job["resumable"] = "transcribing", "", False
        job["paused"], job["pause_req"] = False, False
        st = job.setdefault("st", {})  # état conservé : une reprise repart d'ici
        if not st.get("plan"):
            job["step"], job["pct"] = "Conception du plan du livre…", 4
            raw, n_ch = EB.gen_plan(chat, ctx, job["pages"])
            plan = parse_json_loose(raw)
            chs = [c for c in (plan.get("chapitres") or []) if c.get("titre")][:20]
            if len(chs) < 3:
                raise RuntimeError("Le plan proposé par l'IA est incomplet. Relance la création.")
            plan["chapitres"] = chs
            if ctx.get("keep_title"):
                plan["titre"] = ctx["title"]  # le titre choisi par l'auteur est conservé tel quel
            st["plan"] = plan
        plan = st["plan"]
        chs = plan["chapitres"]
        job["toc"] = [c["titre"] for c in chs]
        job["book_title"] = plan.get("titre") or ctx["title"]
        total = job["pages"] * 190
        w_intro, w_bonus, w_concl = 380, max(300, min(900, total // 12)), 320
        w_ch = max(500, (total - w_intro - w_bonus - w_concl) // len(chs))
        steps = len(chs) + 3 + (len(chs) + 1 if job["images"] else 0)
        done = [sum(1 for k in ("intro", "bonus", "concl") if st.get(k)) + sum(1 for c in chs if c.get("texte"))]

        def tick(label):
            done[0] += 1
            job["step"], job["pct"] = label, 6 + int(done[0] / steps * 86)
        if not st.get("intro"):
            job["step"] = "Rédaction de l'introduction…"
            st["intro"] = EB.gen_section(chat, plan, ctx, "intro", w_intro); tick("Introduction écrite")
        intro = st["intro"]
        for k, c in enumerate(chs):
            if c.get("texte"):
                continue
            prev = chs[k - 1]["titre"] if k else ""
            secs = [x for x in (c.get("sections") or []) if x][:8]
            if w_ch > 1700 and len(secs) >= 2:
                # chapitre long : une partie à la fois, sinon l'IA raccourcit
                parts = c.setdefault("parts", [])
                for j, sec in enumerate(secs):
                    if j < len(parts):
                        continue
                    job["step"] = f"Chapitre {k + 1}/{len(chs)} · partie {j + 1}/{len(secs)} · {sec[:50]}"
                    parts.append(EB.gen_section(chat, plan, ctx, "part", w_ch // len(secs), idx=k, prev=prev, part=j))
                c["texte"] = "\n\n".join(parts)
            else:
                job["step"] = f"Rédaction du chapitre {k + 1}/{len(chs)} · {c['titre'][:60]}"
                c["texte"] = EB.gen_section(chat, plan, ctx, "chapter", w_ch, idx=k, prev=prev)
            tick(f"Chapitre {k + 1} écrit")
        if not st.get("bonus"):
            job["step"] = "Rédaction du bonus…"
            st["bonus"] = EB.gen_section(chat, plan, ctx, "bonus", w_bonus); tick("Bonus écrit")
        bonus = st["bonus"]
        if not st.get("concl"):
            job["step"] = "Rédaction de la conclusion…"
            st["concl"] = EB.gen_section(chat, plan, ctx, "conclusion", w_concl); tick("Conclusion écrite")
        concl = st["concl"]
        uni, pal = EB.resolve_design(plan.get("design"))
        job["univers"] = EB.STYLES[uni]["label"]
        seed = random.randint(1, 10 ** 6)
        cover = os.path.join(d, "cover.jpg")
        cw, chh = EB.cover_size(uni)
        imgs_ok = 0
        credits, used = [], set()
        src_count = {"google": 0, "ia": 0, "pexels": 0, "pixabay": 0, "web": 0, "libre": 0}
        if job["images"]:
            job["step"] = "Création de la couverture…"
            cprompt = plan.get("cover_prompt") or ctx["title"]
            if GEMINI_KEY and EB.fetch_gemini(cprompt, cw, chh, cover, GEMINI_KEY, log=print, uni=uni):
                src_count["google"] += 1
            elif EB.fetch_cloudflare(cprompt, cw, chh, cover, CF_ACCOUNT, CF_TOKEN, log=print, uni=uni, seed=seed):
                src_count["ia"] += 1
            elif EB.fetch_image(cprompt, cw, chh, seed, cover, log=print, uni=uni):
                src_count["libre"] += 1
            elif PIXABAY_KEY and (cr := EB.fetch_pixabay(chs[0].get("photo_query") or ctx["title"], cover, PIXABAY_KEY, used,
                                                         log=print, orientation="vertical")):
                credits.append(cr); src_count["pixabay"] += 1
            else:
                EB.make_art(pal, cover, cw, chh, seed)
            tick("Couverture prête")
            for k, c in enumerate(chs):
                job["step"] = f"Image du chapitre {k + 1}/{len(chs)}…"
                pth = os.path.join(d, f"ch{k + 1}.jpg")
                ok = False
                q = c.get("photo_query") or c.get("image_prompt") or c["titre"]
                ih = 896 if uni in ("sacre", "luxe") else 720
                if job.get("chapter_images") == "google" and GEMINI_KEY:
                    if EB.fetch_gemini(c.get("image_prompt") or c["titre"], 1280, ih, pth, GEMINI_KEY, log=print, uni=uni, size="1K"):
                        src_count["google"] += 1; ok = True
                if not ok and job.get("chapter_images") in ("ia", "google") and \
                        EB.fetch_cloudflare(c.get("image_prompt") or c["titre"], 1280, ih, pth, CF_ACCOUNT, CF_TOKEN,
                                            log=print, uni=uni, seed=seed + k + 1):
                    src_count["ia"] += 1; ok = True
                order = ["web", "pixabay", "pexels"] if job.get("chapter_images") == "web" else ["pixabay", "pexels", "web"]
                for prov in order:
                    if ok:
                        break
                    cr = None
                    if prov == "web":
                        cr = EB.fetch_openverse(q, pth, used, log=print)
                    elif prov == "pixabay" and PIXABAY_KEY:
                        cr = EB.fetch_pixabay(q, pth, PIXABAY_KEY, used, log=print)
                    elif prov == "pexels" and PEXELS_KEY:
                        cr = EB.fetch_pexels(q, pth, PEXELS_KEY, used, log=print)
                    if cr:
                        credits.append(cr); src_count[{"web": "web"}.get(prov, prov)] += 1; ok = True
                if not ok and EB.fetch_cloudflare(c.get("image_prompt") or c["titre"], 1280, ih, pth, CF_ACCOUNT, CF_TOKEN,
                                                  log=print, uni=uni, seed=seed + k + 1):
                    src_count["ia"] += 1; ok = True
                if not ok and job.get("chapter_images") != "google" and \
                        EB.fetch_image(c.get("image_prompt") or c["titre"], 1280, ih, seed + k + 1, pth, log=print, uni=uni):
                    src_count["libre"] += 1; ok = True
                c["img"] = pth if ok else None  # pas de visuel de remplissage : ouverture sobre sans image
                tick(f"Image {k + 1} prête")
            if CF_ACCOUNT and CF_TOKEN and not EB._down("cloudflare"):
                job["step"] = "Choix des illustrations du texte…"
                try:
                    per = 2 if len(chs) <= 12 else 1
                    ips = EB.gen_inline_prompts(chat, plan, chs, per)
                except Exception as e:
                    print(f"[ebook {job['id']}] illustrations du texte ignorées : {str(e)[:120]}", flush=True)
                    ips = {}
                n_tot, n_done = sum(len(v) for v in ips.values()), 0
                for k, c in enumerate(chs, 1):
                    c["inline"] = []
                    for j, it in enumerate(ips.get(k) or []):
                        if EB._down("cloudflare"):
                            break
                        n_done += 1
                        job["step"] = f"Illustrations du texte · {n_done}/{n_tot}"
                        pth = os.path.join(d, f"ch{k}_in{j + 1}.jpg")
                        if EB.fetch_cloudflare(it["prompt"], 1280, 720, pth, CF_ACCOUNT, CF_TOKEN, log=print, uni=uni,
                                               seed=seed + 100 * k + j):
                            c["inline"].append({"partie": it["partie"], "img": pth}); src_count["ia"] += 1
        else:
            EB.make_art(pal, cover, cw, chh, seed)
        imgs_ok = sum(src_count.values())
        job["img_sources"] = src_count
        job["images_ok"] = imgs_ok
        job["step"], job["pct"] = "Mise en page du PDF…", 94
        others = [o for o in ctx.get("others") or [] if o.get("nom") and o.get("nom") != ctx.get("title")]
        book = {"titre": plan.get("titre") or ctx["title"], "sous_titre": plan.get("sous_titre", ""),
                "pour_qui": plan.get("pour_qui", ""), "benefices": plan.get("ce_que_tu_vas_obtenir") or [],
                "avertissement": plan.get("avertissement", ""), "univers": uni, "colors": pal,
                "etiquette": (plan.get("design") or {}).get("etiquette") or "Guide pratique",
                "auteur": ctx.get("author") or "", "boutique": ctx.get("shop") or "", "cover_img": cover,
                "intro": intro, "chapitres": chs, "bonus_titre": (plan.get("bonus") or {}).get("titre"),
                "bonus_texte": bonus, "conclusion": concl, "autres_produits": others, "credits": credits}
        safe = re.sub(r"[^\w-]+", "_", book["titre"])[:50].strip("_") or "ebook"
        job["pdf"] = os.path.join(d, safe + ".pdf")
        job["docx"] = os.path.join(d, safe + ".docx")
        job["safe"] = safe
        EB.build_pdf(book, job["pdf"])
        EB.build_docx(book, job["docx"])
        job["cover"] = cover
        try:  # aperçu = vraie première page du PDF (avec le titre)
            import pypdfium2 as pdfium
            pdf = pdfium.PdfDocument(job["pdf"])
            prev = os.path.join(d, "preview.jpg")
            pdf[0].render(scale=1.1).to_pil().convert("RGB").save(prev, "JPEG", quality=85)
            job["cover"] = prev
            hd = os.path.join(d, "cover_hd.jpg")
            pdf[0].render(scale=2.6).to_pil().convert("RGB").save(hd, "JPEG", quality=92)
            job["cover_hd"] = hd
            pdf.close()
        except Exception as e:
            print(f"[ebook {job['id']}] aperçu impossible : {e}", flush=True)
        try:
            from pypdf import PdfReader
            job["page_count"] = len(PdfReader(job["pdf"]).pages)
        except Exception:
            job["page_count"] = 0
        job["meta"] = {"title": book["titre"], "subtitle": book["sous_titre"], "benefits": book["benefices"],
                       "toc": job["toc"], "univers": uni, "colors": pal, "label": book["etiquette"],
                       "author": book["auteur"], "pages": job.get("page_count"), "pour_qui": book["pour_qui"],
                       "audience": ctx.get("audience") or {}, "niche": ctx.get("niche"),
                       "douleurs": ctx.get("douleurs") or [], "desirs": ctx.get("desirs") or []}
        job["phase"], job["pct"], job["step"] = "done", 100, "Ebook prêt"
        print(f"[ebook {job['id']}] terminé ({GOOD_MODEL['name']}) : {job.get('page_count')} pages, "
              f"{imgs_ok} illustrations IA, {os.path.getsize(job['pdf']) // 1024} Ko", flush=True)
    except Exception as e:
        msg = str(e)
        paused = isinstance(e, EbookPaused)
        print(f"[ebook {job['id']}] {'mis en pause' if paused else 'erreur : ' + msg[:300]}", flush=True)
        job["pause_req"] = False
        if job.get("st", {}).get("plan"):
            job["resumable"] = True
            job["paused"] = True
            written, tot = _written(job), len(job["st"]["plan"]["chapitres"])
            if paused:
                msg = f"Création en pause : {written}/{tot} chapitres écrits."
            elif "limite" in msg.lower() or "groq" in msg.lower():
                msg = (f"Pause automatique : la limite gratuite de Groq est atteinte. {written}/{tot} chapitres sont écrits "
                       "et gardés. Tu peux télécharger le livre inachevé maintenant, puis reprendre plus tard "
                       "(la limite se recharge petit à petit, compte quelques heures).")
            else:
                msg += f" Rien n'est perdu : {written}/{tot} chapitres écrits. Tu peux reprendre ou télécharger le livre inachevé."
        job["phase"], job["error"] = "error", msg[:600]
    finally:
        job["finished"] = time.time()


@app.post("/api/ebook")
def start_ebook():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée : la rédaction est impossible."), 400
    cleanup()
    d = request.get_json(force=True) or {}
    title = re.sub(r"\s+", " ", (d.get("title") or "")).strip()[:120]
    if not title:
        return jsonify(error="Donne un titre ou un sujet à ton ebook."), 400
    if any(j["platform"] == "ebook" and j["phase"] in ("queued", "transcribing") for j in JOBS.values()):
        return jsonify(error="Un ebook est déjà en cours de création. Attends qu'il se termine."), 409
    try:
        pages = max(5, int(d.get("pages") or 30))
    except ValueError:
        pages = 30
    keep = lambda v, n: v[:n] if isinstance(v, str) else ""
    ctx = {"title": title, "product": d.get("product") or {}, "audience": d.get("audience") or {},
           "niche": keep(d.get("niche"), 200), "douleurs": [keep(x, 200) for x in (d.get("douleurs") or [])][:6],
           "desirs": [keep(x, 200) for x in (d.get("desirs") or [])][:6], "brief": keep(d.get("brief"), 800),
           "author": keep(d.get("author"), 60), "shop": keep(d.get("shop"), 200), "keep_title": bool(d.get("keep_title", True)),
           "others": [{"nom": keep(o.get("nom"), 120), "promesse": keep(o.get("promesse"), 200)}
                      for o in (d.get("others") or []) if isinstance(o, dict)][:6]}
    job = {"id": uuid.uuid4().hex[:12], "platform": "ebook", "source": title, "url": "", "limit": 0, "sort": "",
           "lang": "", "phase": "queued", "items": [], "source_name": title, "error": "", "created": time.time(),
           "pages": pages, "images": bool(d.get("images", True)), "step": "En attente…", "pct": 0,
           "chapter_images": d.get("chapter_images") if d.get("chapter_images") in ("google", "web", "photo", "ia")
           else ("ia" if CF_ACCOUNT and CF_TOKEN else "web")}
    job["ctx"] = ctx
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_ebook_job, args=(job, ctx), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.get("/api/job/<jid>/state")
def ebook_state(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "ebook" or not j.get("st", {}).get("plan"):
        return jsonify(error="Pas encore d'état"), 404
    st = j["st"]
    return jsonify(st={"plan": st["plan"], "intro": st.get("intro"), "bonus": st.get("bonus"), "concl": st.get("concl")},
                   ctx=j.get("ctx"), pages=j.get("pages"), images=j.get("images"), chapter_images=j.get("chapter_images"),
                   written=sum(1 for c in st["plan"]["chapitres"] if c.get("texte")))


@app.post("/api/ebook/restore")
def ebook_restore():
    """Reprend un ebook à partir de l'état gardé dans le navigateur (après un redémarrage du serveur)."""
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée."), 400
    if any(x["platform"] == "ebook" and x["phase"] in ("queued", "transcribing") for x in JOBS.values()):
        return jsonify(error="Un ebook est déjà en cours de création. Attends qu'il se termine."), 409
    d = request.get_json(force=True) or {}
    st, ctx = d.get("st") or {}, d.get("ctx") or {}
    plan = st.get("plan") or {}
    if not isinstance(plan, dict) or not plan.get("chapitres") or not ctx.get("title"):
        return jsonify(error="Sauvegarde incomplète : relance la création."), 400
    cleanup()
    job = {"id": uuid.uuid4().hex[:12], "platform": "ebook", "source": ctx["title"], "url": "", "limit": 0, "sort": "",
           "lang": "", "phase": "queued", "items": [], "source_name": ctx["title"], "error": "", "created": time.time(),
           "pages": max(5, int(d.get("pages") or 30)), "images": bool(d.get("images", True)), "step": "Reprise…", "pct": 0,
           "chapter_images": d.get("chapter_images") if d.get("chapter_images") in ("google", "web", "photo", "ia")
           else ("ia" if CF_ACCOUNT and CF_TOKEN else "web"),
           "ctx": ctx, "st": {"plan": plan, "intro": st.get("intro"), "bonus": st.get("bonus"), "concl": st.get("concl")}}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_ebook_job, args=(job, ctx), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.post("/api/job/<jid>/resume")
def resume_ebook(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "ebook" or not j.get("resumable") or not j.get("ctx"):
        return jsonify(error="Cette création ne peut pas être reprise (le serveur a peut-être redémarré). Relance-la."), 404
    if any(x["platform"] == "ebook" and x["phase"] in ("queued", "transcribing") for x in JOBS.values()):
        return jsonify(error="Un ebook est déjà en cours de création. Attends qu'il se termine."), 409
    j.pop("finished", None)
    j["phase"], j["step"], j["paused"], j["pause_req"] = "queued", "Reprise…", False, False
    threading.Thread(target=run_ebook_job, args=(j, j["ctx"]), daemon=True).start()
    return jsonify(job_id=jid)


@app.post("/api/ebook/titles")
def ebook_titles():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée."), 400
    d = request.get_json(force=True) or {}
    title = re.sub(r"\s+", " ", (d.get("title") or "")).strip()[:120]
    if not title:
        return jsonify(error="Écris d'abord un titre ou un sujet."), 400
    ctx = {"title": title, "product": d.get("product") or {}, "audience": d.get("audience") or {},
           "niche": (d.get("niche") or "")[:200] if isinstance(d.get("niche"), str) else "",
           "douleurs": [str(x)[:200] for x in (d.get("douleurs") or [])][:6],
           "desirs": [str(x)[:200] for x in (d.get("desirs") or [])][:6]}
    try:
        raw = EB.gen_titles(lambda m, **k: groq_chat(m, tag="titres", **k), ctx)
        titles = [re.sub(r"\s+", " ", str(t)).strip(" «»\"")[:90] for t in (parse_json_loose(raw).get("titres") or [])]
        titles = [t for t in titles if t][:6]
        if not titles:
            raise ValueError("vide")
        return jsonify(titles=titles)
    except Exception as e:
        print(f"[titres] erreur : {str(e)[:160]}", flush=True)
        return jsonify(error="L'IA n'a pas pu proposer de titres. Réessaie dans un instant."), 502


@app.get("/api/job/<jid>/ebook")
def job_ebook(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("phase") != "done":
        return jsonify(error="Ebook introuvable"), 404
    return jsonify(title=j.get("book_title"), toc=j.get("toc", []), pages=j.get("page_count", 0),
                   images_ok=j.get("images_ok", 0), images=j.get("images"), univers=j.get("univers", ""),
                   img_sources=j.get("img_sources", {}))


@app.get("/api/job/<jid>/ebook/<kind>")
def job_ebook_file(jid, kind):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    key = {"pdf": "pdf", "docx": "docx", "cover": "cover"}.get(kind)
    if not j or not key or not j.get(key) or not os.path.exists(j[key]):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance la création.", 404
    if kind == "cover":
        return send_file(j[key], mimetype="image/jpeg", max_age=3600)
    return send_file(j[key], as_attachment=True, download_name=f"{j['safe']}.{kind}")


# ------------------------------------------------ livre audio (voix naturelles gratuites Edge TTS)
VOICES = {"henri": "fr-FR-HenriNeural", "denise": "fr-FR-DeniseNeural",
          "remy": "fr-FR-RemyMultilingualNeural", "vivienne": "fr-FR-VivienneMultilingualNeural"}


def speech_text(md):
    """Markdown du livre → texte à lire à voix haute (sans symboles)."""
    out = []
    for line in (md or "").split("\n"):
        l = line.strip()
        if not l or l.startswith(":::") and len(l) <= 4:
            continue
        m = re.match(r"^:::\s*\w+\s*(.*)$", l)
        if m:
            l = m.group(1).strip()
            if not l:
                continue
            l += "."
        l = re.sub(r"^#{1,6}\s*", "", l)
        l = re.sub(r"^[-*•]\s+|^\d+[.)]\s+|^- \[ \]\s*|^>\s*", "", l)
        l = re.sub(r"\*\*(.+?)\*\*|__(.+?)__|\*(.+?)\*", lambda x: next(g for g in x.groups() if g), l)
        l = l.replace("`", "").replace("|", ", ")
        if l and l[-1] not in ".!?:;…»":
            l += "."
        out.append(l)
    return "\n".join(out)


def audio_sections(st, ctx):
    plan = st.get("plan") or {}
    secs = []
    title = plan.get("titre") or ctx.get("title") or "Ebook"
    intro = f"{title}. " + (f"{plan.get('sous_titre')}. " if plan.get("sous_titre") else "") + \
        (f"Un livre de {ctx.get('author')}. " if ctx.get("author") else "")
    if st.get("intro"):
        secs.append(("00_Introduction", intro + "\n\nIntroduction.\n" + speech_text(st["intro"])))
    for k, c in enumerate(plan.get("chapitres") or [], 1):
        txt = c.get("texte") or "\n\n".join(c.get("parts") or [])
        if txt.strip():
            secs.append((f"{k:02d}_Chapitre_{k}", f"Chapitre {k}. {c.get('titre', '')}.\n\n" + speech_text(txt)))
    if st.get("bonus"):
        secs.append(("90_Bonus", f"Bonus. {(plan.get('bonus') or {}).get('titre', '')}.\n\n" + speech_text(st["bonus"])))
    if st.get("concl"):
        secs.append(("99_Conclusion", "Conclusion.\n\n" + speech_text(st["concl"])))
    return title, secs


def tts_to_file(text, voice, path, rate="+0%"):
    import asyncio
    import edge_tts

    async def go():
        c = edge_tts.Communicate(text, voice, rate=rate)
        await c.save(path)
    for attempt in range(4):
        try:
            asyncio.run(go())
            if os.path.exists(path) and os.path.getsize(path) > 1000:
                return
        except Exception as e:
            last = e
            time.sleep(4 + attempt * 6)
    raise RuntimeError(f"La voix n'a pas pu être générée ({str(last)[:120] if 'last' in dir() else 'réponse vide'}).")


def run_audio_job(job, st, ctx):
    d = tempfile.mkdtemp(dir=BASE)
    job["dir"], job["phase"] = d, "transcribing"
    try:
        title, secs = audio_sections(st, ctx)
        if not secs:
            raise RuntimeError("Rien à lire : le livre ne contient pas encore de texte.")
        voice = VOICES.get(job["voice"], VOICES["henri"])
        safe = re.sub(r"[^\w-]+", "_", title)[:50].strip("_") or "ebook"
        files = []
        total = sum(len(t) for _, t in secs)
        done = 0
        print(f"[audio {job['id']}] « {title} » · {len(secs)} parties · {total} caractères · {voice}", flush=True)
        for k, (name, txt) in enumerate(secs, 1):
            job["step"] = f"Lecture à voix haute · partie {k}/{len(secs)}"
            p = os.path.join(d, f"{name}.mp3")
            tts_to_file(txt, voice, p, job.get("rate") or "+0%")
            files.append(p)
            done += len(txt)
            job["pct"] = int(5 + 85 * done / total)
        job["step"], job["pct"] = "Assemblage du livre audio complet…", 92
        lst = os.path.join(d, "liste.txt")
        with open(lst, "w") as f:
            f.write("".join(f"file '{p}'\n" for p in files))
        full = os.path.join(d, f"{safe}_livre_audio.mp3")
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", lst, "-c", "copy", full],
                       check=True, timeout=600)
        zp = os.path.join(d, f"{safe}_livre_audio_par_chapitre.zip")
        with zipfile.ZipFile(zp, "w", zipfile.ZIP_STORED) as z:
            for p in files:
                z.write(p, f"{safe}_{os.path.basename(p)}")
        dur = probe_duration(full) or 0
        job.update(audio={"full": full, "zip": zp, "parts": files}, duration=dur, safe=safe)
        job["phase"], job["pct"], job["step"] = "done", 100, "Livre audio prêt"
        print(f"[audio {job['id']}] terminé : {int(dur // 60)} min, {os.path.getsize(full) // 1024} Ko", flush=True)
    except Exception as e:
        print(f"[audio {job['id']}] erreur : {str(e)[:200]}", flush=True)
        job["phase"], job["error"] = "error", str(e)[:300]
    finally:
        job["finished"] = time.time()


@app.post("/api/audiobook")
def start_audiobook():
    if not authed():
        return jsonify(error="Non connecté"), 401
    d = request.get_json(force=True, silent=True) or {}
    st, ctx = d.get("st"), d.get("ctx") or {}
    ej = JOBS.get(d.get("ebook_job") or "")
    if ej and (ej.get("st") or {}).get("plan"):
        st, ctx = ej["st"], ej.get("ctx") or {}
    if not isinstance(st, dict) or not isinstance(st.get("plan"), dict):
        return jsonify(error="Livre introuvable : recrée l'ebook ou recharge la page."), 400
    job = {"id": uuid.uuid4().hex[:12], "platform": "audio", "source": (st["plan"].get("titre") or "Ebook"), "url": "",
           "source_name": (st["plan"].get("titre") or "Ebook"),
           "limit": 0, "sort": "", "lang": "", "phase": "queued", "items": [], "error": "", "created": time.time(),
           "step": "Préparation de la lecture…", "pct": 2, "voice": d.get("voice") or "henri",
           "rate": {"lent": "-10%", "normal": "+0%", "rapide": "+10%"}.get(d.get("speed") or "normal", "+0%")}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_audio_job, args=(job, st, ctx), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.get("/api/job/<jid>/audio/<kind>")
def job_audio_file(jid, kind):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    au = (j or {}).get("audio") or {}
    path = au.get(kind) if kind in ("full", "zip") else None
    if not path or not os.path.exists(path):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance la version audio.", 404
    if kind == "full" and request.args.get("dl") != "1":
        return send_file(path, mimetype="audio/mpeg", conditional=True, max_age=0)
    return send_file(path, as_attachment=True, download_name=os.path.basename(path))


# ------------------------------------------------ doublage : une vidéo dans n'importe quelle langue, voix synchronisée
LANG_FR = {
    "fr": "Français", "en": "Anglais", "es": "Espagnol", "pt": "Portugais", "de": "Allemand", "it": "Italien",
    "nl": "Néerlandais", "ar": "Arabe", "tr": "Turc", "ru": "Russe", "uk": "Ukrainien", "pl": "Polonais",
    "ro": "Roumain", "zh": "Chinois", "ja": "Japonais", "ko": "Coréen", "hi": "Hindi", "bn": "Bengali",
    "ur": "Ourdou", "fa": "Persan", "he": "Hébreu", "el": "Grec", "sv": "Suédois", "no": "Norvégien",
    "nb": "Norvégien", "da": "Danois", "fi": "Finnois", "cs": "Tchèque", "sk": "Slovaque", "hu": "Hongrois",
    "bg": "Bulgare", "hr": "Croate", "sr": "Serbe", "sl": "Slovène", "lt": "Lituanien", "lv": "Letton",
    "et": "Estonien", "id": "Indonésien", "ms": "Malais", "vi": "Vietnamien", "th": "Thaï", "fil": "Filipino",
    "tl": "Filipino", "sw": "Swahili", "zu": "Zoulou", "af": "Afrikaans", "am": "Amharique", "so": "Somali",
    "yo": "Yoruba", "ha": "Haoussa", "ig": "Igbo", "wo": "Wolof", "ln": "Lingala", "rw": "Kinyarwanda",
    "mg": "Malgache", "ca": "Catalan", "eu": "Basque", "gl": "Galicien", "ga": "Irlandais", "cy": "Gallois",
    "is": "Islandais", "mt": "Maltais", "sq": "Albanais", "mk": "Macédonien", "bs": "Bosnien", "ka": "Géorgien",
    "hy": "Arménien", "az": "Azéri", "kk": "Kazakh", "uz": "Ouzbek", "mn": "Mongol", "ne": "Népalais",
    "si": "Cingalais", "ta": "Tamoul", "te": "Télougou", "kn": "Kannada", "ml": "Malayalam", "mr": "Marathi",
    "gu": "Gujarati", "pa": "Pendjabi", "km": "Khmer", "lo": "Lao", "my": "Birman", "jv": "Javanais",
    "su": "Soundanais", "ps": "Pachto", "iu": "Inuktitut", "lb": "Luxembourgeois", "ht": "Créole haïtien",
}
# noms renvoyés par Whisper (« french », « german »…) → code
WHISPER_LANG = {"french": "fr", "english": "en", "spanish": "es", "portuguese": "pt", "german": "de",
                "italian": "it", "dutch": "nl", "arabic": "ar", "turkish": "tr", "russian": "ru", "ukrainian": "uk",
                "polish": "pl", "romanian": "ro", "chinese": "zh", "mandarin": "zh", "cantonese": "zh",
                "japanese": "ja", "korean": "ko", "hindi": "hi", "bengali": "bn", "urdu": "ur", "persian": "fa",
                "hebrew": "he", "greek": "el", "swedish": "sv", "norwegian": "no", "danish": "da", "finnish": "fi",
                "czech": "cs", "slovak": "sk", "hungarian": "hu", "bulgarian": "bg", "croatian": "hr",
                "serbian": "sr", "slovenian": "sl", "lithuanian": "lt", "latvian": "lv", "estonian": "et",
                "indonesian": "id", "malay": "ms", "vietnamese": "vi", "thai": "th", "tagalog": "tl",
                "swahili": "sw", "afrikaans": "af", "amharic": "am", "somali": "so", "yoruba": "yo", "hausa": "ha",
                "lingala": "ln", "malagasy": "mg", "catalan": "ca", "basque": "eu", "galician": "gl", "welsh": "cy",
                "icelandic": "is", "maltese": "mt", "albanian": "sq", "macedonian": "mk", "bosnian": "bs",
                "georgian": "ka", "armenian": "hy", "azerbaijani": "az", "kazakh": "kk", "uzbek": "uz",
                "mongolian": "mn", "nepali": "ne", "sinhala": "si", "tamil": "ta", "telugu": "te", "kannada": "kn",
                "malayalam": "ml", "marathi": "mr", "gujarati": "gu", "punjabi": "pa", "khmer": "km", "lao": "lo",
                "myanmar": "my", "burmese": "my", "javanese": "jv", "sundanese": "su", "pashto": "ps",
                "luxembourgish": "lb", "haitian creole": "ht", "irish": "ga"}
REGION_FR = {"FR": "France", "CA": "Canada", "BE": "Belgique", "CH": "Suisse", "US": "États-Unis",
             "GB": "Royaume-Uni", "AU": "Australie", "IE": "Irlande", "IN": "Inde", "NG": "Nigeria", "KE": "Kenya",
             "ZA": "Afrique du Sud", "TZ": "Tanzanie", "NZ": "Nouvelle-Zélande", "PH": "Philippines",
             "SG": "Singapour", "HK": "Hong Kong", "ES": "Espagne", "MX": "Mexique", "AR": "Argentine",
             "CO": "Colombie", "CL": "Chili", "PE": "Pérou", "VE": "Venezuela", "CU": "Cuba", "BR": "Brésil",
             "PT": "Portugal", "DE": "Allemagne", "AT": "Autriche", "IT": "Italie", "NL": "Pays-Bas",
             "SA": "Arabie saoudite", "EG": "Égypte", "MA": "Maroc", "DZ": "Algérie", "TN": "Tunisie",
             "AE": "Émirats", "LB": "Liban", "JO": "Jordanie", "TR": "Turquie", "RU": "Russie", "CN": "Chine",
             "TW": "Taïwan", "JP": "Japon", "KR": "Corée du Sud", "PL": "Pologne", "RO": "Roumanie", "UA": "Ukraine",
             "SE": "Suède", "NO": "Norvège", "DK": "Danemark", "FI": "Finlande", "GR": "Grèce", "IL": "Israël",
             "ID": "Indonésie", "MY": "Malaisie", "VN": "Viêt Nam", "TH": "Thaïlande", "ET": "Éthiopie",
             "SO": "Somalie", "PK": "Pakistan", "BD": "Bangladesh", "IR": "Iran", "CZ": "Tchéquie",
             "HU": "Hongrie", "BG": "Bulgarie", "HR": "Croatie", "RS": "Serbie", "SK": "Slovaquie"}
# caractères lus par seconde à vitesse normale (point de départ ; corrigé en mesurant la vraie voix)
DUB_CPS_BY = {"fr": 14.5, "en": 15, "es": 15.5, "pt": 15, "it": 15, "de": 14, "nl": 14, "ar": 12, "tr": 13.5,
              "ru": 13.5, "uk": 13.5, "pl": 13.5, "ro": 14, "zh": 5.5, "ja": 7.5, "ko": 6.5, "hi": 12, "vi": 12,
              "th": 11, "he": 12, "fa": 12, "am": 9, "el": 14, "sv": 14, "sw": 13, "id": 14}
DUB_MAX_S = 3 * 3600
# voix de secours si la liste de Microsoft ne répond pas (la vraie liste complète est chargée au démarrage)
DUB_FALLBACK = [
    ("fr-FR-HenriNeural", "Male"), ("fr-FR-DeniseNeural", "Female"), ("fr-FR-RemyMultilingualNeural", "Male"),
    ("fr-FR-VivienneMultilingualNeural", "Female"), ("fr-CA-AntoineNeural", "Male"), ("fr-CA-SylvieNeural", "Female"),
    ("fr-BE-GerardNeural", "Male"), ("fr-CH-ArianeNeural", "Female"),
    ("en-US-AndrewMultilingualNeural", "Male"), ("en-US-AvaMultilingualNeural", "Female"),
    ("en-US-GuyNeural", "Male"), ("en-US-JennyNeural", "Female"), ("en-GB-RyanNeural", "Male"),
    ("en-GB-SoniaNeural", "Female"), ("es-ES-AlvaroNeural", "Male"), ("es-ES-ElviraNeural", "Female"),
    ("es-MX-JorgeNeural", "Male"), ("es-MX-DaliaNeural", "Female"), ("pt-BR-AntonioNeural", "Male"),
    ("pt-BR-FranciscaNeural", "Female"), ("pt-PT-DuarteNeural", "Male"), ("pt-PT-RaquelNeural", "Female"),
    ("de-DE-FlorianMultilingualNeural", "Male"), ("de-DE-SeraphinaMultilingualNeural", "Female"),
    ("de-DE-ConradNeural", "Male"), ("de-DE-KatjaNeural", "Female"), ("it-IT-DiegoNeural", "Male"),
    ("it-IT-ElsaNeural", "Female"), ("nl-NL-MaartenNeural", "Male"), ("nl-NL-ColetteNeural", "Female"),
    ("ar-SA-HamedNeural", "Male"), ("ar-SA-ZariyahNeural", "Female"), ("ar-EG-ShakirNeural", "Male"),
    ("ar-EG-SalmaNeural", "Female"), ("tr-TR-AhmetNeural", "Male"), ("tr-TR-EmelNeural", "Female"),
    ("ru-RU-DmitryNeural", "Male"), ("ru-RU-SvetlanaNeural", "Female"), ("zh-CN-YunxiNeural", "Male"),
    ("zh-CN-XiaoxiaoNeural", "Female"), ("ja-JP-KeitaNeural", "Male"), ("ja-JP-NanamiNeural", "Female"),
    ("ko-KR-InJoonNeural", "Male"), ("ko-KR-SunHiNeural", "Female"), ("hi-IN-MadhurNeural", "Male"),
    ("hi-IN-SwaraNeural", "Female"), ("sw-KE-RafikiNeural", "Male"), ("sw-KE-ZuriNeural", "Female"),
    ("pl-PL-MarekNeural", "Male"), ("pl-PL-ZofiaNeural", "Female"), ("ro-RO-EmilNeural", "Male"),
    ("ro-RO-AlinaNeural", "Female"), ("id-ID-ArdiNeural", "Male"), ("id-ID-GadisNeural", "Female"),
    ("vi-VN-NamMinhNeural", "Male"), ("vi-VN-HoaiMyNeural", "Female"), ("uk-UA-OstapNeural", "Male"),
    ("uk-UA-PolinaNeural", "Female"), ("el-GR-NestorasNeural", "Male"), ("el-GR-AthinaNeural", "Female"),
    ("sv-SE-MattiasNeural", "Male"), ("sv-SE-SofieNeural", "Female"), ("zu-ZA-ThembaNeural", "Male"),
    ("zu-ZA-ThandoNeural", "Female"), ("am-ET-AmehaNeural", "Male"), ("am-ET-MekdesNeural", "Female")]
# ordre des langues dans la liste : les plus utiles d'abord, puis l'ordre alphabétique
DUB_TOP = ["fr", "en", "es", "pt", "de", "it", "ar", "nl", "tr", "ru", "zh", "ja", "ko", "hi", "sw"]
# pays « principal » de chaque langue : ses voix passent en premier
DUB_MAIN_LOCALE = {"fr": "fr-FR", "en": "en-US", "es": "es-ES", "pt": "pt-BR", "de": "de-DE", "ar": "ar-SA",
                   "zh": "zh-CN", "it": "it-IT", "nl": "nl-NL", "sw": "sw-KE"}
DUB_VOICES = {}      # ShortName → {"lang","locale","gender","name","label"}
_DUB_VOICES_AT = 0
OLD_DUB_VOICE = {"henri": "fr-FR-HenriNeural", "denise": "fr-FR-DeniseNeural", "remy": "fr-FR-RemyMultilingualNeural",
                 "vivienne": "fr-FR-VivienneMultilingualNeural", "antoine": "fr-CA-AntoineNeural",
                 "sylvie": "fr-CA-SylvieNeural", "gerard": "fr-BE-GerardNeural", "ariane": "fr-CH-ArianeNeural"}


def _voice_entry(short, gender):
    loc = "-".join(short.split("-")[:2])
    lang = loc.split("-")[0]
    name = short.split("-", 2)[2].replace("Neural", "").replace("Multilingual", "")
    region = loc.split("-")[1] if "-" in loc else ""
    multi = "Multilingual" in short
    label = (f"{'Homme' if gender == 'Male' else 'Femme'} · {name}"
             + (f" ({REGION_FR.get(region, region)})" if region else "") + (" · très naturelle" if multi else ""))
    return {"lang": lang, "locale": loc, "gender": gender, "name": name, "label": label, "multi": multi}


def dub_load_voices(force=False):
    """La liste complète des voix Microsoft (gratuites) ; rechargée au plus une fois par jour."""
    global _DUB_VOICES_AT
    if DUB_VOICES and not force and time.time() - _DUB_VOICES_AT < 86400:
        return DUB_VOICES
    found = {}
    try:
        import asyncio
        import edge_tts
        for v in asyncio.run(edge_tts.list_voices()):
            sn = v.get("ShortName") or ""
            if sn.count("-") >= 2 and sn.endswith("Neural"):
                found[sn] = _voice_entry(sn, v.get("Gender") or "")
    except Exception as e:
        print(f"Doublage : liste des voix Microsoft indisponible ({str(e)[:100]}) → liste de secours", flush=True)
    if not found:
        found = {sn: _voice_entry(sn, g) for sn, g in DUB_FALLBACK}
    DUB_VOICES.clear()
    DUB_VOICES.update(found)
    # liste de secours : on réessaie la vraie liste dans 10 minutes
    _DUB_VOICES_AT = time.time() if len(found) > len(DUB_FALLBACK) else time.time() - 86400 + 600
    return DUB_VOICES


def dub_lang_list():
    """[{code, name, voices:[{id,label,gender}]}] trié pour l'écran."""
    by = {}
    for sn, v in dub_load_voices().items():
        by.setdefault(v["lang"], []).append((sn, v))
    out = []
    for lang, vs in by.items():
        main = DUB_MAIN_LOCALE.get(lang, "")
        vs.sort(key=lambda x: (x[1]["locale"] != main, not x[1]["multi"], x[1]["locale"], x[1]["gender"] != "Male",
                               x[1]["name"]))
        out.append({"code": lang, "name": LANG_FR.get(lang, lang.upper()),
                    "voices": [{"id": sn, "label": v["label"], "gender": v["gender"]} for sn, v in vs]})
    out.sort(key=lambda x: (DUB_TOP.index(x["code"]) if x["code"] in DUB_TOP else 99, x["name"]))
    return out


def lang_code(x):
    x = (x or "").strip().lower()
    if not x:
        return ""
    if x in WHISPER_LANG:
        return WHISPER_LANG[x]
    return x.split("-")[0].split("_")[0][:3]


def yt_video_id(url):
    m = re.search(r"(?:v=|youtu\.be/|shorts/|embed/|live/)([A-Za-z0-9_-]{11})", url or "")
    return m.group(1) if m else ""


def url_site(url):
    return "youtube" if re.search(r"youtu\.?be", url) else "tiktok" if "tiktok" in url else \
        "facebook" if re.search(r"facebook|fb\.watch", url) else "other"


def dub_segments(words):
    """Phrases de 2,5 à 12 s qui finissent sur une pause ou une fin de phrase (une voix = une phrase)."""
    if not words:
        return []
    ends = sentence_ends(words)
    segs, i = [], 0
    for k, w in enumerate(words):
        dur = w[1] - words[i][0]
        gap = words[k + 1][0] - w[1] if k + 1 < len(words) else 99
        if (ends[k] and dur >= 2.5) or (dur >= 9 and gap >= 0.2) or dur >= 13 or k == len(words) - 1:
            segs.append({"s": round(words[i][0], 2), "e": round(w[1], 2),
                         "src": " ".join(x[2] for x in words[i:k + 1])})
            i = k + 1
    for n, sg in enumerate(segs):  # place disponible pour la voix : jusqu'à la phrase suivante
        nxt = segs[n + 1]["s"] if n + 1 < len(segs) else sg["e"] + 1.5
        sg["slot"] = round(max(sg["e"] - sg["s"], min(nxt - sg["s"] - .05, sg["e"] - sg["s"] + 1.0)), 2)
        sg["n"] = n
    return segs


def dub_cps(job):
    """Vitesse de lecture réelle de la voix choisie (mesurée sur les phrases déjà lues)."""
    obs = sorted(job.get("cps_obs") or [])
    if len(obs) >= 4:
        return obs[len(obs) // 2]
    return DUB_CPS_BY.get(job["to"], 14)


def dub_translate(job, batch, prev):
    """Traduction naturelle, à dire à voix haute, qui tient dans le temps de chaque phrase."""
    cps = dub_cps(job)
    to_name = LANG_FR.get(job["to"], job["to"])
    items = [{"i": sg["n"], "texte": sg["src"], "max_caracteres": max(4, int(sg["slot"] * cps * .93))}
             for sg in batch]
    ctx = " ".join(p["src"] for p in prev[-3:])
    prompt = (
        f"Tu fais le doublage d'une vidéo en {to_name.lower()} (langue cible, code « {job['to']} »). On te donne "
        "les phrases parlées, dans l'ordre, avec un nombre maximum de caractères pour chacune : c'est le temps "
        "exact dont dispose la voix, pour que le doublage reste parfaitement synchronisé avec l'image.\n"
        f"Traduis chaque phrase en {to_name.lower()} parlé, naturel et fluide, comme un doubleur professionnel "
        "natif : même ton, même émotion, même registre que l'orateur (familier ou formel, tutoiement/vouvoiement ou "
        "équivalent selon la langue). Garde les noms propres, marques, noms de logiciels, de boutons et de menus "
        "tels quels. Chiffres en chiffres. Respecte STRICTEMENT le maximum de caractères : si besoin, raccourcis "
        "sans perdre le sens (enlève hésitations, répétitions, mots de remplissage). Les phrases peuvent être "
        "coupées au milieu : traduis le morceau tel quel pour que l'enchaînement reste fluide. Ne fusionne jamais "
        "deux numéros, n'en saute aucun. Si un morceau est déjà dans la langue cible, reformule-le juste "
        "naturellement. Écris dans l'écriture normale de la langue cible (ex. alphabet arabe, caractères "
        "chinois), sans transcription.\n"
        + (f"Contexte juste avant : « {ctx} »\n" if ctx else "")
        + f"Titre de la vidéo : {job.get('title', '')}\n"
        + "Phrases : " + json.dumps(items, ensure_ascii=False)
        + '\nRéponds en JSON : {"tr": [{"i": 0, "t": "traduction"}]}')
    out = {}
    for attempt in range(3):
        try:
            res = parse_json_obj(groq_chat([{"role": "user", "content": prompt}], max_tokens=6000, json_mode=True,
                                           tag="doublage"))
            lst = res.get("tr") or res.get("fr") or next((v for v in res.values() if isinstance(v, list)), [])
            out = {int(x["i"]): str(x.get("t") or "").strip() for x in lst if isinstance(x, dict) and "i" in x}
            if len(out) >= len(batch) * .8:
                break
        except Exception as e:
            print(f"[doublage {job['id']}] traduction : {str(e)[:120]}", flush=True)
            time.sleep(3)
    for sg in batch:
        sg["fr"] = out.get(sg["n"]) or ""


def dub_voice(job, sg):
    """Voix d'une phrase, à la vitesse exacte pour finir dans le temps de la phrase d'origine."""
    txt = re.sub(r"\s+", " ", sg.get("fr") or "").strip()
    if not txt or not re.search(r"\w", txt):
        sg["ready"], sg["dur"] = True, 0
        return
    path = os.path.join(job["dir"], f"seg_{sg['n']:05d}.mp3")
    cps = dub_cps(job)
    need = len(txt) / cps / max(sg["slot"], .6)
    rate = int(max(0, min(60, (need - 1) * 100 + 4)))
    dur = 0
    for attempt in range(2):
        raw = path + ".raw.mp3"
        tts_to_file(txt, job["voice_id"], raw, rate=f"+{rate}%")
        # coupe le petit silence au début et à la fin : la voix démarre pile avec l'orateur
        r = subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", raw, "-af",
                            "silenceremove=start_periods=1:start_threshold=-42dB:start_silence=0.02,"
                            "areverse,silenceremove=start_periods=1:start_threshold=-42dB:start_silence=0.05,areverse",
                            "-c:a", "libmp3lame", "-b:a", "96k", path], capture_output=True)
        if r.returncode != 0 or not os.path.exists(path) or os.path.getsize(path) < 500:
            shutil.move(raw, path)
        elif os.path.exists(raw):
            os.remove(raw)
        dur = probe_duration(path) or 0
        if dur > .4:  # vitesse réelle de cette voix, pour mieux calibrer les phrases suivantes
            job.setdefault("cps_obs", []).append(len(txt) / dur * 100 / (100 + rate))
            job["cps_obs"] = job["cps_obs"][-40:]
        if dur <= sg["slot"] * 1.04 or rate >= 75:
            break
        rate = int(min(75, (dur / sg["slot"] * (100 + rate)) - 100 + 5))
    if dur > sg["slot"] * 1.04:
        # dernier recours : on accélère juste ce qu'il faut (sans changer la hauteur de la voix)
        f = min(1.3, dur / sg["slot"])
        fit = path + ".fit.mp3"
        r = subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", path, "-af", f"atempo={f:.3f}", "-c:a", "libmp3lame",
                            "-b:a", "96k", fit], capture_output=True)
        if r.returncode == 0 and os.path.exists(fit):
            os.replace(fit, path)
            dur = probe_duration(path) or dur / f
    sg["dur"], sg["rate"], sg["ready"] = round(dur, 2), rate, True


def dub_probe_info(url):
    """Titre, durée, miniature et langue parlée d'une vidéo (sans la télécharger, sauf un court extrait si besoin)."""
    site = url_site(url)
    with yt_dlp.YoutubeDL(ydl_opts(site, skip_download=True)) as y:
        info = y.extract_info(url, download=False)
    if info.get("_type") == "playlist":
        raise RuntimeError("Colle le lien d'une seule vidéo (pas d'une chaîne ni d'une playlist).")
    out = {"title": (info.get("title") or info.get("description") or "")[:200], "duration": info.get("duration") or 0,
           "thumb": info.get("thumbnail") or "", "site": site, "lang": "", "lang_src": ""}
    lang = lang_code(info.get("language"))
    if not lang and site == "youtube":
        auto = [k for k in (info.get("automatic_captions") or {}) if k.endswith("-orig")]
        if auto:
            lang = lang_code(auto[0].replace("-orig", ""))
    if lang:
        out["lang"], out["lang_src"] = lang, "meta"
        return out, info
    # pas d'info : l'IA écoute 30 secondes pour reconnaître la langue
    if GROQ_KEY:
        tmp = tempfile.mkdtemp(dir=BASE)
        try:
            fmt = next((f for f in reversed(info.get("formats") or [])
                        if f.get("acodec") not in (None, "none") and f.get("url")), None) or info
            src = fmt.get("url") or info.get("url")
            hdr = fmt.get("http_headers") or info.get("http_headers") or {}
            clip = os.path.join(tmp, "x.mp3")
            start = 5 if (out["duration"] or 0) > 60 else 0
            cmd = ["ffmpeg", "-v", "error", "-y"]
            if hdr:
                cmd += ["-headers", "".join(f"{k}: {v}\r\n" for k, v in hdr.items())]
            cmd += ["-ss", str(start), "-t", "30", "-i", src, "-vn", "-ac", "1", "-ar", "16000", "-b:a", "32k", clip]
            r = subprocess.run(cmd, capture_output=True, timeout=90)
            if r.returncode != 0 or not os.path.exists(clip):
                with yt_dlp.YoutubeDL(ydl_opts(site, format="bestaudio/worst/best",
                                               outtmpl=os.path.join(tmp, "m.%(ext)s"))) as y:
                    y.extract_info(url, download=True)
                media = [p for p in glob.glob(os.path.join(tmp, "m.*")) if not p.endswith(".part")]
                if media:
                    subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", media[0], "-t", "30", "-vn", "-ac", "1",
                                    "-ar", "16000", "-b:a", "32k", clip], timeout=120)
            if os.path.exists(clip):
                meta = {}
                ws = groq_words(clip, "", meta)
                lang = lang_code(meta.get("language")) or detect_lang_text(" ".join(w[2] for w in ws[:120]))
                out["lang"], out["lang_src"] = lang, "ia"
        except Exception as e:
            print(f"Doublage : langue non détectée ({str(e)[:120]})", flush=True)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return out, info


DUB_PROBES = {}


@app.post("/api/dub/probe")
def dub_probe():
    if not authed():
        return jsonify(error="Non connecté"), 401
    url = ((request.get_json(force=True, silent=True) or {}).get("url") or "").strip()
    if not re.match(r"https?://", url):
        return jsonify(error="Colle le lien d'une vidéo."), 400
    c = DUB_PROBES.get(url)
    if c and time.time() - c["t"] < 6 * 3600:
        return jsonify(c["d"])
    try:
        out, _ = dub_probe_info(url)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        if re.search(r"private|login|sign in|cookies", msg, re.I):
            msg = "Cette vidéo est privée ou demande une connexion : Kopi ne peut pas la lire."
        elif re.search(r"unsupported url|not a valid url", msg, re.I):
            msg = "Ce lien n'est pas reconnu. Copie le lien de la vidéo elle-même (bouton Partager → Copier le lien)."
        return jsonify(error=msg[:240]), 400
    out["lang_name"] = LANG_FR.get(out["lang"], out["lang"].upper()) if out["lang"] else ""
    DUB_PROBES[url] = {"t": time.time(), "d": out}
    return jsonify(out)


@app.get("/api/dub/thumb")
def dub_thumb():
    """Miniature de la vidéo, récupérée par le serveur (TikTok bloque l'affichage direct dans une autre page)."""
    if not authed():
        return "Non connecté", 401
    c = DUB_PROBES.get(request.args.get("url") or "") or {}
    src = (c.get("d") or {}).get("thumb") or ""
    if not src:
        return "", 404
    if "img" not in c:
        try:
            r = requests.get(src, timeout=15, headers={"User-Agent": "Mozilla/5.0", "Referer": "https://www.tiktok.com/"})
            ok = r.status_code == 200 and r.headers.get("content-type", "").startswith("image/") and len(r.content) < 3e6
            im = Image.open(io.BytesIO(r.content)).convert("RGB") if ok else None
            if im:
                im.thumbnail((320, 320))
                b = io.BytesIO()
                im.save(b, "JPEG", quality=82)
                c["img"] = b.getvalue()
            else:
                c["img"] = None
        except Exception:
            c["img"] = None
    if not c.get("img"):
        return "", 404
    return send_file(io.BytesIO(c["img"]), mimetype="image/jpeg", max_age=3600)


@app.get("/api/dub/langs")
def dub_langs():
    if not authed():
        return jsonify(error="Non connecté"), 401
    return jsonify(langs=dub_lang_list())


def dub_download_video(job, vdir):
    """Télécharge la vidéo elle-même (pour la vidéo doublée finale), en essayant plusieurs formats :
    TikTok refuse parfois un format (erreur 403) mais en accepte un autre."""
    os.makedirs(vdir, exist_ok=True)
    have = [p for p in glob.glob(os.path.join(vdir, "src.*")) if not p.endswith(".part")]
    if have:
        return have[0]
    if job["site"] == "tiktok":
        tries = [dict(format="best[format_note!*=?atermark][vcodec!=?none][acodec!=?none]/best[format_note!*=?atermark]/best",
                      format_sort=["vcodec:h264"]),
                 dict(format="best[vcodec!=?none][acodec!=?none]", format_sort=["vcodec:h264"]),
                 dict(format="best"), dict(format="worst[vcodec!=?none]/worst")]
    else:
        tries = [dict(format="best[height<=720][ext=mp4]/best[height<=720]/best"),
                 dict(format="bv*[height<=720]+ba/b[height<=720]/b", merge_output_format="mp4"),
                 dict(format="best"), dict(format="worst")]
    last = None
    for k, extra in enumerate(tries):
        for f in glob.glob(os.path.join(vdir, "src.*")):
            os.remove(f)
        try:
            with yt_dlp.YoutubeDL(ydl_opts(job["site"], outtmpl=os.path.join(vdir, "src.%(ext)s"), **extra)) as y:
                y.extract_info(job["url"], download=True)
            got = [p for p in glob.glob(os.path.join(vdir, "src.*")) if not p.endswith(".part")
                   and os.path.getsize(p) > 10000]
            if got:
                if k:
                    print(f"[doublage {job['id']}] vidéo récupérée avec le format de secours {k}", flush=True)
                return got[0]
        except Exception as e:
            last = e
            print(f"[doublage {job['id']}] téléchargement vidéo (essai {k + 1}) : {str(e)[:120]}", flush=True)
            time.sleep(2)
    msg = re.sub(r"\x1b\[[0-9;]*m", "", str(last or "")).replace("ERROR: ", "")
    if "403" in msg:
        raise RuntimeError("TikTok refuse le téléchargement de cette vidéo pour l'instant. Réessaie dans quelques "
                           "minutes.")
    raise RuntimeError("Téléchargement de la vidéo impossible" + (f" : {msg[:150]}" if msg else "."))


def detect_lang_text(text):
    """Langue d'un texte (quand l'écoute ne l'a pas donnée)."""
    try:
        r = groq_chat([{"role": "user", "content": "Dans quelle langue est ce texte ? Réponds uniquement le code ISO "
                        "639-1 en 2 lettres (ex. fr, en, de).\n\n" + text[:600]}], max_tokens=5, tag="langue")
        m = re.search(r"\b([a-z]{2})\b", (r or "").strip().lower())
        return m.group(1) if m else ""
    except Exception:
        return ""


def run_dub_job(job):
    print(f"[doublage {job['id']}] {job['url']} → {job['to']} · voix {job['voice_id']} · voix d'origine "
          f"{job['orig']}", flush=True)
    tmp = os.path.join(job["dir"], "tmp")
    os.makedirs(tmp, exist_ok=True)
    to_name = LANG_FR.get(job["to"], job["to"])
    try:
        job["phase"] = "transcribing"
        job["step"] = "Lecture de la vidéo…"
        with yt_dlp.YoutubeDL(ydl_opts(job["site"], skip_download=True)) as y:
            info = y.extract_info(job["url"], download=False)
        job["title"] = (info.get("title") or info.get("description") or "")[:200]
        job["source_name"] = job["title"] or job["url"]
        job["duration"] = info.get("duration") or 0
        if job["duration"] and job["duration"] > DUB_MAX_S:
            raise RuntimeError("Vidéo trop longue : 3 heures maximum.")
        job["vid"] = yt_video_id(info.get("webpage_url") or job["url"]) if job["site"] == "youtube" else ""
        src = job.get("src_lang") or lang_code(info.get("language"))
        if src and src == job["to"]:
            raise RuntimeError(f"Cette vidéo est déjà en {to_name.lower()}. Choisis une autre langue.")
        job["step"] = "Écoute de ce qui est dit (sous-titres ou IA)…"
        tj = {"id": job["id"], "site": job["site"], "lang": src if src and job.get("src_lang") else "",
              "url": job["url"], "msg": ""}
        if job["site"] == "youtube":
            words = clip_transcript(tj, info, tmp)
        else:
            # la vidéo est téléchargée tout de suite (le lien TikTok expire vite) puis l'IA l'écoute
            job["step"] = "Téléchargement de la vidéo…"
            media = dub_download_video(job, os.path.join(job["dir"], "v"))
            job["step"] = "Écoute de ce qui est dit (IA)…"
            words = clean_words(words_from_media(tj, media, tmp))
            tj["method"] = "IA"
        job["method"] = tj.get("method", "")
        heard = lang_code(tj.get("language")) or (detect_lang_text(" ".join(w[2] for w in words[:150]))
                                                    if not src and words else "")
        if heard:
            src = heard
        job["src_lang"] = src
        if src and src == job["to"]:
            raise RuntimeError(f"Cette vidéo est déjà en {to_name.lower()}. Choisis une autre langue.")
        segs = dub_segments(words)
        if not segs:
            raise RuntimeError("Aucune parole trouvée dans cette vidéo.")
        job["segs"] = segs
        print(f"[doublage {job['id']}] {len(segs)} phrases ({job['method']}, langue {src or '?'})", flush=True)
        B = 25
        for b0 in range(0, len(segs), B):
            batch = segs[b0:b0 + B]
            job["step"] = f"Traduction et voix ({to_name.lower()})… {min(len(segs), b0 + B)}/{len(segs)} phrases"
            dub_translate(job, batch, segs[max(0, b0 - 3):b0])
            if b0 == 0:  # la 1re phrase calibre la vitesse réelle de la voix avant les autres
                dub_voice(job, batch[0])
            with ThreadPoolExecutor(max_workers=3) as ex:
                list(ex.map(lambda sg: dub_voice(job, sg), [s for s in batch if not s.get("ready")]))
            job["pct"] = round(5 + 95 * min(len(segs), b0 + B) / len(segs), 1)
            if job.get("cancel"):
                raise RuntimeError("annulé")
        job["phase"], job["step"], job["pct"] = "done", "", 100
        print(f"[doublage {job['id']}] terminé", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        job["phase"], job["error"] = "error", ("Doublage annulé." if msg == "annulé" else msg[:300])
        print(f"[doublage {job['id']}] erreur : {msg[:200]}", flush=True)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        job["finished"] = time.time()
    # hors YouTube il n'y a pas de lecteur à synchroniser : la vidéo doublée est fabriquée tout de suite
    if job["phase"] == "done" and not job.get("vid"):
        run_dub_export(job, "mp4")


@app.post("/api/dub")
def start_dub():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not GROQ_KEY:
        return jsonify(error="La clé Groq n'est pas configurée."), 500
    d = request.get_json(force=True, silent=True) or {}
    url = (d.get("url") or "").strip()
    if not re.match(r"https?://", url):
        return jsonify(error="Colle le lien de la vidéo (YouTube, TikTok, Facebook…)."), 400
    voices = dub_load_voices()
    voice = d.get("voice") or ""
    voice = OLD_DUB_VOICE.get(voice, voice)
    to = lang_code(d.get("to")) or (voices.get(voice) or {}).get("lang") or "fr"
    if voice not in voices or voices[voice]["lang"] != to:
        voice = next((v["voices"][0]["id"] for v in dub_lang_list() if v["code"] == to), "")
    if not voice:
        return jsonify(error="Aucune voix disponible pour cette langue."), 400
    orig = "supprimer" if d.get("orig") == "supprimer" else "garder"
    src = lang_code(d.get("src")) or ((DUB_PROBES.get(url) or {}).get("d") or {}).get("lang") or ""
    if src and src == to:
        return jsonify(error=f"Cette vidéo est déjà en {LANG_FR.get(to, to).lower()}. Choisis une autre langue."), 400
    cleanup()
    # même vidéo, même langue, même voix : on rouvre le doublage déjà fait (le choix de la voix d'origine
    # ne change que l'export, donc on le met juste à jour)
    for j in JOBS.values():
        if j["platform"] == "dub" and j.get("url") == url and j.get("voice_id") == voice and j["phase"] != "error":
            redo = j.get("export_state") == "error" and j["phase"] == "done" and not j.get("vid")
            if (j.get("orig") != orig or redo) and j.get("export_state") != "working":
                j["orig"] = orig
                j.pop("export_mp4", None)
                if j["phase"] == "done" and not j.get("vid"):
                    threading.Thread(target=run_dub_export, args=(j, "mp4"), daemon=True).start()
            return jsonify(job_id=j["id"])
    if sum(1 for j in JOBS.values() if j["platform"] == "dub" and not j.get("finished")) >= 2:
        return jsonify(error="Deux doublages sont déjà en cours. Attends que l'un se termine."), 409
    jid = uuid.uuid4().hex[:12]
    dd = os.path.join(BASE, "d_" + jid)
    os.makedirs(dd, exist_ok=True)
    job = {"id": jid, "platform": "dub", "source": url, "source_name": url, "url": url, "site": url_site(url),
           "limit": 0, "sort": "", "lang": "", "phase": "queued", "items": [], "error": "", "created": time.time(),
           "step": "Préparation…", "pct": 2, "dir": dd, "voice": voice, "voice_id": voice, "to": to, "orig": orig,
           "src_lang": src, "segs": [], "orig_vol": .15}
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_dub_job, args=(job,), daemon=True).start()
    return jsonify(job_id=jid)


@app.get("/api/dub/<jid>")
def dub_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "dub":
        return jsonify(error="Doublage introuvable (le serveur a peut-être redémarré). Recolle le lien."), 404
    since = request.args.get("since", type=int) or 0
    segs = j.get("segs") or []
    to = j.get("to", "fr")
    return jsonify(phase=j["phase"], error=j["error"], step=j.get("step"), pct=j.get("pct", 0), title=j.get("title", ""),
                   vid=j.get("vid", ""), site=j["site"], url=j["url"], voice=j["voice_id"], method=j.get("method", ""),
                   to=to, to_name=LANG_FR.get(to, to), src=j.get("src_lang", ""),
                   src_name=LANG_FR.get(j.get("src_lang", ""), j.get("src_lang", "")), orig=j.get("orig", "garder"),
                   total=len(segs), ready=sum(1 for s in segs if s.get("ready")), video=j.get("video_state", ""),
                   export=j.get("export_state", ""), export_step=j.get("export_step", ""),
                   export_kind=j.get("export_kind", ""), has_mp4=bool(j.get("export_mp4")),
                   segs=[{k: sg.get(k) for k in ("n", "s", "e", "slot", "src", "fr", "dur", "ready")} for sg in segs[since:]])


@app.get("/api/dub/<jid>/seg/<int:n>")
def dub_seg(jid, n):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid) or {}
    p = os.path.join(j.get("dir", ""), f"seg_{n:05d}.mp3")
    if not j or not os.path.exists(p):
        return "", 404
    return send_file(p, mimetype="audio/mpeg", max_age=86400)


def dub_voice_wav(job, out_wav, sr=48000):
    """Toutes les phrases doublées posées à leur place exacte (par blocs de 10 min pour rester léger)."""
    import numpy as np
    segs = [s for s in job["segs"] if s.get("dur")]
    total = max([job.get("duration") or 0] + [s["s"] + s["dur"] + .5 for s in segs])
    tmp = os.path.join(job["dir"], "track")
    os.makedirs(tmp, exist_ok=True)
    block, parts = 600, []
    for b, t0 in enumerate(range(0, int(total) + 1, block)):
        n = int(min(block, total - t0 + 1) * sr)
        if n <= 0:
            break
        buf = np.zeros(n, dtype=np.float32)
        for sg in segs:
            a = sg["s"] - t0
            if a + sg["dur"] < 0 or a >= block:
                continue
            raw = subprocess.run(["ffmpeg", "-v", "error", "-i", os.path.join(job["dir"], f"seg_{sg['n']:05d}.mp3"),
                                  "-ac", "1", "-ar", str(sr), "-f", "f32le", "-"], capture_output=True).stdout
            x = np.frombuffer(raw, dtype=np.float32)
            i0 = int(a * sr)
            lo, hi = max(0, i0), min(n, i0 + len(x))
            if hi > lo:
                buf[lo:hi] += x[lo - i0:hi - i0]
        wav = os.path.join(tmp, f"p{b:03d}.wav")
        subprocess.run(["ffmpeg", "-v", "error", "-y", "-f", "f32le", "-ar", str(sr), "-ac", "1", "-i", "-",
                        "-c:a", "pcm_s16le", wav], input=np.clip(buf, -1, 1).tobytes(), check=True)
        parts.append(wav)
        job["export_step"] = f"Nouvelle voix : {min(100, int((t0 + block) / max(total, 1) * 100))} %"
    lst = os.path.join(tmp, "l.txt")
    open(lst, "w").write("".join(f"file '{p}'\n" for p in parts))
    subprocess.run(["ffmpeg", "-v", "error", "-y", "-f", "concat", "-safe", "0", "-i", lst, "-c", "copy", out_wav],
                   check=True)
    for p in parts:
        os.remove(p)


def dub_duck_envelope(job, out_flac, low=0.3, rate=1000):
    """Courbe de volume du fond : 1 hors paroles, `low` pendant les paroles (d'origine et doublées), fondus doux."""
    import numpy as np
    segs = job.get("segs") or []
    total = max([job.get("duration") or 0] + [sg["e"] + 1 for sg in segs] +
                [sg["s"] + (sg.get("dur") or 0) + 1 for sg in segs]) + 2
    g = np.ones(int(total * rate), np.float32)
    for sg in segs:
        a = max(0, int((sg["s"] - .12) * rate))
        b = min(len(g), int((max(sg["e"], sg["s"] + (sg.get("dur") or 0)) + .18) * rate))
        if b > a:
            g[a:b] = low
    ramp = int(.12 * rate)  # fondus de 120 ms : pas de « pompage » audible
    k = np.ones(ramp, np.float32) / ramp
    g = np.convolve(g, k, "same").astype(np.float32)
    subprocess.run(["ffmpeg", "-v", "error", "-y", "-f", "f32le", "-ar", str(rate), "-ac", "1", "-i", "-",
                    "-c:a", "flac", "-sample_fmt", "s16", out_flac], input=g.tobytes(), check=True)


def dub_track(job, out_audio, orig_media=None):
    """Piste finale : nouvelle voix + (voix d'origine baissée) ou (musique et bruits sans la voix d'origine)."""
    tmp = os.path.join(job["dir"], "track")
    os.makedirs(tmp, exist_ok=True)
    voice_wav = os.path.join(tmp, "voix.wav")
    dub_voice_wav(job, voice_wav)
    enc = ["-c:a", "aac", "-b:a", "192k"] if out_audio.endswith(".m4a") else ["-c:a", "libmp3lame", "-b:a", "160k"]
    if orig_media and job.get("orig") == "supprimer":
        bg = job.get("bg_wav")
        if not bg or not os.path.exists(bg):
            bg = os.path.join(job["dir"], "fond.m4a")

            def prog(done, total, el):
                job["export_step"] = f"Suppression de la voix d'origine (musique et bruits gardés) : " \
                                     f"{int(done / max(total, 1) * 100)} %"
            job["export_step"] = "Suppression de la voix d'origine (musique et bruits gardés)…"
            VC.remove_voice(orig_media, job["dir"], bg, progress=prog, heavy=HEAVY,
                            cancel=lambda: job.get("cancel"))
            job["bg_wav"] = bg
        job["export_step"] = "Mixage final…"
        # pendant que l'orateur d'origine parlait (et pendant la nouvelle voix), le fond est baissé de 10 dB :
        # le peu de voix d'origine qui pourrait rester disparaît sous la nouvelle voix (comme un vrai doublage)
        env = os.path.join(tmp, "gain.flac")
        dub_duck_envelope(job, env)
        subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", voice_wav, "-i", bg, "-i", env, "-filter_complex",
                        "[0:a]aformat=sample_rates=48000:channel_layouts=stereo[v];"
                        "[1:a]aformat=sample_rates=48000:channel_layouts=stereo[b];"
                        "[2:a]aresample=48000,aformat=sample_rates=48000:channel_layouts=stereo[g];"
                        "[b][g]amultiply[d];"
                        "[v][d]amix=inputs=2:duration=first:normalize=0,alimiter=limit=0.95[a]",
                        "-map", "[a]"] + enc + [out_audio], check=True)
    elif orig_media:
        vol = job.get("orig_vol", .15)
        subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", voice_wav, "-i", orig_media, "-filter_complex",
                        f"[1:a]volume={vol},aformat=sample_rates=48000:channel_layouts=stereo[o];"
                        "[0:a]aformat=sample_rates=48000:channel_layouts=stereo[v];"
                        "[v][o]amix=inputs=2:duration=longest:normalize=0,alimiter=limit=0.95[a]",
                        "-map", "[a]"] + enc + [out_audio], check=True)
    else:
        subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", voice_wav] + enc + [out_audio], check=True)
    shutil.rmtree(tmp, ignore_errors=True)


def run_dub_export(job, kind):
    to_name = LANG_FR.get(job.get("to", "fr"), "doublé").lower()
    try:
        job["export_state"], job["export_step"], job["export_kind"] = "working", "Préparation…", kind
        base = safe_name(job.get("title") or "video", 60)
        if kind == "mp3":
            out = os.path.join(job["dir"], f"{base} - voix {to_name}.mp3")
            dub_track(job, out)
            job["export_mp3"] = out
        else:
            vdir = os.path.join(job["dir"], "v")
            os.makedirs(vdir, exist_ok=True)
            if not glob.glob(os.path.join(vdir, "src.*")):
                job["export_step"] = "Téléchargement de la vidéo…"
            media = [dub_download_video(job, vdir)]
            track = os.path.join(vdir, "piste.m4a")
            dub_track(job, track, orig_media=media[0])
            job["export_step"] = "Assemblage de la vidéo…"
            out = os.path.join(job["dir"], f"{base} - en {to_name}.mp4")
            subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", media[0], "-i", track, "-map", "0:v:0", "-map", "1:a:0",
                            "-c:v", "copy", "-c:a", "copy", "-shortest", "-movflags", "+faststart", out], check=True)
            os.remove(track)  # la vidéo source reste : un autre réglage se refait sans retélécharger
            job["export_mp4"] = out
        job["export_state"], job["export_step"] = "done", ""
        job["downloaded"] = False
    except Exception as e:
        job["export_state"], job["export_step"] = "error", f"Export impossible : {str(e)[:200]}"
        print(f"[doublage {job['id']}] export {kind} : {str(e)[:200]}", flush=True)
    job["finished"] = time.time()


@app.post("/api/dub/<jid>/export")
def dub_export(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "dub" or j["phase"] != "done":
        return jsonify(error="Le doublage doit être terminé avant l'export."), 400
    if j.get("export_state") == "working":
        return jsonify(ok=True)
    d = request.get_json(force=True, silent=True) or {}
    kind = "mp3" if d.get("kind") == "mp3" else "mp4"
    if d.get("orig") in ("garder", "supprimer"):
        j["orig"] = d["orig"]
    try:
        j["orig_vol"] = max(0, min(1, float(d.get("orig_vol", j.get("orig_vol", .15)))))
    except (TypeError, ValueError):
        j["orig_vol"] = .15
    j["export_kind"] = kind
    threading.Thread(target=run_dub_export, args=(j, kind), daemon=True).start()
    return jsonify(ok=True)


@app.get("/api/dub/<jid>/file/<kind>")
def dub_file(jid, kind):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid) or {}
    p = j.get("export_mp3" if kind == "mp3" else "export_mp4")
    if not p or not os.path.exists(p):
        return "Fichier introuvable (le serveur a peut-être redémarré).", 404
    if request.args.get("play") == "1":
        return send_file(p, mimetype="audio/mpeg" if kind == "mp3" else "video/mp4", conditional=True, max_age=0)
    return send_file(p, as_attachment=True, download_name=os.path.basename(p))


threading.Thread(target=dub_load_voices, daemon=True).start()


# ------------------------------------------------ nettoyage audio (retirer la musique, garder la voix)
import voiceclean as VC


def _hms(t):
    t = int(max(0, t))
    h, m = divmod(t, 3600)
    m, s = divmod(m, 60)
    return f"{h} h {m:02d}" if h else f"{m} min {s:02d} s" if m else f"{s} s"


def run_clean_job(job, src):
    print(f"[nettoyage {job['id']}] « {job['source_name']} »", flush=True)
    try:
        if not src:  # lien : on récupère seulement le son
            job["step"] = "Téléchargement du son…"
            d = job["dir"]
            with yt_dlp.YoutubeDL(ydl_opts(job["site"], format="bestaudio/best",
                                           outtmpl=os.path.join(d, "src.%(ext)s"))) as y:
                info = y.extract_info(job["url"], download=True)
            job["source_name"] = (info.get("title") or job["source_name"])[:120]
            media = [f for f in glob.glob(os.path.join(d, "src.*")) if not f.endswith(".part")]
            if not media:
                raise RuntimeError("Le son de ce lien n'a pas pu être téléchargé.")
            src = media[0]
        dur, has_video = VC.probe(src)
        if dur <= 0:
            raise RuntimeError("Ce fichier ne contient pas de son lisible.")
        if dur > 4 * 3600 + 60:
            raise RuntimeError("Fichier trop long : 4 heures maximum.")
        job["duration"] = dur
        job["phase"] = "transcribing"
        job["step"] = f"Nettoyage de {_hms(dur)} d'audio…"
        print(f"[nettoyage {job['id']}] durée {_hms(dur)}, vidéo={has_video}", flush=True)

        def prog(done, total, el):
            job["pct"] = round(2 + 93 * done / max(total, 1), 1)
            left = el / max(done, 1) * (total - done)
            job["step"] = f"Nettoyage : {_hms(done)} sur {_hms(total)}" + (
                f" · encore environ {_hms(left)}" if done > 30 else "")
            job["eta"] = left
        base = safe_name(job["source_name"], 70)
        voice = os.path.join(job["dir"], f"{base} - voix seule.mp3")
        VC.clean(src, job["dir"], voice, progress=prog, strength=job["strength"], heavy=HEAVY,
                 cancel=lambda: job.get("cancel"))
        job["out"] = {"voice": voice}
        if has_video and job.get("video"):
            job["step"], job["pct"] = "Remise de la voix propre sur la vidéo…", 97
            mp4 = os.path.join(job["dir"], f"{base} - voix seule.mp4")
            try:
                VC.remux_video(src, voice, mp4)
                job["out"]["video"] = mp4
            except Exception as e:
                print(f"[nettoyage {job['id']}] vidéo non refaite : {e}", flush=True)
        if src.startswith(job["dir"]):
            try:
                os.remove(src)
            except OSError:
                pass
        job["phase"], job["pct"], job["step"] = "done", 100, "Voix nettoyée"
        print(f"[nettoyage {job['id']}] terminé", flush=True)
    except Exception as e:
        job["phase"], job["error"] = "error", ("Nettoyage annulé." if str(e) == "annulé" else str(e)[:400])
        print(f"[nettoyage {job['id']}] erreur : {e}", flush=True)
    finally:
        job["finished"] = time.time()


# ---------------------------------------------------------------- envoi de gros fichiers par morceaux
# Une connexion mobile qui coupe une seconde ne fait plus échouer tout l'envoi : chaque morceau de 4 Mo
# est renvoyé tout seul, et l'envoi reprend là où il s'était arrêté.
UPLOADS = {}


@app.post("/api/upload/start")
def upload_start():
    if not authed():
        return jsonify(error="Non connecté"), 401
    d = request.get_json(force=True, silent=True) or {}
    name = os.path.basename(str(d.get("name") or "fichier"))[:150]
    try:
        size = int(d.get("size") or 0)
    except (TypeError, ValueError):
        size = 0
    if size <= 0 or size > 2 * 1024 ** 3:
        return jsonify(error="Fichier vide ou trop lourd (2 Go maximum)."), 400
    for k, u in list(UPLOADS.items()):  # envois abandonnés depuis plus de 6 h
        if time.time() - u["t"] > 6 * 3600:
            shutil.rmtree(os.path.dirname(u["path"]), ignore_errors=True)
            UPLOADS.pop(k, None)
    uid = uuid.uuid4().hex[:16]
    d0 = os.path.join(BASE, "up_" + uid)
    os.makedirs(d0, exist_ok=True)
    path = os.path.join(d0, "f" + (os.path.splitext(name)[1][:10].lower() or ".bin"))
    open(path, "wb").close()
    UPLOADS[uid] = {"path": path, "name": name, "size": size, "t": time.time(), "lock": threading.Lock()}
    return jsonify(uid=uid, got=0)


@app.get("/api/upload/<uid>")
def upload_state(uid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    u = UPLOADS.get(uid)
    if not u:
        return jsonify(error="Envoi introuvable (le serveur a redémarré). Relance l'envoi."), 404
    return jsonify(got=os.path.getsize(u["path"]), size=u["size"])


@app.post("/api/upload/<uid>/part")
def upload_part(uid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    u = UPLOADS.get(uid)
    if not u:
        return jsonify(error="Envoi introuvable (le serveur a redémarré). Relance l'envoi."), 404
    try:
        off = int(request.args.get("off") or 0)
    except ValueError:
        return jsonify(error="Morceau invalide."), 400
    data = request.get_data(cache=False)
    with u["lock"]:
        cur = os.path.getsize(u["path"])
        if off > cur:
            return jsonify(error="trou", got=cur), 409
        if off + len(data) > u["size"]:
            return jsonify(error="Morceau trop long."), 400
        with open(u["path"], "r+b") as f:
            f.seek(off)
            f.write(data)
        u["t"] = time.time()
        got = os.path.getsize(u["path"])
    return jsonify(got=got, done=got >= u["size"])


def take_upload(uid, dest_dir, base="src"):
    """Fichier complet envoyé par morceaux → déplacé dans le dossier de la tâche. Renvoie (chemin, nom)."""
    u = UPLOADS.pop(uid or "", None)
    if not u or os.path.getsize(u["path"]) < u["size"]:
        return None, None
    dst = os.path.join(dest_dir, base + os.path.splitext(u["path"])[1])
    shutil.move(u["path"], dst)
    shutil.rmtree(os.path.dirname(u["path"]), ignore_errors=True)
    return dst, os.path.splitext(u["name"])[0][:120]


@app.post("/api/clean")
def start_clean():
    if not authed():
        return jsonify(error="Non connecté"), 401
    if not VC.available():
        return jsonify(error="Le moteur de nettoyage n'est pas encore installé sur le serveur."), 500
    cleanup()
    if any(j["platform"] == "clean" and not j.get("finished") for j in JOBS.values()):
        return jsonify(error="Un nettoyage est déjà en cours. Attends qu'il se termine (ou annule-le)."), 409
    jid = uuid.uuid4().hex[:12]
    d = os.path.join(BASE, "n_" + jid)
    os.makedirs(d, exist_ok=True)
    f = request.files.get("file")
    url = (request.form.get("url") or "").strip()
    src = None
    if request.form.get("upload_id"):
        src, name = take_upload(request.form.get("upload_id"), d)
        if not src:
            shutil.rmtree(d, ignore_errors=True)
            return jsonify(error="Le fichier n'est pas arrivé en entier. Relance l'envoi."), 400
    elif f and f.filename:
        ext = os.path.splitext(f.filename)[1][:10].lower() or ".bin"
        src = os.path.join(d, "src" + ext)
        f.save(src)
        name = os.path.splitext(os.path.basename(f.filename))[0][:120]
    elif re.match(r"https?://", url):
        name = url
    else:
        shutil.rmtree(d, ignore_errors=True)
        return jsonify(error="Choisis un fichier audio ou vidéo, ou colle un lien."), 400
    print(f"[nettoyage {jid}] demande reçue : {name[:80]}", flush=True)
    try:
        strength = max(10, min(100, int(request.form.get("strength") or 100)))
    except ValueError:
        strength = 100
    site = "youtube" if re.search(r"youtu\.?be", url) else "tiktok" if "tiktok" in url else \
        "facebook" if re.search(r"facebook|fb\.watch", url) else "other"
    job = {"id": jid, "platform": "clean", "source": name, "source_name": name, "url": url, "site": site,
           "limit": 0, "sort": "", "lang": "", "phase": "queued", "items": [], "error": "", "created": time.time(),
           "step": "Préparation…", "pct": 1, "dir": d, "strength": strength,
           "video": request.form.get("video") != "0"}
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_clean_job, args=(job, src), daemon=True).start()
    return jsonify(job_id=jid)


@app.post("/api/job/<jid>/cancel")
def cancel_job(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if j:
        j["cancel"] = True
    return jsonify(ok=True)


@app.get("/api/job/<jid>/clean/<kind>")
def clean_file(jid, kind):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid) or {}
    path = (j.get("out") or {}).get(kind)
    if not path or not os.path.exists(path):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance le nettoyage.", 404
    if request.args.get("dl") != "1":
        return send_file(path, mimetype="audio/mpeg" if kind == "voice" else "video/mp4", conditional=True, max_age=0)
    return send_file(path, as_attachment=True, download_name=os.path.basename(path))


# ------------------------------------------------ kit de vente (visuels + description)
import kit as KIT


def gen_sales_copy(meta, about=""):
    a = meta.get("audience") or {}
    facts = [f"Titre : {meta.get('title')}", f"Sous-titre : {meta.get('subtitle') or ''}",
             f"Pour qui : {meta.get('pour_qui') or a.get('profil') or ''}",
             f"Niche : {meta.get('niche') or ''}",
             f"Nombre de pages : {meta.get('page_count') or ''}",
             "Bénéfices : " + " ; ".join(meta.get("benefits") or []),
             "Chapitres : " + " | ".join(meta.get("toc") or []),
             "Douleurs de l'audience : " + " ; ".join(meta.get("douleurs") or []),
             "Désirs de l'audience : " + " ; ".join(meta.get("desirs") or [])]
    if meta.get("price"):
        facts.append(f"Prix : {meta['price']}")
    if about:
        facts.append(f"Contenu du livre (extrait ou résumé) : {about[:7000]}")
    facts = [f for f in facts if f.split(":", 1)[1].strip()]
    system = (
        "Tu écris comme un vrai créateur africain francophone qui présente SON livre à sa communauté : une personne, pas "
        "une marque, pas une IA. Ta voix est chaleureuse, directe, un peu complice, parfois drôle, toujours sincère. Tu "
        "tutoies. Tu parles du quotidien réel de tes lecteurs (Cotonou, Abidjan, Dakar, Douala, Lomé, Kinshasa, la "
        "diaspora) avec des détails concrets et vivants : le transport, la famille, le travail, l'église ou la mosquée, "
        "le téléphone, l'argent du mois, le regard des autres. Tu peux partager pourquoi ce livre existe, comme une "
        "confidence (« J'ai écrit ce livre parce que… »), sans inventer d'histoire personnelle précise ni de faux "
        "témoignage.\n"
        "Règles d'écriture humaine :\n"
        "- Mélange phrases très courtes et phrases plus longues. Commence parfois une phrase par « Et », « Mais », « Bref ». "
        "Pose des questions au lecteur. Une ou deux expressions du parler francophone africain bien placées, sans caricature.\n"
        "- INTERDIT (ça sonne robot) : « Dans un monde où », « Plongez », « Découvrez », « ultime », « révolutionnaire », "
        "« incontournable », « véritable trésor », « n'attendez plus », « sans plus attendre », « transformez votre vie », "
        "« clé du succès », « booster », « en un clin d'œil », « voyage », « embarquez », « sublimer », « libérez votre "
        "potentiel », les tirets longs (—), les titres en MAJUSCULES, les listes où chaque ligne commence par un émoji.\n"
        "- Mets en gras, avec **double astérisque**, 10 à 16 mots ou courts groupes de mots qui portent l'émotion ou "
        "le bénéfice (jamais une phrase entière, jamais deux gras collés).\n"
        "- Émojis : 4 à 6 MAXIMUM dans toute la description, placés avec goût (par exemple un au début, un ou deux dans le "
        "corps, un près de l'appel à l'action). Jamais deux émojis dans la même ligne.\n"
        "- Majuscule au début de chaque phrase, de chaque intertitre et de chaque point de liste (comme en français normal).\n"
        "- Nombre de pages : écris-le UNIQUEMENT s'il est donné dans les informations, exactement ce nombre. S'il n'est pas "
        "donné, ne parle jamais d'un nombre de pages.\n"
        "- Honnêteté : pas de faux avis, pas de chiffres ou de résultats inventés, pas de garantie, pas de fausse urgence, "
        "pas de remboursement promis. Tu n'inventes aucun contenu du livre : tu t'appuies sur les chapitres fournis.")
    user = ("Écris la description de vente de cet ebook.\n" + "\n".join(facts) + "\n\n"
            "Réponds UNIQUEMENT en JSON : {\"titre_exact\": \"le titre fourni, mot pour mot, en remettant seulement les "
            "accents français oubliés (à, â, é, è, ê, ç, î, ô, û…), les apostrophes et la ponctuation correcte ; ne change, "
            "n'ajoute et n'enlève AUCUN mot ; garde ses majuscules\", \"sous_titre_exact\": \"pareil pour le sous-titre "
            "(vide s'il n'y en a pas)\", \"titre_produit\": \"titre de la fiche produit, naturel et accrocheur (max 80 "
            "caractères)\", \"accroche\": \"1 phrase pour les réseaux sociaux, qui sonne humain (max 95 caractères)\", "
            "\"points_forts\": [\"3 bénéfices très courts (max 42 caractères chacun) pour le visuel\"], "
            "\"description\": \"entre 600 et 850 mots, paragraphes de 1 à 3 phrases séparés par une ligne vide. "
            "Déroulé (sans numéroter, avec des intertitres courts et naturels écrits en **gras**, "
            "avec une majuscule au début, par exemple **Ce que tu vas trouver dedans**) : "
            "une ouverture qui accroche comme une conversation (une scène du quotidien ou une question qui pique) ; "
            "3 ou 4 situations où le lecteur se reconnaît, en petite liste avec « • » ; "
            "ce que ça coûte de rester comme ça, avec empathie, sans dramatiser ; "
            "pourquoi ce livre existe et ce qui le rend différent ; "
            "ce qu'on trouve dedans : 6 à 8 points en liste « • », chacun un bénéfice concret tiré des chapitres, "
            "avec 1 ou 2 mots en gras par point ; "
            "pour qui c'est fait, et honnêtement pour qui ce n'est pas fait ; "
            "ce qu'on reçoit (PDF lisible sur téléphone, tablette et ordinateur, le nombre de pages SEULEMENT s'il est fourni, accès dès le "
            "paiement) ; "
            "2 ou 3 questions qu'on se pose avant d'acheter, avec des réponses franches ; "
            "une fin chaleureuse qui invite à passer à l'action, avec le prix s'il est connu, comme un ami qui te pousse "
            "gentiment.\"}")
    raw = groq_chat([{"role": "system", "content": system}, {"role": "user", "content": user}],
                    max_tokens=6000, json_mode=True, tag="kit")
    out = parse_json_loose(raw)
    out["points_forts"] = [p.strip()[:48] for p in (out.get("points_forts") or []) if isinstance(p, str) and p.strip()][:3]
    out["description"] = fix_pages(tidy_copy((out.get("description") or "").replace("\\n", "\n")), meta.get("page_count"))
    for k in ("titre_produit", "accroche"):
        out[k] = cap_first(out.get(k) or "")
    out["points_forts"] = [cap_first(p) for p in out["points_forts"]]
    return out


def _bare(s):
    import unicodedata
    s = unicodedata.normalize("NFD", s or "")
    return re.sub(r"[^a-z0-9]", "", "".join(c for c in s if unicodedata.category(c) != "Mn").lower())


def accent_fix(orig, fixed):
    """Reprend la version corrigée (accents, apostrophes) seulement si les mots n'ont pas changé."""
    fixed = re.sub(r"\s+", " ", (fixed or "")).strip()
    if not orig or not fixed or _bare(orig) != _bare(fixed):
        return orig
    if orig == orig.upper() and fixed != fixed.upper():
        fixed = fixed.upper()
    return fixed


def cap_first(s):
    """Première lettre en majuscule (après les émojis, puces, ** ou guillemets éventuels)."""
    m = re.match(r"^([^\wÀ-ÿ]*)([a-zà-ÿ])", s)
    return s if not m else s[:m.start(2)] + m.group(2).upper() + s[m.end(2):]


def fix_pages(t, real):
    """Le nombre de pages ne peut être que le vrai ; sinon on retire la mention inventée."""
    pat = re.compile(r"(\d{1,4})\s*pages", re.I)
    if real:
        t = pat.sub(f"{real} pages", t)
    else:
        t = re.sub(r"\s*(?:de |d'environ |environ |plus de |près de )?\d{1,4}\s*pages(?: [a-zé]+)?", "", t, flags=re.I)
    return t


EMOJI_RE = re.compile("[\U0001F300-\U0001FAFF\u2600-\u27BF\u2B50\u2B06\u2934\u2935\u2705\u274C\u2728]\ufe0f?")


def tidy_copy(t, max_emoji=6):
    """Description propre : 6 émojis au plus, pas de tirets longs, gras équilibré, lignes vides régulières."""
    n = 0

    def keep(m):
        nonlocal n
        n += 1
        return m.group(0) if n <= max_emoji else ""
    t = EMOJI_RE.sub(keep, t)
    t = t.replace(" — ", ", ").replace("—", ", ").replace("\r", "")
    t = "\n".join(cap_first(re.sub(r"[ \t]+", " ", l).strip()) for l in t.split("\n"))
    t = re.sub(r"([.!?…]\s+)(\*\*)?([a-zà-ÿ])", lambda m: m.group(1) + (m.group(2) or "") + m.group(3).upper(), t)
    if t.count("**") % 2:
        t = t[::-1].replace("**", "", 1)[::-1]
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t.strip()


def _kit_visuals(job, d, safe, cover, meta, pal, uni, points, copy):
    """Les trois visuels 4K du kit (16:9, carré, story)."""
    fp = KIT.pick_pair(uni, job["id"], any_style=not meta.get("univers"))
    job["fonts"] = fp["name"]
    print(f"[kit {job['id']}] polices : {fp['name']} ({fp['display']} + {fp['body']})", flush=True)
    job["step"], job["pct"] = "Création du visuel 16:9 en 4K…", 70
    wide = os.path.join(d, f"{safe}_16x9_4K.jpg")
    KIT.wide_visual(cover, wide, {"title": meta.get("title") or "", "subtitle": meta.get("subtitle") or "",
                                  "points": points, "price": meta.get("price") or "", "label": meta.get("label") or "Ebook PDF",
                                  "author": meta.get("author") or "", "pages": meta.get("page_count") or 0, "pair": fp},
                    pal, uni, pdf=meta.get("pdf_path"))
    job["step"], job["pct"] = "Création du visuel carré…", 88
    square = os.path.join(d, f"{safe}_carre_4K.jpg")
    KIT.square_visual(cover, square, pal, uni, pdf=meta.get("pdf_path"), n_pages=meta.get("page_count") or 0, pair=fp)
    job["step"], job["pct"] = "Création du visuel story 9:16…", 94
    story = os.path.join(d, f"{safe}_story_9x16_4K.jpg")
    hook = (copy.get("accroche") or "").strip()
    KIT.story_visual(cover, story, {"hook": hook if 8 < len(hook) <= 95 else (meta.get("title") or ""),
                                    "title": meta.get("title") or "", "points": points, "price": meta.get("price") or "",
                                    "label": meta.get("label") or "Ebook PDF", "pair": fp},
                     pal, uni, pdf=meta.get("pdf_path"), n_pages=meta.get("page_count") or 0)
    job["step"], job["pct"] = "Création du visuel « lien en bio »…", 97
    bio = os.path.join(d, f"{safe}_lien_en_bio_4K.jpg")
    KIT.bio_square_visual(cover, bio, {"hook": meta.get("title") or "",
                                       "title": meta.get("title") or "", "price": meta.get("price") or "", "pair": fp},
                          pal, uni, pdf=meta.get("pdf_path"), n_pages=meta.get("page_count") or 0)


HEAVY = threading.Lock()  # petit serveur : jamais deux rendus lourds (visuels 4K / montage vidéo) en même temps


def run_kit_job(job, meta, cover_src, about):
    print(f"[kit {job['id']}] « {meta.get('title')} »", flush=True)
    d = os.path.join(BASE, "k_" + job["id"])
    os.makedirs(d, exist_ok=True)
    job["dir"] = d
    try:
        job["phase"] = "transcribing"
        job["step"], job["pct"] = ("Préparation de ta couverture…" if meta.get("custom_cover") else "Préparation de la couverture…"), 8
        cover = os.path.join(d, "cover.jpg")
        KIT.cover_from_upload(cover_src, cover)
        pal = meta.get("colors") or KIT.palette_from_image(cover)
        uni = meta.get("univers") or "moderne"
        copy = {}
        if GROQ_KEY:
            job["step"], job["pct"] = "Écriture de la description de vente…", 25
            try:
                copy = gen_sales_copy(meta, about)
            except Exception as e:
                print(f"[kit {job['id']}] description impossible : {str(e)[:160]}", flush=True)
                job["copy_error"] = "La description n'a pas pu être écrite (limite Groq ?). Relance dans quelques minutes."
        if copy:
            t2 = accent_fix(meta.get("title") or "", copy.get("titre_exact"))
            if t2 != meta.get("title"):
                print(f"[kit {job['id']}] titre corrigé : « {t2} »", flush=True)
                meta["title"] = t2
                job["source_name"] = t2
            if meta.get("subtitle"):
                meta["subtitle"] = accent_fix(meta["subtitle"], copy.get("sous_titre_exact"))
        points = [p for p in (meta.get("points") or []) if p][:3] or copy.get("points_forts") or \
            [b[:48] for b in (meta.get("benefits") or [])][:3]
        safe = re.sub(r"[^\w-]+", "_", meta.get("title") or "ebook")[:40].strip("_") or "ebook"
        if HEAVY.locked():
            job["step"] = "En attente : un autre rendu est en cours sur le serveur…"
        HEAVY.acquire()
        try:
            _kit_visuals(job, d, safe, cover, meta, pal, uni, points, copy)
        finally:
            HEAVY.release()
        wide, square, story, bio = (os.path.join(d, f"{safe}_{x}.jpg")
                                    for x in ("16x9_4K", "carre_4K", "story_9x16_4K", "lien_en_bio_4K"))
        zp = os.path.join(d, f"{safe}_kit.zip")
        with zipfile.ZipFile(zp, "w", zipfile.ZIP_STORED) as z:
            z.write(wide, os.path.basename(wide)); z.write(square, os.path.basename(square))
            z.write(story, os.path.basename(story)); z.write(bio, os.path.basename(bio))
            if copy.get("description"):
                z.writestr(f"{safe}_description.txt", (copy.get("titre_produit", "") + "\n\n" + re.sub(r"\*\*(.+?)\*\*", r"\1", copy["description"])
                                                       + ("\n\n" + copy["accroche"] if copy.get("accroche") else "")).encode("utf-8"))
        job.update(kit={"wide": wide, "square": square, "story": story, "bio": bio, "zip": zp}, copy=copy)
        job["phase"], job["pct"], job["step"] = "done", 100, "Kit prêt"
        print(f"[kit {job['id']}] terminé (description : {'oui' if copy.get('description') else 'non'})", flush=True)
    except Exception as e:
        msg = str(e)
        print(f"[kit {job['id']}] erreur : {msg[:200]}", flush=True)
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        job["finished"] = time.time()


def _save_custom_cover(f):
    """Couverture personnelle importée en plus de l'ebook → chemin JPEG/PNG, ou erreur."""
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in (".jpg", ".jpeg", ".png", ".webp", ".heic", ".pdf"):
        raise ValueError("Ta couverture doit être une image (JPG, PNG, WEBP) ou un PDF d'une page.")
    up = tempfile.mkdtemp(dir=BASE)
    pth = os.path.join(up, "macouverture" + ext)
    f.save(pth)
    return to_jpeg(pth) if ext == ".heic" else pth


@app.post("/api/kit")
def start_kit():
    if not authed():
        return jsonify(error="Non connecté"), 401
    cleanup()
    form = request.form if request.files or request.form else (request.get_json(force=True, silent=True) or {})
    price = re.sub(r"\s+", " ", (form.get("price") or "")).strip()[:30]
    label = re.sub(r"\s+", " ", (form.get("label") or "")).strip()[:28]
    points = [p.strip()[:48] for p in re.split(r"[\n;]+", form.get("points") or "") if p.strip()][:3]
    about = ""
    eid = form.get("ebook_job")
    if eid:
        ej = JOBS.get(eid)
        if not ej or ej.get("phase") != "done" or not os.path.exists(ej.get("cover_hd", "")):
            return jsonify(error="Cet ebook n'est plus sur le serveur (il a peut-être redémarré). Importe sa couverture à la place."), 404
        meta = dict(ej["meta"])
        cover_src = ej["cover_hd"]
        if os.path.exists(ej.get("pdf") or ""):
            meta["pdf_path"], meta["page_count"] = ej["pdf"], ej.get("page_count") or 0
    else:
        f = request.files.get("file")
        if not f or not f.filename:
            return jsonify(error="Importe la couverture de ton ebook (image ou PDF)."), 400
        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in (".jpg", ".jpeg", ".png", ".webp", ".pdf", ".heic"):
            return jsonify(error="Format non pris en charge : utilise une image (JPG, PNG) ou le PDF de l'ebook."), 400
        title = re.sub(r"\s+", " ", (form.get("title") or "")).strip()[:120]
        if not title:
            return jsonify(error="Indique le titre de l'ebook."), 400
        up = tempfile.mkdtemp(dir=BASE)
        cover_src = os.path.join(up, "upload" + ext)
        f.save(cover_src)
        if ext == ".heic":
            cover_src = to_jpeg(cover_src)
        about = (form.get("about") or "").strip()[:3000]
        if ext == ".pdf":
            about = (about + " " + KIT.pdf_text(cover_src)).strip()
        meta = {"title": title, "subtitle": (form.get("subtitle") or "").strip()[:160],
                "author": (form.get("author") or "").strip()[:60]}
        if ext == ".pdf":
            meta["pdf_path"] = cover_src
            try:
                from pypdf import PdfReader
                meta["page_count"] = len(PdfReader(cover_src).pages)
            except Exception:
                pass
    cf = request.files.get("cover")
    if cf and cf.filename:
        try:
            cover_src = _save_custom_cover(cf)
        except ValueError as e:
            return jsonify(error=str(e)), 400
        meta.pop("colors", None)  # les couleurs des visuels suivent ta couverture
        meta["custom_cover"] = True
    meta.update({k: v for k, v in (("price", price), ("label", label), ("points", points)) if v})
    if not meta.get("label"):
        meta["label"] = "Ebook PDF"
    job = {"id": uuid.uuid4().hex[:12], "platform": "kit", "source": meta["title"], "url": "", "limit": 0, "sort": "",
           "lang": "", "phase": "queued", "items": [], "source_name": meta["title"], "error": "", "created": time.time(),
           "step": "En attente…", "pct": 0}
    with LOCK:
        JOBS[job["id"]] = job
    threading.Thread(target=run_kit_job, args=(job, meta, cover_src, about), daemon=True).start()
    return jsonify(job_id=job["id"])


@app.get("/api/job/<jid>/kit")
def job_kit(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("phase") != "done":
        return jsonify(error="Kit introuvable"), 404
    return jsonify(title=j["source_name"], copy=j.get("copy") or {}, copy_error=j.get("copy_error", ""))


@app.get("/api/job/<jid>/kit/<kind>")
def job_kit_file(jid, kind):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    k = (j or {}).get("kit") or {}
    path = k.get(kind)
    if not path or not os.path.exists(path):
        return "Fichier introuvable (le serveur a peut-être redémarré). Relance.", 404
    prev = path.rsplit(".", 1)[0] + "_apercu.jpg"
    if request.args.get("prev") == "1" and os.path.exists(prev):
        return send_file(prev, max_age=600)
    return send_file(path, as_attachment=request.args.get("dl") == "1", download_name=os.path.basename(path), max_age=600)


@app.get("/api/job/<jid>/report")
def job_report(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("phase") != "done":
        return jsonify(error="Rapport introuvable"), 404
    return jsonify(report=j["report"], stats=j.get("stats", {}), name=j["source_name"], platform=j.get("src_platform"),
                   n_vids=len(j.get("vids") or []), scripts_job=j.get("scripts_job") or "", sort=j.get("sort") or "recent")


@app.get("/api/job/<jid>/full")
def job_full(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j:
        return jsonify(error="Tâche introuvable"), 404
    it = j["items"][0] if j["items"] else {}
    return jsonify(text=it.get("text", ""))


@app.get("/api/cookies")
def cookies_status():
    if not authed():
        return jsonify(error="Non connecté"), 401
    return jsonify(status=YT["status"], source=YT["source"], updated=YT["updated"], fb=FB["status"], ig=IG["status"])


@app.post("/api/cookies")
def cookies_upload():
    if not authed():
        return jsonify(error="Non connecté"), 401
    f = request.files.get("file")
    text = f.read().decode("utf-8", "ignore") if f else (request.form.get("text") or "")
    lines = [l for l in text.splitlines() if l.strip() and not l.startswith("#")]
    domains = sorted({l.split("\t")[0] for l in lines if "\t" in l})[:8]
    print(f"Dépôt cookies : {len(text)} caractères, {len(lines)} lignes, domaines {domains}, "
          f"1re ligne : {text[:40]!r}", flush=True)
    if text.lstrip().startswith(("[", "{")):
        return jsonify(error="Ce fichier est au format JSON. Dans l'extension, choisis le format « Netscape » puis refais Export."), 400
    if request.form.get("kind") == "ig" or (any("instagram.com" in l for l in lines)
                                            and not any("youtube.com" in l for l in lines)
                                            and not any("facebook.com" in l for l in lines)):
        if not valid_ig_cookies(text):
            return jsonify(error="Ce fichier ne contient pas les cookies d'un compte Instagram connecté. Connecte-toi sur "
                                 "instagram.com, puis refais Export avec l'extension depuis instagram.com."), 400
        install_ig_cookies(text)
        return jsonify(status="ok", ig="ok")
    if request.form.get("kind") == "fb" or (any("facebook.com" in l for l in lines) and not any("youtube.com" in l for l in lines)):
        if not valid_fb_cookies(text):
            return jsonify(error="Ce fichier ne contient pas les cookies d'un compte Facebook connecté. Connecte-toi sur "
                                 "facebook.com, puis refais Export avec l'extension depuis facebook.com."), 400
        install_fb_cookies(text)
        return jsonify(status="ok", fb="ok")
    if lines and not any("youtube.com" in l for l in lines):
        return jsonify(error="Ce fichier ne contient pas de cookies YouTube : fais l'export en étant sur youtube.com."), 400
    if not valid_yt_cookies(text):
        return jsonify(error="Ce fichier ne contient pas de cookies YouTube. Exporte-le depuis youtube.com avec l'extension."), 400
    install_yt_cookies(text, "upload")
    return jsonify(status="ok")


# ------------------------------------------------ clipping : moments viraux d'une longue vidéo
# durée visée (min, max) : c'est une cible, le clip va toujours jusqu'à la fin de la phrase
CLIP_LENGTHS = {"auto": (20, 90), "court": (15, 35), "moyen": (30, 60), "long": (55, 90)}
AUTO_MIN_SCORE, AUTO_MAX = 75, 15
CLIP_W, CLIP_H = 720, 1280
FONTS_DIR = os.path.join(app.root_path, "fonts")
def _cpu_quota():
    """Part de processeur accordée par l'hébergeur (0,1 sur le plan gratuit de Render)."""
    try:
        q, p = open("/sys/fs/cgroup/cpu.max").read().split()[:2]
        return 99.0 if q == "max" else int(q) / int(p)
    except Exception:
        pass
    try:
        q = int(open("/sys/fs/cgroup/cpu/cpu.cfs_quota_us").read())
        p = int(open("/sys/fs/cgroup/cpu/cpu.cfs_period_us").read())
        return 99.0 if q <= 0 else q / p
    except Exception:
        return 0.1 if os.environ.get("RENDER") and not os.environ.get("CLIP_HD") else 99.0


CPU_QUOTA = _cpu_quota()
LIGHT = CPU_QUOTA < 0.6 and os.environ.get("CLIP_HD") != "1"  # petit serveur : montage allégé
FF_THREADS = os.environ.get("FFMPEG_THREADS", "1" if LIGHT else "2")
print(f"Processeur : {CPU_QUOTA:.2f} · montage {'allégé' if LIGHT else 'HD'}", flush=True)
WINDOW, STEP = 600, 510  # analyse par tranches de 10 min qui se chevauchent


def fmt_ts(t):
    t = int(max(0, t))
    h, m, s = t // 3600, t % 3600 // 60, t % 60
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def clean_words(words):
    """[début, fin, mot] triés, fins bornées par le mot suivant, sans [Musique] & co."""
    words = [w for w in words if w[2] and not re.fullmatch(r"[\[(].*[\])]|>>|-", w[2])]
    words.sort(key=lambda w: w[0])
    for i, w in enumerate(words):
        nxt = words[i + 1][0] if i + 1 < len(words) else w[0] + 1.0
        end = w[1] if w[1] and w[1] > w[0] else w[0] + 0.6
        w[1] = max(w[0] + 0.05, min(end, nxt, w[0] + 1.5))
    return words


def words_from_json3(raw):
    data = json.loads(raw)
    words = []
    for ev in data.get("events", []):
        segs = ev.get("segs") or []
        t0 = (ev.get("tStartMs") or 0) / 1000
        dur = (ev.get("dDurationMs") or 0) / 1000
        for k, s in enumerate(segs):
            ws = (s.get("utf8") or "").split()
            if not ws:
                continue
            a = t0 + (s.get("tOffsetMs") or 0) / 1000
            b = t0 + (segs[k + 1].get("tOffsetMs") or 0) / 1000 if k + 1 < len(segs) else t0 + (dur or 2.0)
            if b <= a:
                b = a + 0.35 * len(ws)
            step = (b - a) / len(ws)
            words += [[a + i * step, a + (i + 1) * step, w] for i, w in enumerate(ws)]
    return clean_words(words)


def groq_words(path, lang, meta=None):
    """Transcription Whisper avec l'heure de chaque mot (meta["language"] = langue entendue)."""
    data = {"model": GROQ_MODEL, "response_format": "verbose_json", "temperature": "0",
            "timestamp_granularities[]": ["word", "segment"]}
    if lang:
        data["language"] = lang
    for attempt in range(6):
        with open(path, "rb") as f:
            r = requests.post("https://api.groq.com/openai/v1/audio/transcriptions",
                              headers={"Authorization": f"Bearer {GROQ_KEY}"},
                              data=data, files={"file": (os.path.basename(path), f)}, timeout=300)
        if r.status_code == 200:
            j = r.json()
            if meta is not None and j.get("language") and not meta.get("language"):
                meta["language"] = j["language"]
            ws = [[w["start"], w["end"], (w.get("word") or "").strip()] for w in j.get("words") or []]
            if not ws:  # pas de mots : on répartit le texte de chaque segment
                for sg in j.get("segments") or []:
                    t = (sg.get("text") or "").split()
                    if t:
                        st = (sg["end"] - sg["start"]) / len(t)
                        ws += [[sg["start"] + i * st, sg["start"] + (i + 1) * st, x] for i, x in enumerate(t)]
            return ws
        if r.status_code in (429, 500, 502, 503):
            try:
                wait = float(r.headers.get("retry-after"))
            except (TypeError, ValueError):
                wait = 15 * (attempt + 1)
            time.sleep(min(max(wait, 3), 120))
            continue
        if r.status_code == 401:
            raise RuntimeError("Clé Groq invalide.")
        raise RuntimeError(f"Groq a répondu {r.status_code} : {r.text[:150]}")
    raise RuntimeError("Limite Groq atteinte, réessaie plus tard.")


def sentence_ends(words):
    """ends[k] = vrai si on peut couper juste après le mot k sans couper une phrase :
    ponctuation de fin, ou vraie pause dans la parole (les sous-titres auto n'ont pas de points)."""
    punct = sum(bool(re.search(r"[.!?…]$", w[2])) for w in words) > len(words) / 60
    pause = 0.8 if punct else 0.45
    ends = []
    for k, w in enumerate(words):
        gap = words[k + 1][0] - w[1] if k + 1 < len(words) else 99
        ends.append(gap >= pause or (punct and bool(re.search(r"[.!?…]$", w[2])) and gap >= 0.05))
    return ends


def build_lines(words, ends):
    """Lignes horodatées qui finissent toujours sur une fin de phrase ou une pause."""
    lines, i = [], 0
    for k, w in enumerate(words):
        dur = w[1] - words[i][0]
        gap = words[k + 1][0] - w[1] if k + 1 < len(words) else 99
        if (ends[k] and dur >= 2.5) or (dur >= 14 and gap >= 0.25) or dur >= 20 or k == len(words) - 1:
            lines.append({"s": words[i][0], "e": w[1], "wi": i, "wj": k,
                          "text": " ".join(x[2] for x in words[i:k + 1])})
            i = k + 1
    return lines


def clip_transcript(job, info, tmp):
    """Mots horodatés : sous-titres YouTube d'abord, sinon transcription IA."""
    if job["site"] == "youtube":
        cap = pick_caption(info, job["lang"])
        if cap:
            url = cap[0] if cap[1] == "json3" else re.sub(r"([?&]fmt=)[^&]*", r"\1json3", cap[0])
            if "fmt=json3" not in url:
                url += "&fmt=json3"
            try:
                with yt_dlp.YoutubeDL(ydl_opts("youtube")) as y:
                    raw = y.urlopen(url).read().decode("utf-8", "ignore")
                words = words_from_json3(raw)
                if len(words) > 30:
                    job["method"] = "sous-titres"
                    return words
            except Exception as e:
                print(f"[clip {job['id']}] sous-titres illisibles : {str(e)[:120]}", flush=True)
    if not GROQ_KEY:
        raise RuntimeError("Cette vidéo n'a pas de sous-titres et la clé Groq n'est pas configurée.")
    job["msg"] = "Téléchargement du son…"
    opts = ydl_opts(job["site"], format="bestaudio/worst[ext=mp4]/worst/best",
                    outtmpl=os.path.join(tmp, "media.%(ext)s"))
    with yt_dlp.YoutubeDL(opts) as y:
        y.extract_info(job["url"], download=True)
    media = [p for p in glob.glob(os.path.join(tmp, "media.*")) if not p.endswith(".part")]
    if not media:
        raise RuntimeError("Téléchargement du son impossible.")
    return words_from_media(job, media[0], tmp, keep=False)


def words_from_media(job, media, tmp, keep=True):
    """Mots horodatés d'un fichier audio/vidéo déjà sur le serveur (transcription IA)."""
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", media, "-vn", "-ac", "1", "-ar", "16000",
                    "-b:a", "32k", "-f", "segment", "-segment_time", "600",
                    os.path.join(tmp, "part_%03d.mp3")], check=True)
    if not keep:
        os.remove(media)
    parts = sorted(glob.glob(os.path.join(tmp, "part_*.mp3")))
    if not parts:
        raise RuntimeError("Cette vidéo n'a pas de son.")
    words, offset = [], 0.0
    for i, p in enumerate(parts, 1):
        job["msg"] = f"Transcription IA · partie {i}/{len(parts)}"
        words += [[a + offset, b + offset, w] for a, b, w in groq_words(p, job["lang"], job)]
        offset += probe_duration(p) or 600
        os.remove(p)
    job["method"] = "IA"
    return clean_words(words)


def parse_json_obj(txt):
    m = re.search(r"\{.*\}", txt or "", re.S)
    if not m:
        return {}
    try:
        return json.loads(m.group(0))
    except Exception:
        try:
            return json.loads(re.sub(r",\s*([\]}])", r"\1", m.group(0)))
        except Exception:
            return {}


def clip_prompt(job):
    mn, mx = CLIP_LENGTHS[job["length"]]
    if job["length"] == "auto":
        duree = (f"- dure le temps qu'il faut pour que le moment soit complet et percutant : choisis toi-même la durée "
                 f"idéale, entre {mn} et {mx} secondes (calcule avec les heures des lignes) ;\n")
    else:
        duree = (f"- dure environ {mn} à {mx} secondes (calcule avec les heures des lignes). C'est une cible, pas une limite : "
                 "le clip doit TOUJOURS aller jusqu'au bout de la phrase et de l'idée en cours. Mieux vaut dépasser de "
                 "15 ou 20 secondes que couper quelqu'un au milieu de ce qu'il dit ;\n")
    combien = ("Propose tous les passages vraiment forts de cet extrait, au maximum 5"
               if job["count"] == "auto" else "Maximum 4 clips dans cet extrait")
    return (
        "Tu es un monteur expert en clips viraux pour TikTok, Reels et YouTube Shorts. On te donne un extrait "
        "horodaté de la transcription d'une longue vidéo (podcast, conférence, interview, prêche, débat…). "
        "Chaque ligne commence par son numéro, puis l'heure où elle est dite. Chaque ligne se termine sur une "
        "pause ou une fin de phrase.\n\n"
        "Ta mission : repérer les passages qui feraient d'excellents clips courts, capables de devenir viraux.\n"
        "Un bon clip :\n"
        "- commence au début d'une phrase forte qui accroche dès les 3 premières secondes (question, affirmation choc, "
        "début d'histoire, vérité qui dérange), jamais par « euh », « donc », « et », une fin de phrase ou une salutation ;\n"
        "- parle d'un vrai sujet de fond : une idée forte, une leçon, une histoire, un conseil concret, une révélation, "
        "une émotion forte, une punchline, un désaccord ;\n"
        "- se comprend tout seul, sans avoir vu le reste de la vidéo ;\n"
        "- se termine quand la personne a fini son message : sur une conclusion, une chute ou une phrase marquante. "
        "Jamais au milieu d'une phrase, d'une explication ou d'une histoire ;\n"
        + duree +
        "À éviter absolument : introductions, présentation des invités, remerciements, appels à s'abonner, "
        "publicités et partenariats, logistique, passages flous, bavardage sans fond.\n\n"
        "Note chaque clip de 0 à 100 selon son potentiel viral (90 et plus : exceptionnel, 75-89 : très bon, "
        "60-74 : correct). Sois exigeant et honnête. Ne propose rien en dessous de 60. Mieux vaut 0 ou 1 clip "
        f"excellent que 4 moyens. {combien}, qui ne se chevauchent pas.\n\n"
        "Réponds UNIQUEMENT avec un objet JSON, sans aucun texte autour, au format :\n"
        '{"clips":[{"debut":12,"fin":19,"score":87,"titre":"...","accroche":"...","pourquoi":"...","type":"..."}]}\n'
        "- debut : numéro de la ligne où le clip commence ; fin : numéro de la ligne où la personne termine son message ;\n"
        "- titre : titre court et percutant en français pour publier le clip (70 caractères maximum, sans hashtag) ;\n"
        "- accroche : la première phrase du clip, telle qu'elle est dite ;\n"
        "- pourquoi : en une phrase en français, pourquoi ce passage peut devenir viral ;\n"
        "- type : un seul mot parmi histoire, conseil, révélation, émotion, punchline, débat, humour, motivation, foi.\n"
        'S\'il n\'y a aucun bon passage, réponds {"clips":[]}.')


def fit_moment(words, ends, wi, wj, mn, mx):
    """Cale le début au début d'une phrase et la fin à la fin du message en cours.
    La durée choisie est une cible : on ne coupe jamais quelqu'un en pleine phrase pour la respecter."""
    n = len(words)
    cap = max(mx * 1.5, mx + 25)

    def dur(a, b):
        return words[b][1] - words[a][0]

    # début : remonter au début de la phrase si l'IA a démarré en plein milieu
    k = wi
    while k > 0 and not ends[k - 1] and words[wi][0] - words[k - 1][0] < 6:
        k -= 1
    if k == 0 or ends[k - 1]:
        wi = k
    # fin : aller jusqu'au bout de la phrase en cours
    k = wj
    while not ends[k] and k + 1 < n and words[k + 1][1] - words[wj][1] < 15:
        k += 1
    wj = k
    # beaucoup trop long : revenir à une fin de phrase plus tôt (jamais en dessous de la durée minimale)
    if dur(wi, wj) > cap:
        ok = [k for k in range(wi, wj) if ends[k] and mn <= dur(wi, k) <= cap]
        if ok:
            wj = ok[-1]
    # trop court : ajouter la phrase suivante tant que la personne continue de parler
    while dur(wi, wj) < mn and wj + 1 < n and words[wj + 1][0] - words[wj][1] < 2.5:
        k = wj + 1
        while not ends[k] and k + 1 < n:
            k += 1
        if dur(wi, k) > mx + 10:
            break
        wj = k
    gap_b = words[wi][0] - words[wi - 1][1] if wi > 0 else 1.0
    gap_a = words[wj + 1][0] - words[wj][1] if wj + 1 < n else 1.0
    s = max(0.0, words[wi][0] - min(0.3, max(0.05, gap_b * 0.6)))
    e = words[wj][1] + min(0.7, max(0.2, gap_a * 0.6))
    return wi, wj, s, e


def find_moments(job, words, ends, lines):
    mn, mx = CLIP_LENGTHS[job["length"]]
    total = lines[-1]["e"]
    windows, ws = [], 0.0
    while ws < total:
        idx = [i for i, l in enumerate(lines) if ws <= l["s"] < ws + WINDOW]
        if idx:
            windows.append(idx)
        if ws + WINDOW >= total:
            break
        ws += STEP
    system = clip_prompt(job)
    found = []
    job["parts"] = len(windows)
    for k, idx in enumerate(windows, 1):
        job["part"], job["msg"] = k - 1, f"Analyse IA · partie {k}/{len(windows)}"
        body = "\n".join(f"{i} [{fmt_ts(lines[i]['s'])}] {lines[i]['text']}" for i in idx)
        try:
            out = groq_chat([{"role": "system", "content": system},
                             {"role": "user", "content": f"Vidéo : {job['title']}\n\n{body}"}], max_tokens=4000)
        except RuntimeError as e:
            if "invalide" in str(e):
                raise
            print(f"[clip {job['id']}] analyse {k} ratée : {e}", flush=True)
            continue
        got = parse_json_obj(out).get("clips") or []
        if not got:
            print(f"[clip {job['id']}] partie {k} : aucun clip proposé ({len(out or '')} car. : {(out or '')[:160]!r})", flush=True)
        for c in got[:6]:
            try:
                ld, lf, score = int(c.get("debut")), int(c.get("fin")), int(float(c.get("score") or 0))
            except (TypeError, ValueError):
                continue
            if not (idx[0] <= ld <= idx[-1]) or score < 55:
                continue
            lf = max(ld, min(lf, len(lines) - 1))
            wi, wj, s, e = fit_moment(words, ends, lines[ld]["wi"], lines[lf]["wj"], mn, mx)
            if e - s < max(8, mn * 0.5):
                continue
            found.append({"s": round(s, 2), "e": round(e, 2), "score": min(score, 100),
                          "titre": str(c.get("titre") or "").strip()[:90],
                          "accroche": str(c.get("accroche") or lines[ld]["text"]).strip()[:220],
                          "pourquoi": str(c.get("pourquoi") or "").strip()[:260],
                          "type": str(c.get("type") or "").strip().lower()[:20]})
        job["part"] = k
    found.sort(key=lambda m: m["score"], reverse=True)
    kept = []
    for m in found:  # pas de doublons entre tranches qui se chevauchent
        if all(min(m["e"], o["e"]) - max(m["s"], o["s"]) < 0.3 * min(m["e"] - m["s"], o["e"] - o["s"]) for o in kept):
            kept.append(m)
    if job["count"] == "auto":
        best = [m for m in kept if m["score"] >= AUTO_MIN_SCORE][:AUTO_MAX]
        # vidéo faible : on garde quand même les 2 ou 3 meilleurs passages corrects
        return best if len(best) >= 2 else [m for m in kept if m["score"] >= 65][:3] or kept[:1]
    return kept[:job["count"]]


def ass_text(t):
    return t.replace("\\", "").replace("{", "(").replace("}", ")")


def clip_ass(words, m, job, path):
    """Sous-titres animés mot à mot + titre en haut (format ASS)."""
    blur = job["style"] == "blur"
    sub_mv, title_mv = (300, 250) if blur else (330, 170)
    head = (f"[Script Info]\nScriptType: v4.00+\nPlayResX: {CLIP_W}\nPlayResY: {CLIP_H}\nWrapStyle: 0\n"
            "ScaledBorderAndShadow: yes\n\n[V4+ Styles]\n"
            "Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, "
            "Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, "
            "MarginR, MarginV, Encoding\n"
            f"Style: Sub,Anton,68,&H00FFFFFF,&H00FFFFFF,&H00000000,&H78000000,0,0,0,0,100,100,1,0,1,5,2,2,40,40,{sub_mv},1\n"
            f"Style: Title,Anton,58,&H0000E5FF,&H0000E5FF,&H00000000,&H78000000,0,0,0,0,100,100,0.5,0,1,4,2,8,50,50,{title_mv},1\n\n"
            "[Events]\nFormat: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text\n")

    def ts(t):
        t = max(0.0, t)
        return f"{int(t // 3600)}:{int(t % 3600 // 60):02d}:{t % 60:05.2f}"

    dur = m["e"] - m["s"]
    out = []
    if job["show_title"] and m["titre"]:
        out.append(f"Dialogue: 1,{ts(0)},{ts(dur)},Title,,0,0,0,,{{\\fad(250,0)}}{ass_text(m['titre'].upper())}")
    if job["subs"]:
        ws = [[a - m["s"], b - m["s"], w] for a, b, w in words if m["s"] - 0.05 <= a < m["e"]]
        chunks, cur = [], []
        for w in ws:
            if cur and (len(cur) >= 3 or w[0] - cur[-1][1] > 0.5 or len(" ".join(x[2] for x in cur + [w])) > 18):
                chunks.append(cur)
                cur = []
            cur.append(w)
            if re.search(r"[.!?,;:…]$", w[2]):
                chunks.append(cur)
                cur = []
        if cur:
            chunks.append(cur)
        for i, c in enumerate(chunks):
            a = c[0][0]
            b = min(chunks[i + 1][0][0] if i + 1 < len(chunks) else dur, c[-1][1] + 0.4, dur)
            if b - a < 0.08:
                continue
            txt = re.sub(r"[.,;:]+$", "", " ".join(x[2] for x in c)).upper()
            out.append(f"Dialogue: 0,{ts(a)},{ts(b)},Sub,,0,0,0,,"
                       f"{{\\fscx86\\fscy86\\t(0,90,\\fscx100\\fscy100)}}{ass_text(txt)}")
    with open(path, "w", encoding="utf-8") as f:
        f.write(head + "\n".join(out) + "\n")


def clip_sources(job):
    h = 720 if job["style"] == "blur" or LIGHT else 1080  # recadrage : 1080p si le serveur est assez puissant
    fmt = (f"bv*[height<={h}][vcodec^=avc1]+ba[ext=m4a]/bv*[height<={h}][vcodec^=avc1]+ba/"
           f"bv*[height<={h}]+ba/b[height<={h}]/b")
    with yt_dlp.YoutubeDL(ydl_opts(job["site"], format=fmt, skip_download=True)) as y:
        info = y.extract_info(job["url"], download=False)
    fs = info.get("requested_formats") or [info]
    v = next((f for f in fs if f.get("vcodec") not in (None, "none")), fs[0])
    srcs = [(f["url"], f.get("http_headers") or {}) for f in fs if f.get("url")]
    return srcs, int(v.get("width") or info.get("width") or 0), int(v.get("height") or info.get("height") or 0)


def ff_input(u, hd, s, d, extra=()):
    a = []
    if u.startswith("http"):
        a += ["-reconnect", "1", "-reconnect_streamed", "1", "-reconnect_delay_max", "5"]
        if hd:
            a += ["-headers", "".join(f"{k}: {v}\r\n" for k, v in hd.items())]
    if LIGHT:  # petit serveur : un seul fil de décodage (chaque fil réserve ses propres images en mémoire)
        a += ["-threads", "1"]
    return a + list(extra) + ["-ss", f"{s:.3f}", "-t", f"{d:.3f}", "-i", u]


def sample_frames(src, s, d, keyonly, sw=480):
    """Petites images couleur du passage, avec leur heure."""
    import numpy as np
    extra = ["-skip_frame", "nokey"] if keyonly else []
    vf = ("" if keyonly else "fps=2,") + f"scale={sw}:-2,showinfo"
    cmd = (["ffmpeg", "-nostdin", "-hide_banner", "-loglevel", "info"] + ff_input(src[0], src[1], s, d, extra)
           + ["-an", "-vf", vf, "-fps_mode", "passthrough", "-f", "rawvideo", "-pix_fmt", "bgr24", "pipe:1"])
    r = subprocess.run(cmd, capture_output=True, timeout=1200)
    times = [float(x) for x in re.findall(rb"pts_time:\s*([-\d.]+)", r.stderr)]
    if not times or not r.stdout:
        return []
    sh = len(r.stdout) // (sw * 3 * len(times))
    if sh < 10:
        return []
    arr = np.frombuffer(r.stdout[:sw * sh * 3 * len(times)], dtype=np.uint8).reshape(len(times), sh, sw, 3)
    return list(zip(times, arr))


FACE = {}
FACE_MODEL = os.path.join(app.root_path, "models", "face_yunet.onnx")


def detect_faces(img):
    """Visages (x, y, l, h) dans une petite image couleur, détecteur YuNet (repère aussi les profils)."""
    import cv2
    h, w = img.shape[:2]
    if "yn" not in FACE:
        FACE["yn"] = cv2.FaceDetectorYN.create(FACE_MODEL, "", (w, h), 0.6, 0.3, 50)
    FACE["yn"].setInputSize((w, h))
    _, res = FACE["yn"].detect(img)
    if res is None:
        return []
    return [(int(r[0]), int(r[1]), int(r[2]), int(r[3])) for r in res if r[2] * r[3] >= (h / 18) ** 2]


def face_track(job, m, src, vw, vh):
    """Positions du cadre 9:16 au fil du clip : il suit le visage le plus visible,
    saute d'un coup aux changements de plan et glisse en douceur quand la personne bouge."""
    import numpy as np
    import cv2
    cw = int(vh * 9 / 16) // 2 * 2
    maxx = vw - cw
    center = maxx / 2
    d = m["e"] - m["s"]
    frames = sample_frames(src, m["s"], d, keyonly=True)
    if len(frames) < max(4, d / 4):  # images clés trop rares : on échantillonne 2 images par seconde
        frames = sample_frames(src, m["s"], d, keyonly=False)
    if not frames:
        return cw, [(0.0, center, 0.0)], 0
    sw = frames[0][1].shape[1]
    k = vw / sw
    keys, cur, pending, prev, prevg, seen = [], None, None, None, None, 0
    for t, img in frames:
        g = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        hist = cv2.calcHist([g], [0], None, [32], [0, 256])
        cv2.normalize(hist, hist)
        # changement de plan = toute l'image change (pas seulement la personne qui bouge)
        cut = prev is not None and (cv2.compareHist(prev, hist, cv2.HISTCMP_CORREL) < 0.7 or
                                    float(np.mean(np.abs(g.astype(np.int16) - prevg.astype(np.int16)))) > 60)
        prev, prevg = hist, g
        faces = detect_faces(img)
        if not faces:
            continue
        seen += 1
        big = max(w * h for _, _, w, h in faces)
        cand = [f for f in faces if f[2] * f[3] >= 0.6 * big]
        if cur is not None and not cut:  # deux visages aussi visibles : on reste sur celui qu'on filme
            pick = min(cand, key=lambda f: abs((f[0] + f[2] / 2) * k - (cur + cw / 2)))
        else:
            pick = max(cand, key=lambda f: f[2] * f[3])
        x = min(max((pick[0] + pick[2] / 2) * k - cw / 2, 0), maxx)
        t = max(0.0, t)
        if cur is None:
            cur = x
            keys.append((0.0, x, 0.0))
            continue
        if abs(x - cur) < 0.06 * vw:
            pending = None
            continue
        if cut:
            keys.append((t, x, 0.0))
            cur, pending = x, None
        elif pending and (x - cur) * (pending[1] - cur) > 0:  # la personne s'est bien déplacée : on glisse
            keys.append((pending[0], x, min(max(0.6, t - pending[0]), 2.5)))
            cur, pending = x, None
        else:
            pending = (t, x)
    if not keys:
        keys = [(0.0, center, 0.0)]
    clean = []
    for kk in sorted(keys):
        if clean and kk[0] - clean[-1][0] < 0.7:
            clean[-1] = (clean[-1][0], kk[1], clean[-1][2])
        else:
            clean.append(kk)
    return cw, clean[:60], seen


def x_expr(keys):
    """Expression ffmpeg de la position x du cadre en fonction du temps t."""
    def seg(i):
        t, x, p = keys[i]
        if p <= 0 or i == 0:
            return f"{x:.1f}"
        x0 = keys[i - 1][1]
        return f"if(lt(t,{t + p:.3f}),{x0:.1f}+({x - x0:.1f})*(t-{t:.3f})/{p:.3f},{x:.1f})"
    expr = seg(len(keys) - 1)
    for i in range(len(keys) - 2, -1, -1):
        expr = f"if(lt(t,{keys[i + 1][0]:.3f}),{seg(i)},{expr})"
    return expr


def render_clip(job, m, path, src_info):
    srcs, vw, vh = src_info
    d = m["e"] - m["s"]
    ass = os.path.join(job["dir"], f"c{m['n']:02d}.ass")
    clip_ass(job["words"], m, job, ass)
    W, H = CLIP_W, CLIP_H
    if job["style"] == "blur":
        fc = (f"[0:v]scale={W}:-2,setsar=1,split[a][b];"
              f"[a]scale=144:256:force_original_aspect_ratio=increase,crop=144:256,boxblur=6:2,"
              f"scale={W}:{H},eq=brightness=-0.12:saturation=1.2[bg];"
              f"[bg][b]overlay=(W-w)/2:(H-h)/2,fps=30")
    elif vw and vh and vw * 16 > vh * 9 + 16:  # vidéo horizontale : cadrage intelligent sur le visage
        m["msg"] = "Repérage des visages…"
        try:
            cw, keys, seen = face_track(job, m, srcs[0], vw, vh)
        except Exception as e:
            print(f"[clip {job['id']}] repérage des visages raté : {str(e)[:200]}", flush=True)
            cw, keys, seen = int(vh * 9 / 16) // 2 * 2, [(0.0, (vw - int(vh * 9 / 16) // 2 * 2) / 2, 0.0)], 0
        print(f"[clip {job['id']}] clip {m['n']} : {seen} images avec visage, {len(keys)} positions de cadre", flush=True)
        m["msg"] = "Montage…"
        fc = (f"[0:v]crop={cw}:{vh}:x='{x_expr(keys)}':y=0,scale={W}:{H}:flags={'bicubic' if LIGHT else 'lanczos'},setsar=1,fps=30")
    else:  # vidéo déjà verticale (ou taille inconnue) : on remplit l'écran
        fc = f"[0:v]scale={W}:{H}:force_original_aspect_ratio=increase,crop={W}:{H},setsar=1,fps=30"
    fc += f",ass=filename={ass}:fontsdir={FONTS_DIR},format=yuv420p[v]"
    cmd = ["ffmpeg", "-y", "-loglevel", "error", "-nostdin"]
    for u, hd in srcs:
        cmd += ff_input(u, hd, m["s"], d)
    audio = "1:a:0" if len(srcs) > 1 else "0:a:0?"
    if LIGHT:
        cmd += ["-filter_complex_threads", "1", "-filter_threads", "1"]
    cmd += ["-filter_complex", fc, "-map", "[v]", "-map", audio,
            "-af", "loudnorm=I=-14:TP=-1.5:LRA=11", "-c:v", "libx264", "-preset", "superfast" if LIGHT else "veryfast", "-crf", "23" if LIGHT else "22",
            *(["-x264-params", "rc-lookahead=8:ref=1"] if LIGHT else []),
            "-c:a", "aac", "-b:a", "128k", "-ar", "44100", "-movflags", "+faststart",
            "-threads", FF_THREADS, "-t", f"{d:.3f}", path]
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=2400)
    if r.returncode != 0 or not os.path.exists(path) or os.path.getsize(path) < 10000:
        raise RuntimeError((r.stderr or "montage impossible").strip()[-300:])


def run_clip_job(job):
    print(f"[clip {job['id']}] {job['url']} (clips : {job['count']}, {job['length']}, {job['style']})", flush=True)
    tmp = tempfile.mkdtemp(dir=BASE)
    try:
        job["phase"], job["msg"] = "listing", "Lecture de la vidéo…"
        with yt_dlp.YoutubeDL(ydl_opts(job["site"], skip_download=True)) as y:
            info = y.extract_info(job["url"], download=False)
        if info.get("entries"):
            raise RuntimeError("C'est une playlist ou une chaîne : colle le lien d'une seule vidéo.")
        job["title"] = info.get("title") or "Vidéo"
        job["duration"] = info.get("duration") or 0
        job["vid"] = info.get("id") or ""
        if info.get("is_live") or info.get("live_status") in ("is_live", "is_upcoming"):
            raise RuntimeError("Cette vidéo est un live en cours : attends la fin du direct puis relance.")
        if job["duration"] and job["duration"] > 4 * 3600:
            raise RuntimeError("Vidéo trop longue (4 h maximum).")
        if job["duration"] and job["duration"] < 90:
            raise RuntimeError("Vidéo trop courte : colle une longue vidéo (au moins quelques minutes).")
        job["phase"], job["msg"] = "transcribing", "Récupération du texte…"
        words = clip_transcript(job, info, tmp)
        if len(words) < 40:
            raise RuntimeError("Pas assez de paroles dans cette vidéo pour trouver des moments forts.")
        job["words"] = words
        ends = sentence_ends(words)
        lines = build_lines(words, ends)
        job["phase"] = "analyzing"
        moments = find_moments(job, words, ends, lines)
        if not moments:
            print(f"[clip {job['id']}] {len(words)} mots, {len(lines)} lignes, {job.get('parts')} parties analysées, méthode {job.get('method')}", flush=True)
            raise RuntimeError("L'IA n'a trouvé aucun passage assez fort dans cette vidéo. Essaie une autre durée de clip.")
        for n, m in enumerate(moments, 1):
            m.update(n=n, status="pending", msg="", size=0, file="")
        job["moments"] = moments
        job["phase"] = "rendering"
        srcs = None
        for m in moments:
            if shutil.disk_usage(BASE).free < 300 * 1024 ** 2:
                m["status"], m["msg"] = "error", "Serveur plein : télécharge les clips prêts puis relance."
                continue
            m["status"], m["msg"] = "working", "Montage…"
            path = os.path.join(job["dir"], f"clip_{m['n']:02d}.mp4")
            for attempt in range(2):
                try:
                    if srcs is None or attempt:
                        srcs = clip_sources(job)
                    with HEAVY:
                        render_clip(job, m, path, srcs)
                    safe = safe_name(m["titre"] or job["title"], 50).replace(" ", "_")
                    m.update(status="done", msg="", size=os.path.getsize(path), file=path,
                             name=f"Clip_{m['n']:02d}_{safe}.mp4")
                    break
                except Exception as e:
                    msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
                    print(f"[clip {job['id']}] clip {m['n']} essai {attempt + 1} : {msg[:300]}", flush=True)
                    if is_bot_block(msg):
                        msg = bot_message()
                    m["status"], m["msg"] = "error", ("Montage raté : " + msg)[:200]
        if not any(m["status"] == "done" for m in moments):
            raise RuntimeError(moments[0]["msg"] or "Aucun clip n'a pu être monté.")
        job["phase"], job["msg"] = "done", ""
        print(f"[clip {job['id']}] terminé : {sum(m['status'] == 'done' for m in moments)}/{len(moments)} clips", flush=True)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        print(f"[clip {job['id']}] erreur : {msg[:300]}", flush=True)
        if job["site"] == "youtube" and is_bot_block(msg):
            msg = bot_message()
        if "Unsupported URL" in msg:
            msg = "Lien non reconnu. Colle le lien d'une vidéo YouTube."
        job["phase"], job["error"] = "error", msg[:300]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        job["finished"] = time.time()


@app.post("/api/clip")
def start_clip():
    if not authed():
        return jsonify(error="Non connecté"), 401
    cleanup()
    d = request.get_json(force=True) or {}
    m = re.search(r"https?://\S+", (d.get("url") or "").strip())
    if not m:
        return jsonify(error="Colle le lien complet de la vidéo (il commence par https://)."), 400
    if any(j["platform"] == "clip" and not j.get("finished") for j in JOBS.values()):
        return jsonify(error="Un clipping est déjà en cours. Attends qu'il se termine."), 409
    url = m.group(0)
    try:
        count = "auto" if d.get("count") in (None, "", "auto") else max(1, min(int(d.get("count")), 15))
    except (TypeError, ValueError):
        count = "auto"
    jid = uuid.uuid4().hex[:12]
    job = {"id": jid, "platform": "clip", "url": url, "source": url,
           "site": "youtube" if re.search(r"youtu\.?be", url) else "other",
           "count": count, "length": d.get("length") if d.get("length") in CLIP_LENGTHS else "auto",
           "style": "blur" if d.get("style") == "blur" else "smart",
           "subs": d.get("subs", True) is not False, "show_title": d.get("title", True) is not False,
           "lang": (d.get("lang") or "").strip()[:5], "phase": "queued", "msg": "En attente…", "error": "",
           "title": "", "duration": 0, "vid": "", "method": "", "part": 0, "parts": 0, "moments": [],
           "words": [], "items": [], "created": time.time(), "dir": os.path.join(BASE, "c_" + jid)}
    os.makedirs(job["dir"], exist_ok=True)
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_clip_job, args=(job,), daemon=True).start()
    return jsonify(job_id=jid)


@app.get("/api/clip/<jid>")
def clip_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "clip":
        return jsonify(error="Clipping introuvable (le serveur a peut-être redémarré). Relance-le."), 404
    keys = ("n", "s", "e", "score", "titre", "accroche", "pourquoi", "type", "status", "msg", "size")
    return jsonify(phase=j["phase"], msg=j["msg"], error=j["error"], title=j["title"], duration=j["duration"],
                   vid=j["vid"], url=j["url"], method=j["method"], part=j["part"], parts=j["parts"],
                   style=j["style"], moments=[{k: m.get(k) for k in keys} for m in j["moments"]])


@app.get("/api/clip/<jid>/v/<int:n>")
def clip_video(jid, n):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    m = next((x for x in (j or {}).get("moments", []) if x["n"] == n and x["status"] == "done"), None)
    if not m or not os.path.exists(m["file"]):
        return "Clip introuvable (le serveur a peut-être redémarré). Relance le clipping.", 404
    return send_file(m["file"], mimetype="video/mp4", as_attachment=request.args.get("dl") == "1",
                     download_name=m["name"], max_age=3600, conditional=True)


@app.get("/api/clip/<jid>/zip")
def clip_zip(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    done = [m for m in (j or {}).get("moments", []) if m["status"] == "done" and os.path.exists(m["file"])]
    if not done:
        return "Aucun clip prêt (le serveur a peut-être redémarré).", 404
    zpath = os.path.join(j["dir"], "clips.zip")
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_STORED) as z:
        for m in done:
            z.write(m["file"], m["name"])
        z.writestr("titres.txt", "\n\n".join(
            f"Clip {m['n']:02d} · {fmt_ts(m['s'])} → {fmt_ts(m['e'])} · note {m['score']}/100\n{m['titre']}\n{m['pourquoi']}"
            for m in done))
    safe = safe_name(j["title"], 40).replace(" ", "_")
    return send_file(zpath, as_attachment=True, download_name=f"Clips_{safe}.zip", mimetype="application/zip")


@app.get("/favicon.ico")
def favicon():
    return send_file(os.path.join(app.root_path, "static", "favicon.ico"), mimetype="image/x-icon")


@app.errorhandler(413)
def too_big(_):
    return jsonify(error="Fichier trop lourd (2 Go maximum)."), 413


@app.get("/health")
def health():
    return "ok"


# ------------------------------------------------ garder le serveur éveillé pendant un long travail
@app.get("/ping")
def ping():
    return "ok"


# ---------------------------------------------------------------- Snap & Insta : stories et vidéos sans filigrane
import social as SOCIAL


def ig_extract(url):
    """Instagram (reel, post, story, highlight) via yt-dlp, avec les cookies du compte si déposés."""
    try:
        with yt_dlp.YoutubeDL(ydl_opts("instagram", skip_download=True, ignore_no_formats_error=True)) as y:
            info = y.extract_info(url, download=False)
    except Exception as e:
        msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR: ", "")
        if re.search(r"login|log in|rate.?limit|not available|cookies|private|401|403|checkpoint", msg, re.I):
            if IG["status"] == "ok":
                raise RuntimeError("Instagram refuse l'accès : la story est peut-être privée, expirée, ou tes cookies "
                                   "Instagram ont expiré (refais l'export et redépose-les).")
            raise RuntimeError("Instagram demande d'être connecté pour ce lien (les stories en particulier). "
                               "Connecte Instagram juste en dessous (une seule fois), puis recolle le lien.")
        if re.search(r"no video|there is no video", msg, re.I):
            raise RuntimeError("Ce post ne contient que des photos, pas de vidéo.")
        raise RuntimeError(msg[:220])
    entries = info.get("entries") if info.get("_type") in ("playlist", "multi_video") else [info]
    items = []
    for e in entries or []:
        if not e:
            continue
        fmts = e.get("requested_formats")
        thumb = e.get("thumbnail") or ""
        if fmts and len(fmts) > 1:
            items.append({"kind": "video", "parts": [{"url": f["url"], "headers": f.get("http_headers") or {}}
                                                     for f in fmts], "thumb": thumb,
                          "duration": e.get("duration"), "group": "Instagram", "id": str(e.get("id") or "")})
        elif e.get("url") or fmts:
            f = fmts[0] if fmts else e
            vid = (f.get("vcodec") or e.get("vcodec")) not in (None, "none") or (e.get("ext") or "") in ("mp4", "webm")
            items.append({"kind": "video" if vid else "image", "url": f["url"],
                          "headers": f.get("http_headers") or e.get("http_headers") or {}, "thumb": thumb,
                          "duration": e.get("duration"), "group": "Instagram", "id": str(e.get("id") or "")})
        elif thumb:  # photo seule
            items.append({"kind": "image", "url": thumb, "headers": {}, "thumb": thumb, "duration": None,
                          "group": "Instagram", "id": str(e.get("id") or "")})
    if not items:
        raise RuntimeError("Kopi ne trouve aucune vidéo sur ce lien Instagram.")
    title = info.get("uploader") or info.get("channel") or info.get("title") or "Instagram"
    return title, items


def social_fetch(job, i):
    """Télécharge un média sur le serveur (une seule fois) et renvoie son chemin."""
    it = job["items"][i]
    with job["locks"][i]:
        if it.get("file") and os.path.exists(it["file"]):
            return it["file"]
        ext = ".jpg" if it["kind"] == "image" else ".mp4"
        base = safe_name(f"{job['source_name']} {i + 1:02d}", 60)
        out = os.path.join(job["dir"], base + ext)
        hdr = dict(SOCIAL.HEADERS)
        if it.get("parts"):  # Instagram : vidéo et son séparés → téléchargés puis réunis sans réencoder
            cmd, tmps = ["ffmpeg", "-v", "error", "-y"], []
            for k, p in enumerate(it["parts"]):
                tp = os.path.join(job["dir"], f".part{i}_{k}")
                with requests.get(p["url"], headers={**hdr, **(p.get("headers") or {})}, stream=True, timeout=60) as r:
                    if r.status_code != 200:
                        raise RuntimeError(f"Instagram refuse le fichier (erreur {r.status_code}). Recolle le lien.")
                    with open(tp, "wb") as f:
                        for chunk in r.iter_content(1 << 16):
                            f.write(chunk)
                tmps.append(tp)
                cmd += ["-i", tp]
            cmd += ["-map", "0:v:0", "-map", "1:a:0?", "-c", "copy", "-movflags", "+faststart", out]
            r = subprocess.run(cmd, capture_output=True, timeout=600)
            for tp in tmps:
                os.remove(tp)
            if r.returncode != 0 or not os.path.exists(out) or os.path.getsize(out) < 10000:
                raise RuntimeError("Assemblage de la vidéo impossible (le lien a peut-être expiré : recolle-le).")
        else:
            hdr.update(it.get("headers") or {})
            if job["site"] == "snapchat":
                hdr["Referer"] = "https://www.snapchat.com/"
            with requests.get(it["url"], headers=hdr, stream=True, timeout=60) as r:
                if r.status_code != 200:
                    raise RuntimeError(f"Le serveur de {job['site'].capitalize()} refuse le fichier "
                                       f"(erreur {r.status_code}). Recolle le lien.")
                ct = r.headers.get("content-type", "")
                if "image" in ct:
                    it["kind"], ext = "image", ".png" if "png" in ct else ".webp" if "webp" in ct else ".jpg"
                elif "video" in ct or "mp4" in ct:
                    it["kind"], ext = "video", ".mp4"
                out = os.path.join(job["dir"], base + ext)
                size = 0
                with open(out + ".part", "wb") as f:
                    for chunk in r.iter_content(1 << 16):
                        size += len(chunk)
                        if size > 400 * 1024 * 1024:
                            raise RuntimeError("Fichier trop lourd (plus de 400 Mo).")
                        f.write(chunk)
                if size < 2000:
                    os.remove(out + ".part")
                    raise RuntimeError("Le fichier reçu est vide (story expirée ?). Recolle le lien.")
                os.replace(out + ".part", out)
        it["file"] = out
        it["size"] = os.path.getsize(out)
        return out


def run_social_prefetch(job):
    """Prépare tous les fichiers en arrière-plan : le bouton Télécharger répond tout de suite."""
    for i in range(len(job["items"])):
        try:
            social_fetch(job, i)
        except Exception as e:
            job["items"][i]["error"] = str(e)[:200]
        job["ready"] = sum(1 for it in job["items"] if it.get("file"))
    job["phase"], job["finished"] = "done", time.time()


@app.post("/api/social")
def social_probe():
    if not authed():
        return jsonify(error="Non connecté"), 401
    url = ((request.get_json(force=True, silent=True) or {}).get("url") or "").strip()
    m = re.search(r"https?://\S+", url)
    if not m:
        return jsonify(error="Colle le lien de la story ou de la vidéo (Snapchat ou Instagram)."), 400
    url = m.group(0).rstrip(").,")
    cleanup()
    if SOCIAL.is_snap(url):
        site = "snapchat"
    elif re.search(r"instagram\.com|instagr\.am", url, re.I):
        site = "instagram"
    else:
        return jsonify(error="Ce lien n'est ni Snapchat ni Instagram. Pour TikTok, utilise l'onglet TikTok."), 400
    try:
        title, items = (SOCIAL.snap_extract(url) if site == "snapchat" else ig_extract(url))
    except requests.RequestException:
        return jsonify(error=f"{site.capitalize()} ne répond pas. Réessaie dans un instant."), 502
    except Exception as e:
        print(f"[snap-insta] {site} {url} : {str(e)[:160]}", flush=True)
        return jsonify(error=str(e)[:300]), 400
    items = items[:60]
    jid = uuid.uuid4().hex[:12]
    d = os.path.join(BASE, "sc_" + jid)
    os.makedirs(d, exist_ok=True)
    job = {"id": jid, "platform": "social", "site": site, "source": url, "source_name": title or site,
           "url": url, "phase": "working", "items": items, "error": "", "created": time.time(), "dir": d,
           "locks": [threading.Lock() for _ in items], "ready": 0, "downloaded": True}
    with LOCK:
        JOBS[jid] = job
    print(f"[snap-insta {jid}] {site} « {title} » : {len(items)} média(s)", flush=True)
    threading.Thread(target=run_social_prefetch, args=(job,), daemon=True).start()
    return jsonify(id=jid, site=site, title=title, items=[
        {"i": k, "kind": it["kind"], "group": it.get("group", ""), "duration": it.get("duration"),
         "thumb": bool(it.get("thumb"))} for k, it in enumerate(items)])


def _social_job(jid):
    j = JOBS.get(jid)
    return j if j and j.get("platform") == "social" else None


@app.get("/api/social/<jid>")
def social_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = _social_job(jid)
    if not j:
        return jsonify(error="Lien expiré (le serveur a redémarré). Recolle le lien."), 404
    return jsonify(phase=j["phase"], ready=j.get("ready", 0), items=[
        {"i": k, "kind": it["kind"], "ok": bool(it.get("file")), "error": it.get("error", ""),
         "size": it.get("size", 0)} for k, it in enumerate(j["items"])])


@app.get("/api/social/<jid>/thumb/<int:i>")
def social_thumb(jid, i):
    if not authed():
        return "Non connecté", 401
    j = _social_job(jid)
    if not j or i >= len(j["items"]):
        return "", 404
    it = j["items"][i]
    if "thumb_img" not in it:
        it["thumb_img"] = None
        src = it.get("thumb") or (it["url"] if it["kind"] == "image" and it.get("url") else "")
        if src:
            try:
                r = requests.get(src, headers={**SOCIAL.HEADERS, "Referer": "https://www.snapchat.com/"}, timeout=20)
                im = Image.open(io.BytesIO(r.content)).convert("RGB")
                im.thumbnail((360, 640))
                b = io.BytesIO()
                im.save(b, "JPEG", quality=80)
                it["thumb_img"] = b.getvalue()
            except Exception:
                pass
    if not it["thumb_img"]:
        return "", 404
    return send_file(io.BytesIO(it["thumb_img"]), mimetype="image/jpeg", max_age=3600)


@app.get("/api/social/<jid>/file/<int:i>")
def social_file(jid, i):
    if not authed():
        return "Non connecté", 401
    j = _social_job(jid)
    if not j or i >= len(j["items"]):
        return "Lien expiré (le serveur a redémarré). Recolle le lien dans Kopi.", 404
    try:
        p = social_fetch(j, i)
    except Exception as e:
        return str(e), 502
    mime = "image/jpeg" if p.endswith(".jpg") else "image/png" if p.endswith(".png") else \
        "image/webp" if p.endswith(".webp") else "video/mp4"
    if request.args.get("dl") != "1":
        return send_file(p, mimetype=mime, conditional=True, max_age=0)
    return send_file(p, mimetype=mime, as_attachment=True, download_name=os.path.basename(p))


@app.get("/api/social/<jid>/zip")
def social_zip(jid):
    if not authed():
        return "Non connecté", 401
    j = _social_job(jid)
    if not j:
        return "Lien expiré (le serveur a redémarré). Recolle le lien dans Kopi.", 404
    files = []
    for i in range(len(j["items"])):
        try:
            files.append(social_fetch(j, i))
        except Exception:
            pass
    if not files:
        return "Aucun fichier n'a pu être téléchargé.", 502
    z = os.path.join(j["dir"], safe_name(j["source_name"], 60) + ".zip")
    with zipfile.ZipFile(z, "w", zipfile.ZIP_STORED) as zf:
        for f in files:
            zf.write(f, os.path.basename(f))
    return send_file(z, mimetype="application/zip", as_attachment=True, download_name=os.path.basename(z))


# ---------------------------------------------------------------- Couverture : remplacer celle d'un ebook existant
import coverswap as CS


def run_cover_job(job):
    d = job["dir"]
    job.update(phase="working", step="Kopi pose ta nouvelle couverture…", pct=20, error="")
    try:
        ext = job["book_ext"]
        out = os.path.join(d, job["out_name"])
        if ext == ".pdf":
            info = CS.swap_pdf(job["book"], job["cover"], out, mode=job["mode"], fit=job["fit"], remove=job["remove"])
            job["pct"] = 70
            job["previews"] = CS.preview(out, pages=3, width=420)
        else:
            info = CS.swap_docx(job["book"], job["cover"], out, mode=job["mode"])
            job["previews"] = []
        job.update(info=info, out=out, phase="done", step="Terminé", pct=100, downloaded=False)
    except Exception as e:
        msg = str(e)
        if "EOF marker" in msg or "PdfReadError" in type(e).__name__ or "not a zip" in msg.lower():
            msg = "Ce fichier est abîmé ou n'est pas un vrai PDF / Word. Ré-exporte ton ebook puis réessaie."
        job.update(phase="error", error=msg[:300], step="")
        print(f"couverture : erreur {msg[:200]}", flush=True)
    finally:
        job["finished"] = time.time()


def _cover_opts(job, form):
    job["mode"] = "ajouter" if form.get("mode") == "ajouter" else "remplacer"
    job["fit"] = "entiere" if form.get("fit") == "entiere" else "remplir"
    try:
        job["remove"] = max(1, min(5, int(form.get("remove") or 1)))
    except ValueError:
        job["remove"] = 1


@app.post("/api/cover")
def start_cover():
    if not authed():
        return jsonify(error="Non connecté"), 401
    cleanup()
    book, cov = request.files.get("book"), request.files.get("cover")
    if not book or not book.filename:
        return jsonify(error="Choisis ton ebook (PDF ou Word)."), 400
    if not cov or not cov.filename:
        return jsonify(error="Choisis ta nouvelle couverture (image JPG, PNG… ou PDF)."), 400
    bext = os.path.splitext(book.filename)[1].lower()
    if bext not in (".pdf", ".docx"):
        return jsonify(error="L'ebook doit être un PDF ou un fichier Word (.docx)."), 400
    cext = os.path.splitext(cov.filename)[1].lower()[:10] or ".jpg"
    jid = uuid.uuid4().hex[:12]
    d = os.path.join(BASE, "cv_" + jid)
    os.makedirs(d, exist_ok=True)
    bpath, cpath = os.path.join(d, "livre" + bext), os.path.join(d, "couverture" + cext)
    book.save(bpath)
    cov.save(cpath)
    try:
        CS.load_cover(cpath)
    except Exception:
        shutil.rmtree(d, ignore_errors=True)
        return jsonify(error="Kopi n'arrive pas à lire ta couverture. Utilise une image JPG ou PNG."), 400
    name = os.path.splitext(os.path.basename(book.filename))[0][:120] or "ebook"
    job = {"id": jid, "platform": "cover", "source": name, "source_name": name, "url": "", "limit": 0, "sort": "",
           "lang": "", "phase": "queued", "items": [], "error": "", "created": time.time(), "step": "Envoi…",
           "pct": 5, "dir": d, "book": bpath, "book_ext": bext, "cover": cpath,
           "out_name": re.sub(r'[\\/:*?"<>|]+', " ", name).strip() + " - nouvelle couverture" + bext}
    _cover_opts(job, request.form)
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_cover_job, args=(job,), daemon=True).start()
    return jsonify(job_id=jid)


@app.post("/api/cover/<jid>/redo")
def redo_cover(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "cover" or not os.path.exists(j.get("book", "")):
        return jsonify(error="Les fichiers ne sont plus sur le serveur. Réimporte ton ebook et ta couverture."), 404
    if j.get("phase") in ("queued", "working"):
        return jsonify(error="Patiente, Kopi termine déjà."), 409
    f = request.files.get("cover")
    if f and f.filename:
        cpath = os.path.join(j["dir"], "couverture2" + (os.path.splitext(f.filename)[1].lower()[:10] or ".jpg"))
        f.save(cpath)
        j["cover"] = cpath
    _cover_opts(j, request.form)
    j.update(phase="queued", pct=5, finished=None)
    threading.Thread(target=run_cover_job, args=(j,), daemon=True).start()
    return jsonify(job_id=jid)


@app.get("/api/cover/<jid>")
def cover_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "cover":
        return jsonify(error="Tâche introuvable (le serveur a peut-être redémarré). Réimporte tes fichiers."), 404
    return jsonify(phase=j["phase"], step=j.get("step", ""), pct=j.get("pct", 0), error=j.get("error", ""),
                   info=j.get("info") or {}, previews=len(j.get("previews") or []), kind=j["book_ext"].strip("."),
                   name=j.get("out_name", ""), mode=j.get("mode"), fit=j.get("fit"), remove=j.get("remove"))


@app.get("/api/cover/<jid>/page/<int:n>")
def cover_page(jid, n):
    if not authed():
        return "Non connecté", 401
    pv = (JOBS.get(jid) or {}).get("previews") or []
    if n >= len(pv):
        return "Aperçu introuvable", 404
    return send_file(io.BytesIO(pv[n]), mimetype="image/jpeg", max_age=0)


@app.get("/api/cover/<jid>/file")
def cover_file(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid) or {}
    out = j.get("out")
    if not out or not os.path.exists(out):
        return "Fichier introuvable (le serveur a peut-être redémarré). Réimporte ton ebook et ta couverture.", 404
    mime = "application/pdf" if out.endswith(".pdf") else \
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    if request.args.get("dl") != "1":
        return send_file(out, mimetype=mime, max_age=0)
    return send_file(out, mimetype=mime, as_attachment=True, download_name=os.path.basename(out))


@app.after_request
def _instance_header(resp):
    resp.headers["X-Kopi-Instance"] = INSTANCE
    return resp


@app.after_request
def _mark_downloaded(resp):
    """Dès qu'un résultat est téléchargé, le serveur n'a plus besoin de rester éveillé pour lui."""
    try:
        if request.method == "GET" and resp.status_code == 200 and \
                "attachment" in (resp.headers.get("Content-Disposition") or ""):
            m = re.search(r"/api/(?:[a-z]+/)?([0-9a-f]{12})(?:/|$)", request.path)
            if m and m.group(1) in JOBS:
                JOBS[m.group(1)]["downloaded"] = True
    except Exception:
        pass
    return resp


# ---------------------------------------------------------------- Extrait : une séquence d'une vidéo YouTube
CUT_QUAL = {
    "max": ("bv*+ba/b", "Meilleure qualité disponible"),
    "1080": ("bv*[height<=1080]+ba/b[height<=1080]/bv*+ba/b", "1080p"),
    "h264": ("bv*[vcodec^=avc1][height<=1080]+ba[acodec^=mp4a]/b[vcodec^=avc1]/bv*[height<=1080]+ba/b",
             "1080p compatible partout (H.264)"),
    "720": ("bv*[height<=720]+ba/b[height<=720]/bv*+ba/b", "720p"),
}


def parse_ts(v):
    """« 5 » = 5 min · « 5:30 » = 5 min 30 s · « 1:05:30 » = 1 h 5 min 30 s · « 90s » = 90 secondes."""
    v = str(v or "").strip().lower().replace(",", ".").replace(" ", "")
    if not v:
        return None
    m = re.fullmatch(r"(?:(\d+)h)?(?:(\d+)(?:min|mn|m))?(?:(\d+(?:\.\d+)?)s?)?", v)
    if ":" in v:
        parts = v.split(":")
        try:
            nums = [float(x or 0) for x in parts]
        except ValueError:
            return None
        t = 0.0
        for x in nums:
            t = t * 60 + x
        return t
    if re.fullmatch(r"\d+(?:\.\d+)?", v):
        return float(v) * 60  # un nombre seul = des minutes
    if re.fullmatch(r"\d+(?:\.\d+)?s(?:ec)?", v):
        return float(re.match(r"[\d.]+", v).group())
    if m and any(m.groups()):
        h, mi, se = m.groups()
        return int(h or 0) * 3600 + int(mi or 0) * 60 + float(se or 0)
    return None


def run_cut_probe(job):
    try:
        info = None
        for attempt in range(3):
            try:
                with yt_dlp.YoutubeDL(ydl_opts("youtube", skip_download=True)) as y:
                    info = y.extract_info(job["url"], download=False)
                if [f for f in info.get("formats") or [] if f.get("vcodec") not in (None, "none")]:
                    break
                raise RuntimeError("YouTube n'a donné aucun format vidéo")
            except Exception as e:
                print(f"[extrait {job['id']}] essai {attempt + 1} : {str(e)[:150]}", flush=True)
                if attempt == 2:
                    raise
                job["step"] = "YouTube fait des difficultés, Kopi réessaie…"
                time.sleep(20)
                if WARP.get("conf") and not warp_alive():   # on relance le tunnel avant de réessayer
                    try:
                        WARP["proc"].kill()
                    except Exception:
                        pass
                    WARP["proxy"] = ""
                    WARP["proc"] = subprocess.Popen(["wireproxy", "-c", WARP["conf"]],
                                                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                    time.sleep(6)
        fm = [f for f in info.get("formats") or [] if f.get("vcodec") not in (None, "none")]
        job.update(title=info.get("title") or "Vidéo YouTube", duration=int(info.get("duration") or 0),
                   channel=info.get("channel") or info.get("uploader") or "",
                   vid=info.get("id") or "", max_h=max([f.get("height") or 0 for f in fm] or [0]),
                   heights=sorted({f.get("height") for f in fm if f.get("height")}, reverse=True)[:8], step="")
        if job["phase"] == "analyzing":   # l'utilisateur a peut-être déjà lancé le téléchargement
            job["phase"] = "ready"
        print(f"[extrait {job['id']}] « {job['title'][:60]} » {job['duration']} s, jusqu'à {job['max_h']}p", flush=True)
    except Exception as e:
        if job["phase"] == "analyzing":
            job["phase"], job["error"] = "error", ("YouTube bloque le serveur de Kopi pour le moment. Réessaie dans "
                                                    "quelques minutes.")
        print(f"[extrait {job['id']}] lecture impossible : {str(e)[:200]}", flush=True)


def run_cut(job):
    a, b, q = job["start"], job["end"], job["qual"]
    d = tempfile.mkdtemp(dir=BASE, prefix="cut_")
    job["dir"] = d
    job["phase"], job["step"], job["pct"] = "downloading", "Kopi récupère la séquence en haute qualité…", 5

    def hook(st):
        try:
            if st.get("status") == "downloading":
                tot = st.get("total_bytes") or st.get("total_bytes_estimate") or 0
                if tot:
                    job["pct"] = max(job["pct"], min(90, int(st.get("downloaded_bytes", 0) * 90 / tot)))
                job["mb"] = round((st.get("downloaded_bytes") or 0) / 1e6, 1)
        except Exception:
            pass

    # 1) méthode rapide : on ne télécharge que les morceaux de la séquence, en 4 connexions (MP4 de YouTube)
    try:
        import fastcut
        t0 = time.time()
        fs = {"max": "bv*[ext=mp4]+ba[ext=m4a]/bv*+ba", "1080": "bv*[ext=mp4][height<=1080]+ba[ext=m4a]",
              "h264": "bv*[vcodec^=avc1][height<=1080]+ba[ext=m4a]",
              "720": "bv*[ext=mp4][height<=720]+ba[ext=m4a]"}[q]
        o = ydl_opts("youtube", skip_download=True, format=fs)
        o.pop("ignore_no_formats_error", None)
        with yt_dlp.YoutubeDL(o) as y:
            info = y.extract_info(job["url"], download=False)
        rf = info.get("requested_formats") or []
        vf = next((f for f in rf if f.get("vcodec") not in (None, "none")), None)
        af = next((f for f in rf if f.get("acodec") not in (None, "none") and f.get("vcodec") in (None, "none")), None)
        if not (vf and af and vf.get("ext") == "mp4" and af.get("ext") == "m4a"
                and str(vf.get("protocol", "https")).startswith("http")):
            raise RuntimeError(f"formats non MP4 ({vf and vf.get('ext')}/{af and af.get('ext')})")
        job["step"] = f"Kopi télécharge la séquence en {vf.get('height') or ''}p…"
        px = WARP["proxy"].replace("socks5://", "socks5h://") if WARP.get("proxy") else None

        def prog(x, n):
            job["pct"] = max(job.get("pct", 0), min(95, 5 + int(x * 90 / max(n, 1))))
            job["mb"] = round(x / 1e6, 1)
        out = os.path.join(d, "extrait.mp4")
        fastcut.fast_cut(vf, af, a, b, out, proxy=px, progress=prog)
        job["file"] = out
        print(f"[extrait {job['id']}] méthode rapide : {round(time.time() - t0)} s", flush=True)
    except Exception as e:
        print(f"[extrait {job['id']}] méthode rapide impossible ({str(e)[:160]}) → méthode classique", flush=True)
        for f in glob.glob(os.path.join(d, "*")):
            os.remove(f)
    from yt_dlp.utils import download_range_func
    routes = ([WARP["http"]] if WARP.get("http") and WARP.get("proxy") else []) + [""]
    if job.get("file"):
        routes = []
    last = None
    for proxy in routes:
        for f in glob.glob(os.path.join(d, "*")):
            os.remove(f)
        o = ydl_opts("youtube", format=CUT_QUAL[q][0], outtmpl=os.path.join(d, "extrait.%(ext)s"),
                     merge_output_format="mp4", download_ranges=download_range_func(None, [(a, b)]),
                     progress_hooks=[hook], socket_timeout=40, retries=5, fragment_retries=5,
                     concurrent_fragment_downloads=1)
        o["proxy"] = proxy
        try:
            with yt_dlp.YoutubeDL(o) as y:
                y.extract_info(job["url"], download=True)
            outs = [p for p in glob.glob(os.path.join(d, "extrait.*")) if not p.endswith((".part", ".ytdl"))
                    and os.path.getsize(p) > 20000]
            if outs:
                job["file"] = max(outs, key=os.path.getsize)
                break
            last = RuntimeError("YouTube n'a rien envoyé pour cette séquence.")
        except Exception as e:
            last = e
            print(f"[extrait {job['id']}] essai {'tunnel' if proxy else 'direct'} : {str(e)[:200]}", flush=True)
    if not job.get("file"):
        job["phase"], job["error"] = "error", ("Impossible de récupérer la séquence : " + str(last)[:180])
        return
    try:  # infos réelles du fichier (définition, durée)
        pr = subprocess.run(["ffprobe", "-v", "error", "-select_streams", "v:0", "-show_entries",
                             "stream=width,height,codec_name:format=duration", "-of", "json", job["file"]],
                            capture_output=True, text=True, timeout=60)
        js = json.loads(pr.stdout or "{}")
        stv = (js.get("streams") or [{}])[0]
        job["res"] = f"{stv.get('width')}×{stv.get('height')}" if stv.get("height") else ""
        job["codec"] = stv.get("codec_name") or ""
        job["real_dur"] = round(float((js.get("format") or {}).get("duration") or 0), 1)
    except Exception:
        pass
    job["size_mb"] = round(os.path.getsize(job["file"]) / 1e6, 1)
    job["phase"], job["pct"], job["step"], job["finished"] = "done", 100, "", time.time()
    print(f"[extrait {job['id']}] prêt : {job.get('res')} {job.get('codec')} {job['size_mb']} Mo", flush=True)


def _fmt_t(t):
    t = int(round(t))
    return (f"{t // 3600}h{t % 3600 // 60:02d}m{t % 60:02d}s" if t >= 3600 else f"{t // 60}m{t % 60:02d}s")


@app.post("/api/cut")
def cut_probe():
    if not authed():
        return jsonify(error="Non connecté"), 401
    d = request.get_json(force=True, silent=True) or {}
    url = (d.get("url") or "").strip()
    m = re.search(r"(?:v=|shorts/|live/|embed/|youtu\.be/)([A-Za-z0-9_-]{11})", url)
    if not m:
        return jsonify(error="Colle le lien d'une vidéo YouTube (youtube.com/watch?v=… ou youtu.be/…)."), 400
    jid = uuid.uuid4().hex[:12]
    job = {"id": jid, "platform": "cut", "url": f"https://www.youtube.com/watch?v={m.group(1)}", "vid": m.group(1),
           "phase": "analyzing", "error": "", "created": time.time(), "items": []}
    with LOCK:
        JOBS[jid] = job
    threading.Thread(target=run_cut_probe, args=(job,), daemon=True).start()
    return jsonify(job_id=jid, vid=m.group(1))


def d_dur(req):
    try:
        return int(float((req.get_json(force=True, silent=True) or {}).get("duration") or 0))
    except (TypeError, ValueError):
        return 0


@app.post("/api/cut/<jid>/go")
def cut_go(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "cut":
        return jsonify(error="Vidéo introuvable : recolle le lien."), 404
    if j["phase"] == "downloading":
        return jsonify(error="Patiente, Kopi est déjà en train de préparer une séquence de cette vidéo."), 409
    if not j.get("duration") and d_dur(request):   # vidéo pas encore lue par Kopi : durée donnée par le lecteur
        j["duration"] = d_dur(request)
    d = request.get_json(force=True, silent=True) or {}
    a, b = parse_ts(d.get("start")), parse_ts(d.get("end"))
    if a is None or b is None:
        return jsonify(error="Écris le début et la fin, par exemple 5:00 et 10:00."), 400
    dur = j.get("duration") or 0
    if dur and b > dur + 1:
        return jsonify(error=f"La vidéo ne dure que {_fmt_t(dur)} : la fin doit être avant."), 400
    if b - a < 1:
        return jsonify(error="La fin doit être après le début."), 400
    q = d.get("qual") if d.get("qual") in CUT_QUAL else "max"
    lim = 15 * 60 if q == "max" and (j.get("max_h") or 0) > 1080 else 45 * 60
    if b - a > lim:
        return jsonify(error=f"Séquence trop longue pour le serveur gratuit : {lim // 60} min maximum "
                             f"{'en 4K/1440p (choisis 1080p pour plus long)' if lim == 900 else ''}."), 400
    if j.get("dir"):
        shutil.rmtree(j["dir"], ignore_errors=True)
    j.update(start=a, end=b, qual=q, file="", error="", pct=0, res="", size_mb=0, downloaded=False)
    threading.Thread(target=run_cut, args=(j,), daemon=True).start()
    return jsonify(ok=True, start=a, end=b)


@app.get("/api/cut/<jid>")
def cut_status(jid):
    if not authed():
        return jsonify(error="Non connecté"), 401
    j = JOBS.get(jid)
    if not j or j.get("platform") != "cut":
        return jsonify(error="Vidéo introuvable : recolle le lien."), 404
    return jsonify({k: j.get(k) for k in ("phase", "error", "title", "duration", "channel", "vid", "max_h", "heights",
                                         "start", "end", "qual", "pct", "step", "res", "codec", "size_mb",
                                         "real_dur", "mb")})


@app.get("/api/cut/<jid>/file")
def cut_file(jid):
    if not authed():
        return "Non connecté", 401
    j = JOBS.get(jid)
    if not j or not j.get("file") or not os.path.exists(j["file"]):
        return "Fichier introuvable : relance l'extrait.", 404
    safe = re.sub(r'[\\/:*?"<>|]+', " ", j.get("title") or "extrait").strip()[:70] or "extrait"
    name = f"{safe} ({_fmt_t(j['start'])}-{_fmt_t(j['end'])}){os.path.splitext(j['file'])[1]}"
    return send_file(j["file"], as_attachment=request.args.get("play") != "1", download_name=name,
                     conditional=True)


def _keepalive():
    """Le plan gratuit de Render endort le serveur après ~15 min sans visite, même si un ebook est en cours.
    Tant qu'un ebook ou un kit tourne, le serveur se rend visite toutes les 4 minutes."""
    url = (os.environ.get("RENDER_EXTERNAL_URL") or "https://kopi-x5eh.onrender.com").rstrip("/") + "/ping"
    while True:
        time.sleep(240)
        busy = any(j.get("platform") in ("ebook", "kit", "cover", "cut", "social", "media", "research", "audio", "clean", "thumb", "dub", "montage", "clip", "scripts", "youtube", "tiktok", "facebook", "audit") and j.get("phase") in ("queued", "transcribing", "listing", "analyzing", "rendering", "downloading", "working")
                   for j in list(JOBS.values())) or any(j.get("export_state") == "working" for j in list(JOBS.values()))
        # un résultat terminé mais pas encore téléchargé : on reste éveillé jusqu'à 6 h pour ne pas le perdre
        waiting = any(j.get("phase") == "done" and not j.get("downloaded") and j.get("finished")
                      and time.time() - j["finished"] < 6 * 3600 for j in list(JOBS.values()))
        if busy or waiting:
            try:
                requests.get(url, timeout=20)
            except Exception:
                pass


threading.Thread(target=_keepalive, daemon=True).start()
MODULE_READY.set()


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)

"""Snapchat : stories, moments forts et Spotlight publics, en fichier d'origine (sans filigrane).

Snapchat met dans chaque page publique un bloc JSON (__NEXT_DATA__) qui contient l'adresse directe
des vidéos et photos telles qu'elles ont été publiées : on les récupère sans passer par l'appli,
donc sans le logo ni le nom d'utilisateur incrustés.
"""
import html as htmlmod
import json
import re

import requests

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/131.0.0.0 Safari/537.36")
HEADERS = {"User-Agent": UA, "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8",
           "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"}


def is_snap(url):
    return bool(re.search(r"(^|\.)snapchat\.com/|snap\.com/", url or "", re.I))


def _val(x):
    return x.get("value") if isinstance(x, dict) else x


def _walk(o, path=()):
    if isinstance(o, dict):
        yield o, path
        for k, v in o.items():
            yield from _walk(v, path + (str(k),))
    elif isinstance(o, list):
        for i, v in enumerate(o):
            yield from _walk(v, path + (str(i),))


def _group(path):
    p = "/".join(path).lower()
    if "spotlight" in p:
        return "Spotlight"
    if "highlight" in p:
        return "Moments forts"
    if "story" in p:
        return "Story"
    return "Médias"


def snap_extract(url):
    """→ (titre, [médias]) ; chaque média = {kind, url, thumb, id, group, ts, duration}."""
    s = requests.Session()
    r = s.get(url.strip(), headers=HEADERS, timeout=25, allow_redirects=True)
    final = r.url
    if r.status_code == 404:
        raise RuntimeError("Ce lien Snapchat n'existe plus (story expirée ou supprimée).")
    if r.status_code >= 400:
        raise RuntimeError(f"Snapchat refuse l'accès à cette page (erreur {r.status_code}). Réessaie dans un instant.")
    page = r.text
    m = re.search(r'<script id="__NEXT_DATA__" type="application/json">(.+?)</script>', page, re.S)
    data = {}
    if m:
        try:
            data = json.loads(m.group(1))
        except ValueError:
            data = {}
    props = (data.get("props") or {}).get("pageProps") or {}
    want = ""
    mm = re.search(r"/spotlight/([\w-]{20,})", final) or re.search(r"/spotlight/([\w-]{20,})", url)
    if mm:
        want = mm.group(1)
    q = data.get("query") or {}
    pp = q.get("profileParams") or []
    snap_want = pp[1] if isinstance(pp, list) and len(pp) > 1 else ""

    items, seen = [], set()

    def add(kind, murl, thumb, sid, group, ts=None, dur=None, title=""):
        murl = htmlmod.unescape(murl or "")
        if not murl.startswith("http") or murl in seen:
            return
        seen.add(murl)
        items.append({"kind": kind, "url": murl, "thumb": htmlmod.unescape(thumb or ""), "id": sid or "",
                      "group": group, "ts": ts, "duration": dur, "title": title})

    for d, path in _walk(props):
        su = d.get("snapUrls")
        if isinstance(su, dict) and su.get("mediaUrl"):
            kind = "image" if d.get("snapMediaType") == 0 else "video"
            add(kind, su.get("mediaUrl"), _val(su.get("mediaPreviewUrl")), _val(d.get("snapId")), _group(path),
                ts=_val(d.get("timestampInSec")))
        vm = d.get("videoMetadata")
        if not (isinstance(vm, dict) and vm.get("contentUrl")) and isinstance(d.get("metadata"), dict):
            vm = d["metadata"].get("videoMetadata")   # Spotlight : {story: {storyId}, metadata: {videoMetadata}}
        if isinstance(vm, dict) and vm.get("contentUrl"):
            sid = ""
            st = d.get("story") if isinstance(d.get("story"), dict) else None
            if st:
                sid = _val(st.get("storyId")) or ""
            add("video", vm.get("contentUrl"), vm.get("thumbnailUrl"), sid, _group(path) if not want else "Spotlight",
                dur=(vm.get("durationMs") or 0) / 1000 or None, title=vm.get("name") or "")
    # le Spotlight demandé est dans une liste de suggestions : on ne garde que lui
    if want:
        exact = [i for i in items if want in (i["id"] or "") or want in i["url"]]
        if not exact:
            pre = re.search(r'<link[^>]+rel="preload"[^>]+href="([^"]+)"[^>]+as="video"', page) or \
                re.search(r'<link[^>]+href="([^"]+)"[^>]+as="video"', page)
            if pre:
                items.insert(0, {"kind": "video", "url": htmlmod.unescape(pre.group(1)), "thumb": "", "id": want,
                                 "group": "Spotlight", "ts": None, "duration": None, "title": ""})
                exact = items[:1]
        items = exact or items[:1]
    elif snap_want:
        exact = [i for i in items if i["id"] == snap_want]
        if exact:
            items = exact + [i for i in items if i["id"] != snap_want]
    if not items:  # dernière chance : balises de partage de la page
        for pat, kind in ((r'<meta[^>]+property="og:video(?::secure_url)?"[^>]+content="([^"]+)"', "video"),
                          (r'"contentUrl"\s*:\s*"([^"]+)"', "video")):
            for u in re.findall(pat, page):
                add(kind, u.replace("\\u002F", "/").replace("\\/", "/"), "", "", "Médias")
    title = ""
    for key in ("userProfile", "publicProfileInfo"):
        info = props.get(key) or {}
        if isinstance(info, dict):
            info = info.get("publicProfileInfo") or info.get("userInfo") or info
            title = info.get("title") or info.get("displayName") or info.get("username") or ""
            if title:
                break
    if not title:
        tm = re.search(r"<title>([^<]+)</title>", page)
        title = htmlmod.unescape(tm.group(1)).split("|")[0].strip() if tm else "Snapchat"
    if not items:
        if re.search(r"/add/|/@", final) and "story" not in "/".join(props.keys()).lower():
            raise RuntimeError("Ce compte n'a aucune story publique en ce moment (les stories disparaissent "
                               "au bout de 24 h, et les stories privées ne sont pas accessibles).")
        raise RuntimeError("Kopi ne trouve aucune vidéo sur ce lien Snapchat. Vérifie que la story ou le "
                           "Spotlight est public.")
    return title, items


# ------------------------------------------------------------------ Instagram : toutes les vidéos d'un compte
IG_APP_ID = "936619743392459"


def ig_username(url):
    """@nom, nom ou lien de profil → nom d'utilisateur (None si le lien n'est pas un profil)."""
    u = (url or "").strip()
    if not u.startswith("http"):
        return u.lstrip("@").strip().strip("/") or None
    m = re.match(r"https?://(?:www\.|m\.)?instagram\.com/([A-Za-z0-9._]{1,40})/?(?:reels/?|tagged/?)?(?:[?#].*)?$", u)
    if m and m.group(1).lower() not in ("p", "reel", "reels", "tv", "stories", "explore", "accounts"):
        return m.group(1)
    return None


def _ig_session(cookiefile):
    import http.cookiejar
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "X-IG-App-ID": IG_APP_ID, "X-Requested-With": "XMLHttpRequest",
                      "Accept": "*/*", "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8"})
    if cookiefile:
        cj = http.cookiejar.MozillaCookieJar(cookiefile)
        try:
            cj.load(ignore_discard=True, ignore_expires=True)
            s.cookies = cj
            tok = next((c.value for c in cj if c.name == "csrftoken"), "")
            if tok:
                s.headers["X-CSRFToken"] = tok
        except Exception:
            pass
    return s


def _ig_get(s, method, url, log=print, **kw):
    for attempt in range(4):
        r = s.request(method, url, timeout=30, **kw)
        if r.status_code == 429 or (r.status_code == 401 and "wait a few minutes" in r.text.lower()):
            log(f"Instagram demande de ralentir : pause {30 * (attempt + 1)} s")
            import time as _t
            _t.sleep(30 * (attempt + 1))
            continue
        return r
    return r


def _ig_media(m):
    """Une publication Instagram → vidéo à transcrire (ou None si ce n'est pas une vidéo)."""
    if not isinstance(m, dict):
        return None
    if m.get("media_type") != 2 and not m.get("video_versions") and not m.get("is_video"):
        return None
    code = m.get("code") or m.get("shortcode")
    if not code:
        return None
    cap = m.get("caption") or {}
    text = cap.get("text") if isinstance(cap, dict) else ""
    if not text:  # format « graphql » de la page profil
        edges = ((m.get("edge_media_to_caption") or {}).get("edges") or [])
        text = edges[0]["node"].get("text", "") if edges else ""
    return {"url": f"https://www.instagram.com/reel/{code}/", "title": (text or "").strip()[:300],
            "views": m.get("play_count") or m.get("view_count") or m.get("video_view_count") or 0,
            "duration": m.get("video_duration")}


def ig_profile_videos(user, limit=0, sort="recent", cookiefile=None, log=print):
    """→ (nom du compte, [vidéos]) ; les reels du compte, des plus récents aux plus anciens."""
    import time as _t
    s = _ig_session(cookiefile)
    s.headers["Referer"] = f"https://www.instagram.com/{user}/"
    r = _ig_get(s, "GET", "https://www.instagram.com/api/v1/users/web_profile_info/", log,
                params={"username": user})
    if r.status_code == 404:
        raise RuntimeError(f"Le compte Instagram « {user} » n'existe pas.")
    try:
        u = r.json()["data"]["user"]
    except Exception:
        raise RuntimeError("Instagram demande d'être connecté pour lire ce compte. Connecte Instagram dans "
                           "l'onglet Stories (une seule fois), puis relance.")
    if not u:
        raise RuntimeError(f"Le compte Instagram « {user} » n'existe pas.")
    name = u.get("full_name") or user
    if u.get("is_private") and not u.get("followed_by_viewer"):
        raise RuntimeError("Ce compte Instagram est privé : ses vidéos ne sont pas accessibles.")
    uid = u.get("id")
    want = limit if (limit and sort == "recent") else 1000
    vids, seen = [], set()

    def add(m):
        v = _ig_media(m)
        if v and v["url"] not in seen:
            seen.add(v["url"])
            vids.append(v)

    if cookiefile:
        # 1) l'onglet Reels du compte
        max_id, pages = "", 0
        while len(vids) < want and pages < 120:
            data = {"target_user_id": uid, "page_size": "12", "include_feed_video": "true"}
            if max_id:
                data["max_id"] = max_id
            r = _ig_get(s, "POST", "https://www.instagram.com/api/v1/clips/user/", log, data=data)
            if r.status_code != 200:
                break
            j = r.json()
            for it in j.get("items") or []:
                add(it.get("media") or it)
            pi = j.get("paging_info") or {}
            max_id, pages = pi.get("max_id"), pages + 1
            if not pi.get("more_available") or not max_id:
                break
            if pages % 5 == 0:
                log(f"Instagram : {len(vids)} vidéos trouvées…")
            _t.sleep(1.2)
        # 2) secours : toutes les publications (on garde les vidéos)
        if not vids:
            max_id, pages = "", 0
            while len(vids) < want and pages < 120:
                params = {"count": 12}
                if max_id:
                    params["max_id"] = max_id
                r = _ig_get(s, "GET", f"https://www.instagram.com/api/v1/feed/user/{uid}/", log, params=params)
                if r.status_code != 200:
                    break
                j = r.json()
                for m in j.get("items") or []:
                    add(m)
                    for c in m.get("carousel_media") or []:
                        add(dict(c, code=m.get("code")) if c.get("media_type") == 2 and len(
                            m.get("carousel_media") or []) == 1 else None)
                max_id, pages = j.get("next_max_id"), pages + 1
                if not j.get("more_available") or not max_id:
                    break
                _t.sleep(1.2)
    if not vids:  # sans connexion : les 12 dernières publications de la page profil
        for e in ((u.get("edge_owner_to_timeline_media") or {}).get("edges") or []):
            add(e.get("node") or {})
        for e in ((u.get("edge_felix_video_timeline") or {}).get("edges") or []):
            add(e.get("node") or {})
        if vids and not cookiefile:
            log("Instagram : sans connexion, seules les dernières vidéos sont visibles")
    if not vids:
        if not cookiefile:
            raise RuntimeError("Instagram ne montre pas les vidéos de ce compte sans connexion. Connecte Instagram "
                               "dans l'onglet Stories (une seule fois), puis relance.")
        raise RuntimeError("Aucune vidéo trouvée sur ce compte Instagram.")
    if sort == "popular":
        vids.sort(key=lambda v: v["views"] or 0, reverse=True)
    if limit:
        vids = vids[:limit]
    return name, vids

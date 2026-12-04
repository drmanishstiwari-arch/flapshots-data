# Builds (and sends) FlapShots reminder pushes. Used by .github/workflows/nudges.yml.
#   KIND=morning  9:15 am IST  all subscribers: "Paper of the day" (skipped if the "new cards" alert went out in the last 20 h)
#   KIND=midday   1:25 pm IST  readers active in the past 7 days with no swipes today: a different paper
#   KIND=evening  8:00 pm IST  same group, still no swipes: a third paper (expires at midnight)
#   KIND=weekly   Sun 11 am    readers away 8-60 days: three papers from the rotation
# Every push features a different card. Fresh cards (added in the last 24 h) go first; otherwise a fixed
# rotation that alternates topics walks through the whole library, so a paper returns only after ~4 months.
# The app tags each reader: d = IST day of the last visit, s = IST day of the last card read, nudge = on/off.
import json, os, time, hashlib, datetime as dt, urllib.request

APP = "4eea1fc3-55da-475f-a85a-13d71f85a8ef"
SITE = "https://flapshots.drmanishtiwari.com/"
kind = os.environ.get("KIND", "evening")
dry = os.environ.get("DRY", "no") == "yes"
IST = dt.timezone(dt.timedelta(hours=5, minutes=30))
now = dt.datetime.now(IST)
today = int((time.time() + 19800) // 86400)          # IST day number, same as the app's tags d and s
cards = json.load(open("cards.json"))["cards"]


def age_days(c):
    try:
        t = dt.datetime.fromisoformat(c["addedAt"].replace("Z", "+00:00"))
        return (dt.datetime.now(dt.timezone.utc) - t).total_seconds() / 86400
    except Exception:
        return 999


def rotation():
    """Stable order: shuffle within each topic, then deal one card per topic in turn."""
    by = {}
    for c in sorted(cards, key=lambda c: hashlib.md5(c["id"].encode()).hexdigest()):
        by.setdefault(c.get("cat", ""), []).append(c)
    cats = sorted(by, key=lambda k: hashlib.md5(k.encode()).hexdigest())
    out, i = [], 0
    while any(by.values()):
        for k in cats:
            if by[k]:
                out.append(by[k].pop(0))
    return out


fresh = sorted([c for c in cards if age_days(c) < 1], key=age_days)
leftover = fresh[2:]                                   # the "new cards" alert already showed the first two
order = rotation()
SLOT = {"morning": 0, "midday": 1, "evening": 2}


def pick(slot):
    if slot < len(leftover):
        return leftover[slot], True
    return order[(today * 3 + slot) % len(order)], False


def tag(key, rel, val=None):
    f = {"field": "tag", "key": key, "relation": rel}
    if val is not None:
        f["value"] = str(val)
    return f


def short(t, n=110):
    return t if len(t) <= n else t[: n - 1].rsplit(" ", 1)[0] + "…"


body = {"app_id": APP, "chrome_web_icon": SITE + "icon-192.png", "web_push_topic": "flapshots-" + kind}
base = [tag("nudge", "!=", "off")]
end_of_day = max(3600, int((now.replace(hour=23, minute=59) - now).total_seconds()))

if kind == "morning":
    if any(age_days(c) < 20 / 24 for c in cards):
        print("New cards were announced in the last 20 hours; no morning paper today")
        raise SystemExit
    c, _ = pick(0)
    groups = [[]]                                       # everyone subscribed
    body.update({"headings": {"en": "📄 Paper of the day · " + c.get("cat", "FlapShots")},
                 "contents": {"en": c["head"] + " — " + short(c.get("rib", ""))},
                 "url": SITE + "?c=db-" + c["id"] + "&src=paper", "ttl": end_of_day})
elif kind in ("midday", "evening"):
    c, is_new = pick(SLOT[kind])
    active = [tag("d", ">", today - 8)]
    # no card read today: s is older than today, or (app not yet updated) not opened today
    groups = [base + active + [tag("s", "<", today)],
              base + active + [tag("s", "not_exists"), tag("d", "<", today)]]
    if kind == "evening":
        wd = now.weekday()                              # Tue/Fri: the 7:30 pm weekly reminder already reached some readers
        if wd == 1:
            groups = [g + [tag("member", "=", "yes")] for g in groups]
        elif wd == 4:
            groups = [g + [tag("installed", "=", "yes")] for g in groups] + [g + [tag("ios", "=", "yes")] for g in groups]
    heads = {"midday": ["Lunch-break read · 2 minutes", "One paper before the afternoon list?", "Quick read between cases"],
             "evening": ["Your 2-minute FlapShots read", "No swipes yet today", "Today's goal is still open"]}[kind]
    lead = "New today: " if is_new else ""
    body.update({"headings": {"en": heads[today % len(heads)]},
                 "contents": {"en": lead + c["head"] + " (" + c.get("ev", c.get("cat", "")) + ")"},
                 "url": SITE + "?c=db-" + c["id"] + "&src=" + kind, "ttl": end_of_day if kind == "evening" else 5 * 3600})
else:  # weekly
    week = [order[(today * 3 + i) % len(order)] for i in range(3)]
    grp = base + [{"field": "last_session", "relation": "<", "hours_ago": "1440"}]
    groups = [grp + [tag("d", "<", today - 7), tag("d", ">", today - 61)], grp + [tag("d", "not_exists")]]
    body.update({"headings": {"en": "This week on FlapShots"},
                 "contents": {"en": " · ".join(c["head"] for c in week)},
                 "url": SITE + "?c=db-" + week[0]["id"] + "&src=weekly", "ttl": 3 * 86400})

if groups == [[]]:
    body["included_segments"] = ["Total Subscriptions"]
else:
    filters = []
    for i, g in enumerate(groups):
        if i:
            filters.append({"operator": "OR"})
        filters += g
    body["filters"] = filters

print(json.dumps(body, indent=1, ensure_ascii=False))
key = os.environ.get("ONESIGNAL_API_KEY", "")
if dry:
    print("Dry run: not sent")
elif not key:
    print("No ONESIGNAL_API_KEY secret; skipping")
else:
    req = urllib.request.Request("https://api.onesignal.com/notifications?c=push", data=json.dumps(body).encode(),
                                 headers={"Authorization": "Key " + key, "Content-Type": "application/json"})
    print(urllib.request.urlopen(req, timeout=30).read().decode())

import os
import re
import json
import time
import random
import requests
import openpyxl
import datetime
import xml.etree.ElementTree as ET
import hashlib
import bencodepy

SHEET_EXPORT_URL = "https://docs.google.com/spreadsheets/d/1HQRMJgu_zArp-sLnvFMDzOyjdsht87eFLECxMK858lA/export?format=xlsx"
LOCAL_EXCEL_FILE = "one_pace.xlsx"
TRACKER_FILE = "tracker.json"

try:
    with open('config.json', 'r', encoding='utf-8') as f:
        CONFIG = json.load(f)
except (FileNotFoundError, json.JSONDecodeError) as e:
    print(f"CRITICAL ERROR: Failed to load config.json. {e}")
    exit(1)
PREFIX_MAP = CONFIG["ARC_MAP"]
ALIASES = CONFIG.get("ALIASES", {})

# Tracker leads: Cloudflare challenges GitHub's runners on onepace.net.
RELEASE_FEEDS = CONFIG.get("RELEASE_FEEDS", [
    "https://nyaa.si/?page=rss&q=%5BOne+Pace%5D&c=0_0&f=0",
])
RELEASE_WINDOW_DAYS = CONFIG.get("RELEASE_WINDOW_DAYS", 7)

# "20:28" -> 1228. Minutes run past 60 here, so "60:10" is 3610.
LENGTH_RE = re.compile(r"^(?:(\d+):)?(\d{1,3}):(\d{2})$")


def duration_seconds(length):
    """The seconds behind a length, so readers never parse the string back."""
    found = LENGTH_RE.match((length or "").strip())
    if not found:
        return None
    hours, minutes, secs = found.groups()
    return int(hours or 0) * 3600 + int(minutes) * 60 + int(secs)


resolved_batches_cache = {}
nyaa_html_cache = {}
FEED_ENTRIES = None
FEED_BATCHES = None
FEED_STATUS = None
FEED_FETCH_TRIED = False

def download_excel_file(url, filename, max_retries=3):
    print(f"Downloading latest spreadsheet to {filename}...")
    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(url, stream=True, timeout=60)
            response.raise_for_status()
            with open(filename, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk: f.write(chunk)
            print("Download complete!\n")
            return True
        except Exception as e:
            print(f"  [!] Attempt {attempt}/{max_retries} failed: {e}")
            if attempt < max_retries:
                print("  [*] Retrying in 3 seconds...")
                time.sleep(3)
            else:
                print("  [-] All attempts to download the spreadsheet failed.")
                return False

def resolve_nyaa_url(query, max_retries=2):
    rss_url = f"https://nyaa.si/?page=rss&q={query}&c=0_0&f=0"
    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(rss_url, headers={'User-Agent': 'Mozilla/5.0'}, timeout=15)
            response.raise_for_status()
            match = re.search(r'<guid isPermaLink="true">(https://nyaa\.si/view/\d+)</guid>', response.text)
            if match:
                return match.group(1)
            break 
        except requests.exceptions.RequestException:
            if attempt < max_retries: time.sleep(random.uniform(1, 3))

    html_url = f"https://nyaa.si/?q={query}&f=0&c=0_0"
    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(html_url, headers={'User-Agent': 'Mozilla/5.0'}, timeout=15)
            response.raise_for_status()
            match = re.search(r'href="(/view/\d+)"', response.text)
            if match:
                return f"https://nyaa.si{match.group(1)}"
            return None
        except requests.exceptions.RequestException:
            if attempt < max_retries: time.sleep(random.uniform(1, 3))
    return None

def nyaa_batch_search(clean_name, max_retries=3):
    """Batch urls from nyaa's open search, best score first."""
    query = f"One Pace {clean_name}".replace("'", "").replace(' ', '+')
    html_url = f"https://nyaa.si/?f=0&c=0_0&q={query}"

    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(html_url, headers={'User-Agent': 'Mozilla/5.0'}, timeout=15)
            response.raise_for_status()
            matches = re.findall(r'<a href="(/view/\d+)" title="([^"]+)">', response.text)

            scored = []
            for link, title in matches:
                if "One Pace" not in title or clean_name not in title or link.endswith("#comments"):
                    continue

                score = 0
                if "1080" in title: score += 30
                elif "720" in title: score += 20
                elif "480" in title: score += 10

                is_batch = False
                if "Batch" in title or "batch" in title.lower():
                    is_batch = True
                elif re.search(rf'{clean_name}\s+\d{{1,3}}\s*[-~]\s*\d{{1,3}}', title, re.IGNORECASE):
                    is_batch = True
                elif not re.search(rf'{clean_name}\s+\d{{1,3}}\b', title, re.IGNORECASE):
                    is_batch = True

                if is_batch: score += 100

                if score >= 100:
                    scored.append((score, f"https://nyaa.si{link}"))

            scored.sort(key=lambda s: s[0], reverse=True)
            return [url for _score, url in scored]
        except requests.exceptions.RequestException:
            if attempt < max_retries: time.sleep(random.uniform(2, 4))
    return []


def batch_candidates(arc_name):
    """Every batch that could hold an arc's files, best first. The feed leads: it
    is already fetched, uploader-scoped, and lists an extended cut as its own
    torrent, which the open search scores the same as the standard one.

    A superseded torrent sinks to the back rather than dropping out, so a CRC
    only the old one still holds keeps resolving."""
    search_name = ALIASES.get(arc_name, arc_name)
    clean_name = search_name.replace("The Adventures of ", "").replace("The Trials of ", "").strip()

    stale = feed_status()["urls"]
    from_feed = sorted((b for b in load_release_batches() if b[0] == clean_name.lower()),
                       key=lambda b: (b[2] in stale, -b[4].toordinal()))

    out = []
    for url in [b[2] for b in from_feed] + nyaa_batch_search(clean_name):
        if url not in out:
            out.append(url)
    return out


def resolve_single_episode(arc_name, ep_num, max_retries=2):
    search_name = ALIASES.get(arc_name, arc_name)
    clean_name = search_name.replace("The Adventures of ", "").replace("The Trials of ", "").strip()
    
    ep_padded = str(ep_num).zfill(2)
    query = f"One Pace {clean_name} {ep_padded}".replace("'", "").replace(' ', '+')
    html_url = f"https://nyaa.si/?f=0&c=0_0&q={query}"
    
    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(html_url, headers={'User-Agent': 'Mozilla/5.0'}, timeout=15)
            response.raise_for_status()
            matches = re.findall(r'<a href="(/view/\d+)" title="([^"]+)">', response.text)
            
            best_link, best_score = None, -1
            for link, title in matches:
                if "One Pace" not in title or clean_name not in title or link.endswith("#comments"):
                    continue
                if not re.search(rf'\b{ep_padded}\b|\b{ep_num}\b', title):
                    continue
                    
                score = 30 if "1080" in title else 20 if "720" in title else 10 if "480" in title else 0
                if score > best_score:
                    best_score = score
                    best_link = f"https://nyaa.si{link}"

            if best_link:
                print(f"  [✅] Found Single Episode URL: {best_link}")
                return best_link
            return None
        except requests.exceptions.RequestException:
            if attempt < max_retries: time.sleep(random.uniform(1, 3))
    return None

def get_torrent_data(nyaa_url, expected_ep_num, expected_crc=None, max_retries=3):
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
    
    match = re.search(r'(?:/view/|download/)(\d+)', nyaa_url)
    if not match:
        return None, None, None, None
    
    nyaa_id = match.group(1)
    download_url = f"https://nyaa.si/download/{nyaa_id}.torrent"

    torrent_bytes = None
    
    if download_url in nyaa_html_cache:
        torrent_bytes = nyaa_html_cache[download_url]
    else:
        for attempt in range(1, max_retries + 1):
            try:
                response = requests.get(download_url, headers=headers, timeout=15)
                response.raise_for_status()
                torrent_bytes = response.content
                nyaa_html_cache[download_url] = torrent_bytes
                break
            except requests.exceptions.RequestException as e:
                print(f"  [!] Torrent download timeout on attempt {attempt}/{max_retries}. Error: {e}")
                if attempt < max_retries:
                    time.sleep(random.uniform(3, 6))
                else:
                    return None, None, None, None

    if not torrent_bytes:
        return None, None, None, None

    try:
        torrent_data = bencodepy.decode(torrent_bytes)
        info = torrent_data[b'info']
        info_hash = hashlib.sha1(bencodepy.encode(info)).hexdigest().lower()
    except Exception as e:
        print(f"  [!] Failed to parse torrent file: {e}")
        return None, None, None, None

    torrent_filename = "Unknown Title"
    file_idx = None
    video_size = None
    whole, _, frac = str(expected_ep_num).partition(".")
    ep_padded = whole.zfill(2) + ("." + frac if frac else "")

    video_files = []

    if b'files' in info:
        for idx, f in enumerate(info[b'files']):
            fname = f[b'path'][-1].decode('utf-8', errors='ignore')
            if ".mkv" in fname.lower() or ".mp4" in fname.lower():
                video_files.append((idx, fname, f.get(b'length', 0)))
    else:
        fname = info[b'name'].decode('utf-8', errors='ignore')
        if ".mkv" in fname.lower() or ".mp4" in fname.lower():
            video_files.append((0, fname, info.get(b'length', 0)))

    if not video_files:
        return None, None, None, None

    matched = False

    if expected_crc and expected_crc not in ["Unknown", "00000000"]:
        for true_idx, vf, vsize in video_files:
            if expected_crc.upper() in vf.upper() or expected_crc.lower() in vf.lower():
                torrent_filename = vf
                file_idx = None if len(video_files) == 1 else true_idx
                video_size = vsize
                matched = True
                break

        if not matched:
            return None, None, None, None

    if not matched:
        if len(video_files) == 1:
            torrent_filename = video_files[0][1]
            file_idx = None
            video_size = video_files[0][2]
            matched = True
        else:
            for true_idx, vf, vsize in video_files:
                if re.search(rf'\b{re.escape(ep_padded)}\b|\b{re.escape(str(expected_ep_num))}\b', vf):
                    torrent_filename = vf
                    file_idx = true_idx
                    video_size = vsize
                    matched = True
                    break

    if not matched:
        # Sort by name to guess the episode, but keep each file's true index.
        sorted_by_name = sorted(video_files, key=lambda x: x[1])
        ep_index = int(float(expected_ep_num)) - 1
        
        if 0 <= ep_index < len(sorted_by_name):
            true_idx, vf, vsize = sorted_by_name[ep_index]
            torrent_filename = vf
            file_idx = true_idx
            video_size = vsize
        else:
            return None, None, None, None

    return info_hash, torrent_filename, file_idx, video_size

LAST_EPISODE_CACHE = {}

def episode_token(raw):
    """'01' -> '1', '01.5' -> '1.5'. The stream file keeps the half: LO_1.5.json."""
    n = float(raw)
    return str(int(n)) if n.is_integer() else str(n)

def get_expected_filename(ep_name, arc_name):
    prefix = PREFIX_MAP.get(arc_name, arc_name[:2].upper())
    ep_name_str = str(ep_name).strip()

    if arc_name not in LAST_EPISODE_CACHE:
        LAST_EPISODE_CACHE[arc_name] = 0

    if "Alternate" in ep_name_str or "(G8)" in ep_name_str:
        match = re.search(r'\b(\d{1,3})\b', ep_name_str)
        if match:
            ep_num = int(match.group(1)) + 1
        else:
            ep_num = LAST_EPISODE_CACHE[arc_name] + 1
            
        LAST_EPISODE_CACHE[arc_name] = ep_num
        return f"{prefix}_{episode_token(ep_num)}.json"

    match = re.search(r'(\d+(?:\.\d+)?)\s*$', ep_name_str)
    if not match:
        match = re.search(r'\b(\d{1,3}(?:\.\d+)?)\b', ep_name_str)

    if match:
        ep_num = episode_token(match.group(1))
    else:
        ep_num = episode_token(int(LAST_EPISODE_CACHE[arc_name]) + 1)

    LAST_EPISODE_CACHE[arc_name] = float(ep_num)

    return f"{prefix}_{ep_num}.json"

def get_alternate_base_filename(ep_name, arc_name):
    prefix = PREFIX_MAP.get(arc_name, arc_name[:2].upper())
    match = re.search(r'\b(\d{1,3})\b', str(ep_name))
    base = match.group(1) if match else LAST_EPISODE_CACHE.get(arc_name, 1)
    return f"{prefix}_{episode_token(base)}.json"

def save_tracker(tracker_data):
    with open(TRACKER_FILE, 'w', encoding='utf-8') as f:
        json.dump(tracker_data, f, indent=2, ensure_ascii=False)

def _local(tag):
    return tag.rsplit("}", 1)[-1]


_FEED_FILENAME = re.compile(r'^\[One Pace\]\s*(?:\[[^\]]*\]\s*)?(.*?)\s*(?:\[[^\]]*\]\s*)*\.mkv$', re.I)
_FEED_EPISODE = re.compile(r'^(.*?)\s+(\d{1,3})(?:\s*-\s*(\d{1,3}))?$')
_FEED_BATCH = re.compile(r'^\[One Pace\]\s*\[([\d\s,.\-]+)\]\s*(.+?)\s*(?:\[[^\]]*\]\s*)*$')
_FEED_EXTENDED = re.compile(r'\s*-?\s*extended(\s+cut)?\s*$', re.I)
_CRC_IN_NAME = re.compile(r'\[([0-9A-Fa-f]{8})\]\.(?:mkv|mp4)$', re.I)


def parse_release_feed(xml_text):
    """
    (episodes, batches, status) from an RSS feed, as
    [(arc, ep_start, ep_end, view_url, is_extended, released, info_hash)],
    [(arc, chapters, view_url, is_extended, released)] and
    {"hashes": superseded infoHashes, "urls": their view urls, "tagged": bool}.

    Handles both shapes: onepace.net titles an item "Wano 61", marks the cut in a
    <category> and puts the view url in <link>; nyaa titles it with the whole
    filename and puts the view url in <guid>. Element names are matched without
    their namespace because onepace.net puts core RSS elements in a default one.

    Superseded items are collected before anything is parsed, so a torrent we
    serve is still recognised when its title fits neither shape.
    """
    entries, batches = [], []
    status = {"hashes": set(), "urls": set(), "tagged": False}
    for item in (e for e in ET.fromstring(xml_text).iter() if _local(e.tag) == "item"):
        fields, categories = {}, []
        for child in item:
            name = _local(child.tag)
            if name == "category":
                categories.append(child.text or "")
            else:
                fields.setdefault(name, (child.text or "").strip())

        title = fields.get("title", "")
        view_url = next((v for v in (fields.get("link", ""), fields.get("guid", ""))
                         if "nyaa.si/view/" in v), "")
        info_hash = (fields.get("infoHash") or "").strip().lower()

        if any(c.strip().lower() == "outdated" for c in categories):
            status["tagged"] = True
            if info_hash:
                status["hashes"].add(info_hash)
            if view_url:
                status["urls"].add(view_url)

        if not title or not view_url:
            continue

        try:
            released = datetime.datetime.strptime(
                fields.get("pubDate", "")[5:16].strip(), "%d %b %Y").date()
        except ValueError:
            continue

        as_filename = _FEED_FILENAME.match(title)
        if as_filename:
            title = as_filename.group(1).strip()
        is_extended = ("extended" in title.lower()
                       or any("extended" in c.lower() for c in categories))
        stripped = _FEED_EXTENDED.sub('', title).strip()

        numbered = _FEED_EPISODE.match(stripped)
        if numbered:
            entries.append((numbered.group(1).strip().lower(), int(numbered.group(2)),
                            int(numbered.group(3) or numbered.group(2)),
                            view_url, is_extended, released, info_hash))
            continue

        as_batch = _FEED_BATCH.match(title)
        if as_batch:
            arc = _FEED_EXTENDED.sub('', as_batch.group(2).strip()).strip().lower()
            batches.append((arc, as_batch.group(1).strip(),
                            view_url, is_extended, released))
    return entries, batches, status


def load_release_feed(max_retries=2):
    """First feed that answers, fetched once per run whether it works or not."""
    global FEED_ENTRIES, FEED_BATCHES, FEED_STATUS, FEED_FETCH_TRIED
    if FEED_FETCH_TRIED:
        return FEED_ENTRIES or []
    FEED_FETCH_TRIED = True

    for url in RELEASE_FEEDS:
        for attempt in range(1, max_retries + 1):
            try:
                response = requests.get(url, headers={'User-Agent': 'Mozilla/5.0'}, timeout=15)
                response.raise_for_status()
                entries, found_batches, status = parse_release_feed(response.text)
                if entries:
                    FEED_ENTRIES, FEED_BATCHES, FEED_STATUS = entries, found_batches, status
                    extra = f", {len(found_batches)} batch(es)" if found_batches else ""
                    print(f"  [+] Release feed: {len(entries)} entries{extra} from {url.split('/')[2]}")
                    if not status["tagged"]:
                        print("  [!] This feed does not tag superseded releases"
                              " - re-release checks are OFF.")
                    return FEED_ENTRIES
                print(f"  [!] Release feed returned no usable entries: {url}")
                break
            except Exception as e:
                marks = ""
                resp = getattr(e, "response", None)
                if resp is not None:
                    marks = " cf-mitigated=%s cf-ray=%s" % (
                        resp.headers.get("cf-mitigated", "-"),
                        resp.headers.get("cf-ray", "-"))
                print(f"  [!] Release feed failed (attempt {attempt}/{max_retries}) "
                      f"{url.split('/')[2]}: {e}{marks}")
                if attempt < max_retries:
                    time.sleep(random.uniform(1, 3))

    print("  [!] No release feed reachable - fresh-release overrides are OFF.")
    FEED_ENTRIES, FEED_BATCHES = [], []
    FEED_STATUS = {"hashes": set(), "urls": set(), "tagged": False}
    return FEED_ENTRIES


def load_release_batches():
    """Arc batch folders, from the same fetch load_release_feed() does."""
    load_release_feed()
    return FEED_BATCHES or []


def feed_status():
    """Superseded releases, from the same fetch load_release_feed() does. Only
    onepace.net tags them, so the nyaa fallback leaves every set empty."""
    load_release_feed()
    return FEED_STATUS or {"hashes": set(), "urls": set(), "tagged": False}


def serves_outdated(path):
    """Whether a stream file still points at a torrent the feed has superseded."""
    stale = feed_status()["hashes"]
    if not stale:
        return False
    try:
        with open(path, encoding='utf-8') as f:
            served = {(s.get("infoHash") or "").lower()
                      for s in json.load(f).get("streams", [])}
    except (json.JSONDecodeError, OSError):
        return False
    return bool(served & stale)


def torrent_video_names(nyaa_url, max_retries=2):
    """Video filenames inside a torrent, sharing get_torrent_data's cache."""
    match = re.search(r'(?:/view/|download/)(\d+)', nyaa_url)
    if not match:
        return []
    download_url = f"https://nyaa.si/download/{match.group(1)}.torrent"
    torrent_bytes = nyaa_html_cache.get(download_url)
    if torrent_bytes is None:
        for attempt in range(1, max_retries + 1):
            try:
                response = requests.get(download_url,
                                        headers={'User-Agent': 'Mozilla/5.0'}, timeout=15)
                response.raise_for_status()
                torrent_bytes = response.content
                nyaa_html_cache[download_url] = torrent_bytes
                break
            except requests.exceptions.RequestException:
                if attempt < max_retries:
                    time.sleep(random.uniform(2, 4))
    if torrent_bytes is None:
        return []
    try:
        info = bencodepy.decode(torrent_bytes)[b'info']
    except Exception:
        return []
    if b'files' in info:
        names = [f[b'path'][-1].decode('utf-8', errors='ignore') for f in info[b'files']]
    else:
        names = [info[b'name'].decode('utf-8', errors='ignore')]
    return [n for n in names if n.lower().endswith(('.mkv', '.mp4'))]


def feed_arc_names(arc_name):
    """Tab name and its alias. One Pace renamed Arabasta to Alabasta, so the feed
    carries both and matching only the alias misses the new releases."""
    names = []
    for raw in (arc_name, ALIASES.get(arc_name, arc_name)):
        key = raw.replace("The Adventures of ", "").replace("The Trials of ", "").strip().lower()
        if key and key not in names:
            names.append(key)
    return names


def resolve_from_website(arc_name, ep_num_raw, max_retries=2):
    """Fresh releases for one episode. Same contract as the old page scraper."""
    entries = load_release_feed(max_retries)
    if not entries:
        return []

    clean_names = feed_arc_names(arc_name)
    try:
        wanted = int(ep_num_raw)
    except (TypeError, ValueError):
        return []

    today = datetime.datetime.now().date()
    stale = feed_status()["urls"]
    found_streams = []
    for arc, ep_start, ep_end, view_url, is_extended, released, _hash in entries:
        if view_url in stale:
            continue
        # Anchor both ends, or "enies lobby" matches "post-enies lobby".
        if not any(re.search(r'(?:^|[^a-z0-9-])' + re.escape(c) + r'$', arc)
                   for c in clean_names):
            continue
        if not (ep_start <= wanted <= ep_end):
            continue
        days_diff = (today - released).days
        if days_diff > RELEASE_WINDOW_DAYS or days_diff < 0:
            continue
        found_streams.append({"url": view_url, "is_extended": is_extended})
    return found_streams


def main():
    start_time = time.time()
    new_files_count = 0 
    updated_files_list = [] 
    
    output_dir = "stream"
    os.makedirs(output_dir, exist_ok=True)
    
    tracker_data = {}
    if os.path.exists(TRACKER_FILE):
        with open(TRACKER_FILE, 'r', encoding='utf-8') as f:
            tracker_data = json.load(f)
            for key, val in tracker_data.items():
                if isinstance(val, str):
                    tracker_data[key] = [val]
            
    success = download_excel_file(SHEET_EXPORT_URL, LOCAL_EXCEL_FILE)
    if not success: return

    print("Loading local spreadsheet...")
    workbook = openpyxl.load_workbook(LOCAL_EXCEL_FILE)
    
    files_to_process = {}
    episode_lengths = {} 
    
    for target_sheet in workbook.sheetnames:
        if target_sheet not in PREFIX_MAP:
            continue
            
        sheet = workbook[target_sheet]
        print(f"\n--- Scanning Arc: {target_sheet} ---")
        
        ep_col_idx, header_row = None, None
        length_col_indices = [] 
        
        for row in range(1, 10):
            for col in range(1, sheet.max_column + 1):
                cell_val = str(sheet.cell(row=row, column=col).value).strip()
                if "One Pace Episode" in cell_val: 
                    ep_col_idx = col
                    header_row = row
                elif "Length" in cell_val: 
                    length_col_indices.append(col)           
        if not ep_col_idx:
            print(f"  [!] Could not find the Episode Name column. Skipping.")
            continue

        for row in range(header_row + 1, sheet.max_row + 1):
            ep_name = sheet.cell(row=row, column=ep_col_idx).value
            if not ep_name: continue
            
            ep_name_str = str(ep_name).strip()
            is_alt_row = ("alternate" in ep_name_str.lower()) or ("(g8)" in ep_name_str.lower())
            if is_alt_row:
                filename = get_alternate_base_filename(ep_name_str, target_sheet)
            else:
                filename = get_expected_filename(ep_name, target_sheet)
            
            row_lengths = []
            for l_col in length_col_indices:
                val = sheet.cell(row=row, column=l_col).value
                if val:
                    if isinstance(val, datetime.time) or isinstance(val, datetime.datetime):
                        total = val.minute * 60 + val.second
                        if val.minute == 0:
                            total += val.hour * 3600
                        row_lengths.append(f"{total // 60:02d}:{total % 60:02d}")
                    else:
                        row_lengths.append(str(val).strip())

            if filename not in files_to_process:
                files_to_process[filename] = {"urls": [], "alt_urls": [], "arc": target_sheet}
                episode_lengths[filename] = {}
            files_to_process[filename].setdefault("alt_urls", [])
            
            row_urls = []
            for col in range(1, sheet.max_column + 1):
                if col == ep_col_idx: continue 
                cell = sheet.cell(row=row, column=col)
                target = None
                
                if cell.hyperlink and cell.hyperlink.target:
                    target = cell.hyperlink.target
                elif cell.value and isinstance(cell.value, str) and 'HYPERLINK' in cell.value:
                    match = re.search(r'HYPERLINK\("([^"]+)"', cell.value)
                    if match: target = match.group(1)
                elif cell.value and isinstance(cell.value, str):
                    val = cell.value.strip()
                    if re.match(r'^[A-Fa-f0-9]{8}$', val):
                        target = f"BATCH_SEARCH:{target_sheet}:{val}"
                    elif val.isdigit() and 6 <= len(val) <= 8:
                        target = f"https://nyaa.si/view/{val}"
                    elif re.match(r'^[A-Fa-f0-9]{40}$', val):
                        target = f"https://nyaa.si/?q={val}"
                        
                if target and ("nyaa.si" in target or "magnet:" in target or target.startswith("BATCH_SEARCH:")):
                    if target not in row_urls:
                        row_urls.append(target)

            if not row_urls:
                has_valid_length = any(l and str(l).strip() and "TBA" not in str(l).upper() for l in row_lengths)
                if has_valid_length:
                    row_urls.append(f"BATCH_SEARCH:{target_sheet}:Unknown")

            for idx, url in enumerate(row_urls):
                if url not in files_to_process[filename]["urls"]:
                    files_to_process[filename]["urls"].append(url)
                    assigned_length = row_lengths[idx] if idx < len(row_lengths) else ""
                    episode_lengths[filename][url] = assigned_length
                    if is_alt_row:
                        files_to_process[filename]["alt_urls"].append(url)

    print("\n--- Processing Streams & Saving JSONs ---")
    
    for filename, info in files_to_process.items():
        nyaa_urls = info["urls"]
        alt_urls = info.get("alt_urls", [])
        arc_name = info["arc"]
        
        filepath = os.path.join(output_dir, filename)
        ep_num_raw = filename.split('_')[-1].replace('.json', '')

        website_streams = resolve_from_website(arc_name, ep_num_raw)

        if not nyaa_urls:
            # one video file only; a batch needs the sheet's CRC
            website_streams = [w for w in website_streams
                               if len(torrent_video_names(w["url"])) == 1]
            if not website_streams:
                continue
            print(f"  [🆕] {filename} is in the feed, not in the spreadsheet yet.")

        if (not website_streams and tracker_data.get(filename) == nyaa_urls
                and os.path.exists(filepath) and not serves_outdated(filepath)):
            print(f"  [~] Skipped {filename} (Already up-to-date)")
            continue
            
        print(f"  [*] Processing {filename} "
              f"(Found {len(nyaa_urls) or len(website_streams)} stream(s)!)")
        
        streams = []
        resolved_urls = []

        spreadsheet_lengths = list(episode_lengths.get(filename, {}).values())

        has_standard = False
        has_extended = False

        for web_stream in website_streams:
            web_info_hash, web_filename, web_file_idx, web_video_size = get_torrent_data(web_stream["url"], ep_num_raw, expected_crc=None)
            if web_info_hash:
                is_ext = web_stream["is_extended"]
                ext_label = "Extended" if is_ext else "Standard"
                print(f"  [⭐] Found fresh {ext_label} release on Website: {web_filename}")
                
                assigned_len = ""
                if is_ext and len(spreadsheet_lengths) > 1:
                    assigned_len = spreadsheet_lengths[1]
                elif not is_ext and len(spreadsheet_lengths) > 0:
                    assigned_len = spreadsheet_lengths[0]

                streams.append({
                    "infoHash": web_info_hash,
                    "filename": web_filename,
                    "length": assigned_len,
                    "duration": duration_seconds(assigned_len),
                    "videoSize": web_video_size,
                    "fileIdx": web_file_idx
                })
                
                if is_ext: has_extended = True
                else: has_standard = True

        for idx, url in enumerate(nyaa_urls):
            # idx 0 = Standard, idx 1 = Extended; alternates (G-8) are extra streams
            is_alt = url in alt_urls
            is_extended_col = (idx == 1) and not is_alt

            if not is_alt:
                if is_extended_col and has_extended:
                    print("  [⚡] Skipping outdated Spreadsheet Extended Cut (already got fresh one).")
                    resolved_urls.append(url)
                    continue
                if not is_extended_col and has_standard:
                    print("  [⚡] Skipping outdated Spreadsheet Standard Cut (already got fresh one).")
                    resolved_urls.append(url)
                    continue

            info_hash, torrent_filename, file_idx, video_size = None, None, None, None
            actual_url = url
            expected_crc = None
            
            if actual_url.startswith("BATCH_SEARCH:"):
                parts = actual_url.split(":")
                expected_crc = parts[2] if len(parts) > 2 else None

            if "nyaa.si/?q=" in actual_url:
                match = re.search(r'\?q=([a-fA-F0-9]{40})', actual_url)
                if match:
                    hash_val = match.group(1)
                    print(f"  [🔎] Resolving Spreadsheet InfoHash: {hash_val}...")
                    resolved = resolve_nyaa_url(hash_val)
                    actual_url = resolved if resolved else f"BATCH_SEARCH:{arc_name}:Unknown"
            
            if not actual_url.startswith("BATCH_SEARCH:"):
                info_hash, torrent_filename, file_idx, video_size = get_torrent_data(actual_url, ep_num_raw, expected_crc=None)
                if not info_hash:
                    print(f"  [⏳] Direct link failed. Triggering Fallback...")
                    actual_url = f"BATCH_SEARCH:{arc_name}:Unknown"
            
            if actual_url.startswith("BATCH_SEARCH:"):
                parts = actual_url.split(":")
                arc_name = parts[1]
                expected_crc = parts[2] if len(parts) > 2 else None
                
                if not info_hash:
                    candidates = resolved_batches_cache.get(arc_name)
                    if candidates is None:
                        candidates = batch_candidates(arc_name)
                        resolved_batches_cache[arc_name] = candidates
                        if candidates:
                            print(f"  [✅] {len(candidates)} batch candidate(s) for {arc_name}")
                            time.sleep(random.uniform(1, 2))

                    strict = bool(expected_crc) and expected_crc not in ["Unknown", "00000000"]
                    for batch_url in candidates:
                        info_hash, torrent_filename, file_idx, video_size = get_torrent_data(batch_url, ep_num_raw, expected_crc)
                        if info_hash and batch_url != candidates[0]:
                            print(f"  [📦] Found in {batch_url}")
                        if info_hash or not strict:
                            break
                
                if not info_hash and expected_crc and expected_crc not in ["Unknown", "00000000"]:
                    print(f"  [🔎] Not in batch. Resolving CRC directly: {expected_crc}...")
                    crc_url = resolve_nyaa_url(expected_crc)
                    if crc_url:
                        info_hash, torrent_filename, file_idx, video_size = get_torrent_data(crc_url, ep_num_raw, expected_crc)
                        if info_hash: time.sleep(random.uniform(1, 2))
                            
                if not info_hash:
                    print(f"  [⏳] CRC missed. Hunting for Single Episode: {arc_name} {ep_num_raw}...")
                    sing_url = resolve_single_episode(arc_name, ep_num_raw)
                    if sing_url:
                        info_hash, torrent_filename, file_idx, video_size = get_torrent_data(sing_url, ep_num_raw, None)
                        if info_hash: time.sleep(random.uniform(1, 2))
                
                if not info_hash:
                    print(f"  [-] ❌ Could not resolve torrent for CRC, Episode, or Batch: {arc_name}")
                    continue
                
            if info_hash:
                url_length = episode_lengths.get(filename, {}).get(url, "")
                streams.append({
                    "infoHash": info_hash,
                    "filename": torrent_filename,
                    "length": url_length,
                    "duration": duration_seconds(url_length),
                    "videoSize": video_size,
                    "fileIdx": file_idx
                })
                resolved_urls.append(url)
                
                if not is_alt:
                    if is_extended_col: has_extended = True
                    else: has_standard = True
                
                match = re.search(r'(?:/view/|download/)(\d+)', actual_url)
                if match:
                    dl_url = f"https://nyaa.si/download/{match.group(1)}.torrent"
                    if dl_url not in nyaa_html_cache:
                        time.sleep(random.uniform(0.5, 1.5))
        
        if streams:
            # Keep releaseName from the old file (matched by infoHash) so a reprocess doesn't drop it.
            old_release = {}
            if os.path.exists(filepath):
                try:
                    with open(filepath, encoding='utf-8') as f:
                        for s in json.load(f).get("streams", []):
                            if s.get("releaseName") and s.get("infoHash"):
                                old_release[s["infoHash"]] = s["releaseName"]
                except (json.JSONDecodeError, OSError):
                    pass
            if old_release:
                for i, s in enumerate(streams):
                    rn = old_release.get(s.get("infoHash"))
                    if rn and "releaseName" not in s:
                        rebuilt = {}
                        for k, v in s.items():
                            rebuilt[k] = v
                            if k == "filename":
                                rebuilt["releaseName"] = rn
                        if "releaseName" not in rebuilt:
                            rebuilt["releaseName"] = rn
                        streams[i] = rebuilt

            data = {"streams": streams}
            try:
                with open(filepath, encoding='utf-8') as f:
                    unchanged = json.load(f) == data
            except (json.JSONDecodeError, OSError):
                unchanged = False

            tracker_data[filename] = resolved_urls
            save_tracker(tracker_data)

            if unchanged:
                print(f"  [=] {filename} unchanged")
            else:
                with open(filepath, 'w', encoding='utf-8') as f:
                    json.dump(data, f, indent=2, ensure_ascii=False)
                print(f"  [+] Saved {filename}")
                new_files_count += 1
                updated_files_list.append(filename)
            
        else:
            print(f"  [-] Failed to get any infoHashes for {filename}")

    if updated_files_list:
        with open("stream/st_purge.txt", "w") as f:
            for fname in updated_files_list:
                f.write(fname + "\n")

    end_time = time.time()
    total_time = round(end_time - start_time, 2)
    
    print("\n=========================================")
    print(" ✅ SCRIPT FINISHED ")
    print("=========================================")
    print(f" ⏱️  Time taken: {total_time} seconds")
    print(f" 📥 New files downloaded: {new_files_count}")
    print("=========================================\n")

    report_incomplete_episodes(files_to_process, output_dir)
    report_feed_ahead_of_sheet(files_to_process)
    report_batches_ahead_of_sheet(files_to_process)


def sheet_arc_keys():
    """Cleaned arc name -> tab name, the way resolve_from_website cleans them."""
    out = {}
    # Aliases first, so "sabaody" keeps pointing at Sabaody Archipelago.
    for index in (1, 0):
        for sheet_name in PREFIX_MAP:
            names = feed_arc_names(sheet_name)
            key = names[min(index, len(names) - 1)]
            held = out.get(key)
            if held is None or (held.islower() and not sheet_name.islower()
                                and PREFIX_MAP[held] == PREFIX_MAP[sheet_name]):
                out[key] = sheet_name
    return out


def report_incomplete_episodes(files_to_process, output_dir):
    """Episodes saved with fewer streams than the spreadsheet asked for. Reads the
    files, not the tracker, so a stale tracker entry cannot hide one."""
    short = []
    for filename, info in files_to_process.items():
        wanted = len(info.get("urls", []))
        if not wanted:
            continue
        try:
            with open(os.path.join(output_dir, filename), encoding='utf-8') as f:
                have = len(json.load(f).get("streams", []))
        except FileNotFoundError:
            have = 0
        except (json.JSONDecodeError, OSError):
            continue
        if have < wanted:
            short.append((filename, wanted, have))

    if not short:
        return

    print("  [!] Short a stream - the spreadsheet asks for more than the file holds:")
    for filename, wanted, have in sorted(short):
        print(f"      {filename}  asks {wanted}, has {have}")
    print("      A cut that ships as its own torrent is the usual cause;"
          " check the CRC if a rerun does not fix it.")
    print()


def report_batches_ahead_of_sheet(files_to_process):
    """Batch folders holding files the sheet has no CRC for.

    Keyed on CRCs, not on dates, so it goes quiet by itself once the sheet
    catches up instead of repeating for the whole release window.
    """
    batches = load_release_batches()
    if not batches:
        return

    sheet_crcs = {}
    for info in files_to_process.values():
        for url in info.get("urls", []):
            if url.startswith("BATCH_SEARCH:"):
                sheet_crcs.setdefault(info["arc"], set()).add(url.rsplit(":", 1)[-1].upper())

    arcs = sheet_arc_keys()
    cutoff = datetime.datetime.now().date() - datetime.timedelta(days=RELEASE_WINDOW_DAYS)

    by_arc = {}
    for arc, chapters, view_url, _extended, released in batches:
        if released < cutoff:
            continue
        sheet_name = arcs.get(arc)
        if not sheet_name:
            continue
        seen = by_arc.setdefault(sheet_name, {"files": {}, "chapters": chapters,
                                              "released": released, "named": 0})
        seen["released"] = max(seen["released"], released)
        for name in torrent_video_names(view_url):
            crc = _CRC_IN_NAME.search(name)
            if crc:
                seen["files"][crc.group(1).upper()] = name
            else:
                seen["named"] += 1

    for sheet_name, seen in by_arc.items():
        head = (f"  [!] {sheet_name} batch released {seen['released']},"
                f" chapters {seen['chapters']}")
        if not seen["files"]:
            print(f"{head} - no CRCs in its filenames, so it cannot be checked.")
            continue
        have = sheet_crcs.get(sheet_name, set())
        new = {c: n for c, n in seen["files"].items() if c not in have}
        if not new:
            continue
        print(head)
        print(f"      {len(new)} of {len(seen['files'])} file(s) not in the spreadsheet yet:")
        for crc in sorted(new, key=lambda c: new[c]):
            print(f"        {crc}  {new[crc]}")
        if have:
            print(f"      The sheet still lists {', '.join(sorted(have))}.")
        print("      Rerun once the spreadsheet is updated.")
        print()


def feed_release_served(path, info_hash):
    """Whether we already serve the feed torrent. Unsure counts as served, so a
    feed that omits the hash stays quiet instead of reporting every episode."""
    if not info_hash:
        return True
    try:
        with open(path, encoding='utf-8') as f:
            served = {(s.get("infoHash") or "").lower()
                      for s in json.load(f).get("streams", [])}
    except (json.JSONDecodeError, OSError):
        return True
    return info_hash in served


def report_feed_ahead_of_sheet(files_to_process):
    """Fresh releases the spreadsheet has not caught up on yet, and torrents the
    feed has since superseded. The second half ignores the release window: a
    re-release is usually tagged long after its own pubDate."""
    entries = load_release_feed()
    if not entries:
        return

    sheet_by_arc = sheet_arc_keys()

    cutoff = datetime.datetime.now().date() - datetime.timedelta(days=RELEASE_WINDOW_DAYS)
    behind, unknown_arcs, flagged = set(), {}, set()
    for arc, ep_start, ep_end, view_url, _extended, released, info_hash in entries:
        if released < cutoff:
            continue
        sheet_name = sheet_by_arc.get(arc)
        if not sheet_name:
            unknown_arcs.setdefault(arc, released)
            continue
        for ep in range(ep_start, ep_end + 1):
            fname = f"{PREFIX_MAP[sheet_name]}_{ep}.json"
            path = os.path.join("stream", fname)
            if os.path.exists(path):
                if serves_outdated(path):
                    behind.add((sheet_name, ep, released, "we serve a superseded torrent"))
                    flagged.add(fname)
                elif not feed_release_served(path, info_hash):
                    behind.add((sheet_name, ep, released, "released again, we serve the old file"))
                    flagged.add(fname)
                continue
            why = ("no row in the sheet" if fname not in files_to_process
                   else "sheet row has no link and no length")
            behind.add((sheet_name, ep, released, why))

    for arc, released in sorted(unknown_arcs.items()):
        print(f"  [!] Feed arc '{arc}' has no ARC_MAP entry  --  released {released}")
    if unknown_arcs:
        print()

    if behind:
        print("  [!] In the feed but not picked up:")
        for sheet_name, ep, released, why in sorted(behind):
            print(f"      {sheet_name} {ep}  released {released}  --  {why}")
        if any(why.endswith("no row in the sheet") or why.endswith("no link and no length")
               for *_, why in behind):
            print("      Rerun once the spreadsheet is updated.")
        print()

    report_superseded_streams(flagged)


def report_superseded_streams(skip):
    """Stream files still on a torrent the feed has superseded, whatever its arc
    or age. A rerun fixes the ones a current torrent still holds; the rest need
    a new CRC in the spreadsheet. Walks the other paces' folders too, so the
    sweep sees everything served rather than the main arcs alone."""
    if not feed_status()["hashes"]:
        return

    stuck = []
    for root, _dirs, files in os.walk("stream"):
        for fname in files:
            if not fname.endswith(".json"):
                continue
            path = os.path.join(root, fname)
            shown = os.path.relpath(path, "stream").replace(os.sep, "/")
            if shown not in skip and serves_outdated(path):
                stuck.append(shown)
    if not stuck:
        return

    print("  [!] Still served from a superseded torrent:")
    for shown in sorted(stuck):
        print(f"      {shown}")
    print("      Rerun first; if it stays listed the file is only in the old torrent.")
    print()


if __name__ == "__main__":
    main()
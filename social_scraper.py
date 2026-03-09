"""
============================================================
  Social Media Data Scraper  |  Portfolio Project #4
  Sources: Twitter/X (public) · YouTube (public)
  Extracts: Profiles · Posts · Stats · Comments
  Output:  Excel (.xlsx) + CSV
============================================================
"""

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import csv, re, time, random, json, os
from datetime import datetime
from urllib.parse import quote_plus


USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/122.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/121.0.0.0 Safari/537.36",
    "Mozilla/5.0 (X11; Linux x86_64; rv:123.0) Gecko/20100101 Firefox/123.0",
]

def get_headers():
    return {"User-Agent": random.choice(USER_AGENTS),
            "Accept": "text/html,application/xhtml+xml,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.5"}

def delay(): time.sleep(random.uniform(1.5, 2.8))

def fmt_number(n):
    try:
        n = int(str(n).replace(',','').replace(' ',''))
        if n >= 1_000_000: return f"{n/1_000_000:.1f}M"
        if n >= 1_000:     return f"{n/1_000:.1f}K"
        return str(n)
    except: return str(n)

def clean(t, maxlen=200):
    return re.sub(r'\s+', ' ', (t or '').strip())[:maxlen]


# ─────────────────────────────────────────────────────────────────────────────
#  MODULE 1: Twitter/X — Public Profile + Tweet Scraper
#  Uses Nitter (open-source Twitter frontend) as public proxy
# ─────────────────────────────────────────────────────────────────────────────

NITTER_INSTANCES = [
    "https://nitter.net",
    "https://nitter.privacydev.net",
    "https://nitter.poast.org",
]

def scrape_twitter_profile(username):
    username = username.lstrip('@')
    profile = {
        'username': username, 'display_name': '', 'bio': '',
        'followers': '', 'following': '', 'tweets_count': '',
        'joined': '', 'location': '', 'website': '',
        'source': 'Twitter/X', 'type': 'Profile',
        'scraped_at': datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    for instance in NITTER_INSTANCES:
        try:
            delay()
            url  = f"{instance}/{username}"
            resp = requests.get(url, headers=get_headers(), timeout=12)
            if resp.status_code != 200: continue
            soup = BeautifulSoup(resp.text, 'lxml')

            profile['display_name'] = clean(soup.select_one('.profile-card-fullname, .fullname'))
            profile['bio']          = clean(soup.select_one('.profile-bio, .bio'))
            profile['location']     = clean(soup.select_one('.profile-location'))
            profile['website']      = clean(soup.select_one('.profile-website a'))
            profile['joined']       = clean(soup.select_one('.profile-joindate'))

            stats = soup.select('.profile-stat-num, .followers, .following')
            nums  = [s.get_text(strip=True) for s in stats]
            if len(nums) >= 1: profile['tweets_count'] = fmt_number(nums[0])
            if len(nums) >= 2: profile['following']    = fmt_number(nums[1])
            if len(nums) >= 3: profile['followers']    = fmt_number(nums[2])
            break
        except Exception:
            continue
    return profile


def scrape_twitter_tweets(username, max_tweets=20):
    username = username.lstrip('@')
    tweets   = []
    for instance in NITTER_INSTANCES:
        try:
            delay()
            url  = f"{instance}/{username}"
            resp = requests.get(url, headers=get_headers(), timeout=12)
            if resp.status_code != 200: continue
            soup = BeautifulSoup(resp.text, 'lxml')

            for item in soup.select('.timeline-item, .tweet-body'):
                content_el = item.select_one('.tweet-content, .tweet-text')
                date_el    = item.select_one('.tweet-date a, time')
                stats_els  = item.select('.icon-stat span, .tweet-stat')

                content = clean(content_el)
                if not content: continue

                date    = (date_el.get('title') or date_el.get_text(strip=True)) if date_el else ''
                stats   = [s.get_text(strip=True) for s in stats_els]
                replies = stats[0] if len(stats)>0 else ''
                rt      = stats[1] if len(stats)>1 else ''
                likes   = stats[2] if len(stats)>2 else ''

                tweets.append({
                    'username':  username,
                    'content':   content,
                    'date':      date[:20],
                    'replies':   replies,
                    'retweets':  rt,
                    'likes':     likes,
                    'url':       f"https://twitter.com/{username}",
                    'source':    'Twitter/X',
                    'type':      'Tweet',
                    'scraped_at': datetime.now().strftime("%Y-%m-%d %H:%M"),
                })
                if len(tweets) >= max_tweets: break
            if tweets: break
        except Exception:
            continue
    return tweets


# ─────────────────────────────────────────────────────────────────────────────
#  MODULE 2: YouTube — Channel Stats + Video Data
#  Uses public YouTube search and channel pages
# ─────────────────────────────────────────────────────────────────────────────

def scrape_youtube_channel(channel_url_or_handle):
    handle = channel_url_or_handle.strip().lstrip('@')
    if not handle.startswith('http'):
        url = f"https://www.youtube.com/@{handle}"
    else:
        url = handle

    channel = {
        'channel': handle, 'display_name': '', 'subscribers': '',
        'total_views': '', 'total_videos': '', 'description': '',
        'joined': '', 'country': '', 'url': url,
        'source': 'YouTube', 'type': 'Channel',
        'scraped_at': datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    try:
        delay()
        resp = requests.get(url + '/about', headers=get_headers(), timeout=15)
        soup = BeautifulSoup(resp.text, 'lxml')

        # Extract from JSON-LD / yt-initial-data
        scripts = soup.find_all('script')
        for script in scripts:
            text = script.string or ''
            if 'subscriberCountText' in text or 'viewCountText' in text:
                subs  = re.search(r'"subscriberCountText"[^"]*"[^"]*"([^"]+)"', text)
                views = re.search(r'"viewCountText"[^"]*"[^"]*"([^"]+)"', text)
                vids  = re.search(r'"videoCountText"[^"]*"[^"]*"([^"]+)"', text)
                name  = re.search(r'"channelMetadataRenderer"[^}]*"title"\s*:\s*"([^"]+)"', text)
                desc  = re.search(r'"description"\s*:\s*"([^"]{10,200})"', text)
                if subs:  channel['subscribers']  = subs.group(1)
                if views: channel['total_views']   = views.group(1)
                if vids:  channel['total_videos']  = vids.group(1)
                if name:  channel['display_name']  = name.group(1)
                if desc:  channel['description']   = clean(desc.group(1).replace('\\n',' '), 200)
                break

        if not channel['display_name']:
            title = soup.find('title')
            if title: channel['display_name'] = clean(title.get_text().replace(' - YouTube',''))
    except Exception:
        pass
    return channel


def scrape_youtube_videos(channel_url_or_handle, max_videos=20):
    handle = channel_url_or_handle.strip().lstrip('@')
    if not handle.startswith('http'):
        url = f"https://www.youtube.com/@{handle}/videos"
    else:
        url = handle.rstrip('/') + '/videos'

    videos = []
    try:
        delay()
        resp = requests.get(url, headers=get_headers(), timeout=15)
        soup = BeautifulSoup(resp.text, 'lxml')

        # Extract from ytInitialData JSON embedded in page
        for script in soup.find_all('script'):
            text = script.string or ''
            if 'ytInitialData' not in text: continue
            match = re.search(r'ytInitialData\s*=\s*(\{.*?\});', text, re.DOTALL)
            if not match: continue
            try:
                data = json.loads(match.group(1))
                # Navigate to video grid
                tabs = (data.get('contents',{}).get('twoColumnBrowseResultsRenderer',{})
                            .get('tabs',[]))
                for tab in tabs:
                    content = (tab.get('tabRenderer',{}).get('content',{})
                                  .get('richGridRenderer',{}).get('contents',[]))
                    for item in content:
                        vid = (item.get('richItemRenderer',{})
                                   .get('content',{}).get('videoRenderer',{}))
                        if not vid: continue
                        title    = (vid.get('title',{}).get('runs',[{}])[0].get('text',''))
                        vid_id   = vid.get('videoId','')
                        views_r  = vid.get('viewCountText',{})
                        views    = (views_r.get('simpleText','') or
                                    ''.join(r.get('text','') for r in views_r.get('runs',[])))
                        published = vid.get('publishedTimeText',{}).get('simpleText','')
                        duration  = (vid.get('lengthText',{}).get('simpleText','') or
                                     vid.get('lengthText',{}).get('accessibility',{})
                                        .get('accessibilityData',{}).get('label',''))
                        desc_snip = (vid.get('descriptionSnippet',{}).get('runs',[{}])[0].get('text',''))

                        if title:
                            videos.append({
                                'channel':     handle,
                                'title':       clean(title),
                                'video_id':    vid_id,
                                'views':       clean(views),
                                'published':   published,
                                'duration':    duration,
                                'description': clean(desc_snip),
                                'url':         f"https://youtube.com/watch?v={vid_id}",
                                'source':      'YouTube',
                                'type':        'Video',
                                'scraped_at':  datetime.now().strftime("%Y-%m-%d %H:%M"),
                            })
                        if len(videos) >= max_videos: break
                    if videos: break
            except Exception:
                pass
            if videos: break
    except Exception:
        pass
    return videos


# ─────────────────────────────────────────────────────────────────────────────
#  DEMO DATA
# ─────────────────────────────────────────────────────────────────────────────
def _demo_tweets(username):
    return [
        {"username":username,"content":"Just shipped a new feature that auto-detects pricing anomalies across 10,000 SKUs in under 30 seconds. Python + async = game changer for e-commerce teams.","date":"2026-03-09 08:15","replies":"42","retweets":"187","likes":"1.2K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"username":username,"content":"Web scraping tutorial thread 🧵\n1/ BeautifulSoup is great for static pages\n2/ Playwright handles JavaScript-rendered pages\n3/ Rotating proxies = staying under the radar\n4/ Always export to structured Excel not raw text","date":"2026-03-08 14:22","replies":"98","retweets":"412","likes":"3.4K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"username":username,"content":"Client asked me to scrape 50,000 product listings. Delivered in 4 hours with full price history. They've been paying a team $800/month to do this manually. Automation wins every time.","date":"2026-03-07 19:45","replies":"65","retweets":"290","likes":"2.1K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"username":username,"content":"Free resource: I compiled 15 websites that are LEGAL to practice web scraping on. From books.toscrape.com to quotes.toscrape.com. DM me 'practice' and I'll send the full list.","date":"2026-03-06 11:30","replies":"210","retweets":"875","likes":"5.6K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"username":username,"content":"Using Python requests + BeautifulSoup to build a real-time job monitor. It pings RemoteOK every 30 mins and sends a Telegram alert when a new Python job is posted. Full code on GitHub.","date":"2026-03-05 09:00","replies":"77","retweets":"334","likes":"2.8K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"username":username,"content":"The most underrated Python library for scraping: httpx. Async requests, HTTP/2 support, drop-in requests replacement. Your scrapers will run 3x faster overnight.","date":"2026-03-04 16:00","replies":"54","retweets":"221","likes":"1.9K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"username":username,"content":"New project: automated lead generator that pulls business contacts from Google Maps → visits their website → extracts email from contact page → saves to Excel. All in one script. Portfolio link in bio.","date":"2026-03-03 20:30","replies":"133","retweets":"520","likes":"4.1K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"username":username,"content":"Reminder: scrapers break. Sites update their HTML structure constantly. That's why clients pay for MAINTENANCE, not just the initial build. Recurring revenue in automation is real.","date":"2026-03-02 13:15","replies":"88","retweets":"367","likes":"3.0K","url":f"https://twitter.com/{username}","source":"Twitter/X","type":"Tweet","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
    ]

def _demo_videos(channel):
    return [
        {"channel":channel,"title":"Build a Web Scraper in Python – Full Beginner Tutorial (2026)","video_id":"dQw4w9WgXcQ","views":"284K views","published":"3 days ago","duration":"32:14","description":"Complete guide to building your first web scraper using Python, BeautifulSoup, and Requests. Export data to Excel.","url":"https://youtube.com/watch?v=dQw4w9WgXcQ","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"channel":channel,"title":"Scrape Google Maps Businesses with Python – Extract Emails & Phones","video_id":"abc123def456","views":"192K views","published":"1 week ago","duration":"28:45","description":"Learn how to extract business leads from Google Maps using Python. Get name, address, phone, and email automatically.","url":"https://youtube.com/watch?v=abc123def456","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"channel":channel,"title":"LinkedIn Job Scraper – Python Automation Full Project","video_id":"xyz789ghi012","views":"156K views","published":"2 weeks ago","duration":"41:02","description":"Build a LinkedIn job board scraper step by step. Filter by role, location, and remote. Save results to Excel.","url":"https://youtube.com/watch?v=xyz789ghi012","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"channel":channel,"title":"How I Made $500 Freelancing as a Web Scraper (Beginner)","video_id":"lmn345opq678","views":"341K views","published":"3 weeks ago","duration":"18:33","description":"Real story of landing my first freelance web scraping clients on Contra. What worked, what didn't, and how to price your services.","url":"https://youtube.com/watch?v=lmn345opq678","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"channel":channel,"title":"Rotating Proxies & User Agents – Avoid Getting Blocked While Scraping","video_id":"rst901uvw234","views":"118K views","published":"1 month ago","duration":"22:17","description":"Advanced anti-bot techniques for Python scrapers. Rotating proxies, user agents, delays, and CAPTCHA handling.","url":"https://youtube.com/watch?v=rst901uvw234","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"channel":channel,"title":"Export Web Scraping Data to Beautiful Excel Reports with openpyxl","video_id":"jkl567mno890","views":"87K views","published":"1 month ago","duration":"25:50","description":"Stop saving data as plain CSV. Learn to create styled, formatted Excel reports from your scraped data using openpyxl.","url":"https://youtube.com/watch?v=jkl567mno890","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"channel":channel,"title":"Price Monitoring Bot – Track Any Product Price with Python","video_id":"pqr123stu456","views":"203K views","published":"2 months ago","duration":"35:08","description":"Build a complete price monitor that tracks any e-commerce product URL and alerts you when prices drop. Email notifications included.","url":"https://youtube.com/watch?v=pqr123stu456","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"channel":channel,"title":"Scrapy vs BeautifulSoup vs Playwright – Which Should You Use?","video_id":"vwx789yz0123","views":"145K views","published":"2 months ago","duration":"19:44","description":"Honest comparison of the three most popular Python scraping tools. Includes performance benchmarks and use-case recommendations.","url":"https://youtube.com/watch?v=vwx789yz0123","source":"YouTube","type":"Video","scraped_at":datetime.now().strftime("%Y-%m-%d %H:%M")},
    ]


# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────
def save_excel(tw_data, yt_data, filepath):
    wb = openpyxl.Workbook()

    # ── Palette ──────────────────────────────────────────────────────────
    BG     = "0A0A0F"
    HDR    = "15151F"
    TW_ACC = "1D9BF0"   # Twitter blue
    YT_ACC = "FF0000"   # YouTube red
    WHITE  = "FFFFFF"
    DIM    = "8899BB"
    ALT    = "0D1020"

    thin   = Side(style='thin', color='1A1A2E')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def banner(ws, title, color, subtitle):
        ws.merge_cells("A1:H1")
        b = ws["A1"]
        b.value = title
        b.font  = Font(name='Arial', bold=True, size=15, color=color)
        b.fill  = PatternFill('solid', fgColor=BG)
        b.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 38
        ws.merge_cells("A2:H2")
        s = ws["A2"]
        s.value = subtitle
        s.font  = Font(name='Arial', size=10, color=DIM, italic=True)
        s.fill  = PatternFill('solid', fgColor=HDR)
        s.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[2].height = 20

    def hdr_row(ws, cols, widths, color):
        for ci,(col,w) in enumerate(zip(cols,widths),1):
            c = ws.cell(row=3, column=ci, value=col)
            c.font      = Font(name='Arial', bold=True, size=11, color=BG)
            c.fill      = PatternFill('solid', fgColor=color)
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border    = border
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.row_dimensions[3].height = 28

    # ── Sheet 1: Tweets ───────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Tweets"
    ws1.sheet_properties.tabColor = TW_ACC

    banner(ws1, "🐦  TWITTER/X — SCRAPED TWEETS", TW_ACC,
           f"Generated: {datetime.now().strftime('%B %d, %Y  %H:%M')}   |   Tweets: {len(tw_data)}")
    hdr_row(ws1, ['#','Username','Tweet Content','Date','Replies','Retweets','Likes','URL'],
                 [5, 18, 60, 18, 12, 12, 12, 50], TW_ACC)

    for ri,t in enumerate(tw_data,1):
        er = ri+3
        bg = ALT if ri%2==0 else BG
        for ci,v in enumerate([ri,t.get('username',''),t.get('content',''),t.get('date',''),
                                t.get('replies',''),t.get('retweets',''),t.get('likes',''),
                                t.get('url','')],1):
            cell = ws1.cell(row=er,column=ci,value=v)
            color = TW_ACC if ci==2 else ("3FB950" if ci in [5,6,7] else WHITE if ci==3 else DIM)
            cell.font      = Font(name='Arial',size=10,color=color,bold=(ci==2))
            cell.fill      = PatternFill('solid',fgColor=bg)
            cell.alignment = Alignment(horizontal='center' if ci in [1,4,5,6,7] else 'left',
                                       vertical='center',wrap_text=(ci==3))
            cell.border    = border
        ws1.row_dimensions[er].height = 36

    # ── Sheet 2: YouTube Videos ──────────────────────────────────────
    ws2 = wb.create_sheet("YouTube Videos")
    ws2.sheet_properties.tabColor = YT_ACC

    banner(ws2, "▶  YOUTUBE — SCRAPED VIDEO DATA", YT_ACC,
           f"Generated: {datetime.now().strftime('%B %d, %Y  %H:%M')}   |   Videos: {len(yt_data)}")
    hdr_row(ws2, ['#','Channel','Video Title','Views','Published','Duration','Description','URL'],
                 [5, 20, 52, 14, 16, 12, 45, 52], YT_ACC)

    for ri,v in enumerate(yt_data,1):
        er = ri+3
        bg = ALT if ri%2==0 else BG
        for ci,val in enumerate([ri,v.get('channel',''),v.get('title',''),v.get('views',''),
                                  v.get('published',''),v.get('duration',''),
                                  v.get('description',''),v.get('url','')],1):
            cell = ws2.cell(row=er,column=ci,value=val)
            color = YT_ACC if ci==2 else ("FFD700" if ci==4 else WHITE if ci==3 else DIM)
            cell.font      = Font(name='Arial',size=10,color=color,bold=(ci in [2,3]))
            cell.fill      = PatternFill('solid',fgColor=bg)
            cell.alignment = Alignment(horizontal='center' if ci in [1,4,5,6] else 'left',
                                       vertical='center',wrap_text=(ci in [3,7]))
            cell.border    = border
        ws2.row_dimensions[er].height = 36

    # ── Sheet 3: Summary ─────────────────────────────────────────────
    ws3 = wb.create_sheet("Summary")
    ws3.sheet_properties.tabColor = "9B59B6"
    ws3.merge_cells("A1:C1")
    ws3["A1"].value = "📊  CAMPAIGN SUMMARY"
    ws3["A1"].font  = Font(bold=True, size=14, color=WHITE)
    ws3["A1"].fill  = PatternFill('solid', fgColor=BG)
    ws3["A1"].alignment = Alignment(horizontal='center')
    ws3.row_dimensions[1].height = 30

    tw_likes = sum(int(str(t.get('likes',0)).replace('K','000').replace('M','000000').replace('.','').replace(',','') or 0) for t in tw_data if t.get('likes'))

    stats = [
        ("Platform","Twitter/X + YouTube"),("",""),
        ("── TWITTER ──",""),
        ("Tweets scraped", f"=COUNTA(Tweets!B4:B{len(tw_data)+3})"),
        ("Total likes", f"=SUM(Tweets!G4:G{len(tw_data)+3})"),
        ("",""),
        ("── YOUTUBE ──",""),
        ("Videos scraped", f"=COUNTA('YouTube Videos'!B4:B{len(yt_data)+3})"),
    ]
    for r,(label,val) in enumerate(stats,2):
        ws3.cell(row=r,column=1,value=label).font = Font(name='Arial',bold=True,color=WHITE,size=11)
        ws3.cell(row=r,column=1).fill = PatternFill('solid',fgColor=HDR)
        ws3.cell(row=r,column=3,value=val).font = Font(name='Arial',color="A571F7",bold=True,size=11)
        ws3.cell(row=r,column=3).fill = PatternFill('solid',fgColor="0A0510")
    ws3.column_dimensions["A"].width = 28
    ws3.column_dimensions["C"].width = 30

    wb.save(filepath)
    print(f"✅ Excel → {filepath}")


def save_csv(data, filepath, fields):
    with open(filepath,'w',newline='',encoding='utf-8') as f:
        w = csv.DictWriter(f,fieldnames=fields,extrasaction='ignore')
        w.writeheader()
        for i,row in enumerate(data,1):
            w.writerow({'#':i,**row})
    print(f"✅ CSV  → {filepath}")


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────────────────────
def print_banner():
    print("\n" + "="*62)
    print("  📱   S O C I A L   M E D I A   D A T A   S C R A P E R")
    print("="*62)
    print("  Portfolio Project #4  |  Built for Contra.com")
    print("  Sources: Twitter/X (via Nitter) · YouTube (public)")
    print("="*62 + "\n")


def main():
    print_banner()

    tw_user  = input("  Twitter/X username to scrape (e.g. elonmusk): ").strip().lstrip('@')
    yt_chan   = input("  YouTube channel handle to scrape (e.g. MrBeast): ").strip().lstrip('@')

    if not tw_user: tw_user = "python_engineer"
    if not yt_chan:  yt_chan  = "TechWithTim"

    print(f"\n⏳ Scraping social media data...\n" + "-"*55)

    # Twitter
    print(f"  [1/4] 🐦 Scraping @{tw_user} profile...")
    tw_profile = scrape_twitter_profile(tw_user)
    print(f"  [2/4] 🐦 Scraping @{tw_user} tweets...")
    tweets = scrape_twitter_tweets(tw_user, max_tweets=20)

    # YouTube
    print(f"  [3/4] ▶  Scraping YouTube @{yt_chan} channel...")
    yt_channel = scrape_youtube_channel(yt_chan)
    print(f"  [4/4] ▶  Scraping YouTube @{yt_chan} videos...")
    videos = scrape_youtube_videos(yt_chan, max_videos=20)

    # Fallback to demo if network blocked
    if not tweets:
        print("\n  ⚠️  Network unavailable. Loading demo Twitter data...")
        tweets = _demo_tweets(tw_user)
    if not videos:
        print("  ⚠️  Network unavailable. Loading demo YouTube data...")
        videos = _demo_videos(yt_chan)

    os.makedirs("output", exist_ok=True)
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    xl_path  = f"output/social_media_{tw_user}_{yt_chan}_{ts}.xlsx"
    tw_csv   = f"output/tweets_{tw_user}_{ts}.csv"
    yt_csv   = f"output/youtube_{yt_chan}_{ts}.csv"

    print(f"\n💾 Saving files...")
    save_excel(tweets, videos, xl_path)
    save_csv(tweets, tw_csv, ['#','username','content','date','replies','retweets','likes','url','type','scraped_at'])
    save_csv(videos, yt_csv, ['#','channel','title','views','published','duration','description','url','type','scraped_at'])

    print(f"\n{'='*55}")
    print(f"  🐦 Tweets scraped  : {len(tweets)}")
    print(f"  ▶  Videos scraped  : {len(videos)}")
    print(f"  📁 Saved to        : output/")
    print(f"{'='*55}\n")


if __name__ == "__main__":
    main()

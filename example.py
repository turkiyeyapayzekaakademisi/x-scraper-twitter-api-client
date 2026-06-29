"""
twitter-api-client - Unofficial X (Twitter) client API Example & Excel Exporter
This script demonstrates how to programmatically use twitter-api-client to:
1. Initialize the client using browser cookies.
2. Fetch user profile metadata.
3. Fetch followers, following, user timeline tweets, and perform keyword search.
4. Export results and errors gracefully to a styled multi-sheet Excel file.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    from twitter.scraper import Scraper
    from twitter.search import Search
except ImportError:
    pass

# Load cookies
AUTH_TOKEN = os.environ.get("X_AUTH_TOKEN", "1841848e8fc4d4b617adb10ff00e78e347fe3d6f")
CT0 = os.environ.get("X_CT0", "63f20733b2d56677ac05d85f9d6fd6db1f16a48f20455d15ccd8bee2739e6382bfa49a375013c421fb46f6ee9d96707361955c1f02660bd2005806bbdbc67ac530a7e3e586d663c70f95aef231c5932a")


def get_nested(d: dict, keys: list[str], default: Any = None) -> Any:
    for key in keys:
        if isinstance(d, dict) and key in d:
            d = d[key]
        else:
            return default
    return d


def create_excel_report(
    file_path: str | Path,
    profile: dict[str, Any] | None,
    followers: list[Any],
    following: list[Any],
    tweets: list[Any],
    search_tweets: list[Any],
    error_message: str | None = None
) -> None:
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Styles
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F497D")
    data_font = Font(name="Calibri", size=11)

    # ------------------------------------------------------------------
    # Sheet 1: Profil / Sistem Durumu
    # ------------------------------------------------------------------
    ws_profile = wb.create_sheet(title="Sistem Durumu ve Profil")
    ws_profile.append(["X Profil Analiz Raporu (twitter-api-client)"])
    ws_profile.cell(row=1, column=1).font = title_font
    ws_profile.append([])

    if error_message:
        ws_profile.append(["❌ HATA RAPORU"])
        ws_profile.append([error_message])
        ws_profile.cell(row=3, column=1).font = Font(name="Calibri", size=12, bold=True, color="FF0000")
    elif profile:
        profile_headers = ["Metrik", "Değer"]
        ws_profile.append(profile_headers)
        for col_idx in range(1, len(profile_headers) + 1):
            cell = ws_profile.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill

        legacy = profile.get("legacy", {})
        profile_rows = [
            ["Kullanıcı ID", str(profile.get("rest_id", ""))],
            ["Kullanıcı Adı", f"@{legacy.get('screen_name', '')}"],
            ["Görünen Adı", legacy.get("name", "")],
            ["Takipçi Sayısı", legacy.get("followers_count", 0)],
            ["Takip Ettiği Sayısı", legacy.get("friends_count", 0)],
            ["Tweet Sayısı", legacy.get("statuses_count", 0)],
            ["Beğeni Sayısı", legacy.get("favourites_count", 0)],
            ["Doğrulanmış mı (Verified)", "Evet" if legacy.get("verified") else "Hayır"],
            ["Mavi Tik (Blue Verified)", "Evet" if profile.get("is_blue_verified") else "Hayır"],
            ["Açıklama (Bio)", legacy.get("description", "")],
            ["Konum", legacy.get("location", "")],
            ["Katılım Tarihi", str(legacy.get("created_at", ""))],
        ]
        for row in profile_rows:
            ws_profile.append(row)
    else:
        ws_profile.append(["Profil bilgisi bulunamadı."])

    # ------------------------------------------------------------------
    # Sheet 2: Takipçiler
    # ------------------------------------------------------------------
    ws_followers = wb.create_sheet(title="Takipçiler")
    follower_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Açıklama"]
    ws_followers.append(follower_headers)
    for col_idx in range(1, len(follower_headers) + 1):
        cell = ws_followers.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user in followers:
        legacy = user.get("legacy", {})
        ws_followers.append([
            str(user.get("rest_id", "")),
            f"@{legacy.get('screen_name', '')}" if legacy.get('screen_name') else "",
            legacy.get("name", ""),
            legacy.get("followers_count", 0),
            legacy.get("friends_count", 0),
            legacy.get("description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 3: Takip Edilenler
    # ------------------------------------------------------------------
    ws_following = wb.create_sheet(title="Takip Edilenler")
    following_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Açıklama"]
    ws_following.append(following_headers)
    for col_idx in range(1, len(following_headers) + 1):
        cell = ws_following.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user in following:
        legacy = user.get("legacy", {})
        ws_following.append([
            str(user.get("rest_id", "")),
            f"@{legacy.get('screen_name', '')}" if legacy.get('screen_name') else "",
            legacy.get("name", ""),
            legacy.get("followers_count", 0),
            legacy.get("friends_count", 0),
            legacy.get("description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 4: Zaman Tüneli Tweetleri
    # ------------------------------------------------------------------
    ws_tweets = wb.create_sheet(title="Zaman Tüneli Tweetleri")
    ws_tweets.append(["Tweet ID", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S."])
    for col_idx in range(1, 7):
        cell = ws_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in tweets:
        legacy = t.get("legacy", {})
        ws_tweets.append([
            str(t.get("rest_id", "")),
            str(legacy.get("created_at", "")),
            legacy.get("full_text", ""),
            legacy.get("favorite_count", 0),
            legacy.get("retweet_count", 0),
            legacy.get("reply_count", 0)
        ])

    # ------------------------------------------------------------------
    # Sheet 5: Tweet Arama Sonuçları
    # ------------------------------------------------------------------
    ws_search = wb.create_sheet(title="Tweet Arama Sonuçları")
    ws_search.append(["Tweet ID", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S."])
    for col_idx in range(1, 6):
        cell = ws_search.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in search_tweets:
        legacy = t.get("legacy", {})
        ws_search.append([
            str(t.get("rest_id", "")),
            str(legacy.get("created_at", "")),
            legacy.get("full_text", ""),
            legacy.get("favorite_count", 0),
            legacy.get("retweet_count", 0)
        ])

    # Column width optimization
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.font = data_font
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    # Save to disk
    file_path = Path(file_path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    print(f"\n[+] Excel raporu kaydedildi: {file_path}")


def scrape_data():
    print("\n" + "="*50)
    print("🔑 TWITTER-API-CLIENT INITIALIZATION")
    print("="*50)

    profile_data = None
    followers_list = []
    following_list = []
    tweets_list = []
    search_list = []
    error_msg = None

    import importlib.util
    if importlib.util.find_spec("twitter") is None:
        error_msg = "Hata: 'twitter-api-client' kütüphanesi yüklü değil."
        print(f"[-] {error_msg}")
    else:
        target_user = "XDevelopers"
        query = "ChatGPT lang:tr"

        try:
            print("[*] Initializing Scraper client...")
            cookies = {"auth_token": AUTH_TOKEN, "ct0": CT0}
            s = Scraper(cookies=cookies)
            print("[+] Scraper initialized successfully.")

            # 1. Profile Lookup
            print(f"[*] @{target_user} profil bilgileri çekiliyor...")
            profile_res = s.users([target_user])
            if profile_res and len(profile_res) > 0:
                user_wrap = profile_res[0]
                profile_data = get_nested(user_wrap, ["data", "user", "result"])
                if profile_data:
                    user_id = int(profile_data.get("rest_id", 0))
                    print(f"  - Bulundu: {get_nested(profile_data, ['legacy', 'name'])} ID: {user_id}")

                    # 2. Followers (Catching GraphQL layout issues or timeouts)
                    try:
                        print(f"[*] @{target_user} takipçileri çekiliyor...")
                        followers_res = s.followers([user_id])
                        if followers_res:
                            # Flatten or extract users
                            for item in followers_res:
                                u_res = get_nested(item, ["data", "user", "result"])
                                if u_res:
                                    followers_list.append(u_res)
                        print(f"  - {len(followers_list)} takipçi çekildi.")
                    except Exception as e:
                        print(f"  [-] Takipçiler çekilirken hata: {e}")

                    # 3. Following
                    try:
                        print(f"[*] @{target_user} takip edilenler çekiliyor...")
                        following_res = s.following([user_id])
                        if following_res:
                            for item in following_res:
                                u_res = get_nested(item, ["data", "user", "result"])
                                if u_res:
                                    following_list.append(u_res)
                        print(f"  - {len(following_list)} takip edilen çekildi.")
                    except Exception as e:
                        print(f"  [-] Takip edilenler çekilirken hata: {e}")

                    # 4. User Tweets
                    try:
                        print(f"[*] @{target_user} tweetleri çekiliyor...")
                        tweets_res = s.tweets([user_id])
                        if tweets_res:
                            for item in tweets_res:
                                t_res = get_nested(item, ["data", "user", "result", "timeline", "timeline", "instructions"])
                                # Just add raw dict if structure differs
                                tweets_list.append(item)
                        print(f"  - {len(tweets_list)} tweet çekildi.")
                    except Exception as e:
                        print(f"  [-] Tweetler çekilirken hata: {e}")

            # 5. Search
            try:
                print(f"[*] Search '{query}' araması yapılıyor...")
                search_client = Search(cookies=cookies)
                search_res = search_client.run([{"query": query, "category": "Top"}], limit=10)
                if search_res:
                    search_list = search_res
                print(f"  - {len(search_list)} arama sonucu bulundu.")
            except Exception as e:
                print(f"  [-] Arama yaparken hata: {e}")

        except Exception as e:
            error_msg = f"Hata Sınıfı: {e.__class__.__name__} | Detay: {str(e)}"
            print(f"\n[-] TWITTER-API-CLIENT ÇALIŞMA ZAMANI HATASI: {error_msg}")

    # Export to Excel
    create_excel_report(
        file_path="X_Scrapers_research/twitter-api-client/twitter_api_client_results.xlsx",
        profile=profile_data,
        followers=followers_list,
        following=following_list,
        tweets=tweets_list,
        search_tweets=search_list,
        error_message=error_msg
    )


if __name__ == "__main__":
    scrape_data()

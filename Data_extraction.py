import re
import humanize
from curl_cffi import requests
import json
import pydash as _
import pandas as pd
from pathlib import Path
from parsel import Selector
from datetime import datetime, timedelta
from deep_translator import GoogleTranslator
from concurrent.futures import ThreadPoolExecutor, as_completed

iheaders = {
    'accept': '*/*',
    'accept-language': 'en-US,en;q=0.9',
    'content-type': 'application/x-www-form-urlencoded',
    'origin': 'https://www.facebook.com',
    'priority': 'u=1, i',
    # 'referer': 'https://www.facebook.com/marketplace/item/649775867747264/?ref=category_feed&referral_code=null&referral_story_type=post&tracking=browse_serp%3Ae00aa729-8cb0-4b59-998d-c37f0cfbd0bc',
    'sec-ch-prefers-color-scheme': 'dark',
    'sec-ch-ua': '"Chromium";v="142", "Google Chrome";v="142", "Not_A Brand";v="99"',
    'sec-ch-ua-full-version-list': '"Chromium";v="142.0.7444.135", "Google Chrome";v="142.0.7444.135", "Not_A Brand";v="99.0.0.0"',
    'sec-ch-ua-mobile': '?0',
    'sec-ch-ua-model': '""',
    'sec-ch-ua-platform': '"Windows"',
    'sec-ch-ua-platform-version': '"19.0.0"',
    'sec-fetch-dest': 'empty',
    'sec-fetch-mode': 'cors',
    'sec-fetch-site': 'same-origin',
    'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36',
    'x-asbd-id': '359341',
    'x-fb-friendly-name': 'MarketplaceSellerProfileDialogQuery',
    'x-fb-lsd': 'YNHrAivLOXqUYPH3fQO5cu',
    'cookie': 'dpr=0.9375; datr=-UwUacr6PO4kC8d6roBytYlC; sb=-kwUaQ99rJutugk2vhFhWwBY; locale=en_US; c_user=61577334871909; fr=077Nmc6kj3k7poGag.AWdMerkvO-UqzjY-cpWVn88Vpg0XSUogHkE29FFUIaEA3ZgKZqM.BpFEz6..AAA.0.0.BpFE2d.AWeXA6b6s1UATAMYmre3PpqXIb0; xs=41%3AvlwKHfQ9uBPtnw%3A2%3A1762938270%3A-1%3A-1; wd=2048x384; presence=C%7B%22t3%22%3A%5B%5D%2C%22utc3%22%3A1762939585969%2C%22v%22%3A1%7D', }

headers = {
        'accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7',
        'accept-language': 'en-US,en;q=0.9',
        'cache-control': 'max-age=0',
        'dpr': '1',
        'priority': 'u=0, i',
        'sec-ch-prefers-color-scheme': 'dark',
        'sec-ch-ua': '"Google Chrome";v="141", "Not?A_Brand";v="8", "Chromium";v="141"',
        'sec-ch-ua-full-version-list': '"Google Chrome";v="141.0.7390.123", "Not?A_Brand";v="8.0.0.0", "Chromium";v="141.0.7390.123"',
        'sec-ch-ua-mobile': '?0',
        'sec-ch-ua-model': '""',
        'sec-ch-ua-platform': '"Windows"',
        'sec-ch-ua-platform-version': '"19.0.0"',
        'sec-fetch-dest': 'document',
        'sec-fetch-mode': 'navigate',
        'sec-fetch-site': 'same-origin',
        'sec-fetch-user': '?1',
        'upgrade-insecure-requests': '1',
        'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36',
        'viewport-width': '1919',
        'cookie': 'sb=Y5kEaTQ6HOgAf-PEcUaJC8Ku; ps_l=1; ps_n=1; datr=d-wFaSNzqn2Ncw8B_e4gQzxY; dpr=0.9375; locale=en_US; c_user=61577334871909; fr=1v7t9SftNVxRnDRGj.AWckOxm8_iKDHtMPlRlQt57qhR37TrRrWls0FpC8plcqNNuvxzc.BpFEmw..AAA.0.0.BpFEmw.AWcTodK-om4lJg_M-KvhyGk5Fjg; xs=25%3AA9ykK8OyYLcJwQ%3A2%3A1762929193%3A-1%3A-1%3A%3AAczHWpARTB-ir1K8p7ZvV52S-N0Kki_hqqao_MFiOA; presence=C%7B%22t3%22%3A%5B%5D%2C%22utc3%22%3A1762937267893%2C%22v%22%3A1%7D; wd=2048x533',
    }

final_result = []

df = pd.read_excel("facebook_seller_id_new.xlsx")

def drission(link):
    from DrissionPage import ChromiumPage
    bro = ChromiumPage()
    tab = bro.latest_tab
    tab.get(link)
    source = tab.html
    return source

def parse_relative_day(relative_str):
    try:
        # Convert to datetime
        dt = datetime.fromtimestamp(relative_str)
        # Get current time
        now = datetime.now()
        # Get relative time
        relative_time = humanize.naturaltime(now - dt)

        return relative_time
    except:
        return "N/A"

def parse_relative_time(relative_str):

    dt = datetime.fromtimestamp(int(relative_str))
    # match = re.match(r'(\d+)\s+weeks?\s+ago', relative_str.strip(), re.IGNORECASE)
    if dt:
        formatted = dt.strftime("%Y-%m-%dT%H:%M:%S")
        # past_date = datetime.now() - timedelta(weeks=weeks)
        return formatted
    else:
        raise ValueError("Unsupported time format. Expected something like '3 weeks ago'.")

def translator(text):
    return GoogleTranslator(source='ar', target='en').translate(text)
    # return GoogleTranslator(source='bn', target='en').translate(text)

def translator1(text1):
    from googletrans import Translator
    translator = Translator()
    result = translator.translate(text1, src='ar', dest='en')
    formated_text = result.text  # No parentheses here
    return formated_text

def process_row(row):

    fetch_link = row.get("Product Link")
    response = requests.get(fetch_link,
                            headers=headers,
                            impersonate="tor145",
                            timeout=200,
                            )

    my_selector = Selector(text=response.text)
    json_contain = my_selector.xpath('//script[contains(text(),"redacted_description")]//text()').get()
    image_list = my_selector.xpath('//link[@rel="preload"][@data-preloader="adp_MarketplacePDPC2CMediaViewerWithImagesQueryRelayPreloader_{N}"]/@href').getall()

    my_json = json.loads(json_contain)
    running_looping = True

    product_id = ""
    fetch_sellerID = ""

    for i, req in enumerate(my_json.get("require", [])):
        if running_looping == False:
            break
        # skip non-lists
        if not isinstance(req, list):
            continue

        # try to get something like require[i][3][0].__bbox.require
        outer_bbox = _.get(req, "[3][0].__bbox.require", [])
        if not outer_bbox:
            continue

        # iterate dynamically through __bbox.require[*][3][1]
        for j, inner_req in enumerate(outer_bbox):
            if running_looping == False:
                break
            inner_bbox = _.get(inner_req, "[3][1].__bbox.result.data.viewer.marketplace_product_details_page.target")
            if not inner_bbox:
                continue

            target = inner_bbox

            # once you have target, extract your data
            seller_id = _.get(target, "marketplace_listing_seller.user_id", "N/A")
            if seller_id == "N/A":
                seller_id = _.get(target, "story.actors[0].id", "N/A")
            fetch_sellerID = seller_id if seller_id != "N/A" else ""

            product_id = _.get(target, "id", "N/A")
            title = _.get(target, "base_marketplace_listing_title", "N/A")
            if title == "N/A":
                title = _.get(target, "marketplace_listing_title", "N/A")

            price = _.get(target, "listing_price.amount", "N/A")
            if price == "N/A":
                price = _.get(target, "listing_price.amount_with_offset", "N/A")

            creation_time = _.get(target, "creation_time", "N/A")
            try:
                listed_day = parse_relative_day(creation_time)
                listed_date = parse_relative_time(creation_time)
            except Exception:
                listed_date = "N/A"

            description = _.get(target, "redacted_description.text", "N/A")
            map_locationname_check = _.get(target, "location_text.text", "N/A")
            map_locationname = translator(map_locationname_check)

            latitude = _.get(target, "item_location.latitude", "N/A")
            longitude = _.get(target, "item_location.longitude", "N/A")
            running_looping = False


    variables = {
        "isCOBMOB": False,
        "isSelfProfile": False,
        "productID": product_id,
        "scale": 1,
        "sellerId": int(fetch_sellerID),
        "useContextualViewHeader": True
    }
    data = {
        'av': '61577334871909',
        '__aaid': '0',
        '__user': '61577334871909',
        '__a': '1',
        '__req': 'y',
        '__hs': '20404.HYP:comet_pkg.2.1...0',
        'dpr': '1',
        '__ccg': 'GOOD',
        '__rev': '1029763708',
        '__s': 'jcf98z:g4va3w:3wuuzt',
        '__hsi': '7571767816624828529',
        '__dyn': '7xeUjGU5a5Q1ryaxG4Vp41twWwIxu13wFG14yUJ3odE98K360CEboG0x8bo6u3y4o2Gwfi0LVEtwMw6ywMwto886C11wBz83WwgEcEhwGxu782lwv89kbxS1FwnE6a1awhUC7Udo5qfK0zEkxe2GewGwkUe9obrwh8lwUwgojUlDw-wUwxwjFovUaU3VwLyEbUGdG0HE88cA0z8c84q2ybwHwKG4UrwFg2fwxyo566k1FwgUjz89oeE-3WVU-4FqwIK6E4-mEbUaU2wwgo620XEaUcEK6Eqw',
        '__csr': 'g8cl1YwJ68jrliT7jin4hc98YRZPn9i4kyiFnaAW5WbjvRkysOEl98ytlb9ICWFRhZ4VKtBKJmVZqlT9TQFVprKiZHhGCSpQ9yeDA-m8UxeVpqpkiaFoCVnCEHg_GuVFVAGAWnyrAoOh6GHGGCHV8TiBzUObxm9yHAGiV8ByQFEgWAzqF9-6HyF8y4fgybyrUFy9VqmuibBKvh9EZ5zK8mEpnxam7Ku2C4Q8yoZx62amFk2ufwSwBiwMBz8K9yS6aCwhUjx2q3WdAx6m9yk2KuQEb846bAwwwzzUbUy2i8xeu5pU8US1PwJzUbWBAwpWCgiwUg7K1pw8-i7E8em1pwQy82hwBwCzoarwgo3rxa2-7kK0Go2DwxwZK2a2q3Ci1nzk0V9EfXgy2uFoy78hG1Rw9R2FFE6uBJ0hA1wwjU4u1swaOm1Jy87q0f9xK6Ehw0zvVEtg0cWQ5Q0Fo0mDw3UE1zo03pCw8a0pO0xoc98Rw2yWxl0dW0QpDg7m0vx02sC0pGmawjo7e0eJw3fEcEqe15w-ws80PR01y-15wZwgi021E5K0aRw2vE4a08Dw1qO05jk0mKm0dt80sq0iy1Bw2oolwCw1xa07FEf60mO9yk3S06nU983Og3kg11E0A209qxK',
        '__hsdp': 'gz2yawm34i6Sh9A68mwwh8GVAy4A9agEwgsGiEy2q49gOFx22siO41ihGxQox4y8AyExkizPFW2QQsANf7EL3aao8Swz2lx4jd2cr4Rsa42W3YP96NYzaAoVyCOBBb8-fyt2rjAQy5FCjTjexNmwErZ1hKmWjC8GxlEEmh2qxKFBech24XcjhmG4li3ZSAxWA32DgQGMwg8EggQsQAjebqqlp9OBjcyErv9TpqozowyKgwXBwDqxB7Wxum8riBF6iEXBpq7KjyDiDxyud8HBEExbcxGN5oCqbN8g41aiaS8zqKba9Ku5sAipvy8R1i5eB53UkgGgUkzEapp9AdxqbKcmy1GdIgAmaxwwnG1qGaIXCkEJ0Ay8co4u8ah58qK5bhAmm3G4U6t0ZwhocEkwh8qBAwlrK2m13xajwjGgtoZb9wGyQdwMwh8dU20wCw6jwQwhE2ae2i760_83lwmo4q8wtoS7EbiAguwRzU521IVGyUK586q2p0aG0xoG0REG0g60xU7y1awywdy1_w4zwaW0QE6K0UUfo1lEixC06ZU2RwjoeE0Ca3C0Qovwcmu6U2RwEwj82Vw4-wqUc86C1iwcG0bow5Mwt8O0l20wU16o2Zwk89o3qwpE0Fy7E2txe17U0CaE3Awio',
        '__hblp': '0mo8U7u1DwQw4jzUR6Kcg461rwcqUbocE3zw8Sq0O8C3aq10wbi1uwxxy4Uf8iDxm4HK2WdwuUpw-wgolxG7E7K2m0Toy4e9UkwqEswhQ3S1UwmoqwnKuE9o425-26327U-10zWwJwh8W2y9wtEa83NCwai222S5KiEeU5e0iS4U3lwkUjwUz87-1chQ7E2mw9Cby824waK0xo6y1Uw23o4G2aq1vCwlEjwq8mw43x-1Lx-7E5m2i2G2O2m260gu3S0ZUqz8dE0Ey1bwAwgE1jE0yS2u12wa2584S3G0OE9o1so12Uvwa90FxK0AE8Jo8Wwio2yxq1bwfa1HwMwqoC18wvoaU88eo6O0EE2XwaC2y1TwBwda685KcwcC0xEpwqo16o7K11wk89odE2zwpE5W08VxW5E6u7Ejw258dopwhUvwxxy0zbwhopxuby8560TXw',
        '__sjsp': 'gz2yawm34i6Sh9A68mwwh8GVAy4A9agEwgsGiEy2q49gLGogANQiO41ihGyYQQG4d8yh6y6AEYWuD27d79epthybOhkiyC2dE8POiS4hab2cr4Rsa42W3YN7kl7O2A8apVJziOfzUCczuO1alCAA6Bos-EkrzoEyG1IqxhCK9zo2uzi0rQbwida9oXwJjwDxum9AgjiGfhG7K4kWDxyueqK5kGpxp9Gwm8R1Sc89K1hxm6oBzU88vwUByQ3idWxS0LWyHeUpg2DybyO2UkACgK0cvF0po',
        '__comet_req': '15',
        'fb_dtsg': 'NAftne2q4FW3afkne0f8kYSm2u2IUsBhAlBocWrDVG-HMfIQYnxskGw:41:1762938270',
        'jazoest': '25564',
        'lsd': 'YNHrAivLOXqUYPH3fQO5cu',
        '__spin_r': '1029763708',
        '__spin_b': 'trunk',
        '__spin_t': '1762939574',
        '__crn': 'comet.fbweb.CometMarketplaceHoistedPermalinkRoute',
        'fb_api_caller_class': 'RelayModern',
        'fb_api_req_friendly_name': 'MarketplaceSellerProfileDialogQuery',
        'server_timestamps': 'true',
        'variables': json.dumps(variables),
        'doc_id': '25141261178837803',
    }
    price_response = requests.post('https://www.facebook.com/api/graphql/',
                                   headers=iheaders,
                                   data=data,
                                   impersonate="chrome120",
                                   )

    if _.get(price_response.json(),"data.user.secondaryActions[1].client_handler.profile_action.profile_owner.id","N/A"):
        seller_id = _.get(price_response.json(),"data.user.secondaryActions[1].client_handler.profile_action.profile_owner.id","N/A")
        seller_url = _.get(price_response.json(),"data.user.primaryActions[0].client_handler.profile_action.uri","N/A")
        if seller_id == "N/A":
            seller_id = _.get(my_json,"require[0][3][0].__bbox.require[3][3][1].__bbox.result.data.viewer.marketplace_product_details_page.target.marketplace_listing_seller.id", "N/A")
            seller_url = f"https://www.facebook.com/marketplace/profile/{seller_id}/"
        seller_name = _.get(price_response.json(),"data.user.secondaryActions[1].client_handler.profile_action.profile_owner.name","N/A")
        if seller_name == "N/A":
            seller_name = _.get(my_json,"require[0][3][0].__bbox.require[3][3][1].__bbox.result.data.viewer.marketplace_product_details_page.target.marketplace_listing_seller.name","N/A")
        seller_email = "N/A"
        seller_contact_number = "N/A"
        seller_active_listing = _.get(price_response.json(),'data.user.marketplace_inventory_count',"N/A")
        seller_follwer_count = "N/A"
        seller_location = "N/A"
        checked_join_data = _.get(price_response.json(),'data.user.registration_time',"N/A")
        if checked_join_data != "N/A":
            formatted_time = datetime.utcfromtimestamp(checked_join_data).strftime("%Y-%m-%dT%H:%M:%S")
            seller_joined_date = formatted_time
        else:
            seller_joined_date = "N/A"
    else:
        seller_url = "N/A"
        seller_name = "N/A"
        seller_email = "N/A"
        seller_contact_number = "N/A"
        seller_active_listing = "N/A"
        seller_follwer_count = "N/A"
        seller_location = "N/A"
        seller_joined_date = "N/A"

    item = {
        "product_url" : fetch_link,
        "product_id" : product_id,
        "title" : title,
        "price" : price,
        "listed_day" : listed_day,
        "listed_date" : listed_date,
        "location_name" : map_locationname,
        "description" : description,
        "map_locationname" : map_locationname,
        "convert_location_name" : map_locationname_check,
        "latitude" : latitude,
        "longitude" : longitude,
        "image_list" : " | ".join(image_list),
        "seller_url" : seller_url,
        "seller_id" : seller_id,
        "seller_name" : seller_name,
        "seller_email" : seller_email,
        "seller_contact_number" : seller_contact_number,
        "seller_active_listing" : seller_active_listing,
        "seller_follwer_count" : seller_follwer_count,
        "seller_location" : seller_location,
        "seller_joined_date" : seller_joined_date,
    }
    final_result.append(item)
    print("appended : ",item)


if __name__ == '__main__':
    MAX_THREADS = 3
    with ThreadPoolExecutor(max_workers=MAX_THREADS) as executor:
        futures = [executor.submit(process_row, row) for _, row in df.iterrows()]

if final_result:
    print(final_result)
    OUTPUT_FILE = "facebook_sample_new.xlsx"
    df = pd.DataFrame(final_result)
    df.to_excel(OUTPUT_FILE, index=False)
    print(f"📁 Excel saved: {OUTPUT_FILE} with {len(final_result)} items.")
else:
    print("❌ No menu items found to save.")

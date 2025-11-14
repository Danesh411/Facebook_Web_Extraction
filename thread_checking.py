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
        # 'cookie': '',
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

def process_row(url):

    while True:
        # fetch_link = row.get("Product Link")
        response = requests.get(url,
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
                if seller_id:
                    print("data available")
                    running_looping = False
                else:
                    print("not data available")

if __name__ == '__main__':
    MAX_THREADS = 3
    urls = ["https://www.facebook.com/marketplace/item/732530979695085/?ref=category_feed&referral_code=null&referral_story_type=post&tracking=browse_serp%3A408120dc-32d9-4fc4-8673-6abf10581f22&__tn__=!%3AD"] * 10000
    with ThreadPoolExecutor(max_workers=10) as executor:
        executor.map(process_row, urls)

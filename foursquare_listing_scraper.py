import logging
import os
import random
import re
import time
from datetime import datetime
from urllib.parse import urlparse, parse_qsl
import pandas as pd
import requests

logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')


class foursquare_listing_scraper:
    def __init__(self):
        root = os.path.dirname(os.path.abspath(__file__))
        self.output = os.path.join(root, 'output')
        os.makedirs(self.output, exist_ok=True)

        self.user_agent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/157.0.0.0 Safari/537.36"
        self.headers = {
            'accept': 'application/json, text/plain, */*',
            'accept-language': 'en-US,en;q=0.9,bn;q=0.8,de;q=0.7',
            'origin': 'https://business.foursquare.com',
            'priority': 'u=1, i',
            'referer': 'https://business.foursquare.com/',
            'sec-ch-ua': '"Not-A.Brand";v="99", "Google Chrome";v="157", "Chromium";v="157"',
            'sec-ch-ua-mobile': '?0',
            'sec-ch-ua-platform': '"Windows"',
            'sec-fetch-dest': 'empty',
            'sec-fetch-mode': 'cors',
            'sec-fetch-site': 'same-site',
            'user-agent': self.user_agent
        }
        self.column_mapping = {
            "company_name": "Business name",
            "phone": "Business phone number",
            "full_address": "Complete address",
            "website": "Website",
            "city": "City",
            "state": "State",
            "map_url": "Source URL"
        }

        # Safely load proxies if the file exists
        proxy_file = os.path.join(root, "proxies.txt")
        if os.path.exists(proxy_file):
            with open(proxy_file, encoding="utf-8") as f:
                self.all_working_proxies = [
                    i.strip() for i in f.read().splitlines()
                    if i.strip() and i.strip().startswith("http")
                ]
        else:
            self.all_working_proxies = []
            logging.warning("proxies.txt not found. Proceeding without proxies.")

        env = dict(os.environ)
        if env.get('JENKINS_URL'):
            urls = env.get("Input_urls")
            if urls:
                urls = [i.strip() for i in urls.splitlines() if i.strip()]
                logging.info(f"Total input urls found: {len(urls)}")
            else:
                raise Exception("No input urls found")
        else:
            # temp use
            # urls = ["https://business.foursquare.com/?q=cafes&location=United+States&lat=39.76&lng=-98.5"]
            urls = [input("Please enter the BBB URL you would like to scrape: ")]

        self.queries = urls
        self.main_records = []
        self.wsid = None
        self.start_process()

    def start_process(self):
        if not self.queries:
            raise Exception("Please enter valid url")
        wsid = self.get_wsid(self.queries[0])
        if wsid:
            self.wsid = wsid
        for ind, query in enumerate(self.queries, start=1):
            logging.info(f"Currently running {ind}/{len(self.queries)} || Query: {query}")
            records = self.search_places(query)
            self.main_records.extend(records)

        if self.main_records:
            main_df = pd.DataFrame(self.main_records)
            main_df.rename(columns=self.column_mapping, inplace=True)

            final_df = main_df[list(self.column_mapping.values())].copy()
            final_df['Collection date'] = datetime.now().date()

            output_path = os.path.join(self.output, 'foursquare_business_listing_results.xlsx')
            final_df.to_excel(output_path, index=False)
            logging.info(f"Saved {len(final_df)} records to {output_path}")
        else:
            logging.warning("No records collected.")

    def search_places(self, Url: str, retry=10):
        url_query = dict(parse_qsl(urlparse(Url).query))
        lat = url_query.get('lat')
        lng = url_query.get('lng')
        query = url_query.get('q')
        params = {"limit": 50, "fields": "fsq_place_id,name,location,tel,website,longitude,latitude,store_id",
                  "wsid": self.wsid, "query": query, "ll": f"{lat},{lng}"}
        headers = self.headers.copy()
        main_records = []

        url = "https://app.foursquare.com/go/business_listings/search"
        for i in range(retry):
            proxy_dict = None
            if self.all_working_proxies:
                proxy = random.choice(self.all_working_proxies)
                proxy_dict = {"https": proxy, "http": proxy}

            try:
                response = requests.get(url, headers=headers, params=params, proxies=proxy_dict, timeout=10)
                if response.status_code == 200:
                    main_records += self.listing_parser(response.json())
                    break
                elif response.status_code == 403:
                    self.wsid = self.get_wsid(url)
                else:
                    logging.warning(f"Retrying - {i + 1}. Status code: {response.status_code}")
            except Exception:
                logging.error(f"Retrying - {i + 1}. Error during request with proxy {proxy_dict}", exc_info=True)

        return main_records

    @staticmethod
    def listing_parser(data: dict) -> list[dict]:
        records = []

        for item in data.get("results", []):
            location = item.get("location", {})
            place_id = item.get("fsq_place_id")

            # Map raw JSON keys to your internal field names
            raw_fields = {
                "company_name": item.get("name"),
                "phone": item.get("tel"),
                "full_address": location.get("formatted_address"),
                "website": item.get("website"),  # None in this payload
                "city": location.get("locality"),
                "state": location.get("region"),
                "map_url": (f"https://foursquare.com/v/{place_id}" if place_id else None),
            }
            records.append(raw_fields)
        logging.info(f"Records found: {len(records)}")
        return records

    def reverse_geocoding_nominatim(self, latitude, longitude):
        url = "https://nominatim.openstreetmap.org/reverse.php"
        params = {
            "lat": latitude,
            "lon": longitude,
            "format": "jsonv2",
            "accept-language": "en"
        }

        headers = {
            'referer': f'https://nominatim.openstreetmap.org/ui/reverse.html?lat={latitude}&lon={longitude}',
            'user-agent': self.user_agent,
            'Accept': 'application/json'
        }

        for i in range(5):
            try:
                proxy_dict = None
                if self.all_working_proxies:
                    proxy = random.choice(self.all_working_proxies)
                    proxy_dict = {"https": proxy, "http": proxy}
                res = requests.get(url=url, params=params, headers=headers, proxies=proxy_dict, timeout=30)
                if res.status_code == 200:
                    return res.json()
                elif res.status_code == 429:
                    logging.warning(f"Nominatim rate limit hit. Sleeping 5s... (Attempt {i + 1})")
                    time.sleep(5)
                else:
                    logging.error(f"Nominatim bad status {res.status_code} - Retrying ({i + 1}/5)")
            except Exception:
                logging.error(f"Error calling Nominatim - Retrying ({i + 1}/5)", exc_info=True)

        return None

    def get_wsid(self, Url):
        headers = {
            'accept': 'application/json, text/plain, */*',
            'accept-language': 'en-US,en;q=0.9,bn;q=0.8,de;q=0.7',
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/157.0.0.0 Safari/537.36'
        }
        for i in range(5):
            response = requests.get(Url, headers=headers)
            if response.status_code == 200:
                return self.extract_wsid(response.text)
            else:
                logging.error(f"Retrying ({i + 1}) Unable to get correct response {response.status_code}")
        return None

    @staticmethod
    def extract_wsid(Page_source):
        match = re.search(r'"WSID"\s*:\s*"([^"]+)"', Page_source)
        if match:
            raw_wsid = match.group(1)
            # Optional: URL-decode '%3A%3A' into '::' if your next request requires it
            # decoded_wsid = unquote(raw_wsid)
            # print("Raw:", raw_wsid)  # DB0EZQUOG2F1G2DRLYUDEW3V5FSIDO%3A%3A1795110418
            # print("Decoded:", decoded_wsid)  # DB0EZQUOG2F1G2DRLYUDEW3V5FSIDO::1795110418
            return raw_wsid
        else:
            return None


if __name__ == '__main__':
    foursquare_listing_scraper()

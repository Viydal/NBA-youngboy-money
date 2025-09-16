import requests
import csv
from bs4 import BeautifulSoup
import re
import os
from openpyxl import Workbook
import time
import random

if __name__ == "__main__":
    headers = {
        'User-Agent': 'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
        'Accept-Language': 'en-US,en;q=0.5',
        'Accept-Encoding': 'gzip, deflate',
        'Connection': 'keep-alive',
        'Referer': 'https://google.com/'
    }

    years = [2012, 2013, 2014, 2015, 2016, 2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025]
    teams = ["ATL", "BOS", "BRK", "CHA", "CHI", "CHO", "CLE", "DAL", "DEN", "DET", "GSW", "HOU", "IND", "LAC", "LAL", "MEM", "MIA", "MIL", "MIN", "NOH", "NOP", "NYK", "OKC", "ORL", "PHI", "PHO", "POR", "SAC", "SAS", "TOR", "UTA", "WAS"]
    
    os.makedirs("nationalities", exist_ok=True)
    os.makedirs("nationalities/csv", exist_ok=True)
    os.makedirs("nationalities/xlsx", exist_ok=True)
    
    for i, year in enumerate(years):
        names = []
        nationalities = []
        colleges = []

        for j, team in enumerate(teams):
            url = rf"https://www.basketball-reference.com/teams/{team}/{year}.html"
            print(f"attempting to scrape {url}\n")

            response = requests.get(url, headers=headers)
            if (response.status_code != 200):
                print(f"unable to connect to url (error code {response.status_code})\n")
                if response.status_code == 429:
                    retry_after = response.headers.get('Retry-After')
                    print(f"rate limited. waiting {retry_after} seconds...\n")
                elif response.status_code == 404:
                    print(f"url: {url} does not exist\n")
                    continue
                exit(-1)

            soup = BeautifulSoup(response.content, 'html.parser')

            nameTags = soup.find_all('td', {"data-stat": "player"})
            for nameTag in nameTags:
                playerName = nameTag.text.strip()
                names.append(playerName)

            print(names)

            nationalityTags = soup.find_all('td', {"data-stat": "flag"})
            for nationality in nationalityTags:
                nationality = nationality.text.split()[-1]
                nationalities.append(nationality)

            print(nationalities)

            collegeTags = soup.find_all('td', {'data-stat': 'college'})
            for college in collegeTags:
                if college.text == "":
                    colleges.append(0)
                    continue
                colleges.append(college.text.split(',')[-1])

            print(colleges)

            if (len(nationalities) != len(names) or len(nationalities) != len(colleges)):
                print("invalid match - something went wrong\n")
                exit(-1)
            
            print(f"====== information gathering for {team} in year {year} successful - {j + 1} / {len(teams)} ======\n")
            
            sleepTime = random.randint(3, 5)
            time.sleep(sleepTime)

        # saving in csv format
        with open(f"nationalities/csv/{year}.csv", 'w', newline='') as csvFile:
            writer = csv.writer(csvFile)
            writer.writerow(names)
            writer.writerow(nationalities)
            writer.writerow(colleges)
        
        # saving in xlsx format
        wb = Workbook()
        ws = wb.active

        for i in range(len(names)):
            ws.append([names[i], nationalities[i], colleges[i]])

        wb.save(f"nationalities/xlsx/{year}.xlsx")

        print(f"====== storing complete ======\n")
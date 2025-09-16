import requests
import csv
from bs4 import BeautifulSoup
import re
import os
from openpyxl import Workbook

if __name__ == "__main__":
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
    }

    years = [2011, 2012, 2013, 2014, 2015, 2016, 2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024]
    for year in years:
        url = rf"https://www.spotrac.com/nba/rankings/player/_/year/{year}/sort/cash_total"
        print(f"attempting to scrape {url}\n")

        response = requests.get(url, headers=headers)
        if (response.status_code != 200):
            print(f"unable to connect to url (error code {response.status_code})\n")
            exit(-1)

        soup = BeautifulSoup(response.text, 'html.parser')
        nameTags = soup.find_all('a', class_='link')
        names = []
        for nameTag in nameTags:
            playerName = nameTag.text.strip()
            if (len(playerName) > 3):
                names.append(playerName)

        # print(names)

        prices = []
        priceTags = soup.find_all('span', class_='medium')
        for priceTag in priceTags:
            price = priceTag.text.strip()
            if (len(price) > 2):
                # clean the dirty money like we in the mafia
                price = price.replace("$","")
                price = price.replace(",","")
                prices.append(price)
        
        # print(prices)

        if (len(prices) != len(names)):
            print("invalid match - something went wrong\n")
            exit(-1)
        else:
            print(f"====== information gathering for year {year} successful ======\n")
        
        print(f"====== storing information in {year}.csv and {year}.xlsx ======\n")

        os.makedirs("salaries", exist_ok=True)
        os.makedirs("salaries/csv", exist_ok=True)
        os.makedirs("salaries/xlsx", exist_ok=True)

        # saving in csv format
        with open(f"salaries/csv/{year}.csv", 'w', newline='') as csvFile:
            writer = csv.writer(csvFile)
            writer.writerow(names)
            writer.writerow(prices)
        
        # saving in xlsx format ;)
        wb = Workbook()
        ws = wb.active

        for i in range(len(names)):
            ws.append([names[i], prices[i]])

        wb.save(f"salaries/xlsx/{year}.xlsx")

        print(f"====== storing complete ======\n")
    
    print(f"====== SCRAPING COMPLETE ======\n")
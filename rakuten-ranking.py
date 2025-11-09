import requests
from bs4 import BeautifulSoup
import pandas as pd
import datetime

category_link=[]
category_data=[]
category_sheetname=[]

base_url="https://event.rakuten.co.jp"
url=requests.get("https://event.rakuten.co.jp/furusato/?l-id=furusato_pc_sub_headmenu_tab_top")
soup=BeautifulSoup(url.text,"lxml")
rankings_container=soup.find("section",attrs={"id": "aside-ranking"})
rankings_link=rankings_container.find_all("a")

for ranking in rankings_link:
    if (ranking.get("href")):
        category_link.append(ranking.get("href"))
        category_sheetname.append(ranking.text)

for index, link in enumerate(category_link):
    product_link=[]
    product_data=[]
    
    if ("https" in link):
        category_url=requests.get(link)
    else:
        category_url=requests.get(base_url + link)

    category_soup=BeautifulSoup(category_url.text,"lxml")
    product=category_soup.find_all("div",class_="ri-item__textBox")
    for item in product:
        links=item.find("a").get("href")
        product_link.append(links)

    for detail_link in product_link:
        detail_url=requests.get(detail_link)
        detail_soup=BeautifulSoup(detail_url.text,"lxml")
        detail_product=detail_soup.find("span",class_="normal_reserve_item_name")
        
        try:
            product_name=detail_product.find("b").text
        except:
            None
        
        ranking_data = {"Product Name": product_name}
        product_data.append(ranking_data)
    
    category_data.append(product_data)
    print(f"Data successfully scraped and saved to sheet '{category_sheetname[index]}'.")

today = format(datetime.date.today(), '%Y%m%d')
excel_file = f"rakuten_ranking_{today}.xlsx" 
with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
        for index, category_df in enumerate(category_data):
            pd.DataFrame(category_df).to_excel(writer, sheet_name=category_sheetname[index], index=False)
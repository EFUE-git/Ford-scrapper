import requests
from bs4 import BeautifulSoup
import json
import pandas as pd
import threading

file_path = 'Part Numbers.xlsx'
df = pd.read_excel(file_path)
first_column = df.iloc[:, 0]
part_numbers = first_column.tolist()[0:15]
#part_numbers = ['at4z6m280b', '7t4z8590a' , '4l3z9d289bf' , 'fb5z7804459aa' , 'gl3z19j242a' , 'kr3z7a543a' , 'f2uz7a214ca' , '3c3z9c273aa' , 'ej5z7863389ab' , 'w500013s439', 'de9z7462901aa']


headers = {
    'Accept': '*/*',
    'Accept-Language': 'en-US,en;q=0.9,ur;q=0.8',
    'Connection': 'keep-alive',
    'Content-Type': 'application/json',
    # 'Cookie': 'GuidNew=47e27db4-e915-4caf-8686-c3c157c49f8c; CartTotal=0; _gid=GA1.2.1696022408.1714816300; _gat_gtag_UA_20478808_1=1; _ga=GA1.1.1348261945.1714816300; _ga_WH532YG1BQ=GS1.1.1714816300.1.1.1714818694.0.0.0',
    'If-Modified-Since': '0',
    'Referer': 'https://www.fordpartsgiant.com/',
    'Sec-Fetch-Dest': 'empty',
    'Sec-Fetch-Mode': 'cors',
    'Sec-Fetch-Site': 'same-origin',
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
    'accessToken': '',
    'currentHost': 'www.fordpartsgiant.com',
    'currentUrl': 'https://www.fordpartsgiant.com/',
    'guid': '47e27db4-e915-4caf-8686-c3c157c49f8c',
    'logkey': '171481869439285.85872234013674',
    'sec-ch-ua': '"Chromium";v="124", "Google Chrome";v="124", "Not-A.Brand";v="99"',
    'sec-ch-ua-mobile': '?0',
    'sec-ch-ua-platform': '"Windows"',
    'site': 'FPG',
}



parent_url = "https://www.fordpartsgiant.com"
# part_numbers = ['ej7z16103b', 'bl3z19980v' , '4l3z9d289bf' , 'fb5z7804459aa' , 'gl3z19j242a' , 'kr3z7a543a' , 'f2uz7a214ca' , '3c3z9c273aa' , 'ej5z7863389ab' , 'w500013s439', 'de9z7462901aa' , 'fodz3e715a' , 'fr3z5a242e' , 'w713946s440' , 'fl3z14d189a' , 'e5tz16138c' , 'jr3z4r602x' , 'f2tz6750a' , 'fr3z17d743dcptm' , 'hc3z3b239b' , 'g1ez17808a' , 'lc3z9030c' , '7l1z4635a']
# print(len(part_numbers))

rows = []

for part in part_numbers:
    

    row = {} #dict to hold data for each row
    
    row['Part Number'] = part
    params = {
        'searchText': f'{part}',
        'isConflict': 'false',
    }
    
    response = requests.get('https://www.fordpartsgiant.com/api/search/search-words', params=params , headers=headers)

    print(part , response.status_code)
    # print(response.content)

    url_json = json.loads(response.content)
    try:
        url = url_json['data']['redirectUrl']
        if url == "":
            print(url , part , "part not found")
            # not _present file 
            continue
        url = parent_url + url
        row['Product Link'] = url
        print(url)
    except Exception as e:
        # 
        # print('\n' , e)
        print(part , "redirect url not found" , e) 
        continue

    # print(url)
    try: 
        response = requests.get(url)
        
    except Exception as e:
        print(part, 'response error' , e)
        # error file
        continue

    # print(response.status_code)



    soup = BeautifulSoup(response.content , 'lxml')
    try:
        part_title = soup.find( 'h1', {'class' , 'pn-detail-h1'}).get_text(strip=True , separator=' ')
    except Exception as e:
        print(part , 'Title not found , exception :',e)
        pass
    # print(part_title)
    
    row['Part Title'] = part_title
    try:
        prod_desc_1 = soup.find('p' , {'class' , 'pn-detail-sub-desc'}).text.strip()
        row['Product Description_1'] = prod_desc_1

    except Exception as e:
        print(part , 'prod_desc_1 not found , exception :',e)
        pass
        # pass
    
    
    # print(prod_desc_1)
    try:
        info_table = soup.find('ul' , {'class' , 'pn-detail-list'})

        info_headers = [header.text.strip() for header in info_table.find_all('span')]
        info_values = [value.text.strip() for value in info_table.find_all('div')]

        # adding the info_table data to row
        for i, header in enumerate(info_headers):
            row[f'{header}'] = info_values[i]
    except Exception as e:
        print(part , "Error in info_table  : ",e)
        pass
        
    try:
        # //ul[@class = "pn-tab"]//table[@class = "pn-spec-list"]//tr
        # specs_table = soup.find('ul' , {'class' : 'pn-tab'})
        # print(specs_table)

        specs_headers = []
        specs_values = []

        for i , element in enumerate(soup.find('table' , {'class' : 'pn-spec-list'}).find_all('tr')):

            specs = element.find_all('td')
            # print(specs)
            
            if i == ( len(soup.find('table' , {'class' : 'pn-spec-list'}).find_all('tr')) - 1 ):
                continue
            
            else:
                specs_headers.append(specs[0].text.strip())
                specs_values.append(specs[1].text.strip())
                
            # specs_headers = [header[0].text.strip() for header in element.find_all('td')]
            # specs_values = [value[1].text.strip() for value in element.find_all('td')]

        # adding the specs_table data to row
        for i, header in enumerate(specs_headers):
            row[f'{header}'] = specs_values[i]
    
    except Exception as e:
        print(part , "Error in specs_table : ",e)
        pass     

    try:   
        # warning tag
        warn_tag = soup.find('div' , {'class' : 'pn-ca-warning part-number-ca'})
        
        warn_head = warn_tag.b.text.strip()
        warn_value = warn_tag.contents[1].text.strip()

        row[warn_head] = warn_value
    
    except Exception as e:
        print(part , "warning_tag : ",e)
        pass        
    

    try:
        # //ul[@class = "pn-tab"]//table[@class = "fit-vehicle-list-table"]
        fitment_table = soup.find('table' , {'class' , 'fit-vehicle-list-table'})

        fitment_headers = [header.text.strip() for header in fitment_table.thead.find_all('th')]
        # print(fitment_headers)

        # fitment_values = fitment_table.tbody.find_all('tr')
        fitment_values = []

        for i , element in enumerate( fitment_table.tbody.find_all('tr') ):
            for j , value in enumerate(element.find_all('td')) :
                if i == 0:
                    fitment_values.append(value.text.strip())
                else:
                    fitment_values[j] += ' ; ' + value.text.strip()
        
            # print(elements)
            # print()


        # adding the fitment table data to row
        for i, header in enumerate(fitment_headers):
            row[f'{header}'] = fitment_values[i]
    
    except AttributeError:
        print(part ,"No fitment_table found")

    except Exception as e:
        print(part , "fitment_table error : ",e)
        pass
    
    try:
        # images
        imgs_links = [ img['src'] for img in soup.find('div' , {'class' : 'ab-carousel-list'}).find_all('img') ]
        imgs_links = [parent_url+img for img in imgs_links]
        
        # adding the image data to row
        for i, img in enumerate(imgs_links):
            row[f'Image Link_{i+1}'] = imgs_links[i]


    except AttributeError:
        print(part ,"No images found")

        # img = default_img
    except Exception as e:
        print(part , "Imgs errors : ",e)
        pass        


    rows.append(row)


# Create a Pandas dataframe
df = pd.DataFrame(rows)
df =df.astype(str)
df.replace('nan', '', inplace=True)

df.to_excel('products_data.xlsx' , index=False)



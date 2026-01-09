# -*- coding: utf-8 -*-
"""
Created on Wed Apr 21 09:19:55 2021

@author: 00803351
"""

import requests
from bs4 import BeautifulSoup
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
import pandas as pd
import win32com.client as win32

def twse():
    # 建議：User-Agent 保持更新，目前的版本有點舊
    user_agent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
    
    # 修正後的 headers
    cookie_str = 'jcsession=jHttpSession@4e078e96; _ga=GA1.3.71140432.1606433137; _gid=GA1.3.2008297606.1618876669; newmops2=selfObj%3DtagCon1%7Cco_id%3D5425%7Cyear%3D109%7C'
    
    headers = { 
        'User-Agent': user_agent,
        'Cookie': cookie_str  # 這裡修正了拼字
    }  
    
    try:
        response = requests.get('https://mopsov.twse.com.tw/mops/web/t05sr01_1', headers=headers, timeout=10, verify=False)
        response.raise_for_status() # 檢查請求是否成功 (200 OK)
        return response.text
    except requests.exceptions.RequestException as e:
        return f"連線錯誤: {e}"

def process_twse_csv(file_path):
    try:
        df = pd.read_csv(file_path, encoding='utf-8-sig')
        email_to_stocks = {}
        for email in df.columns:
            # 確保代號存成字串清單
            stocks = df[email].dropna().astype(str).tolist()
            email_to_stocks[email] = stocks
        return email_to_stocks
    except Exception as e:
        print(f"讀取 CSV 錯誤: {e}")
        return None

def send_outlook_email(receiver_email, subject, body):
    try:
        outlook = win32.Dispatch('outlook.application')
        mail = outlook.CreateItem(0)
        mail.To = receiver_email
        mail.Subject = subject
        mail.Body = body
        mail.Send()
        print(f"郵件成功寄送至: {receiver_email}")
    except Exception as e:
        print(f"郵件發送失敗 ({receiver_email}): {e}")

# --- 執行流程 ---

file_path = r'\\cxlsvr173\Bloomberg-證券投資部\SlovenijaQQQ\998.子瑋\TWSE_重訊.csv'
config = process_twse_csv(file_path)

if config:
    # 1. 先爬取網頁資料（只執行一次）
    html_data = twse()
    
    all_codes = []    # 儲存所有公告代號
    all_messages = [] # 儲存所有公告內容
    
    if "連線錯誤" not in html_data:
        soup = BeautifulSoup(html_data, 'html.parser')
        tds = soup.find_all('td')
        
        temp_row = []
        for td in tds:
            val = td.get_text(strip=True)
            if val:
                # 判斷是否為公司代號 (純數字且長度 >= 4)
                if val.isdigit() and len(val) >= 4:
                    if temp_row:
                        all_codes.append(temp_row[0])
                        all_messages.append(" ".join(temp_row))
                    temp_row = []
                temp_row.append(val)
        
        # 處理最後一筆
        if temp_row:
            all_codes.append(temp_row[0])
            all_messages.append(" ".join(temp_row))

    # 2. 針對每個 Email 分發對應的訊息
    for email, target_stocks in config.items():
        print(f"\n正在比對信箱: {email}")
        user_news = []
        
        # 將 CSV 抓到的該用戶清單轉為 set 加快搜尋速度
        target_set = set(target_stocks)
        
        for i in range(len(all_codes)):
            if all_codes[i] in target_set:
                user_news.append(all_messages[i])
                print(f"符合公司: {all_codes[i]}")
        
        # 3. 如果該用戶有符合的訊息，則寄信
        if user_news:
            body_text = "您好，今日追蹤之公司重大訊息如下：\n\n" + "\n\n".join(user_news)
            send_outlook_email(email, "【自動通知】今日關注重訊摘要", body_text)
        else:
            body_text = "oops今天沒有喔QAQ\n\n" + "\n\n".join(user_news)
            send_outlook_email(email, "【自動通知】今日關注重訊摘要(今天沒有QQ)", body_text)
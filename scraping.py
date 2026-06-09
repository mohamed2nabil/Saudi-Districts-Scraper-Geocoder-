import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import re
import arabic_reshaper
from bidi.algorithm import get_display
from geopy.geocoders import Nominatim

# دالة مخصصة لطباعة العربي بشكل صحيح في الـ Terminal
def print_arabic(text):
    reshaped_text = arabic_reshaper.reshape(text)
    bidi_text = get_display(reshaped_text)
    print(bidi_text)

# إعدادات الطلب
headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
}

districts_data = []
page = 0

print_arabic("--- بدء عملية السحب من الموقع ---")

# 1. سحب البيانات من جميع الصفحات
while True:
    print_arabic(f"جاري سحب الصفحة رقم: {page}...")
    url = f"https://ashabakah.com/gis/web/en/sa/districts?title=&page={page}"
    
    try:
        response = requests.get(url, headers=headers)
        soup = BeautifulSoup(response.text, 'html.parser')
        table_body = soup.select_one('.view-content table tbody')
        
        # لو مفيش جدول أو مفيش صفوف، نوقف الـ Loop (معناها إننا وصلنا لآخر صفحة)
        if not table_body:
            break
            
        rows = table_body.find_all('tr')
        if len(rows) == 0:
            break
            
        for row in rows:
            cols = row.find_all('td')
            if len(cols) >= 3:
                raw_district = cols[0].get_text(strip=True)
                # إزالة الأرقام والنقاط من بداية اسم الحي (مثل: "1. البطالية" تصبح "البطالية")
                district = re.sub(r'^\d+[\.\-]?\s*', '', raw_district)
                
                city = cols[1].get_text(strip=True)
                region = cols[2].get_text(strip=True)
                
                districts_data.append({
                    "الحي": district,
                    "المدينة": city,
                    "المنطقة": region
                })
                
        page += 1
        time.sleep(0.5) # توقف بسيط لتجنب حظر السيرفر
        
    except Exception as e:
        print(f"Error on page {page}: {e}")
        break

# 2. تحويل البيانات إلى DataFrame
df = pd.DataFrame(districts_data)
print_arabic(f"تم الانتهاء من السحب. إجمالي الأحياء: {len(df)}")

# 3. إضافة الأعمدة الخمسة الثابتة
columns_to_append = ["النقل", "الصناعه", "مقاولات", "التعليم", "الاداره"]
for col in columns_to_append:
    df[col] = "appended"

# 4. جلب الإحداثيات (Lat, Lng) للمدن
print_arabic("--- جاري جلب الإحداثيات الجغرافية للمدن (قد تستغرق العملية دقيقة أو دقيقتين) ---")

# تعريف محرك البحث الجغرافي
geolocator = Nominatim(user_agent="saudi_districts_n8n_mapper")

# استخراج المدن الفريدة فقط لتقليل عدد الطلبات
unique_cities = df['المدينة'].unique()
city_coords = {}

for city in unique_cities:
    try:
        # إضافة 'Saudi Arabia' لزيادة دقة البحث
        location = geolocator.geocode(f"{city}, Saudi Arabia", timeout=10)
        if location:
            city_coords[city] = {"lat": location.latitude, "lang": location.longitude}
        else:
            city_coords[city] = {"lat": None, "lang": None}
    except:
        city_coords[city] = {"lat": None, "lang": None}
    
    # تأخير ثانية واحدة (مهم جداً لأن API بتاع Nominatim بيسمح بطلب واحد في الثانية)
    time.sleep(1)

# 5. تعيين الإحداثيات لكل حي بناءً على مدينته
df['lat'] = df['المدينة'].map(lambda x: city_coords[x]['lat'])
df['lang'] = df['المدينة'].map(lambda x: city_coords[x]['lang'])

# 6. حفظ البيانات في ملف Excel
excel_filename = "saudi_districts_full.xlsx"
df.to_excel(excel_filename, index=False)

print_arabic("\nتمت العملية بنجاح بالكامل!")
print_arabic(f"تم حفظ البيانات جاهزة للاستخدام في n8n داخل ملف: {excel_filename}")


#tl ücretiniz, dolar ücretiniz, tl artan tablo, dolar sabit tablo, yarım kilo altın to tl grafiği
'''
2025 Mart 15 te başlayan bir borç datasını, https://tr.investing.com/currencies/gau-try-historical-data?ysclid=mcbszqdch3615261268 sitesinden indirdiğim geçmiş 
döviz datasından 10-12 günlük aralıklarla çektiğim birim değerleri ile alınan borcun zamana bağlı TL bazında değişimini grafikleştirdim.
Zamana bağlı yatırımın 500 gr altın ile değer karşılaştırmasını görselleştirdim.
25-06-2025 Pelin Su Kahraman
'''


import sqlite3 as sql
import time
from datetime import datetime

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as ticker

from IPython.display import clear_output

conn= sql.connect('loansOfHouses.db')
cursor=conn.cursor()


cursor.execute("SELECT * FROM kisiler")
print(cursor.fetchall())

cursor.execute("SELECT * FROM borclar")
print(cursor.fetchall())

"""cursor.execute("SELECT tutar, birim FROM borclar")
borclar = cursor.fetchall()
"""
"""
for tutar, birim in borclar:
    print(f"tutar: {tutar} ({type(tutar)}), birim: {birim} ({type(birim)})")
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS kisiler(
     id INTEGER PRIMARY KEY AUTOINCREMENT,
     isim text
     )""")


cursor.execute("""
    CREATE TABLE IF NOT EXISTS borclar(
     id INTEGER PRIMARY KEY AUTOINCREMENT,
     kisi_id INTEGER,
     tutar REAL,
     birim TEXT
     )""")

isimler=[("aunt",),("grand1",),("grand2",),("friend",),("boss",)]
borc_birimleri=[("euro",),("tl",),("dolar",),("altın",),("tl",)]
borc_miktarlari=[(7000,), (200000,), (17000,), (5,), (180000,)]
tarihler=[("2025-03-10",),("2025-03-10",),("2025-03-10",),("2025-03-10",),("2025-03-10",)]

cursor.execute("UPDATE borclar SET tutar = ? WHERE kisi_id = (SELECT id FROM kisiler WHERE isim = ?)", (36, "friend"))
conn.commit()

for isim in isimler:
    cursor.execute("INSERT INTO kisiler (isim) VALUES (?)", isim)

cursor.execute("SELECT id FROM kisiler")
kisi_idleri = cursor.fetchall()

for i in range(len(kisi_idleri)):
    cursor.execute("INSERT INTO borclar (kisi_id, tutar, birim, tarih) VALUES (?, ?, ?, ?)",
                   (kisi_idleri[i][0], borc_miktarlari[i][0], borc_birimleri[i][0], tarihler[i][0]))

cursor.execute("INSERT INTO kisiler (isim) VALUES (?)", ("metin",))
cursor.execute("SELECT id FROM kisiler WHERE isim = ?", ("metin",))
metin_id = cursor.fetchone()[0]
cursor.execute("INSERT INTO borclar (kisi_id, tutar, birim, tarih) VALUES (?, ?, ?, ?)",
               (metin_id, 500000, "tl", "2025-03-10"))
conn.commit()
"""
cursor.execute("SELECT * FROM kisiler")
print(cursor.fetchall())

cursor.execute("SELECT * FROM borclar")
print(cursor.fetchall())



#conn.commit()

tarih_listesi = [
    datetime(2025, 3, 10), datetime(2025, 3, 20), datetime(2025, 3, 28),
    datetime(2025, 4, 9), datetime(2025, 4, 21), datetime(2025, 4, 29),
    datetime(2025, 5, 9), datetime(2025, 5, 19), datetime(2025, 5, 29),
    datetime(2025, 6, 24)
]

dolar_excel="/Users/pelinsukahraman/Downloads/usd_excel.xlsx"
euro_excel="/Users/pelinsukahraman/Downloads/euro_excel.xlsx"
au_excel="/Users/pelinsukahraman/Downloads/au_excel.xlsx"
tl_excel="/Users/pelinsukahraman/Downloads/tl_excel.xlsx"

def kur_bul(birim, tarih):
    if birim == "dolar":
        dosya = dolar_excel
    elif birim == "euro":
        dosya = euro_excel
    elif birim == "altın":
        dosya = au_excel
    elif birim == "tl":
        dosya = tl_excel
    else:
        # Eğer birim tanımlı değilse hata verebilir veya None dönebilir
        return None
    df=pd.read_excel(dosya, usecols="A,D", engine='openpyxl',decimal=',')
    #usecols kullanımı ve xlrd anlamı???
    df.columns=['Tarih','Kur']
    df['Tarih']=pd.to_datetime(df['Tarih'], format='%d.%m.%Y')
    aranan_tarih = pd.to_datetime(tarih).normalize()  # Saat 00:00:00 olarak normalize et
    df['Tarih'] = df['Tarih'].dt.normalize()          # Aynı şekilde Excel tarihlerini de normalize et
    sonuc = df[df['Tarih'] == aranan_tarih]

    if not sonuc.empty:
        return sonuc.iloc[0]['Kur']
    else:
        return None

tl_toplam_grafik=[]
tarih_grafik=[]
altin_500gr_grafik=[]

for i in tarih_listesi:
    count=0
    cursor.execute("SELECT birim, tutar from borclar")
    borclar=cursor.fetchall()

    

    for birim,tutar in borclar:
        kur=kur_bul(birim, i)
        if kur is not None:
            count +=kur*tutar
        else:
            print(f"{i} tarihinde {birim} için kur bulunamadı.")

    tarih_grafik.append(i)
    tl_toplam_grafik.append(count)

    altin_kuru = kur_bul("altın", i)
    if altin_kuru is not None:
        altin_500gr_grafik.append(altin_kuru * 500)
    else:
        altin_500gr_grafik.append(None)


    #clear_output(wait=True)
    plt.figure(figsize=(10, 5))
    
    plt.plot(tarih_grafik, tl_toplam_grafik, marker='o', color='purple')
    plt.plot(tarih_grafik, altin_500gr_grafik, marker='s', color='gold', label='500gr Altın TL Değeri')

    plt.title("Borçların TL Karşılığı (Zamana Göre)")
    plt.xlabel("Tarih")
    plt.ylabel("Toplam (TL)")
    plt.grid(True)
    plt.legend()
    plt.gca().xaxis.set_major_formatter(mdates.DateFormatter('%Y-%m-%d'))
    plt.gca().yaxis.set_major_locator(ticker.MultipleLocator(100000))

    plt.gcf().autofmt_xdate()
    plt.tight_layout()
    plt.show()
   #time.sleep(2)



"""sonuclar=cursor.fetchall()

print(sonuclar)"""

conn.close()

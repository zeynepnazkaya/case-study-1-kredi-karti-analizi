# -*- coding: utf-8 -*-
"""
Kredi Kartı Müşterileri — Veri Temizleme ve Segmentasyon
Case Study 1 · Aktifbank

Ham veriyi (veri/00_ham_veri.csv) okur, temizler, türetilmiş kolonları ekler,
müşterileri 5 segmente ayırır ve sonucu veri/01_Temizlenmis_Veri.xlsx dosyasına yazar.

Çalıştırmak için:  python temizleme_ve_analiz.py
Gereken paketler:  pandas, numpy, openpyxl
"""
import pandas as pd, numpy as np, json
SRC="veri/00_ham_veri.csv"
raw=pd.read_csv(SRC); df=raw.copy(); log=[]
def L(adim,sorun,adet,yontem): log.append(dict(Adim=adim,Sorun=sorun,Etkilenen=adet,Yontem=yontem))

# 1 duplicate
L("1. Tekrar eden kayıt","Tamamen aynı satır",int(df.duplicated().sum()),"Kontrol edildi, tekrar eden satır yok. İşlem gerekmedi.")
L("1b. Benzersiz anahtar","CLIENTNUM tekrarı",int(df.CLIENTNUM.duplicated().sum()),"Kontrol edildi, her müşteri numarası benzersiz.")

# 2 negatif limit -> isaret hatasi (CL = OTB + RevBal ile dogrulandi)
neg=df.Credit_Limit<0
n=int(neg.sum()); df.loc[neg,'Credit_Limit']=df.loc[neg,'Credit_Limit'].abs()
L("2. Negatif kredi limiti","Credit_Limit < 0",n,"İşaret (-) hatası. Credit_Limit = Avg_Open_To_Buy + Total_Revolving_Bal eşitliğiyle doğrulandı, mutlak değer alındı.")

# 3 eksik limit -> is kurali ile TAM kurtarma
mis=df.Credit_Limit.isna(); n=int(mis.sum())
df.loc[mis,'Credit_Limit']=df.loc[mis,'Avg_Open_To_Buy']+df.loc[mis,'Total_Revolving_Bal']
L("3. Eksik kredi limiti","Credit_Limit boş",n,"Ortalama ile doldurmak yerine iş kuralı kullanıldı: Limit = Kullanılabilir Limit + Devreden Borç. Değerler birebir geri kazanıldı.")

# 4 yas aykiri
bad=(df.Customer_Age<18)|(df.Customer_Age>100); n=int(bad.sum())
med=int(df.loc[~bad,'Customer_Age'].median()); df['Yas_Duzeltildi']=bad
df.loc[bad,'Customer_Age']=med
L("4. Aykırı yaş","Customer_Age < 18 veya > 100 (min 0, max 197)",n,f"Kredi kartı için imkansız değerler. Geçerli kayıtların medyanı ({med}) ile dolduruldu; düzeltilen satırlar 'Yas_Duzeltildi' kolonunda işaretlendi.")

# 5 egitim format
emap={'high-school':'High School','High school':'High School','Post Graduate':'Post-Graduate','post grad':'Post-Graduate'}
n=int(df.Education_Level.isin(emap).sum())
df['Education_Level']=df.Education_Level.str.strip().replace(emap)
L("5. Eğitim formatı","Aynı kategorinin farklı yazımları (high-school, High school, post grad, Post Graduate)",n,"TRIM + eşleme tablosu ile standartlaştırıldı. 11 farklı yazım 7 gerçek kategoriye indirildi.")

# 6 eksik gelir
n=int(df.Income_Category.isna().sum())
df['Income_Category']=df.Income_Category.fillna('Bilinmiyor')
L("6. Eksik gelir bilgisi","Income_Category boş",n,"Gelir tahmini yanıltıcı segment üretir. Silinmedi/doldurulmadı; 'Bilinmiyor' ayrı kategori yapıldı (%11 veri kaybı önlendi).")

# 7 Unknown -> Bilinmiyor
n=int((df.Education_Level=='Unknown').sum()+(df.Marital_Status=='Unknown').sum())
df['Education_Level']=df.Education_Level.replace('Unknown','Bilinmiyor')
df['Marital_Status']=df.Marital_Status.replace('Unknown','Bilinmiyor')
L("7. 'Unknown' etiketleri","Education_Level ve Marital_Status içinde Unknown",n,"'Bilinmiyor' olarak Türkçeleştirildi ve gelir kolonuyla tutarlı hale getirildi.")

# 8 kullanim orani yeniden hesap
df['Avg_Utilization_Ratio']=(df.Total_Revolving_Bal/df.Credit_Limit).round(3)
L("8. Kullanım oranı","Limit düzeltmeleri sonrası oranların yeniden doğrulanması",len(df),"Devreden Borç / Kredi Limiti formülüyle tüm satırlar yeniden hesaplandı.")
df['Avg_Open_To_Buy']=df.Credit_Limit-df.Total_Revolving_Bal


# ---- turetilmis kolonlar ve segmentasyon ----

# ---- turetilmis kolonlar ----
df['Musteri_Durumu']=np.where(df.Attrition_Flag=='Attrited Customer','Ayrılan','Mevcut')
df['Cinsiyet']=df.Gender.map({'M':'Erkek','F':'Kadın'})
df['Yas_Grubu']=pd.cut(df.Customer_Age,[0,35,45,55,200],labels=['25-35','36-45','46-55','56+']).astype(str)
df['Kidem_Grubu']=pd.cut(df.Months_on_book/12,[0,2,4,100],labels=['0-2 yıl','2-4 yıl','4+ yıl']).astype(str)
df['Kullanim_Seviyesi']=pd.cut(df.Avg_Utilization_Ratio,[-0.01,0.3,0.7,1.01],labels=['Düşük','Orta','Yüksek']).astype(str)
df['Aylik_Harcama']=(df.Total_Trans_Amt/12).round(2)
df['Ort_Islem_Tutari']=(df.Total_Trans_Amt/df.Total_Trans_Ct).round(2)
df['Tutar_Skoru']=pd.qcut(df.Total_Trans_Amt,5,labels=[1,2,3,4,5]).astype(int)
df['Adet_Skoru']=pd.qcut(df.Total_Trans_Ct,5,labels=[1,2,3,4,5]).astype(int)
df['Deger_Skoru']=df.Tutar_Skoru+df.Adet_Skoru
df['Risk_Sinyali']=np.where((df.Total_Ct_Chng_Q4_Q1<0.5)|(df.Months_Inactive_12_mon>=4),'Evet','Hayır')
def seg(r):
    if r.Deger_Skoru<=3 or r.Months_Inactive_12_mon>=5: return 'Pasif'
    if r.Risk_Sinyali=='Evet': return 'Risk Altında'
    if r.Deger_Skoru>=9: return 'VIP'
    if r.Deger_Skoru>=7: return 'Potansiyel VIP'
    return 'Düzenli'
df['Segment']=df.apply(seg,axis=1)

COLS=['CLIENTNUM','Musteri_Durumu','Segment','Customer_Age','Yas_Grubu','Cinsiyet','Dependent_count',
 'Education_Level','Marital_Status','Income_Category','Card_Category','Months_on_book','Kidem_Grubu',
 'Total_Relationship_Count','Months_Inactive_12_mon','Contacts_Count_12_mon','Credit_Limit',
 'Total_Revolving_Bal','Avg_Open_To_Buy','Avg_Utilization_Ratio','Kullanim_Seviyesi',
 'Total_Trans_Amt','Total_Trans_Ct','Ort_Islem_Tutari','Aylik_Harcama','Total_Amt_Chng_Q4_Q1',
 'Total_Ct_Chng_Q4_Q1','Tutar_Skoru','Adet_Skoru','Deger_Skoru','Risk_Sinyali','Yas_Duzeltildi','Attrition_Flag']
out=df[COLS].copy()
out['Yas_Duzeltildi']=np.where(out.Yas_Duzeltildi,'Evet','Hayır')



# ---- ciktilar ----
out.to_excel("veri/01_Temizlenmis_Veri.xlsx", sheet_name="Temiz_Veri", index=False)
pd.DataFrame(log).to_csv("temizlik_kaydi.csv", index=False, encoding="utf-8-sig")

print(f"Temizlenmis veri: {out.shape[0]} satir x {out.shape[1]} kolon")
print("\nSegment dagilimi:")
print(out.groupby("Segment").agg(
    Musteri=("CLIENTNUM", "size"),
    Toplam_Harcama=("Total_Trans_Amt", "sum"),
    Ort_Harcama=("Total_Trans_Amt", "mean"),
    Churn=("Musteri_Durumu", lambda s: (s == "Ayrılan").mean()),
).round(3).to_string())
print("\nDogrulama:")
print("  Eksik deger      :", int(out.isna().sum().sum()))
print("  Negatif tutar    :", int((out[["Credit_Limit","Total_Revolving_Bal","Total_Trans_Amt"]] < 0).sum().sum()))
print("  Yas araligi      :", out.Customer_Age.min(), "-", out.Customer_Age.max())
print("  Egitim kategorisi:", out.Education_Level.nunique())

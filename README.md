# Yetki Dağılımı CardView

Bu paket, `yetki dağılımı.xlsx` dosyasındaki veriyi personel bazında gruplayan modern bir CardView JavaScript uygulamasıdır.

## Kullanım

1. `index.html` dosyasını tarayıcıda açın.
2. İlk açılışta ekteki Excel verisi `data.js` içinden otomatik yüklenir.
3. Arama kutusu ve filtrelerle personel/yetki kayıtlarını süzebilirsiniz.
4. Yeni bir dosya yüklemek için **Excel Import** butonunu kullanın.

## Import formatı

Import edilecek Excel dosyasında ilk sayfanın ilk satırında şu kolonlar bulunmalıdır:

- StaffName
- RegistrationId
- Shift
- Category
- AircraftGroup
- AircraftType
- AuthorisationNo
- AuthorisationGroup
- AdditionalInfo
- AuthorisationType
- Rating
- DIVISION_DESCRIPTION
- DEPARTMENT_DESCRIPTION

Kolon sırası değişebilir; ancak kolon isimleri bulunmak zorundadır. Eksik kolon varsa import işlemi engellenir.

## Not

Excel import özelliği SheetJS CDN üzerinden çalışır. İnternet olmayan ortamda import özelliğini tamamen offline yapmak için `xlsx.full.min.js` dosyasını projeye lokal ekleyip `index.html` içindeki CDN script yolunu lokal dosya yoluyla değiştirin.

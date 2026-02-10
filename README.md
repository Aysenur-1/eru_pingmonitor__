# ERÜ Ping Monitor

Bu proje, staj süresince kurum ağında cihazların erişilebilirliğini izlemek amacıyla geliştirilmiş
basit bir ağ izleme (ping monitoring) uygulamasıdır.

Uygulama, belirlenen IP adreslerine belirli aralıklarla ICMP ping atarak
cihazların ağ üzerindeki durumunu (erişilebilir / erişilemez) kontrol eder
ve sonuçları kullanıcıya sunar.

---

## 🎯 Projenin Amacı

- Kurum ağındaki kritik cihazların erişim durumunu izlemek  
- Ağ kopmaları veya cihaz erişim problemlerini erken tespit etmek  
- Ağ izleme mantığını pratikte öğrenmek  
- Python kullanarak sistem ve ağ etkileşimini deneyimlemek  

---

## 🛠 Kullanılan Teknolojiler

- Python 3
- `os` ve `subprocess` modülleri
- ICMP (Ping) protokolü
- Terminal tabanlı çalışma ortamı

---

## ⚙️ Çalışma Mantığı

1. İzlenecek IP adresleri belirlenir
2. Python script’i çalıştırıldığında:
   - Her IP adresine ping gönderilir
   - Gelen yanıta göre cihazın durumu analiz edilir
3. Ping yanıtı alınan cihazlar **erişilebilir**,
   yanıt alınamayanlar **erişilemez** olarak değerlendirilir

---

## ▶️ Uygulamanın Çalıştırılması

Terminal üzerinden proje dizinine girildikten sonra aşağıdaki komut çalıştırılır:

```bash
python main.py

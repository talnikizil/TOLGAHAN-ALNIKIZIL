# Posta Özeti — Yayına alma ve telefona yükleme

## 1. Dosyaları depoya yükleyin
GitHub'da depoyu açın → Add file → Upload files → bu klasördeki 5 dosyayı sürükleyin
(Dockerfile, .dockerignore, package.json, render.yaml, DEPLOY.md) → Commit changes.
package.json depoda zaten var; yenisi onun üzerine yazılır (tek fark: start komutu `tsx server.ts`).

## 2. Render'da yayınlayın
1. render.com → GitHub ile giriş → New → Blueprint → depoyu seçin.
2. Sorulan değişkenleri girin:
   - GEMINI_API_KEY: AI Studio'dan aldığınız anahtar
   - APP_URL: önce boş bırakıp yayın adresini aldıktan sonra güncelleyin (örn. https://posta-ozeti.onrender.com)
   - MICROSOFT_CLIENT_ID / MICROSOFT_CLIENT_SECRET: yalnızca Outlook kullanacaksanız
3. Deploy bittikten sonra APP_URL'yi gerçek adresle kaydedin; servis yeniden başlar.

## 3. Giriş adreslerini güncelleyin
- Microsoft Entra: yönlendirme URI = APP_URL/auth/callback
- Firebase konsolu → Authentication → Settings → Authorized domains → yeni alan adını ekleyin
- Google Cloud → API'ler ve Hizmetler → Kimlik Bilgileri → OAuth istemcisi → Authorized JavaScript origins = APP_URL
- Google OAuth onay ekranı "Testing" durumundaysa kendi Gmail adresinizi Test users'a ekleyin

## 4. Telefona yükleyin
- Android: Chrome'da adresi açın → ⋮ menü → Uygulamayı yükle
- iPhone: Safari'de açın → Paylaş → Ana Ekrana Ekle

## Notlar
- Ücretsiz Render planı boşta kalınca uyur; ilk açılış ~30-60 sn sürebilir.
- Oturumlar sunucu belleğinde tutulur; yeniden başlatmada tekrar giriş gerekir.

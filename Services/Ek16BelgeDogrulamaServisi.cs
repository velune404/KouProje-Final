using System.Globalization;

namespace StajYönetimSistemi.Services
{
    public record Ek16DogrulamaSonucu(
        bool GecerliEk16Mi,
        string? RedNedeni,
        List<(string Seviye, string Alan, string Aciklama)> EkBulgular);

    public static class Ek16BelgeDogrulamaServisi
    {
        private static readonly string[] GucluAnahtarKelimeler =
        [
            "EK-16", "EK 16", "EK16", "MF-OGR-EK-16",
            "STAJ BASVURU", "ZORUNLU STAJ", "STAJ KABUL",
            "STAJ YAPILACAK", "STAJ YERI", "STAJ SURE",
            "KOCAELI UNIVERSITESI", "OGRENCI ISLERI",
            "ISVEREN", "MUHENDIS SAYISI"
        ];

        private static readonly string[] GorselYumusakKelimeler =
        [
            "STAJ", "KOCAELI", "MUHENDIS", "OGRENCI",
            "KASE", "IMZA", "KURUM", "FAKULTE", "BOLUM"
        ];

        public static Ek16DogrulamaSonucu BelgeyiDogrula(
            Ek16OkunanVeri ocr,
            string uzanti,
            int? formMuhendisSayisi)
        {
            var bulgular = new List<(string Seviye, string Alan, string Aciklama)>();
            string ham = (ocr.HamMetin ?? string.Empty).Trim();
            string normUzanti = (uzanti ?? string.Empty).ToLowerInvariant();
            if (!normUzanti.StartsWith('.') && normUzanti.Length > 0)
                normUzanti = "." + normUzanti;

            bool gorselVeyaTarama =
                normUzanti is ".jpg" or ".jpeg" or ".png" ||
                ocr.EkBulgular.Any(b => b.Alan is "ocr.htr" or "ocr.guven" or "ocr.pdf_tarama");

            bool dusukGuven = ocr.EkBulgular.Any(b => b.Alan == "ocr.guven");

            bool metinVar = !string.IsNullOrWhiteSpace(ham) &&
                            !ham.Contains("Okunabilir metin bulunamadı", StringComparison.OrdinalIgnoreCase) &&
                            ham.Length >= 40;

            // §4.4 Gerçek EK-16 belge türü kontrolü (OCR Türkçe karakter düşüşlerine dayanıklı)
            if (metinVar)
            {
                string katlanmis = TurkceKatla(ham);
                int gucluEslesme = GucluAnahtarKelimeler.Count(k => katlanmis.Contains(k, StringComparison.Ordinal));
                int yumusakEslesme = GorselYumusakKelimeler.Count(k => katlanmis.Contains(k, StringComparison.Ordinal));

                if (!gorselVeyaTarama && gucluEslesme == 0)
                {
                    return new Ek16DogrulamaSonucu(
                        GecerliEk16Mi: false,
                        RedNedeni: "Yüklenen dosya EK-16 Staj Başvuru Formu içeriğiyle uyuşmuyor. Lütfen yalnızca resmi EK-16 belgesini yükleyiniz.",
                        EkBulgular: bulgular);
                }

                if (gorselVeyaTarama && !dusukGuven && gucluEslesme == 0 && yumusakEslesme < 2 && ham.Length >= 150)
                {
                    return new Ek16DogrulamaSonucu(
                        GecerliEk16Mi: false,
                        RedNedeni: "Yüklenen görsel/tarama EK-16 Staj Başvuru Formu içeriğiyle uyuşmuyor. Daha net bir EK-16 fotoğrafı veya taraması yükleyiniz.",
                        EkBulgular: bulgular);
                }

                if (gorselVeyaTarama && gucluEslesme == 0 && yumusakEslesme < 2)
                {
                    bulgular.Add((
                        "UYARI",
                        "Taranmış Belge Doğrulaması",
                        "Fotoğraf/tarama üzerindeki metin kısmi okunduğu için EK-16 anahtar alanları otomatik teyit edilemedi; yönetici incelemesi gereklidir."));
                }
            }
            else if (normUzanti == ".pdf")
            {
                bulgular.Add((
                    "UYARI",
                    "Taranmış PDF / OCR",
                    "PDF dosyasında okunabilir metin katmanı/görsel metin bulunamadı. Alanlar manuel/yönetici kontrolü gerektirebilir."));
            }

            // §4.5 İmza ve kaşe kuralları (Öğrenci & Danışman boş, İşveren imza & kaşe dolu)
            if (ocr.OgrenciOnayiDoluMu)
            {
                bulgular.Add((
                    "HATA",
                    "Öğrenci Onay / İmza Alanı",
                    "Teslim öncesi EK-16 belgesinde öğrenci onay/imza alanı boş bırakılmalıdır."));
            }

            if (ocr.DanismanOnayiDoluMu)
            {
                bulgular.Add((
                    "HATA",
                    "Danışman / Bölüm Onay Alanı",
                    "Teslim öncesi EK-16 belgesinde danışman/bölüm onay alanı boş bırakılmalıdır."));
            }

            if (!ocr.IsverenImzaDoluMu)
            {
                bulgular.Add((
                    "HATA",
                    "İşveren Yetkili İmzası",
                    "İşveren / kurum yetkilisi imzası belgede tespit edilemedi."));
            }

            if (!ocr.IsverenKaseDoluMu)
            {
                bulgular.Add((
                    "HATA",
                    "İşveren Kaşesi",
                    "İşveren / kurum kaşesi belgede tespit edilemedi."));
            }

            // §6.5 Mühendis sayısı ve 5'ten az mühendis bölüm uyarısı
            int? etkinMuhendis = ocr.MuhendisSayisi ?? formMuhendisSayisi;
            if (!etkinMuhendis.HasValue || etkinMuhendis.Value < 1)
            {
                bulgular.Add((
                    "HATA",
                    "Mühendis Sayısı (§6.5)",
                    "Staj yapılacak işletmede en az 1 mühendis bulunmalıdır."));
            }
            else if (etkinMuhendis.Value < 5)
            {
                string mezunBilgi = string.IsNullOrWhiteSpace(ocr.MuhendisMezunBolum)
                    ? "Belgede mezun olunan bölüm bilgisi belirtilmemiş; yönetici tarafından kontrol edilmelidir."
                    : $"Belgede okunan mezun bölüm: {ocr.MuhendisMezunBolum}.";
                bulgular.Add((
                    "UYARI",
                    "Mühendis Sayısı < 5 (§6.5)",
                    $"İşletmede 5'ten az ({etkinMuhendis.Value}) mühendis bulunduğu için mühendislerin mezun olduğu bölümün öğrenci bölümüyle uyumluluğu kontrol edilmelidir. {mezunBilgi}"));
            }

            return new Ek16DogrulamaSonucu(true, null, bulgular);
        }

        private static string TurkceKatla(string s)
        {
            return s.Replace('İ', 'I').Replace('ı', 'I')
                    .Replace('Ş', 'S').Replace('ş', 'S')
                    .Replace('Ğ', 'G').Replace('ğ', 'G')
                    .Replace('Ü', 'U').Replace('ü', 'U')
                    .Replace('Ö', 'O').Replace('ö', 'O')
                    .Replace('Ç', 'C').Replace('ç', 'C')
                    .ToUpperInvariant();
        }
    }
}
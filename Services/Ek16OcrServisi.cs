using System.Globalization;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using iText.Kernel.Pdf;
using iText.Kernel.Pdf.Canvas.Parser;
using iText.Kernel.Pdf.Canvas.Parser.Data;
using iText.Kernel.Pdf.Canvas.Parser.Listener;
using iText.Kernel.Pdf.Xobject;
using Tesseract;

namespace StajYönetimSistemi.Services
{
    public class Ek16OcrServisi : IOcrServisi
    {
        private readonly string _tessdataYolu;

        public Ek16OcrServisi(IWebHostEnvironment env)
        {
            var aday1 = Path.Combine(env.ContentRootPath, "tessdata");
            var aday2 = Path.Combine(AppContext.BaseDirectory, "tessdata");
            _tessdataYolu = Directory.Exists(aday1) ? aday1 : aday2;
        }

        public async Task<Ek16OkunanVeri> BelgeOkuAsync(string tamDosyaYolu, string format)
        {
            var ekBulgular = new List<OcrEkBulgu>();
            bool gorselImza = false;
            bool gorselKase = false;
            bool gorselKullanildi = false;

            string metin = await Task.Run(() =>
                MetinCikar(tamDosyaYolu, format, ekBulgular, ref gorselImza, ref gorselKase, ref gorselKullanildi));

            return AlanlariAyristir(metin, ekBulgular, gorselImza, gorselKase, gorselKullanildi);
        }

        private string MetinCikar(
            string yol,
            string format,
            List<OcrEkBulgu> ekBulgular,
            ref bool gorselImza,
            ref bool gorselKase,
            ref bool gorselKullanildi)
        {
            var ext = (format ?? string.Empty).ToLowerInvariant().TrimStart('.');

            try
            {
                if (ext == "pdf")
                    return PdfMetinVeGorselCikar(yol, ekBulgular, ref gorselImza, ref gorselKase, ref gorselKullanildi);

                if (ext == "docx")
                    return DocxMetinVeGorselCikar(yol, ekBulgular, ref gorselImza, ref gorselKase, ref gorselKullanildi);

                if (ext == "doc")
                    return EskiDocMetinCikar(yol, ekBulgular);

                if (ext is "jpg" or "jpeg" or "png")
                {
                    gorselKullanildi = true;
                    return GorseldenOcrIleOku(yol, ekBulgular, out gorselImza, out gorselKase);
                }
            }
            catch (Exception ex)
            {
                ekBulgular.Add(new OcrEkBulgu("UYARI", "ocr.okuma",
                    $"Belge ayrıştırması sırasında kısmi hata oluştu: {ex.Message}"));
            }

            return string.Empty;
        }

        private string PdfMetinVeGorselCikar(
            string yol,
            List<OcrEkBulgu> ekBulgular,
            ref bool gorselImza,
            ref bool gorselKase,
            ref bool gorselKullanildi)
        {
            var sb = new StringBuilder();
            var taranmisGorseller = new List<(byte[] Bytes, int Genislik, int Yukseklik)>();

            using var reader = new PdfReader(yol);
            using var pdfDoc = new PdfDocument(reader);
            int sayfaSayisi = pdfDoc.GetNumberOfPages();

            for (int i = 1; i <= sayfaSayisi; i++)
            {
                var sayfa = pdfDoc.GetPage(i);
                var sayfaMetin = PdfTextExtractor.GetTextFromPage(sayfa, new LocationTextExtractionStrategy());
                if (!string.IsNullOrWhiteSpace(sayfaMetin))
                    sb.AppendLine(sayfaMetin);
            }

            // Metin katmanı yetersizse (taranmış/fotoğraflanmış PDF) gömülü görselleri OCR'dan geçir
            if (sb.ToString().Trim().Length < 120)
            {
                int maksSayfa = Math.Min(sayfaSayisi, 5);
                for (int i = 1; i <= maksSayfa; i++)
                {
                    var dinleyici = new PdfGorselDinleyici();
                    var isleyici = new PdfCanvasProcessor(dinleyici);
                    isleyici.ProcessPageContent(pdfDoc.GetPage(i));
                    foreach (var g in dinleyici.Gorseller)
                    {
                        if (g.Genislik >= 350 && g.Yukseklik >= 350 && taranmisGorseller.Count < 4)
                            taranmisGorseller.Add(g);
                    }
                }

                if (taranmisGorseller.Count > 0)
                {
                    gorselKullanildi = true;
                    ekBulgular.Add(new OcrEkBulgu("UYARI", "ocr.pdf_tarama",
                        $"PDF dosyasında seçilebilir metin yetersiz olduğu için {taranmisGorseller.Count} taranmış sayfa görseli OCR'dan geçirildi."));

                    foreach (var g in taranmisGorseller)
                    {
                        using var pix = PixByteYukle(g.Bytes, g.Genislik, g.Yukseklik);
                        if (pix == null) continue;

                        string ocrMetin = PixUzerindenOcrCalistir(pix, ekBulgular, out _, out bool imz, out bool kas);
                        if (!string.IsNullOrWhiteSpace(ocrMetin))
                            sb.AppendLine(ocrMetin);
                        gorselImza |= imz;
                        gorselKase |= kas;
                    }
                }
            }

            return sb.ToString();
        }

        private string DocxMetinVeGorselCikar(
            string yol,
            List<OcrEkBulgu> ekBulgular,
            ref bool gorselImza,
            ref bool gorselKase,
            ref bool gorselKullanildi)
        {
            using var zip = ZipFile.OpenRead(yol);
            var sb = new StringBuilder();
            var entry = zip.GetEntry("word/document.xml");

            if (entry != null)
            {
                using var stream = entry.Open();
                var doc = XDocument.Load(stream);
                var body = doc.Descendants().FirstOrDefault(x => x.Name.LocalName == "body");
                if (body != null)
                    DocxDugumleriniYaz(body, sb);
            }

            // Metin çok azsa (Word içine fotoğraf yapıştırılmışsa) gömülü görselleri OCR'la
            if (sb.ToString().Trim().Length < 100)
            {
                var medyaGirdileri = zip.Entries
                    .Where(e => e.FullName.StartsWith("word/media/", StringComparison.OrdinalIgnoreCase) &&
                                Regex.IsMatch(e.FullName, @"\.(jpe?g|png)$", RegexOptions.IgnoreCase))
                    .Take(4)
                    .ToList();

                if (medyaGirdileri.Count > 0)
                {
                    gorselKullanildi = true;
                    ekBulgular.Add(new OcrEkBulgu("UYARI", "ocr.pdf_tarama",
                        $"Word belgesi içinde gömülü {medyaGirdileri.Count} görsel OCR'dan geçirildi."));

                    foreach (var m in medyaGirdileri)
                    {
                        using var ms = new MemoryStream();
                        using (var s = m.Open()) s.CopyTo(ms);
                        var bytes = ms.ToArray();
                        using var pix = PixByteYukle(bytes, 0, 0);
                        if (pix == null) continue;

                        string ocrMetin = PixUzerindenOcrCalistir(pix, ekBulgular, out _, out bool imz, out bool kas);
                        if (!string.IsNullOrWhiteSpace(ocrMetin))
                            sb.AppendLine(ocrMetin);
                        gorselImza |= imz;
                        gorselKase |= kas;
                    }
                }
            }

            return sb.ToString();
        }

        private static void DocxDugumleriniYaz(XElement konteyner, StringBuilder sb)
        {
            foreach (var eleman in konteyner.Elements())
            {
                if (eleman.Name.LocalName == "p")
                {
                    string satir = ParagrafMetniOku(eleman);
                    if (!string.IsNullOrWhiteSpace(satir))
                        sb.AppendLine(satir);
                }
                else if (eleman.Name.LocalName == "tbl")
                {
                    foreach (var tr in eleman.Elements().Where(e => e.Name.LocalName == "tr"))
                    {
                        var hucreler = new List<string>();
                        foreach (var tc in tr.Elements().Where(e => e.Name.LocalName == "tc"))
                        {
                            var parcalar = tc.Elements()
                                .Where(e => e.Name.LocalName == "p")
                                .Select(ParagrafMetniOku)
                                .Where(s => !string.IsNullOrWhiteSpace(s));
                            string hucreMetni = string.Join(" ", parcalar).Trim();
                            if (!string.IsNullOrWhiteSpace(hucreMetni))
                                hucreler.Add(hucreMetni);
                        }

                        if (hucreler.Count > 0)
                            sb.AppendLine(string.Join(" | ", hucreler));

                        // İç içe tablo varsa onları da çıkar
                        foreach (var icTbl in tr.Descendants().Where(d => d.Name.LocalName == "tbl" && d.Parent?.Name.LocalName == "tc"))
                            DocxDugumleriniYaz(icTbl, sb);
                    }
                }
            }
        }

        private static string ParagrafMetniOku(XElement p)
        {
            var sb = new StringBuilder();
            foreach (var d in p.Descendants())
            {
                if (d.Name.LocalName == "t")
                    sb.Append(d.Value);
                else if (d.Name.LocalName == "tab")
                    sb.Append(' ');
                else if (d.Name.LocalName == "br")
                    sb.Append(' ');
            }
            return Regex.Replace(sb.ToString(), @"[ \t]+", " ").Trim();
        }

        private string GorseldenOcrIleOku(string resimYolu, List<OcrEkBulgu> ekBulgular, out bool imzaGorsel, out bool kaseGorsel)
        {
            imzaGorsel = false;
            kaseGorsel = false;

            if (!Directory.Exists(_tessdataYolu))
            {
                ekBulgular.Add(new OcrEkBulgu("HATA", "ocr.motor", "Görsel OCR/HTR veri dizini (tessdata) bulunamadı."));
                return string.Empty;
            }

            try
            {
                using var hamImg = Pix.LoadFromFile(resimYolu);
                return PixUzerindenOcrCalistir(hamImg, ekBulgular, out _, out imzaGorsel, out kaseGorsel);
            }
            catch (Exception ex)
            {
                ekBulgular.Add(new OcrEkBulgu("HATA", "ocr.gorsel", $"Görsel OCR işlemi başarısız: {ex.Message}"));
                return string.Empty;
            }
        }

        private string PixUzerindenOcrCalistir(
            Pix hamImg,
            List<OcrEkBulgu> ekBulgular,
            out float enIyiGuven,
            out bool imzaGorsel,
            out bool kaseGorsel)
        {
            enIyiGuven = 0f;
            imzaGorsel = false;
            kaseGorsel = false;

            string? dil = TesseractDilSec();
            if (dil == null)
            {
                ekBulgular.Add(new OcrEkBulgu("HATA", "ocr.motor",
                    "tessdata dizininde 'tur.traineddata' veya 'eng.traineddata' bulunamadı."));
                return string.Empty;
            }

            using var engine = new TesseractEngine(_tessdataYolu, dil, EngineMode.Default);
            engine.SetVariable("preserve_interword_spaces", "1");
            engine.SetVariable("user_defined_dpi", "300");

            string enIyiMetin = string.Empty;
            int enIyiSkor = -1;
            int enIyiDonus = 0;

            // İlk olarak 0° dene; düşük güven veya anahtar kelime yoksa 90°/180°/270° döndürerek dene
            for (int donusAdim = 0; donusAdim < 4; donusAdim++)
            {
                using var aktifRenkli = DonusUygula(hamImg, donusAdim);
                var sonuc = TekYonOcrDene(engine, aktifRenkli);
                int skor = Ek16OcrSkoru(sonuc.Metin);

                bool dahaIyi =
                    skor > enIyiSkor ||
                    (skor == enIyiSkor && sonuc.Guven > enIyiGuven) ||
                    (skor == enIyiSkor && Math.Abs(sonuc.Guven - enIyiGuven) < 0.02f && sonuc.Metin.Length > enIyiMetin.Length);

                if (dahaIyi)
                {
                    enIyiSkor = skor;
                    enIyiGuven = sonuc.Guven;
                    enIyiMetin = sonuc.Metin;
                    enIyiDonus = donusAdim;
                }

                // İlk yön zaten iyi ve EK-16 kelimeleri içeriyorsa diğer 3 yönü gereksiz tarama
                if (donusAdim == 0 && enIyiSkor >= 2 && enIyiGuven >= 0.50f)
                    break;
            }

            // En iyi yöndeki renkli görsel üzerinde mavi/kırmızı ıslak imza ve kaşe analizi
            using var kazananRenkli = DonusUygula(hamImg, enIyiDonus);
            var ink = RenkliImzaKaseAnaliz(kazananRenkli);
            imzaGorsel = ink.ImzaVar;
            kaseGorsel = ink.KaseVar;

            if (ink.AnalizYapildi)
            {
                ekBulgular.Add(new OcrEkBulgu("BILGI", "ocr.kase_imza",
                    $"Görsel mürekkep analizi (alt bölge): mavi/kırmızı piksel %{ink.RenkliYuzde:F2}, yoğun kaşe kümesi: {ink.YogunHucre} " +
                    $"(İmza: {(ink.ImzaVar ? "tespit edildi" : "renkli iz yok")}, Kaşe: {(ink.KaseVar ? "tespit edildi" : "renkli iz yok")})."));
            }

            ekBulgular.Add(new OcrEkBulgu("BILGI", "ocr.htr",
                $"Görsel OCR + El Yazısı (HTR) taraması tamamlandı (Dil: {dil}, Yön: {enIyiDonus * 90}°, Güven: %{enIyiGuven * 100:F0})."));

            if (enIyiGuven < 0.55f || string.IsNullOrWhiteSpace(enIyiMetin))
            {
                ekBulgular.Add(new OcrEkBulgu("UYARI", "ocr.guven",
                    $"Görsel/el yazısı (HTR) okuma güven oranı düşük (%{enIyiGuven * 100:F0}). Okunan alanları yönetici ekranında kontrol ediniz."));
            }

            return enIyiMetin;
        }

        private static (string Metin, float Guven) TekYonOcrDene(TesseractEngine engine, Pix kaynak)
        {
            using var griHam = kaynak.Depth > 8 ? kaynak.ConvertRGBToGray() : kaynak.Clone();
            using var olcekli = Olceklendir(griHam);
            using var duz = DeskewGuvenli(olcekli);

            // 1. Aşama: Gri tonlamalı matbu form (her Page bir sonraki Process öncesi kapatılmalı)
            float gGri;
            string mGri;
            using (var pGri = engine.Process(duz, PageSegMode.Auto))
            {
                gGri = pGri.GetMeanConfidence();
                mGri = pGri.GetText() ?? string.Empty;
            }

            // 2. Aşama: Otsu adaptif eşiklemeli seyrek/el yazısı taraması
            using var ikili = duz.Depth == 8
                ? duz.BinarizeOtsuAdaptiveThreshold(200, 200, 10, 10, 0.1f)
                : duz.Clone();

            float gIkili;
            string mIkili;
            using (var pAutoIkili = engine.Process(ikili, PageSegMode.Auto))
            {
                gIkili = pAutoIkili.GetMeanConfidence();
                mIkili = pAutoIkili.GetText() ?? string.Empty;
            }

            float gSparse;
            string mSparse;
            using (var pSparse = engine.Process(ikili, PageSegMode.SparseText))
            {
                gSparse = pSparse.GetMeanConfidence();
                mSparse = pSparse.GetText() ?? string.Empty;
            }

            string anaMetin = gGri >= gIkili ? mGri : mIkili;
            string yedekMetin = gGri >= gIkili ? mIkili : mGri;
            float enIyiGuven = Math.Max(gGri, Math.Max(gIkili, gSparse));

            var satirlar = anaMetin
                .Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .ToList();

            foreach (var ek in new[] { yedekMetin, mSparse })
            {
                foreach (var satir in ek.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                {
                    if (satir.Length >= 3 && !satirlar.Any(m => m.Contains(satir, StringComparison.OrdinalIgnoreCase)))
                        satirlar.Add(satir);
                }
            }

            return (string.Join(Environment.NewLine, satirlar), enIyiGuven);
        }

        private static Pix DonusUygula(Pix kaynak, int adim90)
        {
            if (adim90 == 0) return kaynak.Clone();
            Pix mevcut = kaynak.Clone();
            for (int i = 0; i < adim90; i++)
            {
                var sonraki = mevcut.Rotate90(1);
                mevcut.Dispose();
                mevcut = sonraki;
            }
            return mevcut;
        }

        private static Pix Olceklendir(Pix kaynak)
        {
            if (kaynak.Width < 1600)
            {
                float carpan = Math.Min(2.0f, 2400f / Math.Max(1, kaynak.Width));
                return kaynak.Scale(carpan, carpan);
            }
            if (kaynak.Width > 3000)
            {
                float carpan = 2400f / kaynak.Width;
                return kaynak.Scale(carpan, carpan);
            }
            return kaynak.Clone();
        }

        private static Pix DeskewGuvenli(Pix kaynak)
        {
            try
            {
                return kaynak.Deskew();
            }
            catch
            {
                return kaynak.Clone();
            }
        }

        private static (bool AnalizYapildi, bool ImzaVar, bool KaseVar, double RenkliYuzde, int YogunHucre) RenkliImzaKaseAnaliz(Pix renkli)
        {
            if (renkli.Depth != 32 || renkli.Width < 100 || renkli.Height < 100)
                return (false, false, false, 0, 0);

            var data = renkli.GetData();
            if (data == null || data.Data == IntPtr.Zero || data.WordsPerLine <= 0)
                return (false, false, false, 0, 0);

            int w = renkli.Width;
            int h = renkli.Height;
            int wpl = data.WordsPerLine;
            var buffer = new int[wpl * h];
            Marshal.Copy(data.Data, buffer, 0, buffer.Length);

            // Kağıt beyazı tahmini (üst ve orta bölgedeki parlak piksellerden)
            long sumR = 0, sumG = 0, sumB = 0, bgSayac = 0;
            for (int y = 0; y < h; y += 8)
            {
                int row = y * wpl;
                for (int x = 0; x < w; x += 8)
                {
                    uint px = unchecked((uint)buffer[row + x]);
                    int r = (int)((px >> 24) & 0xFF);
                    int g = (int)((px >> 16) & 0xFF);
                    int b = (int)((px >> 8) & 0xFF);
                    if (r >= 150 && g >= 150 && b >= 150)
                    {
                        sumR += r; sumG += g; sumB += b; bgSayac++;
                    }
                }
            }

            int bgR = bgSayac > 50 ? (int)(sumR / bgSayac) : 240;
            int bgG = bgSayac > 50 ? (int)(sumG / bgSayac) : 240;
            int bgB = bgSayac > 50 ? (int)(sumB / bgSayac) : 240;

            // Alt onay/imza/kaşe bölgesi (sayfanın %55..%97 arası)
            int yBas = (int)(h * 0.55);
            int yBit = (int)(h * 0.97);
            int xBas = (int)(w * 0.02);
            int xBit = (int)(w * 0.98);

            const int izgaraX = 24;
            const int izgaraY = 12;
            var hucreToplam = new int[izgaraX, izgaraY];
            var hucreRenkli = new int[izgaraX, izgaraY];

            int ornekSayisi = 0;
            int renkliSayisi = 0;
            int adim = w > 2200 ? 3 : 2;
            int altW = Math.Max(1, xBit - xBas);
            int altH = Math.Max(1, yBit - yBas);

            for (int y = yBas; y < yBit; y += adim)
            {
                int row = y * wpl;
                int gy = Math.Clamp((y - yBas) * izgaraY / altH, 0, izgaraY - 1);
                for (int x = xBas; x < xBit; x += adim)
                {
                    uint px = unchecked((uint)buffer[row + x]);
                    int r = (int)((px >> 24) & 0xFF);
                    int g = (int)((px >> 16) & 0xFF);
                    int b = (int)((px >> 8) & 0xFF);

                    int gx = Math.Clamp((x - xBas) * izgaraX / altW, 0, izgaraX - 1);
                    hucreToplam[gx, gy]++;
                    ornekSayisi++;

                    int dr = bgR - r;
                    int dg = bgG - g;
                    int db = bgB - b;

                    bool maviMurekkep = (b - r >= 20 && b - g >= 10 && b >= 45) ||
                                       (dr - db >= 22 && dg - db >= 12 && dr >= 20 && b >= 40);
                    bool kirmiziMurekkep = (r - g >= 38 && r - b >= 38 && r >= 80);

                    if (maviMurekkep || kirmiziMurekkep)
                    {
                        renkliSayisi++;
                        hucreRenkli[gx, gy]++;
                    }
                }
            }

            int yogunHucre = 0;
            for (int gx = 0; gx < izgaraX; gx++)
            {
                for (int gy = 0; gy < izgaraY; gy++)
                {
                    if (hucreToplam[gx, gy] >= 20 && (double)hucreRenkli[gx, gy] / hucreToplam[gx, gy] >= 0.05)
                        yogunHucre++;
                }
            }

            double yuzde = ornekSayisi > 0 ? (double)renkliSayisi * 100.0 / ornekSayisi : 0.0;
            bool imzaVar = renkliSayisi >= 60 && yuzde >= 0.05;
            bool kaseVar = yogunHucre >= 2 || (renkliSayisi >= 250 && yuzde >= 0.35);

            return (true, imzaVar, kaseVar, yuzde, yogunHucre);
        }

        private string? TesseractDilSec()
        {
            bool turVar = File.Exists(Path.Combine(_tessdataYolu, "tur.traineddata"));
            bool engVar = File.Exists(Path.Combine(_tessdataYolu, "eng.traineddata"));
            if (turVar && engVar) return "tur+eng";
            if (turVar) return "tur";
            if (engVar) return "eng";
            return null;
        }

        private static int Ek16OcrSkoru(string metin)
        {
            if (string.IsNullOrWhiteSpace(metin)) return 0;
            string k = TurkceKatla(metin);
            string[] anahtar = ["EK-16", "EK 16", "EK16", "STAJ", "KOCAELI", "OGRENCI", "ISVEREN", "MUHENDIS", "BASLANGIC", "BITIS", "IMZA", "KASE"];
            return anahtar.Count(a => k.Contains(a, StringComparison.Ordinal));
        }

        private static Pix? PixByteYukle(byte[] bytes, int genislik, int yukseklik)
        {
            if (bytes == null || bytes.Length == 0) return null;
            try
            {
                return Pix.LoadFromMemory(bytes);
            }
            catch
            {
                // FlateDecode ham piksel dizisi geldiyse 24-bit BMP başlığı sararak dene
                if (genislik > 0 && yukseklik > 0)
                {
                    var bmp = RawPikseldenBmpOlustur(bytes, genislik, yukseklik);
                    if (bmp != null)
                    {
                        try { return Pix.LoadFromMemory(bmp); } catch { }
                    }
                }
                return null;
            }
        }

        private static byte[]? RawPikseldenBmpOlustur(byte[] raw, int w, int h)
        {
            bool rgb = raw.Length == w * h * 3;
            bool gri = raw.Length == w * h;
            if (!rgb && !gri) return null;

            int stride = ((w * 3) + 3) & ~3;
            int dataLen = stride * h;
            var bmp = new byte[54 + dataLen];

            using (var ms = new MemoryStream(bmp))
            using (var bw = new BinaryWriter(ms))
            {
                bw.Write((byte)'B'); bw.Write((byte)'M');
                bw.Write(54 + dataLen);
                bw.Write(0);
                bw.Write(54);
                bw.Write(40);
                bw.Write(w);
                bw.Write(-h); // üstten alta satır düzeni
                bw.Write((short)1);
                bw.Write((short)24);
                bw.Write(0);
                bw.Write(dataLen);
                bw.Write(2835);
                bw.Write(2835);
                bw.Write(0);
                bw.Write(0);
            }

            for (int y = 0; y < h; y++)
            {
                int dstRow = 54 + y * stride;
                for (int x = 0; x < w; x++)
                {
                    int dst = dstRow + x * 3;
                    if (rgb)
                    {
                        int src = (y * w + x) * 3;
                        bmp[dst] = raw[src + 2];
                        bmp[dst + 1] = raw[src + 1];
                        bmp[dst + 2] = raw[src];
                    }
                    else
                    {
                        byte v = raw[y * w + x];
                        bmp[dst] = v; bmp[dst + 1] = v; bmp[dst + 2] = v;
                    }
                }
            }
            return bmp;
        }

        private static string EskiDocMetinCikar(string yol, List<OcrEkBulgu> ekBulgular)
        {
            byte[] bytes = File.ReadAllBytes(yol);
            if (bytes.Length >= 2 && bytes[0] == 0x50 && bytes[1] == 0x4B)
            {
                using var zip = ZipFile.OpenRead(yol);
                var entry = zip.GetEntry("word/document.xml");
                if (entry != null)
                {
                    using var stream = entry.Open();
                    var doc = XDocument.Load(stream);
                    var body = doc.Descendants().FirstOrDefault(x => x.Name.LocalName == "body");
                    if (body != null)
                    {
                        var sbDocx = new StringBuilder();
                        DocxDugumleriniYaz(body, sbDocx);
                        return sbDocx.ToString();
                    }
                }
            }

            var sb = new StringBuilder();
            string utf16 = Encoding.Unicode.GetString(bytes);
            foreach (Match m in Regex.Matches(utf16, @"[A-Za-zÇĞİÖŞÜçğıöşü0-9\s\.,:/\-@\(\)\+\*]{6,}"))
            {
                string parca = Regex.Replace(m.Value, @"\s+", " ").Trim();
                if (parca.Length >= 6) sb.AppendLine(parca);
            }

            if (sb.Length < 40)
            {
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
                string win1254 = Encoding.GetEncoding(1254).GetString(bytes);
                foreach (Match m in Regex.Matches(win1254, @"[A-Za-zÇĞİÖŞÜçğıöşü0-9\s\.,:/\-@\(\)\+\*]{6,}"))
                {
                    string parca = Regex.Replace(m.Value, @"\s+", " ").Trim();
                    if (parca.Length >= 6) sb.AppendLine(parca);
                }
            }

            ekBulgular.Add(new OcrEkBulgu("BILGI", "ocr.doc", "Word 97-2003 (.doc) ikili akış metin ayrıştırması tamamlandı."));
            return sb.ToString();
        }

        private static Ek16OkunanVeri AlanlariAyristir(
            string metin,
            List<OcrEkBulgu> ekBulgular,
            bool gorselImza,
            bool gorselKase,
            bool gorselKullanildi)
        {
            var veri = new Ek16OkunanVeri
            {
                HamMetin = metin,
                EkBulgular = ekBulgular
            };
            if (string.IsNullOrWhiteSpace(metin))
            {
                veri.IsverenImzaDoluMu = gorselImza;
                veri.IsverenKaseDoluMu = gorselKase;
                return veri;
            }

            // Bölümleri ayır (resmî EK-16 iki sütunlu tablolarında alanların karışmasını önler)
            var ogrBolum = Regex.Match(
                metin,
                @"[ÖO][ĞG]RENC[İI]N[İI]N(?!\s*ONAY[İIıi]).*?(?=STAJ\s*YAPILAN\s*YER[İI]N|2\.\s*STAJ|[İI][ŞS]VEREN\s*VEYA|$)",
                RegexOptions.Singleline | RegexOptions.IgnoreCase);
            string ogrAlani = ogrBolum.Success ? ogrBolum.Value : metin;

            var resmiStajBolum = Regex.Match(
                metin,
                @"(?:STAJ\s*YAPILAN\s*YER[İI]N|2\.\s*STAJ).*?(?=[İI][ŞS]VEREN\s*VEYA|3\.|$)",
                RegexOptions.Singleline | RegexOptions.IgnoreCase);
            string stajAlani = resmiStajBolum.Success ? resmiStajBolum.Value : metin;

            var isverenBolum = Regex.Match(
                metin,
                @"[İI][ŞS]VEREN\s*VEYA\s*YETK[İI]L[İI]N[İI]N.*?(?=[ÖO][ĞG]RENC[İI]N[İI]N\s*ONAYI|STAJ\s*DANI[ŞS]MANI|$)",
                RegexOptions.Singleline | RegexOptions.IgnoreCase);
            string isverenAlani = isverenBolum.Success ? isverenBolum.Value : string.Empty;

            string stajVeSonrasi = resmiStajBolum.Success ? metin[resmiStajBolum.Index..] : metin;

            // 1. Öğrenci Kimlik & İletişim Alanları
            veri.AdSoyad = AlanTemizle(
                SatirDegerBul(
                    ogrAlani,
                    @"Ad[ıi1l][ \t]*Soyad[ıi1l](?![\p{L}])",
                    @"^(?:DAHA\s*[ÖO]NCE|DO[ĞG]UM|[ÖO][ĞG]RET[İI]M|B[ÖO]L[ÜU]M|T\.?C\.?|[ÖO][ĞG]RENC[İI]\s*NO|E-?POSTA|[İI]KAMET)"),
                @"\s+(?:Uyru[ğg]u|T\.?C\.?|[ÖO][ğg]renci\s*No|Do[ğg]um|Daha\s*[ÖO]nce).*$");

            var uyrukTcSatir = Regex.Match(ogrAlani, @"(?<!\d)\d{11}\s*/\s*(T\.?C\.?|TC|[A-ZÇĞİÖŞÜa-zçğıöşü]{2,20})(?=\s|$|\||,|;)", RegexOptions.IgnoreCase);
            var uyrukHam = uyrukTcSatir.Success
                ? uyrukTcSatir.Groups[1].Value.Trim()
                : DegerBul(ogrAlani, @"Uyru[ğg]u[ \t]*[:\-|]?[ \t]*(T\.?C\.?|TC|[A-ZÇĞİÖŞÜa-zçğıöşü]{2,25})");
            veri.Uyruk = uyrukHam != null && Regex.IsMatch(uyrukHam, @"^(T\.?C\.?|T[üu]rkiye)$", RegexOptions.IgnoreCase)
                ? "TC"
                : uyrukHam;

            // T.C. Kimlik: önce etiket yakınında ara (boşluklu kutucuk desteği), sonra genel 11 hane
            var tcEtiket = Regex.Match(ogrAlani, @"(?:T\.?\s*C\.?\s*(?:Kimlik)?|Kimlik\s*No|Yabanc[ıi]\s*Kimlik)[ \t]*[:\-|]?[ \t]*((?:\d[ \t]?){11})", RegexOptions.IgnoreCase);
            if (tcEtiket.Success)
            {
                veri.TcKimlik = Regex.Replace(tcEtiket.Groups[1].Value, @"\s+", "");
            }
            else
            {
                var kimlikMatch = Regex.Match(ogrAlani, @"(?<!\d)\d{11}(?!\d)");
                veri.TcKimlik = kimlikMatch.Success ? kimlikMatch.Value : null;
            }

            if (!KimlikGecerliMi(veri.TcKimlik, veri.Uyruk))
            {
                veri.EkBulgular.Add(new OcrEkBulgu("HATA", "ogrenci.kimlik",
                    "T.C. Kimlik No 11 haneli ve 0 ile başlamamalı; yabancı uyruklu öğrencilerde 99 ile başlamalıdır."));
            }

            // Öğrenci No: önce etiket yakınında 9 hane, sonra genel 9 hane
            var ogrEtiket = Regex.Match(ogrAlani, @"[ÖO][ğg]renci\s*(?:No|Numaras[ıi])[ \t]*[:\-|]?[ \t]*(?:\r?\n[ \t]*)?((?:\d[ \t]?){9})", RegexOptions.IgnoreCase);
            if (ogrEtiket.Success)
            {
                veri.OgrenciNo = Regex.Replace(ogrEtiket.Groups[1].Value, @"\s+", "");
            }
            else
            {
                var ogrNoMatch = Regex.Match(ogrAlani, @"(?<!\d)\d{9}(?!\d)");
                veri.OgrenciNo = ogrNoMatch.Success ? ogrNoMatch.Value : null;
            }

            var tarihDeseni = @"(20\d{2}[ \t]*[-/.][ \t]*\d{1,2}[ \t]*[-/.][ \t]*\d{1,2}|\d{1,2}[ \t]*[-/.][ \t]*\d{1,2}[ \t]*[-/.][ \t]*(?:19|20)\d{2})";
            DateTime? dogumDtVal = null;
            var dogumMatch = Regex.Match(ogrAlani, $@"Do[ğg]um\s*Tarihi[ \t]*[:\-|]?[ \t]*{tarihDeseni}", RegexOptions.IgnoreCase);
            if (dogumMatch.Success && TarihCoz(dogumMatch.Groups[1].Value, out var dogumDt))
            {
                dogumDtVal = dogumDt;
                veri.DogumTarihi = dogumDt.ToString("yyyy-MM-dd");
            }
            else if (ogrBolum.Success)
            {
                var dSatir = Regex.Match(ogrAlani, $@"Do[ğg]um\s*Tarihi(?:[^\r\n]*\r?\n){{1,4}}[^\r\n]*?{tarihDeseni}", RegexOptions.IgnoreCase);
                if (dSatir.Success && TarihCoz(dSatir.Groups[1].Value, out var dogumDt2) && dogumDt2.Year <= 2015)
                {
                    dogumDtVal = dogumDt2;
                    veri.DogumTarihi = dogumDt2.ToString("yyyy-MM-dd");
                }
                else
                {
                    foreach (Match tm in Regex.Matches(ogrAlani, $@"\b{tarihDeseni}\b"))
                    {
                        if (TarihCoz(tm.Groups[1].Value, out var dAday) && dAday.Year >= 1950 && dAday.Year <= 2015)
                        {
                            dogumDtVal = dAday;
                            veri.DogumTarihi = dAday.ToString("yyyy-MM-dd");
                            break;
                        }
                    }
                }
            }

            // Kelime sonu kontrolü ile "Bölümünde öğrenim gören..." giriş cümlesini atla
            veri.Bolum = AlanTemizle(
                SatirDegerBul(
                    ogrAlani,
                    @"B[öo]l[üu]m[üu]?(?![\p{L}])",
                    @"^(?:T\.?C\.?|ADI\s*SOYADI|DAHA\s*[ÖO]NCE|DO[ĞG]UM|[ÖO][ĞG]RET[İI]M|\d{9,11})"),
                @"\s+(?:[ÖO][ğg]retim|E-?posta|Tel|S[ıi]n[ıi]f|Daha\s*[ÖO]nce|Ad[ıi]\s*Soyad[ıi]).*$");

            // E-posta (OCR kaynaklı '©' / '®' ve boşluklu '@' gürültüsünü temizler)
            if (ogrBolum.Success)
            {
                veri.Eposta = EpostaBul(ogrAlani);
                veri.KurumEposta = EpostaBul(isverenAlani) ?? EpostaBul(stajAlani);
            }
            else
            {
                var normMailMetin = Regex.Replace(metin, @"[ \t]*(?:@|©|®|\(at\))[ \t]*", "@", RegexOptions.IgnoreCase);
                var epostalar = Regex.Matches(normMailMetin, @"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}");
                if (epostalar.Count > 0) veri.Eposta = epostalar[0].Value;
                if (epostalar.Count > 1) veri.KurumEposta = epostalar[1].Value;
            }

            // Telefon: bölüm bazlı oku; strict değilse '+90 xxx xxx xx xx' biçimine normalize et
            if (ogrBolum.Success)
            {
                veri.TelefonNo = TelefonBul(ogrAlani, out bool ogrStrict);
                if (veri.TelefonNo == null)
                {
                    veri.EkBulgular.Add(new OcrEkBulgu("HATA", "ogrenci.telefon", "Öğrenci telefonu '+90 xxx xxx xx xx' formatında olmalıdır."));
                }
                else if (!ogrStrict)
                {
                    veri.EkBulgular.Add(new OcrEkBulgu("UYARI", "ogrenci.telefon",
                        $"Öğrenci telefonu '+90 xxx xxx xx xx' biçimine normalize edildi ({veri.TelefonNo})."));
                }

                veri.KurumTelefon = TelefonBul(stajAlani, out _) ?? TelefonBul(isverenAlani, out _);
            }
            else
            {
                var strictTelefonlar = Regex.Matches(metin, @"\+90 \d{3} \d{3} \d{2} \d{2}");
                if (strictTelefonlar.Count > 0)
                {
                    veri.TelefonNo = strictTelefonlar[0].Value;
                    if (strictTelefonlar.Count > 1) veri.KurumTelefon = strictTelefonlar[1].Value;
                }
                else
                {
                    var esnekTelefonlar = Regex.Matches(metin, @"(?:\+?\s*90|0)?[\s\-\(]*([2-5]\d{2})[\s\-\)]*(\d{3})[\s\-]*(\d{2})[\s\-]*(\d{2})");
                    if (esnekTelefonlar.Count > 0)
                    {
                        var m0 = esnekTelefonlar[0];
                        veri.TelefonNo = $"+90 {m0.Groups[1].Value} {m0.Groups[2].Value} {m0.Groups[3].Value} {m0.Groups[4].Value}";
                        veri.EkBulgular.Add(new OcrEkBulgu("UYARI", "ogrenci.telefon",
                            $"Öğrenci telefonu '+90 xxx xxx xx xx' biçimine normalize edildi ({veri.TelefonNo})."));
                        if (esnekTelefonlar.Count > 1)
                        {
                            var m1 = esnekTelefonlar[1];
                            veri.KurumTelefon = $"+90 {m1.Groups[1].Value} {m1.Groups[2].Value} {m1.Groups[3].Value} {m1.Groups[4].Value}";
                        }
                    }
                    else
                    {
                        veri.EkBulgular.Add(new OcrEkBulgu("HATA", "ogrenci.telefon", "Öğrenci telefonu '+90 xxx xxx xx xx' formatında olmalıdır."));
                    }
                }
            }

            // Açık adres sırası: Mahalle, Cadde/Sokak, Bina No, Daire No, İlçe/İl
            var ikametAday =
                DegerBul(ogrAlani, @"(?:[İI1l]kametg[âaäåà]h\s*Adresi|[ÖO][ğg]renci\s*Adresi)[ \t]*[:\-|]?[ \t]*([^\r\n|]+)")
                ?? DegerBul(ogrAlani, @"(?<!Kurum\s+)(?<!İşletme\s+)(?<!Isletme\s+)(?<!Firma\s+)(?<!İşveren\s+)(?<!Isveren\s+)Adres[i]?[ \t]*[:\-|]?[ \t]*([^\r\n|]+)");
            if (string.IsNullOrWhiteSpace(ikametAday) || ikametAday.Count(c => c == ',') < 4)
                ikametAday = AdresSatiriBul(ogrAlani) ?? ikametAday;

            veri.IkametgahAdresi = AlanTemizle(
                ikametAday,
                @"\s+(?:Tel(?:efon)?|E-?posta|Kurum|Yetkili|Do[ğg]um|Sa[ğg]l[ıi]k|Staj\s*Yap).*$");

            if (AdresSirasiAyristir(veri.IkametgahAdresi, out var ogrAdres, out var ogrAdresHata))
                veri.OgrenciAdresParcalari = ogrAdres;
            else
                veri.EkBulgular.Add(new OcrEkBulgu("HATA", "ogrenci.adres", ogrAdresHata!));

            // Önce resmî 1-6 kutucuk listesinden işaretli satırı tara ('Xx' dahil)
            foreach (var hamSatir in ogrAlani.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                var sm = Regex.Match(hamSatir, @"^[| \t]*([1-6])[ \t]*[-.)][ \t]*(.+)$");
                if (!sm.Success) continue;
                string govde = sm.Groups[2].Value.Trim();
                if (Regex.IsMatch(govde, @"(?:staj\s*kabul|staj\s*formlar|fazla\s*staj|komisyon)", RegexOptions.IgnoreCase)) continue;
                bool isaretli = Regex.IsMatch(
                    govde,
                    @"(?:[☑✓✔☒]|[\[\(\|][ \t]*[xXvV✓✔\*%#K]+[ \t]*[\]\)\|]|[ \t]+(?:[\[\(\|]?[xX]{1,2}[\]\)\|]?|IX|DX|XK|KX|WX|1X|\[[xX]+|[xX]+\])[ \t]*$)");
                if (!isaretli) continue;

                string secenekMetni = Regex.Replace(
                    govde,
                    @"(?:\s*(?:[☑✓✔☒]|[\[\(\|][ \t]*[xXvV✓✔\*%#K]+[ \t]*[\]\)\|])|[ \t]+(?:[\[\(\|]?[xX]{1,2}[\]\)\|]?|IX|DX|XK|KX|WX|1X|\[[xX]+|[xX]+\]))[ \t]*$",
                    "").Trim();
                if (!string.IsNullOrWhiteSpace(secenekMetni))
                {
                    veri.SaglikYardimiStatusu = secenekMetni;
                    break;
                }
            }

            // İşaretli kutucuk yoksa yalnızca anlamlı sağlık metnini/kodunu al
            if (string.IsNullOrWhiteSpace(veri.SaglikYardimiStatusu))
            {
                var saglikHam = DegerBul(
                    ogrAlani,
                    @"(?m)^[| \t]*Sa[ğg]l[ıi]k\s*(?:Yard[ıi]m[ıi]?\s*Stat[üu]s[üu]|Hizmet(?:i|leri)?\s*Stat[üu]s[üu]|Durumu|G[üu]vence(?:si)?)(?:\s*\(\s*\*\s*\))?[ \t]*[:\-|]?[ \t]*([^\r\n|]+)");
                if (!string.IsNullOrWhiteSpace(saglikHam))
                {
                    var temizSaglik = Regex.Replace(saglikHam.Trim(), @"^[1-6]\s*[\-\(\)]\s*|\)$", "").Trim();
                    bool anlamli = Regex.IsMatch(temizSaglik, @"^[1-5]$")
                        || Regex.IsMatch(temizSaglik, @"(?:sigorta|gss|yabanc|ailesi|kendi|alm[ıi]yor|ba[ğg]-?kur|ssk|emekli|anne-?baba|sosyal\s*g[üu]vence)", RegexOptions.IgnoreCase);
                    if (anlamli
                        && !Regex.IsMatch(temizSaglik, @"(?:almaktay[ıi]m|kapsam[ıi]nday[ıi]m|tabi)", RegexOptions.IgnoreCase))
                    {
                        veri.SaglikYardimiStatusu = temizSaglik switch
                        {
                            "1" => "Kendi sigortasından yararlanıyor",
                            "2" => "Ailesi üzerinden yararlanıyor",
                            "3" => "Sağlık yardımı almıyor",
                            "4" => "Genel Sağlık Sigortası (GSS) kapsamında",
                            "5" => "Yabancı uyruklu öğrenci sigortası",
                            _ => temizSaglik
                        };
                    }
                }
            }

            // 2. Staj Tarihleri & Öğretim Yılı/Dönemi
            var yilDonemMatch = Regex.Match(metin, @"\b(20\d{2})\s*[-/]\s*(20\d{2})\s*(G[üu]z|Bahar|Yaz)\b", RegexOptions.IgnoreCase);
            if (yilDonemMatch.Success)
            {
                veri.OgretimYili = $"{yilDonemMatch.Groups[1].Value}-{yilDonemMatch.Groups[2].Value}";
                veri.OgretimYariyili = yilDonemMatch.Groups[3].Value;
            }
            else
            {
                var yilMatch = Regex.Match(metin, @"\b(20\d{2})\s*[-/]\s*(20\d{2})\b");
                if (yilMatch.Success) veri.OgretimYili = $"{yilMatch.Groups[1].Value}-{yilMatch.Groups[2].Value}";
                var donemMatch = Regex.Match(metin, @"(?:D[öo]nem[i]?|Yar[ıi]y[ıi]l[ıi]?)[ \t]*[:\-|]?[ \t]*(G[üu]z|Bahar|Yaz)", RegexOptions.IgnoreCase);
                if (donemMatch.Success) veri.OgretimYariyili = donemMatch.Groups[1].Value;
            }

            var teslimMatch = Regex.Match(metin, $@"Tesl[i1l]m\s*Tarihi[ \t]*[:\-|]?[ \t]*(?:\r?\n[ \t]*)?{tarihDeseni}", RegexOptions.IgnoreCase);
            if (teslimMatch.Success && TarihCoz(teslimMatch.Groups[1].Value, out var teslimDt))
                veri.BelgedekiTeslimTarihi = teslimDt;

            var basMatch = Regex.Match(stajAlani, $@"(?:Staj\s*)?(?:Ba[şs]l[ae]ng[ıi1l][çc]|Ba[şs]lama)\s*Tarihi[ \t]*[:\-|]?[ \t]*(?:\r?\n[ \t]*)?{tarihDeseni}", RegexOptions.IgnoreCase);
            var bitMatch = Regex.Match(stajAlani, $@"(?:Staj\s*)?B[i1l]t[i1l][şs]\s*Tarihi[ \t]*[:\-|]?[ \t]*(?:\r?\n[ \t]*)?{tarihDeseni}", RegexOptions.IgnoreCase);

            if (basMatch.Success && TarihCoz(basMatch.Groups[1].Value, out var basDt))
                veri.BelgedekiBaslangicTarihi = basDt;
            if (bitMatch.Success && TarihCoz(bitMatch.Groups[1].Value, out var bitDt))
                veri.BelgedekiBitisTarihi = bitDt;

            if (!veri.BelgedekiBaslangicTarihi.HasValue || !veri.BelgedekiBitisTarihi.HasValue)
            {
                var bulunanTarihler = new List<DateTime>();
                foreach (var kaynakTarih in new[] { stajAlani, metin })
                {
                    foreach (Match tm in Regex.Matches(kaynakTarih, $@"\b{tarihDeseni}\b"))
                    {
                        if (TarihCoz(tm.Groups[1].Value, out var dt)
                            && dt != veri.BelgedekiTeslimTarihi
                            && dt != dogumDtVal
                            && dt.Year >= 2020 && dt.Year <= 2035
                            && !bulunanTarihler.Contains(dt))
                        {
                            bulunanTarihler.Add(dt);
                        }
                    }
                    if (bulunanTarihler.Count >= 2) break;
                }
                bulunanTarihler.Sort();
                if (!veri.BelgedekiBaslangicTarihi.HasValue && bulunanTarihler.Count > 0)
                    veri.BelgedekiBaslangicTarihi = bulunanTarihler[0];
                if (!veri.BelgedekiBitisTarihi.HasValue)
                {
                    var bitAday = veri.BelgedekiBaslangicTarihi.HasValue
                        ? bulunanTarihler.FirstOrDefault(d => d > veri.BelgedekiBaslangicTarihi.Value)
                        : (bulunanTarihler.Count > 1 ? bulunanTarihler[1] : default);
                    if (bitAday != default)
                        veri.BelgedekiBitisTarihi = bitAday;
                }
            }

            var gunMatch = Regex.Match(
                stajAlani,
                @"(?:Staj\s*G[üu]n\s*Say[ıi]s[ıi]|Staj\s*S[üu]resi|Toplam\s*(?:[İI][şs]\s*|Staj\s*)?G[üu]n[üu]?|(?<!Yapt[ıi][ğg][ıi]\s+Staj\s+)(?<!Yapt[ıi][ğg][ıi]\s+)G[üu]n\s*Say[ıi]s[ıi])[ \t]*[:\-|]?[ \t]*(?:\r?\n[ \t]*)?(\d{1,3})\b",
                RegexOptions.IgnoreCase);
            if (gunMatch.Success && int.TryParse(gunMatch.Groups[1].Value, out int okunanGun))
                veri.BelgedekiStajGunu = okunanGun;

            // 3. İşveren Bilgileri & Adres Sırası
            veri.KurumAdi = AlanTemizle(
                DegerBul(metin, @"(?:Kurum|[İI][şs]letme|Firma|[İI][şs]veren)[ \t]*(?:Ad[ıi]|Unvan[ıi])[ \t]*[:\-|]?[ \t]*([^\r\n|]+)")
                ?? (resmiStajBolum.Success
                    ? SatirDegerBul(stajAlani, @"^[| \t]*Ad[ıi](?!\s*Soyad[ıi])(?![\p{L}])", @"^(?:Yurtd[ıi][şs][ıi]|Hizmet|Telefon|Staj|\(E\s*[İI]se|H$)")
                    : null),
                @"(?:\s+\(E\s*[İI1l]se.*|\s+(?:Yetkili|Adres|Tel|E-?posta|M[üu]hendis|Yurtd[ıi][şs][ıi]).*)$");

            string? yetkiliAday =
                DegerBul(metin, @"(?:Yetkili\s*Ad[ıi]\s*Soyad[ıi]|[İI][şs]veren\s*Yetkilisi)[ \t]*[:\-|]?[ \t]*([^\r\n|]+)")
                ?? (isverenBolum.Success
                    ? SatirDegerBul(isverenAlani, @"Ad[ıi][ \t]*Soyad[ıi](?![\p{L}])", @"^(?:DAHA\s*[ÖO]NCE|G[öo]rev|Unvan|[İI]mza|Ka[şs]e)|imza\s*/\s*ka[şs]e|\.\.")
                    : null)
                ?? (resmiStajBolum.Success
                    ? SatirDegerBul(stajVeSonrasi, @"Ad[ıi][ \t]*Soyad[ıi](?![\p{L}])", @"^(?:DAHA\s*[ÖO]NCE|G[öo]rev|Unvan|[İI]mza|Ka[şs]e)|imza\s*/\s*ka[şs]e|\.\.")
                    : null);
            veri.KurumYetkili = AlanTemizle(
                yetkiliAday,
                @"(?:\s+(?:Adres|Tel|E-?posta|Unvan|G[öo]rev|[İI]mza).*|\s+(?-i:[\p{Lu}]{3,}(?:\s+[\p{Lu}]{3,}){0,5}\s+(?:A\.?[ŞS]\.?|LTD\.?\s*[ŞS]T[İI]\.?|SAN\.?|T[İI]C\.?)).*)$");
            if (!string.IsNullOrWhiteSpace(veri.KurumYetkili)
                && string.Equals(veri.KurumYetkili, veri.AdSoyad, StringComparison.OrdinalIgnoreCase))
            {
                veri.KurumYetkili = null;
            }

            var kurumAdresAday =
                DegerBul(metin, @"(?:Kurum|[İI][şs]letme|Firma|[İI][şs]veren)[ \t]*Adresi[ \t]*[:\-|]?[ \t]*([^\r\n|]+)")
                ?? (resmiStajBolum.Success
                    ? SatirDegerBul(stajAlani, @"Adres\s*Bilgisi(?![\p{L}])", @"^(?:Tel|E-?posta|Yetkili|M[üu]hendis|[İI][şs]veren|Ad[ıi]\s*Soyad[ıi])")
                    : null);
            if (string.IsNullOrWhiteSpace(kurumAdresAday) || kurumAdresAday.Count(c => c == ',') < 4)
                kurumAdresAday = AdresSatiriBul(stajAlani, veri.IkametgahAdresi) ?? kurumAdresAday;

            veri.KurumAdresi = AlanTemizle(kurumAdresAday, @"\s+(?:Tel(?:efon)?|E-?posta|Yetkili|M[üu]hendis).*$");

            if (AdresSirasiAyristir(veri.KurumAdresi, out var kurumAdres, out var kurumAdresHata))
                veri.KurumAdresParcalari = kurumAdres;
            else
                veri.EkBulgular.Add(new OcrEkBulgu("HATA", "isveren.adres", kurumAdresHata!));

            var muhMatch = Regex.Match(stajAlani, @"M[üu]hendis\s*Say[ıi]s[ıi][ \t]*[:\-|]?[ \t]*(?:\r?\n[ \t]*)?(\d{1,4})", RegexOptions.IgnoreCase);
            if (muhMatch.Success && int.TryParse(muhMatch.Groups[1].Value, out int muhSayisi))
                veri.MuhendisSayisi = muhSayisi;

            veri.MuhendisMezunBolum = DegerBul(metin, @"Mezun\s*Oldu[ğg]u\s*B[öo]l[üu]m[ \t]*[:\-|]?[ \t]*([^\r\n|]+)");

            // 4. İmza ve Kaşe Kuralları (Etiket kelimelerini yanlış pozitif saymadan değer + görsel mürekkep kontrolü)
            var ogrenciOnayAlani = DegerBul(metin, @"[ÖO][ğg]renci[ \t]*(?:Onay[ıi]|[İI]mza(?:s[ıi])?)[ \t]*[:\-|][ \t]*([^\r\n|]{0,80})");
            var danismanOnayAlani = DegerBul(metin, @"(?:Dan[ıi][şs]man|Staj[ \t]*Komisyonu)[ \t]*(?:Onay[ıi]|[İI]mza(?:s[ıi])?)[ \t]*[:\-|][ \t]*([^\r\n|]{0,80})");

            veri.OgrenciOnayiDoluMu = !OnayAlaniBosMu(ogrenciOnayAlani);
            veri.DanismanOnayiDoluMu = !OnayAlaniBosMu(danismanOnayAlani);

            var (metinImza, metinKase) = IsverenOnayMetinAnaliz(metin);
            veri.IsverenImzaDoluMu = metinImza || gorselImza;
            veri.IsverenKaseDoluMu = metinKase || gorselKase;

            if (gorselKullanildi && !veri.IsverenImzaDoluMu && !veri.IsverenKaseDoluMu)
            {
                veri.EkBulgular.Add(new OcrEkBulgu("UYARI", "ocr.kase_imza_uyari",
                    "Görsel üzerinde renkli (mavi/kırmızı) ıslak imza veya kaşe izi tespit edilemedi. Siyah-beyaz tarama ise yönetici görsel kontrolü yapmalıdır."));
            }

            return veri;
        }

        private static bool OnayAlaniBosMu(string? deger)
        {
            if (string.IsNullOrWhiteSpace(deger)) return true;
            string temiz = Regex.Replace(deger, @"\(?\s*(?:bo[şs](?:\s*b[ıi]rak[ıi]lacak)?|imza|tarih|ka[şs]e|ad[ıi]?\s*soyad[ıi]?)\s*\)?", "", RegexOptions.IgnoreCase);
            temiz = Regex.Replace(temiz, @"[\s_\-\.:/|]+", "");
            return string.IsNullOrWhiteSpace(temiz);
        }

        private static (bool Imza, bool Kase) IsverenOnayMetinAnaliz(string metin)
        {
            bool imza = false;
            bool kase = false;
            var satirlar = metin.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

            for (int i = 0; i < satirlar.Length; i++)
            {
                var satir = satirlar[i];
                if (!Regex.IsMatch(satir, @"(?:[İI][şs]veren|Kurum\s*Yetkilisi|Firma\s*Yetkilisi).*(?:Onay|İmza|Imza|Ka[şs]e)", RegexOptions.IgnoreCase))
                    continue;

                // Yalnızca etiket sonrası değer kısmını incele (başlık kelimeleri yanlış pozitif üretmesin)
                string deger = string.Empty;
                var ayrac = Regex.Match(satir, @"[:|]\s*(.+)$");
                if (ayrac.Success)
                    deger = ayrac.Groups[1].Value.Trim();

                // Hemen altındaki en fazla 2 satır başka bir onay başlığı değilse değer/kaşe metni olarak ekle
                for (int j = 1; j <= 2 && i + j < satirlar.Length; j++)
                {
                    var sonraki = satirlar[i + j];
                    if (Regex.IsMatch(sonraki, @"^(?:[ÖO][ğg]renci|Dan[ıi][şs]man|Staj\s*Komisyonu|B[öo]l[üu]m\s*Ba[şs]kan)", RegexOptions.IgnoreCase))
                        break;
                    deger += " " + sonraki;
                }

                string etiket = ayrac.Success ? satir[..ayrac.Index] : satir;
                bool imzaEtiketi = Regex.IsMatch(etiket, @"(?:[İI]mza|Onay)", RegexOptions.IgnoreCase);
                bool kaseEtiketi = Regex.IsMatch(etiket, @"(?:Ka[şs]e|M[üu]h[üu]r|Onay)", RegexOptions.IgnoreCase);

                bool negatifImza = Regex.IsMatch(deger, @"(?:imzas[ıi]z|[ıi]mza\s*(?:yok|eksik|bo[şs]))", RegexOptions.IgnoreCase);
                bool negatifKase = Regex.IsMatch(deger, @"(?:ka[şs]esiz|ka[şs]e\s*(?:yok|eksik|bo[şs]))", RegexOptions.IgnoreCase);

                if (!negatifImza && imzaEtiketi &&
                    Regex.IsMatch(deger, @"(?:[İI]mzal[ıi]|Onayland[ıi]|e-?[İI]mza|[İI]slak\s*[İI]mza|[İI]mza\s*(?:var|mevcut|tamam)|✓|✔|☑|\[x\])", RegexOptions.IgnoreCase))
                {
                    imza = true;
                }

                if (!negatifKase && kaseEtiketi &&
                    Regex.IsMatch(deger, @"(?:Ka[şs]eli|M[üu]h[üu]r(?:l[üu])?|Ltd\.?|A\.?[ŞS]\.?|Tic\.?\s*Ltd|San\.?\s*(?:ve\s*)?Tic|Vergi\s*(?:Dairesi|No)|VKN|MERS[İI]S|Ka[şs]e\s*(?:var|mevcut|tamam)|✓|✔|☑|\[x\])", RegexOptions.IgnoreCase))
                {
                    kase = true;
                }

                // "İmza ve Kaşe: Var" veya "İşveren Onayı: Mevcut" gibi kısa ifadeler
                if (!negatifImza && !negatifKase && Regex.IsMatch(deger, @"^\s*(?:var|mevcut|tamam|onayl[ıi])\s*$", RegexOptions.IgnoreCase))
                {
                    if (Regex.IsMatch(etiket, @"[İI]mza", RegexOptions.IgnoreCase)) imza = true;
                    if (Regex.IsMatch(etiket, @"Ka[şs]e", RegexOptions.IgnoreCase)) kase = true;
                }
            }

            return (imza, kase);
        }

        public static bool KimlikGecerliMi(string? kimlik, string? uyruk)
        {
            if (string.IsNullOrWhiteSpace(kimlik) || !Regex.IsMatch(kimlik, @"^\d{11}$"))
                return false;

            bool tcMi = string.Equals(uyruk?.Trim(), "TC", StringComparison.OrdinalIgnoreCase)
                     || string.Equals(uyruk?.Trim(), "T.C.", StringComparison.OrdinalIgnoreCase);

            return tcMi
                ? kimlik[0] != '0' && !kimlik.StartsWith("99", StringComparison.Ordinal)
                : !string.IsNullOrWhiteSpace(uyruk) && kimlik.StartsWith("99", StringComparison.Ordinal);
        }

        public static bool AdresSirasiAyristir(string? hamAdres, out YapilandirilmisAdres adres, out string? hata)
        {
            adres = new YapilandirilmisAdres(null, null, null, null, null, null);
            hata = null;

            if (string.IsNullOrWhiteSpace(hamAdres))
            {
                hata = "Açık adres boş olamaz ('Mahalle, Cadde/Sokak, Bina No, Daire No, İlçe/İl' sırasıyla yazılmalıdır).";
                return false;
            }

            var parcalar = hamAdres.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
            if (parcalar.Length < 5)
            {
                hata = "Açık adres 'Mahalle, Cadde/Sokak, Bina No, Daire No, İlçe/İl' biçiminde 5 bölümden oluşmalıdır.";
                return false;
            }

            string mahalle = parcalar[0];
            string caddeSokak = parcalar[1];
            string binaNo = Regex.Replace(parcalar[2], @"^(?:Bina\s*No|No)\s*[:\.]?\s*", "", RegexOptions.IgnoreCase).Trim();
            string daireNo = Regex.Replace(parcalar[3], @"^(?:Daire\s*No|Daire|D)\s*[:\.]?\s*", "", RegexOptions.IgnoreCase).Trim();

            var ilceIl = parcalar[4].Split(new[] { '/', '-' }, StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
            string? ilce = ilceIl.Length >= 1 ? ilceIl[0] : (parcalar.Length >= 6 ? parcalar[4] : null);
            string? il = ilceIl.Length >= 2 ? ilceIl[1] : (parcalar.Length >= 6 ? parcalar[5] : null);

            bool siraDogru =
                !string.IsNullOrWhiteSpace(mahalle) &&
                !string.IsNullOrWhiteSpace(caddeSokak) &&
                !string.IsNullOrWhiteSpace(binaNo) &&
                !string.IsNullOrWhiteSpace(daireNo) &&
                !string.IsNullOrWhiteSpace(ilce) &&
                !string.IsNullOrWhiteSpace(il);

            adres = new YapilandirilmisAdres(mahalle, caddeSokak, binaNo, daireNo, ilce, il);

            if (!siraDogru)
            {
                hata = "Açık adres sırası hatalı. Beklenen sıra: 'Mahalle, Cadde/Sokak, Bina No, Daire No, İlçe/İl'.";
                return false;
            }

            return true;
        }

        private static string? SatirDegerBul(string kaynak, string etiketDeseni, string? atlaDeseni = null)
        {
            if (string.IsNullOrWhiteSpace(kaynak)) return null;
            var satirlar = kaynak.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

            for (int i = 0; i < satirlar.Length; i++)
            {
                var m = Regex.Match(satirlar[i], etiketDeseni, RegexOptions.IgnoreCase);
                if (!m.Success) continue;

                string kalan = satirlar[i][(m.Index + m.Length)..].Trim();
                kalan = Regex.Replace(kalan, @"^[:\-|]+\s*", "").Trim();
                if (!string.IsNullOrWhiteSpace(kalan) && (atlaDeseni == null || !Regex.IsMatch(kalan, atlaDeseni, RegexOptions.IgnoreCase)))
                    return kalan;

                for (int j = 1; j <= 3 && i + j < satirlar.Length; j++)
                {
                    var aday = Regex.Replace(satirlar[i + j], @"^[:\-|]+\s*", "").Trim();
                    if (string.IsNullOrWhiteSpace(aday)) continue;
                    if (atlaDeseni != null && Regex.IsMatch(aday, atlaDeseni, RegexOptions.IgnoreCase)) continue;
                    return aday;
                }
            }
            return null;
        }

        private static string? AdresSatiriBul(string? kaynak, string? haricAdres = null)
        {
            if (string.IsNullOrWhiteSpace(kaynak)) return null;
            string? yedek = null;
            foreach (var ham in kaynak.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                var satir = Regex.Replace(ham, @"^[|:\-\s]+", "").Trim();
                if (satir.Count(c => c == ',') < 4) continue;
                if (Regex.IsMatch(satir, @"(?:V\.?D\.?|Tic\.?\s*Sic|Tel(?:efon)?\s*:|E-?posta\s*:|Sa[ğg]l[ıi]k\s*Yard|Sigorta)", RegexOptions.IgnoreCase)) continue;
                if (!string.IsNullOrWhiteSpace(haricAdres) && string.Equals(satir, haricAdres, StringComparison.OrdinalIgnoreCase)) continue;
                if (Regex.IsMatch(satir, @"(?:Mah\.?|Mahalle|Cad\.?|Cadde|Sok\.?|Sk\.?|Blv\.?|Bulvar)", RegexOptions.IgnoreCase))
                    return satir;
                if (yedek == null && Regex.IsMatch(satir, @"\S+\s*/\s*\S+") && Regex.IsMatch(satir, @"\d"))
                    yedek = satir;
            }
            return yedek;
        }

        private static string? EpostaBul(string? kaynak)
        {
            if (string.IsNullOrWhiteSpace(kaynak)) return null;
            var norm = Regex.Replace(kaynak, @"[ \t]*(?:@|©|®|\(at\))[ \t]*", "@", RegexOptions.IgnoreCase);
            var m = Regex.Match(norm, @"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}");
            return m.Success ? m.Value : null;
        }

        private static string? TelefonBul(string? kaynak, out bool strictMi)
        {
            strictMi = false;
            if (string.IsNullOrWhiteSpace(kaynak)) return null;
            var s = Regex.Match(kaynak, @"\+90 \d{3} \d{3} \d{2} \d{2}");
            if (s.Success)
            {
                strictMi = true;
                return s.Value;
            }
            var e = Regex.Match(kaynak, @"(?:\+?\s*90|0)?[\s\-\(]*([2-5]\d{2})[\s\-\)]*(\d{3})[\s\-]*(\d{2})[\s\-]*(\d{2})");
            if (e.Success)
                return $"+90 {e.Groups[1].Value} {e.Groups[2].Value} {e.Groups[3].Value} {e.Groups[4].Value}";
            return null;
        }

        private static string? DegerBul(string metin, string desen)
        {
            var m = Regex.Match(metin, desen, RegexOptions.IgnoreCase);
            if (!m.Success) return null;
            var val = m.Groups[1].Value.Trim();
            val = Regex.Replace(val, @"^[:\-|]+\s*", "").Trim();
            return string.IsNullOrWhiteSpace(val) ? null : val;
        }

        private static string? AlanTemizle(string? deger, string kesimDeseni)
        {
            if (string.IsNullOrWhiteSpace(deger)) return null;
            var temiz = Regex.Replace(deger, kesimDeseni, "", RegexOptions.IgnoreCase).Trim();
            temiz = Regex.Replace(temiz, @"\s+", " ");
            return string.IsNullOrWhiteSpace(temiz) ? null : temiz;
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

        private static bool TarihCoz(string? s, out DateTime dt)
        {
            dt = default;
            if (string.IsNullOrWhiteSpace(s)) return false;
            string norm = Regex.Replace(s.Trim(), @"\s*([./\-])\s*", "$1");
            return DateTime.TryParseExact(
                norm,
                new[]
                {
                    "dd.MM.yyyy", "d.M.yyyy", "dd.M.yyyy", "d.MM.yyyy",
                    "dd/MM/yyyy", "d/M/yyyy", "dd/M/yyyy", "d/MM/yyyy",
                    "dd-MM-yyyy", "d-M-yyyy",
                    "yyyy-MM-dd", "yyyy/MM/dd", "yyyy.MM.dd", "yyyy-M-d"
                },
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out dt);
        }

        private sealed class PdfGorselDinleyici : IEventListener
        {
            public List<(byte[] Bytes, int Genislik, int Yukseklik)> Gorseller { get; } = new();

            public void EventOccurred(IEventData data, EventType type)
            {
                if (type != EventType.RENDER_IMAGE || data is not ImageRenderInfo info)
                    return;

                try
                {
                    PdfImageXObject? img = info.GetImage();
                    if (img == null) return;
                    int w = (int)Math.Round(img.GetWidth());
                    int h = (int)Math.Round(img.GetHeight());
                    if (w < 100 || h < 100) return;

                    byte[] bytes;
                    try { bytes = img.GetImageBytes(true); }
                    catch { bytes = img.GetImageBytes(false); }

                    if (bytes != null && bytes.Length > 0)
                        Gorseller.Add((bytes, w, h));
                }
                catch
                {
                    // Tek bir görselin okunamaması diğer sayfaları etkilemesin
                }
            }

            public ICollection<EventType> GetSupportedEvents()
                => new HashSet<EventType> { EventType.RENDER_IMAGE };
        }
    }
}
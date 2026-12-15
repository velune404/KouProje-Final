using System.Data;
using Microsoft.Data.SqlClient;

namespace StajYönetimSistemi.Services
{
    public record BildirimItem(
        long Id,
        int? OgrenciId,
        int? EvrakId,
        string Tur,
        string Baslik,
        string Mesaj,
        bool OkunduMu,
        string OlusturmaTarihi,
        string OgrenciAdSoyad,
        string OgrenciNo);

    public class BildirimServisi
    {
        private readonly StajVeritabaniServisi _db;
        private static volatile bool _altyapiHazir;
        private static readonly SemaphoreSlim _kilit = new(1, 1);

        public BildirimServisi(StajVeritabaniServisi db)
        {
            _db = db;
        }

        private async Task AltyapiyiHazirlaAsync(SqlConnection conn)
        {
            if (_altyapiHazir) return;

            await _kilit.WaitAsync();
            try
            {
                if (_altyapiHazir) return;

                var komutlar = new[]
                {
                    @"IF OBJECT_ID('staj.Bildirimler', 'U') IS NOT NULL AND COL_LENGTH('staj.Bildirimler', 'HedefRol') IS NULL
                      BEGIN
                          ALTER TABLE staj.Bildirimler
                          ADD HedefRol varchar(20) NOT NULL CONSTRAINT DF_Bildirimler_HedefRol DEFAULT 'ROLE_STUDENT';
                      END",

                    @"CREATE OR ALTER PROCEDURE staj.BildirimleriGetir
                        @KullaniciId int,
                        @Rol varchar(20)
                    AS
                    BEGIN
                        SET NOCOUNT ON;

                        IF @Rol = 'ROLE_ADMIN'
                        BEGIN
                            SELECT
                                b.BildirimId AS Id,
                                b.OgrenciId,
                                b.EvrakId,
                                b.Tur,
                                b.Baslik,
                                b.Mesaj,
                                b.OkunduMu,
                                CONVERT(varchar(16), DATEADD(HOUR, 3, b.Olusturma), 120) AS OlusturmaTarihi,
                                k.AdSoyad AS OgrenciAdSoyad,
                                k.OgrenciNo
                            FROM staj.Bildirimler b
                            LEFT JOIN dbo.Kullanicilar k ON k.Id = b.OgrenciId
                            WHERE b.HedefRol = 'ROLE_ADMIN'
                            ORDER BY b.OkunduMu ASC, b.BildirimId DESC;
                        END
                        ELSE
                        BEGIN
                            SELECT
                                b.BildirimId AS Id,
                                b.OgrenciId,
                                b.EvrakId,
                                b.Tur,
                                b.Baslik,
                                b.Mesaj,
                                b.OkunduMu,
                                CONVERT(varchar(16), DATEADD(HOUR, 3, b.Olusturma), 120) AS OlusturmaTarihi,
                                k.AdSoyad AS OgrenciAdSoyad,
                                k.OgrenciNo
                            FROM staj.Bildirimler b
                            LEFT JOIN dbo.Kullanicilar k ON k.Id = b.OgrenciId
                            WHERE b.OgrenciId = @KullaniciId
                              AND ISNULL(b.HedefRol, 'ROLE_STUDENT') = 'ROLE_STUDENT'
                            ORDER BY b.OkunduMu ASC, b.BildirimId DESC;
                        END
                    END;",

                    @"CREATE OR ALTER PROCEDURE staj.BildirimOkunduIsaretle
                        @KullaniciId int,
                        @Rol varchar(20),
                        @BildirimId bigint = NULL
                    AS
                    BEGIN
                        SET NOCOUNT ON;

                        IF @Rol = 'ROLE_ADMIN'
                        BEGIN
                            UPDATE staj.Bildirimler
                            SET OkunduMu = 1,
                                OkunmaZamani = COALESCE(OkunmaZamani, SYSUTCDATETIME())
                            WHERE HedefRol = 'ROLE_ADMIN'
                              AND OkunduMu = 0
                              AND (@BildirimId IS NULL OR BildirimId = @BildirimId);
                        END
                        ELSE
                        BEGIN
                            UPDATE staj.Bildirimler
                            SET OkunduMu = 1,
                                OkunmaZamani = COALESCE(OkunmaZamani, SYSUTCDATETIME())
                            WHERE OgrenciId = @KullaniciId
                              AND ISNULL(HedefRol, 'ROLE_STUDENT') = 'ROLE_STUDENT'
                              AND OkunduMu = 0
                              AND (@BildirimId IS NULL OR BildirimId = @BildirimId);
                        END
                    END;",

                    @"CREATE OR ALTER PROCEDURE staj.OgrenciTeyitKaydet
                        @OgrenciId int,
                        @EvrakId int,
                        @OnaylandiMi bit,
                        @Aciklama nvarchar(500) = NULL
                    AS
                    BEGIN
                        SET NOCOUNT ON; SET XACT_ABORT ON;

                        BEGIN TRAN;

                        EXEC staj.EslesmeTeyitEt
                            @OgrenciId = @OgrenciId,
                            @EvrakId = @EvrakId,
                            @OnayliyorMu = @OnaylandiMi,
                            @Not = @Aciklama;

                        IF @OnaylandiMi = 1
                        BEGIN
                            IF NOT EXISTS (
                                SELECT 1 FROM staj.Bildirimler
                                WHERE EvrakId = @EvrakId AND HedefRol = 'ROLE_ADMIN' AND Tur = 'TAMAMLANDI'
                                  AND Olusturma >= DATEADD(SECOND, -10, SYSUTCDATETIME())
                            )
                            BEGIN
                                INSERT INTO staj.Bildirimler (OgrenciId, EvrakId, Tur, Baslik, Mesaj, HedefRol)
                                VALUES (
                                    @OgrenciId,
                                    @EvrakId,
                                    'TAMAMLANDI',
                                    N'Öğrenci eşleşme teyidi tamamlandı',
                                    N'Öğrenci EK-16 bilgilerini onayladı ve başvuru Tamamlandı olarak kilitlendi.',
                                    'ROLE_ADMIN'
                                );
                            END
                        END
                        ELSE
                        BEGIN
                            DECLARE @itirazNotu nvarchar(500) = COALESCE(NULLIF(TRIM(@Aciklama), N''), N'Öğrenci OCR eşleşme bilgilerinde uyumsuzluk bildirdi.');
                            INSERT INTO staj.Bildirimler (OgrenciId, EvrakId, Tur, Baslik, Mesaj, HedefRol)
                            VALUES (
                                @OgrenciId,
                                @EvrakId,
                                'YONETICI_ISLEMI',
                                N'Öğrenci eşleşme bilgilerine itiraz etti',
                                @itirazNotu,
                                'ROLE_ADMIN'
                            );
                        END

                        COMMIT;
                    END;",

                    @"CREATE OR ALTER TRIGGER staj.TR_Basvurular_OtomatikBildirim
                    ON staj.Basvurular
                    AFTER INSERT, UPDATE
                    AS
                    BEGIN
                        SET NOCOUNT ON;

                        -- Yeni başvuru yüklendiğinde hem yöneticiye hem öğrenciye bildirim
                        INSERT INTO staj.Bildirimler (OgrenciId, EvrakId, Tur, Baslik, Mesaj, HedefRol)
                        SELECT
                            e.OgrenciId,
                            i.EvrakId,
                            'YONETICI_ISLEMI',
                            N'Yeni EK-16 başvurusu yüklendi',
                            CONCAT(ISNULL(k.AdSoyad, N'Öğrenci'), N' (', ISNULL(k.OgrenciNo, N'-'), N') yeni bir EK-16 staj başvurusu yükledi.'),
                            'ROLE_ADMIN'
                        FROM inserted i
                        LEFT JOIN deleted d ON d.EvrakId = i.EvrakId
                        JOIN dbo.Evraklar e ON e.Id = i.EvrakId
                        LEFT JOIN dbo.Kullanicilar k ON k.Id = e.OgrenciId
                        WHERE d.EvrakId IS NULL;

                        INSERT INTO staj.Bildirimler (OgrenciId, EvrakId, Tur, Baslik, Mesaj, HedefRol)
                        SELECT
                            e.OgrenciId,
                            i.EvrakId,
                            'YONETICI_ISLEMI',
                            N'EK-16 belgeniz alındı',
                            N'Başvurunuz sisteme kaydedildi ve OCR doğrulama sürecine alındı.',
                            'ROLE_STUDENT'
                        FROM inserted i
                        LEFT JOIN deleted d ON d.EvrakId = i.EvrakId
                        JOIN dbo.Evraklar e ON e.Id = i.EvrakId
                        WHERE d.EvrakId IS NULL;

                        -- Durum değişikliklerinde otomatik bildirim
                        INSERT INTO staj.Bildirimler (OgrenciId, EvrakId, Tur, Baslik, Mesaj, HedefRol)
                        SELECT
                            e.OgrenciId,
                            i.EvrakId,
                            CASE i.Durum
                                WHEN N'Onaylandı' THEN 'ESLESME_TEYIT_BEKLIYOR'
                                WHEN N'Hatalı / Eksik' THEN 'HATALI_EKSIK'
                                WHEN N'Reddedildi' THEN 'EVRAK_REDDEDILDI'
                                WHEN N'Tamamlandı' THEN 'TAMAMLANDI'
                                ELSE 'YONETICI_ISLEMI'
                            END,
                            CASE i.Durum
                                WHEN N'İnceleniyor' THEN N'Başvurunuz incelemeye alındı'
                                WHEN N'Hatalı / Eksik' THEN N'Belgenizde eksik veya hatalı alan tespit edildi'
                                WHEN N'Onaylandı' THEN N'Belgeniz onaylandı, teyit bekleniyor'
                                WHEN N'Reddedildi' THEN N'Evrağınız reddedildi'
                                WHEN N'Tamamlandı' THEN N'Başvurunuz tamamlandı'
                                ELSE N'Başvuru durumu güncellendi'
                            END,
                            CASE i.Durum
                                WHEN N'İnceleniyor' THEN N'Yönetici EK-16 belgenizi incelemeye aldı.'
                                WHEN N'Hatalı / Eksik' THEN N'Lütfen OCR raporundaki uyarıları kontrol ederek belgenizi güncelleyin.'
                                WHEN N'Onaylandı' THEN N'Yönetici incelemesi tamamlandı. Lütfen OCR Raporu sayfasından bilgilerinizi teyit ediniz.'
                                WHEN N'Reddedildi' THEN COALESCE(NULLIF(TRIM(i.RedNedeni), N''), N'Evrağınız yönetici tarafından reddedildi.')
                                WHEN N'Tamamlandı' THEN N'Başvurunuz Tamamlandı statüsüne geçti ve kilitlendi.'
                                ELSE CONCAT(N'Başvuru durumunuz güncellendi: ', i.Durum)
                            END,
                            'ROLE_STUDENT'
                        FROM inserted i
                        JOIN deleted d ON d.EvrakId = i.EvrakId
                        JOIN dbo.Evraklar e ON e.Id = i.EvrakId
                        WHERE i.Durum <> d.Durum
                          AND NOT EXISTS (
                              SELECT 1 FROM staj.Bildirimler b
                              WHERE b.EvrakId = i.EvrakId
                                AND b.OgrenciId = e.OgrenciId
                                AND ISNULL(b.HedefRol, 'ROLE_STUDENT') = 'ROLE_STUDENT'
                                AND b.Olusturma >= DATEADD(SECOND, -5, SYSUTCDATETIME())
                          );

                        -- Tamamlandı statüsünde yöneticiye bildirim
                        INSERT INTO staj.Bildirimler (OgrenciId, EvrakId, Tur, Baslik, Mesaj, HedefRol)
                        SELECT
                            e.OgrenciId,
                            i.EvrakId,
                            'TAMAMLANDI',
                            N'Başvuru Tamamlandı olarak kilitlendi',
                            CONCAT(ISNULL(k.AdSoyad, N'Öğrenci'), N' (', ISNULL(k.OgrenciNo, N'-'), N') başvurusunu teyit etti; EK-17 üretimine hazır.'),
                            'ROLE_ADMIN'
                        FROM inserted i
                        JOIN deleted d ON d.EvrakId = i.EvrakId
                        JOIN dbo.Evraklar e ON e.Id = i.EvrakId
                        LEFT JOIN dbo.Kullanicilar k ON k.Id = e.OgrenciId
                        WHERE i.Durum <> d.Durum
                          AND i.Durum = N'Tamamlandı'
                          AND NOT EXISTS (
                              SELECT 1 FROM staj.Bildirimler b
                              WHERE b.EvrakId = i.EvrakId
                                AND b.HedefRol = 'ROLE_ADMIN'
                                AND b.Tur = 'TAMAMLANDI'
                                AND b.Olusturma >= DATEADD(SECOND, -5, SYSUTCDATETIME())
                          );
                    END;"
                };

                foreach (var sql in komutlar)
                {
                    await using var cmd = new SqlCommand(sql, conn);
                    await cmd.ExecuteNonQueryAsync();
                }

                _altyapiHazir = true;
            }
            catch
            {
                // Kısıtlı veritabanı kullanıcısı ile bağlanıldıysa mevcut prosedürlerle devam et
            }
            finally
            {
                _kilit.Release();
            }
        }

        public async Task<List<BildirimItem>> BildirimleriGetirAsync(int kullaniciId, string rol)
        {
            var liste = new List<BildirimItem>();
            await using var conn = _db.BaglantiAc();
            await conn.OpenAsync();
            await AltyapiyiHazirlaAsync(conn);

            await using var cmd = new SqlCommand("staj.BildirimleriGetir", conn)
            {
                CommandType = CommandType.StoredProcedure
            };
            cmd.Parameters.AddWithValue("@KullaniciId", kullaniciId);
            cmd.Parameters.AddWithValue("@Rol", rol);

            await using var r = await cmd.ExecuteReaderAsync();
            while (await r.ReadAsync())
            {
                liste.Add(new BildirimItem(
                    Id: Convert.ToInt64(r.GetValue(0)),
                    OgrenciId: r.IsDBNull(1) ? null : r.GetInt32(1),
                    EvrakId: r.IsDBNull(2) ? null : r.GetInt32(2),
                    Tur: r.IsDBNull(3) ? "" : r.GetString(3),
                    Baslik: r.IsDBNull(4) ? "" : r.GetString(4),
                    Mesaj: r.IsDBNull(5) ? "" : r.GetString(5),
                    OkunduMu: !r.IsDBNull(6) && r.GetBoolean(6),
                    OlusturmaTarihi: r.IsDBNull(7) ? "" : r.GetString(7),
                    OgrenciAdSoyad: r.IsDBNull(8) ? "" : r.GetString(8),
                    OgrenciNo: r.IsDBNull(9) ? "" : r.GetString(9)
                ));
            }
            return liste;
        }

        public async Task OkunduIsaretleAsync(int kullaniciId, string rol, long? bildirimId = null)
        {
            await using var conn = _db.BaglantiAc();
            await conn.OpenAsync();
            await AltyapiyiHazirlaAsync(conn);

            await using var cmd = new SqlCommand("staj.BildirimOkunduIsaretle", conn)
            {
                CommandType = CommandType.StoredProcedure
            };
            cmd.Parameters.AddWithValue("@KullaniciId", kullaniciId);
            cmd.Parameters.AddWithValue("@Rol", rol);
            cmd.Parameters.AddWithValue("@BildirimId", (object?)bildirimId ?? DBNull.Value);
            await cmd.ExecuteNonQueryAsync();
        }
    }
}
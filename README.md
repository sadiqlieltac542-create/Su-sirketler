# Su şirkətləri — Render

EAS su, Loğman su və Xəfif su ilk açılışda yaradılır. İdarəçi yeni şirkət, şirkət sahibi və sürücü hesabı əlavə edə bilər.

Şirkət sahibi sifariş yaradarkən sürücü seçə bilər. Çatdırılmamış sifarişdə sürücünü dəyişmək üçün «Təyinatı saxla» düyməsindən istifadə edin. İdarəçi bütün şirkətlərin, şirkət sahibi isə öz şirkətinin sifarişlərinə sürücü təyin edə bilər. Sürücü «Mənim sifarişlərim» ekranında şirkətindən asılı olmayaraq yalnız öz adına verilən sifarişləri görür və çatdırılmış kimi qeyd edə bilir. Köhnə sifarişlər saxlanılır, təyinatı olmayan sifarişlər sürücü seçilənədək sürücü ekranında görünmür.

Render Blueprint qovluğun kökündəki render.yaml faylını oxuyur. Qovluğu özəl Git deposuna yerləşdirin, Render panelində həmin deponu Blueprint kimi seçin və SU_ADMIN_PASSWORD üçün ən azı 12 simvoldan ibarət şifrə təyin edin. İlkin giriş adı eltac-dır. Parolu kodda və ya Git deposunda saxlamayın. Hesab ilk açılışda yaradılır. Sonradan mühit dəyişənini dəyişmək mövcud şifrəni dəyişmir.

Blueprint Frankfurt regionunda Starter xidmət və 1 GB davamlı disk yaradır. Xidmət və disk ödənişlidir. Render-in verdiyi onrender.com ünvanından istifadə edilir.

SQLite bazası /var/data/su.sqlite3 ünvanında saxlanır. İlk quraşdırma boş baza ilə başlayır. ChatGPT Sites-da yüklənmiş məlumatlar varsa, onları yeni bazaya ayrıca köçürmək lazımdır.

Excel-in ilk vərəqində Ad soyad, Telefon və Ünvan sütunları olmalıdır. Telefon nömrələrini mətn formatında saxlayın. İdarəçi hər faylın şirkətini seçir və idxaldan əvvəl göstərilən şirkət, fayl adı və müştəri sayını yoxlayır.

«Baza Pure life MMC.xlsx» faylını idxal edərkən Loğman su şirkətini seçin. «Müştəri» və «Əlaqə nömrəsi» başlıqları qəbul edilir. Borc, Tara sayı, Konum və Qiymət sütunları varsa, yeni müştəri qeydinə köçürülür. Eyni şirkətdə adı, telefon nömrəsi və ünvanı eyni olan mövcud qeyd saxlanılır.

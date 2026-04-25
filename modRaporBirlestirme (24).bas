Attribute VB_Name = "modRaporBirlestirme"
Option Explicit

' ============================================================
' LC Waikiki Rapor Birlestirme Araci v1.3
' Tek gecisli (single-pass) mimari
' Dosyalar sadece 1 kez acilir, veri bellekte tutulur
' ============================================================

Private Const LOG_START_ROW As Long = 9
Private logRow As Long

' ============================================================
' TOPLAMA SISTEMI ON EK LISTELERI (MANUEL DUZENLEME ICIN)
' Yeni bir on ek eklemek icin: virgulle ayir, tirnak icinde kalsin
' Ornek: "54,55,56,57,58"
' ============================================================
Private Const SORTER_ONEKLERI As String = "54,55,56,57"
Private Const FULLCASE_ONEKLERI As String = "10,90,91,92,93,94,97"

' ============================================================
' ETIKET KURALLARI (MANUEL DUZENLEME ICIN)
' Bir koli "etiket olmasi gereken" kabul edilir eger:
'   - Parti Tanim asagidaki kelimelerden birini iceriyorsa, VEYA
'   - Ulke asagidaki listedeyse
' Yeni eklemek icin virgulle ayir, tirnak icinde kalsin
' ============================================================
Private Const ETIKET_PARTI_KELIMELERI As String = "karekod,beden eksiltme"
Private Const ETIKET_ULKELERI As String = "ANGOLA,AZERBAIJAN,BELARUS,CEZAYIR,CIBUTI,FAS,GANA,GHANA,KAMERUN,KENYA,LIBYA,MEKSIKA,MISIR,MONGOLIA,NAMIBYA,PALESTINE,PALESTINIAN TERR,PERU,REUNION,RÉUNION,RUANDA,RUSYA,SENEGAL GEMI,SENEGAL UCAK,SOMALI,SUDAN-YENI,SUUDI ARABISTAN,TUNUS,UGANDA,UZBEKISTAN,ZAMBIA"

' Veri depolama tipleri
Private Type DosyaVeri
    dosyaAdi As String
    arr As Variant      ' Tum veri (header dahil)
    satirSayisi As Long
    sutunSayisi As Long
End Type

Public Sub DosyaSecVeBirlestir()
    
    Dim fd As FileDialog
    Dim i As Long
    Dim dosyaYollari() As String
    Dim dosyaSayisi As Long
    Dim t As Double
    t = Timer
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    LogTemizle
    EskiSayfalariTemizle
    logRow = LOG_START_ROW
    
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Rapor Dosyalarini Secin (100 / 112 / 122)"
        .Filters.Clear
        .Filters.Add "Excel Dosyalari", "*.xlsx;*.xls;*.xlsm"
        .AllowMultiSelect = True
        .InitialView = msoFileDialogViewDetails
        
        If .Show = -1 Then
            dosyaSayisi = .SelectedItems.Count
            ReDim dosyaYollari(1 To dosyaSayisi)
            For i = 1 To dosyaSayisi
                dosyaYollari(i) = .SelectedItems(i)
            Next i
        Else
            Application.ScreenUpdating = True
            Application.DisplayAlerts = True
            Application.Calculation = xlCalculationAutomatic
            Application.EnableEvents = True
            MsgBox "Dosya secimi iptal edildi.", vbInformation, "Bilgi"
            Exit Sub
        End If
    End With
    
    TekGecisIsle dosyaYollari, dosyaSayisi
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    
    MsgBox "Islem tamamlandi! (" & Format(Timer - t, "0.0") & " sn)", _
           vbInformation, "Tamamlandi"

End Sub

' ============================================================
' TEK GECIS: Ac -> Tani -> Oku -> Kapat (dosya bir daha acilmaz)
' ============================================================
Private Sub TekGecisIsle(dosyaYollari() As String, dosyaSayisi As Long)
    
    Dim i As Long
    Dim raporTipi As String
    Dim dosyaAdi As String
    Dim srcWb As Workbook
    Dim srcWs As Worksheet
    Dim srcSonSatir As Long
    Dim srcSonSutun As Long
    
    ' Bellekte tutulacak veri koleksiyonlari
    Dim veri100() As DosyaVeri, say100 As Long: say100 = 0
    Dim veri112() As DosyaVeri, say112 As Long: say112 = 0
    Dim veri122() As DosyaVeri, say122 As Long: say122 = 0
    
    ReDim veri100(1 To dosyaSayisi)
    ReDim veri112(1 To dosyaSayisi)
    ReDim veri122(1 To dosyaSayisi)
    
    ' === FASE 1: Tum dosyalari ac, tani, bellige oku, kapat ===
    For i = 1 To dosyaSayisi
        dosyaAdi = Mid(dosyaYollari(i), InStrRev(dosyaYollari(i), "\") + 1)
        Application.StatusBar = "Okunuyor: " & dosyaAdi & " (" & i & "/" & dosyaSayisi & ")"
        
        On Error Resume Next
        Set srcWb = Workbooks.Open(dosyaYollari(i), ReadOnly:=True, UpdateLinks:=0)
        On Error GoTo 0
        
        If srcWb Is Nothing Then
            LogYaz "HATA", dosyaAdi, "-", 0, "Dosya acilamadi!"
        Else
            Set srcWs = srcWb.Sheets(1)
            raporTipi = RaporTipiTespit(srcWs)
            srcSonSatir = srcWs.Cells(srcWs.Rows.Count, 1).End(xlUp).Row
            srcSonSutun = srcWs.Cells(1, srcWs.Columns.Count).End(xlToLeft).Column
            
            Select Case raporTipi
                Case "100"
                    say100 = say100 + 1
                    veri100(say100).dosyaAdi = dosyaAdi
                    veri100(say100).arr = srcWs.Range(srcWs.Cells(1, 1), srcWs.Cells(srcSonSatir, srcSonSutun)).Value
                    veri100(say100).satirSayisi = srcSonSatir
                    veri100(say100).sutunSayisi = srcSonSutun
                    LogYaz "OK", dosyaAdi, "100", srcSonSatir - 1, "Tanindi ve bellege okundu"
                    
                Case "112"
                    say112 = say112 + 1
                    veri112(say112).dosyaAdi = dosyaAdi
                    veri112(say112).arr = srcWs.Range(srcWs.Cells(1, 1), srcWs.Cells(srcSonSatir, srcSonSutun)).Value
                    veri112(say112).satirSayisi = srcSonSatir
                    veri112(say112).sutunSayisi = srcSonSutun
                    LogYaz "OK", dosyaAdi, "112", srcSonSatir - 1, "Tanindi ve bellege okundu"
                    
                Case "122"
                    say122 = say122 + 1
                    veri122(say122).dosyaAdi = dosyaAdi
                    veri122(say122).arr = srcWs.Range(srcWs.Cells(1, 1), srcWs.Cells(srcSonSatir, srcSonSutun)).Value
                    veri122(say122).satirSayisi = srcSonSatir
                    veri122(say122).sutunSayisi = srcSonSutun
                    LogYaz "OK", dosyaAdi, "122", srcSonSatir - 1, "Tanindi ve bellege okundu"
                    
                Case Else
                    LogYaz "UYARI", dosyaAdi, "?", 0, "Taninmayan rapor formati! Atlanacak."
            End Select
            
            srcWb.Close SaveChanges:=False
        End If
    Next i
    
    ' === FASE 2: Bellekten sayfalara yaz ===
    If say122 > 0 Then BellektenYaz veri122, say122, "122", True
    If say112 > 0 Then BellektenYaz veri112, say112, "112", False
    If say100 > 0 Then
        BellektenYaz veri100, say100, "100", False
        BasliklariTemizle ThisWorkbook.Sheets("100")
        ToplamaSistemiHesapla
        If SayfaVarMi("122") Then
            IlkGorunenHatEkle
        Else
            LogYaz "UYARI", "Ilk Gorunen Hat", "-", 0, "122 sayfasi yok, DUSEYARA atlanacak."
        End If
        If SayfaVarMi("112") Then
            PartiTanimEkle
            UniteOlusTarihiEkle
        Else
            LogYaz "UYARI", "Parti Tanim", "-", 0, "112 sayfasi yok, DUSEYARA atlanacak."
        End If
        PivotOlustur
        BasariliAmaGecmemisEkle
        EtikettenGectiMiEkle
        EtiketeYanlisGitmisEkle
        AraftaKalanlarEkle
        AraftaKalanEtiketEkle
    End If
    
    Application.StatusBar = False
    
End Sub

' ============================================================
' BELLEKTEN SAYFAYA YAZMA
' ============================================================
Private Sub BellektenYaz(veriDizi() As DosyaVeri, sayi As Long, sayfaAdi As String, siralamaYap As Boolean)
    
    Dim hedefWs As Worksheet
    Dim hedefSatir As Long
    Dim i As Long, r As Long, c As Long
    Dim arr As Variant
    Dim satirSay As Long
    Dim sutunSay As Long
    
    Set hedefWs = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    hedefWs.Name = sayfaAdi
    
    Application.StatusBar = sayfaAdi & " yaziliyor..."
    
    ' Ilk dosya: header + veri
    arr = veriDizi(1).arr
    hedefWs.Cells(1, 1).Resize(UBound(arr, 1), UBound(arr, 2)).NumberFormat = "@"
    hedefWs.Cells(1, 1).Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
    hedefSatir = UBound(arr, 1) + 1
    sutunSay = UBound(arr, 2)
    Erase arr
    
    ' Sonraki dosyalar: sadece veri (header haric)
    For i = 2 To sayi
        arr = veriDizi(i).arr
        satirSay = UBound(arr, 1)
        
        If satirSay > 1 Then
            ' Header haric kopyala (satir 2'den itibaren)
            Dim veriArr() As Variant
            ReDim veriArr(1 To satirSay - 1, 1 To UBound(arr, 2))
            For r = 1 To satirSay - 1
                For c = 1 To UBound(arr, 2)
                    veriArr(r, c) = arr(r + 1, c)
                Next c
            Next r
            
            hedefWs.Cells(hedefSatir, 1).Resize(satirSay - 1, UBound(arr, 2)).NumberFormat = "@"
            hedefWs.Cells(hedefSatir, 1).Resize(satirSay - 1, UBound(arr, 2)).Value = veriArr
            hedefSatir = hedefSatir + satirSay - 1
            Erase veriArr
        End If
        
        Erase arr
    Next i
    
    ' Header kalinlastir
    hedefWs.Rows(1).Font.Bold = True
    
    ' Siralama (122 icin)
    If siralamaYap Then
        Dim mesajDonmeCol As Long
        Dim col As Long
        Dim colBaslik As String
        mesajDonmeCol = 0
        
        For col = 1 To hedefWs.Cells(1, hedefWs.Columns.Count).End(xlToLeft).Column
            colBaslik = UCase(Trim(CStr(hedefWs.Cells(1, col).Value)))
            If InStr(colBaslik, "MESAJ") > 0 And InStr(colBaslik, "D") > 0 And InStr(colBaslik, "TAR") > 0 Then
                mesajDonmeCol = col: Exit For
            End If
        Next col
        
        If mesajDonmeCol > 0 Then
            Application.StatusBar = sayfaAdi & " siralaniyor..."
            Dim sonSutun As Long
            sonSutun = hedefWs.Cells(1, hedefWs.Columns.Count).End(xlToLeft).Column
            With hedefWs.Sort
                .SortFields.Clear
                .SortFields.Add2 Key:=hedefWs.Cells(1, mesajDonmeCol), _
                    SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
                .SetRange hedefWs.Range(hedefWs.Cells(1, 1), hedefWs.Cells(hedefSatir - 1, sonSutun))
                .Header = xlYes
                .MatchCase = False
                .Orientation = xlTopToBottom
                .Apply
            End With
            LogYaz "BILGI", sayfaAdi & " sayfasi", sayfaAdi, hedefSatir - 2, sayi & " dosya birlestirildi + Siralandi"
        Else
            LogYaz "UYARI", sayfaAdi & " sayfasi", sayfaAdi, hedefSatir - 2, "Mesaj Donme Tarihi bulunamadi!"
        End If
    Else
        LogYaz "BILGI", sayfaAdi & " sayfasi", sayfaAdi, hedefSatir - 2, sayi & " dosya birlestirildi"
    End If
    
End Sub

' ============================================================
' AKILLI RAPOR TIPI TESPITI
' ============================================================
Private Function RaporTipiTespit(ws As Worksheet) As String
    
    Dim baslikStr As String
    Dim sonSutun As Long
    Dim col As Long
    
    sonSutun = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    baslikStr = ""
    For col = 1 To sonSutun
        baslikStr = baslikStr & "|" & CStr(ws.Cells(1, col).Value)
    Next col
    baslikStr = UCase(baslikStr)
    
    If InStr(baslikStr, "OTOMASYON") > 0 And InStr(baslikStr, "EXON") > 0 Then
        RaporTipiTespit = "122": Exit Function
    End If
    If InStr(baslikStr, "DARA") > 0 And InStr(baslikStr, "TTN") > 0 Then
        RaporTipiTespit = "100": Exit Function
    End If
    If InStr(baslikStr, "HACIM") > 0 Or InStr(baslikStr, "ARAC PLAKA") > 0 Or _
       InStr(baslikStr, "KONTEYNER") > 0 Then
        RaporTipiTespit = "112": Exit Function
    End If
    
    RaporTipiTespit = "BILINMIYOR"
    
End Function

' ============================================================
' BASLIK TEMIZLEME
' ============================================================
Private Sub BasliklariTemizle(ws As Worksheet)
    
    Dim col As Long
    Dim sonSutun As Long
    Dim baslik As String
    Dim sayac As Long
    Dim mevcutBasliklar As Object
    
    Set mevcutBasliklar = CreateObject("Scripting.Dictionary")
    sonSutun = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    sayac = 1
    
    For col = 1 To sonSutun
        baslik = Trim(CStr(ws.Cells(1, col).Value))
        
        If Len(baslik) = 0 Or baslik = "0" Then
            baslik = "Bos_" & sayac
            ws.Cells(1, col).Value = baslik
            sayac = sayac + 1
        End If
        
        If mevcutBasliklar.Exists(UCase(baslik)) Then
            Dim yeniBaslik As String
            yeniBaslik = baslik & "_" & sayac
            ws.Cells(1, col).Value = yeniBaslik
            mevcutBasliklar.Add UCase(yeniBaslik), True
            sayac = sayac + 1
        Else
            mevcutBasliklar.Add UCase(baslik), True
        End If
    Next col
    
    Set mevcutBasliklar = Nothing
    
End Sub

' ============================================================
' TOPLAMA SISTEMI HESAPLA
' Unite ilk 2 sutununa gore SORTER/FULLCASE belirleyip
' "Toplama sistemi" sutununun uzerine yazar.
' On ekler yukaridaki sabit listelerden okunur.
' ============================================================
Private Sub ToplamaSistemiHesapla()
    
    Dim ws100 As Worksheet
    Dim i As Long
    Dim col As Long
    Dim sonSatir As Long
    Dim sonSutun As Long
    Dim colBaslik As String
    Dim uniteIlk2Col As Long
    Dim toplamaSisCol As Long
    Dim uniteKoduCol As Long
    
    Set ws100 = ThisWorkbook.Sheets("100")
    sonSatir = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    sonSutun = ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
    
    If sonSatir < 2 Then Exit Sub
    
    ' Sutunlari bul
    uniteIlk2Col = 0: toplamaSisCol = 0: uniteKoduCol = 0
    For col = 1 To sonSutun
        colBaslik = UCase(Trim(CStr(ws100.Cells(1, col).Value)))
        If uniteIlk2Col = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "LK 2") > 0 Then uniteIlk2Col = col
        If uniteKoduCol = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "KOD") > 0 Then uniteKoduCol = col
        If toplamaSisCol = 0 And InStr(colBaslik, "TOPLAMA") > 0 And InStr(colBaslik, "SISTEM") > 0 Then toplamaSisCol = col
    Next col
    
    If toplamaSisCol = 0 Then
        LogYaz "UYARI", "Toplama Sistemi", "-", 0, "Toplama sistemi sutunu bulunamadi!"
        Exit Sub
    End If
    
    If uniteIlk2Col = 0 And uniteKoduCol = 0 Then
        LogYaz "UYARI", "Toplama Sistemi", "-", 0, "Unite sutunu bulunamadi!"
        Exit Sub
    End If
    
    Application.StatusBar = "Toplama Sistemi hesaplaniyor..."
    
    ' On ek listelerini diziye al (hizli arama icin Dictionary)
    Dim dictSorter As Object, dictFullcase As Object
    Set dictSorter = CreateObject("Scripting.Dictionary")
    Set dictFullcase = CreateObject("Scripting.Dictionary")
    
    Dim parca As Variant
    Dim p As Variant
    
    parca = Split(SORTER_ONEKLERI, ",")
    For Each p In parca
        If Not dictSorter.Exists(Trim(CStr(p))) Then dictSorter.Add Trim(CStr(p)), True
    Next p
    
    parca = Split(FULLCASE_ONEKLERI, ",")
    For Each p In parca
        If Not dictFullcase.Exists(Trim(CStr(p))) Then dictFullcase.Add Trim(CStr(p)), True
    Next p
    
    ' Kaynak sutunu sec: oncelikli olarak Unite ilk 2, yoksa Unite Kodu'nun ilk 2 karakteri
    Dim kaynakCol As Long
    Dim kaynakIlk2 As Boolean
    If uniteIlk2Col > 0 Then
        kaynakCol = uniteIlk2Col
        kaynakIlk2 = True
    Else
        kaynakCol = uniteKoduCol
        kaynakIlk2 = False
    End If
    
    ' Veriyi diziye oku
    Dim arrKaynak As Variant
    Dim arrSonuc() As Variant
    arrKaynak = ws100.Range(ws100.Cells(2, kaynakCol), ws100.Cells(sonSatir, kaynakCol)).Value
    ReDim arrSonuc(1 To UBound(arrKaynak, 1), 1 To 1)
    
    Dim onEk As String
    Dim belirsizSayi As Long
    belirsizSayi = 0
    
    For i = 1 To UBound(arrKaynak, 1)
        If kaynakIlk2 Then
            onEk = Trim(CStr(arrKaynak(i, 1)))
        Else
            onEk = Left(Trim(CStr(arrKaynak(i, 1))), 2)
        End If
        
        If dictSorter.Exists(onEk) Then
            arrSonuc(i, 1) = "SORTER"
        ElseIf dictFullcase.Exists(onEk) Then
            arrSonuc(i, 1) = "FULLCASE"
        Else
            arrSonuc(i, 1) = "BELIRSIZ"
            belirsizSayi = belirsizSayi + 1
        End If
    Next i
    
    ' Orijinal sutunun uzerine yaz
    ws100.Range(ws100.Cells(2, toplamaSisCol), ws100.Cells(sonSatir, toplamaSisCol)).Value = arrSonuc
    
    Application.StatusBar = False
    
    If belirsizSayi > 0 Then
        LogYaz "UYARI", "Toplama Sistemi", "100", sonSatir - 1, "Hesaplandi (" & belirsizSayi & " BELIRSIZ satir)"
    Else
        LogYaz "BILGI", "Toplama Sistemi", "100", sonSatir - 1, "SORTER/FULLCASE hesaplandi"
    End If
    
    Set dictSorter = Nothing
    Set dictFullcase = Nothing
    Erase arrKaynak
    Erase arrSonuc
    
End Sub

' ============================================================
' ILK + SON GORUNEN HAT + ZAMANLAR + KOLI GECIS FARKI
' Tek geciste 5 sutun ekler:
' Ilk Gorunen Hat | Ilk Gorunen Zaman | Son Gorunen Hat | Son Gorunen Zaman | Koli Gecis Farki
' ============================================================
Private Sub IlkGorunenHatEkle()
    
    Dim ws100 As Worksheet
    Dim ws122 As Worksheet
    Dim dictIlkHat As Object, dictSonHat As Object
    Dim dictIlkZm As Object, dictSonZm As Object
    Dim i As Long
    Dim sonSatir122 As Long
    Dim sonSatir100 As Long
    Dim ttnCol As Long
    Dim temaCol As Long
    Dim pcCol As Long
    Dim zmCol As Long
    Dim ilkHatCol As Long, ilkZmCol As Long
    Dim sonHatCol As Long, sonZmCol As Long
    Dim farkCol As Long
    Dim col As Long
    Dim colBaslik As String
    Dim arrTema As Variant, arrPC As Variant, arrZm As Variant
    Dim arrTTN As Variant
    Dim arrIlkHat() As Variant, arrIlkZm() As Variant
    Dim arrSonHat() As Variant, arrSonZm() As Variant
    Dim arrFark() As Variant
    Dim anahtar As String
    Dim ilkD As Double, sonD As Double, farkD As Double
    
    Set ws100 = ThisWorkbook.Sheets("100")
    Set ws122 = ThisWorkbook.Sheets("122")
    Set dictIlkHat = CreateObject("Scripting.Dictionary")
    Set dictSonHat = CreateObject("Scripting.Dictionary")
    Set dictIlkZm = CreateObject("Scripting.Dictionary")
    Set dictSonZm = CreateObject("Scripting.Dictionary")
    dictIlkHat.CompareMode = vbTextCompare
    dictSonHat.CompareMode = vbTextCompare
    dictIlkZm.CompareMode = vbTextCompare
    dictSonZm.CompareMode = vbTextCompare
    
    ' 100 - TTN sutunu
    ttnCol = 0
    For col = 1 To ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
        If UCase(Trim(CStr(ws100.Cells(1, col).Value))) = "TTN" Then
            ttnCol = col: Exit For
        End If
    Next col
    
    ' 122 - Tema Takip No, Islem PC, Mesaj Donme Tarihi
    temaCol = 0: pcCol = 0: zmCol = 0
    For col = 1 To ws122.Cells(1, ws122.Columns.Count).End(xlToLeft).Column
        colBaslik = UCase(Trim(CStr(ws122.Cells(1, col).Value)))
        If InStr(colBaslik, "TEMA") > 0 And InStr(colBaslik, "TAK") > 0 Then temaCol = col
        If InStr(colBaslik, "PC") > 0 Then pcCol = col
        If InStr(colBaslik, "MESAJ") > 0 And InStr(colBaslik, "D") > 0 And InStr(colBaslik, "TAR") > 0 Then zmCol = col
    Next col
    
    If ttnCol = 0 Or temaCol = 0 Or pcCol = 0 Or zmCol = 0 Then
        LogYaz "HATA", "Ilk/Son Hat", "-", 0, "Sutun bulunamadi (TTN:" & ttnCol & " Tema:" & temaCol & " PC:" & pcCol & " Zm:" & zmCol & ")"
        Exit Sub
    End If
    
    Application.StatusBar = "Dictionary olusturuluyor..."
    
    sonSatir122 = ws122.Cells(ws122.Rows.Count, 1).End(xlUp).Row
    If sonSatir122 < 2 Then
        LogYaz "UYARI", "Ilk/Son Hat", "-", 0, "122 sayfasinda veri yok!"
        Exit Sub
    End If
    
    arrTema = ws122.Range(ws122.Cells(2, temaCol), ws122.Cells(sonSatir122, temaCol)).Value
    arrPC = ws122.Range(ws122.Cells(2, pcCol), ws122.Cells(sonSatir122, pcCol)).Value
    arrZm = ws122.Range(ws122.Cells(2, zmCol), ws122.Cells(sonSatir122, zmCol)).Value
    
    ' Tek gecis: ilk eslesmeleri dictIlk'e, son eslesmeleri dictSon'a
    Dim zmVal As Variant
    For i = 1 To UBound(arrTema, 1)
        anahtar = Trim(CStr(arrTema(i, 1)))
        If Len(anahtar) > 0 Then
            ' Zamani parse et: metin + milisaniye formati desteklenir
            ' Ornek: "2026-03-30 03:00:02.140" -> milisaniye atilir, DateSerial ile islenir
            Dim zmStr As String
            zmStr = Trim(CStr(arrZm(i, 1)))
            Dim msPos As Long
            msPos = InStrRev(zmStr, ".")
            If msPos > 10 Then zmStr = Left(zmStr, msPos - 1)
            On Error Resume Next
            zmVal = CDate(zmStr)
            On Error GoTo 0
            If IsEmpty(zmVal) Or zmVal = 0 Then
                On Error Resume Next
                If Len(zmStr) >= 19 Then
                    zmVal = DateSerial(CInt(Left(zmStr, 4)), _
                                       CInt(Mid(zmStr, 6, 2)), _
                                       CInt(Mid(zmStr, 9, 2))) _
                          + TimeSerial(CInt(Mid(zmStr, 12, 2)), _
                                       CInt(Mid(zmStr, 15, 2)), _
                                       CInt(Mid(zmStr, 18, 2)))
                    If Err.Number <> 0 Then zmVal = Empty: Err.Clear
                Else
                    zmVal = Empty
                End If
                On Error GoTo 0
            End If
            
            If Not dictIlkHat.Exists(anahtar) Then
                dictIlkHat.Add anahtar, CStr(arrPC(i, 1))
                dictIlkZm.Add anahtar, zmVal
            End If
            dictSonHat(anahtar) = CStr(arrPC(i, 1))
            dictSonZm(anahtar) = zmVal
        End If
    Next i
    
    Erase arrTema
    Erase arrPC
    Erase arrZm
    
    Application.StatusBar = "Sutunlar ekleniyor..."
    
    ' 5 yeni sutun ekle (soldan saga: TTN + 1..5)
    ilkHatCol = ttnCol + 1: ws100.Columns(ilkHatCol).Insert Shift:=xlToRight
    ilkZmCol = ttnCol + 2: ws100.Columns(ilkZmCol).Insert Shift:=xlToRight
    sonHatCol = ttnCol + 3: ws100.Columns(sonHatCol).Insert Shift:=xlToRight
    sonZmCol = ttnCol + 4: ws100.Columns(sonZmCol).Insert Shift:=xlToRight
    farkCol = ttnCol + 5: ws100.Columns(farkCol).Insert Shift:=xlToRight
    
    ' Yeni sutunlari General formata cevir (metin mirasini kir)
    ws100.Columns(ilkHatCol).NumberFormat = "General"
    ws100.Columns(ilkZmCol).NumberFormat = "General"
    ws100.Columns(sonHatCol).NumberFormat = "General"
    ws100.Columns(sonZmCol).NumberFormat = "General"
    ws100.Columns(farkCol).NumberFormat = "General"
    
    ws100.Cells(1, ilkHatCol).Value = "Ilk Gorunen Hat"
    ws100.Cells(1, ilkZmCol).Value = "Ilk Gorunen Zaman"
    ws100.Cells(1, sonHatCol).Value = "Son Gorunen Hat"
    ws100.Cells(1, sonZmCol).Value = "Son Gorunen Zaman"
    ws100.Cells(1, farkCol).Value = "Koli Gecis Farki"
    
    ws100.Range(ws100.Cells(1, ilkHatCol), ws100.Cells(1, farkCol)).Font.Bold = True
    
    ' TTN degerlerini oku
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    arrTTN = ws100.Range(ws100.Cells(2, ttnCol), ws100.Cells(sonSatir100, ttnCol)).Value
    
    ReDim arrIlkHat(1 To UBound(arrTTN, 1), 1 To 1)
    ReDim arrIlkZm(1 To UBound(arrTTN, 1), 1 To 1)
    ReDim arrSonHat(1 To UBound(arrTTN, 1), 1 To 1)
    ReDim arrSonZm(1 To UBound(arrTTN, 1), 1 To 1)
    ReDim arrFark(1 To UBound(arrTTN, 1), 1 To 1)
    
    For i = 1 To UBound(arrTTN, 1)
        anahtar = Trim(CStr(arrTTN(i, 1)))
        If dictIlkHat.Exists(anahtar) Then
            arrIlkHat(i, 1) = dictIlkHat(anahtar)
            arrIlkZm(i, 1) = dictIlkZm(anahtar)
            arrSonHat(i, 1) = dictSonHat(anahtar)
            arrSonZm(i, 1) = dictSonZm(anahtar)
            
            ' Fark hesapla
            On Error Resume Next
            ilkD = CDbl(dictIlkZm(anahtar))
            sonD = CDbl(dictSonZm(anahtar))
            If Err.Number = 0 Then
                farkD = sonD - ilkD
                arrFark(i, 1) = farkD
            Else
                arrFark(i, 1) = ""
                Err.Clear
            End If
            On Error GoTo 0
        Else
            arrIlkHat(i, 1) = "Bulunamadi"
            arrIlkZm(i, 1) = ""
            arrSonHat(i, 1) = "Bulunamadi"
            arrSonZm(i, 1) = ""
            arrFark(i, 1) = ""
        End If
    Next i
    
    ' Tek seferde yaz
    Application.StatusBar = "Yaziliyor..."
    ws100.Range(ws100.Cells(2, ilkHatCol), ws100.Cells(sonSatir100, ilkHatCol)).Value = arrIlkHat
    ws100.Range(ws100.Cells(2, ilkZmCol), ws100.Cells(sonSatir100, ilkZmCol)).Value = arrIlkZm
    ws100.Range(ws100.Cells(2, sonHatCol), ws100.Cells(sonSatir100, sonHatCol)).Value = arrSonHat
    ws100.Range(ws100.Cells(2, sonZmCol), ws100.Cells(sonSatir100, sonZmCol)).Value = arrSonZm
    ws100.Range(ws100.Cells(2, farkCol), ws100.Cells(sonSatir100, farkCol)).Value = arrFark
    
    ' Format: zamanlar ve fark
    ws100.Range(ws100.Cells(2, ilkZmCol), ws100.Cells(sonSatir100, ilkZmCol)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
    ws100.Range(ws100.Cells(2, sonZmCol), ws100.Cells(sonSatir100, sonZmCol)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
    ws100.Range(ws100.Cells(2, farkCol), ws100.Cells(sonSatir100, farkCol)).NumberFormat = "[h]:mm:ss"
    
    Application.StatusBar = False
    LogYaz "BILGI", "Ilk+Son Hat+Fark", "100", sonSatir100 - 1, "5 sutun eklendi (Hat/Zaman/Fark)"
    
    Set dictIlkHat = Nothing
    Set dictSonHat = Nothing
    Set dictIlkZm = Nothing
    Set dictSonZm = Nothing
    Erase arrTTN
    Erase arrIlkHat
    Erase arrIlkZm
    Erase arrSonHat
    Erase arrSonZm
    Erase arrFark
    
End Sub

' ============================================================
' PARTI TANIM (Dictionary DUSEYARA)
' 100.TTN -> 112.Takip Numarasi -> 112.Parti Tanim
' ============================================================
Private Sub PartiTanimEkle()
    
    Dim ws100 As Worksheet
    Dim ws112 As Worksheet
    Dim dict As Object
    Dim i As Long
    Dim sonSatir112 As Long
    Dim sonSatir100 As Long
    Dim ttnCol As Long
    Dim takipCol As Long
    Dim partiCol As Long
    Dim yeniCol As Long
    Dim col As Long
    Dim colBaslik As String
    Dim arrTakip As Variant
    Dim arrParti As Variant
    Dim arrTTN As Variant
    Dim arrSonuc() As Variant
    Dim anahtar As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    Set ws112 = ThisWorkbook.Sheets("112")
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    
    ' 100 - TTN sutununu bul
    ttnCol = 0
    For col = 1 To ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
        If UCase(Trim(CStr(ws100.Cells(1, col).Value))) = "TTN" Then
            ttnCol = col: Exit For
        End If
    Next col
    
    ' 112 - Takip Numarasi ve Parti Tanim sutunlarini bul
    takipCol = 0: partiCol = 0
    For col = 1 To ws112.Cells(1, ws112.Columns.Count).End(xlToLeft).Column
        colBaslik = UCase(Trim(CStr(ws112.Cells(1, col).Value)))
        If InStr(colBaslik, "TAKIP") > 0 And InStr(colBaslik, "NUMAR") > 0 Then takipCol = col
        If InStr(colBaslik, "PARTI") > 0 And InStr(colBaslik, "TAN") > 0 Then partiCol = col
    Next col
    
    If ttnCol = 0 Or takipCol = 0 Or partiCol = 0 Then
        LogYaz "HATA", "Parti Tanim", "-", 0, "Sutun bulunamadi (TTN:" & ttnCol & " Takip:" & takipCol & " Parti:" & partiCol & ")"
        Exit Sub
    End If
    
    Application.StatusBar = "112 Parti Tanim okunuyor..."
    
    sonSatir112 = ws112.Cells(ws112.Rows.Count, 1).End(xlUp).Row
    If sonSatir112 < 2 Then
        LogYaz "UYARI", "Parti Tanim", "-", 0, "112 sayfasinda veri yok!"
        Exit Sub
    End If
    
    arrTakip = ws112.Range(ws112.Cells(2, takipCol), ws112.Cells(sonSatir112, takipCol)).Value
    arrParti = ws112.Range(ws112.Cells(2, partiCol), ws112.Cells(sonSatir112, partiCol)).Value
    
    For i = 1 To UBound(arrTakip, 1)
        anahtar = Trim(CStr(arrTakip(i, 1)))
        If Len(anahtar) > 0 Then
            If Not dict.Exists(anahtar) Then
                dict.Add anahtar, CStr(arrParti(i, 1))
            End If
        End If
    Next i
    
    Erase arrTakip
    Erase arrParti
    
    Application.StatusBar = "Parti Tanim yaziliyor..."
    
    ' TTN'nin yanina ekle (Ilk/Son Hat + Zamanlar + Fark'tan sonra)
    yeniCol = ttnCol + 6
    ws100.Columns(yeniCol).Insert Shift:=xlToRight
    ws100.Cells(1, yeniCol).Value = "Parti Tanim"
    ws100.Cells(1, yeniCol).Font.Bold = True
    
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    arrTTN = ws100.Range(ws100.Cells(2, ttnCol), ws100.Cells(sonSatir100, ttnCol)).Value
    
    ReDim arrSonuc(1 To UBound(arrTTN, 1), 1 To 1)
    For i = 1 To UBound(arrTTN, 1)
        anahtar = Trim(CStr(arrTTN(i, 1)))
        If dict.Exists(anahtar) Then
            arrSonuc(i, 1) = dict(anahtar)
        Else
            arrSonuc(i, 1) = "Bulunamadi"
        End If
    Next i
    
    ws100.Range(ws100.Cells(2, yeniCol), ws100.Cells(sonSatir100, yeniCol)).Value = arrSonuc
    
    Application.StatusBar = False
    LogYaz "BILGI", "Parti Tanim", "100", sonSatir100 - 1, "Dictionary DUSEYARA ile eklendi (112 -> Parti Tanim)"
    
    Set dict = Nothing
    Erase arrTTN
    Erase arrSonuc
    
End Sub

' ============================================================
' UNITE OLUSTURMA TARIHI (Dictionary DUSEYARA)
' 100.TTN -> 112.Takip Numarasi -> 112.Unite Olusturma Tarihi
' ============================================================
Private Sub UniteOlusTarihiEkle()
    
    Dim ws100 As Worksheet
    Dim ws112 As Worksheet
    Dim dict As Object
    Dim i As Long
    Dim sonSatir112 As Long
    Dim sonSatir100 As Long
    Dim ttnCol As Long
    Dim takipCol As Long
    Dim uniteOlusCol As Long
    Dim yeniCol As Long
    Dim col As Long
    Dim colBaslik As String
    Dim arrTakip As Variant
    Dim arrOlusTar As Variant
    Dim arrTTN As Variant
    Dim arrSonuc() As Variant
    Dim anahtar As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    Set ws112 = ThisWorkbook.Sheets("112")
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    
    ' 100 - TTN sutununu bul
    ttnCol = 0
    For col = 1 To ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
        If UCase(Trim(CStr(ws100.Cells(1, col).Value))) = "TTN" Then
            ttnCol = col: Exit For
        End If
    Next col
    
    ' 112 - Takip Numarasi ve Unite Olusturma Tarihi sutunlarini bul
    takipCol = 0: uniteOlusCol = 0
    For col = 1 To ws112.Cells(1, ws112.Columns.Count).End(xlToLeft).Column
        colBaslik = UCase(Trim(CStr(ws112.Cells(1, col).Value)))
        If InStr(colBaslik, "TAKIP") > 0 And InStr(colBaslik, "NUMAR") > 0 Then takipCol = col
        If InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 Then uniteOlusCol = col
    Next col
    
    If ttnCol = 0 Or takipCol = 0 Or uniteOlusCol = 0 Then
        LogYaz "HATA", "Unite Olus Tarihi", "-", 0, "Sutun bulunamadi (TTN:" & ttnCol & " Takip:" & takipCol & " UniteOlus:" & uniteOlusCol & ")"
        Exit Sub
    End If
    
    Application.StatusBar = "112 Unite Olusturma Tarihi okunuyor..."
    
    sonSatir112 = ws112.Cells(ws112.Rows.Count, 1).End(xlUp).Row
    If sonSatir112 < 2 Then
        LogYaz "UYARI", "Unite Olus Tarihi", "-", 0, "112 sayfasinda veri yok!"
        Exit Sub
    End If
    
    arrTakip = ws112.Range(ws112.Cells(2, takipCol), ws112.Cells(sonSatir112, takipCol)).Value
    arrOlusTar = ws112.Range(ws112.Cells(2, uniteOlusCol), ws112.Cells(sonSatir112, uniteOlusCol)).Value
    
    For i = 1 To UBound(arrTakip, 1)
        anahtar = Trim(CStr(arrTakip(i, 1)))
        If Len(anahtar) > 0 Then
            If Not dict.Exists(anahtar) Then
                dict.Add anahtar, arrOlusTar(i, 1)
            End If
        End If
    Next i
    
    Erase arrTakip
    Erase arrOlusTar
    
    Application.StatusBar = "Unite Olusturma Tarihi yaziliyor..."
    
    ' Parti Tanim'dan sonra ekle (ttnCol + 7)
    yeniCol = ttnCol + 7
    ws100.Columns(yeniCol).Insert Shift:=xlToRight
    ws100.Columns(yeniCol).NumberFormat = "General"
    ws100.Cells(1, yeniCol).Value = "Unite Olusturma Tarihi"
    ws100.Cells(1, yeniCol).Font.Bold = True
    
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    arrTTN = ws100.Range(ws100.Cells(2, ttnCol), ws100.Cells(sonSatir100, ttnCol)).Value
    
    ReDim arrSonuc(1 To UBound(arrTTN, 1), 1 To 1)
    For i = 1 To UBound(arrTTN, 1)
        anahtar = Trim(CStr(arrTTN(i, 1)))
        If dict.Exists(anahtar) Then
            arrSonuc(i, 1) = dict(anahtar)
        Else
            arrSonuc(i, 1) = "112 raporunda bu ttn yok"
        End If
    Next i
    
    ws100.Range(ws100.Cells(2, yeniCol), ws100.Cells(sonSatir100, yeniCol)).Value = arrSonuc
    
    Application.StatusBar = False
    LogYaz "BILGI", "Unite Olus Tarihi", "100", sonSatir100 - 1, "Dictionary DUSEYARA ile eklendi (112 -> Unite Olusturma Tarihi)"
    
    Set dict = Nothing
    Erase arrTTN
    Erase arrSonuc
    
End Sub

' ============================================================
' PIVOT TABLO OLUSTURMA
' ============================================================
Private Sub PivotOlustur()
    
    Dim ws100 As Worksheet
    Dim wsPivot As Worksheet
    Dim pvtCache As PivotCache
    Dim pvt As PivotTable
    Dim sonSatir As Long
    Dim sonSutun As Long
    Dim veriAraligi As Range
    Dim col As Long
    Dim colBaslik As String
    
    Dim alanAdlari(1 To 13) As String
    Dim filtreAlani As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    sonSatir = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    sonSutun = ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
    
    ' Ilk eslesen sutunu al (duplike sutunlari atla)
    filtreAlani = ""
    For col = 1 To sonSutun
        colBaslik = UCase(Trim(CStr(ws100.Cells(1, col).Value)))
        If Len(alanAdlari(1)) = 0 And colBaslik = "TTN" Then alanAdlari(1) = ws100.Cells(1, col).Value
        If Len(alanAdlari(2)) = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "KOD") > 0 Then alanAdlari(2) = ws100.Cells(1, col).Value
        If Len(alanAdlari(3)) = 0 And InStr(colBaslik, "TOPLAMA") > 0 And InStr(colBaslik, "SISTEM") > 0 Then alanAdlari(3) = ws100.Cells(1, col).Value
        If Len(alanAdlari(4)) = 0 And colBaslik = "ULKE" Then alanAdlari(4) = ws100.Cells(1, col).Value
        If Len(alanAdlari(5)) = 0 And InStr(colBaslik, "SONU") > 0 Then alanAdlari(5) = ws100.Cells(1, col).Value
        If Len(alanAdlari(6)) = 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 And col <= 5 Then alanAdlari(6) = ws100.Cells(1, col).Value
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "HAT") > 0 Then
            If InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0 Then
                If Len(alanAdlari(7)) = 0 Then alanAdlari(7) = ws100.Cells(1, col).Value
            End If
            If InStr(colBaslik, "SON") > 0 Then
                If Len(alanAdlari(8)) = 0 Then alanAdlari(8) = ws100.Cells(1, col).Value
            End If
        End If
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "ZAM") > 0 Then
            If InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0 Then
                If Len(alanAdlari(11)) = 0 Then alanAdlari(11) = ws100.Cells(1, col).Value
            End If
            If InStr(colBaslik, "SON") > 0 Then
                If Len(alanAdlari(12)) = 0 Then alanAdlari(12) = ws100.Cells(1, col).Value
            End If
        End If
        If Len(alanAdlari(9)) = 0 And InStr(colBaslik, "KOLI GECIS FARK") > 0 Then alanAdlari(9) = ws100.Cells(1, col).Value
        If Len(alanAdlari(10)) = 0 And InStr(colBaslik, "STISNA OKUTAN") > 0 Then alanAdlari(10) = ws100.Cells(1, col).Value
        If Len(alanAdlari(13)) = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 Then alanAdlari(13) = ws100.Cells(1, col).Value
        If Len(filtreAlani) = 0 And InStr(colBaslik, "PARTI") > 0 And InStr(colBaslik, "TAN") > 0 Then filtreAlani = ws100.Cells(1, col).Value
    Next col
    
    If Len(alanAdlari(6)) = 0 Then alanAdlari(6) = ws100.Cells(1, 1).Value
    
    Set veriAraligi = ws100.Range(ws100.Cells(1, 1), ws100.Cells(sonSatir, sonSutun))
    
    Set wsPivot = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsPivot.Name = "Pivot"
    
    Set pvtCache = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=veriAraligi)
    Set pvt = pvtCache.CreatePivotTable(TableDestination:=wsPivot.Range("A3"), TableName:="pvtRapor")
    
    Application.StatusBar = "Pivot olusturuluyor..."
    
    Dim fi As Long, pos As Long
    pos = 1
    For fi = 1 To 13
        If Len(alanAdlari(fi)) > 0 Then
            On Error Resume Next
            With pvt.PivotFields(alanAdlari(fi))
                .Orientation = xlRowField
                .Position = pos
                .Subtotals(1) = False
            End With
            If Err.Number <> 0 Then
                LogYaz "UYARI", "Pivot", "-", 0, "Alan eklenemedi: " & alanAdlari(fi)
                Err.Clear
            Else
                pos = pos + 1
            End If
            On Error GoTo 0
        End If
    Next fi
    
    pvt.RowAxisLayout xlTabularRow
    pvt.ShowTableStyleRowStripes = True
    pvt.TableStyle2 = "PivotStyleMedium9"
    pvt.ColumnGrand = False
    pvt.RowGrand = False
    
    ' Parti Tanim filtre alani (Page Field)
    If Len(filtreAlani) > 0 Then
        On Error Resume Next
        With pvt.PivotFields(filtreAlani)
            .Orientation = xlPageField
            .Position = 1
        End With
        If Err.Number <> 0 Then
            LogYaz "UYARI", "Pivot", "-", 0, "Filtre eklenemedi: " & filtreAlani
            Err.Clear
        End If
        On Error GoTo 0
    End If
    
    wsPivot.Range("A1").Value = "100 Raporu - Pivot Tablosu"
    wsPivot.Range("A1").Font.Bold = True
    wsPivot.Range("A1").Font.Size = 14
    wsPivot.Range("A1").Font.Color = RGB(31, 78, 121)
    
    Application.StatusBar = False
    LogYaz "BILGI", "Pivot sayfasi", "Pivot", sonSatir - 1, "Pivot olusturuldu (" & pos - 1 & " alan)"
    
End Sub

' ============================================================
' YARDIMCI FONKSIYONLAR
' ============================================================
Private Function SayfaVarMi(sayfaAdi As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sayfaAdi)
    On Error GoTo 0
    SayfaVarMi = Not ws Is Nothing
End Function

' ============================================================
' ETIKET GEREKEN KOLI MU?
' Parti Tanim "karekod"/"beden eksiltme" iceriyorsa VEYA
' Ulke ETIKET_ULKELERI listesindeyse True doner.
' ============================================================
Private Function EtiketGerekiyorMu(partiTanim As String, ulke As String) As Boolean
    
    Dim partiLow As String
    Dim ulkeUp As String
    Dim parca As Variant
    Dim p As Variant
    
    partiLow = LCase(partiTanim)
    ulkeUp = UCase(Trim(ulke))
    
    ' 1) Parti Tanim kelime kontrolu
    parca = Split(ETIKET_PARTI_KELIMELERI, ",")
    For Each p In parca
        If Len(Trim(CStr(p))) > 0 Then
            If InStr(partiLow, LCase(Trim(CStr(p)))) > 0 Then
                EtiketGerekiyorMu = True
                Exit Function
            End If
        End If
    Next p
    
    ' 2) Ulke listesi kontrolu
    parca = Split(ETIKET_ULKELERI, ",")
    For Each p In parca
        If Len(Trim(CStr(p))) > 0 Then
            If ulkeUp = UCase(Trim(CStr(p))) Then
                EtiketGerekiyorMu = True
                Exit Function
            End If
        End If
    Next p
    
    EtiketGerekiyorMu = False
    
End Function

Private Sub LogYaz(durum As String, dosyaAdi As String, raporTipi As String, satirSayisi As Long, aciklama As String)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Ana Sayfa")
    ws.Cells(logRow, 2).Value = durum
    ws.Cells(logRow, 3).Value = dosyaAdi
    ws.Cells(logRow, 4).Value = raporTipi
    ws.Cells(logRow, 5).Value = satirSayisi
    ws.Cells(logRow, 6).Value = aciklama
    Select Case durum
        Case "OK":    ws.Cells(logRow, 2).Font.Color = RGB(0, 128, 0)
        Case "UYARI": ws.Cells(logRow, 2).Font.Color = RGB(255, 140, 0)
        Case "HATA":  ws.Cells(logRow, 2).Font.Color = RGB(255, 0, 0)
        Case "BILGI": ws.Cells(logRow, 2).Font.Color = RGB(0, 0, 180)
    End Select
    ws.Cells(logRow, 2).Font.Bold = True
    logRow = logRow + 1
End Sub

Private Sub LogTemizle()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Ana Sayfa")
    Dim sonLogSatir As Long
    sonLogSatir = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If sonLogSatir >= LOG_START_ROW Then
        ws.Range(ws.Cells(LOG_START_ROW, 2), ws.Cells(sonLogSatir, 6)).Clear
    End If
End Sub

' ============================================================
' BASARILI AMA GECMEMIS SAYFASI
' Kriterler:
'   1) Bu TTN'nin TUM satirlarinda Sonuc = "Basarili"
'   2) Son Gorunen Hat = "DESISORT2"
'   3) Istisna Okutan Kullanici bos degil
' TTN basina 1 satir (ilk Olusturma Tarihi)
' ============================================================
Private Sub BasariliAmaGecmemisEkle()
    
    Dim ws100 As Worksheet
    Dim wsYeni As Worksheet
    Dim i As Long, j As Long
    Dim sonSatir100 As Long
    Dim sonSutun100 As Long
    
    ' Kaynak sutun indeksleri (100 sayfasindan)
    Dim cTTN As Long, cUnite As Long, cToplama As Long, cUlke As Long
    Dim cSonuc As Long, cOlusTar As Long, cUniteOlusTar As Long
    Dim cIlkHat As Long, cIlkZm As Long, cSonHat As Long, cSonZm As Long
    Dim cFark As Long, cIstisna As Long, cParti As Long
    
    Dim col As Long
    Dim colBaslik As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    sonSutun100 = ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
    
    If sonSatir100 < 2 Then
        LogYaz "UYARI", "basarili ama gecmemis", "-", 0, "100 sayfasinda veri yok!"
        Exit Sub
    End If
    
    ' Sutunlari bul
    For col = 1 To sonSutun100
        colBaslik = UCase(Trim(CStr(ws100.Cells(1, col).Value)))
        If cTTN = 0 And colBaslik = "TTN" Then cTTN = col
        If cUnite = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "KOD") > 0 Then cUnite = col
        If cToplama = 0 And InStr(colBaslik, "TOPLAMA") > 0 And InStr(colBaslik, "SISTEM") > 0 Then cToplama = col
        If cUlke = 0 And colBaslik = "ULKE" Then cUlke = col
        If cSonuc = 0 And InStr(colBaslik, "SONU") > 0 Then cSonuc = col
        If cOlusTar = 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 And col <= 5 Then cOlusTar = col
        If cUniteOlusTar = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 Then cUniteOlusTar = col
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "HAT") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkHat = 0 Then cIlkHat = col
            If InStr(colBaslik, "SON") > 0 And cSonHat = 0 Then cSonHat = col
        End If
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "ZAM") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkZm = 0 Then cIlkZm = col
            If InStr(colBaslik, "SON") > 0 And cSonZm = 0 Then cSonZm = col
        End If
        If cFark = 0 And InStr(colBaslik, "KOLI GECIS FARK") > 0 Then cFark = col
        If cIstisna = 0 And InStr(colBaslik, "STISNA OKUTAN") > 0 Then cIstisna = col
        If cParti = 0 And InStr(colBaslik, "PARTI") > 0 And InStr(colBaslik, "TAN") > 0 Then cParti = col
    Next col
    
    ' Zorunlu sutun kontrolu
    If cTTN = 0 Or cSonuc = 0 Or cSonHat = 0 Or cIstisna = 0 Then
        LogYaz "HATA", "basarili ama gecmemis", "-", 0, "Gerekli sutun bulunamadi"
        Exit Sub
    End If
    
    Application.StatusBar = "Basarili Ama Gecmemis analiz ediliyor..."
    
    ' Tum veriyi diziye oku
    Dim arr As Variant
    arr = ws100.Range(ws100.Cells(2, 1), ws100.Cells(sonSatir100, sonSutun100)).Value
    
    Dim satirSay As Long
    satirSay = UBound(arr, 1)
    
    ' 1. GECIS: Her TTN icin "tum satirlar Basarili mi?" kontrolu
    Dim dictTumBasarili As Object
    Set dictTumBasarili = CreateObject("Scripting.Dictionary")
    dictTumBasarili.CompareMode = vbTextCompare
    
    Dim ttnKey As String
    Dim sonucVal As String
    
    For i = 1 To satirSay
        ttnKey = Trim(CStr(arr(i, cTTN)))
        If Len(ttnKey) > 0 Then
            sonucVal = Trim(CStr(arr(i, cSonuc)))
            If Not dictTumBasarili.Exists(ttnKey) Then
                ' Ilk karsilasma: Basarili ise True
                dictTumBasarili.Add ttnKey, (sonucVal = "Basarili" Or sonucVal = "Ba" & ChrW(351) & "ar" & ChrW(305) & "l" & ChrW(305))
            Else
                ' Sonraki karsilasma: zaten False ise degistirme, True ise kontrol et
                If dictTumBasarili(ttnKey) = True Then
                    If sonucVal <> "Basarili" And sonucVal <> "Ba" & ChrW(351) & "ar" & ChrW(305) & "l" & ChrW(305) Then
                        dictTumBasarili(ttnKey) = False
                    End If
                End If
            End If
        End If
    Next i
    
    ' 2. GECIS: Kurallara uyan TTN'lerin ilk satirini topla (TTN basina 1)
    Dim dictAlindi As Object
    Set dictAlindi = CreateObject("Scripting.Dictionary")
    dictAlindi.CompareMode = vbTextCompare
    
    ' Cikis dizisi: 13 sutun
    Dim outArr() As Variant
    ReDim outArr(1 To satirSay, 1 To 13)
    Dim outRow As Long
    outRow = 0
    
    Dim sonHatVal As String
    Dim istisnaVal As String
    
    For i = 1 To satirSay
        ttnKey = Trim(CStr(arr(i, cTTN)))
        If Len(ttnKey) = 0 Then GoTo NextI
        If dictAlindi.Exists(ttnKey) Then GoTo NextI ' zaten alindi
        If Not dictTumBasarili.Exists(ttnKey) Then GoTo NextI
        If dictTumBasarili(ttnKey) = False Then GoTo NextI
        
        sonHatVal = UCase(Trim(CStr(arr(i, cSonHat))))
        If sonHatVal <> "DESISORT2" Then GoTo NextI
        
        istisnaVal = Trim(CStr(arr(i, cIstisna)))
        If Len(istisnaVal) = 0 Then GoTo NextI
        
        ' Kurallari gecti, ekle
        outRow = outRow + 1
        outArr(outRow, 1) = CStr(arr(i, cTTN))
        If cUnite > 0 Then outArr(outRow, 2) = CStr(arr(i, cUnite))
        If cToplama > 0 Then outArr(outRow, 3) = arr(i, cToplama)
        If cUlke > 0 Then outArr(outRow, 4) = arr(i, cUlke)
        outArr(outRow, 5) = arr(i, cSonuc)
        If cUniteOlusTar > 0 Then outArr(outRow, 6) = arr(i, cUniteOlusTar)
        If cIlkHat > 0 Then outArr(outRow, 7) = arr(i, cIlkHat)
        If cIlkZm > 0 Then outArr(outRow, 8) = arr(i, cIlkZm)
        outArr(outRow, 9) = arr(i, cSonHat)
        If cSonZm > 0 Then outArr(outRow, 10) = arr(i, cSonZm)
        If cFark > 0 Then outArr(outRow, 11) = arr(i, cFark)
        outArr(outRow, 12) = arr(i, cIstisna)
        If cParti > 0 Then outArr(outRow, 13) = arr(i, cParti)
        
        dictAlindi.Add ttnKey, True
NextI:
    Next i
    
    Erase arr
    
    ' Yeni sayfa olustur
    Set wsYeni = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsYeni.Name = "basarili ama gecmemis"
    
    ' Basliklar
    wsYeni.Cells(1, 1).Value = "TTN"
    wsYeni.Cells(1, 2).Value = "Unite Kodu"
    wsYeni.Cells(1, 3).Value = "Toplama Sistemi"
    wsYeni.Cells(1, 4).Value = "Ulke"
    wsYeni.Cells(1, 5).Value = "Sonuc"
    wsYeni.Cells(1, 6).Value = "Unite Olusturma Tarihi"
    wsYeni.Cells(1, 7).Value = "Ilk Gorunen Hat"
    wsYeni.Cells(1, 8).Value = "Ilk Gorunen Zaman"
    wsYeni.Cells(1, 9).Value = "Son Gorunen Hat"
    wsYeni.Cells(1, 10).Value = "Son Gorunen Zaman"
    wsYeni.Cells(1, 11).Value = "Koli Gecis Farki"
    wsYeni.Cells(1, 12).Value = "Istisna Okutan Kullanici"
    wsYeni.Cells(1, 13).Value = "Parti Tanim"
    wsYeni.Rows(1).Font.Bold = True
    wsYeni.Rows(1).Interior.Color = RGB(31, 78, 121)
    wsYeni.Rows(1).Font.Color = RGB(255, 255, 255)
    
    ' Veriyi yaz
    If outRow > 0 Then
        ' Kesilmis dizi hazirla
        Dim finalArr() As Variant
        ReDim finalArr(1 To outRow, 1 To 13)
        For i = 1 To outRow
            For j = 1 To 13
                finalArr(i, j) = outArr(i, j)
            Next j
        Next i
        
        ' ONEMLI: TTN ve Unite Kodu'nu metin formatina cevir (yazmadan ONCE)
        ' Aksi halde 18 haneli sayilar bilimsel gosterime doner veya hassasiyet kaybeder
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 1)).NumberFormat = "@"
        wsYeni.Range(wsYeni.Cells(2, 2), wsYeni.Cells(outRow + 1, 2)).NumberFormat = "@"
        
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 13)).Value = finalArr
        
        ' Format: zaman ve fark sutunlari
        wsYeni.Range(wsYeni.Cells(2, 8), wsYeni.Cells(outRow + 1, 8)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 10), wsYeni.Cells(outRow + 1, 10)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 11), wsYeni.Cells(outRow + 1, 11)).NumberFormat = "[h]:mm:ss"
        
        ' AutoFilter ve freeze
        wsYeni.Range(wsYeni.Cells(1, 1), wsYeni.Cells(outRow + 1, 13)).AutoFilter
        
        Erase finalArr
    End If
    
    Erase outArr
    
    ' Sutun genisliklerini ayarla
    wsYeni.Columns("A:M").AutoFit
    
    ' Ilk hucreye freeze
    wsYeni.Activate
    wsYeni.Range("A2").Select
    ActiveWindow.FreezePanes = True
    
    Application.StatusBar = False
    LogYaz "BILGI", "basarili ama gecmemis", "-", outRow, "Filtreleme kurallari uygulandi"
    
    Set dictTumBasarili = Nothing
    Set dictAlindi = Nothing
    
End Sub


' ============================================================
' ETIKETTEN GECTI MI SAYFASI (Bagimsiz prosedur - guvenli)
' 100 sayfasinda Parti Tanim "karekod" veya "beden eksiltme"
' iceren satirlari alir. 122'de o TTN icin Islem PC = "ETIKET"
' geciyorsa "Evet", yoksa "Hayir".
' TTN basina 1 satir.
' ============================================================
Private Sub EtikettenGectiMiEkle()
    
    Dim ws100 As Worksheet
    Dim ws122 As Worksheet
    Dim wsYeni As Worksheet
    Dim i As Long, j As Long
    Dim sonSatir100 As Long, sonSatir122 As Long
    Dim sonSutun100 As Long
    
    ' 100 sutun indeksleri
    Dim cTTN As Long, cUnite As Long, cToplama As Long, cUlke As Long
    Dim cSonuc As Long, cOlusTar As Long, cUniteOlusTar As Long
    Dim cIlkHat As Long, cIlkZm As Long, cSonHat As Long, cSonZm As Long
    Dim cFark As Long, cIstisna As Long, cParti As Long
    
    ' 122 sutun indeksleri
    Dim cTema As Long, cPC As Long
    
    Dim col As Long
    Dim colBaslik As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    
    ' 122 var mi kontrol et
    If Not SayfaVarMi("122") Then
        LogYaz "UYARI", "etiketten gecti mi", "-", 0, "122 sayfasi yok, olusturulamadi."
        Exit Sub
    End If
    Set ws122 = ThisWorkbook.Sheets("122")
    
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    sonSutun100 = ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
    
    If sonSatir100 < 2 Then
        LogYaz "UYARI", "etiketten gecti mi", "-", 0, "100 sayfasinda veri yok!"
        Exit Sub
    End If
    
    ' 100 sutunlarini bul
    For col = 1 To sonSutun100
        colBaslik = UCase(Trim(CStr(ws100.Cells(1, col).Value)))
        If cTTN = 0 And colBaslik = "TTN" Then cTTN = col
        If cUnite = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "KOD") > 0 Then cUnite = col
        If cToplama = 0 And InStr(colBaslik, "TOPLAMA") > 0 And InStr(colBaslik, "SISTEM") > 0 Then cToplama = col
        If cUlke = 0 And colBaslik = "ULKE" Then cUlke = col
        If cSonuc = 0 And InStr(colBaslik, "SONU") > 0 Then cSonuc = col
        If cOlusTar = 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 And col <= 5 Then cOlusTar = col
        If cUniteOlusTar = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 Then cUniteOlusTar = col
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "HAT") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkHat = 0 Then cIlkHat = col
            If InStr(colBaslik, "SON") > 0 And cSonHat = 0 Then cSonHat = col
        End If
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "ZAM") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkZm = 0 Then cIlkZm = col
            If InStr(colBaslik, "SON") > 0 And cSonZm = 0 Then cSonZm = col
        End If
        If cFark = 0 And InStr(colBaslik, "KOLI GECIS FARK") > 0 Then cFark = col
        If cIstisna = 0 And InStr(colBaslik, "STISNA OKUTAN") > 0 Then cIstisna = col
        If cParti = 0 And InStr(colBaslik, "PARTI") > 0 And InStr(colBaslik, "TAN") > 0 Then cParti = col
    Next col
    
    If cTTN = 0 Or cParti = 0 Then
        LogYaz "HATA", "etiketten gecti mi", "-", 0, "TTN veya Parti Tanim sutunu bulunamadi!"
        Exit Sub
    End If
    
    ' 122 sutunlarini bul
    Dim sonSutun122 As Long
    sonSutun122 = ws122.Cells(1, ws122.Columns.Count).End(xlToLeft).Column
    cTema = 0: cPC = 0
    For col = 1 To sonSutun122
        colBaslik = UCase(Trim(CStr(ws122.Cells(1, col).Value)))
        If InStr(colBaslik, "TEMA") > 0 And InStr(colBaslik, "TAK") > 0 Then cTema = col
        If InStr(colBaslik, "PC") > 0 Then cPC = col
    Next col
    
    If cTema = 0 Or cPC = 0 Then
        LogYaz "HATA", "etiketten gecti mi", "-", 0, "122 Tema/PC sutunu bulunamadi!"
        Exit Sub
    End If
    
    Application.StatusBar = "122'de ETIKET kayitlari taraniyor..."
    
    ' 122'yi tara: ETIKET iceren TTN'leri Dictionary'e at
    sonSatir122 = ws122.Cells(ws122.Rows.Count, 1).End(xlUp).Row
    Dim dictEtiket As Object
    Set dictEtiket = CreateObject("Scripting.Dictionary")
    dictEtiket.CompareMode = vbTextCompare
    
    If sonSatir122 >= 2 Then
        Dim arrTema As Variant, arrPC As Variant
        arrTema = ws122.Range(ws122.Cells(2, cTema), ws122.Cells(sonSatir122, cTema)).Value
        arrPC = ws122.Range(ws122.Cells(2, cPC), ws122.Cells(sonSatir122, cPC)).Value
        
        Dim pcVal As String
        Dim ttnVal As String
        For i = 1 To UBound(arrTema, 1)
            pcVal = UCase(Trim(CStr(arrPC(i, 1))))
            If pcVal = "ETIKET" Then
                ttnVal = Trim(CStr(arrTema(i, 1)))
                If Len(ttnVal) > 0 And Not dictEtiket.Exists(ttnVal) Then
                    dictEtiket.Add ttnVal, True
                End If
            End If
        Next i
        
        Erase arrTema
        Erase arrPC
    End If
    
    Application.StatusBar = "100 sayfasi analiz ediliyor..."
    
    ' 100'u diziye oku
    Dim arr As Variant
    arr = ws100.Range(ws100.Cells(2, 1), ws100.Cells(sonSatir100, sonSutun100)).Value
    
    Dim satirSay As Long
    satirSay = UBound(arr, 1)
    
    ' Cikis dizisi: 14 sutun (13 + Etiketten Gecti mi)
    Dim outArr() As Variant
    ReDim outArr(1 To satirSay, 1 To 14)
    Dim outRow As Long
    outRow = 0
    
    Dim dictAlindi As Object
    Set dictAlindi = CreateObject("Scripting.Dictionary")
    dictAlindi.CompareMode = vbTextCompare
    
    Dim partiVal As String
    Dim ttnKey As String
    Dim ulkeVal As String
    
    For i = 1 To satirSay
        ttnKey = Trim(CStr(arr(i, cTTN)))
        If Len(ttnKey) = 0 Then GoTo NextI2
        If dictAlindi.Exists(ttnKey) Then GoTo NextI2
        
        partiVal = CStr(arr(i, cParti))
        If cUlke > 0 Then ulkeVal = CStr(arr(i, cUlke)) Else ulkeVal = ""
        
        ' Etiket olmasi gereken koli mi? (Parti Tanim VEYA Ulke listesi)
        If Not EtiketGerekiyorMu(partiVal, ulkeVal) Then GoTo NextI2
        
        ' Kurallari gecti, ekle
        outRow = outRow + 1
        outArr(outRow, 1) = CStr(arr(i, cTTN))
        If cUnite > 0 Then outArr(outRow, 2) = CStr(arr(i, cUnite))
        If cToplama > 0 Then outArr(outRow, 3) = arr(i, cToplama)
        If cUlke > 0 Then outArr(outRow, 4) = arr(i, cUlke)
        If cSonuc > 0 Then outArr(outRow, 5) = arr(i, cSonuc)
        If cUniteOlusTar > 0 Then outArr(outRow, 6) = arr(i, cUniteOlusTar)
        If cIlkHat > 0 Then outArr(outRow, 7) = arr(i, cIlkHat)
        If cIlkZm > 0 Then outArr(outRow, 8) = arr(i, cIlkZm)
        If cSonHat > 0 Then outArr(outRow, 9) = arr(i, cSonHat)
        If cSonZm > 0 Then outArr(outRow, 10) = arr(i, cSonZm)
        If cFark > 0 Then outArr(outRow, 11) = arr(i, cFark)
        If cIstisna > 0 Then outArr(outRow, 12) = arr(i, cIstisna)
        outArr(outRow, 13) = arr(i, cParti)
        
        ' Etiketten Gecti mi kontrolu
        If dictEtiket.Exists(ttnKey) Then
            outArr(outRow, 14) = "Evet"
        Else
            outArr(outRow, 14) = "Hayir"
        End If
        
        dictAlindi.Add ttnKey, True
NextI2:
    Next i
    
    Erase arr
    
    ' Yeni sayfa olustur
    Set wsYeni = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsYeni.Name = "etiketten gecti mi"
    
    ' Basliklar
    wsYeni.Cells(1, 1).Value = "TTN"
    wsYeni.Cells(1, 2).Value = "Unite Kodu"
    wsYeni.Cells(1, 3).Value = "Toplama Sistemi"
    wsYeni.Cells(1, 4).Value = "Ulke"
    wsYeni.Cells(1, 5).Value = "Sonuc"
    wsYeni.Cells(1, 6).Value = "Unite Olusturma Tarihi"
    wsYeni.Cells(1, 7).Value = "Ilk Gorunen Hat"
    wsYeni.Cells(1, 8).Value = "Ilk Gorunen Zaman"
    wsYeni.Cells(1, 9).Value = "Son Gorunen Hat"
    wsYeni.Cells(1, 10).Value = "Son Gorunen Zaman"
    wsYeni.Cells(1, 11).Value = "Koli Gecis Farki"
    wsYeni.Cells(1, 12).Value = "Istisna Okutan Kullanici"
    wsYeni.Cells(1, 13).Value = "Parti Tanim"
    wsYeni.Cells(1, 14).Value = "Etiketten Gecti mi"
    wsYeni.Rows(1).Font.Bold = True
    wsYeni.Rows(1).Interior.Color = RGB(31, 78, 121)
    wsYeni.Rows(1).Font.Color = RGB(255, 255, 255)
    
    ' Veriyi yaz
    If outRow > 0 Then
        Dim finalArr() As Variant
        ReDim finalArr(1 To outRow, 1 To 14)
        For i = 1 To outRow
            For j = 1 To 14
                finalArr(i, j) = outArr(i, j)
            Next j
        Next i
        
        ' TTN ve Unite Kodu metin formati
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 1)).NumberFormat = "@"
        wsYeni.Range(wsYeni.Cells(2, 2), wsYeni.Cells(outRow + 1, 2)).NumberFormat = "@"
        
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 14)).Value = finalArr
        
        ' Zaman ve fark formatlari
        wsYeni.Range(wsYeni.Cells(2, 8), wsYeni.Cells(outRow + 1, 8)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 10), wsYeni.Cells(outRow + 1, 10)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 11), wsYeni.Cells(outRow + 1, 11)).NumberFormat = "[h]:mm:ss"
        
        ' AutoFilter
        wsYeni.Range(wsYeni.Cells(1, 1), wsYeni.Cells(outRow + 1, 14)).AutoFilter
        
        Erase finalArr
    End If
    
    Erase outArr
    
    ' Sutun genisligi
    wsYeni.Columns("A:N").AutoFit
    
    ' Freeze
    wsYeni.Activate
    wsYeni.Range("A2").Select
    ActiveWindow.FreezePanes = True
    
    Application.StatusBar = False
    LogYaz "BILGI", "etiketten gecti mi", "-", outRow, "Karekod/Beden Eksiltme satirlari tarandi"
    
    Set dictEtiket = Nothing
    Set dictAlindi = Nothing
    
End Sub

' ============================================================
' ETIKETE YANLIS GITMIS SAYFASI (Bagimsiz prosedur)
' 100 sayfasinda Parti Tanim "karekod" VE "beden eksiltme"
' ICERMEYEN satirlarin 122'de Islem PC = "ETIKET" kaydi
' varsa listeye alir. Yani etikete gitmemesi gerekirken gitmis.
' TTN basina 1 satir.
' ============================================================
Private Sub EtiketeYanlisGitmisEkle()
    
    Dim ws100 As Worksheet
    Dim ws122 As Worksheet
    Dim wsYeni As Worksheet
    Dim i As Long, j As Long
    Dim sonSatir100 As Long, sonSatir122 As Long
    Dim sonSutun100 As Long
    
    ' 100 sutun indeksleri
    Dim cTTN As Long, cUnite As Long, cToplama As Long, cUlke As Long
    Dim cSonuc As Long, cOlusTar As Long, cUniteOlusTar As Long
    Dim cIlkHat As Long, cIlkZm As Long, cSonHat As Long, cSonZm As Long
    Dim cFark As Long, cIstisna As Long, cParti As Long
    
    ' 122 sutun indeksleri
    Dim cTema As Long, cPC As Long
    
    Dim col As Long
    Dim colBaslik As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    
    If Not SayfaVarMi("122") Then
        LogYaz "UYARI", "etikete yanlis gitmis", "-", 0, "122 sayfasi yok, olusturulamadi."
        Exit Sub
    End If
    Set ws122 = ThisWorkbook.Sheets("122")
    
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    sonSutun100 = ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
    
    If sonSatir100 < 2 Then
        LogYaz "UYARI", "etikete yanlis gitmis", "-", 0, "100 sayfasinda veri yok!"
        Exit Sub
    End If
    
    ' 100 sutunlarini bul
    For col = 1 To sonSutun100
        colBaslik = UCase(Trim(CStr(ws100.Cells(1, col).Value)))
        If cTTN = 0 And colBaslik = "TTN" Then cTTN = col
        If cUnite = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "KOD") > 0 Then cUnite = col
        If cToplama = 0 And InStr(colBaslik, "TOPLAMA") > 0 And InStr(colBaslik, "SISTEM") > 0 Then cToplama = col
        If cUlke = 0 And colBaslik = "ULKE" Then cUlke = col
        If cSonuc = 0 And InStr(colBaslik, "SONU") > 0 Then cSonuc = col
        If cOlusTar = 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 And col <= 5 Then cOlusTar = col
        If cUniteOlusTar = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 Then cUniteOlusTar = col
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "HAT") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkHat = 0 Then cIlkHat = col
            If InStr(colBaslik, "SON") > 0 And cSonHat = 0 Then cSonHat = col
        End If
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "ZAM") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkZm = 0 Then cIlkZm = col
            If InStr(colBaslik, "SON") > 0 And cSonZm = 0 Then cSonZm = col
        End If
        If cFark = 0 And InStr(colBaslik, "KOLI GECIS FARK") > 0 Then cFark = col
        If cIstisna = 0 And InStr(colBaslik, "STISNA OKUTAN") > 0 Then cIstisna = col
        If cParti = 0 And InStr(colBaslik, "PARTI") > 0 And InStr(colBaslik, "TAN") > 0 Then cParti = col
    Next col
    
    If cTTN = 0 Or cParti = 0 Then
        LogYaz "HATA", "etikete yanlis gitmis", "-", 0, "TTN veya Parti Tanim sutunu bulunamadi!"
        Exit Sub
    End If
    
    ' 122 sutunlarini bul
    Dim sonSutun122 As Long
    sonSutun122 = ws122.Cells(1, ws122.Columns.Count).End(xlToLeft).Column
    cTema = 0: cPC = 0
    For col = 1 To sonSutun122
        colBaslik = UCase(Trim(CStr(ws122.Cells(1, col).Value)))
        If InStr(colBaslik, "TEMA") > 0 And InStr(colBaslik, "TAK") > 0 Then cTema = col
        If InStr(colBaslik, "PC") > 0 Then cPC = col
    Next col
    
    If cTema = 0 Or cPC = 0 Then
        LogYaz "HATA", "etikete yanlis gitmis", "-", 0, "122 Tema/PC sutunu bulunamadi!"
        Exit Sub
    End If
    
    Application.StatusBar = "122'de ETIKET kayitlari taraniyor..."
    
    ' 122'yi tara: ETIKET iceren TTN'leri Dictionary'e at
    sonSatir122 = ws122.Cells(ws122.Rows.Count, 1).End(xlUp).Row
    Dim dictEtiket As Object
    Set dictEtiket = CreateObject("Scripting.Dictionary")
    dictEtiket.CompareMode = vbTextCompare
    
    If sonSatir122 >= 2 Then
        Dim arrTema As Variant, arrPC As Variant
        arrTema = ws122.Range(ws122.Cells(2, cTema), ws122.Cells(sonSatir122, cTema)).Value
        arrPC = ws122.Range(ws122.Cells(2, cPC), ws122.Cells(sonSatir122, cPC)).Value
        
        Dim pcVal As String
        Dim ttnVal As String
        For i = 1 To UBound(arrTema, 1)
            pcVal = UCase(Trim(CStr(arrPC(i, 1))))
            If pcVal = "ETIKET" Then
                ttnVal = Trim(CStr(arrTema(i, 1)))
                If Len(ttnVal) > 0 And Not dictEtiket.Exists(ttnVal) Then
                    dictEtiket.Add ttnVal, True
                End If
            End If
        Next i
        
        Erase arrTema
        Erase arrPC
    End If
    
    Application.StatusBar = "100 sayfasi analiz ediliyor..."
    
    ' 100'u diziye oku
    Dim arr As Variant
    arr = ws100.Range(ws100.Cells(2, 1), ws100.Cells(sonSatir100, sonSutun100)).Value
    
    Dim satirSay As Long
    satirSay = UBound(arr, 1)
    
    ' Cikis dizisi: 14 sutun (13 + Etiketten Gecti mi)
    Dim outArr() As Variant
    ReDim outArr(1 To satirSay, 1 To 14)
    Dim outRow As Long
    outRow = 0
    
    Dim dictAlindi As Object
    Set dictAlindi = CreateObject("Scripting.Dictionary")
    dictAlindi.CompareMode = vbTextCompare
    
    Dim partiVal As String
    Dim ttnKey As String
    Dim ulkeVal As String
    
    For i = 1 To satirSay
        ttnKey = Trim(CStr(arr(i, cTTN)))
        If Len(ttnKey) = 0 Then GoTo NextI3
        If dictAlindi.Exists(ttnKey) Then GoTo NextI3
        
        partiVal = CStr(arr(i, cParti))
        If cUlke > 0 Then ulkeVal = CStr(arr(i, cUlke)) Else ulkeVal = ""
        
        ' Kural 1: Etiket gerektirmemeli (Parti Tanim VE Ulke listesi negatif)
        If EtiketGerekiyorMu(partiVal, ulkeVal) Then GoTo NextI3
        
        ' Kural 2: 122'de ETIKET gecmis olmali (yanlislikla gitmis)
        If Not dictEtiket.Exists(ttnKey) Then GoTo NextI3
        
        ' Kurallari gecti, ekle
        outRow = outRow + 1
        outArr(outRow, 1) = CStr(arr(i, cTTN))
        If cUnite > 0 Then outArr(outRow, 2) = CStr(arr(i, cUnite))
        If cToplama > 0 Then outArr(outRow, 3) = arr(i, cToplama)
        If cUlke > 0 Then outArr(outRow, 4) = arr(i, cUlke)
        If cSonuc > 0 Then outArr(outRow, 5) = arr(i, cSonuc)
        If cUniteOlusTar > 0 Then outArr(outRow, 6) = arr(i, cUniteOlusTar)
        If cIlkHat > 0 Then outArr(outRow, 7) = arr(i, cIlkHat)
        If cIlkZm > 0 Then outArr(outRow, 8) = arr(i, cIlkZm)
        If cSonHat > 0 Then outArr(outRow, 9) = arr(i, cSonHat)
        If cSonZm > 0 Then outArr(outRow, 10) = arr(i, cSonZm)
        If cFark > 0 Then outArr(outRow, 11) = arr(i, cFark)
        If cIstisna > 0 Then outArr(outRow, 12) = arr(i, cIstisna)
        outArr(outRow, 13) = arr(i, cParti)
        outArr(outRow, 14) = "Evet" ' hepsi etikete gitmis
        
        dictAlindi.Add ttnKey, True
NextI3:
    Next i
    
    Erase arr
    
    ' Yeni sayfa olustur
    Set wsYeni = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsYeni.Name = "etikete yanlis gitmis"
    
    ' Basliklar
    wsYeni.Cells(1, 1).Value = "TTN"
    wsYeni.Cells(1, 2).Value = "Unite Kodu"
    wsYeni.Cells(1, 3).Value = "Toplama Sistemi"
    wsYeni.Cells(1, 4).Value = "Ulke"
    wsYeni.Cells(1, 5).Value = "Sonuc"
    wsYeni.Cells(1, 6).Value = "Unite Olusturma Tarihi"
    wsYeni.Cells(1, 7).Value = "Ilk Gorunen Hat"
    wsYeni.Cells(1, 8).Value = "Ilk Gorunen Zaman"
    wsYeni.Cells(1, 9).Value = "Son Gorunen Hat"
    wsYeni.Cells(1, 10).Value = "Son Gorunen Zaman"
    wsYeni.Cells(1, 11).Value = "Koli Gecis Farki"
    wsYeni.Cells(1, 12).Value = "Istisna Okutan Kullanici"
    wsYeni.Cells(1, 13).Value = "Parti Tanim"
    wsYeni.Cells(1, 14).Value = "Etiketten Gecti mi"
    wsYeni.Rows(1).Font.Bold = True
    wsYeni.Rows(1).Interior.Color = RGB(192, 0, 0)
    wsYeni.Rows(1).Font.Color = RGB(255, 255, 255)
    
    ' Veriyi yaz
    If outRow > 0 Then
        Dim finalArr() As Variant
        ReDim finalArr(1 To outRow, 1 To 14)
        For i = 1 To outRow
            For j = 1 To 14
                finalArr(i, j) = outArr(i, j)
            Next j
        Next i
        
        ' TTN ve Unite Kodu metin formati
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 1)).NumberFormat = "@"
        wsYeni.Range(wsYeni.Cells(2, 2), wsYeni.Cells(outRow + 1, 2)).NumberFormat = "@"
        
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 14)).Value = finalArr
        
        ' Zaman ve fark formatlari
        wsYeni.Range(wsYeni.Cells(2, 8), wsYeni.Cells(outRow + 1, 8)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 10), wsYeni.Cells(outRow + 1, 10)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 11), wsYeni.Cells(outRow + 1, 11)).NumberFormat = "[h]:mm:ss"
        
        ' AutoFilter
        wsYeni.Range(wsYeni.Cells(1, 1), wsYeni.Cells(outRow + 1, 14)).AutoFilter
        
        Erase finalArr
    End If
    
    Erase outArr
    
    wsYeni.Columns("A:N").AutoFit
    
    wsYeni.Activate
    wsYeni.Range("A2").Select
    ActiveWindow.FreezePanes = True
    
    Application.StatusBar = False
    LogYaz "BILGI", "etikete yanlis gitmis", "-", outRow, "Yanlis etikete giden koliler tespit edildi"
    
    Set dictEtiket = Nothing
    Set dictAlindi = Nothing
    
End Sub

' ============================================================
' ARAFTA KALANLAR SAYFASI (Bagimsiz prosedur)
' Etiket gerektirmeyen koliler icin 112'deki "Desiden Gecti"
' degerini getirir. Kullanici AutoFilter ile Dogru/Yanlis
' filtreleyebilir.
' TTN basina 1 satir.
' ============================================================
Private Sub AraftaKalanlarEkle()
    
    Dim ws100 As Worksheet
    Dim ws112 As Worksheet
    Dim wsYeni As Worksheet
    Dim i As Long, j As Long
    Dim sonSatir100 As Long, sonSatir112 As Long
    Dim sonSutun100 As Long
    
    ' 100 sutun indeksleri
    Dim cTTN As Long, cUnite As Long, cToplama As Long, cUlke As Long
    Dim cSonuc As Long, cOlusTar As Long, cUniteOlusTar As Long
    Dim cIlkHat As Long, cIlkZm As Long, cSonHat As Long, cSonZm As Long
    Dim cFark As Long, cIstisna As Long, cParti As Long
    
    ' 112 sutun indeksleri
    Dim cTakip As Long, cDesiGecti As Long
    
    Dim col As Long
    Dim colBaslik As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    
    If Not SayfaVarMi("112") Then
        LogYaz "UYARI", "arafta kalanlar", "-", 0, "112 sayfasi yok, olusturulamadi."
        Exit Sub
    End If
    Set ws112 = ThisWorkbook.Sheets("112")
    
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    sonSutun100 = ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
    
    If sonSatir100 < 2 Then
        LogYaz "UYARI", "arafta kalanlar", "-", 0, "100 sayfasinda veri yok!"
        Exit Sub
    End If
    
    ' 100 sutunlarini bul
    For col = 1 To sonSutun100
        colBaslik = UCase(Trim(CStr(ws100.Cells(1, col).Value)))
        If cTTN = 0 And colBaslik = "TTN" Then cTTN = col
        If cUnite = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "KOD") > 0 Then cUnite = col
        If cToplama = 0 And InStr(colBaslik, "TOPLAMA") > 0 And InStr(colBaslik, "SISTEM") > 0 Then cToplama = col
        If cUlke = 0 And colBaslik = "ULKE" Then cUlke = col
        If cSonuc = 0 And InStr(colBaslik, "SONU") > 0 Then cSonuc = col
        If cOlusTar = 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 And col <= 5 Then cOlusTar = col
        If cUniteOlusTar = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 Then cUniteOlusTar = col
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "HAT") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkHat = 0 Then cIlkHat = col
            If InStr(colBaslik, "SON") > 0 And cSonHat = 0 Then cSonHat = col
        End If
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "ZAM") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkZm = 0 Then cIlkZm = col
            If InStr(colBaslik, "SON") > 0 And cSonZm = 0 Then cSonZm = col
        End If
        If cFark = 0 And InStr(colBaslik, "KOLI GECIS FARK") > 0 Then cFark = col
        If cIstisna = 0 And InStr(colBaslik, "STISNA OKUTAN") > 0 Then cIstisna = col
        If cParti = 0 And InStr(colBaslik, "PARTI") > 0 And InStr(colBaslik, "TAN") > 0 Then cParti = col
    Next col
    
    If cTTN = 0 Then
        LogYaz "HATA", "arafta kalanlar", "-", 0, "TTN sutunu bulunamadi!"
        Exit Sub
    End If
    
    ' 112 sutunlarini bul: Takip Numarasi ve Desiden Gecti
    Dim sonSutun112 As Long
    sonSutun112 = ws112.Cells(1, ws112.Columns.Count).End(xlToLeft).Column
    cTakip = 0: cDesiGecti = 0
    For col = 1 To sonSutun112
        colBaslik = UCase(Trim(CStr(ws112.Cells(1, col).Value)))
        If InStr(colBaslik, "TAKIP") > 0 And InStr(colBaslik, "NUMAR") > 0 Then cTakip = col
        If InStr(colBaslik, "DESI") > 0 And InStr(colBaslik, "GE") > 0 And InStr(colBaslik, "TI") > 0 Then
            If InStr(colBaslik, "TAR") = 0 And InStr(colBaslik, "KULLAN") = 0 Then cDesiGecti = col
        End If
    Next col
    
    If cTakip = 0 Or cDesiGecti = 0 Then
        LogYaz "HATA", "arafta kalanlar", "-", 0, "112 Takip/DesidenGecti sutunu bulunamadi (Takip:" & cTakip & " Desi:" & cDesiGecti & ")"
        Exit Sub
    End If
    
    Application.StatusBar = "112 Desiden Gecti bilgisi okunuyor..."
    
    ' 112'yi tara: TTN -> Desiden Gecti Dictionary
    sonSatir112 = ws112.Cells(ws112.Rows.Count, 1).End(xlUp).Row
    Dim dictDesi As Object
    Set dictDesi = CreateObject("Scripting.Dictionary")
    dictDesi.CompareMode = vbTextCompare
    
    If sonSatir112 >= 2 Then
        Dim arrTakip As Variant, arrDesi As Variant
        arrTakip = ws112.Range(ws112.Cells(2, cTakip), ws112.Cells(sonSatir112, cTakip)).Value
        arrDesi = ws112.Range(ws112.Cells(2, cDesiGecti), ws112.Cells(sonSatir112, cDesiGecti)).Value
        
        Dim ttnVal As String
        For i = 1 To UBound(arrTakip, 1)
            ttnVal = Trim(CStr(arrTakip(i, 1)))
            If Len(ttnVal) > 0 And Not dictDesi.Exists(ttnVal) Then
                If UCase(CStr(arrDesi(i, 1))) = "TRUE" Or UCase(CStr(arrDesi(i, 1))) = "DOGRU" Or arrDesi(i, 1) = True Then
                    dictDesi.Add ttnVal, "Dogru"
                Else
                    dictDesi.Add ttnVal, "Yanlis"
                End If
            End If
        Next i
        
        Erase arrTakip
        Erase arrDesi
    End If
    
    Application.StatusBar = "100 sayfasi analiz ediliyor..."
    
    ' 100'u diziye oku
    Dim arr As Variant
    arr = ws100.Range(ws100.Cells(2, 1), ws100.Cells(sonSatir100, sonSutun100)).Value
    
    Dim satirSay As Long
    satirSay = UBound(arr, 1)
    
    ' Cikis dizisi: 14 sutun (13 + Desiden Gecti)
    Dim outArr() As Variant
    ReDim outArr(1 To satirSay, 1 To 14)
    Dim outRow As Long
    outRow = 0
    
    Dim dictAlindi As Object
    Set dictAlindi = CreateObject("Scripting.Dictionary")
    dictAlindi.CompareMode = vbTextCompare
    
    Dim partiVal As String
    Dim ttnKey As String
    Dim ulkeVal As String
    
    For i = 1 To satirSay
        ttnKey = Trim(CStr(arr(i, cTTN)))
        If Len(ttnKey) = 0 Then GoTo NextI4
        If dictAlindi.Exists(ttnKey) Then GoTo NextI4
        
        partiVal = CStr(arr(i, cParti))
        If cUlke > 0 Then ulkeVal = CStr(arr(i, cUlke)) Else ulkeVal = ""
        
        ' Kural: Etiket gerektirmemeli
        If EtiketGerekiyorMu(partiVal, ulkeVal) Then GoTo NextI4
        
        ' Kurali gecti, ekle
        outRow = outRow + 1
        outArr(outRow, 1) = CStr(arr(i, cTTN))
        If cUnite > 0 Then outArr(outRow, 2) = CStr(arr(i, cUnite))
        If cToplama > 0 Then outArr(outRow, 3) = arr(i, cToplama)
        If cUlke > 0 Then outArr(outRow, 4) = arr(i, cUlke)
        If cSonuc > 0 Then outArr(outRow, 5) = arr(i, cSonuc)
        If cUniteOlusTar > 0 Then outArr(outRow, 6) = arr(i, cUniteOlusTar)
        If cIlkHat > 0 Then outArr(outRow, 7) = arr(i, cIlkHat)
        If cIlkZm > 0 Then outArr(outRow, 8) = arr(i, cIlkZm)
        If cSonHat > 0 Then outArr(outRow, 9) = arr(i, cSonHat)
        If cSonZm > 0 Then outArr(outRow, 10) = arr(i, cSonZm)
        If cFark > 0 Then outArr(outRow, 11) = arr(i, cFark)
        If cIstisna > 0 Then outArr(outRow, 12) = arr(i, cIstisna)
        If cParti > 0 Then outArr(outRow, 13) = arr(i, cParti)
        
        ' Desiden Gecti kontrolu (112'den)
        If dictDesi.Exists(ttnKey) Then
            outArr(outRow, 14) = dictDesi(ttnKey)
        Else
            outArr(outRow, 14) = "112 raporunda bu ttn yok"
        End If
        
        dictAlindi.Add ttnKey, True
NextI4:
    Next i
    
    Erase arr
    
    ' Yeni sayfa olustur
    Set wsYeni = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsYeni.Name = "arafta kalanlar"
    
    ' Basliklar
    wsYeni.Cells(1, 1).Value = "TTN"
    wsYeni.Cells(1, 2).Value = "Unite Kodu"
    wsYeni.Cells(1, 3).Value = "Toplama Sistemi"
    wsYeni.Cells(1, 4).Value = "Ulke"
    wsYeni.Cells(1, 5).Value = "Sonuc"
    wsYeni.Cells(1, 6).Value = "Unite Olusturma Tarihi"
    wsYeni.Cells(1, 7).Value = "Ilk Gorunen Hat"
    wsYeni.Cells(1, 8).Value = "Ilk Gorunen Zaman"
    wsYeni.Cells(1, 9).Value = "Son Gorunen Hat"
    wsYeni.Cells(1, 10).Value = "Son Gorunen Zaman"
    wsYeni.Cells(1, 11).Value = "Koli Gecis Farki"
    wsYeni.Cells(1, 12).Value = "Istisna Okutan Kullanici"
    wsYeni.Cells(1, 13).Value = "Parti Tanim"
    wsYeni.Cells(1, 14).Value = "Desiden Gecti"
    wsYeni.Rows(1).Font.Bold = True
    wsYeni.Rows(1).Interior.Color = RGB(128, 96, 0)
    wsYeni.Rows(1).Font.Color = RGB(255, 255, 255)
    
    ' Veriyi yaz
    If outRow > 0 Then
        Dim finalArr() As Variant
        ReDim finalArr(1 To outRow, 1 To 14)
        For i = 1 To outRow
            For j = 1 To 14
                finalArr(i, j) = outArr(i, j)
            Next j
        Next i
        
        ' TTN ve Unite Kodu metin formati
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 1)).NumberFormat = "@"
        wsYeni.Range(wsYeni.Cells(2, 2), wsYeni.Cells(outRow + 1, 2)).NumberFormat = "@"
        
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 14)).Value = finalArr
        
        ' Zaman ve fark formatlari
        wsYeni.Range(wsYeni.Cells(2, 8), wsYeni.Cells(outRow + 1, 8)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 10), wsYeni.Cells(outRow + 1, 10)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 11), wsYeni.Cells(outRow + 1, 11)).NumberFormat = "[h]:mm:ss"
        
        ' AutoFilter
        wsYeni.Range(wsYeni.Cells(1, 1), wsYeni.Cells(outRow + 1, 14)).AutoFilter
        
        Erase finalArr
    End If
    
    Erase outArr
    
    wsYeni.Columns("A:N").AutoFit
    
    wsYeni.Activate
    wsYeni.Range("A2").Select
    ActiveWindow.FreezePanes = True
    
    Application.StatusBar = False
    LogYaz "BILGI", "arafta kalanlar", "-", outRow, "Etiket olmayan koliler + Desiden Gecti bilgisi"
    
    Set dictDesi = Nothing
    Set dictAlindi = Nothing
    
End Sub

' ============================================================
' ARAFTA KALAN ETIKET SAYFASI (Bagimsiz prosedur)
' Etiket gerektiren koliler (karekod/beden eksiltme/etiket ulkeleri)
' icin 112'deki "Desiden Gecti" degerini getirir.
' TTN basina 1 satir.
' ============================================================
Private Sub AraftaKalanEtiketEkle()
    
    Dim ws100 As Worksheet
    Dim ws112 As Worksheet
    Dim wsYeni As Worksheet
    Dim i As Long, j As Long
    Dim sonSatir100 As Long, sonSatir112 As Long
    Dim sonSutun100 As Long
    
    Dim cTTN As Long, cUnite As Long, cToplama As Long, cUlke As Long
    Dim cSonuc As Long, cOlusTar As Long, cUniteOlusTar As Long
    Dim cIlkHat As Long, cIlkZm As Long, cSonHat As Long, cSonZm As Long
    Dim cFark As Long, cIstisna As Long, cParti As Long
    
    Dim cTakip As Long, cDesiGecti As Long
    
    Dim col As Long
    Dim colBaslik As String
    
    Set ws100 = ThisWorkbook.Sheets("100")
    
    If Not SayfaVarMi("112") Then
        LogYaz "UYARI", "arafta kalan etiket", "-", 0, "112 sayfasi yok, olusturulamadi."
        Exit Sub
    End If
    Set ws112 = ThisWorkbook.Sheets("112")
    
    sonSatir100 = ws100.Cells(ws100.Rows.Count, 1).End(xlUp).Row
    sonSutun100 = ws100.Cells(1, ws100.Columns.Count).End(xlToLeft).Column
    
    If sonSatir100 < 2 Then
        LogYaz "UYARI", "arafta kalan etiket", "-", 0, "100 sayfasinda veri yok!"
        Exit Sub
    End If
    
    ' 100 sutunlarini bul
    For col = 1 To sonSutun100
        colBaslik = UCase(Trim(CStr(ws100.Cells(1, col).Value)))
        If cTTN = 0 And colBaslik = "TTN" Then cTTN = col
        If cUnite = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "KOD") > 0 Then cUnite = col
        If cToplama = 0 And InStr(colBaslik, "TOPLAMA") > 0 And InStr(colBaslik, "SISTEM") > 0 Then cToplama = col
        If cUlke = 0 And colBaslik = "ULKE" Then cUlke = col
        If cSonuc = 0 And InStr(colBaslik, "SONU") > 0 Then cSonuc = col
        If cOlusTar = 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 And col <= 5 Then cOlusTar = col
        If cUniteOlusTar = 0 And InStr(colBaslik, "NITE") > 0 And InStr(colBaslik, "OLU") > 0 And InStr(colBaslik, "TAR") > 0 Then cUniteOlusTar = col
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "HAT") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkHat = 0 Then cIlkHat = col
            If InStr(colBaslik, "SON") > 0 And cSonHat = 0 Then cSonHat = col
        End If
        If InStr(colBaslik, "GORUNEN") > 0 And InStr(colBaslik, "ZAM") > 0 Then
            If (InStr(colBaslik, "ILK") > 0 Or InStr(colBaslik, "LK") > 0) And cIlkZm = 0 Then cIlkZm = col
            If InStr(colBaslik, "SON") > 0 And cSonZm = 0 Then cSonZm = col
        End If
        If cFark = 0 And InStr(colBaslik, "KOLI GECIS FARK") > 0 Then cFark = col
        If cIstisna = 0 And InStr(colBaslik, "STISNA OKUTAN") > 0 Then cIstisna = col
        If cParti = 0 And InStr(colBaslik, "PARTI") > 0 And InStr(colBaslik, "TAN") > 0 Then cParti = col
    Next col
    
    If cTTN = 0 Then
        LogYaz "HATA", "arafta kalan etiket", "-", 0, "TTN sutunu bulunamadi!"
        Exit Sub
    End If
    
    ' 112 sutunlarini bul
    Dim sonSutun112 As Long
    sonSutun112 = ws112.Cells(1, ws112.Columns.Count).End(xlToLeft).Column
    cTakip = 0: cDesiGecti = 0
    For col = 1 To sonSutun112
        colBaslik = UCase(Trim(CStr(ws112.Cells(1, col).Value)))
        If InStr(colBaslik, "TAKIP") > 0 And InStr(colBaslik, "NUMAR") > 0 Then cTakip = col
        If InStr(colBaslik, "DESI") > 0 And InStr(colBaslik, "GE") > 0 And InStr(colBaslik, "TI") > 0 Then
            If InStr(colBaslik, "TAR") = 0 And InStr(colBaslik, "KULLAN") = 0 Then cDesiGecti = col
        End If
    Next col
    
    If cTakip = 0 Or cDesiGecti = 0 Then
        LogYaz "HATA", "arafta kalan etiket", "-", 0, "112 Takip/DesidenGecti bulunamadi"
        Exit Sub
    End If
    
    Application.StatusBar = "112 Desiden Gecti okunuyor (etiket)..."
    
    sonSatir112 = ws112.Cells(ws112.Rows.Count, 1).End(xlUp).Row
    Dim dictDesi As Object
    Set dictDesi = CreateObject("Scripting.Dictionary")
    dictDesi.CompareMode = vbTextCompare
    
    If sonSatir112 >= 2 Then
        Dim arrTakip As Variant, arrDesi As Variant
        arrTakip = ws112.Range(ws112.Cells(2, cTakip), ws112.Cells(sonSatir112, cTakip)).Value
        arrDesi = ws112.Range(ws112.Cells(2, cDesiGecti), ws112.Cells(sonSatir112, cDesiGecti)).Value
        
        Dim ttnVal As String
        For i = 1 To UBound(arrTakip, 1)
            ttnVal = Trim(CStr(arrTakip(i, 1)))
            If Len(ttnVal) > 0 And Not dictDesi.Exists(ttnVal) Then
                If UCase(CStr(arrDesi(i, 1))) = "TRUE" Or UCase(CStr(arrDesi(i, 1))) = "DOGRU" Or arrDesi(i, 1) = True Then
                    dictDesi.Add ttnVal, "Dogru"
                Else
                    dictDesi.Add ttnVal, "Yanlis"
                End If
            End If
        Next i
        
        Erase arrTakip
        Erase arrDesi
    End If
    
    Application.StatusBar = "Etiket kolileri analiz ediliyor..."
    
    Dim arr As Variant
    arr = ws100.Range(ws100.Cells(2, 1), ws100.Cells(sonSatir100, sonSutun100)).Value
    
    Dim satirSay As Long
    satirSay = UBound(arr, 1)
    
    Dim outArr() As Variant
    ReDim outArr(1 To satirSay, 1 To 14)
    Dim outRow As Long
    outRow = 0
    
    Dim dictAlindi As Object
    Set dictAlindi = CreateObject("Scripting.Dictionary")
    dictAlindi.CompareMode = vbTextCompare
    
    Dim partiVal As String
    Dim ttnKey As String
    Dim ulkeVal As String
    
    For i = 1 To satirSay
        ttnKey = Trim(CStr(arr(i, cTTN)))
        If Len(ttnKey) = 0 Then GoTo NextI5
        If dictAlindi.Exists(ttnKey) Then GoTo NextI5
        
        partiVal = CStr(arr(i, cParti))
        If cUlke > 0 Then ulkeVal = CStr(arr(i, cUlke)) Else ulkeVal = ""
        
        ' Kural: Etiket gerektirmeli (tersi)
        If Not EtiketGerekiyorMu(partiVal, ulkeVal) Then GoTo NextI5
        
        outRow = outRow + 1
        outArr(outRow, 1) = CStr(arr(i, cTTN))
        If cUnite > 0 Then outArr(outRow, 2) = CStr(arr(i, cUnite))
        If cToplama > 0 Then outArr(outRow, 3) = arr(i, cToplama)
        If cUlke > 0 Then outArr(outRow, 4) = arr(i, cUlke)
        If cSonuc > 0 Then outArr(outRow, 5) = arr(i, cSonuc)
        If cUniteOlusTar > 0 Then outArr(outRow, 6) = arr(i, cUniteOlusTar)
        If cIlkHat > 0 Then outArr(outRow, 7) = arr(i, cIlkHat)
        If cIlkZm > 0 Then outArr(outRow, 8) = arr(i, cIlkZm)
        If cSonHat > 0 Then outArr(outRow, 9) = arr(i, cSonHat)
        If cSonZm > 0 Then outArr(outRow, 10) = arr(i, cSonZm)
        If cFark > 0 Then outArr(outRow, 11) = arr(i, cFark)
        If cIstisna > 0 Then outArr(outRow, 12) = arr(i, cIstisna)
        If cParti > 0 Then outArr(outRow, 13) = arr(i, cParti)
        
        If dictDesi.Exists(ttnKey) Then
            outArr(outRow, 14) = dictDesi(ttnKey)
        Else
            outArr(outRow, 14) = "112 raporunda bu ttn yok"
        End If
        
        dictAlindi.Add ttnKey, True
NextI5:
    Next i
    
    Erase arr
    
    Set wsYeni = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsYeni.Name = "arafta kalan etiket"
    
    wsYeni.Cells(1, 1).Value = "TTN"
    wsYeni.Cells(1, 2).Value = "Unite Kodu"
    wsYeni.Cells(1, 3).Value = "Toplama Sistemi"
    wsYeni.Cells(1, 4).Value = "Ulke"
    wsYeni.Cells(1, 5).Value = "Sonuc"
    wsYeni.Cells(1, 6).Value = "Unite Olusturma Tarihi"
    wsYeni.Cells(1, 7).Value = "Ilk Gorunen Hat"
    wsYeni.Cells(1, 8).Value = "Ilk Gorunen Zaman"
    wsYeni.Cells(1, 9).Value = "Son Gorunen Hat"
    wsYeni.Cells(1, 10).Value = "Son Gorunen Zaman"
    wsYeni.Cells(1, 11).Value = "Koli Gecis Farki"
    wsYeni.Cells(1, 12).Value = "Istisna Okutan Kullanici"
    wsYeni.Cells(1, 13).Value = "Parti Tanim"
    wsYeni.Cells(1, 14).Value = "Desiden Gecti"
    wsYeni.Rows(1).Font.Bold = True
    wsYeni.Rows(1).Interior.Color = RGB(0, 112, 60)
    wsYeni.Rows(1).Font.Color = RGB(255, 255, 255)
    
    If outRow > 0 Then
        Dim finalArr() As Variant
        ReDim finalArr(1 To outRow, 1 To 14)
        For i = 1 To outRow
            For j = 1 To 14
                finalArr(i, j) = outArr(i, j)
            Next j
        Next i
        
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 1)).NumberFormat = "@"
        wsYeni.Range(wsYeni.Cells(2, 2), wsYeni.Cells(outRow + 1, 2)).NumberFormat = "@"
        
        wsYeni.Range(wsYeni.Cells(2, 1), wsYeni.Cells(outRow + 1, 14)).Value = finalArr
        
        wsYeni.Range(wsYeni.Cells(2, 8), wsYeni.Cells(outRow + 1, 8)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 10), wsYeni.Cells(outRow + 1, 10)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
        wsYeni.Range(wsYeni.Cells(2, 11), wsYeni.Cells(outRow + 1, 11)).NumberFormat = "[h]:mm:ss"
        
        wsYeni.Range(wsYeni.Cells(1, 1), wsYeni.Cells(outRow + 1, 14)).AutoFilter
        
        Erase finalArr
    End If
    
    Erase outArr
    
    wsYeni.Columns("A:N").AutoFit
    
    wsYeni.Activate
    wsYeni.Range("A2").Select
    ActiveWindow.FreezePanes = True
    
    Application.StatusBar = False
    LogYaz "BILGI", "arafta kalan etiket", "-", outRow, "Etiket kolileri + Desiden Gecti bilgisi"
    
    Set dictDesi = Nothing
    Set dictAlindi = Nothing
    
End Sub

Private Sub EskiSayfalariTemizle()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        Select Case ws.Name
            Case "100", "112", "122", "Pivot", "basarili ama gecmemis", "etiketten gecti mi", "etikete yanlis gitmis", "arafta kalanlar", "arafta kalan etiket": ws.Delete
        End Select
    Next ws
End Sub

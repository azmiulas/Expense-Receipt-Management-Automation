VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private sonVurgulananSatir As Range

'==================================================
' KILAVUZ SAYFASI KONTROLÜ
'==================================================
Private Function KilavuzSekmesiMi(ByVal sayfaAdi As String) As Boolean
    Dim temizAd As String

    temizAd = Replace(Replace(sayfaAdi, "İ", "I"), "ı", "I")
    temizAd = UCase(temizAd)

    KilavuzSekmesiMi = (InStr(temizAd, "KILAVUZ") > 0 _
        Or InStr(temizAd, "KLAVUZ") > 0 _
        Or InStr(temizAd, "KULLANIM") > 0)
End Function

'==================================================
' TÜRKÇE BÜYÜK HARF
'==================================================
Private Function TurkceBuyukHarf(ByVal metin As String) As String
    Dim sonuc As String

    sonuc = Replace(metin, "i", "İ")
    sonuc = Replace(sonuc, "ı", "I")
    sonuc = Replace(sonuc, "ğ", "Ğ")
    sonuc = Replace(sonuc, "ü", "Ü")
    sonuc = Replace(sonuc, "ş", "Ş")
    sonuc = Replace(sonuc, "ö", "Ö")
    sonuc = Replace(sonuc, "ç", "Ç")

    TurkceBuyukHarf = UCase(sonuc)
End Function

'==================================================
' FİRMA OTOMATİK TAMAMLAMA
'==================================================
Private Function FirmaTamamla(ByVal girilen As String, _
    ByVal Sh As Worksheet, ByVal cIsletme As Long, _
    ByVal ilkSatir As Long, ByVal aktifSatir As Long) As String

    Dim aranan As String
    Dim firmaMetni As String
    Dim mevcutDeger As String
    Dim firmalar() As String
    Dim i As Long, r As Long

    aranan = Trim(TurkceBuyukHarf(girilen))

    If Len(aranan) < 2 Then
        FirmaTamamla = aranan
        Exit Function
    End If

    firmaMetni = "5IN1CANPOLAT TEKSTİL|ARBYS|ATAKÖY BALIKÇILIK RESTAURANT|AVRUPA ELEKTRİK|BALCAN LOKANTASI|BAMBİ RESTORAN|BARAN KEBAP ET MANGAL|BARAN LAHMACUN|BAYRAMPAŞA DEPO SVKYT STANDART|BEYOĞLU 1. NOTERLİĞİ|BY ANTAKYALI ELMADAĞ|CAJUN CORNER|CARREFOURSA A.Ş.|CARREFOURSA CİHANGİR GURME|CARREFOURSA TAKSİM MİNİ|CESAM TURİSTİK İŞLETMELER|ÇEŞME MÜZESİ İZMİR|DÖNERÇİ METİN|EREL GIDA TEKSTİL|ESPRESSOLAB|FERHAT MARKET|GÖZDE ETLİ EKMEK EMİNE KARADAŞ|GRATİS İÇ VE DIŞ TİCARET A.Ş.|GÜNEYDOĞU YÖRESEL İSMET AKA|HEDEF KIRTASİYE|HR ITALY|JUSTE GIDA İNŞAAT OTOMOTİV|KANYON THE HOUSE CAFE|KATATÇI DAYIM|KÖŞEM MARKET|KURUKAHVECİ NURİ TOPLAR KAHVE|MİGROS|MİGROS YEMEK|NİZAM PİDE VE GIDA TUR. İNŞ.|NURAK MOBİLYA AKSESUARLARI|ORKA SUPERMARKET|OVALI ETLİ EKMEK|ÖZ URFA|RAMADAN DÜRÜM EVİ|SANTA RIO RESTAURANT|SAR LEZZETİ|SHOW MARKET - GALATA|SİNOSEC ULUSLARARASI LTD. ŞTİ.|SOFRAM KAZIM KESİM|ŞOK MARKETLER TİC. A.Ş.|TAKSİM MARKET|TAKSİM SÜTİŞ|TEŞVİKİYE SARAY GIDA|YEMEK SEPETİ|YILDIZ KEBAP|YURTİÇİ KARGO"

    firmalar = Split(firmaMetni, "|")

    For i = LBound(firmalar) To UBound(firmalar)
        If Left(firmalar(i), Len(aranan)) = aranan Then
            FirmaTamamla = firmalar(i)
            Exit Function
        End If
    Next i

    For i = LBound(firmalar) To UBound(firmalar)
        If InStr(1, firmalar(i), aranan, vbTextCompare) > 0 Then
            FirmaTamamla = firmalar(i)
            Exit Function
        End If
    Next i

    For r = ilkSatir To aktifSatir - 1
        mevcutDeger = Trim(TurkceBuyukHarf(CStr(Sh.Cells(r, cIsletme).Value)))

        If mevcutDeger <> "" And Left(mevcutDeger, Len(aranan)) = aranan Then
            FirmaTamamla = mevcutDeger
            Exit Function
        End If
    Next r

    FirmaTamamla = aranan
End Function

'==================================================
' ESKİ VURGULARI TEMİZLE
'==================================================
Private Sub EskiVurgulariTemizle(ByVal Sh As Worksheet)

    Dim hTarih As Range, hVergisiz As Range
    Dim rToplam As Range
    Dim ilkSatir As Long, sonSatir As Long

    If KilavuzSekmesiMi(Sh.Name) Then Exit Sub

    On Error Resume Next

    Set hTarih = Sh.Cells.Find("TARİH", LookIn:=xlValues, LookAt:=xlPart)
    Set hVergisiz = Sh.Cells.Find("VERGİSİZ", LookIn:=xlValues, LookAt:=xlPart)

    If hTarih Is Nothing Or hVergisiz Is Nothing Then Exit Sub

    ilkSatir = hTarih.Row + 2

    Set rToplam = Sh.Range(Sh.Cells(ilkSatir, hTarih.Column), _
        Sh.Cells(Sh.Rows.Count, hVergisiz.Column)).Find( _
        "TOPLAM", LookIn:=xlValues, LookAt:=xlPart)

    If Not rToplam Is Nothing Then
        sonSatir = rToplam.Row - 2
    Else
        sonSatir = Sh.Cells(Sh.Rows.Count, hVergisiz.Column).End(xlUp).Row
    End If

    If sonSatir >= ilkSatir Then
        Sh.Range(Sh.Cells(ilkSatir, hTarih.Column), _
            Sh.Cells(sonSatir, hVergisiz.Column)).Interior.ColorIndex = xlNone
    End If

    Set sonVurgulananSatir = Nothing
End Sub

'==================================================
' TABLOYU EKRANA SIĞDIR
'==================================================
Public Sub TabloyuEkranaSigdir(ByVal Sh As Worksheet)

    Dim hTarih As Range, hVergisiz As Range
    Dim rToplam As Range
    Dim sonSatir As Long

    If KilavuzSekmesiMi(Sh.Name) Then Exit Sub

    On Error GoTo Cikis

    Application.ScreenUpdating = False

    Set hTarih = Sh.Cells.Find("TARİH", LookIn:=xlValues, LookAt:=xlPart)
    Set hVergisiz = Sh.Cells.Find("VERGİSİZ", LookIn:=xlValues, LookAt:=xlPart)

    If hTarih Is Nothing Or hVergisiz Is Nothing Then GoTo Cikis

    If hTarih.Column > 1 Then
        Sh.Range(Sh.Columns(1), Sh.Columns(hTarih.Column - 1)).EntireColumn.Hidden = True
    End If

    Sh.Range(Sh.Columns(hVergisiz.Column + 1), _
        Sh.Columns(Sh.Columns.Count)).EntireColumn.Hidden = True

    Set rToplam = Sh.Range(Sh.Cells(hTarih.Row + 1, hTarih.Column), _
        Sh.Cells(Sh.Rows.Count, hVergisiz.Column)).Find( _
        "TOPLAM", LookIn:=xlValues, LookAt:=xlPart)

    If Not rToplam Is Nothing Then
        sonSatir = rToplam.Row
        Sh.Rows((sonSatir + 2) & ":" & Sh.Rows.Count).EntireRow.Hidden = True
    End If

    ActiveWindow.DisplayGridlines = False

Cikis:
    Application.ScreenUpdating = True
End Sub

'==================================================
' DOSYA AÇILDIĞINDA
'==================================================
Private Sub Workbook_Open()

    On Error Resume Next

    TabloyuEkranaSigdir ActiveSheet
    EskiVurgulariTemizle ActiveSheet
    Workbook_SheetSelectionChange ActiveSheet, ActiveCell

End Sub

'==================================================
' DOSYA KAPANIRKEN
'==================================================
Private Sub Workbook_BeforeClose(Cancel As Boolean)

    On Error Resume Next
    EskiVurgulariTemizle ActiveSheet

End Sub

'==================================================
' SAYFA AKTİF OLDUĞUNDA
'==================================================
Private Sub Workbook_SheetActivate(ByVal Sh As Object)

    On Error Resume Next

    If TypeOf Sh Is Worksheet Then
        TabloyuEkranaSigdir Sh
        EskiVurgulariTemizle Sh
        Workbook_SheetSelectionChange Sh, ActiveCell
    End If

End Sub

'==================================================
' SATIR SEÇİMİNDE VURGULAMA
'==================================================
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)

    Dim hTarih As Range, hVergisiz As Range
    Dim rToplam As Range
    Dim ilkSatir As Long, sonSatir As Long

    If KilavuzSekmesiMi(Sh.Name) Then Exit Sub

    On Error GoTo Cikis

    If Not sonVurgulananSatir Is Nothing Then
        sonVurgulananSatir.Interior.ColorIndex = xlNone
        Set sonVurgulananSatir = Nothing
    End If

    If Target.Cells.CountLarge > 1 Then Exit Sub

    Set hTarih = Sh.Cells.Find("TARİH", LookIn:=xlValues, LookAt:=xlPart)
    Set hVergisiz = Sh.Cells.Find("VERGİSİZ", LookIn:=xlValues, LookAt:=xlPart)

    If hTarih Is Nothing Or hVergisiz Is Nothing Then Exit Sub

    ilkSatir = hTarih.Row + 2

    Set rToplam = Sh.Range(Sh.Cells(ilkSatir, hTarih.Column), _
        Sh.Cells(Sh.Rows.Count, hVergisiz.Column)).Find( _
        "TOPLAM", LookIn:=xlValues, LookAt:=xlPart)

    If Not rToplam Is Nothing Then
        sonSatir = rToplam.Row - 2
    Else
        sonSatir = Sh.Cells(Sh.Rows.Count, hVergisiz.Column).End(xlUp).Row
    End If

    If Target.Row >= ilkSatir And Target.Row <= sonSatir Then

        If Target.Column >= hTarih.Column And Target.Column <= hVergisiz.Column Then

            Set sonVurgulananSatir = Sh.Range( _
                Sh.Cells(Target.Row, hTarih.Column), _
                Sh.Cells(Target.Row, hVergisiz.Column))

            sonVurgulananSatir.Interior.Color = RGB(221, 235, 247)

        End If
    End If

Cikis:
End Sub

'==================================================
' SAYFADAN ÇIKILDIĞINDA VURGULAMAYI TEMİZLE
'==================================================
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)

    On Error Resume Next

    If Not sonVurgulananSatir Is Nothing Then
        sonVurgulananSatir.Interior.ColorIndex = xlNone
        Set sonVurgulananSatir = Nothing
    End If

End Sub

'==================================================
' HÜCRE DEĞİŞİKLİKLERİ
'==================================================
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)

    Dim hTarih As Range, hIsletme As Range, hTutar As Range
    Dim hKdv1 As Range, hKdv10 As Range, hKdv20 As Range
    Dim hVergisiz As Range, rToplam As Range

    Dim cTarih As Long, cIsletme As Long, cTutar As Long
    Dim cKdv1 As Long, cKdv10 As Long, cKdv20 As Long, cVergisiz As Long

    Dim ilkSatir As Long, sonSatir As Long
    Dim hedefSatir As Long, k As Long, i As Long

    Dim col As Range, hucre As Range
    Dim dosyaAdi As String, ayStr As String
    Dim yilStr As String, gunStr As String
    Dim parcalar() As String

    If KilavuzSekmesiMi(Sh.Name) Then Exit Sub

    On Error GoTo TemizCikis
    Application.EnableEvents = False

    ' 1. SÜTUN GENİŞLİĞİ
    If Target.Cells.CountLarge <= 20 Then
        For Each col In Target.Columns
            col.EntireColumn.AutoFit
            col.EntireColumn.ColumnWidth = col.EntireColumn.ColumnWidth + 4
        Next col
    End If

    ' 2. BAŞLIKLARI BUL
    Set hTarih = Sh.Cells.Find("TARİH", LookIn:=xlValues, LookAt:=xlPart)
    Set hIsletme = Sh.Cells.Find("İŞLETME", LookIn:=xlValues, LookAt:=xlPart)
    Set hTutar = Sh.Cells.Find("TOPLAM TUTAR", LookIn:=xlValues, LookAt:=xlPart)
    Set hKdv1 = Sh.Cells.Find("1 KDV", LookIn:=xlValues, LookAt:=xlPart)
    Set hKdv10 = Sh.Cells.Find("10 KDV", LookIn:=xlValues, LookAt:=xlPart)
    Set hKdv20 = Sh.Cells.Find("20 KDV", LookIn:=xlValues, LookAt:=xlPart)
    Set hVergisiz = Sh.Cells.Find("VERGİSİZ", LookIn:=xlValues, LookAt:=xlPart)

    If hTarih Is Nothing Or hVergisiz Is Nothing _
        Or hIsletme Is Nothing Or hTutar Is Nothing Then GoTo TemizCikis

    cTarih = hTarih.Column
    cIsletme = hIsletme.Column
    cTutar = hTutar.Column
    cVergisiz = hVergisiz.Column

    If Not hKdv1 Is Nothing Then cKdv1 = hKdv1.Column
    If Not hKdv10 Is Nothing Then cKdv10 = hKdv10.Column
    If Not hKdv20 Is Nothing Then cKdv20 = hKdv20.Column

    ilkSatir = hTarih.Row + 2

    ' 3. TEK HÜCRE GİRİŞLERİ
    If Target.Cells.CountLarge = 1 Then

        ' A) TARİH TAMAMLAMA
        If Target.Column = cTarih And IsNumeric(Target.Value) _
            And Target.Value <> "" Then

            If Target.Value >= 1 And Target.Value <= 31 Then

                dosyaAdi = ThisWorkbook.Name

                If InStrRev(dosyaAdi, ".") > 0 Then
                    dosyaAdi = Left(dosyaAdi, InStrRev(dosyaAdi, ".") - 1)
                End If

                dosyaAdi = TurkceBuyukHarf(Trim(dosyaAdi))
                dosyaAdi = Replace(dosyaAdi, "_", " ")
                dosyaAdi = Replace(dosyaAdi, "-", " ")

                ayStr = Format(Month(Date), "00")
                yilStr = CStr(Year(Date))

                parcalar = Split(dosyaAdi, " ")

                For i = LBound(parcalar) To UBound(parcalar)

                    Select Case Trim(parcalar(i))

                        Case "OCAK": ayStr = "01"
                        Case "ŞUBAT", "SUBAT": ayStr = "02"
                        Case "MART": ayStr = "03"
                        Case "NİSAN", "NISAN": ayStr = "04"
                        Case "MAYIS": ayStr = "05"
                        Case "HAZİRAN", "HAZIRAN": ayStr = "06"
                        Case "TEMMUZ": ayStr = "07"
                        Case "AĞUSTOS", "AGUSTOS": ayStr = "08"
                        Case "EYLÜL", "EYLUL": ayStr = "09"
                        Case "EKİM", "EKIM": ayStr = "10"
                        Case "KASIM": ayStr = "11"
                        Case "ARALIK": ayStr = "12"

                    End Select

                    If IsNumeric(Trim(parcalar(i))) _
                        And Len(Trim(parcalar(i))) = 4 Then

                        yilStr = Trim(parcalar(i))

                    End If

                Next i

                gunStr = Format(Target.Value, "00")

                Target.Value = CLng(gunStr & ayStr & yilStr)

                Target.EntireColumn.AutoFit
                Target.EntireColumn.ColumnWidth = _
                    Target.EntireColumn.ColumnWidth + 4

            End If
        End If

        ' B) FİRMA OTOMATİK TAMAMLAMA
        If Target.Column = cIsletme And Target.Value <> "" Then

            Target.Value = FirmaTamamla( _
                CStr(Target.Value), Sh, cIsletme, ilkSatir, Target.Row)

        End If

        ' C) KDV GİRİLİNCE YENİ SATIR EKLEME
        If ((cKdv1 > 0 And Target.Column = cKdv1) _
            Or (cKdv10 > 0 And Target.Column = cKdv10) _
            Or (cKdv20 > 0 And Target.Column = cKdv20)) _
            And Target.Value <> "" Then

            hedefSatir = Target.Row + 1

            If Sh.Cells(Target.Row, cTarih).Borders(xlEdgeBottom).LineStyle = xlContinuous Then

                Sh.Range(Sh.Cells(Target.Row, cTarih), _
                    Sh.Cells(Target.Row, cVergisiz)).Interior.ColorIndex = xlNone

                Sh.Rows(hedefSatir).Insert _
                    Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove

                Sh.Range(Sh.Cells(Target.Row, cTarih), _
                    Sh.Cells(Target.Row, cVergisiz)).Copy

                Sh.Range(Sh.Cells(hedefSatir, cTarih), _
                    Sh.Cells(hedefSatir, cVergisiz)).PasteSpecial _
                    Paste:=xlPasteFormats

                Sh.Cells(Target.Row, cVergisiz).Copy

                Sh.Cells(hedefSatir, cVergisiz).PasteSpecial _
                    Paste:=xlPasteFormulas

                Application.CutCopyMode = False

                Sh.Range(Sh.Cells(hedefSatir, cTarih), _
                    Sh.Cells(hedefSatir, cVergisiz - 1)).ClearContents

                With Sh.Range(Sh.Cells(Target.Row, cTarih), _
                    Sh.Cells(Target.Row, cVergisiz)).Borders(xlEdgeBottom)

                    .LineStyle = xlDash
                    .Weight = xlThin

                End With

                With Sh.Range(Sh.Cells(hedefSatir, cTarih), _
                    Sh.Cells(hedefSatir, cVergisiz)).Borders(xlEdgeBottom)

                    .LineStyle = xlContinuous
                    .Weight = xlThin

                End With

            End If

            Application.EnableEvents = True
            Sh.Cells(hedefSatir, cTarih).Select
            Exit Sub

        End If

    End If

    ' 4. TOPLAM HESAPLAMA
    Set rToplam = Sh.Range( _
        Sh.Cells(hTarih.Row + 1, cTarih), _
        Sh.Cells(Sh.Rows.Count, cTutar - 1)).Find( _
        "TOPLAM", LookIn:=xlValues, LookAt:=xlPart)

    If Not rToplam Is Nothing Then

        ilkSatir = hTarih.Row + 2
        sonSatir = rToplam.Row - 2

        If sonSatir >= ilkSatir Then

            For k = cTutar To cVergisiz

                Sh.Cells(rToplam.Row, k).Formula = _
                    "=SUM(" & Sh.Range( _
                    Sh.Cells(ilkSatir, k), _
                    Sh.Cells(sonSatir, k)).Address(False, False) & ")"

            Next k

        End If

    End If

TemizCikis:

    Application.EnableEvents = True

End Sub

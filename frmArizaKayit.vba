Private Sub btnSil_Click()

Dim sonSatir As Long
Dim cevap As Integer
Dim i As Long
Dim silinecekNo As Long

sonSatir = Sayfa1.Cells(Rows.Count, 1).End(xlUp).Row

If Me.lstKayitlar.ListIndex = -1 Then
    MsgBox "Lütfen kayıt seçiniz", vbExclamation, "Uyarı - Kayıt seçimi"
    Exit Sub
Else
    cevap = MsgBox("Seçili arıza kaydını silmek istediğinize emin misiniz?", vbYesNo + vbQuestion)
        If cevap = vbNo Then
            Exit Sub
        Else
            silinecekNo = CDbl(Me.lstKayitlar.List(Me.lstKayitlar.ListIndex, 0))
            sonSatir = Sayfa1.Cells(Rows.Count, 1).End(xlUp).Row

            For i = 2 To sonSatir
                If Sayfa1.Cells(i, 1).Value = silinecekNo Then
                    Sayfa1.Rows(i).Delete
                Exit For
                End If
            Next i
        End If
End If

ListeYenile
btnTemizle_Click
OzetGuncelle

End Sub
Private Sub btnGuncelle_Click() 'sub ı açacak başka yer mi yoktu en tepeye açtın

Dim sonSatir As Long
Dim i As Long
Dim a As Long

sonSatir = Sayfa1.Cells(Rows.Count, 1).End(xlUp).Row

If Trim(Me.txtKayitNo.Text) = "" Then
    Exit Sub
End If

If Me.cmbHat.ListIndex = -1 Then 'kaydet butonundan kopyaladım
    MsgBox "Lütfen hat seçiniz.", vbExclamation, "Uyarı - Hat"
    Me.cmbHat.SetFocus
    Exit Sub
ElseIf Me.cmbMakine.ListIndex = -1 Then
    MsgBox "Lütfen makine seçiniz.", vbExclamation, "Uyarı - Makine"
    Me.cmbMakine.SetFocus
    Exit Sub
ElseIf Me.cmbArizaTipi.ListIndex = -1 Then
    MsgBox "Lütfen arıza tipi seçiniz.", vbExclamation, "Uyarı - Arıza tipi"
    Me.cmbArizaTipi.SetFocus
    Exit Sub
ElseIf Trim(Me.txtSure.Text) = "" Then
    MsgBox "Lütfen süre bilgisini giriniz.", vbExclamation, "Uyarı - Süre"
    Me.txtSure.SetFocus
    Exit Sub
ElseIf Me.cmbOncelik.ListIndex = -1 Then
    MsgBox "Lütfen öncelik seçiniz.", vbExclamation, "Uyarı - Öncelik"
    Me.cmbOncelik.SetFocus
    Exit Sub
ElseIf Trim(Me.txtOperator.Text) = "" Then
    MsgBox "Lütfen operatör bilgisini giriniz.", vbExclamation, "Uyarı - Operatör"
    Me.txtOperator.SetFocus
    Exit Sub
End If

If IsNumeric(Trim(Me.txtSure)) = False Then
    MsgBox "Lütfen sayı giriniz.", vbExclamation, "Veri tipi hatası - Süre"
    Me.txtSure.SetFocus
    Me.txtSure.SelStart = 0
    Me.txtSure.SelLength = Len(Me.txtSure)
    Exit Sub
End If

If CDbl(Trim(Me.txtSure)) <= 0 Then
    MsgBox "Lütfen geçerli sayı giriniz.", vbExclamation, "Geçersiz veri hatası - Süre"
    Me.txtSure.SetFocus
    Me.txtSure.SelStart = 0
    Me.txtSure.SelLength = Len(Me.txtSure)
    Exit Sub
End If

For i = 2 To sonSatir
    If Sayfa1.Cells(i, 1).Value = CDbl(Me.txtKayitNo.Text) Then
        Sayfa1.Cells(i, 3) = Me.cmbHat.Text
        Sayfa1.Cells(i, 4) = Me.cmbMakine.Text
        Sayfa1.Cells(i, 5) = Me.cmbArizaTipi.Text
        Sayfa1.Cells(i, 6) = CDbl(Trim(Me.txtSure))
        Sayfa1.Cells(i, 7) = Me.cmbOncelik.Text
        Sayfa1.Cells(i, 8) = UCase(Replace(Trim(Me.txtOperator.Text), "i", "İ"))
        Sayfa1.Cells(i, 9) = WorksheetFunction.Proper(Trim(Me.txtAciklama.Text))
        
        If Sayfa1.Cells(i, 7) = "Kritik" Then
            For a = 1 To 9
                Sayfa1.Cells(i, a).Interior.Color = RGB(255, 220, 220)
            Next a
        ElseIf Sayfa1.Cells(i, 7) = "Orta" Then
            For a = 1 To 9
                Sayfa1.Cells(i, a).Interior.Color = RGB(255, 245, 200)
            Next a
        ElseIf Sayfa1.Cells(i, 7) = "Düşük" Then
            For a = 1 To 9
                Sayfa1.Cells(i, a).Interior.ColorIndex = xlNone 'satırda önceden renk varsa temizler
            Next a
        End If
        
        Exit For 'aradığımız kaydı bulup güncellesek bile diğer tüm satılar için döngünün devam etmesini engelliyor
    End If
Next i

ListeYenile
btnTemizle_Click
OzetGuncelle

End Sub
Private Sub btnKapat_Click()

Unload Me

End Sub
Private Sub btnKaydet_Click()

Dim sonSatir As Long
Dim i As Long
Dim yeniNo As Long

sonSatir = Sayfa1.Cells(Rows.Count, 1).End(xlUp).Row

If Me.cmbHat.ListIndex = -1 Then 'kaydetmek için butona tıkladığımız da boş veri olmasına engel oluyor.
    MsgBox "Lütfen hat seçiniz.", vbExclamation, "Uyarı - Hat"
    Me.cmbHat.SetFocus
    Exit Sub
ElseIf Me.cmbMakine.ListIndex = -1 Then
    MsgBox "Lütfen makine seçiniz.", vbExclamation, "Uyarı - Makine"
    Me.cmbMakine.SetFocus
    Exit Sub
ElseIf Me.cmbArizaTipi.ListIndex = -1 Then
    MsgBox "Lütfen arıza tipi seçiniz.", vbExclamation, "Uyarı - Arıza tipi"
    Me.cmbArizaTipi.SetFocus
    Exit Sub
ElseIf Trim(Me.txtSure.Text) = "" Then
    MsgBox "Lütfen süre bilgisini giriniz.", vbExclamation, "Uyarı - Süre"
    Me.txtSure.SetFocus
    Exit Sub
ElseIf Me.cmbOncelik.ListIndex = -1 Then
    MsgBox "Lütfen öncelik seçiniz.", vbExclamation, "Uyarı - Öncelik"
    Me.cmbOncelik.SetFocus
    Exit Sub
ElseIf Trim(Me.txtOperator.Text) = "" Then
    MsgBox "Lütfen operatör bilgisini giriniz.", vbExclamation, "Uyarı - Operatör"
    Me.txtOperator.SetFocus
    Exit Sub
End If

If IsNumeric(Trim(Me.txtSure)) = False Then
    MsgBox "Lütfen sayı giriniz.", vbExclamation, "Veri tipi hatası - Süre"
    Me.txtSure.SetFocus
    Me.txtSure.SelStart = 0
    Me.txtSure.SelLength = Len(Me.txtSure)
    Exit Sub
End If

If CDbl(Trim(Me.txtSure)) <= 0 Then
    MsgBox "Lütfen geçerli sayı giriniz.", vbExclamation, "Geçersiz veri hatası - Süre"
    Me.txtSure.SetFocus
    Me.txtSure.SelStart = 0
    Me.txtSure.SelLength = Len(Me.txtSure)
    Exit Sub
End If

If sonSatir = 1 Then
    yeniNo = 1
Else
    yeniNo = WorksheetFunction.Max(Sayfa1.Range("A2:A" & sonSatir)) + 1
End If

Sayfa1.Cells(sonSatir + 1, 1) = yeniNo
Sayfa1.Cells(sonSatir + 1, 2) = Now
Sayfa1.Cells(sonSatir + 1, 3) = Me.cmbHat.Text
Sayfa1.Cells(sonSatir + 1, 4) = Me.cmbMakine.Text
Sayfa1.Cells(sonSatir + 1, 5) = Me.cmbArizaTipi.Text
Sayfa1.Cells(sonSatir + 1, 6) = CDbl(Trim(Me.txtSure))
Sayfa1.Cells(sonSatir + 1, 7) = Me.cmbOncelik.Text
Sayfa1.Cells(sonSatir + 1, 8) = UCase(Replace(Trim(Me.txtOperator.Text), "i", "İ"))
Sayfa1.Cells(sonSatir + 1, 9) = WorksheetFunction.Proper(Trim(Me.txtAciklama.Text))

If Sayfa1.Cells(sonSatir + 1, 7) = "Kritik" Then
    For i = 1 To 9
        Sayfa1.Cells(sonSatir + 1, i).Interior.Color = RGB(255, 220, 220)
    Next i
ElseIf Sayfa1.Cells(sonSatir + 1, 7) = "Orta" Then
    For i = 1 To 9
        Sayfa1.Cells(sonSatir + 1, i).Interior.Color = RGB(255, 245, 200)
    Next i
End If

btnTemizle_Click
ListeYenile
OzetGuncelle

End Sub
Private Sub btnTemizle_Click()

With Me 'temizliyor
    .txtAciklama.Text = ""
    .txtKayitNo.Text = ""
    .txtOperator.Text = ""
    .txtSure.Text = ""
    .cmbMakine.ListIndex = -1
    .cmbMakine.Clear
    .cmbMakine.Enabled = False
    .btnGuncelle.Enabled = False
    .cmbHat.ListIndex = -1
    .cmbHat.SetFocus
    .cmbArizaTipi.ListIndex = -1
    .cmbOncelik.ListIndex = -1
    .btnKaydet.Enabled = True 'kayıtlar da burayı false yapmıştık. burda tekrar true yapmamız gerekiyormuş.....
End With

End Sub
Private Sub cmbHat_Change()

With Me.cmbMakine
    .Clear
    .ListIndex = -1
End With

With Me.cmbHat 'cmbMakine yapmak yerine bunu yapmışım. makineler hat hat kutusuna ekleniyordu lol.

    If .ListIndex = 0 Then
        Me.cmbMakine.AddItem "KSM-01"
        Me.cmbMakine.AddItem "KSM-02"
        Me.cmbMakine.AddItem "KSM-03"
    ElseIf .ListIndex = 1 Then
        Me.cmbMakine.AddItem "MNT-01"
        Me.cmbMakine.AddItem "MNT-02"
        Me.cmbMakine.AddItem "MNT-03"
    ElseIf .ListIndex = 2 Then
        Me.cmbMakine.AddItem "PKT-01"
        Me.cmbMakine.AddItem "PKT-02"
        Me.cmbMakine.AddItem "PKT-03"
    End If

End With

If Me.cmbHat.ListIndex = -1 Then 'hat seçili değilse makine seçeneği kapalı
    Me.cmbMakine.Enabled = False
Else
    Me.cmbMakine.Enabled = True
End If

End Sub
Private Sub lstKayitlar_Click()

With Me.lstKayitlar
    If .ListIndex = -1 Then
        Exit Sub
    End If

    Me.txtKayitNo.Text = .List(.ListIndex, 0) 'tarih yok
    Me.cmbHat.Text = .List(.ListIndex, 2)
    Me.cmbMakine.Text = .List(.ListIndex, 3)
    Me.cmbArizaTipi.Text = .List(.ListIndex, 4)
    Me.txtSure.Text = .List(.ListIndex, 5)
    Me.cmbOncelik.Text = .List(.ListIndex, 6)
    Me.txtOperator.Text = .List(.ListIndex, 7)
    Me.txtAciklama.Text = .List(.ListIndex, 8) & "" 'açıklama zorunlu değil. o yüzden boş olabilir.
End With

Me.btnGuncelle.Enabled = True
Me.btnKaydet.Enabled = False

End Sub
Private Sub UserForm_Initialize()
        
With Me.cmbHat 'cmbHat dolduruldu
    .Clear
    .AddItem "Hat A - Kesim"
    .AddItem "Hat B - Montaj"
    .AddItem "Hat C - Paketleme"
    .Style = fmStyleDropDownList
    .ListIndex = -1
End With

With Me.cmbArizaTipi 'cmbArızaTipi dolduruldu
    .Clear
    .AddItem "Mekanik"
    .AddItem "Elektrik"
    .AddItem "Yazılım/Sensör"
    .AddItem "Malzeme Besleme"
    .Style = fmStyleDropDownList
    .ListIndex = -1
End With

With Me.cmbOncelik 'cmbÖncelik dolduruldu
    .Clear
    .AddItem "Düşük"
    .AddItem "Orta"
    .AddItem "Kritik"
    .Style = fmStyleDropDownList
    .ListIndex = -1
End With

Me.cmbMakine.Style = fmStyleDropDownList

With Me
.cmbMakine.Enabled = False
.btnGuncelle.Enabled = False
End With

ListeYenile
OzetGuncelle

End Sub
Private Sub ListeYenile() 'bir sorun yaşadığımda ai dayanamadı önerdi. aynı kodu tekrar tekrar yazmanın manası yok.

Dim sonSatir As Long
Dim i As Long

sonSatir = Sayfa1.Cells(Rows.Count, 1).End(xlUp).Row

Me.lstKayitlar.Clear 'son satır kontrolünden önce yapmalıyız

If sonSatir < 2 Then
    Exit Sub
End If

With Me.lstKayitlar
    .ColumnCount = 9
    .ColumnWidths = "35;90;100;50;95;40;50;110;200"
    For i = 2 To sonSatir 'en zorlandığım yerlerden birisi bu oldu çünkü satı ve sütunun nasıl çalıştığını kavramam zaman aldı
        .AddItem Sayfa1.Cells(i, 1).Value
        .List(.ListCount - 1, 1) = Format(Sayfa1.Cells(i, 2), "dd.mm.yyyy hh:mm") 'tarih formatını verebilmek için 2.döngüyü kurmadım
        .List(.ListCount - 1, 2) = Sayfa1.Cells(i, 3)
        .List(.ListCount - 1, 3) = Sayfa1.Cells(i, 4)
        .List(.ListCount - 1, 4) = Sayfa1.Cells(i, 5)
        .List(.ListCount - 1, 5) = Sayfa1.Cells(i, 6)
        .List(.ListCount - 1, 6) = Sayfa1.Cells(i, 7)
        .List(.ListCount - 1, 7) = Sayfa1.Cells(i, 8)
        .List(.ListCount - 1, 8) = Sayfa1.Cells(i, 9)
    Next i
End With

End Sub
Private Sub OzetGuncelle()

Dim sonSatir As Long

sonSatir = Sayfa1.Cells(Rows.Count, 1).End(xlUp).Row

If sonSatir < 2 Then
    Me.lblKritikOrt = "Kritik Ort. Duruş: 0 dk"
    Me.lblKritikSayisi = "Kritik Arıza: 0"
    Me.lblToplamKayit = "Toplam Kayıt: 0"
    Me.lblToplamSure = "Toplam Duruş: 0 dk"
    Exit Sub
End If

Me.lblToplamKayit = "Toplam Kayıt: " & sonSatir - 1
Me.lblToplamSure.Caption = "Toplam Duruş: " & WorksheetFunction.Sum(Sayfa1.Range("F2:F" & sonSatir)) & " dk"
Me.lblKritikSayisi = "Kritik Arıza: " & WorksheetFunction.CountIf(Sayfa1.Range("G2:G" & sonSatir), "Kritik")

If WorksheetFunction.CountIf(Sayfa1.Range("G2:G" & sonSatir), "Kritik") = 0 Then
    Me.lblKritikOrt = "Kritik Ort. Duruş: 0 dk"
Else
    Me.lblKritikOrt = "Kritik Ort. Duruş: " & Round(WorksheetFunction.AverageIf(Sayfa1.Range("G2:G" & sonSatir), "Kritik", Sayfa1.Range("F2:F" & sonSatir)), 1) & " dk"
End If

End Sub

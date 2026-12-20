
Imports System.Drawing
Imports System.Windows.Forms
Imports MySqlConnector
Imports System.Globalization

Public Class Form1

    Private daftarPeminjaman As New List(Of Peminjaman)
    Private nomor As Integer = 1

    Private txtNama As New TextBox()
    Private txtNIM As New TextBox()
    Private txtBuku As New TextBox()
    Private cmbKategori As New ComboBox()
    Private dtpPinjam As New DateTimePicker()
    Private dtpKembali As New DateTimePicker()
    Private dgvData As New DataGridView()

    Private btnTambah As New Button()
    Private btnUbah As New Button()
    Private btnHapus As New Button()
    Private btnReset As New Button()

    Public Sub New()
        InitializeComponent()
        BuatTampilan()
        'UjiKoneksi()
        TampilkanData()
    End Sub

    'Private Sub UjiKoneksi()

    '    Try
    '        Using conn As MySqlConnector.MySqlConnection = BukaKoneksi()

    '            conn.Open()

    '            MessageBox.Show(
    '            "Berhasil terhubung ke database MySQL!",
    '            "Koneksi Berhasil",
    '            MessageBoxButtons.OK,
    '            MessageBoxIcon.Information
    '        )

    '        End Using

    '    Catch ex As Exception

    '        MessageBox.Show(
    '        "Koneksi database gagal: " & ex.Message,
    '        "Koneksi Error",
    '        MessageBoxButtons.OK,
    '        MessageBoxIcon.Error
    '    )

    '    End Try
    'End Sub
    Private Sub BuatTampilan()

        Me.Text = "Sistem Peminjaman Buku Perpustakaan"
        Me.Size = New Size(1100, 720)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = Color.WhiteSmoke
        Me.Font = New Font("Segoe UI", 10)

        Dim judul As New Label()
        judul.Text = "SISTEM PEMINJAMAN BUKU PERPUSTAKAAN"
        judul.Font = New Font("Segoe UI", 18, FontStyle.Bold)
        judul.ForeColor = Color.Navy
        judul.AutoSize = True
        judul.Location = New Point(240, 25)
        Me.Controls.Add(judul)

        Dim subjudul As New Label()
        subjudul.Text = "Form Pengelolaan Data Peminjaman Buku"
        subjudul.Font = New Font("Segoe UI", 10)
        subjudul.AutoSize = True
        subjudul.Location = New Point(405, 65)
        Me.Controls.Add(subjudul)

        Dim panelInput As New GroupBox()
        panelInput.Text = "Data Peminjam"
        panelInput.Location = New Point(30, 110)
        panelInput.Size = New Size(1020, 230)
        panelInput.Font = New Font("Segoe UI", 10, FontStyle.Bold)
        Me.Controls.Add(panelInput)

        TambahLabel(panelInput, "Nama Peminjam", 25, 40)
        AturTextBox(txtNama, panelInput, 180, 35)

        TambahLabel(panelInput, "NIM / ID Anggota", 25, 85)
        AturTextBox(txtNIM, panelInput, 180, 80)

        TambahLabel(panelInput, "Judul Buku", 25, 130)
        AturTextBox(txtBuku, panelInput, 180, 125)

        TambahLabel(panelInput, "Kategori Buku", 530, 40)
        cmbKategori.Location = New Point(680, 35)
        cmbKategori.Size = New Size(280, 30)
        cmbKategori.DropDownStyle = ComboBoxStyle.DropDownList
        cmbKategori.Items.AddRange({
            "Pemrograman",
            "Teknologi",
            "Pendidikan",
            "Novel",
            "Sejarah",
            "Lainnya"
        })
        cmbKategori.SelectedIndex = 0
        panelInput.Controls.Add(cmbKategori)

        TambahLabel(panelInput, "Tanggal Pinjam", 530, 85)
        dtpPinjam.Location = New Point(680, 80)
        dtpPinjam.Size = New Size(280, 30)
        dtpPinjam.Format = DateTimePickerFormat.Short
        panelInput.Controls.Add(dtpPinjam)

        TambahLabel(panelInput, "Tanggal Kembali", 530, 130)
        dtpKembali.Location = New Point(680, 125)
        dtpKembali.Size = New Size(280, 30)
        dtpKembali.Format = DateTimePickerFormat.Short
        panelInput.Controls.Add(dtpKembali)

        btnTambah.Text = "Tambah"
        btnUbah.Text = "Ubah"
        btnHapus.Text = "Hapus"
        btnReset.Text = "Reset"

        AturTombol(btnTambah, 180, 175, Color.SeaGreen, panelInput)
        AturTombol(btnUbah, 290, 175, Color.RoyalBlue, panelInput)
        AturTombol(btnHapus, 400, 175, Color.Firebrick, panelInput)
        AturTombol(btnReset, 510, 175, Color.DimGray, panelInput)

        AddHandler btnTambah.Click, AddressOf TambahData
        AddHandler btnUbah.Click, AddressOf UbahData
        AddHandler btnHapus.Click, AddressOf HapusData
        AddHandler btnReset.Click, AddressOf ResetForm

        Dim labelTabel As New Label()
        labelTabel.Text = "DAFTAR PEMINJAMAN BUKU"
        labelTabel.Font = New Font("Segoe UI", 12, FontStyle.Bold)
        labelTabel.Location = New Point(30, 365)
        labelTabel.AutoSize = True
        Me.Controls.Add(labelTabel)

        dgvData.Location = New Point(30, 400)
        dgvData.Size = New Size(1020, 250)
        dgvData.ReadOnly = True
        dgvData.AllowUserToAddRows = False
        dgvData.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgvData.MultiSelect = False
        dgvData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        dgvData.BackgroundColor = Color.White
        dgvData.RowHeadersVisible = False

        dgvData.Columns.Add("ID", "ID")
        dgvData.Columns.Add("No", "No")
        dgvData.Columns.Add("Nama", "Nama Peminjam")
        dgvData.Columns.Add("NIM", "NIM / ID")
        dgvData.Columns.Add("Buku", "Judul Buku")
        dgvData.Columns.Add("Kategori", "Kategori")
        dgvData.Columns.Add("Pinjam", "Tanggal Pinjam")
        dgvData.Columns.Add("Kembali", "Tanggal Kembali")

        dgvData.Columns("ID").Visible = False

        Me.Controls.Add(dgvData)

        AddHandler dgvData.CellClick, AddressOf PilihData
    End Sub

    Private Sub TambahLabel(
        parent As Control,
        teks As String,
        x As Integer,
        y As Integer
    )

        Dim lbl As New Label()
        lbl.Text = teks
        lbl.Location = New Point(x, y)
        lbl.AutoSize = True
        lbl.Font = New Font("Segoe UI", 9)
        parent.Controls.Add(lbl)

    End Sub

    Private Sub AturTextBox(
        txt As TextBox,
        parent As Control,
        x As Integer,
        y As Integer
    )

        txt.Location = New Point(x, y)
        txt.Size = New Size(280, 30)
        parent.Controls.Add(txt)

    End Sub

    Private Sub AturTombol(
        btn As Button,
        x As Integer,
        y As Integer,
        warna As Color,
        parent As Control
    )

        btn.Location = New Point(x, y)
        btn.Size = New Size(100, 35)
        btn.BackColor = warna
        btn.ForeColor = Color.White
        btn.FlatStyle = FlatStyle.Flat
        btn.Cursor = Cursors.Hand
        parent.Controls.Add(btn)

    End Sub

    Private Function InputValid() As Boolean

        If txtNama.Text.Trim() = "" OrElse
           txtNIM.Text.Trim() = "" OrElse
           txtBuku.Text.Trim() = "" Then

            MessageBox.Show(
                "Semua data peminjam harus diisi!",
                "Peringatan",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )

            Return False

        End If

        If dtpKembali.Value.Date < dtpPinjam.Value.Date Then

            MessageBox.Show(
                "Tanggal kembali tidak boleh sebelum tanggal pinjam!",
                "Peringatan"
            )

            Return False

        End If

        Return True

    End Function

    Private Sub TambahData(
    sender As Object,
    e As EventArgs
)

        If Not InputValid() Then Return

        Try
            Using conn As MySqlConnection = BukaKoneksi()

                conn.Open()

                Dim query As String =
                "INSERT INTO peminjaman " &
                "(nama, nim, judul_buku, kategori, tanggal_pinjam, tanggal_kembali) " &
                "VALUES (@nama, @nim, @buku, @kategori, @pinjam, @kembali)"

                Using cmd As New MySqlCommand(query, conn)

                    cmd.Parameters.AddWithValue("@nama", txtNama.Text.Trim())
                    cmd.Parameters.AddWithValue("@nim", txtNIM.Text.Trim())
                    cmd.Parameters.AddWithValue("@buku", txtBuku.Text.Trim())
                    cmd.Parameters.AddWithValue("@kategori", cmbKategori.Text)
                    cmd.Parameters.AddWithValue("@pinjam", dtpPinjam.Value.Date)
                    cmd.Parameters.AddWithValue("@kembali", dtpKembali.Value.Date)

                    cmd.ExecuteNonQuery()

                End Using

            End Using

            TampilkanData()
            ResetForm(Nothing, EventArgs.Empty)

            MessageBox.Show("Data berhasil disimpan ke MySQL!")

        Catch ex As Exception

            MessageBox.Show("Gagal menyimpan data: " & ex.Message)

        End Try

    End Sub

    Private Sub TampilkanData()

        Try

            dgvData.Rows.Clear()

            Using conn As MySqlConnection = BukaKoneksi()

                conn.Open()

                Dim query As String =
                "SELECT * FROM peminjaman ORDER BY id ASC"

                Using cmd As New MySqlCommand(query, conn)

                    Using reader As MySqlDataReader = cmd.ExecuteReader()

                        Dim urutan As Integer = 1

                        While reader.Read()

                            dgvData.Rows.Add(
                            reader("id"),
                            urutan,
                            reader("nama"),
                            reader("nim"),
                            reader("judul_buku"),
                            reader("kategori"),
                            Convert.ToDateTime(reader("tanggal_pinjam")).ToString("dd/MM/yyyy"),
                            Convert.ToDateTime(reader("tanggal_kembali")).ToString("dd/MM/yyyy")
                        )

                            urutan += 1

                        End While

                    End Using

                End Using

            End Using

        Catch ex As Exception

            MessageBox.Show("Gagal mengambil data: " & ex.Message)

        End Try

    End Sub

    Private Sub PilihData(
    sender As Object,
    e As DataGridViewCellEventArgs
)

        If e.RowIndex < 0 Then Return

        Dim baris As DataGridViewRow = dgvData.Rows(e.RowIndex)

        txtNama.Text = baris.Cells("Nama").Value.ToString()
        txtNIM.Text = baris.Cells("NIM").Value.ToString()
        txtBuku.Text = baris.Cells("Buku").Value.ToString()
        cmbKategori.Text = baris.Cells("Kategori").Value.ToString()

        dtpPinjam.Value = DateTime.ParseExact(
        baris.Cells("Pinjam").Value.ToString(),
        "dd/MM/yyyy",
        CultureInfo.InvariantCulture
    )

        dtpKembali.Value = DateTime.ParseExact(
        baris.Cells("Kembali").Value.ToString(),
        "dd/MM/yyyy",
        CultureInfo.InvariantCulture
    )

    End Sub

    Private Sub UbahData(
    sender As Object,
    e As EventArgs
)

        If dgvData.SelectedRows.Count = 0 Then
            MessageBox.Show("Pilih data yang ingin diubah!")
            Return
        End If

        If Not InputValid() Then Return

        Try

            Dim id As Integer =
            Convert.ToInt32(dgvData.SelectedRows(0).Cells("ID").Value)

            Using conn As MySqlConnection = BukaKoneksi()

                conn.Open()

                Dim query As String =
                "UPDATE peminjaman SET nama=@nama, nim=@nim, " &
                "judul_buku=@buku, kategori=@kategori, " &
                "tanggal_pinjam=@pinjam, tanggal_kembali=@kembali " &
                "WHERE id=@id"

                Using cmd As New MySqlCommand(query, conn)

                    cmd.Parameters.AddWithValue("@nama", txtNama.Text.Trim())
                    cmd.Parameters.AddWithValue("@nim", txtNIM.Text.Trim())
                    cmd.Parameters.AddWithValue("@buku", txtBuku.Text.Trim())
                    cmd.Parameters.AddWithValue("@kategori", cmbKategori.Text)
                    cmd.Parameters.AddWithValue("@pinjam", dtpPinjam.Value.Date)
                    cmd.Parameters.AddWithValue("@kembali", dtpKembali.Value.Date)
                    cmd.Parameters.AddWithValue("@id", id)

                    cmd.ExecuteNonQuery()

                End Using

            End Using

            TampilkanData()
            ResetForm(Nothing, EventArgs.Empty)

            MessageBox.Show("Data berhasil diperbarui!")

        Catch ex As Exception

            MessageBox.Show("Gagal mengubah data: " & ex.Message)

        End Try

    End Sub

    Private Sub HapusData(
    sender As Object,
    e As EventArgs
)

        If dgvData.SelectedRows.Count = 0 Then
            MessageBox.Show("Pilih data yang ingin dihapus!")
            Return
        End If

        Dim konfirmasi = MessageBox.Show(
        "Yakin ingin menghapus data ini?",
        "Konfirmasi",
        MessageBoxButtons.YesNo,
        MessageBoxIcon.Question
    )

        If konfirmasi = DialogResult.No Then Return

        Try

            Dim id As Integer =
            Convert.ToInt32(dgvData.SelectedRows(0).Cells("ID").Value)

            Using conn As MySqlConnection = BukaKoneksi()

                conn.Open()

                Dim query As String =
                "DELETE FROM peminjaman WHERE id=@id"

                Using cmd As New MySqlCommand(query, conn)

                    cmd.Parameters.AddWithValue("@id", id)
                    cmd.ExecuteNonQuery()

                End Using

            End Using

            TampilkanData()
            ResetForm(Nothing, EventArgs.Empty)

            MessageBox.Show("Data berhasil dihapus!")

        Catch ex As Exception

            MessageBox.Show("Gagal menghapus data: " & ex.Message)

        End Try

    End Sub

    Private Sub ResetForm(
        sender As Object,
        e As EventArgs
    )

        txtNama.Clear()
        txtNIM.Clear()
        txtBuku.Clear()
        cmbKategori.SelectedIndex = 0
        dtpPinjam.Value = DateTime.Today
        dtpKembali.Value = DateTime.Today
        dgvData.ClearSelection()

        txtNama.Focus()

    End Sub

End Class

Public Class Peminjaman

    Public Property Nomor As Integer
    Public Property Nama As String
    Public Property NIM As String
    Public Property Buku As String
    Public Property Kategori As String
    Public Property TanggalPinjam As DateTime
    Public Property TanggalKembali As DateTime

End Class

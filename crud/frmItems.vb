
Public Class frmItems

    '========================================
    ' DECLARATION
    '========================================
    Private controller As New ItemController()
    Private selectedItemId As Integer = 0


    '========================================
    ' FORM LOAD
    '========================================
    Private Sub frmItems_Load(sender As Object, e As EventArgs) Handles MyBase.Load

        ' Pengaturan DataGridView
        dgvItems.ReadOnly = True
        dgvItems.AllowUserToAddRows = False
        dgvItems.AllowUserToDeleteRows = False
        dgvItems.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgvItems.MultiSelect = False
        dgvItems.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

        ' Isi ComboBox Kategori
        cmbCategory.Items.Clear()
        cmbCategory.Items.AddRange(New Object() {
            "Peripheral",
            "Monitor",
            "Storage",
            "Audio",
            "Other"
        })

        cmbCategory.DropDownStyle = ComboBoxStyle.DropDownList

        ' Tampilkan data
        LoadItems()

        ResetForm()

    End Sub


    '========================================
    ' LOAD DATA ITEMS
    '========================================
    Private Sub LoadItems()

        dgvItems.DataSource = Nothing
        dgvItems.DataSource = controller.GetItems()

    End Sub


    '========================================
    ' CREATE - SIMPAN ITEM
    '========================================
    Private Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click

        Try

            ' Validasi input
            If txtItemCode.Text.Trim() = "" OrElse
               txtItemName.Text.Trim() = "" OrElse
               cmbCategory.SelectedIndex = -1 Then

                MessageBox.Show("Kode, Nama, dan Kategori Item wajib diisi!",
                                "Validasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                Return

            End If

            Dim price As Decimal
            Dim stock As Integer

            If Not Decimal.TryParse(txtPrice.Text, price) OrElse price < 0 Then

                MessageBox.Show("Harga harus berupa angka yang valid!",
                                "Validasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                txtPrice.Focus()
                Return

            End If

            If Not Integer.TryParse(txtStock.Text, stock) OrElse stock < 0 Then

                MessageBox.Show("Stok harus berupa bilangan bulat non-negatif!",
                                "Validasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                txtStock.Focus()
                Return

            End If

            ' Membuat objek ItemModel
            Dim item As New ItemModel With {
                .ItemCode = txtItemCode.Text.Trim(),
                .ItemName = txtItemName.Text.Trim(),
                .Category = cmbCategory.Text,
                .Price = price,
                .Stock = stock,
                .Description = txtDescription.Text.Trim()
            }

            ' Memanggil Controller
            If controller.AddItem(item) Then

                MessageBox.Show("Data item berhasil disimpan!",
                                "Informasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information)

                LoadItems()
                ResetForm()

            Else

                MessageBox.Show("Data item gagal disimpan!",
                                "Informasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)

            End If

        Catch ex As Exception

            MessageBox.Show("Terjadi kesalahan: " & ex.Message,
                            "Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        End Try

    End Sub


    '========================================
    ' READ - PILIH DATA DARI DATAGRIDVIEW
    '========================================
    Private Sub dgvItems_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvItems.CellClick

        If e.RowIndex < 0 Then Return

        Dim item As ItemModel =
            TryCast(dgvItems.Rows(e.RowIndex).DataBoundItem, ItemModel)

        If item Is Nothing Then Return

        selectedItemId = item.Id

        txtItemCode.Text = item.ItemCode
        txtItemName.Text = item.ItemName
        txtPrice.Text = item.Price.ToString()
        txtStock.Text = item.Stock.ToString()
        txtDescription.Text = item.Description
        cmbCategory.Text = item.Category

    End Sub


    '========================================
    ' UPDATE - UBAH ITEM
    '========================================
    Private Sub btnUpdate_Click(sender As Object, e As EventArgs) Handles btnUpdate.Click

        Try

            If selectedItemId = 0 Then

                MessageBox.Show("Pilih data item yang akan diubah!",
                                "Informasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                Return

            End If

            If txtItemCode.Text.Trim() = "" OrElse
               txtItemName.Text.Trim() = "" OrElse
               cmbCategory.SelectedIndex = -1 Then

                MessageBox.Show("Kode, Nama, dan Kategori Item wajib diisi!",
                                "Validasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                Return

            End If

            Dim price As Decimal
            Dim stock As Integer

            If Not Decimal.TryParse(txtPrice.Text, price) OrElse price < 0 Then

                MessageBox.Show("Harga harus berupa angka yang valid!")
                txtPrice.Focus()
                Return

            End If

            If Not Integer.TryParse(txtStock.Text, stock) OrElse stock < 0 Then

                MessageBox.Show("Stok harus berupa bilangan bulat non-negatif!")
                txtStock.Focus()
                Return

            End If

            ' Membuat objek ItemModel
            Dim item As New ItemModel With {
                .Id = selectedItemId,
                .ItemCode = txtItemCode.Text.Trim(),
                .ItemName = txtItemName.Text.Trim(),
                .Category = cmbCategory.Text,
                .Price = price,
                .Stock = stock,
                .Description = txtDescription.Text.Trim()
            }

            ' Memanggil Controller
            If controller.UpdateItem(item) Then

                MessageBox.Show("Data item berhasil diperbarui!",
                                "Informasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information)

                LoadItems()
                ResetForm()

            Else

                MessageBox.Show("Data item gagal diperbarui!",
                                "Informasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)

            End If

        Catch ex As Exception

            MessageBox.Show("Terjadi kesalahan: " & ex.Message,
                            "Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        End Try

    End Sub


    '========================================
    ' DELETE - HAPUS ITEM
    '========================================
    Private Sub btnDelete_Click(sender As Object, e As EventArgs) Handles btnDelete.Click

        Try

            If selectedItemId = 0 Then

                MessageBox.Show("Pilih data item yang akan dihapus!",
                                "Informasi",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning)
                Return

            End If

            Dim confirm As DialogResult =
                MessageBox.Show("Apakah Anda yakin ingin menghapus data ini?",
                                "Konfirmasi",
                                MessageBoxButtons.YesNo,
                                MessageBoxIcon.Question)

            If confirm = DialogResult.Yes Then

                If controller.DeleteItem(selectedItemId) Then

                    MessageBox.Show("Data item berhasil dihapus!",
                                    "Informasi",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Information)

                    LoadItems()
                    ResetForm()

                Else

                    MessageBox.Show("Data item gagal dihapus!",
                                    "Informasi",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Warning)

                End If

            End If

        Catch ex As Exception

            MessageBox.Show("Terjadi kesalahan: " & ex.Message,
                            "Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)

        End Try

    End Sub


    '========================================
    ' RESET FORM
    '========================================
    Private Sub btnReset_Click(sender As Object, e As EventArgs) Handles btnReset.Click

        ResetForm()

    End Sub


    '========================================
    ' CLEAR INPUT
    '========================================
    Private Sub ResetForm()

        selectedItemId = 0

        txtItemCode.Clear()
        txtItemName.Clear()
        txtDescription.Clear()
        txtPrice.Clear()
        txtStock.Clear()

        cmbCategory.SelectedIndex = -1

        dgvItems.ClearSelection()

        txtItemCode.Focus()

    End Sub

End Class

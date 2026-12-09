
Public Class ItemController

    '========================================
    ' REPOSITORY
    '========================================
    Private ReadOnly repository As New ItemRepository()


    '========================================
    ' CREATE - Tambah Item
    '========================================
    Public Function AddItem(item As ItemModel) As Boolean

        Return repository.Insert(item)

    End Function


    '========================================
    ' READ - Semua Item
    '========================================
    Public Function GetItems() As List(Of ItemModel)

        Return repository.GetAll()

    End Function


    '========================================
    ' READ - Item berdasarkan ID
    '========================================
    Public Function GetItemById(id As Integer) As ItemModel

        Return repository.GetById(id)

    End Function


    '========================================
    ' UPDATE - Ubah Item
    '========================================
    Public Function UpdateItem(item As ItemModel) As Boolean

        Return repository.Update(item)

    End Function


    '========================================
    ' DELETE - Hapus Item
    '========================================
    Public Function DeleteItem(id As Integer) As Boolean

        Return repository.Delete(id)

    End Function

End Class


Imports MySql.Data.MySqlClient

Public Class ItemRepository

    '========================================
    ' CREATE - Tambah Item
    '========================================
    Public Function Insert(item As ItemModel) As Boolean

        Using conn As MySqlConnection = GetConnection()

            Dim sql As String =
                "INSERT INTO items(item_code, item_name, category, price, stock, description) " & _
                "VALUES(@item_code, @item_name, @category, @price, @stock, @description)"

            Using cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@item_code", item.ItemCode)
                cmd.Parameters.AddWithValue("@item_name", item.ItemName)
                cmd.Parameters.AddWithValue("@category", If(item.Category Is Nothing, CType(DBNull.Value, Object), item.Category))
                cmd.Parameters.AddWithValue("@price", item.Price)
                cmd.Parameters.AddWithValue("@stock", item.Stock)
                cmd.Parameters.AddWithValue("@description", If(item.Description Is Nothing, CType(DBNull.Value, Object), item.Description))

                conn.Open()

                Return cmd.ExecuteNonQuery() > 0

            End Using

        End Using

    End Function


    '========================================
    ' READ - Semua Item
    '========================================
    Public Function GetAll() As List(Of ItemModel)

        Dim list As New List(Of ItemModel)

        Using conn As MySqlConnection = GetConnection()

            Dim sql As String =
                "SELECT id, item_code, item_name, category, price, stock, description, created_at " & _
                "FROM items ORDER BY id"

            Using cmd As New MySqlCommand(sql, conn)

                conn.Open()

                Using reader As MySqlDataReader = cmd.ExecuteReader()

                    While reader.Read()

                        Dim item As New ItemModel With {
                            .Id = Convert.ToInt32(reader("id")),
                            .ItemCode = reader("item_code").ToString(),
                            .ItemName = reader("item_name").ToString(),
                            .Category = If(IsDBNull(reader("category")), "", reader("category").ToString()),
                            .Price = Convert.ToDecimal(reader("price")),
                            .Stock = Convert.ToInt32(reader("stock")),
                            .Description = If(IsDBNull(reader("description")), "", reader("description").ToString()),
                            .CreatedAt = Convert.ToDateTime(reader("created_at"))
                        }

                        list.Add(item)

                    End While

                End Using

            End Using

        End Using

        Return list

    End Function


    '========================================
    ' READ - Item berdasarkan ID
    '========================================
    Public Function GetById(id As Integer) As ItemModel

        Using conn As MySqlConnection = GetConnection()

            Dim sql As String =
                "SELECT id, item_code, item_name, category, price, stock, description, created_at " & _
                "FROM items WHERE id = @id"

            Using cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@id", id)

                conn.Open()

                Using reader As MySqlDataReader = cmd.ExecuteReader()

                    If reader.Read() Then

                        Return New ItemModel With {
                            .Id = Convert.ToInt32(reader("id")),
                            .ItemCode = reader("item_code").ToString(),
                            .ItemName = reader("item_name").ToString(),
                            .Category = If(IsDBNull(reader("category")), "", reader("category").ToString()),
                            .Price = Convert.ToDecimal(reader("price")),
                            .Stock = Convert.ToInt32(reader("stock")),
                            .Description = If(IsDBNull(reader("description")), "", reader("description").ToString()),
                            .CreatedAt = Convert.ToDateTime(reader("created_at"))
                        }

                    End If

                End Using

            End Using

        End Using

        Return Nothing

    End Function


    '========================================
    ' UPDATE - Ubah Item
    '========================================
    Public Function Update(item As ItemModel) As Boolean

        Using conn As MySqlConnection = GetConnection()

            Dim sql As String =
                "UPDATE items SET " & _
                "item_code = @item_code, " & _
                "item_name = @item_name, " & _
                "category = @category, " & _
                "price = @price, " & _
                "stock = @stock, " & _
                "description = @description " & _
                "WHERE id = @id"

            Using cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@id", item.Id)
                cmd.Parameters.AddWithValue("@item_code", item.ItemCode)
                cmd.Parameters.AddWithValue("@item_name", item.ItemName)
                cmd.Parameters.AddWithValue("@category", If(item.Category Is Nothing, CType(DBNull.Value, Object), item.Category))
                cmd.Parameters.AddWithValue("@price", item.Price)
                cmd.Parameters.AddWithValue("@stock", item.Stock)
                cmd.Parameters.AddWithValue("@description", If(item.Description Is Nothing, CType(DBNull.Value, Object), item.Description))

                conn.Open()

                Return cmd.ExecuteNonQuery() > 0

            End Using

        End Using

    End Function


    '========================================
    ' DELETE - Hapus Item
    '========================================
    Public Function Delete(id As Integer) As Boolean

        Using conn As MySqlConnection = GetConnection()

            Dim sql As String =
                "DELETE FROM items WHERE id = @id"

            Using cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.AddWithValue("@id", id)

                conn.Open()

                Return cmd.ExecuteNonQuery() > 0

            End Using

        End Using

    End Function

End Class

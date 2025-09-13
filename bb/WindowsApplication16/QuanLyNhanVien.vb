Imports System.Data.SqlClient

Public Class FormQuanLyNhanVien

    ' 🔹 Chuỗi kết nối
    Dim connectionString As String = "Data Source=TRONGTUNG;Initial Catalog=QuanLyNhanVien;Integrated Security=True"



    Public Function GetDataTable(sql As String, Optional params As List(Of SqlParameter) = Nothing) As DataTable
        Dim dt As New DataTable()
        Try
            Using conn As New SqlConnection(connectionString)
                conn.Open()
                Using cmd As New SqlCommand(sql, conn)
                    If params IsNot Nothing Then cmd.Parameters.AddRange(params.ToArray())
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Lỗi: " & ex.Message)
        End Try
        Return dt
    End Function

    Public Sub ExecuteNonQuery(sql As String, Optional params As List(Of SqlParameter) = Nothing)
        Try
            Using conn As New SqlConnection(connectionString)
                conn.Open()
                Using cmd As New SqlCommand(sql, conn)
                    If params IsNot Nothing Then cmd.Parameters.AddRange(params.ToArray())
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Lỗi: " & ex.Message)
        End Try
    End Sub


    Private Sub FormQuanLyNhanVien_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadNhanVien()
        LoadPhongBan()
        LoadChucVu()
        LoadChamCong()
        LoadLuong()
    End Sub


    Private Sub LoadNhanVien()
        Dim sql As String = "SELECT * FROM NhanVien"
        dgvNhanVien.DataSource = GetDataTable(sql)
    End Sub

    Private gioiTinh As String = ""

    Private Sub btnNam_Click(sender As Object, e As EventArgs) Handles btnNam.Click
        gioiTinh = "Nam"
    End Sub

    Private Sub btnNu_Click(sender As Object, e As EventArgs) Handles btnNu.Click
        gioiTinh = "Nữ"
    End Sub

    Private Sub btnThemNV_Click(sender As Object, e As EventArgs) Handles btnThemNV.Click
        If gioiTinh = "" Then
            MessageBox.Show("Vui lòng chọn giới tính (Nam hoặc Nữ)")
            Return
        End If

        Dim sql As String = "INSERT INTO NhanVien(HoTen, NgaySinh, GioiTinh, Luong, MaPB) " &
                            "VALUES(@HoTen, @NgaySinh, @GioiTinh, @Luong, @MaPB)"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@HoTen", txtHoTen.Text),
            New SqlParameter("@NgaySinh", dtpNgaySinh.Value.Date),
            New SqlParameter("@GioiTinh", gioiTinh),
            New SqlParameter("@Luong", Convert.ToDecimal(txtLuong.Text)),
            New SqlParameter("@MaPB", Convert.ToInt32(cboPhongBan.SelectedValue))
        }

        ExecuteNonQuery(sql, parameters)
        LoadNhanVien()
    End Sub

    Private Sub btnSuaNV_Click(sender As Object, e As EventArgs) Handles btnSuaNV.Click
        If gioiTinh = "" Then
            MessageBox.Show("Vui lòng chọn giới tính (Nam hoặc Nữ)")
            Return
        End If

        Dim sql As String = "UPDATE NhanVien SET HoTen=@HoTen, NgaySinh=@NgaySinh, GioiTinh=@GioiTinh, Luong=@Luong, MaPB=@MaPB WHERE MaNV=@MaNV"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@HoTen", txtHoTen.Text),
            New SqlParameter("@NgaySinh", dtpNgaySinh.Value.Date),
            New SqlParameter("@GioiTinh", gioiTinh),
            New SqlParameter("@Luong", Convert.ToDecimal(txtLuong.Text)),
            New SqlParameter("@MaPB", Convert.ToInt32(cboPhongBan.SelectedValue)),
            New SqlParameter("@MaNV", Convert.ToInt32(txtMaNv.Text))
        }

        ExecuteNonQuery(sql, parameters)
        LoadNhanVien()
    End Sub

    Private Sub btnXoaNV_Click(sender As Object, e As EventArgs) Handles btnXoaNV.Click
        ' Kiểm tra textbox có dữ liệu hợp lệ không
        If String.IsNullOrWhiteSpace(txtMaNv.Text) Then
            MessageBox.Show("Vui lòng chọn hoặc nhập mã nhân viên cần xóa!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim maNV As Integer
        If Not Integer.TryParse(txtMaNv.Text, maNV) Then
            MessageBox.Show("Mã nhân viên phải là số nguyên hợp lệ!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        ' Hỏi người dùng có chắc muốn xóa không
        Dim result As DialogResult = MessageBox.Show(
        "Bạn có chắc chắn muốn xóa nhân viên có mã: " & maNV & " không?",
        "Xác nhận xóa",
        MessageBoxButtons.YesNo,
        MessageBoxIcon.Question
    )

        If result = DialogResult.No Then
            Return
        End If

        Try
            ' Xóa các dữ liệu liên quan trước (nếu có FK)
            ExecuteNonQuery("DELETE FROM ChamCong WHERE MaNV=@MaNV", New List(Of SqlParameter) From {
            New SqlParameter("@MaNV", maNV)
        })
            ExecuteNonQuery("DELETE FROM Luong WHERE MaNV=@MaNV", New List(Of SqlParameter) From {
            New SqlParameter("@MaNV", maNV)
        })

            ' Cuối cùng xóa nhân viên
            ExecuteNonQuery("DELETE FROM NhanVien WHERE MaNV=@MaNV", New List(Of SqlParameter) From {
            New SqlParameter("@MaNV", maNV)
        })

            ' Refresh lại danh sách
            LoadNhanVien()
            MessageBox.Show("Đã xóa nhân viên thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)

        Catch ex As Exception
            MessageBox.Show("Lỗi khi xóa nhân viên: " & ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub



    Private Sub LoadPhongBan()
        Dim sql As String = "SELECT * FROM PhongBan"
        Dim dt As DataTable = GetDataTable(sql)
        dgvPhongBan.DataSource = dt
        cboPhongBan.DataSource = dt.Copy()
        cboPhongBan.DisplayMember = "TenPB"
        cboPhongBan.ValueMember = "MaPB"
    End Sub

    Private Sub btnThemPB_Click(sender As Object, e As EventArgs) Handles btnThemPB.Click
        Dim sql As String = "INSERT INTO PhongBan(TenPB) VALUES(@TenPB)"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@TenPB", txtTenPB.Text)
        }
        ExecuteNonQuery(sql, parameters)
        LoadPhongBan()
    End Sub

    Private Sub btnSuaPB_Click(sender As Object, e As EventArgs) Handles btnSuaPB.Click
        Dim sql As String = "UPDATE PhongBan SET TenPB=@TenPB WHERE MaPB=@MaPB"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@TenPB", txtTenPB.Text),
            New SqlParameter("@MaPB", Convert.ToInt32(txtMaPB.Text))
        }
        ExecuteNonQuery(sql, parameters)
        LoadPhongBan()
    End Sub

    Private Sub btnXoaPB_Click(sender As Object, e As EventArgs) Handles btnXoaPB.Click
        If String.IsNullOrWhiteSpace(txtMaPB.Text) OrElse Not IsNumeric(txtMaPB.Text) Then
            MessageBox.Show("Vui lòng nhập mã phòng ban hợp lệ!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim sql As String = "DELETE FROM PhongBan WHERE MaPB=@MaPB"
        Dim parameters As New List(Of SqlParameter) From {
        New SqlParameter("@MaPB", Convert.ToInt32(txtMaPB.Text.Trim()))
    }
        ExecuteNonQuery(sql, parameters)
        LoadPhongBan()
    End Sub



    Private Sub LoadChucVu()
        Dim sql As String = "SELECT * FROM ChucVu"
        dgvChucVu.DataSource = GetDataTable(sql)
    End Sub

    Private Sub btnThemCV_Click(sender As Object, e As EventArgs) Handles btnThemCV.Click
        Dim sql As String = "INSERT INTO ChucVu(TenCV) VALUES(@TenCV)"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@TenCV", txtTenCV.Text)
        }
        ExecuteNonQuery(sql, parameters)
        LoadChucVu()
    End Sub

    Private Sub btnSuaCV_Click(sender As Object, e As EventArgs) Handles btnSuaCV.Click
        Dim sql As String = "UPDATE ChucVu SET TenCV=@TenCV WHERE MaCV=@MaCV"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@TenCV", txtTenCV.Text),
            New SqlParameter("@MaCV", Convert.ToInt32(txtMaCV.Text))
        }
        ExecuteNonQuery(sql, parameters)
        LoadChucVu()
    End Sub

    Private Sub btnXoaCV_Click(sender As Object, e As EventArgs) Handles btnXoaCV.Click
        ' Kiểm tra dữ liệu đầu vào
        If String.IsNullOrWhiteSpace(txtMaCV.Text) Then
            MessageBox.Show("Vui lòng nhập Mã Chức Vụ!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Dim sql As String = "DELETE FROM ChucVu WHERE MaCV=@MaCV"
            Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@MaCV", txtMaCV.Text.Trim())
        }
            ExecuteNonQuery(sql, parameters)
            LoadChucVu()
            MessageBox.Show("Xóa chức vụ thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            MessageBox.Show("Lỗi khi xóa chức vụ: " & ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub LoadChamCong()
        Dim sql As String = "SELECT * FROM ChamCong"
        dgvChamCong.DataSource = GetDataTable(sql)
    End Sub

    Private Sub btnThemCC_Click(sender As Object, e As EventArgs) Handles btnThemCC.Click
        Dim sql As String = "INSERT INTO ChamCong(MaNV, Ngay, SoGioLam) VALUES(@MaNV, @Ngay, @SoGioLam)"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@MaNV", Convert.ToInt32(txtMaNVCC.Text)),
            New SqlParameter("@Ngay", dtpNgayCC.Value.Date),
            New SqlParameter("@SoGioLam", Convert.ToDecimal(txtSoGioLam.Text))
        }
        ExecuteNonQuery(sql, parameters)
        LoadChamCong()
    End Sub

    Private Sub btnSuaCC_Click(sender As Object, e As EventArgs) Handles btnSuaCC.Click
        Dim sql As String = "UPDATE ChamCong SET MaNV=@MaNV, Ngay=@Ngay, SoGioLam=@SoGioLam WHERE MaCC=@MaCC"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@MaNV", Convert.ToInt32(txtMaNVCC.Text)),
            New SqlParameter("@Ngay", dtpNgayCC.Value.Date),
            New SqlParameter("@SoGioLam", Convert.ToDecimal(txtSoGioLam.Text)),
            New SqlParameter("@MaCC", Convert.ToInt32(txtMaCC.Text))
        }
        ExecuteNonQuery(sql, parameters)
        LoadChamCong()
    End Sub

    Private Sub btnXoaCC_Click(sender As Object, e As EventArgs) Handles btnXoaCC.Click
        ' Kiểm tra đầu vào
        If String.IsNullOrWhiteSpace(txtMaCC.Text) Then
            MessageBox.Show("Vui lòng nhập Mã Chấm Công!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Dim sql As String = "DELETE FROM ChamCong WHERE MaCC=@MaCC"
            Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@MaCC", txtMaCC.Text.Trim())
        }
            ExecuteNonQuery(sql, parameters)
            LoadChamCong()
            MessageBox.Show("Xóa chấm công thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            MessageBox.Show("Lỗi khi xóa chấm công: " & ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub



    Private Sub LoadLuong()
        Dim sql As String = "SELECT * FROM Luong"
        dgvLuong.DataSource = GetDataTable(sql)
    End Sub

    Private Sub btnThemLuong_Click(sender As Object, e As EventArgs) Handles btnThemLuong.Click
        Dim sql As String = "INSERT INTO Luong(MaNV, HeSoLuong, ThucLinh) VALUES(@MaNV, @HeSoLuong, @ThucLinh)"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@MaNV", Convert.ToInt32(txtMaNVLuong.Text)),
            New SqlParameter("@HeSoLuong", Convert.ToDecimal(txtHeSoLuong.Text)),
            New SqlParameter("@ThucLinh", Convert.ToDecimal(txtThucLinh.Text))
        }
        ExecuteNonQuery(sql, parameters)
        LoadLuong()
    End Sub

    Private Sub btnSuaLuong_Click(sender As Object, e As EventArgs) Handles btnSuaLuong.Click
        Dim sql As String = "UPDATE Luong SET MaNV=@MaNV, HeSoLuong=@HeSoLuong, ThucLinh=@ThucLinh WHERE MaLuong=@MaLuong"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@MaNV", Convert.ToInt32(txtMaNVLuong.Text)),
            New SqlParameter("@HeSoLuong", Convert.ToDecimal(txtHeSoLuong.Text)),
            New SqlParameter("@ThucLinh", Convert.ToDecimal(txtThucLinh.Text)),
            New SqlParameter("@MaLuong", Convert.ToInt32(txtMaLuong.Text))
        }
        ExecuteNonQuery(sql, parameters)
        LoadLuong()
    End Sub

    Private Sub btnXoaLuong_Click(sender As Object, e As EventArgs) Handles btnXoaLuong.Click
        ' Kiểm tra dữ liệu đầu vào
        If String.IsNullOrWhiteSpace(txtMaLuong.Text) Then
            MessageBox.Show("Vui lòng nhập Mã Lương!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Try
            Dim sql As String = "DELETE FROM Luong WHERE MaLuong=@MaLuong"
            Dim parameters As New List(Of SqlParameter) From {
                New SqlParameter("@MaLuong", txtMaLuong.Text.Trim())
            }
            ExecuteNonQuery(sql, parameters)
            LoadLuong()
            MessageBox.Show("Xóa lương thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As Exception
            MessageBox.Show("Lỗi khi xóa lương: " & ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

End Class

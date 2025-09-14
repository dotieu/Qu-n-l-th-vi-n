using System;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class FormNhanVien : Form
    {
        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";

        public FormNhanVien()
        {
            InitializeComponent();
        }

        private void FormNhanVien_Load(object sender, EventArgs e)
        {
            HienThi();
        }

        void HienThi()
        {
            dataGridViewNV.Rows.Clear();

            using (SqlConnection conn = new SqlConnection(Nguon))
            {
                string query = @"SELECT MaNV, HoTenNV, NgaySinhNV, GioiTinhNV, SoDienThoaiNV, EmailNV, ChucVu, TrangThai, NgayVaoLam FROM NhanVien";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    conn.Open();
                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            dataGridViewNV.Rows.Add(
                                reader["MaNV"], reader["HoTenNV"], reader["NgaySinhNV"], reader["GioiTinhNV"],
                                reader["SoDienThoaiNV"], reader["EmailNV"], reader["ChucVu"],
                                reader["TrangThai"], reader["NgayVaoLam"]
                            );
                        }
                    }
                }
            }
        }

        private void Them_Click_1(object sender, EventArgs e)
        {
            using (SqlConnection conn = new SqlConnection(Nguon))
            {
                string query = @"INSERT INTO NhanVien (HoTenNV, NgaySinhNV, GioiTinhNV, SoDienThoaiNV, EmailNV, ChucVu, TrangThai, NgayVaoLam)
                                 VALUES (@HoTenNV, @NgaySinhNV, @GioiTinhNV, @SoDienThoaiNV, @EmailNV, @ChucVu, @TrangThai, @NgayVaoLam)";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@HoTenNV", txtHoTen.Text);
                    cmd.Parameters.AddWithValue("@NgaySinhNV", txtNgaySinh.Text);
                    cmd.Parameters.AddWithValue("@GioiTinhNV", txtGioiTinh.Text);
                    cmd.Parameters.AddWithValue("@SoDienThoaiNV", txtSoDienThoai.Text);
                    cmd.Parameters.AddWithValue("@EmailNV", txtEmail.Text);
                    cmd.Parameters.AddWithValue("@ChucVu", txtChucVu.Text);
                    cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                    cmd.Parameters.AddWithValue("@NgayVaoLam", txtNgayVaoLam.Text);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            HienThi();
        }

        private void Sua_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewNV.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(Nguon))
            {
                string query = @"UPDATE NhanVien SET HoTenNV = @HoTenNV, NgaySinhNV = @NgaySinhNV, GioiTinhNV = @GioiTinhNV,
                                 SoDienThoaiNV = @SoDienThoaiNV, EmailNV = @EmailNV, ChucVu = @ChucVu, TrangThai = @TrangThai, NgayVaoLam = @NgayVaoLam
                                 WHERE MaNV = @MaNV";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@MaNV", dataGridViewNV.CurrentRow.Cells[0].Value.ToString());
                    cmd.Parameters.AddWithValue("@HoTenNV", txtHoTen.Text);
                    cmd.Parameters.AddWithValue("@NgaySinhNV", txtNgaySinh.Text);
                    cmd.Parameters.AddWithValue("@GioiTinhNV", txtGioiTinh.Text);
                    cmd.Parameters.AddWithValue("@SoDienThoaiNV", txtSoDienThoai.Text);
                    cmd.Parameters.AddWithValue("@EmailNV", txtEmail.Text);
                    cmd.Parameters.AddWithValue("@ChucVu", txtChucVu.Text);
                    cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                    cmd.Parameters.AddWithValue("@NgayVaoLam", txtNgayVaoLam.Text);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            HienThi();
        }

        private void Xoa_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewNV.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(Nguon))
            {
                string query = "DELETE FROM NhanVien WHERE MaNV = @MaNV";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@MaNV", dataGridViewNV.CurrentRow.Cells[0].Value.ToString());
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            HienThi();
        }

        private void dataGridViewNV_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewNV.Rows[e.RowIndex].Cells[0].Value != null)
            {
                DataGridViewRow row = dataGridViewNV.Rows[e.RowIndex];
                txtHoTen.Text = row.Cells[1].Value.ToString();
                txtNgaySinh.Text = row.Cells[2].Value.ToString();
                txtGioiTinh.Text = row.Cells[3].Value.ToString();
                txtSoDienThoai.Text = row.Cells[4].Value.ToString();
                txtEmail.Text = row.Cells[5].Value.ToString();
                txtChucVu.Text = row.Cells[6].Value.ToString();
                txtTrangThai.Text = row.Cells[7].Value.ToString();
                txtNgayVaoLam.Text = row.Cells[8].Value.ToString();
            }
        }

        private void Thoat_Click_1(object sender, EventArgs e)
        {
            if (MessageBox.Show("Bạn có chắc muốn thoát?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                Close();  
            }
        }

        private void xuatexcel_Click(object sender, EventArgs e)
        {
            try
            {
                Excel.Application excelApp = new Excel.Application();
                excelApp.Visible = true;
                Excel.Workbook workbook = excelApp.Workbooks.Add(Type.Missing);
                Excel._Worksheet worksheet = workbook.ActiveSheet;
                worksheet.Name = "NhanVien";

                // ==== Tiêu đề ====
                Excel.Range titleRange = worksheet.Range["A1", "I1"]; 
                titleRange.Merge();
                titleRange.Value = "DANH SÁCH NHÂN VIÊN";
                titleRange.Font.Size = 16;
                titleRange.Font.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất header ====
                for (int i = 0; i < dataGridViewNV.Columns.Count; i++)
                {
                    worksheet.Cells[2, i + 1] = dataGridViewNV.Columns[i].HeaderText;
                }

                // Định dạng header
                Excel.Range headerRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[2, dataGridViewNV.Columns.Count]
                ];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất dữ liệu ====
                for (int i = 0; i < dataGridViewNV.Rows.Count; i++)
                {
                    for (int j = 0; j < dataGridViewNV.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 3, j + 1] = dataGridViewNV.Rows[i].Cells[j].Value?.ToString();
                    }
                }

                // ==== Kẻ ô toàn bảng ====
                Excel.Range usedRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[dataGridViewNV.Rows.Count + 2, dataGridViewNV.Columns.Count]
                ];
                usedRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                usedRange.Borders.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Black);

                // ==== Căn đều cột ====
                usedRange.Columns.AutoFit();

                MessageBox.Show("Xuất Excel thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi xuất Excel: " + ex.Message);
            }
        }
    }
}

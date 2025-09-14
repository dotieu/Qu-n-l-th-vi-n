using System;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class FormDocGia : Form
    {
        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";

        public FormDocGia()
        {
            InitializeComponent();
        }

        private void FormDocGia_Load(object sender, EventArgs e)
        {
            HienThi();
        }

        void HienThi()
        {
            dataGridViewDG.Rows.Clear();
            using (SqlConnection conn = new SqlConnection(Nguon))
            {
                string query = @"SELECT MaDG, TenDG, SoDienThoai, DiaChi, GioiTinh, NgaySinh, NgayDangKi, TrangThai FROM DocGia";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    conn.Open();
                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            dataGridViewDG.Rows.Add(
                                reader["MaDG"], reader["TenDG"], reader["SoDienThoai"], reader["DiaChi"],
                                reader["GioiTinh"], reader["NgaySinh"], reader["NgayDangKi"], reader["TrangThai"]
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
                string query = @"INSERT INTO DocGia (TenDG, SoDienThoai, DiaChi, GioiTinh, NgaySinh, NgayDangKi, TrangThai)
                                 VALUES (@TenDG, @SoDienThoai, @DiaChi, @GioiTinh, @NgaySinh, @NgayDangKi, @TrangThai)";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@TenDG", txtTen.Text);
                    cmd.Parameters.AddWithValue("@SoDienThoai", txtSDT.Text);
                    cmd.Parameters.AddWithValue("@DiaChi", txtDiaChi.Text);
                    cmd.Parameters.AddWithValue("@GioiTinh", txtGioiTinh.Text);
                    cmd.Parameters.AddWithValue("@NgaySinh", txtNgaySinh.Text);
                    cmd.Parameters.AddWithValue("@NgayDangKi", txtNgayDangKi.Text);
                    cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            HienThi();
        }
        private void Sua_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewDG.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(Nguon))
            {
                string query = @"UPDATE DocGia SET TenDG = @TenDG, SoDienThoai = @SoDienThoai, DiaChi = @DiaChi,
                                 GioiTinh = @GioiTinh, NgaySinh = @NgaySinh, NgayDangKi = @NgayDangKi, TrangThai = @TrangThai
                                 WHERE MaDG = @MaDG";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@MaDG", dataGridViewDG.CurrentRow.Cells[0].Value.ToString());
                    cmd.Parameters.AddWithValue("@TenDG", txtTen.Text);
                    cmd.Parameters.AddWithValue("@SoDienThoai", txtSDT.Text);
                    cmd.Parameters.AddWithValue("@DiaChi", txtDiaChi.Text);
                    cmd.Parameters.AddWithValue("@GioiTinh", txtGioiTinh.Text);
                    cmd.Parameters.AddWithValue("@NgaySinh", txtNgaySinh.Text);
                    cmd.Parameters.AddWithValue("@NgayDangKi", txtNgayDangKi.Text);
                    cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            HienThi();
        }

        private void Xoa_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewDG.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(Nguon))
            {
                string query = "DELETE FROM DocGia WHERE MaDG = @MaDG";
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@MaDG", dataGridViewDG.CurrentRow.Cells[0].Value.ToString());
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            HienThi();
        }

        private void Thoat_Click_1(object sender, EventArgs e)
        {
            if (MessageBox.Show("Bạn có chắc muốn thoát?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                Close();
            }
        }

        private void dataGridViewDG_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && e.RowIndex < dataGridViewDG.Rows.Count)
            {
                DataGridViewRow row = dataGridViewDG.Rows[e.RowIndex];
                txtTen.Text = row.Cells[1].Value.ToString();
                txtSDT.Text = row.Cells[2].Value.ToString();
                txtDiaChi.Text = row.Cells[3].Value.ToString();
                txtGioiTinh.Text = row.Cells[4].Value.ToString();
                txtNgaySinh.Text = row.Cells[5].Value.ToString();
                txtNgayDangKi.Text = row.Cells[6].Value.ToString();
                txtTrangThai.Text = row.Cells[7].Value.ToString();
            }
        }

        private void xuatexel_Click(object sender, EventArgs e)
        {
            try
            {
                Excel.Application excelApp = new Excel.Application();
                excelApp.Visible = true;
                Excel.Workbook workbook = excelApp.Workbooks.Add(Type.Missing);
                Excel._Worksheet worksheet = workbook.ActiveSheet;
                worksheet.Name = "NhaXuatBan";

                // ==== Tiêu đề ====
                Excel.Range titleRange = worksheet.Range["A1", "H1"]; 
                titleRange.Merge();
                titleRange.Value = "DANH SÁCH ĐỘC GIẢ";
                titleRange.Font.Size = 16;
                titleRange.Font.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất header ====
                for (int i = 0; i < dataGridViewDG.Columns.Count; i++)
                {
                    worksheet.Cells[2, i + 1] = dataGridViewDG.Columns[i].HeaderText;
                }

                // Định dạng header
                Excel.Range headerRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[2, dataGridViewDG.Columns.Count]
                ];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất dữ liệu ====
                for (int i = 0; i < dataGridViewDG.Rows.Count; i++)
                {
                    for (int j = 0; j < dataGridViewDG.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 3, j + 1] = dataGridViewDG.Rows[i].Cells[j].Value?.ToString();
                    }
                }

                // ==== Kẻ ô toàn bảng ====
                Excel.Range usedRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[dataGridViewDG.Rows.Count + 2, dataGridViewDG.Columns.Count]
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

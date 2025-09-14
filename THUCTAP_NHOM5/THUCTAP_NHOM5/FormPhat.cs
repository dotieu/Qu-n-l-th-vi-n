using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class FormPhat : Form
    {
        public FormPhat()
        {
            InitializeComponent();
        }

        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        int ID1_MaDG;
        int ID_MaSach;

        private void FormPhat_Load(object sender, EventArgs e)
        {
            cbMaLS.DropDownStyle = ComboBoxStyle.DropDownList;
            cbMaDG.DropDownStyle = ComboBoxStyle.DropDownList;

            // Load Sách
            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand("SELECT TenSach FROM QuyenSach", conn))
            {
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                        cbMaLS.Items.Add(reader[0].ToString());
                }
            }

            // Load Độc giả
            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand("SELECT TenDG FROM DocGia", conn))
            {
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                        cbMaDG.Items.Add(reader[0].ToString());
                }
            }

            HienThi();
        }

        void HienThi()
        {
            dataGridViewP.Rows.Clear();
            dataGridViewP.Columns.Clear();
            dataGridViewP.Columns.Add("MaPhat", "Mã Phiếu Phạt");
            dataGridViewP.Columns.Add("TenDG", "Tên Độc Giả");
            dataGridViewP.Columns.Add("TenSach", "Tên Sách");
            dataGridViewP.Columns.Add("LiDoPhat", "Lý Do Phạt");
            dataGridViewP.Columns.Add("SoTienPhat", "Số Tiền Phạt");
            dataGridViewP.Columns.Add("NgayPhat", "Ngày Phạt");
            dataGridViewP.Columns.Add("TrangThai", "Trạng Thái");

            string query = @"
                SELECT Phat.MaPhat, DocGia.TenDG, QuyenSach.TenSach, 
                       Phat.LiDoPhat, Phat.SoTienPhat, Phat.NgayPhat, Phat.TrangThai
                FROM Phat
                INNER JOIN DocGia ON Phat.MaDG = DocGia.MaDG
                INNER JOIN QuyenSach ON Phat.MaSach = QuyenSach.MaSach";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                try
                {
                    conn.Open();
                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            dataGridViewP.Rows.Add(reader[0], reader[1], reader[2], reader[3],
                                                   reader[4], reader[5], reader[6]);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi hiển thị phiếu phạt: " + ex.Message);
                }
            }
        }

        private void Them_Click_1(object sender, EventArgs e)
        {
            string query = @"INSERT INTO Phat (MaDG, MaSach, LiDoPhat, SoTienPhat, NgayPhat, TrangThai)
                             VALUES (@MaDG, @MaSach, @LiDoPhat, @SoTienPhat, @NgayPhat, @TrangThai)";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.Parameters.Add("@MaDG", SqlDbType.Int).Value = ID1_MaDG;
                cmd.Parameters.Add("@MaSach", SqlDbType.Int).Value = ID_MaSach;
                cmd.Parameters.Add("@LiDoPhat", SqlDbType.NVarChar).Value = txtLiDoPhat.Text;
                cmd.Parameters.Add("@SoTienPhat", SqlDbType.NVarChar).Value = txtSoTienPhat.Text;
                cmd.Parameters.Add("@NgayPhat", SqlDbType.NVarChar).Value = txtNgayPhat.Text;
                cmd.Parameters.Add("@TrangThai", SqlDbType.NVarChar).Value = txtTrangThai.Text;

                conn.Open();
                cmd.ExecuteNonQuery();
            }

            HienThi();
        }

        private void Sua_Click(object sender, EventArgs e)
        {
            if (dataGridViewP.CurrentRow == null) return;

            string maPhat = dataGridViewP.CurrentRow.Cells[0].Value.ToString();
            string query = @"UPDATE Phat SET 
                                MaDG=@MaDG, MaSach=@MaSach, LiDoPhat=@LiDoPhat, 
                                SoTienPhat=@SoTienPhat, NgayPhat=@NgayPhat, TrangThai=@TrangThai 
                             WHERE MaPhat=@MaPhat";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.Parameters.AddWithValue("@MaDG", ID1_MaDG);
                cmd.Parameters.AddWithValue("@MaSach", ID_MaSach);
                cmd.Parameters.AddWithValue("@LiDoPhat", txtLiDoPhat.Text);
                cmd.Parameters.AddWithValue("@SoTienPhat", txtSoTienPhat.Text);
                cmd.Parameters.AddWithValue("@NgayPhat", txtNgayPhat.Text);
                cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                cmd.Parameters.AddWithValue("@MaPhat", maPhat);

                try
                {
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi cập nhật phiếu phạt: " + ex.Message);
                }
            }

            HienThi();
        }

        private void Xoa_Click(object sender, EventArgs e)
        {
            if (dataGridViewP.CurrentRow == null || dataGridViewP.CurrentRow.Cells[0].Value == null)
            {
                MessageBox.Show("Vui lòng chọn một phiếu phạt để xóa.");
                return;
            }

            string maPhat = dataGridViewP.CurrentRow.Cells[0].Value.ToString();
            string query = "DELETE FROM Phat WHERE MaPhat=@MaPhat";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.Parameters.AddWithValue("@MaPhat", maPhat);
                try
                {
                    conn.Open();
                    cmd.ExecuteNonQuery();
                    MessageBox.Show("Xóa phiếu phạt thành công!");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi xóa phiếu phạt: " + ex.Message);
                }
            }

            HienThi();
        }

        private void cbMaDG_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            string query = "SELECT MaDG FROM DocGia WHERE TenDG=@Ten";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaDG.Text;
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        label8.Text = "ID Mã ĐG: " + reader[0].ToString();
                        ID1_MaDG = (int)reader[0];
                    }
                }
            }
        }

        private void cbMaLS_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            string query = "SELECT MaSach FROM QuyenSach WHERE TenSach=@Ten";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaLS.Text;
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        label9.Text = "ID Mã Sách: " + reader[0].ToString();
                        ID_MaSach = (int)reader[0];
                    }
                }
            }
        }

        private void dataGridViewP_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewP.Rows[e.RowIndex].Cells[0].Value != null)
            {
                txtLiDoPhat.Text = dataGridViewP.Rows[e.RowIndex].Cells[3].Value.ToString();
                txtSoTienPhat.Text = dataGridViewP.Rows[e.RowIndex].Cells[4].Value.ToString();
                txtNgayPhat.Text = dataGridViewP.Rows[e.RowIndex].Cells[5].Value.ToString();
                txtTrangThai.Text = dataGridViewP.Rows[e.RowIndex].Cells[6].Value.ToString();
                cbMaDG.Text = dataGridViewP.Rows[e.RowIndex].Cells[1].Value.ToString();
                cbMaLS.Text = dataGridViewP.Rows[e.RowIndex].Cells[2].Value.ToString();
            }
        }

        private void Thoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có chắc muốn thoát?",
                                                  "Xác nhận",
                                                  MessageBoxButtons.YesNo,
                                                  MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
                this.Close();
        }

        private void xuatexcel_Click(object sender, EventArgs e)
        {
            try
            {
                Excel.Application excelApp = new Excel.Application();
                excelApp.Visible = true;
                Excel.Workbook workbook = excelApp.Workbooks.Add(Type.Missing);
                Excel._Worksheet worksheet = workbook.ActiveSheet;
                worksheet.Name = "Phat";

                // ==== Tiêu đề ====
                Excel.Range titleRange = worksheet.Range["A1", "G1"]; 
                titleRange.Merge();
                titleRange.Value = "DANH SÁCH PHẠT";
                titleRange.Font.Size = 16;
                titleRange.Font.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất header ====
                for (int i = 0; i < dataGridViewP.Columns.Count; i++)
                {
                    worksheet.Cells[2, i + 1] = dataGridViewP.Columns[i].HeaderText;
                }

                // Định dạng header
                Excel.Range headerRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[2, dataGridViewP.Columns.Count]
                ];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất dữ liệu ====
                for (int i = 0; i < dataGridViewP.Rows.Count; i++)
                {
                    for (int j = 0; j < dataGridViewP.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 3, j + 1] = dataGridViewP.Rows[i].Cells[j].Value?.ToString();
                    }
                }

                // ==== Kẻ ô toàn bảng ====
                Excel.Range usedRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[dataGridViewP.Rows.Count + 2, dataGridViewP.Columns.Count]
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
            finally
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }

        }
    }
}

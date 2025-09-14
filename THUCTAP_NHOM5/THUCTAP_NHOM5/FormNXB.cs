using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class FormNXB : Form
    {
        string connectionString = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";

        public FormNXB()
        {
            InitializeComponent();
        }

        private void FormNXB_Load(object sender, EventArgs e)
        {
            HienThi();
        }

        void HienThi()
        {
            dataGridViewNXB.Rows.Clear();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = "SELECT MaNXB, TenNXB, DiaChiNXB, WebSiteNXB, SoDienThoai, Email, ThongTinKhac FROM NhaXuatBan";
                SqlCommand cmd = new SqlCommand(query, conn);
                conn.Open();
                SqlDataReader reader = cmd.ExecuteReader();
                while (reader.Read())
                {
                    dataGridViewNXB.Rows.Add(reader["MaNXB"], reader["TenNXB"], reader["DiaChiNXB"], reader["WebSiteNXB"], reader["SoDienThoai"], reader["Email"], reader["ThongTinKhac"]);
                }
            }
        }

        private void Them_Click_1(object sender, EventArgs e)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = @"INSERT INTO NhaXuatBan (TenNXB, DiaChiNXB, WebSiteNXB, SoDienThoai, Email, ThongTinKhac)
                                 VALUES (@TenNXB, @DiaChiNXB, @WebSiteNXB, @SoDienThoai, @Email, @ThongTinKhac)";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@TenNXB", txtTenNXB.Text);
                cmd.Parameters.AddWithValue("@DiaChiNXB", txtDiaChi.Text);
                cmd.Parameters.AddWithValue("@WebSiteNXB", txtWebSite.Text);
                cmd.Parameters.AddWithValue("@SoDienThoai", txtSDT.Text);
                cmd.Parameters.AddWithValue("@Email", txtEmail.Text);
                cmd.Parameters.AddWithValue("@ThongTinKhac", txtThongTinKhac.Text);
                conn.Open();
                cmd.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Sua_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewNXB.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = @"UPDATE NhaXuatBan SET TenNXB = @TenNXB, DiaChiNXB = @DiaChiNXB, WebSiteNXB = @WebSiteNXB,
                                 SoDienThoai = @SoDienThoai, Email = @Email, ThongTinKhac = @ThongTinKhac
                                 WHERE MaNXB = @MaNXB";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@MaNXB", dataGridViewNXB.CurrentRow.Cells[0].Value.ToString());
                cmd.Parameters.AddWithValue("@TenNXB", txtTenNXB.Text);
                cmd.Parameters.AddWithValue("@DiaChiNXB", txtDiaChi.Text);
                cmd.Parameters.AddWithValue("@WebSiteNXB", txtWebSite.Text);
                cmd.Parameters.AddWithValue("@SoDienThoai", txtSDT.Text);
                cmd.Parameters.AddWithValue("@Email", txtEmail.Text);
                cmd.Parameters.AddWithValue("@ThongTinKhac", txtThongTinKhac.Text);
                conn.Open();
                cmd.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Xoa_Click_1(object sender, EventArgs e)
        {

            if (dataGridViewNXB.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = "DELETE FROM NhaXuatBan WHERE MaNXB = @MaNXB";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@MaNXB", dataGridViewNXB.CurrentRow.Cells[0].Value.ToString());
                conn.Open();
                cmd.ExecuteNonQuery();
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
        private void dataGridViewNXB_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewNXB.Rows[e.RowIndex].Cells[0].Value != null)
            {
                txtTenNXB.Text = dataGridViewNXB.Rows[e.RowIndex].Cells[1].Value.ToString();
                txtDiaChi.Text = dataGridViewNXB.Rows[e.RowIndex].Cells[2].Value.ToString();
                txtWebSite.Text = dataGridViewNXB.Rows[e.RowIndex].Cells[3].Value.ToString();
                txtSDT.Text = dataGridViewNXB.Rows[e.RowIndex].Cells[4].Value.ToString();
                txtEmail.Text = dataGridViewNXB.Rows[e.RowIndex].Cells[5].Value.ToString();
                txtThongTinKhac.Text = dataGridViewNXB.Rows[e.RowIndex].Cells[6].Value.ToString();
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
                worksheet.Name = "NhaXuatBan";

                // ==== Tiêu đề ====
                Excel.Range titleRange = worksheet.Range["A1", "G1"]; // Có 7 cột (MaNXB -> ThongTinKhac)
                titleRange.Merge();
                titleRange.Value = "DANH SÁCH NHÀ XUẤT BẢN";
                titleRange.Font.Size = 16;
                titleRange.Font.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất header ====
                for (int i = 0; i < dataGridViewNXB.Columns.Count; i++)
                {
                    worksheet.Cells[2, i + 1] = dataGridViewNXB.Columns[i].HeaderText;
                }

                // Định dạng header
                Excel.Range headerRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[2, dataGridViewNXB.Columns.Count]
                ];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất dữ liệu ====
                for (int i = 0; i < dataGridViewNXB.Rows.Count; i++)
                {
                    for (int j = 0; j < dataGridViewNXB.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 3, j + 1] = dataGridViewNXB.Rows[i].Cells[j].Value?.ToString();
                    }
                }

                // ==== Kẻ ô toàn bảng ====
                Excel.Range usedRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[dataGridViewNXB.Rows.Count + 2, dataGridViewNXB.Columns.Count]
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
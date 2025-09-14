using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop

namespace THUCTAP_NHOM5
{
    public partial class FormLoaiSach : Form
    {
        string connectionString = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";

        public FormLoaiSach()
        {
            InitializeComponent();
        }

        private void FormLoaiSach_Load(object sender, EventArgs e)
        {
            HienThi();
        }

        void HienThi()
        {
            dataGridViewLS.Rows.Clear();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = "SELECT MaLoaiSach, TenLoaiSach, ViTriKe, NgayTao, TrangThai FROM LoaiSach";
                SqlCommand cmd = new SqlCommand(query, conn);
                conn.Open();
                SqlDataReader reader = cmd.ExecuteReader();
                while (reader.Read())
                {
                    dataGridViewLS.Rows.Add(reader["MaLoaiSach"], reader["TenLoaiSach"], reader["ViTriKe"], reader["NgayTao"], reader["TrangThai"]);
                }
            }
        }

        private void Them_Click_1(object sender, EventArgs e)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = @"INSERT INTO LoaiSach (TenLoaiSach, ViTriKe, NgayTao, TrangThai)
                                 VALUES (@TenLoaiSach, @ViTriKe, @NgayTao, @TrangThai)";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@TenLoaiSach", txtTenLoaiSach.Text);
                cmd.Parameters.AddWithValue("@ViTriKe", txtViTriKe.Text);
                cmd.Parameters.AddWithValue("@NgayTao", txtNgayTao.Text);
                cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                conn.Open();
                cmd.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Sua_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewLS.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = @"UPDATE LoaiSach SET TenLoaiSach = @TenLoaiSach, ViTriKe = @ViTriKe, NgayTao = @NgayTao, TrangThai = @TrangThai
                                 WHERE MaLoaiSach = @MaLoaiSach";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@MaLoaiSach", dataGridViewLS.CurrentRow.Cells[0].Value.ToString());
                cmd.Parameters.AddWithValue("@TenLoaiSach", txtTenLoaiSach.Text);
                cmd.Parameters.AddWithValue("@ViTriKe", txtViTriKe.Text);
                cmd.Parameters.AddWithValue("@NgayTao", txtNgayTao.Text);
                cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                conn.Open();
                cmd.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Xoa_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewLS.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = "DELETE FROM LoaiSach WHERE MaLoaiSach = @MaLoaiSach";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@MaLoaiSach", dataGridViewLS.CurrentRow.Cells[0].Value.ToString());//Dùng để thêm tham số vào câu lệnh SQL có parameter (biến).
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

        private void dataGridViewLS_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (dataGridViewLS.CurrentRow != null)// currentrow hang dang duoc vhon
            {
                txtTenLoaiSach.Text = dataGridViewLS.CurrentRow.Cells[1].Value.ToString();
                txtViTriKe.Text = dataGridViewLS.CurrentRow.Cells[2].Value.ToString();
                txtNgayTao.Text = dataGridViewLS.CurrentRow.Cells[3].Value.ToString();
                txtTrangThai.Text = dataGridViewLS.CurrentRow.Cells[4].Value.ToString();
            }
        }

        private void tableLayoutPanel1_Paint(object sender, PaintEventArgs e)
        {

        }

        // === Nút Xuất Excel ===
        private void xuatexcel_Click(object sender, EventArgs e)
        {
            try
            {
                Excel.Application excelApp = new Excel.Application();//Tạo một ứng dụng Excel mới (Excel chạy nền).
                excelApp.Visible = true;//Visible = true → mở Excel ra để người dùng nhìn thấy.
                Excel.Workbook workbook = excelApp.Workbooks.Add(Type.Missing);// tạo một file type.mising là ko chuyen tham so gi them
                Excel._Worksheet worksheet = workbook.ActiveSheet;// tạo 1 sheet
                worksheet.Name = "LoaiSach";

                // ==== Tiêu đề ====
                Excel.Range titleRange = worksheet.Range["A1", "E1"]; // Tùy số cột (ở đây là 5 cột), một vùng ô nhớ
                titleRange.Merge(); // Gộp ô
                titleRange.Value = "DANH SÁCH LOẠI SÁCH";
                titleRange.Font.Size = 16;// cỡ chữ
                titleRange.Font.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất header  hàng tiêu đề ====
                for (int i = 0; i < dataGridViewLS.Columns.Count; i++)
                {
                    worksheet.Cells[2, i + 1] = dataGridViewLS.Columns[i].HeaderText;
                }

                // Định dạng header
                Excel.Range headerRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[2, dataGridViewLS.Columns.Count]
                ];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất dữ liệu ====
                for (int i = 0; i < dataGridViewLS.Rows.Count; i++)//dataGridViewLS.Rows.Count: tổng số hàng trong DataGridView
                {
                    for (int j = 0; j < dataGridViewLS.Columns.Count; j++)//dataGridViewLS.Columns.Count: số lượng cột trong DataGridView.
                    {
                        worksheet.Cells[i + 3, j + 1] = dataGridViewLS.Rows[i].Cells[j].Value?.ToString();
                        //i + 3: dữ liệu được ghi bắt đầu từ hàng thứ 3 trong Excel (để trống 2 hàng đầu, thường dành cho tiêu đề).
                        //dataGridViewLS.Rows[i].Cells[j].Value: lấy giá trị của ô (cell) trong DataGridView.
                    }
                }

                // ==== Kẻ ô toàn bảng ====
                Excel.Range usedRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[dataGridViewLS.Rows.Count + 2, dataGridViewLS.Columns.Count]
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

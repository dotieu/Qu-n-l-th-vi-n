using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class FormQuyenSach : Form
    {
        public FormQuyenSach()
        {
            InitializeComponent();
        }

        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        int IDMaNXB;
        int IDMaLS;

        private void Them_Click(object sender, EventArgs e)
        {
            string lenh = @"INSERT INTO QuyenSach
                     (TenSach, TacGia, MaNXB, MaLoaiSach, NamXB, LanXB, SoLuong, NoiDungTomTat)
                     VALUES (@TenSach,@TacGia,@MaNXB,@MaLoaiSach,@NamXB,@LanXB,@SoLuong,@NoiDungTomTat)";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(lenh, conn))
            {
                cmd.Parameters.Add("@TenSach", SqlDbType.NVarChar).Value = txtTenSach.Text;
                cmd.Parameters.Add("@TacGia", SqlDbType.NVarChar).Value = txtTenTacGia.Text;
                cmd.Parameters.Add("@MaNXB", SqlDbType.Int).Value = IDMaNXB;
                cmd.Parameters.Add("@MaLoaiSach", SqlDbType.Int).Value = IDMaLS;
                cmd.Parameters.Add("@NamXB", SqlDbType.Int).Value = int.Parse(txtNamXB.Text);
                cmd.Parameters.Add("@LanXB", SqlDbType.Int).Value = int.Parse(txtLanXB.Text);
                cmd.Parameters.Add("@SoLuong", SqlDbType.Int).Value = int.Parse(txtSoLuong.Text);
                cmd.Parameters.Add("@NoiDungTomTat", SqlDbType.NVarChar).Value = txtNoiDungTomTat.Text;

                try
                {
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi thêm sách: " + ex.Message);
                }
            }

            HienThi();
        }

        void HienThi()
        {
            dataGridViewQS.Rows.Clear();
            dataGridViewQS.Columns.Clear();

            dataGridViewQS.Columns.Add("MaSach", "Mã Sách");
            dataGridViewQS.Columns.Add("TenSach", "Tên Sách");
            dataGridViewQS.Columns.Add("TacGia", "Tác Giả");
            dataGridViewQS.Columns.Add("MaNXB", "Mã NXB");
            dataGridViewQS.Columns.Add("MaLoaiSach", "Mã Loại Sách");
            dataGridViewQS.Columns.Add("NamXB", "Năm XB");
            dataGridViewQS.Columns.Add("LanXB", "Lần XB");
            dataGridViewQS.Columns.Add("SoLuong", "Số Lượng");
            dataGridViewQS.Columns.Add("NoiDungTomTat", "Nội Dung Tóm Tắt");
            dataGridViewQS.Columns.Add("TenLoaiSach", "Tên Loại Sách");
            dataGridViewQS.Columns.Add("TenNXB", "Tên NXB");

            string lenh = @"SELECT QuyenSach.MaSach, QuyenSach.TenSach, QuyenSach.TacGia, QuyenSach.MaNXB, 
                                   QuyenSach.MaLoaiSach, QuyenSach.NamXB, QuyenSach.LanXB, QuyenSach.SoLuong, 
                                   QuyenSach.NoiDungTomTat, LoaiSach.TenLoaiSach, NhaXuatBan.TenNXB
                            FROM QuyenSach
                            INNER JOIN LoaiSach ON QuyenSach.MaLoaiSach = LoaiSach.MaLoaiSach
                            INNER JOIN NhaXuatBan ON QuyenSach.MaNXB = NhaXuatBan.MaNXB";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(lenh, conn))
            {
                try
                {
                    conn.Open();
                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            dataGridViewQS.Rows.Add(
                                reader[0], reader[1], reader[2], reader[3], reader[4],
                                reader[5], reader[6], reader[7], reader[8], reader[9], reader[10]
                            );
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi hiển thị: " + ex.Message);
                }
            }
        }

        private void FormQuyenSach_Load(object sender, EventArgs e)
        {
            // Load loại sách
            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand("SELECT TenLoaiSach FROM LoaiSach", conn))
            {
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                        cbMaLoaiSach.Items.Add(reader[0].ToString());
                }
            }

            // Load nhà xuất bản
            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand("SELECT TenNXB FROM NhaXuatBan", conn))
            {
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                        cbMaNXB.Items.Add(reader[0].ToString());
                }
            }

            HienThi();
        }

        private void cbMaNXB_SelectedIndexChanged(object sender, EventArgs e)
        {
            string lenh = @"SELECT MaNXB FROM NhaXuatBan WHERE TenNXB = @Ten";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(lenh, conn))
            {
                cmd.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaNXB.Text;
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        label10.Text = "ID NXB: " + reader[0].ToString();
                        IDMaNXB = (int)reader[0];
                    }
                }
            }
        }

        private void cbMaLoaiSach_SelectedIndexChanged(object sender, EventArgs e)
        {
            string lenh = @"SELECT MaLoaiSach FROM LoaiSach WHERE TenLoaiSach = @Ten";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(lenh, conn))
            {
                cmd.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaLoaiSach.Text;
                conn.Open();
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        label11.Text = "ID Loại Sách: " + reader[0].ToString();
                        IDMaLS = (int)reader[0];
                    }
                }
            }
        }

        private void Sua_Click(object sender, EventArgs e)
        {
            if (dataGridViewQS.CurrentRow == null) return;

            string lenh = @"UPDATE QuyenSach
                     SET TenSach = @TenSach, TacGia = @TacGia, MaNXB = @MaNXB, 
                         MaLoaiSach = @MaLoaiSach, NamXB = @NamXB, LanXB = @LanXB, 
                         SoLuong = @SoLuong, NoiDungTomTat = @NoiDungTomTat
                     WHERE MaSach = @Original_MaSach";

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(lenh, conn))
            {
                cmd.Parameters.AddWithValue("@TenSach", txtTenSach.Text);
                cmd.Parameters.AddWithValue("@TacGia", txtTenTacGia.Text);
                cmd.Parameters.AddWithValue("@MaNXB", IDMaNXB);
                cmd.Parameters.AddWithValue("@MaLoaiSach", IDMaLS);
                cmd.Parameters.AddWithValue("@NamXB", int.Parse(txtNamXB.Text));
                cmd.Parameters.AddWithValue("@LanXB", int.Parse(txtLanXB.Text));
                cmd.Parameters.AddWithValue("@SoLuong", int.Parse(txtSoLuong.Text));
                cmd.Parameters.AddWithValue("@NoiDungTomTat", txtNoiDungTomTat.Text);

                string maSach = dataGridViewQS.CurrentRow.Cells[0].Value.ToString();
                cmd.Parameters.AddWithValue("@Original_MaSach", maSach);

                try
                {
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi sửa sách: " + ex.Message);
                }
            }

            HienThi();
        }

        private void dataGridViewQS_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewQS.Rows[e.RowIndex].Cells[0].Value != null)
            {
                txtTenSach.Text = dataGridViewQS.Rows[e.RowIndex].Cells[1].Value.ToString();
                txtTenTacGia.Text = dataGridViewQS.Rows[e.RowIndex].Cells[2].Value.ToString();
                cbMaNXB.Text = dataGridViewQS.Rows[e.RowIndex].Cells[10].Value.ToString();
                cbMaLoaiSach.Text = dataGridViewQS.Rows[e.RowIndex].Cells[9].Value.ToString();
                txtNamXB.Text = dataGridViewQS.Rows[e.RowIndex].Cells[5].Value.ToString();
                txtLanXB.Text = dataGridViewQS.Rows[e.RowIndex].Cells[6].Value.ToString();
                txtSoLuong.Text = dataGridViewQS.Rows[e.RowIndex].Cells[7].Value.ToString();
                txtNoiDungTomTat.Text = dataGridViewQS.Rows[e.RowIndex].Cells[8].Value.ToString();
            }
        }

        private void Xoa_Click(object sender, EventArgs e)
        {
            if (dataGridViewQS.CurrentRow == null) return;

            string lenh = @"DELETE FROM QuyenSach WHERE MaSach = @Original_MaSach";
            string maSach = dataGridViewQS.CurrentRow.Cells[0].Value.ToString();

            using (SqlConnection conn = new SqlConnection(Nguon))
            using (SqlCommand cmd = new SqlCommand(lenh, conn))
            {
                cmd.Parameters.AddWithValue("@Original_MaSach", maSach);

                try
                {
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi xóa sách: " + ex.Message);
                }
            }

            HienThi();
        }

        private void Thoat_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("Bạn có chắc muốn thoát?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                this.Close();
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
                worksheet.Name = "QuyenSach";

                // ==== Tiêu đề ====
                Excel.Range titleRange = worksheet.Range["A1", "K1"]; 
                titleRange.Merge();
                titleRange.Value = "DANH SÁCH QUYỂN SÁCH";
                titleRange.Font.Size = 16;
                titleRange.Font.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất header ====
                for (int i = 0; i < dataGridViewQS.Columns.Count; i++)
                {
                    worksheet.Cells[2, i + 1] = dataGridViewQS.Columns[i].HeaderText;
                }

                // Định dạng header
                Excel.Range headerRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[2, dataGridViewQS.Columns.Count]
                ];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất dữ liệu ====
                for (int i = 0; i < dataGridViewQS.Rows.Count; i++)
                {
                    for (int j = 0; j < dataGridViewQS.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 3, j + 1] = dataGridViewQS.Rows[i].Cells[j].Value?.ToString();
                    }
                }

                // ==== Kẻ ô toàn bảng ====
                Excel.Range usedRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[dataGridViewQS.Rows.Count + 2, dataGridViewQS.Columns.Count]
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

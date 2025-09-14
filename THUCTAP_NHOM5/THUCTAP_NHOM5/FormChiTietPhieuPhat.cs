using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class FormChiTietPhieuPhat : Form
    {
        public FormChiTietPhieuPhat()
        {
            InitializeComponent();
        }
        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        string Lenh = "";
        SqlConnection KetNoi;
        SqlCommand ThucHien;
        SqlDataReader Doc;
        int ID_SPM;
        int ID_MaSach;
        int hanTraValue; 
        private void FormChiTietPhieuPhat_Load(object sender, EventArgs e)
        {
            cbCTPM.DropDownStyle = ComboBoxStyle.DropDownList;
            cbMaSach.DropDownStyle = ComboBoxStyle.DropDownList;
            cbHanTra.DropDownStyle = ComboBoxStyle.DropDownList;
            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();
            Lenh = @"SELECT SoPhieuMuon FROM MuonSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbCTPM.Items.Add(Doc[0].ToString());
            }
            Doc.Close();
            Lenh = @"SELECT TenSach FROM QuyenSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaSach.Items.Add(Doc[0].ToString());
            }
            Doc.Close();
            HienThi(); // Gọi hàm hiển thị dữ liệu
        }
        void HienThi()
        {
            dataGridViewPM.Rows.Clear();
            dataGridViewPM.Columns.Clear();
            dataGridViewPM.Columns.Add("MaChiTietPhieuMuon", "Mã CT Phiếu Mượn");
            dataGridViewPM.Columns.Add("SoPhieuMuon", "Số Phiếu Mượn");
            dataGridViewPM.Columns.Add("TenSach", "Tên Sách");
            dataGridViewPM.Columns.Add("HanTra", "Hạn Trả");
            
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"
                SELECT ChiTietPhieuMuon.MaChiTietPhieuMuon, ChiTietPhieuMuon.SoPhieuMuon, ChiTietPhieuMuon.MaSach, ChiTietPhieuMuon.HanTra,
                       MuonSach.SoPhieuMuon AS Expr1, MuonSach.HanTra AS Expr2, QuyenSach.TenSach
                FROM ChiTietPhieuMuon
                INNER JOIN MuonSach ON ChiTietPhieuMuon.SoPhieuMuon = MuonSach.SoPhieuMuon
                INNER JOIN QuyenSach ON ChiTietPhieuMuon.MaSach = QuyenSach.MaSach";

            ThucHien = new SqlCommand(Lenh, KetNoi);

            try
            {
                KetNoi.Open();
                Doc = ThucHien.ExecuteReader();
                while (Doc.Read())
                {
                    dataGridViewPM.Rows.Add(Doc[0], Doc[1], Doc["TenSach"],Doc["HanTra"]);
                }
                Doc.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi hiển thị phiếu mượn: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
            }
        }
        private void cbCTPM_SelectedIndexChanged(object sender, EventArgs e)
        {
    string Lenh = @"SELECT HanTra FROM MuonSach WHERE SoPhieuMuon = @SoPhieuMuon";
    KetNoi = new SqlConnection(Nguon);
    SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
    ThucHien.Parameters.Add("@SoPhieuMuon", SqlDbType.NVarChar).Value = cbCTPM.Text;
    try
    {
        KetNoi.Open();
        SqlDataReader Doc = ThucHien.ExecuteReader();
        if (Doc.Read())
        {
            cbHanTra.Items.Clear(); // Xóa các hạn trả cũ
            cbHanTra.Items.Add(Doc[0].ToString());
            cbHanTra.SelectedIndex = 0;

            ID_SPM = Convert.ToInt32(cbCTPM.Text); // Gán giá trị cho ID_SPM
        }
        else
        {
            MessageBox.Show("Không tìm thấy hạn trả cho số phiếu mượn đã chọn.");
        }
        Doc.Close();
    }
    catch (Exception ex)
    {
        MessageBox.Show("Lỗi khi truy vấn hạn trả: " + ex.Message);
    }
    finally
    {
        KetNoi.Close();
    }
        }
        private void cbMaSach_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaSach
                FROM QuyenSach
                WHERE TenSach = @Ten";
            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaSach.Text;
            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label6.Text = "ID Mã Sách: " + Doc[0].ToString();
                ID_MaSach = Convert.ToInt32(Doc[0]);
            }
            Doc.Close();
            KetNoi.Close();
        }
        private void button1_Click(object sender, EventArgs e)
        {
            if (cbCTPM.SelectedIndex == -1 || cbMaSach.SelectedIndex == -1 || cbHanTra.SelectedIndex == -1)
            {
                MessageBox.Show("Vui lòng chọn đầy đủ thông tin trước khi thêm.");
                return;
            }
            try
            {
                ID_SPM = Convert.ToInt32(cbCTPM.Text);
            }
            catch
            {
                MessageBox.Show("Số phiếu mượn không hợp lệ.");
                return;
            }
            if (string.IsNullOrWhiteSpace(cbHanTra.Text))
            {
                MessageBox.Show("Hạn trả không hợp lệ hoặc chưa được chọn.");
                return;
            }
            try
            {
                KetNoi = new SqlConnection(Nguon);
                KetNoi.Open();
                string checkQuery = "SELECT COUNT(*) FROM MuonSach WHERE SoPhieuMuon = @ID";
                SqlCommand checkCmd = new SqlCommand(checkQuery, KetNoi);
                checkCmd.Parameters.Add("@ID", SqlDbType.Int).Value = ID_SPM;
                int exists = (int)checkCmd.ExecuteScalar();
                if (exists == 0)
                {
                    MessageBox.Show("Số phiếu mượn không tồn tại. Không thể thêm chi tiết.");
                    return;
                }
                Lenh = @"INSERT INTO ChiTietPhieuMuon (SoPhieuMuon, MaSach, HanTra)
                 VALUES (@SoPhieuMuon, @MaSach, @HanTra)";
                SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.Add("@SoPhieuMuon", SqlDbType.Int).Value = ID_SPM;
                ThucHien.Parameters.Add("@MaSach", SqlDbType.Int).Value = ID_MaSach;
                ThucHien.Parameters.Add("@HanTra", SqlDbType.NVarChar).Value = cbHanTra.Text;
                int rowsAffected = ThucHien.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    MessageBox.Show("Thêm chi tiết phiếu mượn thành công!");
                }
                else
                {   MessageBox.Show("Không có dữ liệu nào được thêm."); }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi thêm chi tiết phiếu mượn: " + ex.Message);
            }
            finally
            { KetNoi.Close();  HienThi();}
        }
        private void button2_Click(object sender, EventArgs e)
        {
            if (dataGridViewPM.CurrentRow == null)
            {
                MessageBox.Show("Vui lòng chọn một dòng để cập nhật.");
                return;
            }

            int maChiTietPhieuMuon = Convert.ToInt32(dataGridViewPM.CurrentRow.Cells[0].Value);

            KetNoi = new SqlConnection(Nguon);
            Lenh = @"UPDATE ChiTietPhieuMuon
             SET SoPhieuMuon = @SoPhieuMuon, MaSach = @MaSach, HanTra = @HanTra
             WHERE MaChiTietPhieuMuon = @MaChiTietPhieuMuon";

            ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.AddWithValue("@SoPhieuMuon", Convert.ToInt32(cbCTPM.Text));
            ThucHien.Parameters.AddWithValue("@MaSach", ID_MaSach);
            ThucHien.Parameters.AddWithValue("@HanTra", cbHanTra.Text);
            ThucHien.Parameters.AddWithValue("@MaChiTietPhieuMuon", maChiTietPhieuMuon);

            try
            {
                KetNoi.Open();
                int rowsAffected = ThucHien.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    MessageBox.Show("Cập nhật chi tiết phiếu mượn thành công!");
                }
                else
                {
                    MessageBox.Show("Không có dữ liệu nào được cập nhật.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi cập nhật chi tiết phiếu mượn: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
                HienThi();
            }
        }
        private void dataGridViewPM_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewPM.Rows[e.RowIndex].Cells[0].Value != null)
            {
                cbCTPM.Text = dataGridViewPM.CurrentRow.Cells[1].Value.ToString();
                cbMaSach.Text = dataGridViewPM.CurrentRow.Cells[2].Value.ToString();
                cbHanTra.Text = dataGridViewPM.CurrentRow.Cells[3].Value.ToString();
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (dataGridViewPM.CurrentRow == null || dataGridViewPM.CurrentRow.Cells[0].Value == null)
            {
                MessageBox.Show("Vui lòng chọn một chi tiết phiếu mượn để xóa.");
                return;
            }

            int maChiTietPhieuMuon = Convert.ToInt32(dataGridViewPM.CurrentRow.Cells[0].Value);

            KetNoi = new SqlConnection(Nguon);
            Lenh = @"DELETE FROM ChiTietPhieuMuon
             WHERE MaChiTietPhieuMuon = @MaChiTietPhieuMuon";

            ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.AddWithValue("@MaChiTietPhieuMuon", maChiTietPhieuMuon);

            try
            {
                KetNoi.Open();
                int rowsAffected = ThucHien.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    MessageBox.Show("Xóa chi tiết phiếu mượn thành công!");
                }
                else
                {
                    MessageBox.Show("Không có dữ liệu nào được xóa.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi xóa chi tiết phiếu mượn: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
                HienThi();
            }
        }

        private void button4_Click(object sender, EventArgs e)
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
                worksheet.Name = "PhieuMuon";

                // ==== Tiêu đề ====
                Excel.Range titleRange = worksheet.Range["A1", "D1"]; 
                titleRange.Merge();
                titleRange.Value = "DANH SÁCH PHIẾU MƯỢN";
                titleRange.Font.Size = 16;
                titleRange.Font.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất header ====
                for (int i = 0; i < dataGridViewPM.Columns.Count; i++)
                {
                    worksheet.Cells[2, i + 1] = dataGridViewPM.Columns[i].HeaderText;
                }

                // Định dạng header
                Excel.Range headerRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[2, dataGridViewPM.Columns.Count]
                ];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                // ==== Xuất dữ liệu ====
                for (int i = 0; i < dataGridViewPM.Rows.Count; i++)
                {
                    for (int j = 0; j < dataGridViewPM.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 3, j + 1] = dataGridViewPM.Rows[i].Cells[j].Value?.ToString();
                    }
                }

                // ==== Kẻ ô toàn bảng ====
                Excel.Range usedRange = worksheet.Range[
                    worksheet.Cells[2, 1],
                    worksheet.Cells[dataGridViewPM.Rows.Count + 2, dataGridViewPM.Columns.Count]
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

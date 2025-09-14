using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class cbtrasach : Form
    {
        public cbtrasach()
        {
            InitializeComponent();
        }

        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        string Lenh = "";
        SqlConnection KetNoi;
        SqlCommand ThucHien;
        SqlDataReader Doc;

        int ID_MaSach;
        int ID_MaNV;
        int ID_MaTraSach; // dùng khi sửa, xóa

        private void FormTraSach_Load(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();

            // Load sách
            Lenh = @"SELECT TenSach FROM QuyenSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaSach.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            // Load nhân viên
            Lenh = @"SELECT HoTenNV FROM NhanVien";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaNV.Items.Add(Doc[0].ToString());
            }
            Doc.Close();
            // load SPM
            Lenh = @"SELECT SoPhieuMuon
           FROM     ChiTietPhieuMuon";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbSPM.Items.Add(Doc[0].ToString());
            }
            Doc.Close();
            KetNoi.Close();
            HienThi();
        }

        private void cbMaSach_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaSach FROM QuyenSach WHERE TenSach = @Ten";
            using (KetNoi = new SqlConnection(Nguon))
            {
                SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaSach.Text;

                KetNoi.Open();
                SqlDataReader Doc = ThucHien.ExecuteReader();
                if (Doc.Read())
                {
                    label6.Text = "ID Mã Sách: " + Doc[0].ToString();
                    ID_MaSach = (int)Doc[0];
                }
            }
        }

        private void cbMaNV_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaNV FROM NhanVien WHERE HoTenNV = @Ten";
            using (KetNoi = new SqlConnection(Nguon))
            {
                SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaNV.Text;

                KetNoi.Open();
                SqlDataReader Doc = ThucHien.ExecuteReader();
                if (Doc.Read())
                {
                    label7.Text = "ID Mã NV: " + Doc[0].ToString();
                    ID_MaNV = (int)Doc[0];
                }
            }
        }

        void HienThi()
        {
            dataGridViewTS.Rows.Clear();

            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = @"
                SELECT TraSach.MaTraSach, TraSach.MaSach, TraSach.MaNV, TraSach.NgayTra, TraSach.SoPhieuMuon
                FROM TraSach
                INNER JOIN NhanVien ON TraSach.MaNV = NhanVien.MaNV
                INNER JOIN QuyenSach ON TraSach.MaSach = QuyenSach.MaSach";

                ThucHien = new SqlCommand(Lenh, KetNoi);
                KetNoi.Open();

                using (Doc = ThucHien.ExecuteReader())
                {
                    while (Doc.Read())
                    {
                        dataGridViewTS.Rows.Add(
                            Doc["MaTraSach"],
                            Doc["MaSach"],
                            Doc["MaNV"],
                            Doc["NgayTra"],
                            Doc["SoPhieuMuon"]
                        );
                    }
                }
            }
        }

        private void Them_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(cbSPM.Text))
            {
                MessageBox.Show("Vui lòng chọn Số Phiếu Mượn.");
                return;
            }

            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();

            // Kiểm tra SoPhieuMuon có tồn tại
            string checkQuery = "SELECT COUNT(*) FROM MuonSach WHERE SoPhieuMuon = @SPM";
            SqlCommand checkCmd = new SqlCommand(checkQuery, KetNoi);
            checkCmd.Parameters.Add("@SPM", SqlDbType.Int).Value = cbSPM.Text;

            int exists = (int)checkCmd.ExecuteScalar();
            if (exists == 0)
            {
                MessageBox.Show("Số phiếu mượn không tồn tại. Vui lòng kiểm tra lại.");
                KetNoi.Close();
                return;
            }

            Lenh = @"INSERT INTO TraSach (MaSach, MaNV, NgayTra, SoPhieuMuon)
             VALUES (@MaSach, @MaNV, @NgayTra, @SoPhieuMuon)";
            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.Add("@MaSach", SqlDbType.Int).Value = ID_MaSach;
            ThucHien.Parameters.Add("@MaNV", SqlDbType.Int).Value = ID_MaNV;
            ThucHien.Parameters.Add("@NgayTra", SqlDbType.NVarChar).Value = txtNgayTra.Text;
            ThucHien.Parameters.Add("@SoPhieuMuon", SqlDbType.Int).Value = cbSPM.Text;

            try
            {
                int rowsAffected = ThucHien.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    MessageBox.Show("Thêm trả sách thành công!");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi thêm trả sách: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
                HienThi();
            }
        }


        private void Sua_Click(object sender, EventArgs e)
        {
            if (ID_MaTraSach == 0)
            {
                MessageBox.Show("Vui lòng chọn 1 dòng để sửa.");
                return;
            }

            if (string.IsNullOrEmpty(cbSPM.Text))
            {
                MessageBox.Show("Vui lòng chọn Số Phiếu Mượn.");
                return;
            }

            using (KetNoi = new SqlConnection(Nguon))
            {
                Lenh = @"UPDATE TraSach 
                 SET MaSach = @MaSach, MaNV = @MaNV, NgayTra = @NgayTra, SoPhieuMuon = @SoPhieuMuon
                 WHERE MaTraSach = @MaTraSach";
                ThucHien = new SqlCommand(Lenh, KetNoi);

                ThucHien.Parameters.Add("@MaSach", SqlDbType.Int).Value = ID_MaSach;
                ThucHien.Parameters.Add("@MaNV", SqlDbType.Int).Value = ID_MaNV;
                ThucHien.Parameters.Add("@NgayTra", SqlDbType.NVarChar).Value = txtNgayTra.Text;
                ThucHien.Parameters.Add("@SoPhieuMuon", SqlDbType.Int).Value = cbSPM.Text;
                ThucHien.Parameters.Add("@MaTraSach", SqlDbType.Int).Value = ID_MaTraSach;

                KetNoi.Open();
                try
                {
                    ThucHien.ExecuteNonQuery();
                    MessageBox.Show("Sửa dữ liệu thành công!");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi khi sửa: " + ex.Message);
                }
                finally
                {
                    HienThi();
                }
            }
        }


        private void Xoa_Click(object sender, EventArgs e)
        {
            if (ID_MaTraSach == 0)
            {
                MessageBox.Show("Vui lòng chọn 1 dòng để xóa.");
                return;
            }

            using (KetNoi = new SqlConnection(Nguon))
            {
                Lenh = @"DELETE FROM TraSach WHERE MaTraSach = @MaTraSach";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.Add("@MaTraSach", SqlDbType.Int).Value = ID_MaTraSach;

                KetNoi.Open();
                try
                {
                    ThucHien.ExecuteNonQuery();
                    MessageBox.Show("Xóa thành công!");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi khi xóa: " + ex.Message);
                }
                finally
                {
                    HienThi();
                }
            }
        }

        private void dataGridViewTS_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dataGridViewTS.Rows[e.RowIndex];
                ID_MaTraSach = Convert.ToInt32(row.Cells[0].Value);
                ID_MaSach = Convert.ToInt32(row.Cells[1].Value);
                ID_MaNV = Convert.ToInt32(row.Cells[2].Value);
                txtNgayTra.Text = row.Cells[3].Value.ToString();
                cbSPM.Text = row.Cells[4].Value.ToString(); 
            }
        }


        private void xuatexcel_Click(object sender, EventArgs e)
        {

        }
    }
}

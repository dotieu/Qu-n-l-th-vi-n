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
        private void FormTraSach_Load(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();

            Lenh = @"SELECT TenSach FROM QuyenSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaSach.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            Lenh = @"SELECT HoTenNV FROM NhanVien";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaNV.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            KetNoi.Close();
            //HienThi(); // Nếu muốn hiển thị ngay khi load form, bỏ comment  
        }
        int ID_MaSach;
        int ID_MaNV;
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
                label6.Text = "ID Mã Sách: " + Doc[0].ToString(); // Có thể sửa thành "ID Mã Sách" nếu cần rõ nghĩa
                ID_MaSach = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();
        }
        private void cbMaNV_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaNV
                    FROM NhanVien
                    WHERE HoTenNV = @Ten";

            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaNV.Text;

            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label7.Text = "ID Mã NV: " + Doc[0].ToString();
                ID_MaNV = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();
        }
        void HienThi()
        {
            dataGridViewTS.Rows.Clear();

            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = @"
            SELECT TraSach.MaTraSach, TraSach.MaSach, TraSach.MaNV, TraSach.NgayTra, TraSach.SoPhieuMuon,
                   NhanVien.MaNV AS Expr1, QuyenSach.MaSach AS Expr2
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
            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();

            // Kiểm tra SoPhieuMuon có tồn tại trong bảng MuonSach không
            string checkQuery = "SELECT COUNT(*) FROM MuonSach WHERE SoPhieuMuon = @SPM";
            SqlCommand checkCmd = new SqlCommand(checkQuery, KetNoi);
            checkCmd.Parameters.Add("@SPM", SqlDbType.Int).Value = Convert.ToInt32(txtSoPhieuMuon.Text);

            int exists = (int)checkCmd.ExecuteScalar();
            if (exists == 0)
            {
                MessageBox.Show("Số phiếu mượn không tồn tại. Vui lòng kiểm tra lại.");
                KetNoi.Close();
                return;
            }

            // Nếu hợp lệ, tiến hành thêm vào bảng TraSach
            Lenh = @"INSERT INTO TraSach (MaSach, MaNV, NgayTra, SoPhieuMuon)
             VALUES (@MaSach, @MaNV, @NgayTra, @SoPhieuMuon)";
            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.Add("@MaSach", SqlDbType.Int).Value = ID_MaSach;
            ThucHien.Parameters.Add("@MaNV", SqlDbType.Int).Value = ID_MaNV;
            ThucHien.Parameters.Add("@NgayTra", SqlDbType.NVarChar).Value = txtNgayTra.Text;
            ThucHien.Parameters.Add("@SoPhieuMuon", SqlDbType.Int).Value = Convert.ToInt32(txtSoPhieuMuon.Text);

            try
            {
                int rowsAffected = ThucHien.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    MessageBox.Show("Thêm trả sách thành công!");
                }
                else
                {
                    MessageBox.Show("Không có dữ liệu nào được thêm.");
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
    }
}

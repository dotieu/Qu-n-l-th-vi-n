using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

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

            // Truy vấn Số Phiếu Mượn
            Lenh = @"SELECT SoPhieuMuon FROM MuonSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbCTPM.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            // Truy vấn Tên Sách
            Lenh = @"SELECT TenSach FROM QuyenSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaSach.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            // Truy vấn Hạn Trả
            Lenh = @"SELECT HanTra FROM MuonSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbHanTra.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            KetNoi.Close();

            HienThi(); // Gọi hàm hiển thị dữ liệu
        }

        void HienThi()
        {
            dataGridViewPM.Rows.Clear();
            dataGridViewPM.Columns.Clear();

            dataGridViewPM.Columns.Add("MaChiTietPhieuMuon", "Mã CT Phiếu Mượn");
            dataGridViewPM.Columns.Add("SoPhieuMuon", "Số Phiếu Mượn");
            dataGridViewPM.Columns.Add("MaSach", "Mã Sách");
            dataGridViewPM.Columns.Add("HanTra", "Hạn Trả");
            dataGridViewPM.Columns.Add("TenSach", "Tên Sách");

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
                    dataGridViewPM.Rows.Add(Doc[0], Doc[1], Doc[2], Doc[3], Doc[4], Doc[5], Doc[6]);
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

                // Nếu MaSach là kiểu int trong CSDL
                ID_MaSach = Convert.ToInt32(Doc[0]);
            }
            Doc.Close();
            KetNoi.Close();

        }

        private void button1_Click(object sender, EventArgs e)
        {
            // Kiểm tra dữ liệu đầu vào
            if (cbCTPM.SelectedIndex == -1 || cbMaSach.SelectedIndex == -1 || cbHanTra.SelectedIndex == -1)
            {
                MessageBox.Show("Vui lòng chọn đầy đủ thông tin trước khi thêm.");
                return;
            }

            // Gán giá trị từ ComboBox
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

                // Kiểm tra SoPhieuMuon có tồn tại
                string checkQuery = "SELECT COUNT(*) FROM MuonSach WHERE SoPhieuMuon = @ID";
                SqlCommand checkCmd = new SqlCommand(checkQuery, KetNoi);
                checkCmd.Parameters.Add("@ID", SqlDbType.Int).Value = ID_SPM;

                int exists = (int)checkCmd.ExecuteScalar();
                if (exists == 0)
                {
                    MessageBox.Show("Số phiếu mượn không tồn tại. Không thể thêm chi tiết.");
                    return;
                }

                // Thêm dữ liệu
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
                {
                    MessageBox.Show("Không có dữ liệu nào được thêm.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi thêm chi tiết phiếu mượn: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
                HienThi();
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {

        }

        private void dataGridViewPM_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

    }
}

using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel; // Thêm thư viện Excel Interop
namespace THUCTAP_NHOM5
{
    public partial class FormMuonSach : Form
    {
        public FormMuonSach()
        {
            InitializeComponent();
        }

        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        string Lenh = "";
        SqlConnection KetNoi;
        SqlCommand ThucHien;
        SqlDataReader Doc;

        int ID_MaDG;
        int ID_MaNV;

        private void FormMuonSach_Load(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();

            Lenh = @"SELECT TenDG FROM DocGia";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaDG.Items.Add(Doc[0].ToString());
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
             HienThi(); // Nếu muốn hiển thị ngay khi load form
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaDG FROM DocGia WHERE TenDG = @Ten";
            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaDG.Text;

            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label7.Text = "ID Mã ĐG: " + Doc[0].ToString();
                ID_MaDG = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaNV FROM NhanVien WHERE HoTenNV = @Ten";
            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaNV.Text;

            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label8.Text = "ID Mã NV: " + Doc[0].ToString();
                ID_MaNV = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();
        }

        void HienThi()
        {
            // xoá du lieu cu
            dataGridViewMS.Rows.Clear();
            dataGridViewMS.Columns.Clear();
            //tao lai cac cot thu cong
            dataGridViewMS.Columns.Add("SoPhieuMuon", "Số Phiếu Mượn");
            dataGridViewMS.Columns.Add("MaDG", "Mã Độc Giả");
            dataGridViewMS.Columns.Add("MaNV", "Mã Nhân Viên");
            dataGridViewMS.Columns.Add("NgayMuon", "Ngày Mượn");
            dataGridViewMS.Columns.Add("HanTra", "Hạn Trả");
            dataGridViewMS.Columns.Add("TrangThai", "Trạng Thái");
            dataGridViewMS.Columns.Add("HoTenNV", "Tên Nhân Viên");
            dataGridViewMS.Columns.Add("TenDG", "Tên Độc Giả");

            KetNoi = new SqlConnection(Nguon);
            Lenh = @"
                SELECT MuonSach.SoPhieuMuon, MuonSach.MaDG, MuonSach.MaNV, MuonSach.NgayMuon, 
                       MuonSach.HanTra, MuonSach.TrangThai, NhanVien.HoTenNV, DocGia.TenDG
                FROM MuonSach
                INNER JOIN NhanVien ON MuonSach.MaNV = NhanVien.MaNV
                INNER JOIN DocGia ON MuonSach.MaDG = DocGia.MaDG";

            ThucHien = new SqlCommand(Lenh, KetNoi);

            try
            {
                KetNoi.Open();
                Doc = ThucHien.ExecuteReader();
                while (Doc.Read())
                {
                    dataGridViewMS.Rows.Add( Doc[0], Doc[1], Doc[2], Doc[3], Doc[4], Doc[5], Doc[6], Doc[7]  );
                    //them 1 hang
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

        private void Them_Click(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"INSERT INTO MuonSach
                     (MaDG, MaNV, NgayMuon, HanTra, TrangThai)
                     VALUES (@MaDG, @MaNV, @NgayMuon, @HanTra, @TrangThai)";
            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.Add("@MaDG", SqlDbType.Int).Value = ID_MaDG;
            ThucHien.Parameters.Add("@MaNV", SqlDbType.Int).Value = ID_MaNV;
            ThucHien.Parameters.Add("@NgayMuon", SqlDbType.NVarChar).Value = txtNgayMuon.Text;
            ThucHien.Parameters.Add("@HanTra", SqlDbType.NVarChar).Value = txtHanTra.Text;
            ThucHien.Parameters.Add("@TrangThai", SqlDbType.NVarChar).Value = txtTrangThai.Text;

            KetNoi.Open();
            ThucHien.ExecuteNonQuery();
            KetNoi.Close();
            HienThi();
        }

        private void dataGridViewMS_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewMS.Rows[e.RowIndex].Cells[0].Value != null)
            {
                cbMaDG.Text = dataGridViewMS.Rows[e.RowIndex].Cells[1].Value.ToString();
                cbMaNV.Text = dataGridViewMS.Rows[e.RowIndex].Cells[2].Value.ToString();
                txtNgayMuon.Text = dataGridViewMS.Rows[e.RowIndex].Cells[3].Value.ToString();
                txtHanTra.Text = dataGridViewMS.Rows[e.RowIndex].Cells[4].Value.ToString();
                txtTrangThai.Text = dataGridViewMS.Rows[e.RowIndex].Cells[5].Value.ToString();
            }
            HienThi();
        }
        private void textBox1_TextChanged(object sender, EventArgs e) { }
        private void textBox2_TextChanged(object sender, EventArgs e) { }
        private void Sua_Click(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"UPDATE MuonSach
             SET MaDG = @MaDG, MaNV = @MaNV, NgayMuon = @NgayMuon, HanTra = @HanTra, TrangThai = @TrangThai
             WHERE SoPhieuMuon = @Original_SoPhieuMuon";

            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.AddWithValue("@MaDG", ID_MaDG);
            ThucHien.Parameters.AddWithValue("@MaNV", ID_MaNV);
            ThucHien.Parameters.AddWithValue("@NgayMuon", txtNgayMuon.Text);
            ThucHien.Parameters.AddWithValue("@HanTra", txtHanTra.Text);
            ThucHien.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);

            // Lấy SoPhieuMuon từ dòng đang chọn
            string soPhieuMuon = dataGridViewMS.CurrentRow.Cells[0].Value.ToString();
            ThucHien.Parameters.AddWithValue("@Original_SoPhieuMuon", soPhieuMuon);

            try
            {
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
                MessageBox.Show("Cập nhật phiếu mượn thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi cập nhật phiếu mượn: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
            }

            HienThi();
        }

        private void dataGridViewMS_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewMS.Rows[e.RowIndex].Cells[0].Value != null)
            {
                cbMaDG.Text = dataGridViewMS.Rows[e.RowIndex].Cells[7].Value.ToString();       // Tên độc giả
                cbMaNV.Text = dataGridViewMS.Rows[e.RowIndex].Cells[6].Value.ToString();       // Tên nhân viên
                txtNgayMuon.Text = dataGridViewMS.Rows[e.RowIndex].Cells[3].Value.ToString();  // Ngày mượn
                txtHanTra.Text = dataGridViewMS.Rows[e.RowIndex].Cells[4].Value.ToString();    // Hạn trả
                txtTrangThai.Text = dataGridViewMS.Rows[e.RowIndex].Cells[5].Value.ToString(); // Trạng thái
            }
        }

        private void Xoa_Click(object sender, EventArgs e)
        {
            if (dataGridViewMS.CurrentRow == null || dataGridViewMS.CurrentRow.Cells[0].Value == null)
            {
                MessageBox.Show("Vui lòng chọn một phiếu mượn để xóa.");
                return;
            }

            string soPhieuMuon = dataGridViewMS.CurrentRow.Cells[0].Value.ToString();

            KetNoi = new SqlConnection(Nguon);
            Lenh = @"DELETE FROM MuonSach WHERE SoPhieuMuon = @Original_SoPhieuMuon";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.AddWithValue("@Original_SoPhieuMuon", soPhieuMuon);

            try
            {
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
                MessageBox.Show("Xóa phiếu mượn thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi xóa phiếu mượn: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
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

        }
    }
}

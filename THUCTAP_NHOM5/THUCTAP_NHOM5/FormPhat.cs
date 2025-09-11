using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class FormPhat : Form
    {
        public FormPhat()
        {
            InitializeComponent();
        }

        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        string Lenh = "";
        SqlConnection KetNoi;
        SqlCommand ThucHien;
        SqlDataReader Doc;
        int ID1_MaDG;
        int ID_MaSach;

        private void FormPhat_Load(object sender, EventArgs e)
        {
            cbMaLS.DropDownStyle = ComboBoxStyle.DropDownList;
            cbMaDG.DropDownStyle = ComboBoxStyle.DropDownList;

            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();

            // Truy vấn loại sách
            Lenh = @"SELECT TenSach
                        FROM     QuyenSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaLS.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            // Truy vấn độc giả
            Lenh = @"SELECT TenDG FROM DocGia";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaDG.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            KetNoi.Close();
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

            KetNoi = new SqlConnection(Nguon);
            Lenh = @"
                SELECT Phat.MaPhat, DocGia.TenDG, QuyenSach.TenSach, Phat.LiDoPhat, Phat.SoTienPhat, Phat.NgayPhat, Phat.TrangThai
                FROM Phat
                INNER JOIN DocGia ON Phat.MaDG = DocGia.MaDG
                INNER JOIN QuyenSach ON Phat.MaSach = QuyenSach.MaSach";

            ThucHien = new SqlCommand(Lenh, KetNoi);

            try
            {
                KetNoi.Open();
                Doc = ThucHien.ExecuteReader();
                while (Doc.Read())
                {
                    dataGridViewP.Rows.Add(Doc[0], Doc[1], Doc[2], Doc[3], Doc[4], Doc[5], Doc[6]);
                }
                Doc.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi hiển thị phiếu phạt: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
            }
        }

        private void Them_Click_1(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"INSERT INTO Phat
                     (MaDG, MaSach, LiDoPhat, SoTienPhat, NgayPhat, TrangThai)
                     VALUES (@MaDG, @MaSach, @LiDoPhat, @SoTienPhat, @NgayPhat, @TrangThai)";
            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.Add("@MaDG", SqlDbType.Int).Value = ID1_MaDG;
            ThucHien.Parameters.Add("@MaSach", SqlDbType.Int).Value = ID_MaSach;
            ThucHien.Parameters.Add("@LiDoPhat", SqlDbType.NVarChar).Value = txtLiDoPhat.Text;
            ThucHien.Parameters.Add("@SoTienPhat", SqlDbType.NVarChar).Value = txtSoTienPhat.Text;
            ThucHien.Parameters.Add("@NgayPhat", SqlDbType.NVarChar).Value = txtNgayPhat.Text;
            ThucHien.Parameters.Add("@TrangThai", SqlDbType.NVarChar).Value = txtTrangThai.Text;

            KetNoi.Open();
            ThucHien.ExecuteNonQuery();
            KetNoi.Close();

            HienThi();
        }

        private void cbMaDG_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaDG FROM DocGia WHERE TenDG = @Ten";
            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaDG.Text;

            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label8.Text = "ID Mã ĐG: " + Doc[0].ToString();
                ID1_MaDG = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();
        }

        private void cbMaLS_SelectedIndexChanged_1(object sender, EventArgs e)
        {

            string Lenh = @"SELECT MaSach FROM QuyenSach WHERE TenSach = @Ten";
            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaLS.Text;

            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label9.Text = "ID Mã Sách: " + Doc[0].ToString();
                ID_MaSach = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();

        }

        private void Sua_Click(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"UPDATE Phat
SET MaDG = @MaDG, MaSach = @MaSach, LiDoPhat = @LiDoPhat, SoTienPhat = @SoTienPhat, NgayPhat = @NgayPhat, TrangThai = @TrangThai
WHERE MaPhat = @MaPhat";

            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.AddWithValue("@MaDG", ID1_MaDG);
            ThucHien.Parameters.AddWithValue("@MaSach", ID_MaSach);
            ThucHien.Parameters.AddWithValue("@LiDoPhat", txtLiDoPhat.Text);
            ThucHien.Parameters.AddWithValue("@SoTienPhat", txtSoTienPhat.Text);
            ThucHien.Parameters.AddWithValue("@NgayPhat", txtNgayPhat.Text);
            ThucHien.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);

            // Lấy MaPhat từ dòng đang chọn
            string maPhat = dataGridViewP.CurrentRow.Cells[0].Value.ToString();
            ThucHien.Parameters.AddWithValue("@MaPhat", maPhat);

            try
            {
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi cập nhật phiếu phạt: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
            }

            HienThi();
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

        private void Xoa_Click(object sender, EventArgs e)
        {
            if (dataGridViewP.CurrentRow == null || dataGridViewP.CurrentRow.Cells[0].Value == null)
            {
                MessageBox.Show("Vui lòng chọn một phiếu phạt để xóa.");
                return;
            }

            string maPhat = dataGridViewP.CurrentRow.Cells[0].Value.ToString();

            KetNoi = new SqlConnection(Nguon);
            Lenh = @"DELETE FROM Phat WHERE MaPhat = @MaPhat";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.AddWithValue("@MaPhat", maPhat);

            try
            {
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
                MessageBox.Show("Xóa phiếu phạt thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi xóa phiếu phạt: " + ex.Message);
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


    }
}

using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class FormNhanVien : Form
    {
        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        SqlConnection KetNoi;
        SqlCommand ThucHien;
        SqlDataReader Doc;

        public FormNhanVien()
        {
            InitializeComponent();
        }

        private void FormNhanVien_Load(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            HienThi();
        }

        void HienThi()
        {
            dataGridViewNV.Rows.Clear();
            KetNoi = new SqlConnection(Nguon);
            string Lenh = @"SELECT MaNV, HoTenNV, NgaySinhNV, GioiTinhNV, SoDienThoaiNV, EmailNV, ChucVu, TrangThai, NgayVaoLam FROM NhanVien";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            KetNoi.Open();
            Doc = ThucHien.ExecuteReader();
            int i = 0;
            while (Doc.Read())
            {
                dataGridViewNV.Rows.Add();
                dataGridViewNV.Rows[i].Cells[0].Value = Doc[0];
                dataGridViewNV.Rows[i].Cells[1].Value = Doc[1];
                dataGridViewNV.Rows[i].Cells[2].Value = Doc[2];
                dataGridViewNV.Rows[i].Cells[3].Value = Doc[3];
                dataGridViewNV.Rows[i].Cells[4].Value = Doc[4];
                dataGridViewNV.Rows[i].Cells[5].Value = Doc[5];
                dataGridViewNV.Rows[i].Cells[6].Value = Doc[6];
                dataGridViewNV.Rows[i].Cells[7].Value = Doc[7];
                dataGridViewNV.Rows[i].Cells[8].Value = Doc[8];
                i++;
            }
            KetNoi.Close();
        }
        private void Them_Click_1(object sender, EventArgs e)
        {
            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = @"INSERT INTO NhanVien (HoTenNV, NgaySinhNV, GioiTinhNV, SoDienThoaiNV, EmailNV, ChucVu, TrangThai, NgayVaoLam)
                                VALUES (@HoTenNV, @NgaySinhNV, @GioiTinhNV, @SoDienThoaiNV, @EmailNV, @ChucVu, @TrangThai, @NgayVaoLam)";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.AddWithValue("@HoTenNV", txtHoTen.Text);
                ThucHien.Parameters.AddWithValue("@NgaySinhNV", txtNgaySinh.Text);
                ThucHien.Parameters.AddWithValue("@GioiTinhNV", txtGioiTinh.Text);
                ThucHien.Parameters.AddWithValue("@SoDienThoaiNV", txtSoDienThoai.Text);
                ThucHien.Parameters.AddWithValue("@EmailNV", txtEmail.Text);
                ThucHien.Parameters.AddWithValue("@ChucVu", txtChucVu.Text);
                ThucHien.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                ThucHien.Parameters.AddWithValue("@NgayVaoLam", txtNgayVaoLam.Text);
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Sua_Click_1(object sender, EventArgs e)
        {

            if (dataGridViewNV.CurrentRow == null) return;

            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = @"UPDATE NhanVien SET HoTenNV = @HoTenNV, NgaySinhNV = @NgaySinhNV, GioiTinhNV = @GioiTinhNV,
                                SoDienThoaiNV = @SoDienThoaiNV, EmailNV = @EmailNV, ChucVu = @ChucVu, TrangThai = @TrangThai, NgayVaoLam = @NgayVaoLam
                                WHERE MaNV = @MaNV";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.AddWithValue("@MaNV", dataGridViewNV.CurrentRow.Cells[0].Value.ToString());
                ThucHien.Parameters.AddWithValue("@HoTenNV", txtHoTen.Text);
                ThucHien.Parameters.AddWithValue("@NgaySinhNV", txtNgaySinh.Text);
                ThucHien.Parameters.AddWithValue("@GioiTinhNV", txtGioiTinh.Text);
                ThucHien.Parameters.AddWithValue("@SoDienThoaiNV", txtSoDienThoai.Text);
                ThucHien.Parameters.AddWithValue("@EmailNV", txtEmail.Text);
                ThucHien.Parameters.AddWithValue("@ChucVu", txtChucVu.Text);
                ThucHien.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                ThucHien.Parameters.AddWithValue("@NgayVaoLam", txtNgayVaoLam.Text);
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Xoa_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewNV.CurrentRow == null) return;

            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = "DELETE FROM NhanVien WHERE MaNV = @MaNV";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.AddWithValue("@MaNV", dataGridViewNV.CurrentRow.Cells[0].Value.ToString());
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            HienThi();
        }

        private void dataGridViewNV_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewNV.Rows[e.RowIndex].Cells[0].Value != null)
            {
                txtHoTen.Text = dataGridViewNV.Rows[e.RowIndex].Cells[1].Value.ToString();
                txtNgaySinh.Text = dataGridViewNV.Rows[e.RowIndex].Cells[2].Value.ToString();
                txtGioiTinh.Text = dataGridViewNV.Rows[e.RowIndex].Cells[3].Value.ToString();
                txtSoDienThoai.Text = dataGridViewNV.Rows[e.RowIndex].Cells[4].Value.ToString();
                txtEmail.Text = dataGridViewNV.Rows[e.RowIndex].Cells[5].Value.ToString();
                txtChucVu.Text = dataGridViewNV.Rows[e.RowIndex].Cells[6].Value.ToString();
                txtTrangThai.Text = dataGridViewNV.Rows[e.RowIndex].Cells[7].Value.ToString();
                txtNgayVaoLam.Text = dataGridViewNV.Rows[e.RowIndex].Cells[8].Value.ToString();
            }
        }

        private void Thoat_Click_1(object sender, EventArgs e)
        {
            if (MessageBox.Show("Bạn có chắc muốn thoát?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                Close();
            }
        }

        private void dataGridViewNV_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewNV.Rows[e.RowIndex].Cells[0].Value != null)
            {
                txtHoTen.Text = dataGridViewNV.Rows[e.RowIndex].Cells[1].Value.ToString();
                txtNgaySinh.Text = dataGridViewNV.Rows[e.RowIndex].Cells[2].Value.ToString();
                txtGioiTinh.Text = dataGridViewNV.Rows[e.RowIndex].Cells[3].Value.ToString();
                txtSoDienThoai.Text = dataGridViewNV.Rows[e.RowIndex].Cells[4].Value.ToString();
                txtEmail.Text = dataGridViewNV.Rows[e.RowIndex].Cells[5].Value.ToString();
                txtChucVu.Text = dataGridViewNV.Rows[e.RowIndex].Cells[6].Value.ToString();
                txtTrangThai.Text = dataGridViewNV.Rows[e.RowIndex].Cells[7].Value.ToString();
                txtNgayVaoLam.Text = dataGridViewNV.Rows[e.RowIndex].Cells[8].Value.ToString();
            }
        }
    }
}
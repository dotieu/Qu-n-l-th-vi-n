using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class FormDocGia : Form
    {
        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        SqlConnection KetNoi;
        SqlCommand ThucHien;
        SqlDataReader Doc;

        public FormDocGia()
        {
            InitializeComponent();
        }

        private void FormDocGia_Load(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            HienThi();
        }

        void HienThi()
        {
            dataGridViewDG.Rows.Clear();
            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = @"SELECT MaDG, TenDG, SoDienThoai, DiaChi, GioiTinh, NgaySinh, NgayDangKi, TrangThai FROM DocGia";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                KetNoi.Open();
                using (Doc = ThucHien.ExecuteReader())
                {
                    while (Doc.Read())
                    {
                        dataGridViewDG.Rows.Add(
                            Doc["MaDG"], Doc["TenDG"], Doc["SoDienThoai"], Doc["DiaChi"],
                            Doc["GioiTinh"], Doc["NgaySinh"], Doc["NgayDangKi"], Doc["TrangThai"]
                        );
                    }
                }
            }
        }

        private void Them_Click_1(object sender, EventArgs e)
        {
            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = @"INSERT INTO DocGia (TenDG, SoDienThoai, DiaChi, GioiTinh, NgaySinh, NgayDangKi, TrangThai)
                                VALUES (@TenDG, @SoDienThoai, @DiaChi, @GioiTinh, @NgaySinh, @NgayDangKi, @TrangThai)";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.AddWithValue("@TenDG", txtTen.Text);
                ThucHien.Parameters.AddWithValue("@SoDienThoai", txtSDT.Text);
                ThucHien.Parameters.AddWithValue("@DiaChi", txtDiaChi.Text);
                ThucHien.Parameters.AddWithValue("@GioiTinh", txtGioiTinh.Text);
                ThucHien.Parameters.AddWithValue("@NgaySinh", txtNgaySinh.Text);
                ThucHien.Parameters.AddWithValue("@NgayDangKi", txtNgayDangKi.Text);
                ThucHien.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Sua_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewDG.CurrentRow == null) return;

            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = @"UPDATE DocGia SET TenDG = @TenDG, SoDienThoai = @SoDienThoai, DiaChi = @DiaChi,
                                GioiTinh = @GioiTinh, NgaySinh = @NgaySinh, NgayDangKi = @NgayDangKi, TrangThai = @TrangThai
                                WHERE MaDG = @MaDG";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.AddWithValue("@MaDG", dataGridViewDG.CurrentRow.Cells[0].Value.ToString());
                ThucHien.Parameters.AddWithValue("@TenDG", txtTen.Text);
                ThucHien.Parameters.AddWithValue("@SoDienThoai", txtSDT.Text);
                ThucHien.Parameters.AddWithValue("@DiaChi", txtDiaChi.Text);
                ThucHien.Parameters.AddWithValue("@GioiTinh", txtGioiTinh.Text);
                ThucHien.Parameters.AddWithValue("@NgaySinh", txtNgaySinh.Text);
                ThucHien.Parameters.AddWithValue("@NgayDangKi", txtNgayDangKi.Text);
                ThucHien.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Xoa_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewDG.CurrentRow == null) return;

            using (KetNoi = new SqlConnection(Nguon))
            {
                string Lenh = "DELETE FROM DocGia WHERE MaDG = @MaDG";
                ThucHien = new SqlCommand(Lenh, KetNoi);
                ThucHien.Parameters.AddWithValue("@MaDG", dataGridViewDG.CurrentRow.Cells[0].Value.ToString());
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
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

        private void dataGridViewDG_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && e.RowIndex < dataGridViewDG.Rows.Count)
            {
                DataGridViewRow row = dataGridViewDG.Rows[e.RowIndex];
                if (row.Cells[0].Value != null)
                {
                    txtTen.Text = row.Cells[1].Value.ToString() ;
                    txtSDT.Text = row.Cells[2].Value.ToString() ;
                    txtDiaChi.Text = row.Cells[3].Value.ToString() ;
                    txtGioiTinh.Text = row.Cells[4].Value.ToString() ;
                    txtNgaySinh.Text = row.Cells[5].Value.ToString() ;
                    txtNgayDangKi.Text = row.Cells[6].Value.ToString() ;
                    txtTrangThai.Text = row.Cells[7].Value.ToString() ;
                }
            }
        }
    }
}

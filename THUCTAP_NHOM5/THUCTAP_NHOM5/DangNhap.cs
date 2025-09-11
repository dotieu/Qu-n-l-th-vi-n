using System;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class DangNhap : Form
    {
        public DangNhap()
        {
            InitializeComponent();

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            // Nếu không dùng thì để trống
        }

        private void DangNhap_Load(object sender, EventArgs e)
        {
            // Nếu không dùng thì để trống
        }


        // Chuỗi kết nối đến SQL Server
        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=THUCTAP_NHOM5;Integrated Security=True";

        private void btnDangNhap_Click(object sender, EventArgs e)
        {
            string taikhoan = TaiKhoan.Text.Trim();
            string matKhau = MatKhau.Text.Trim();

            if (taikhoan == "" || matKhau == "")
            {
                MessageBox.Show("Vui lòng nhập đầy đủ thông tin!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (SqlConnection KetNoi = new SqlConnection(Nguon))
                {
                    KetNoi.Open();
                    string Lenh = "SELECT COUNT(*) FROM DangNhap WHERE TaiKhoan = @username AND MatKhau = @password";
                    using (SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi))
                    {
                        ThucHien.Parameters.AddWithValue("@username", taikhoan);
                        ThucHien.Parameters.AddWithValue("@password", matKhau);

                        int count = (int)ThucHien.ExecuteScalar();

                        if (count > 0)
                        {
                            MessageBox.Show("✅ Đăng nhập thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            // Mở form chính
                            FormChuongTrinh main = new FormChuongTrinh();
                            // MainForm main = new MainForm();
                            main.Show();
                            this.Hide();
                        }
                        else
                        {
                            MessageBox.Show("❌ Sai tên đăng nhập hoặc mật khẩu!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DangKi_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            DangKi Dk = new DangKi();
            Dk.ShowDialog();
            Dk.Hide();
        }
    }
}
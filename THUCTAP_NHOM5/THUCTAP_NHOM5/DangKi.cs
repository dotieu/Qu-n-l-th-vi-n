using System;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class DangKi : Form
    {
        public DangKi()
        {
            InitializeComponent();
        }

        private void btnDangKy_Click(object sender, EventArgs e)
        {
            string taiKhoan = txtTaiKhoan.Text.Trim();
            string matKhau = txtMatKhau.Text.Trim();

            if (taiKhoan == "" || matKhau == "")
            {
                MessageBox.Show("Vui lòng nhập đầy đủ thông tin!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (SqlConnection KetNoi = new SqlConnection(@"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=THUCTAP_NHOM5;Integrated Security=True"))
                {
                    KetNoi.Open();

                    // Kiểm tra tài khoản đã tồn tại chưa
                    string kiemTra = "SELECT COUNT(*) FROM DangNhap WHERE TaiKhoan = @tk";
                    using (SqlCommand cmdKiemTra = new SqlCommand(kiemTra, KetNoi))
                    {
                        cmdKiemTra.Parameters.AddWithValue("@tk", taiKhoan);
                        int count = (int)cmdKiemTra.ExecuteScalar();

                        if (count > 0)
                        {
                            MessageBox.Show("Tài khoản đã tồn tại!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                    }
                    // Thêm tài khoản mới
                    string lenhThem = "INSERT INTO DangNhap (TaiKhoan, MatKhau) VALUES (@tk, @mk)";
                    using (SqlCommand cmdThem = new SqlCommand(lenhThem, KetNoi))// lenhthem, ketnoi duoc tao truc tiep khong phai tao thu cong nua
                    {
                        cmdThem.Parameters.AddWithValue("@tk", taiKhoan);
                        cmdThem.Parameters.AddWithValue("@mk", matKhau);
                        cmdThem.ExecuteNonQuery();
                        MessageBox.Show("Đăng ký tài khoản thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        this.Close(); // Nếu muốn quay lại form đăng nhập
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
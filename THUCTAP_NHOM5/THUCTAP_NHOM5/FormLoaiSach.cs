using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class FormLoaiSach : Form
    {
        string connectionString = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";

        public FormLoaiSach()
        {
            InitializeComponent();
        }

        private void FormLoaiSach_Load(object sender, EventArgs e)
        {
            HienThi();
        }

        void HienThi()
        {
            dataGridViewLS.Rows.Clear();
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = "SELECT MaLoaiSach, TenLoaiSach, ViTriKe, NgayTao, TrangThai FROM LoaiSach";
                SqlCommand cmd = new SqlCommand(query, conn);
                conn.Open();
                SqlDataReader reader = cmd.ExecuteReader();
                while (reader.Read())
                {
                    dataGridViewLS.Rows.Add(reader["MaLoaiSach"], reader["TenLoaiSach"], reader["ViTriKe"], reader["NgayTao"], reader["TrangThai"]);
                }
            }
        }
        private void Them_Click_1(object sender, EventArgs e)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = @"INSERT INTO LoaiSach (TenLoaiSach, ViTriKe, NgayTao, TrangThai)
                                 VALUES (@TenLoaiSach, @ViTriKe, @NgayTao, @TrangThai)";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@TenLoaiSach", txtTenLoaiSach.Text);
                cmd.Parameters.AddWithValue("@ViTriKe", txtViTriKe.Text);
                cmd.Parameters.AddWithValue("@NgayTao", txtNgayTao.Text);
                cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                conn.Open();
                cmd.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Sua_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewLS.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = @"UPDATE LoaiSach SET TenLoaiSach = @TenLoaiSach, ViTriKe = @ViTriKe, NgayTao = @NgayTao, TrangThai = @TrangThai
                                 WHERE MaLoaiSach = @MaLoaiSach";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@MaLoaiSach", dataGridViewLS.CurrentRow.Cells[0].Value.ToString());
                cmd.Parameters.AddWithValue("@TenLoaiSach", txtTenLoaiSach.Text);//Parameters.AddWithValue(...): thêm một tham số vào câu lệnh SQL.
                cmd.Parameters.AddWithValue("@ViTriKe", txtViTriKe.Text);
                cmd.Parameters.AddWithValue("@NgayTao", txtNgayTao.Text);
                cmd.Parameters.AddWithValue("@TrangThai", txtTrangThai.Text);
                conn.Open();
                cmd.ExecuteNonQuery();
            }
            HienThi();
        }

        private void Xoa_Click_1(object sender, EventArgs e)
        {
            if (dataGridViewLS.CurrentRow == null) return;

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string query = "DELETE FROM LoaiSach WHERE MaLoaiSach = @MaLoaiSach";
                SqlCommand cmd = new SqlCommand(query, conn);
                cmd.Parameters.AddWithValue("@MaLoaiSach", dataGridViewLS.CurrentRow.Cells[0].Value.ToString());
                conn.Open();
                cmd.ExecuteNonQuery();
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

        private void dataGridViewLS_CellClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (dataGridViewLS.CurrentRow != null)
            {
                txtTenLoaiSach.Text = dataGridViewLS.CurrentRow.Cells[1].Value.ToString();
                txtViTriKe.Text = dataGridViewLS.CurrentRow.Cells[2].Value.ToString();
                txtNgayTao.Text = dataGridViewLS.CurrentRow.Cells[3].Value.ToString();
                txtTrangThai.Text = dataGridViewLS.CurrentRow.Cells[4].Value.ToString();
            }
        }

        private void tableLayoutPanel1_Paint(object sender, PaintEventArgs e)
        {

        }

       
    }
}
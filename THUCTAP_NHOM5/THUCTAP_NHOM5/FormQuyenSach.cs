using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class FormQuyenSach : Form
    {
        public FormQuyenSach()
        {
            InitializeComponent();
        }

        string Nguon = @"Data Source=DESKTOP-Q39RSO5\TIEU;Initial Catalog=ChuongTrinh;Integrated Security=True";
        string Lenh = "";
        SqlConnection KetNoi;
        SqlCommand ThucHien;
        SqlDataReader Doc;
        int IDMaNXB;
        int IDMaLS;

        private void Them_Click(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"INSERT INTO QuyenSach
                     (TenSach, TacGia, MaNXB, MaLoaiSach, NamXB, LanXB, SoLuong, NoiDungTomTat)
                     VALUES (@TenSach,@TacGia,@MaNXB,@MaLoaiSach,@NamXB,@LanXB,@SoLuong,@NoiDungTomTat)";
            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.Add("@TenSach", SqlDbType.NVarChar).Value = txtTenSach.Text;
            ThucHien.Parameters.Add("@TacGia", SqlDbType.NVarChar).Value = txtTenTacGia.Text;
            ThucHien.Parameters.Add("@MaNXB", SqlDbType.Int).Value = IDMaNXB;
            ThucHien.Parameters.Add("@MaLoaiSach", SqlDbType.Int).Value = IDMaLS;
            ThucHien.Parameters.Add("@NamXB", SqlDbType.Int).Value = txtNamXB.Text;
            ThucHien.Parameters.Add("@LanXB", SqlDbType.Int).Value = txtLanXB.Text;
            ThucHien.Parameters.Add("@SoLuong", SqlDbType.Int).Value = txtSoLuong.Text;
            ThucHien.Parameters.Add("@NoiDungTomTat", SqlDbType.NVarChar).Value = txtNoiDungTomTat.Text;

            try
            {
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi thêm sách: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
            }

            HienThi();
        }

        void HienThi()
        {
            dataGridViewQS.Rows.Clear();
            dataGridViewQS.Columns.Clear();

            dataGridViewQS.Columns.Add("MaSach", "Mã Sách");
            dataGridViewQS.Columns.Add("TenSach", "Tên Sách");
            dataGridViewQS.Columns.Add("TacGia", "Tác Giả");
            dataGridViewQS.Columns.Add("MaNXB", "Mã NXB");
            dataGridViewQS.Columns.Add("MaLoaiSach", "Mã Loại Sách");
            dataGridViewQS.Columns.Add("NamXB", "Năm XB");
            dataGridViewQS.Columns.Add("LanXB", "Lần XB");
            dataGridViewQS.Columns.Add("SoLuong", "Số Lượng");
            dataGridViewQS.Columns.Add("NoiDungTomTat", "Nội Dung Tóm Tắt");
            dataGridViewQS.Columns.Add("TenLoaiSach", "Tên Loại Sách");
            dataGridViewQS.Columns.Add("TenNXB", "Tên NXB");

            KetNoi = new SqlConnection(Nguon);
            Lenh = @"SELECT QuyenSach.MaSach, QuyenSach.TenSach, QuyenSach.TacGia, QuyenSach.MaNXB, QuyenSach.MaLoaiSach, QuyenSach.NamXB, QuyenSach.LanXB, QuyenSach.SoLuong, QuyenSach.NoiDungTomTat, LoaiSach.TenLoaiSach, NhaXuatBan.TenNXB
                     FROM QuyenSach
                     INNER JOIN LoaiSach ON QuyenSach.MaLoaiSach = LoaiSach.MaLoaiSach
                     INNER JOIN NhaXuatBan ON QuyenSach.MaNXB = NhaXuatBan.MaNXB";

            ThucHien = new SqlCommand(Lenh, KetNoi);

            try
            {
                KetNoi.Open();
                Doc = ThucHien.ExecuteReader();
                while (Doc.Read())
                {
                    dataGridViewQS.Rows.Add(
                        Doc[0], Doc[1], Doc[2], Doc[3], Doc[4],
                        Doc[5], Doc[6], Doc[7], Doc[8], Doc[9], Doc[10]
                    );
                }
                Doc.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi hiển thị: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
            }
        }

        private void FormQuyenSach_Load(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            KetNoi.Open();

            Lenh = @"SELECT TenLoaiSach FROM LoaiSach";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaLoaiSach.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            Lenh = @"SELECT TenNXB FROM NhaXuatBan";
            ThucHien = new SqlCommand(Lenh, KetNoi);
            Doc = ThucHien.ExecuteReader();
            while (Doc.Read())
            {
                cbMaNXB.Items.Add(Doc[0].ToString());
            }
            Doc.Close();

            KetNoi.Close();
            HienThi();
        }

        private void cbMaNXB_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaNXB FROM NhaXuatBan WHERE TenNXB = @Ten";
            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaNXB.Text;

            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label10.Text = "ID NXB: " + Doc[0].ToString();
                IDMaNXB = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();
        }

        private void cbMaLoaiSach_SelectedIndexChanged(object sender, EventArgs e)
        {
            string Lenh = @"SELECT MaLoaiSach FROM LoaiSach WHERE TenLoaiSach = @Ten";
            KetNoi = new SqlConnection(Nguon);
            SqlCommand ThucHien = new SqlCommand(Lenh, KetNoi);
            ThucHien.Parameters.Add("@Ten", SqlDbType.NVarChar).Value = cbMaLoaiSach.Text;

            KetNoi.Open();
            SqlDataReader Doc = ThucHien.ExecuteReader();
            if (Doc.Read())
            {
                label11.Text = "ID Loại Sách: " + Doc[0].ToString();
                IDMaLS = (int)Doc[0];
            }
            Doc.Close();
            KetNoi.Close();
        }

        private void Sua_Click(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"UPDATE QuyenSach
                     SET TenSach = @TenSach, TacGia = @TacGia, MaNXB = @MaNXB, MaLoaiSach = @MaLoaiSach, NamXB = @NamXB, LanXB = @LanXB, SoLuong = @SoLuong, NoiDungTomTat = @NoiDungTomTat
                     WHERE MaSach = @Original_MaSach";

            ThucHien = new SqlCommand(Lenh, KetNoi);

            ThucHien.Parameters.AddWithValue("@TenSach", txtTenSach.Text);
            ThucHien.Parameters.AddWithValue("@TacGia", txtTenTacGia.Text);
            ThucHien.Parameters.AddWithValue("@MaNXB", IDMaNXB);
            ThucHien.Parameters.AddWithValue("@MaLoaiSach", IDMaLS);
            ThucHien.Parameters.AddWithValue("@NamXB", int.Parse(txtNamXB.Text));
            ThucHien.Parameters.AddWithValue("@LanXB", int.Parse(txtLanXB.Text));
            ThucHien.Parameters.AddWithValue("@SoLuong", int.Parse(txtSoLuong.Text));
            ThucHien.Parameters.AddWithValue("@NoiDungTomTat", txtNoiDungTomTat.Text);

            string maSach = dataGridViewQS.CurrentRow.Cells[0].Value.ToString();
            ThucHien.Parameters.AddWithValue("@Original_MaSach", maSach);

            try
            {
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi sửa sách: " + ex.Message);
            }
            finally
            {
                KetNoi.Close();
            }

            HienThi();
        }

        private void dataGridViewQS_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && dataGridViewQS.Rows[e.RowIndex].Cells[0].Value != null)
            {
                txtTenSach.Text = dataGridViewQS.Rows[e.RowIndex].Cells[1].Value.ToString();
                txtTenTacGia.Text = dataGridViewQS.Rows[e.RowIndex].Cells[2].Value.ToString();
                cbMaNXB.Text = dataGridViewQS.Rows[e.RowIndex].Cells[10].Value.ToString();
                cbMaLoaiSach.Text = dataGridViewQS.Rows[e.RowIndex].Cells[9].Value.ToString();
                txtNamXB.Text = dataGridViewQS.Rows[e.RowIndex].Cells[5].Value.ToString();
                txtLanXB.Text = dataGridViewQS.Rows[e.RowIndex].Cells[6].Value.ToString();
                txtSoLuong.Text = dataGridViewQS.Rows[e.RowIndex].Cells[7].Value.ToString();
                txtNoiDungTomTat.Text = dataGridViewQS.Rows[e.RowIndex].Cells[8].Value.ToString();
            }
        }

        private void Xoa_Click(object sender, EventArgs e)
        {
            KetNoi = new SqlConnection(Nguon);
            Lenh = @"DELETE FROM QuyenSach WHERE MaSach = @Original_MaSach";

            ThucHien = new SqlCommand(Lenh, KetNoi);
            string maSach = dataGridViewQS.CurrentRow.Cells[0].Value.ToString();
            ThucHien.Parameters.AddWithValue("@Original_MaSach", maSach);

            try
            {
                KetNoi.Open();
                ThucHien.ExecuteNonQuery();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi xóa sách: " + ex.Message);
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
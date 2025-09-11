using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace THUCTAP_NHOM5
{
    public partial class FormChuongTrinh : Form
    {
        public FormChuongTrinh()
        {
            InitializeComponent();
        }


        private void đăngXuấtToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DialogResult dn = MessageBox.Show("Bạn có chắc muốn đăng xuất?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (dn == DialogResult.Yes)
            {
                DangNhap DN = new DangNhap();
                DN.ShowDialog();// Form2 mở ra, Form1 bị "khóa" cho đến khi Form2 đóng
                DN.Hide();
            }
           
        }

        private void thoátToolStripMenuItem_Click(object sender, EventArgs e)
        {

            DialogResult result = MessageBox.Show("Bạn có chắc muốn thoát?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.Yes)
            {
                Application.Exit();
            }

        }

        private void loạiSáchToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormLoaiSach LS = new FormLoaiSach();
            LS.MdiParent = this;
            LS.WindowState = FormWindowState.Maximized;
            LS.Show();
        }

        private void nhàXuấtBảnToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormNXB NXB = new FormNXB();
            NXB.MdiParent = this;
            NXB.WindowState = FormWindowState.Maximized;
            NXB.Show();
        }

        private void độcGiảToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormDocGia DG = new FormDocGia();
            DG.MdiParent = this;
            DG.WindowState = FormWindowState.Maximized;
            DG.Show();
        }

        private void nhânViênToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormNhanVien NV = new FormNhanVien();
            NV.MdiParent = this;
            NV.WindowState = FormWindowState.Maximized;
            NV.Show();
        }

        private void quyểnSáchToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormQuyenSach QS = new FormQuyenSach();
            QS.MdiParent = this;
            QS.WindowState = FormWindowState.Maximized;
            QS.Show();
        }

        private void phạtToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormPhat P = new FormPhat();
            P.MdiParent = this;
            P.WindowState = FormWindowState.Maximized;
            P.Show();
        }

        private void mượnSáchToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormMuonSach MS = new FormMuonSach();
            MS.MdiParent = this;
            MS.WindowState = FormWindowState.Maximized;
            MS.Show();
        }

        private void chiTiếtPhiếuMượnToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormChiTietPhieuPhat CT = new FormChiTietPhieuPhat();
            CT.MdiParent = this;
            CT.WindowState = FormWindowState.Maximized;
            CT.Show();
        }

        private void trảSáchToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormTraSach TS = new FormTraSach();
            TS.MdiParent = this;
            TS.WindowState = FormWindowState.Maximized;
            TS.Show();
        }


        private void hệThốngToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void trangChủToolStripMenuItem_Click(object sender, EventArgs e)
        {
            
            
        }

        private void FormChuongTrinh_Load(object sender, EventArgs e)
        {
            this.IsMdiContainer = true;
            this.FormBorderStyle = FormBorderStyle.None;
            this.ControlBox = false;
            this.Text = string.Empty;

        }

    }
}

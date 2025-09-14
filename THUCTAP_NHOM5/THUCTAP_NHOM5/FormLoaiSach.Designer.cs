namespace THUCTAP_NHOM5
{
    partial class FormLoaiSach
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.tableLayoutPanel2 = new System.Windows.Forms.TableLayoutPanel();
            this.Them = new System.Windows.Forms.Button();
            this.Sua = new System.Windows.Forms.Button();
            this.Xoa = new System.Windows.Forms.Button();
            this.Thoat = new System.Windows.Forms.Button();
            this.txtTrangThai = new System.Windows.Forms.TextBox();
            this.txtNgayTao = new System.Windows.Forms.TextBox();
            this.txtViTriKe = new System.Windows.Forms.TextBox();
            this.txtTenLoaiSach = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.tableLayoutPanel1 = new System.Windows.Forms.TableLayoutPanel();
            this.dataGridViewLS = new System.Windows.Forms.DataGridView();
            this.MaLoaiSach = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TenLoaiSach = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ViTriKe = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.NgayTao = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TrangThai = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.xuatexcel = new System.Windows.Forms.Button();
            this.tableLayoutPanel2.SuspendLayout();
            this.tableLayoutPanel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewLS)).BeginInit();
            this.SuspendLayout();
            // 
            // tableLayoutPanel2
            // 
            this.tableLayoutPanel2.ColumnCount = 4;
            this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel2.Controls.Add(this.Them, 0, 0);
            this.tableLayoutPanel2.Controls.Add(this.Sua, 1, 0);
            this.tableLayoutPanel2.Controls.Add(this.Xoa, 2, 0);
            this.tableLayoutPanel2.Controls.Add(this.Thoat, 3, 0);
            this.tableLayoutPanel2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tableLayoutPanel2.Location = new System.Drawing.Point(342, 243);
            this.tableLayoutPanel2.Name = "tableLayoutPanel2";
            this.tableLayoutPanel2.RowCount = 1;
            this.tableLayoutPanel2.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tableLayoutPanel2.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 39F));
            this.tableLayoutPanel2.Size = new System.Drawing.Size(675, 39);
            this.tableLayoutPanel2.TabIndex = 11;
            // 
            // Them
            // 
            this.Them.BackColor = System.Drawing.Color.Transparent;
            this.Them.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Zoom;
            this.Them.Dock = System.Windows.Forms.DockStyle.Fill;
            this.Them.Font = new System.Drawing.Font("Times New Roman", 13.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Them.Location = new System.Drawing.Point(3, 3);
            this.Them.Name = "Them";
            this.Them.Size = new System.Drawing.Size(162, 33);
            this.Them.TabIndex = 0;
            this.Them.Text = "Thêm";
            this.Them.UseVisualStyleBackColor = false;
            this.Them.Click += new System.EventHandler(this.Them_Click_1);
            // 
            // Sua
            // 
            this.Sua.BackColor = System.Drawing.Color.Transparent;
            this.Sua.Dock = System.Windows.Forms.DockStyle.Fill;
            this.Sua.Font = new System.Drawing.Font("Times New Roman", 13.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Sua.Location = new System.Drawing.Point(171, 3);
            this.Sua.Name = "Sua";
            this.Sua.Size = new System.Drawing.Size(162, 33);
            this.Sua.TabIndex = 1;
            this.Sua.Text = "Sửa";
            this.Sua.UseVisualStyleBackColor = false;
            this.Sua.Click += new System.EventHandler(this.Sua_Click_1);
            // 
            // Xoa
            // 
            this.Xoa.BackColor = System.Drawing.Color.Transparent;
            this.Xoa.Dock = System.Windows.Forms.DockStyle.Fill;
            this.Xoa.Font = new System.Drawing.Font("Times New Roman", 13.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Xoa.Location = new System.Drawing.Point(339, 3);
            this.Xoa.Name = "Xoa";
            this.Xoa.Size = new System.Drawing.Size(162, 33);
            this.Xoa.TabIndex = 2;
            this.Xoa.Text = "Xoá";
            this.Xoa.UseVisualStyleBackColor = false;
            this.Xoa.Click += new System.EventHandler(this.Xoa_Click_1);
            // 
            // Thoat
            // 
            this.Thoat.BackColor = System.Drawing.Color.Transparent;
            this.Thoat.Dock = System.Windows.Forms.DockStyle.Fill;
            this.Thoat.Font = new System.Drawing.Font("Times New Roman", 13.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Thoat.Location = new System.Drawing.Point(507, 3);
            this.Thoat.Name = "Thoat";
            this.Thoat.Size = new System.Drawing.Size(165, 33);
            this.Thoat.TabIndex = 3;
            this.Thoat.Text = "Thoát";
            this.Thoat.UseVisualStyleBackColor = false;
            this.Thoat.Click += new System.EventHandler(this.Thoat_Click_1);
            // 
            // txtTrangThai
            // 
            this.txtTrangThai.Dock = System.Windows.Forms.DockStyle.Fill;
            this.txtTrangThai.Location = new System.Drawing.Point(342, 198);
            this.txtTrangThai.Name = "txtTrangThai";
            this.txtTrangThai.Size = new System.Drawing.Size(675, 34);
            this.txtTrangThai.TabIndex = 10;
            this.txtTrangThai.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // txtNgayTao
            // 
            this.txtNgayTao.Dock = System.Windows.Forms.DockStyle.Fill;
            this.txtNgayTao.Location = new System.Drawing.Point(342, 153);
            this.txtNgayTao.Name = "txtNgayTao";
            this.txtNgayTao.Size = new System.Drawing.Size(675, 34);
            this.txtNgayTao.TabIndex = 9;
            this.txtNgayTao.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // txtViTriKe
            // 
            this.txtViTriKe.Dock = System.Windows.Forms.DockStyle.Fill;
            this.txtViTriKe.Location = new System.Drawing.Point(342, 108);
            this.txtViTriKe.Name = "txtViTriKe";
            this.txtViTriKe.Size = new System.Drawing.Size(675, 34);
            this.txtViTriKe.TabIndex = 8;
            this.txtViTriKe.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // txtTenLoaiSach
            // 
            this.txtTenLoaiSach.Dock = System.Windows.Forms.DockStyle.Fill;
            this.txtTenLoaiSach.Location = new System.Drawing.Point(342, 63);
            this.txtTenLoaiSach.Name = "txtTenLoaiSach";
            this.txtTenLoaiSach.Size = new System.Drawing.Size(675, 34);
            this.txtTenLoaiSach.TabIndex = 7;
            this.txtTenLoaiSach.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Dock = System.Windows.Forms.DockStyle.Fill;
            this.label6.Font = new System.Drawing.Font("Times New Roman", 16.2F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(59, 195);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(277, 45);
            this.label6.TabIndex = 5;
            this.label6.Text = "Trạng Thái:";
            this.label6.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Dock = System.Windows.Forms.DockStyle.Fill;
            this.label5.Font = new System.Drawing.Font("Times New Roman", 16.2F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(59, 150);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(277, 45);
            this.label5.TabIndex = 4;
            this.label5.Text = "Ngày Tạo:";
            this.label5.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Dock = System.Windows.Forms.DockStyle.Fill;
            this.label4.Font = new System.Drawing.Font("Times New Roman", 16.2F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(59, 105);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(277, 45);
            this.label4.TabIndex = 3;
            this.label4.Text = "Vị Trí Kệ:";
            this.label4.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.label3.Font = new System.Drawing.Font("Times New Roman", 16.2F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(59, 60);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(277, 45);
            this.label3.TabIndex = 2;
            this.label3.Text = "Tên Loại Sách:";
            this.label3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.label1.ForeColor = System.Drawing.SystemColors.InfoText;
            this.label1.Location = new System.Drawing.Point(342, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(675, 60);
            this.label1.TabIndex = 0;
            this.label1.Text = "Thông Tin Loại Sách";
            this.label1.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // tableLayoutPanel1
            // 
            this.tableLayoutPanel1.ColumnCount = 4;
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 5F));
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 60F));
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 10F));
            this.tableLayoutPanel1.Controls.Add(this.label3, 1, 1);
            this.tableLayoutPanel1.Controls.Add(this.label4, 1, 2);
            this.tableLayoutPanel1.Controls.Add(this.label5, 1, 3);
            this.tableLayoutPanel1.Controls.Add(this.label6, 1, 4);
            this.tableLayoutPanel1.Controls.Add(this.txtTenLoaiSach, 2, 1);
            this.tableLayoutPanel1.Controls.Add(this.txtViTriKe, 2, 2);
            this.tableLayoutPanel1.Controls.Add(this.txtNgayTao, 2, 3);
            this.tableLayoutPanel1.Controls.Add(this.txtTrangThai, 2, 4);
            this.tableLayoutPanel1.Controls.Add(this.tableLayoutPanel2, 2, 5);
            this.tableLayoutPanel1.Controls.Add(this.dataGridViewLS, 0, 6);
            this.tableLayoutPanel1.Controls.Add(this.label1, 2, 0);
            this.tableLayoutPanel1.Controls.Add(this.xuatexcel, 3, 5);
            this.tableLayoutPanel1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tableLayoutPanel1.Font = new System.Drawing.Font("Times New Roman", 13.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tableLayoutPanel1.Location = new System.Drawing.Point(0, 0);
            this.tableLayoutPanel1.Name = "tableLayoutPanel1";
            this.tableLayoutPanel1.RowCount = 7;
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 60F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 45F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 45F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 45F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 45F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 45F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 45F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tableLayoutPanel1.Size = new System.Drawing.Size(1135, 758);
            this.tableLayoutPanel1.TabIndex = 0;
            // 
            // dataGridViewLS
            // 
            this.dataGridViewLS.AllowUserToAddRows = false;
            this.dataGridViewLS.AllowUserToDeleteRows = false;
            this.dataGridViewLS.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridViewLS.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.MaLoaiSach,
            this.TenLoaiSach,
            this.ViTriKe,
            this.NgayTao,
            this.TrangThai});
            this.tableLayoutPanel1.SetColumnSpan(this.dataGridViewLS, 4);
            this.dataGridViewLS.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dataGridViewLS.EnableHeadersVisualStyles = false;
            this.dataGridViewLS.Location = new System.Drawing.Point(3, 288);
            this.dataGridViewLS.Name = "dataGridViewLS";
            this.dataGridViewLS.ReadOnly = true;
            this.dataGridViewLS.RowHeadersWidth = 51;
            this.dataGridViewLS.RowTemplate.Height = 24;
            this.dataGridViewLS.Size = new System.Drawing.Size(1129, 467);
            this.dataGridViewLS.TabIndex = 12;
            this.dataGridViewLS.CellClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dataGridViewLS_CellClick_1);
            // 
            // MaLoaiSach
            // 
            this.MaLoaiSach.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.AllCells;
            this.MaLoaiSach.HeaderText = "Mã Loại Sách";
            this.MaLoaiSach.MinimumWidth = 6;
            this.MaLoaiSach.Name = "MaLoaiSach";
            this.MaLoaiSach.ReadOnly = true;
            this.MaLoaiSach.Width = 175;
            // 
            // TenLoaiSach
            // 
            this.TenLoaiSach.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.AllCells;
            this.TenLoaiSach.HeaderText = "Tên Loại Sách";
            this.TenLoaiSach.MinimumWidth = 6;
            this.TenLoaiSach.Name = "TenLoaiSach";
            this.TenLoaiSach.ReadOnly = true;
            this.TenLoaiSach.Width = 180;
            // 
            // ViTriKe
            // 
            this.ViTriKe.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.AllCells;
            this.ViTriKe.HeaderText = "Vị Trí Kệ";
            this.ViTriKe.MinimumWidth = 6;
            this.ViTriKe.Name = "ViTriKe";
            this.ViTriKe.ReadOnly = true;
            this.ViTriKe.Width = 130;
            // 
            // NgayTao
            // 
            this.NgayTao.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.AllCells;
            this.NgayTao.HeaderText = "Ngày tạo";
            this.NgayTao.MinimumWidth = 6;
            this.NgayTao.Name = "NgayTao";
            this.NgayTao.ReadOnly = true;
            this.NgayTao.Width = 128;
            // 
            // TrangThai
            // 
            this.TrangThai.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.AllCells;
            this.TrangThai.HeaderText = "Trạng Thái";
            this.TrangThai.MinimumWidth = 6;
            this.TrangThai.Name = "TrangThai";
            this.TrangThai.ReadOnly = true;
            this.TrangThai.Width = 145;
            // 
            // xuatexcel
            // 
            this.xuatexcel.Dock = System.Windows.Forms.DockStyle.Fill;
            this.xuatexcel.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.xuatexcel.Location = new System.Drawing.Point(1023, 243);
            this.xuatexcel.Name = "xuatexcel";
            this.xuatexcel.Size = new System.Drawing.Size(109, 39);
            this.xuatexcel.TabIndex = 13;
            this.xuatexcel.Text = "Xuất Excel";
            this.xuatexcel.UseVisualStyleBackColor = true;
            this.xuatexcel.Click += new System.EventHandler(this.xuatexcel_Click);
            // 
            // FormLoaiSach
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1135, 758);
            this.Controls.Add(this.tableLayoutPanel1);
            this.Name = "FormLoaiSach";
            this.ShowIcon = false;
            this.ShowInTaskbar = false;
            this.Text = "sach";
            this.Load += new System.EventHandler(this.FormLoaiSach_Load);
            this.tableLayoutPanel2.ResumeLayout(false);
            this.tableLayoutPanel1.ResumeLayout(false);
            this.tableLayoutPanel1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewLS)).EndInit();
            this.ResumeLayout(false);

        }


        #endregion
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox txtTenLoaiSach;
        private System.Windows.Forms.TextBox txtViTriKe;
        private System.Windows.Forms.TextBox txtNgayTao;
        private System.Windows.Forms.TextBox txtTrangThai;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel2;
        private System.Windows.Forms.Button Them;
        private System.Windows.Forms.Button Sua;
        private System.Windows.Forms.Button Xoa;
        private System.Windows.Forms.Button Thoat;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DataGridView dataGridViewLS;
        private System.Windows.Forms.DataGridViewTextBoxColumn MaLoaiSach;
        private System.Windows.Forms.DataGridViewTextBoxColumn TenLoaiSach;
        private System.Windows.Forms.DataGridViewTextBoxColumn ViTriKe;
        private System.Windows.Forms.DataGridViewTextBoxColumn NgayTao;
        private System.Windows.Forms.DataGridViewTextBoxColumn TrangThai;
        private System.Windows.Forms.Button xuatexcel;
    }
}
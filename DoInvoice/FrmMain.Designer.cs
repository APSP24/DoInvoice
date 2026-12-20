namespace DoInvoice
{
    partial class FrmMain
    {
        /// <summary>
        /// 必要なデザイナー変数です。
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// 使用中のリソースをすべてクリーンアップします。
        /// </summary>
        /// <param name="disposing">マネージ リソースが破棄される場合 true、破棄されない場合は false です。</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows フォーム デザイナーで生成されたコード

        /// <summary>
        /// デザイナー サポートに必要なメソッドです。このメソッドの内容を
        /// コード エディターで変更しないでください。
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMain));
            this.TxtPath = new System.Windows.Forms.TextBox();
            this.LblPath = new System.Windows.Forms.Label();
            this.BtnPdf = new System.Windows.Forms.Button();
            this.PrgBar = new System.Windows.Forms.ProgressBar();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // TxtPath
            // 
            this.TxtPath.AllowDrop = true;
            this.TxtPath.Location = new System.Drawing.Point(121, 8);
            this.TxtPath.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtPath.Name = "TxtPath";
            this.TxtPath.Size = new System.Drawing.Size(619, 23);
            this.TxtPath.TabIndex = 1;
            this.TxtPath.DragDrop += new System.Windows.Forms.DragEventHandler(this.TxtPath_DragDrop);
            this.TxtPath.DragEnter += new System.Windows.Forms.DragEventHandler(this.TxtPath_DragEnter);
            this.TxtPath.DoubleClick += new System.EventHandler(this.TxtPath_DoubleClick);
            // 
            // LblPath
            // 
            this.LblPath.AutoSize = true;
            this.LblPath.Font = new System.Drawing.Font("Segoe UI", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPath.Location = new System.Drawing.Point(12, 11);
            this.LblPath.Name = "LblPath";
            this.LblPath.Size = new System.Drawing.Size(96, 20);
            this.LblPath.TabIndex = 0;
            this.LblPath.Text = "Data filepath";
            // 
            // BtnPdf
            // 
            this.BtnPdf.Font = new System.Drawing.Font("Segoe UI", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPdf.Location = new System.Drawing.Point(600, 39);
            this.BtnPdf.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.BtnPdf.Name = "BtnPdf";
            this.BtnPdf.Size = new System.Drawing.Size(67, 50);
            this.BtnPdf.TabIndex = 3;
            this.BtnPdf.Text = "PDF";
            this.BtnPdf.UseVisualStyleBackColor = true;
            this.BtnPdf.Click += new System.EventHandler(this.BtnPdf_Click);
            // 
            // PrgBar
            // 
            this.PrgBar.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.PrgBar.Location = new System.Drawing.Point(0, 107);
            this.PrgBar.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.PrgBar.Name = "PrgBar";
            this.PrgBar.Size = new System.Drawing.Size(752, 14);
            this.PrgBar.TabIndex = 2;
            // 
            // BtnPrint
            // 
            this.BtnPrint.Font = new System.Drawing.Font("Segoe UI", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.Location = new System.Drawing.Point(673, 39);
            this.BtnPrint.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(67, 50);
            this.BtnPrint.TabIndex = 4;
            this.BtnPrint.Text = "Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // FrmMain
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(752, 121);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.PrgBar);
            this.Controls.Add(this.BtnPdf);
            this.Controls.Add(this.LblPath);
            this.Controls.Add(this.TxtPath);
            this.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.MaximizeBox = false;
            this.Name = "FrmMain";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "DoInvoice";
            this.Load += new System.EventHandler(this.FrmMain_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TextBox TxtPath;
        private System.Windows.Forms.Label LblPath;
        private System.Windows.Forms.Button BtnPdf;
        private System.Windows.Forms.ProgressBar PrgBar;
        private System.Windows.Forms.Button BtnPrint;
    }
}


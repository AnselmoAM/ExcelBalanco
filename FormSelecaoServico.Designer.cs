namespace ExcelBalanco
{
    partial class FormSelecaoServico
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
			this.cmbServicos = new System.Windows.Forms.ComboBox();
			this.btnConfirmar = new System.Windows.Forms.Button();
			this.lblStatus = new System.Windows.Forms.Label();
			this.SuspendLayout();
			// 
			// cmbServicos
			// 
			this.cmbServicos.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
			this.cmbServicos.FormattingEnabled = true;
			this.cmbServicos.Location = new System.Drawing.Point(11, 11);
			this.cmbServicos.Margin = new System.Windows.Forms.Padding(2);
			this.cmbServicos.Name = "cmbServicos";
			this.cmbServicos.Size = new System.Drawing.Size(426, 24);
			this.cmbServicos.TabIndex = 0;
			// 
			// btnConfirmar
			// 
			this.btnConfirmar.Location = new System.Drawing.Point(184, 39);
			this.btnConfirmar.Margin = new System.Windows.Forms.Padding(2);
			this.btnConfirmar.Name = "btnConfirmar";
			this.btnConfirmar.Size = new System.Drawing.Size(81, 25);
			this.btnConfirmar.TabIndex = 1;
			this.btnConfirmar.Text = "Confirma";
			this.btnConfirmar.UseVisualStyleBackColor = true;
			this.btnConfirmar.Click += new System.EventHandler(this.btnConfirmar_Click);
			// 
			// lblStatus
			// 
			this.lblStatus.Location = new System.Drawing.Point(8, 81);
			this.lblStatus.Name = "lblStatus";
			this.lblStatus.Size = new System.Drawing.Size(429, 25);
			this.lblStatus.TabIndex = 2;
			this.lblStatus.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
			// 
			// FormSelecaoServico
			// 
			this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.ClientSize = new System.Drawing.Size(452, 126);
			this.Controls.Add(this.lblStatus);
			this.Controls.Add(this.btnConfirmar);
			this.Controls.Add(this.cmbServicos);
			this.KeyPreview = true;
			this.Margin = new System.Windows.Forms.Padding(2);
			this.Name = "FormSelecaoServico";
			this.Text = "Escolha o serviço";
			this.Load += new System.EventHandler(this.FormSelecaoServico_Load);
			this.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FormSelecaoServico_KeyDown);
			this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.ComboBox cmbServicos;
        private System.Windows.Forms.Button btnConfirmar;
		private System.Windows.Forms.Label lblStatus;
	}
}
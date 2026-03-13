namespace ExcelBalanco
{
	partial class FormMapeamento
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
            this.splitContainer1 = new System.Windows.Forms.SplitContainer();
            this.dgvGenericos = new System.Windows.Forms.DataGridView();
            this.colDescricao = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colPreco = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colLinha = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.lblFiltrar = new System.Windows.Forms.Label();
            this.txtPesquisa = new System.Windows.Forms.TextBox();
            this.btnLimparItem = new System.Windows.Forms.Button();
            this.statusStrip1 = new System.Windows.Forms.StatusStrip();
            this.lblStatus = new System.Windows.Forms.ToolStripStatusLabel();
            this.lblItemAtivo = new System.Windows.Forms.Label();
            this.btnOrganizar = new System.Windows.Forms.Button();
            this.btnVincular = new System.Windows.Forms.Button();
            this.dgvDetalhes = new System.Windows.Forms.DataGridView();
            this.chkColuna = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.colDescription = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colCodigo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colEspecificacao = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colLinha2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.colValorUnitario = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).BeginInit();
            this.splitContainer1.Panel1.SuspendLayout();
            this.splitContainer1.Panel2.SuspendLayout();
            this.splitContainer1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvGenericos)).BeginInit();
            this.statusStrip1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvDetalhes)).BeginInit();
            this.SuspendLayout();
            // 
            // splitContainer1
            // 
            this.splitContainer1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.splitContainer1.Location = new System.Drawing.Point(0, 0);
            this.splitContainer1.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.splitContainer1.Name = "splitContainer1";
            // 
            // splitContainer1.Panel1
            // 
            this.splitContainer1.Panel1.Controls.Add(this.dgvGenericos);
            // 
            // splitContainer1.Panel2
            // 
            this.splitContainer1.Panel2.Controls.Add(this.lblFiltrar);
            this.splitContainer1.Panel2.Controls.Add(this.txtPesquisa);
            this.splitContainer1.Panel2.Controls.Add(this.btnLimparItem);
            this.splitContainer1.Panel2.Controls.Add(this.statusStrip1);
            this.splitContainer1.Panel2.Controls.Add(this.lblItemAtivo);
            this.splitContainer1.Panel2.Controls.Add(this.btnOrganizar);
            this.splitContainer1.Panel2.Controls.Add(this.btnVincular);
            this.splitContainer1.Panel2.Controls.Add(this.dgvDetalhes);
            this.splitContainer1.Size = new System.Drawing.Size(1924, 414);
            this.splitContainer1.SplitterDistance = 831;
            this.splitContainer1.SplitterWidth = 6;
            this.splitContainer1.TabIndex = 0;
            // 
            // dgvGenericos
            // 
            this.dgvGenericos.AllowUserToAddRows = false;
            this.dgvGenericos.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.dgvGenericos.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvGenericos.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvGenericos.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.colDescricao,
            this.colPreco,
            this.colLinha});
            this.dgvGenericos.Location = new System.Drawing.Point(18, 89);
            this.dgvGenericos.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.dgvGenericos.Name = "dgvGenericos";
            this.dgvGenericos.ReadOnly = true;
            this.dgvGenericos.RowHeadersWidth = 62;
            this.dgvGenericos.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvGenericos.Size = new System.Drawing.Size(837, 257);
            this.dgvGenericos.TabIndex = 0;
            this.dgvGenericos.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvGenericos_CellContentClick);
            this.dgvGenericos.SelectionChanged += new System.EventHandler(this.dgvGenericos_SelectionChanged);
            // 
            // colDescricao
            // 
            this.colDescricao.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.colDescricao.DataPropertyName = "Descricao";
            this.colDescricao.FillWeight = 101.5228F;
            this.colDescricao.HeaderText = "Descrição";
            this.colDescricao.MinimumWidth = 8;
            this.colDescricao.Name = "colDescricao";
            this.colDescricao.ReadOnly = true;
            // 
            // colPreco
            // 
            this.colPreco.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.None;
            this.colPreco.DataPropertyName = "Preco";
            this.colPreco.FillWeight = 98.47716F;
            this.colPreco.HeaderText = "Preço";
            this.colPreco.MinimumWidth = 8;
            this.colPreco.Name = "colPreco";
            this.colPreco.ReadOnly = true;
            this.colPreco.Width = 60;
            // 
            // colLinha
            // 
            this.colLinha.HeaderText = "Linha";
            this.colLinha.MinimumWidth = 8;
            this.colLinha.Name = "colLinha";
            this.colLinha.ReadOnly = true;
            this.colLinha.Visible = false;
            // 
            // lblFiltrar
            // 
            this.lblFiltrar.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFiltrar.Location = new System.Drawing.Point(780, 49);
            this.lblFiltrar.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblFiltrar.Name = "lblFiltrar";
            this.lblFiltrar.Size = new System.Drawing.Size(72, 35);
            this.lblFiltrar.TabIndex = 8;
            this.lblFiltrar.Text = "Filtrar:";
            this.lblFiltrar.TextAlign = System.Drawing.ContentAlignment.BottomLeft;
            // 
            // txtPesquisa
            // 
            this.txtPesquisa.Location = new System.Drawing.Point(856, 54);
            this.txtPesquisa.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.txtPesquisa.Name = "txtPesquisa";
            this.txtPesquisa.Size = new System.Drawing.Size(271, 26);
            this.txtPesquisa.TabIndex = 7;
            this.txtPesquisa.TextChanged += new System.EventHandler(this.txtPesquisa_TextChanged);
            // 
            // btnLimparItem
            // 
            this.btnLimparItem.Location = new System.Drawing.Point(14, 190);
            this.btnLimparItem.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.btnLimparItem.Name = "btnLimparItem";
            this.btnLimparItem.Size = new System.Drawing.Size(112, 35);
            this.btnLimparItem.TabIndex = 6;
            this.btnLimparItem.Text = "Limpar Item";
            this.btnLimparItem.UseVisualStyleBackColor = true;
            this.btnLimparItem.Click += new System.EventHandler(this.btnLimparItem_Click);
            // 
            // statusStrip1
            // 
            this.statusStrip1.ImageScalingSize = new System.Drawing.Size(24, 24);
            this.statusStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.lblStatus});
            this.statusStrip1.Location = new System.Drawing.Point(0, 382);
            this.statusStrip1.Name = "statusStrip1";
            this.statusStrip1.Padding = new System.Windows.Forms.Padding(2, 0, 21, 0);
            this.statusStrip1.Size = new System.Drawing.Size(1087, 32);
            this.statusStrip1.TabIndex = 4;
            this.statusStrip1.Text = "statusStrip1";
            // 
            // lblStatus
            // 
            this.lblStatus.Name = "lblStatus";
            this.lblStatus.Size = new System.Drawing.Size(156, 25);
            this.lblStatus.Text = "Pronto para iniciar";
            // 
            // lblItemAtivo
            // 
            this.lblItemAtivo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblItemAtivo.ForeColor = System.Drawing.SystemColors.Highlight;
            this.lblItemAtivo.Location = new System.Drawing.Point(144, 42);
            this.lblItemAtivo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblItemAtivo.Name = "lblItemAtivo";
            this.lblItemAtivo.Size = new System.Drawing.Size(364, 43);
            this.lblItemAtivo.TabIndex = 3;
            this.lblItemAtivo.Text = "Selecione um item à esquerda...";
            // 
            // btnOrganizar
            // 
            this.btnOrganizar.Location = new System.Drawing.Point(14, 311);
            this.btnOrganizar.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.btnOrganizar.Name = "btnOrganizar";
            this.btnOrganizar.Size = new System.Drawing.Size(112, 35);
            this.btnOrganizar.TabIndex = 2;
            this.btnOrganizar.Text = "Recalcular";
            this.btnOrganizar.UseVisualStyleBackColor = true;
            this.btnOrganizar.Click += new System.EventHandler(this.btnOrganizar_Click);
            // 
            // btnVincular
            // 
            this.btnVincular.Location = new System.Drawing.Point(14, 131);
            this.btnVincular.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.btnVincular.Name = "btnVincular";
            this.btnVincular.Size = new System.Drawing.Size(112, 35);
            this.btnVincular.TabIndex = 1;
            this.btnVincular.Text = "Vincular";
            this.btnVincular.UseVisualStyleBackColor = true;
            this.btnVincular.Click += new System.EventHandler(this.btnVincular_Click);
            // 
            // dgvDetalhes
            // 
            this.dgvDetalhes.AllowUserToAddRows = false;
            this.dgvDetalhes.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.dgvDetalhes.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvDetalhes.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvDetalhes.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.chkColuna,
            this.colDescription,
            this.colCodigo,
            this.colEspecificacao,
            this.colLinha2,
            this.colValorUnitario});
            this.dgvDetalhes.Location = new System.Drawing.Point(148, 89);
            this.dgvDetalhes.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.dgvDetalhes.Name = "dgvDetalhes";
            this.dgvDetalhes.RowHeadersWidth = 62;
            this.dgvDetalhes.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvDetalhes.Size = new System.Drawing.Size(920, 257);
            this.dgvDetalhes.TabIndex = 0;
            this.dgvDetalhes.CellFormatting += new System.Windows.Forms.DataGridViewCellFormattingEventHandler(this.dgvDetalhes_CellFormatting);
            this.dgvDetalhes.KeyDown += new System.Windows.Forms.KeyEventHandler(this.dgvDetalhes_KeyDown);
            // 
            // chkColuna
            // 
            this.chkColuna.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.None;
            this.chkColuna.DataPropertyName = "Selecionado";
            this.chkColuna.FalseValue = "false";
            this.chkColuna.FillWeight = 40F;
            this.chkColuna.HeaderText = "";
            this.chkColuna.MinimumWidth = 8;
            this.chkColuna.Name = "chkColuna";
            this.chkColuna.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.chkColuna.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.chkColuna.TrueValue = "true";
            this.chkColuna.Width = 50;
            // 
            // colDescription
            // 
            this.colDescription.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.None;
            this.colDescription.DataPropertyName = "Descricao";
            this.colDescription.FillWeight = 61.54822F;
            this.colDescription.HeaderText = "Descrição";
            this.colDescription.MinimumWidth = 8;
            this.colDescription.Name = "colDescription";
            this.colDescription.ReadOnly = true;
            this.colDescription.Width = 140;
            // 
            // colCodigo
            // 
            this.colCodigo.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.None;
            this.colCodigo.DataPropertyName = "Codigo";
            this.colCodigo.FillWeight = 61.54822F;
            this.colCodigo.HeaderText = "Código";
            this.colCodigo.MinimumWidth = 8;
            this.colCodigo.Name = "colCodigo";
            this.colCodigo.ReadOnly = true;
            this.colCodigo.Width = 90;
            // 
            // colEspecificacao
            // 
            this.colEspecificacao.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.colEspecificacao.DataPropertyName = "Especificação";
            this.colEspecificacao.FillWeight = 80F;
            this.colEspecificacao.HeaderText = "Especificação";
            this.colEspecificacao.MinimumWidth = 8;
            this.colEspecificacao.Name = "colEspecificacao";
            this.colEspecificacao.ReadOnly = true;
            // 
            // colLinha2
            // 
            this.colLinha2.HeaderText = "Linha2";
            this.colLinha2.MinimumWidth = 8;
            this.colLinha2.Name = "colLinha2";
            this.colLinha2.Visible = false;
            // 
            // colValorUnitario
            // 
            this.colValorUnitario.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.None;
            this.colValorUnitario.DataPropertyName = "ValorUnitario";
            this.colValorUnitario.FillWeight = 253.8071F;
            this.colValorUnitario.HeaderText = "Preço";
            this.colValorUnitario.MinimumWidth = 8;
            this.colValorUnitario.Name = "colValorUnitario";
            this.colValorUnitario.ReadOnly = true;
            this.colValorUnitario.Width = 60;
            // 
            // FormMapeamento
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 20F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1924, 414);
            this.Controls.Add(this.splitContainer1);
            this.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
            this.Name = "FormMapeamento";
            this.Text = "FormMapeamento";
            this.Load += new System.EventHandler(this.FormMapeamento_Load);
            this.splitContainer1.Panel1.ResumeLayout(false);
            this.splitContainer1.Panel2.ResumeLayout(false);
            this.splitContainer1.Panel2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).EndInit();
            this.splitContainer1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dgvGenericos)).EndInit();
            this.statusStrip1.ResumeLayout(false);
            this.statusStrip1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvDetalhes)).EndInit();
            this.ResumeLayout(false);

		}

		#endregion

		private System.Windows.Forms.SplitContainer splitContainer1;
		private System.Windows.Forms.DataGridView dgvGenericos;
		private System.Windows.Forms.Button btnVincular;
		private System.Windows.Forms.DataGridView dgvDetalhes;
		private System.Windows.Forms.Button btnOrganizar;
		private System.Windows.Forms.Label lblItemAtivo;
		private System.Windows.Forms.StatusStrip statusStrip1;
		private System.Windows.Forms.ToolStripStatusLabel lblStatus;
		private System.Windows.Forms.DataGridViewTextBoxColumn colDescricao;
		private System.Windows.Forms.DataGridViewTextBoxColumn colPreco;
		private System.Windows.Forms.DataGridViewTextBoxColumn colLinha;
		private System.Windows.Forms.Button btnLimparItem;
		private System.Windows.Forms.DataGridViewCheckBoxColumn chkColuna;
		private System.Windows.Forms.DataGridViewTextBoxColumn colDescription;
		private System.Windows.Forms.DataGridViewTextBoxColumn colCodigo;
		private System.Windows.Forms.DataGridViewTextBoxColumn colEspecificacao;
		private System.Windows.Forms.DataGridViewTextBoxColumn colLinha2;
		private System.Windows.Forms.DataGridViewTextBoxColumn colValorUnitario;
		private System.Windows.Forms.TextBox txtPesquisa;
		private System.Windows.Forms.Label lblFiltrar;
	}
}
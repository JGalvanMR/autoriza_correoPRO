namespace autoriza_correo
{
    partial class Form1
    {
        /// <summary>
        /// Variable del diseñador requerida.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Limpiar los recursos que se estén utilizando.
        /// </summary>
        /// <param name="disposing">true si los recursos administrados se deben eliminar; false en caso contrario, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Código generado por el Diseñador de Windows Forms

        /// <summary>
        /// Método necesario para admitir el Diseñador. No se puede modificar
        /// el contenido del método con el editor de código.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            this.dataGridView1 = new System.Windows.Forms.DataGridView();
            this.numero_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.cveprov_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.nomprov_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.fecha_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tipo_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.aut_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.correo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.nombrecu_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.subtotal_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.iva_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.total_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.solicito_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.elaboro_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.obser_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.UsuLogin = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Fecha_Autoriza = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.id_equipo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.desc_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.pordesc_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.req_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.cfdi1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tipo1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.pago1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.direcciones = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.retiva_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.retisr_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.cedular_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.factura_oc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.liquidacion = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.button1 = new System.Windows.Forms.Button();
            this.printDocument1 = new System.Drawing.Printing.PrintDocument();
            this.timer1 = new System.Windows.Forms.Timer(this.components);
            this.btnVerificaPdf = new System.Windows.Forms.Button();
            this.btnGenerarPdf = new System.Windows.Forms.Button();
            this.dataGridView2 = new System.Windows.Forms.DataGridView();
            this.printDocument2 = new System.Drawing.Printing.PrintDocument();
            this.button2 = new System.Windows.Forms.Button();
            this.LblMsg = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView2)).BeginInit();
            this.SuspendLayout();
            // 
            // dataGridView1
            // 
            this.dataGridView1.AllowUserToAddRows = false;
            this.dataGridView1.AllowUserToDeleteRows = false;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridView1.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.dataGridView1.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridView1.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.numero_oc,
            this.cveprov_oc,
            this.nomprov_oc,
            this.fecha_oc,
            this.tipo_oc,
            this.aut_oc,
            this.correo,
            this.nombrecu_oc,
            this.subtotal_oc,
            this.iva_oc,
            this.total_oc,
            this.solicito_oc,
            this.elaboro_oc,
            this.obser_oc,
            this.UsuLogin,
            this.Fecha_Autoriza,
            this.id_equipo,
            this.desc_oc,
            this.pordesc_oc,
            this.req_oc,
            this.cfdi1,
            this.tipo1,
            this.pago1,
            this.direcciones,
            this.retiva_oc,
            this.retisr_oc,
            this.cedular_oc,
            this.factura_oc,
            this.liquidacion});
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.ControlText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.dataGridView1.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridView1.Location = new System.Drawing.Point(9, 122);
            this.dataGridView1.Margin = new System.Windows.Forms.Padding(2);
            this.dataGridView1.Name = "dataGridView1";
            this.dataGridView1.ReadOnly = true;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridView1.RowHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.dataGridView1.RowTemplate.Height = 24;
            this.dataGridView1.Size = new System.Drawing.Size(921, 512);
            this.dataGridView1.TabIndex = 0;
            // 
            // numero_oc
            // 
            this.numero_oc.HeaderText = "numero_oc";
            this.numero_oc.Name = "numero_oc";
            this.numero_oc.ReadOnly = true;
            // 
            // cveprov_oc
            // 
            this.cveprov_oc.HeaderText = "cveprov_oc";
            this.cveprov_oc.Name = "cveprov_oc";
            this.cveprov_oc.ReadOnly = true;
            // 
            // nomprov_oc
            // 
            this.nomprov_oc.HeaderText = "nomprov_oc";
            this.nomprov_oc.Name = "nomprov_oc";
            this.nomprov_oc.ReadOnly = true;
            // 
            // fecha_oc
            // 
            this.fecha_oc.HeaderText = "fecha_oc";
            this.fecha_oc.Name = "fecha_oc";
            this.fecha_oc.ReadOnly = true;
            // 
            // tipo_oc
            // 
            this.tipo_oc.HeaderText = "tipo_oc";
            this.tipo_oc.Name = "tipo_oc";
            this.tipo_oc.ReadOnly = true;
            // 
            // aut_oc
            // 
            this.aut_oc.HeaderText = "aut_oc";
            this.aut_oc.Name = "aut_oc";
            this.aut_oc.ReadOnly = true;
            // 
            // correo
            // 
            this.correo.HeaderText = "correo";
            this.correo.Name = "correo";
            this.correo.ReadOnly = true;
            // 
            // nombrecu_oc
            // 
            this.nombrecu_oc.HeaderText = "nombrecu_oc";
            this.nombrecu_oc.Name = "nombrecu_oc";
            this.nombrecu_oc.ReadOnly = true;
            // 
            // subtotal_oc
            // 
            this.subtotal_oc.HeaderText = "subtotal_oc";
            this.subtotal_oc.Name = "subtotal_oc";
            this.subtotal_oc.ReadOnly = true;
            // 
            // iva_oc
            // 
            this.iva_oc.HeaderText = "iva_oc";
            this.iva_oc.Name = "iva_oc";
            this.iva_oc.ReadOnly = true;
            // 
            // total_oc
            // 
            this.total_oc.HeaderText = "total_oc";
            this.total_oc.Name = "total_oc";
            this.total_oc.ReadOnly = true;
            // 
            // solicito_oc
            // 
            this.solicito_oc.HeaderText = "solicito_oc";
            this.solicito_oc.Name = "solicito_oc";
            this.solicito_oc.ReadOnly = true;
            // 
            // elaboro_oc
            // 
            this.elaboro_oc.HeaderText = "elaboro_oc";
            this.elaboro_oc.Name = "elaboro_oc";
            this.elaboro_oc.ReadOnly = true;
            // 
            // obser_oc
            // 
            this.obser_oc.HeaderText = "obser_oc";
            this.obser_oc.Name = "obser_oc";
            this.obser_oc.ReadOnly = true;
            // 
            // UsuLogin
            // 
            this.UsuLogin.HeaderText = "UsuLogin";
            this.UsuLogin.Name = "UsuLogin";
            this.UsuLogin.ReadOnly = true;
            // 
            // Fecha_Autoriza
            // 
            this.Fecha_Autoriza.HeaderText = "Fecha_Autoriza";
            this.Fecha_Autoriza.Name = "Fecha_Autoriza";
            this.Fecha_Autoriza.ReadOnly = true;
            // 
            // id_equipo
            // 
            this.id_equipo.HeaderText = "id_equipo";
            this.id_equipo.Name = "id_equipo";
            this.id_equipo.ReadOnly = true;
            // 
            // desc_oc
            // 
            this.desc_oc.HeaderText = "desc_oc";
            this.desc_oc.Name = "desc_oc";
            this.desc_oc.ReadOnly = true;
            // 
            // pordesc_oc
            // 
            this.pordesc_oc.HeaderText = "pordesc_oc";
            this.pordesc_oc.Name = "pordesc_oc";
            this.pordesc_oc.ReadOnly = true;
            // 
            // req_oc
            // 
            this.req_oc.HeaderText = "req_oc";
            this.req_oc.Name = "req_oc";
            this.req_oc.ReadOnly = true;
            // 
            // cfdi1
            // 
            this.cfdi1.HeaderText = "cfdi";
            this.cfdi1.Name = "cfdi1";
            this.cfdi1.ReadOnly = true;
            // 
            // tipo1
            // 
            this.tipo1.HeaderText = "tipo";
            this.tipo1.Name = "tipo1";
            this.tipo1.ReadOnly = true;
            // 
            // pago1
            // 
            this.pago1.HeaderText = "pago";
            this.pago1.Name = "pago1";
            this.pago1.ReadOnly = true;
            // 
            // direcciones
            // 
            this.direcciones.HeaderText = "direcciones";
            this.direcciones.Name = "direcciones";
            this.direcciones.ReadOnly = true;
            // 
            // retiva_oc
            // 
            this.retiva_oc.HeaderText = "Ret IVA";
            this.retiva_oc.Name = "retiva_oc";
            this.retiva_oc.ReadOnly = true;
            // 
            // retisr_oc
            // 
            this.retisr_oc.HeaderText = "Ret ISR";
            this.retisr_oc.Name = "retisr_oc";
            this.retisr_oc.ReadOnly = true;
            // 
            // cedular_oc
            // 
            this.cedular_oc.HeaderText = "Cedular";
            this.cedular_oc.Name = "cedular_oc";
            this.cedular_oc.ReadOnly = true;
            // 
            // factura_oc
            // 
            this.factura_oc.HeaderText = "Factura_OC";
            this.factura_oc.Name = "factura_oc";
            this.factura_oc.ReadOnly = true;
            // 
            // liquidacion
            // 
            this.liquidacion.HeaderText = "Liquidacion";
            this.liquidacion.Name = "liquidacion";
            this.liquidacion.ReadOnly = true;
            // 
            // button1
            // 
            this.button1.Location = new System.Drawing.Point(167, 34);
            this.button1.Margin = new System.Windows.Forms.Padding(2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(190, 46);
            this.button1.TabIndex = 1;
            this.button1.Text = "Enviar correos";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // printDocument1
            // 
            this.printDocument1.PrintPage += new System.Drawing.Printing.PrintPageEventHandler(this.printDocument1_PrintPage);
            // 
            // timer1
            // 
            this.timer1.Interval = 1000;
            this.timer1.Tick += new System.EventHandler(this.timer1_Tick);
            // 
            // btnVerificaPdf
            // 
            this.btnVerificaPdf.Location = new System.Drawing.Point(386, 34);
            this.btnVerificaPdf.Margin = new System.Windows.Forms.Padding(2);
            this.btnVerificaPdf.Name = "btnVerificaPdf";
            this.btnVerificaPdf.Size = new System.Drawing.Size(190, 46);
            this.btnVerificaPdf.TabIndex = 2;
            this.btnVerificaPdf.Text = "Verificar OC en Servidor";
            this.btnVerificaPdf.UseVisualStyleBackColor = true;
            this.btnVerificaPdf.Click += new System.EventHandler(this.btnVerificaPdf_Click);
            // 
            // btnGenerarPdf
            // 
            this.btnGenerarPdf.Location = new System.Drawing.Point(580, 34);
            this.btnGenerarPdf.Margin = new System.Windows.Forms.Padding(2);
            this.btnGenerarPdf.Name = "btnGenerarPdf";
            this.btnGenerarPdf.Size = new System.Drawing.Size(190, 46);
            this.btnGenerarPdf.TabIndex = 3;
            this.btnGenerarPdf.Text = "Generar OC Servidor";
            this.btnGenerarPdf.UseVisualStyleBackColor = true;
            this.btnGenerarPdf.Click += new System.EventHandler(this.btnGenerarPdf_Click);
            // 
            // dataGridView2
            // 
            this.dataGridView2.AllowUserToAddRows = false;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle4.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle4.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle4.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridView2.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle4;
            this.dataGridView2.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.ControlText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.dataGridView2.DefaultCellStyle = dataGridViewCellStyle5;
            this.dataGridView2.Location = new System.Drawing.Point(934, 121);
            this.dataGridView2.Margin = new System.Windows.Forms.Padding(2);
            this.dataGridView2.Name = "dataGridView2";
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridView2.RowHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.dataGridView2.RowTemplate.Height = 24;
            this.dataGridView2.Size = new System.Drawing.Size(307, 512);
            this.dataGridView2.TabIndex = 4;
            // 
            // printDocument2
            // 
            this.printDocument2.PrintPage += new System.Drawing.Printing.PrintPageEventHandler(this.printDocument2_PrintPage);
            // 
            // button2
            // 
            this.button2.Location = new System.Drawing.Point(900, 60);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(75, 23);
            this.button2.TabIndex = 5;
            this.button2.Text = "Ajustes";
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // LblMsg
            // 
            this.LblMsg.ForeColor = System.Drawing.Color.Red;
            this.LblMsg.Location = new System.Drawing.Point(50, 98);
            this.LblMsg.Name = "LblMsg";
            this.LblMsg.Size = new System.Drawing.Size(880, 22);
            this.LblMsg.TabIndex = 6;
            this.LblMsg.Text = "Envia...";
            this.LblMsg.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1242, 644);
            this.Controls.Add(this.LblMsg);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.dataGridView2);
            this.Controls.Add(this.btnGenerarPdf);
            this.Controls.Add(this.btnVerificaPdf);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.dataGridView1);
            this.Margin = new System.Windows.Forms.Padding(2);
            this.Name = "Form1";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Form1";
            this.Load += new System.EventHandler(this.Form1_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView2)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridView dataGridView1;
        private System.Windows.Forms.Button button1;
        private System.Drawing.Printing.PrintDocument printDocument1;
        private System.Windows.Forms.Timer timer1;
        private System.Windows.Forms.Button btnVerificaPdf;
        private System.Windows.Forms.Button btnGenerarPdf;
        private System.Windows.Forms.DataGridView dataGridView2;
        private System.Drawing.Printing.PrintDocument printDocument2;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.DataGridViewTextBoxColumn numero_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn cveprov_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn nomprov_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn fecha_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn tipo_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn aut_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn correo;
        private System.Windows.Forms.DataGridViewTextBoxColumn nombrecu_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn subtotal_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn iva_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn total_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn solicito_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn elaboro_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn obser_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn UsuLogin;
        private System.Windows.Forms.DataGridViewTextBoxColumn Fecha_Autoriza;
        private System.Windows.Forms.DataGridViewTextBoxColumn id_equipo;
        private System.Windows.Forms.DataGridViewTextBoxColumn desc_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn pordesc_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn req_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn cfdi1;
        private System.Windows.Forms.DataGridViewTextBoxColumn tipo1;
        private System.Windows.Forms.DataGridViewTextBoxColumn pago1;
        private System.Windows.Forms.DataGridViewTextBoxColumn direcciones;
        private System.Windows.Forms.DataGridViewTextBoxColumn retiva_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn retisr_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn cedular_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn factura_oc;
        private System.Windows.Forms.DataGridViewTextBoxColumn liquidacion;
        private System.Windows.Forms.Label LblMsg;
    }
}


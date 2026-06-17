namespace CartolaCuentaCorriente
{
    partial class Form1
    {
        /// <summary>
        /// Variable del diseñador necesaria.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Limpiar los recursos que se estén usando.
        /// </summary>
        /// <param name="disposing">true si los recursos administrados se deben desechar; false en caso contrario.</param>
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
        /// el contenido de este método con el editor de código.
        /// </summary>
        private void InitializeComponent()
        {
            this.dataGridViewClientes = new System.Windows.Forms.DataGridView();
            this.dataGridViewRecorridoCliente = new System.Windows.Forms.DataGridView();
            this.lblCantidadDocumentos = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewClientes)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewRecorridoCliente)).BeginInit();
            this.SuspendLayout();
            // 
            // dataGridViewClientes
            // 
            this.dataGridViewClientes.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridViewClientes.Location = new System.Drawing.Point(12, 51);
            this.dataGridViewClientes.Name = "dataGridViewClientes";
            this.dataGridViewClientes.Size = new System.Drawing.Size(298, 504);
            this.dataGridViewClientes.TabIndex = 1;
            // 
            // dataGridViewRecorridoCliente
            // 
            this.dataGridViewRecorridoCliente.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridViewRecorridoCliente.Location = new System.Drawing.Point(339, 88);
            this.dataGridViewRecorridoCliente.Name = "dataGridViewRecorridoCliente";
            this.dataGridViewRecorridoCliente.Size = new System.Drawing.Size(1244, 467);
            this.dataGridViewRecorridoCliente.TabIndex = 2;
            // 
            // lblCantidadDocumentos
            // 
            this.lblCantidadDocumentos.AutoSize = true;
            this.lblCantidadDocumentos.Location = new System.Drawing.Point(336, 51);
            this.lblCantidadDocumentos.Name = "lblCantidadDocumentos";
            this.lblCantidadDocumentos.Size = new System.Drawing.Size(0, 13);
            this.lblCantidadDocumentos.TabIndex = 3;
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1668, 644);
            this.Controls.Add(this.lblCantidadDocumentos);
            this.Controls.Add(this.dataGridViewRecorridoCliente);
            this.Controls.Add(this.dataGridViewClientes);
            this.Name = "Form1";
            this.Text = "Cartola Cuenta Corriente";
            this.Load += new System.EventHandler(this.Form1_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewClientes)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewRecorridoCliente)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.DataGridView dataGridViewClientes;
        private System.Windows.Forms.DataGridView dataGridViewRecorridoCliente;
        private System.Windows.Forms.Label lblCantidadDocumentos;
    }
}


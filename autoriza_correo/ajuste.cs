using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace autoriza_correo
{
    public partial class ajuste : Form
    {
        SqlConnection thisConnection = new SqlConnection("Data Source=200.76.124.20\\SQL2014,3395;Initial Catalog=GAB_Empaque;Connect Timeout=130;User ID=SipGab; Password = Empaque1$; MultipleActiveResultSets=True");
        SqlDataReader reader1;
        SqlCommand cmnd1;
        SqlDataAdapter adapter1;
        DataSet set = new DataSet();
        public ajuste()
        {
            InitializeComponent();
        }

        private void btnPrimero_Click(object sender, EventArgs e)
        {

            thisConnection.Open();
            adapter1 = new SqlDataAdapter("select ent_folio, emp_clave, sum(sald_cantidad) AS cantidad, lote_ras, '' AS entrada, '' AS diferencia " +
                "FROM tb_det_salida_lote " +
                "WHERE estatus = 'A' AND ent_folio not in ('000025', '000026')" +
                "group by ent_folio, emp_clave, lote_ras " +
                "ORDER BY ent_folio, EMP_CLAVE", thisConnection);
            adapter1.Fill(set, "salidas_lote");
            thisConnection.Close();

            dataGridView1.DataSource = set.Tables["salidas_lote"];

            label2.Text = "de " + dataGridView1.Rows.Count.ToString();
        }

        private void btnSegundo_Click(object sender, EventArgs e)
        {
            thisConnection.Open();
            int i = 0;
            foreach (DataGridViewRow gr in dataGridView1.Rows)
            {
                string ent = gr.Cells["ent_folio"].Value.ToString();
                string emp = gr.Cells["emp_clave"].Value.ToString();
                string lot = gr.Cells["lote_ras"].Value.ToString();
                string can = gr.Cells["cantidad"].Value.ToString();

                cmnd1 = thisConnection.CreateCommand();
                cmnd1.CommandText = "SELECT salida FROM tb_det_ent_temporal WHERE ent_folio = '" + ent + "' AND emp_clave = '" + emp + "' AND lote_ras = '" + lot + "'";
                reader1 = cmnd1.ExecuteReader();
                if (reader1.HasRows)
                {
                    reader1.Read();
                    gr.Cells["entrada"].Value = reader1["salida"].ToString().Trim();
                    gr.Cells["diferencia"].Value = (Convert.ToDecimal(can) - Convert.ToDecimal(reader1["salida"].ToString().Trim())).ToString();
                }
                else
                {
                    gr.Cells["entrada"].Value = "0.00";
                    gr.Cells["diferencia"].Value = "0.00";
                }
                reader1.Close();
                reader1.Dispose();
                cmnd1.Dispose();
                dataGridView1.Update();
                i++;
                label1.Text = i.ToString();
                label1.Update();
            }
            thisConnection.Close();
        }

        private void btnTercero_Click(object sender, EventArgs e)
        {
            thisConnection.Open();
            foreach (DataGridViewRow gr in dataGridView1.Rows)
            {
                if (Convert.ToDecimal(gr.Cells["diferencia"].Value.ToString()) < 0)
                {
                    string ent = gr.Cells["ent_folio"].Value.ToString();
                    string emp = gr.Cells["emp_clave"].Value.ToString();
                    string lot = gr.Cells["lote_ras"].Value.ToString();
                    string can = gr.Cells["cantidad"].Value.ToString();

                    cmnd1 = thisConnection.CreateCommand();
                    cmnd1.CommandText = "UPDATE tb_det_ent_temporal SET salida = '" + can + "' WHERE ent_folio = '" + ent + "' AND emp_clave = '" + emp + "' AND lote_ras = '" + lot + "'";
                    cmnd1.ExecuteNonQuery();
                    cmnd1.Dispose();
                }

            }
            thisConnection.Close();
        }

        private void ajuste_Load(object sender, EventArgs e)
        {

        }
    }
}

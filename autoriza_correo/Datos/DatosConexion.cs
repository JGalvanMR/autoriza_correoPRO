using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Data;

namespace autoriza_correo.Datos
{
    class DatosConexion
    {
        SqlConnection thisConnection = new SqlConnection("Data Source= GABIRASQL;Initial Catalog=GAB_Irapuato;Connect Timeout=130;User ID=sa; Password = Gabira2026$; MultipleActiveResultSets=True");

        public void AbrirConexion()
        {
            thisConnection.Open();
        }

        private void CerrarConexion()
        {
            thisConnection.Close();
        }


        public DataTable DataTableSqlCosulta(string Consulta)
        {

            DataTable dt = new DataTable();
            SqlCommand cmd = new SqlCommand(Consulta, thisConnection);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            //thisConnection.Close();
            return dt;
        }

        public void EjectutarSqlConsulta(string Consulta)
        {
            thisConnection.Open();
            SqlCommand cmd = new SqlCommand(Consulta, thisConnection);
            cmd.ExecuteNonQuery();
            thisConnection.Close();

        }

        public string FechaRecoRece(string Consulta)
        {
            string fRecoRece = "";
            thisConnection.Open();
            SqlCommand cmd = new SqlCommand(Consulta, thisConnection);
            cmd.ExecuteNonQuery();
            SqlDataReader reader;
            reader = cmd.ExecuteReader();
            if (reader.HasRows)
            {
                reader.Read();
                fRecoRece = (reader[0].ToString().Trim() == "") ? "" : Convert.ToDateTime(reader[0].ToString().Trim()).ToShortDateString();
            }
            reader.Close();
            reader.Dispose();
            cmd.Dispose();
            thisConnection.Close();

            return fRecoRece;
        }
    }
}

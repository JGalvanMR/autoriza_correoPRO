using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Data;

namespace autoriza_correo.Datos
{
    public class Consultas
    {
        DatosConexion con = new DatosConexion();
        private string SQLString;

        public DataTable ConsultarFacturasPedimentos(int Orden)
        {
            return con.DataTableSqlCosulta("Select factura, Pedimento, CONVERT(varchar(10), fecha_factura,103) as Fecha, monto, TipoMoneda  FROM   tb_det_oc_facturas where numero_oc = " + Orden + "");
        }

        public DataTable ConsultarFacturas(int Orden)
        {
            return con.DataTableSqlCosulta("Select factura  FROM   tb_det_oc_facturas where numero_oc = " + Orden + "");
        }

        public DataTable ConsultarPedimento(int Orden)
        {
            return con.DataTableSqlCosulta("Select Pedimento  FROM   tb_det_oc_facturas where numero_oc = " + Orden + "");
        }

        public string ConsultarFechaRecoleccion(int Orden)
        {
            return con.FechaRecoRece("Select fecha_recoleccion FROM tb_mstr_ordencompra where numero_oc = " + Orden + "");
        }

        public string ConsultarFechaRecepcion(int Orden)
        {
            return con.FechaRecoRece("Select fecha_recepcion FROM tb_mstr_ordencompra where numero_oc = " + Orden + "");
        }
    }
}

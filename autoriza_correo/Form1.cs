using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using System.Net.Mail;
using System.Net;
using autoriza_correo.Datos;

namespace autoriza_correo
{
    public partial class Form1 : Form
    {
        Consultas con = new Consultas();
        SqlConnection thisConnection = new SqlConnection("Data Source= tcp:189.206.160.206,2352;Initial Catalog=GAB_Irapuato;Connect Timeout=130;User ID=sa; Password = Gabira2026$; MultipleActiveResultSets=True");
        SqlDataReader reader1, reader2;
        SqlCommand cmnd2;
        SqlCommand cmnd1;
        SqlDataAdapter adapter1;

        DataSet ordenes = new DataSet();
        DataSet ordenes2 = new DataSet();
        DataTable OCEnviadas = new DataTable();

        DataTable dtLimpiar = new DataTable();

        int x = 0, NoConse = 0;
        string query = "";

        string orden = "";//
        string prov = "";//
        string proveedor = "";//
        string domicilio = "";//
        string ciudad = "";//
        string cp = "";//
        string telefono = "";//
        string rfc = "";//

        string fecha = "";//
        string cargo = "";//
        string ieps = "";//
        string subtotal = "";//
        string iva = "";//
        string descuento = "";//
        string desc_importe = "";//
        string total = "";//
        string moneda = "";//

        string cfdi = "";//
        string pago = "";//
        string tipo = "";//

        string cfdi_desc = "";//
        string pago_desc = "";//
        string tipo_desc = "";//

        string solicitante = "";//
        string requisicion = "";//
        string elaboro = "";//
        string solicitante_desc = "";//

        string observaciones = "";//

        string autorizo = "";//
        string fecha_autorizo = "";//

        int valor = 0;

        string eq_clave = "";//
        string eq_nombre = "";//
        string eq_marca = "";//
        string eq_placas = "";//
        string eq_chofer = "";//

        int lap = 0;

        string retiva = "";
        string retisr = "";
        string cedula = "";

        string factura = "";
        string grado = "";

        string correo_req = "";

        private DataTable dtFacturas = new DataTable();
        private DataTable dtPedimentos = new DataTable();

        public Form1()
        {
            InitializeComponent();

            carga_datos();

            timer1.Start();
            OCEnviadas.Columns.Add("Conse", typeof(Int32));
            OCEnviadas.Columns.Add("Info", typeof(String));
        }

        public void carga_datos()
        {
            ordenes.Clear();
            thisConnection.Open();
            adapter1 = new SqlDataAdapter("SELECT A.numero_oc, A.cveprov_oc, A.nomprov_oc, A.fecha_oc, A.tipo_oc, A.aut_oc, B.correo, A.nombrecu_oc, A.subtotal_oc, A.iva_oc, " +
                "A.total_oc, A.solicito_oc, A.elaboro_oc, A.obser_oc, A.UsuLogin, A.Fecha_Autoriza, A.id_equipo, A.desc_oc, A.pordesc_oc, A.req_oc, B.cfdi, " +
                "B.tipo, B.pago, B.direcciones, B.retiva_oc, B.retisr_oc, B.cedular_oc, A.factura_oc, A.liquidacion FROM tb_mstr_ordencompra A JOIN tb_oc_cfdi B " +
                "ON A.numero_oc = B.numero_oc " +
                "WHERE A.aut_oc = '1' AND A.status_oc = 'A' AND B.correo in ('0', '2') AND A.fecha_oc >= '01/05/2025' AND A.elaboro_oc in ('Alma Valadez', 'GRACE GONZALEZ', 'KARLA BRAVO', 'MIRIAM CASTILLO', " +
                "'KARLA RUTH ESPINOSA', 'JESSICA SANCHEZ ZAVALA', 'TANIA LAGUNA', 'DENISE SOLIS', 'GLORIA JUAREZ', 'MARIA DEL SOCORRO RIVERA', 'SEBASTIAN', " +
                "'JOSE ANTONIO HERNANDEZ ACOSTA', 'REYNA MEDINA RAMIREZ', 'CLAUDIA MORENO DEL VILLAR', 'PATRICIA VAZQUEZ', 'CRISTINA GOMEZ TOLENTINO', 'ISABEL SANCHEZ', 'ARELI ROCHA', " +
                "'JOSE EMILIO LEDESMA VARGAS', 'LLUVIA RAMIREZ', 'BRENDA BERENICE BALANDRAN MARTINEZ', 'MONICA HIDALGO RAMIREZ', 'JOSE LUIS SALDAÑA PADILLA') AND A.cveprov_oc not in ('01', '1328') /*AND A.nombrecu_oc not in ('MATERIAL DE EMPAQUE')*/ and [UsuLogin] is not null " +
                "ORDER BY A.numero_oc", thisConnection);
            //'JOSE ANTONIO HERNANDEZ ACOSTA', 'CLAUDIA MORENO DEL VILLAR', 'MARTHA FLORES'
            adapter1.Fill(ordenes, "maestro");

            adapter1 = new SqlDataAdapter("SELECT C.* FROM tb_mstr_ordencompra A JOIN tb_oc_cfdi B " +
                "ON A.numero_oc = B.numero_oc JOIN tb_det_ordenescompra C ON A.numero_oc = C.numero_oc " +
                "WHERE A.aut_oc = '1' AND A.status_oc = 'A' AND B.correo in ('0', '2') AND A.fecha_oc >= '01/05/2025' AND A.elaboro_oc in ('Alma Valadez', 'GRACE GONZALEZ', 'KARLA BRAVO', 'MIRIAM CASTILLO', " +
                "'KARLA RUTH ESPINOSA', 'JESSICA SANCHEZ ZAVALA', 'TANIA LAGUNA', 'DENISE SOLIS', 'GLORIA JUAREZ', 'MARIA DEL SOCORRO RIVERA', 'SEBASTIAN', " +
                "'JOSE ANTONIO HERNANDEZ ACOSTA', 'REYNA MEDINA RAMIREZ', 'CLAUDIA MORENO DEL VILLAR', 'PATRICIA VAZQUEZ', 'CRISTINA GOMEZ TOLENTINO', 'ISABEL SANCHEZ', 'ARELI ROCHA', " +
                "'JOSE EMILIO LEDESMA VARGAS', 'LLUVIA RAMIREZ', 'BRENDA BERENICE BALANDRAN MARTINEZ', 'MONICA HIDALGO RAMIREZ', 'JOSE LUIS SALDAÑA PADILLA') AND A.cveprov_oc not in ('01', '1328') and [UsuLogin] is not null " +
                "/*AND A.nombrecu_oc not in ('MATERIAL DE EMPAQUE')*/ ORDER BY A.numero_oc, C.conse", thisConnection);
            adapter1.Fill(ordenes, "detalle");

            foreach (DataRow ry in ordenes.Tables["maestro"].Rows)
            {
                dataGridView1.Rows.Add(ry["numero_oc"].ToString().Trim(), ry["cveprov_oc"].ToString().Trim(), ry["nomprov_oc"].ToString().Trim(), ry["fecha_oc"].ToString().Trim(),
                    ry["tipo_oc"].ToString().Trim(), ry["aut_oc"].ToString().Trim(), ry["correo"].ToString().Trim(), ry["nombrecu_oc"].ToString().Trim(),
                    ry["subtotal_oc"].ToString().Trim(), ry["iva_oc"].ToString().Trim(), ry["total_oc"].ToString().Trim(), ry["solicito_oc"].ToString().Trim(),
                    ry["elaboro_oc"].ToString().Trim(), ry["obser_oc"].ToString().Trim(), ry["UsuLogin"].ToString().Trim(), ry["Fecha_Autoriza"].ToString().Trim(),
                    ry["id_equipo"].ToString().Trim(), ry["desc_oc"].ToString().Trim(), ry["pordesc_oc"].ToString().Trim(), ry["req_oc"].ToString().Trim(),
                    ry["cfdi"].ToString().Trim(), ry["tipo"].ToString().Trim(), ry["pago"].ToString().Trim(), ry["direcciones"].ToString().Trim(),
                    ry["retiva_oc"].ToString().Trim(), ry["retisr_oc"].ToString().Trim(), ry["cedular_oc"].ToString().Trim(), ry["factura_oc"].ToString().Trim(), ry["liquidacion"].ToString().Trim());

                //if (ry["elaboro_oc"].ToString().Trim() == "ARELI ROCHA")
                //{
                //    if(ry["nombrecu_oc"].ToString().Trim() == "SUBSIDIO ALIMENTOS")
                //    {
                //        dataGridView1.Rows.Add(ry["numero_oc"].ToString().Trim(), ry["cveprov_oc"].ToString().Trim(), ry["nomprov_oc"].ToString().Trim(), ry["fecha_oc"].ToString().Trim(),
                //            ry["tipo_oc"].ToString().Trim(),ry["aut_oc"].ToString().Trim(),ry["correo"].ToString().Trim(),ry["nombrecu_oc"].ToString().Trim(),
                //            ry["subtotal_oc"].ToString().Trim(),ry["iva_oc"].ToString().Trim(),ry["total_oc"].ToString().Trim(),ry["solicito_oc"].ToString().Trim(),
                //            ry["elaboro_oc"].ToString().Trim(),ry["obser_oc"].ToString().Trim(),ry["UsuLogin"].ToString().Trim(),ry["Fecha_Autoriza"].ToString().Trim(),
                //            ry["id_equipo"].ToString().Trim(),ry["desc_oc"].ToString().Trim(),ry["pordesc_oc"].ToString().Trim(),ry["req_oc"].ToString().Trim(),
                //            ry["cfdi"].ToString().Trim(), ry["tipo"].ToString().Trim(), ry["pago"].ToString().Trim(), ry["direcciones"].ToString().Trim(),
                //            ry["retiva_oc"].ToString().Trim(), ry["retisr_oc"].ToString().Trim(), ry["cedular_oc"].ToString().Trim(), ry["factura_oc"].ToString().Trim(), ry["liquidacion"].ToString().Trim());
                //    }
                //}
                //else
                //{
                //    //if (ry["nombrecu_oc"].ToString().Trim() == "MATERIAL DE EMPAQUE")
                //    //    continue;
                //    dataGridView1.Rows.Add(ry["numero_oc"].ToString().Trim(), ry["cveprov_oc"].ToString().Trim(), ry["nomprov_oc"].ToString().Trim(), ry["fecha_oc"].ToString().Trim(),
                //            ry["tipo_oc"].ToString().Trim(), ry["aut_oc"].ToString().Trim(), ry["correo"].ToString().Trim(), ry["nombrecu_oc"].ToString().Trim(),
                //            ry["subtotal_oc"].ToString().Trim(), ry["iva_oc"].ToString().Trim(), ry["total_oc"].ToString().Trim(), ry["solicito_oc"].ToString().Trim(),
                //            ry["elaboro_oc"].ToString().Trim(), ry["obser_oc"].ToString().Trim(), ry["UsuLogin"].ToString().Trim(), ry["Fecha_Autoriza"].ToString().Trim(),
                //            ry["id_equipo"].ToString().Trim(), ry["desc_oc"].ToString().Trim(), ry["pordesc_oc"].ToString().Trim(), ry["req_oc"].ToString().Trim(),
                //            ry["cfdi"].ToString().Trim(), ry["tipo"].ToString().Trim(), ry["pago"].ToString().Trim(), ry["direcciones"].ToString().Trim(),
                //            ry["retiva_oc"].ToString().Trim(), ry["retisr_oc"].ToString().Trim(), ry["cedular_oc"].ToString().Trim(), ry["factura_oc"].ToString().Trim(), ry["liquidacion"].ToString().Trim());
                //}

            }
            //dataGridView1.DataSource = ordenes.Tables["maestro"];
            thisConnection.Close();
        }

        // La impresora PDF escribe de forma asíncrona: el archivo puede seguir bloqueado
        // un momento después de Print(), por lo que se reintenta antes de rendirse.
        private static void EliminarArchivoConReintentos(string ruta)
        {
            for (int intento = 0; ; intento++)
            {
                try
                {
                    if (File.Exists(ruta))
                        File.Delete(ruta);
                    return;
                }
                catch (IOException)
                {
                    if (intento >= 30) throw;
                    System.Threading.Thread.Sleep(500);
                }
            }
        }

        // Espera a que la impresora termine de generar el PDF (nuevo y sin bloqueo).
        private static void EsperarPdfListo(string ruta, DateTime desde)
        {
            for (int intento = 0; intento < 60; intento++)
            {
                System.Threading.Thread.Sleep(500);
                if (!File.Exists(ruta) || File.GetLastWriteTime(ruta) < desde)
                    continue;
                try
                {
                    using (FileStream fs = new FileStream(ruta, FileMode.Open, FileAccess.Read, FileShare.None))
                    {
                        if (fs.Length > 0) return;
                    }
                }
                catch (IOException) { }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            int nReg = 0;
            string CadOdeC = "", OrdenEnv = "";

            foreach (DataRow rt in ordenes.Tables["maestro"].Rows)
            {
                nReg++;
                orden = rt["numero_oc"].ToString().Trim();
                prov = rt["cveprov_oc"].ToString().Trim();
                proveedor = rt["nomprov_oc"].ToString().Trim();
                LblMsg.Text = "Orden " + orden + "  Proveedor:  " + proveedor + "   " + nReg.ToString("#,##0") + " / " + ordenes.Tables["maestro"].Rows.Count.ToString("#,##0");
                LblMsg.Refresh();
                fecha = Convert.ToDateTime(rt["fecha_oc"].ToString()).ToShortDateString();
                moneda = rt["tipo_oc"].ToString().Trim();
                autorizo = rt["UsuLogin"].ToString().Trim();
                fecha_autorizo = rt["Fecha_Autoriza"].ToString();
                cargo = rt["nombrecu_oc"].ToString().Trim();
                elaboro = rt["elaboro_oc"].ToString().Trim();
                solicitante = rt["solicito_oc"].ToString().Trim();
                observaciones = rt["obser_oc"].ToString().Trim();
                descuento = rt["pordesc_oc"].ToString().Trim();
                desc_importe = rt["desc_oc"].ToString().Trim();
                datosproveedor();
                sumatoria_ieps();
                subtotal = rt["subtotal_oc"].ToString().Trim();
                iva = rt["iva_oc"].ToString().Trim();
                total = rt["total_oc"].ToString().Trim();
                cfdi = rt["cfdi"].ToString().Trim();
                tipo = rt["tipo"].ToString().Trim();
                pago = rt["pago"].ToString().Trim();
                requisicion = rt["req_oc"].ToString().Trim();

                eq_clave = rt["id_equipo"].ToString().Trim();

                retiva = rt["retiva_oc"].ToString().Trim();
                retisr = rt["retisr_oc"].ToString().Trim();
                cedula = rt["cedular_oc"].ToString().Trim();

                factura = rt["factura_oc"].ToString().Trim();
                grado = rt["liquidacion"].ToString().Trim();

                correo_req = rt["correo"].ToString().Trim();

                if (cargo == "GASTOS MANTENIMIENTO VEHICULOS")
                {
                    valor = 1;
                }
                if (cargo == "MANT.EQ.TRANSP. CAMIONETAS")
                {
                    valor = 2;
                }
                if (cargo == "MANT.EQ.TRANSP.AUTOS")
                {
                    valor = 1;
                }
                if (cargo == "MONTACARGAS")
                {
                    valor = 3;
                }
                if (valor > 0)
                    datosvehiculo();

                if (pago == "99")
                    pago_desc = "POR DEFINIR";
                else if (pago == "01")
                    pago_desc = "EFECTIVO";
                else if (pago == "02")
                    pago_desc = "CHEQUE";
                else
                    pago_desc = "TRANSFERENCIA";

                CadOdeC += orden.Trim() + ",";
                OrdenEnv = "OC " + orden.Trim() + " Prov: " + prov.Trim() + " " + proveedor.Trim() + " Aurotizo: " + autorizo.Trim() + " " + fecha_autorizo + " " +
                           " Elab. " + elaboro.Trim() + " Sol: " + solicitante.Trim() ;
                datoscfdimetodo();
                datoselaboro();

                string pdfpattern = @"c:\\Reportes\document.pdf";
                EliminarArchivoConReintentos(pdfpattern);
                DateTime inicioImpresion = DateTime.Now;
                printDocument1.PrinterSettings.PrinterName = "Foxit Reader PDF Printer";
                printDocument1.Print();
                printDocument1.Dispose();
                EsperarPdfListo(pdfpattern, inicioImpresion);

                //string pdfpattern = @"c:\\Reportes\document.pdf";
                string pdf = "";

                //if (thisConnection.ConnectionString.Contains("189.206.160.206"))
                //pdf = @"c:\\Reportes\oc_" + orden + ".pdf";
                //else
                //pdf = @"c:\\Reportes\OrdenCompra\oc_" + orden + ".pdf";

                string ano = Convert.ToDateTime(fecha).Year.ToString();

                pdf = @"\\gabira1\OrdenCompra\OC_" + ano + "\\oc_" + orden + ".pdf";

                if (!File.Exists(pdfpattern))
                {
                    using (FileStream fs = File.Create(pdfpattern)) { }
                }
                if (File.Exists(pdf))
                    File.Delete(pdf);

                File.Copy(pdfpattern, pdf, true);
                OrdenEnv += " Archivo Enviado: " + pdf; 

                //SACAR CORREO ELECTRONICO DEL PROVEEDOR Y QUIEN ELABORO
                string correos = "";
                string correo_elaboro = "";
                string usuari_elaboro = "";
                string contra_elaboro = "";
                thisConnection.Open();
                cmnd1 = thisConnection.CreateCommand();
                cmnd1.CommandText = "SELECT prov_email FROM tb_cat_proveedor WHERE prov_clave = '" + prov + "'";
                reader1 = cmnd1.ExecuteReader();
                if (reader1.HasRows)
                {
                    reader1.Read();
                    correos = reader1["prov_email"].ToString().Trim();
                }
                reader1.Close();
                reader1.Dispose();
                cmnd1.Dispose();

                cmnd1 = thisConnection.CreateCommand();
                cmnd1.CommandText = "SELECT usu_mail, usu_usu, usu_pwd FROM tb_cat_usuarios_emp WHERE usu_nombre = '" + elaboro + "'";
                reader1 = cmnd1.ExecuteReader();
                if (reader1.HasRows)
                {
                    reader1.Read();
                    correo_elaboro = reader1["usu_mail"].ToString().Trim();
                    usuari_elaboro = reader1["usu_usu"].ToString().Trim();
                    contra_elaboro = reader1["usu_pwd"].ToString().Trim();
                }
                reader1.Close();
                reader1.Dispose();
                cmnd1.Dispose();

                if (elaboro == "ISABEL SANCHEZ")
                {
                    correo_elaboro = "patricia@grupou.mx";
                    usuari_elaboro = "sistemas@mrlucky.com.mx";
                    contra_elaboro = "sisgab";
                }

                if (elaboro == "LLUVIA RAMIREZ")
                {
                    correo_elaboro = "lluvia@grupou.net"; //lluvia@grupou.mx
                    //usuari_elaboro = "ordenescompra@grupou.mx";
                    usuari_elaboro = "lluvia@grupou.net";
                    contra_elaboro = "AFG89*PERGhj89$AS1"; //AFG89*PERGhj89$AS1
                    //usuari_elaboro = "sistemas@mrlucky.com.mx";
                    //contra_elaboro = "Sistem@s2026$";
                    if (correos == "")
                    {
                        correos = "lluvia@grupou.net";
                    }
                }

                if (factura != "ALMACEN" && factura != "EXTERNO")
                    correos = "";

                if (cargo == "MATERIAL DE EMPAQUE")
                    correos = "";

                if (correo_req == "0")
                {
                    //ENVIO DE ORDEN AL PROVEEDOR
                    //System.Net.ServicePointManager.SecurityProtocol = System.Net.SecurityProtocolType.Tls12;
                    MailMessage message = new MailMessage();
                    SmtpClient smtp = new SmtpClient();

                    string file = pdf;
                    Attachment data = new Attachment(file);
                    message.Attachments.Add(data);

                    if (!correos.Contains("@"))
                        correos = "";
                    if (correos != "")
                    {
                        if (correos.Contains(";"))
                        {
                            correos = correos.TrimEnd(';');
                            string[] emails = correos.Split(';');
                            foreach (string em in emails)
                            {
                                message.To.Add(em);
                            }
                        }
                        else
                            message.To.Add(correos);
                        message.From = new MailAddress(correo_elaboro);

                        //message.To.Clear();
                        //message.To.Add(new MailAddress("aescamilla@mrlucky.com.mx"));
                        message.Bcc.Add(new MailAddress("ricardo.cortes@mrlucky.com.mx"));
                        message.CC.Add(new MailAddress(correo_elaboro));
                        if (correo_elaboro.Contains("enfermeria.gab"))
                        {
                            message.CC.Add(new MailAddress("staff_she@mrlucky.com.mx"));
                        }
                        //string body = "<html><body><p>Buen día</p><p>Adjunto encontrará la orden de compra " + orden + ".</p><p>Gracias</p><p>Atentamente</p><p>" + elaboro + "</p><p>Si ya recibió la orden favor de hacer caso omiso al correo</p></body></html>";
                        string body = "<html><body><p>Buen día</p><p>Adjunto encontrará la orden de compra " + orden + ". Agradeceremos envíe acuse de recibo y estimación de fecha de entrega</p><p>Atentamente</p><p>" + elaboro + "</p><p>Si ya recibió la orden favor de hacer caso omiso al correo</p></body></html>";
                        //string body = "<html><body><p>Buen día</p><p>Adjunto encontrará la orden de compra " + orden + " </p></body></html>";
                        message.IsBodyHtml = true;
                        message.SubjectEncoding = System.Text.Encoding.UTF8;
                        message.BodyEncoding = System.Text.Encoding.UTF8;
                        message.Subject = "Envio de Orden de Compra " + orden + ".";
                        message.Body = body;
                        message.From = new MailAddress(correo_elaboro, elaboro);
                        smtp.Credentials = new System.Net.NetworkCredential(usuari_elaboro, contra_elaboro);
                        smtp.Port = 587;
                        if (elaboro == "LLUVIA RAMIREZ")
                        {
                            smtp.Host = "mail.grupou.net"; //smtp.office365.com
                            //smtp.Host = "outlook.office365.com";
                            //smtp.UseDefaultCredentials = false;
                            //smtp.Host = "mail1.mrlucky.com.mx";
                            //smtp.EnableSsl = true;
                        }
                        else
                        {
                            smtp.Host = "mail1.mrlucky.com.mx";
                            smtp.EnableSsl = true;
                        }

                        smtp.Send(message);
                    }
                    else
                    {

                        message.From = new MailAddress(correo_elaboro);
                        message.To.Add(new MailAddress(correo_elaboro));
                        //if (elaboro == "JOSE ANTONIO HERNANDEZ ACOSTA" || elaboro == "DENISE SOLIS")
                        //    message.CC.Add("auxcomprasira@mrlucky.com.mx");
                        if (elaboro == "JOSE ANTONIO HERNANDEZ ACOSTA") // || elaboro == "DENISE SOLIS")
                            message.CC.Add("admin.compras@mrlucky.com.mx");
                        message.Bcc.Add(new MailAddress("ricardo.cortes@mrlucky.com.mx"));
                        string body = "<html><body><p><h2>El Proveedor " + proveedor + "(" + prov + ")" + " no tiene correo electronico</h2></p><p>Hola buen dia</p><p>Se envia la orden de compra " + orden + " para pedido de material.</p><p>Gracias</p><p>Atentamente</p><p>" + elaboro + "</p><p>Si ya recibió la orden favor de hacer caso omiso al correo</p></body></html>";
                        message.IsBodyHtml = true;
                        message.SubjectEncoding = System.Text.Encoding.UTF8;
                        message.BodyEncoding = System.Text.Encoding.UTF8;
                        message.Subject = "Envio de Orden de Compra " + orden + ". Correo no enviado al proveedor: " + proveedor;
                        message.Body = body;
                        message.From = new MailAddress(correo_elaboro, elaboro);
                        smtp.Credentials = new System.Net.NetworkCredential(usuari_elaboro, contra_elaboro);
                        smtp.Port = 587;
                        if (elaboro == "LLUVIA RAMIREZ")
                            smtp.Host = "mail.grupou.mx";
                        else
                            smtp.Host = "mail1.mrlucky.com.mx";
                        smtp.EnableSsl = true;

                        smtp.Send(message);
                    }
                }


                cmnd1 = thisConnection.CreateCommand();
                cmnd1.CommandText = "UPDATE tb_oc_cfdi SET correo = '1' WHERE numero_oc = '" + orden + "'";
                cmnd1.ExecuteNonQuery();
                cmnd1.Dispose();
                OrdenEnv += " Enviado a: " + correo_elaboro.Trim() + " " + correos;
                thisConnection.Close();
                string filelog = "C:\\SisEmpWeb\\eventlog.txt";
                using (StreamWriter sw = File.AppendText(filelog))
                {
                    sw.WriteLine("Envio de Ordenes de Compra x Correo" + " " + DateTime.Now.ToLongDateString() + " " + DateTime.Now.ToShortTimeString() + " " + OrdenEnv );
                    sw.Close();
                }

                //LIMPIAR CONTROLES
                orden = "";//
                prov = "";//
                proveedor = "";//
                domicilio = "";//
                ciudad = "";//
                cp = "";//
                telefono = "";//
                rfc = "";//

                fecha = "";//
                cargo = "";//
                ieps = "";//
                subtotal = "";//
                iva = "";//
                descuento = "";//
                desc_importe = "";//
                total = "";//
                moneda = "";//

                cfdi = "";//
                pago = "";//
                tipo = "";//

                cfdi_desc = "";//
                pago_desc = "";//
                tipo_desc = "";//

                solicitante = "";//
                requisicion = "";//
                elaboro = "";//
                solicitante_desc = "";//

                observaciones = "";//

                autorizo = "";//
                fecha_autorizo = "";//

                valor = 0;

                eq_clave = "";//
                eq_nombre = "";//
                eq_marca = "";//
                eq_placas = "";//
                eq_chofer = "";//

                retiva = "";
                retisr = "";
                cedula = "";

                factura = "";
                grado = "";

                counter = 1;
                hoja_nueva = false;
                OrdenEnv = "";

            }
            LblMsg.Text = "Total Ordenes Enviadas: " + dataGridView1.Rows.Count.ToString("#,##0") + "   a las " + System.DateTime.Now +" " + CadOdeC;
            if (dataGridView1.Rows.Count > 0)
            {
                NoConse++;
                OCEnviadas.Rows.Add(NoConse, LblMsg.Text);
                DataView vista = OCEnviadas.DefaultView;
                vista.Sort = "Conse ASC";
                OCEnviadas = vista.ToTable();
                dataGridView2.DataSource = OCEnviadas;
            }
            dataGridView1.Rows.Clear();
            carga_datos();
        }

        public void datoselaboro()
        {
            try
            {
                thisConnection.Open();
                cmnd1 = thisConnection.CreateCommand();
                query = "SELECT emp_nombre, emp_paterno, emp_materno FROM tb_cat_empleados WHERE emp_clave = '" + solicitante + "'";
                cmnd1.CommandText = query;
                reader1 = cmnd1.ExecuteReader();
                if (reader1.HasRows)
                {
                    while (reader1.Read())
                    {
                        solicitante_desc = reader1["emp_nombre"].ToString().Trim() + " " + reader1["emp_paterno"].ToString().Trim() + " " + reader1["emp_materno"].ToString().Trim();
                    }
                }
                reader1.Close();
                reader1.Dispose();
                thisConnection.Close();
            }
            catch (Exception ex)
            {
                enviarcorreo("El error se generó en la siguiente consulta: " + query);
                MessageBox.Show("Error de sistema", "SISEMP", MessageBoxButtons.OK, MessageBoxIcon.Error);
                if (thisConnection.State == ConnectionState.Open)
                    thisConnection.Close();
            }
        }

        public void datosproveedor()
        {
            try
            {
                thisConnection.Open();
                cmnd1 = thisConnection.CreateCommand();
                query = "SELECT prov_direccion, prov_ciudad, prov_estado, prov_cp, prov_telefono, prov_rfc FROM tb_cat_proveedor WHERE prov_clave = '" + prov + "'";
                cmnd1.CommandText = query;
                reader1 = cmnd1.ExecuteReader();
                if (reader1.HasRows)
                {
                    while (reader1.Read())
                    {
                        domicilio = reader1.GetValue(0).ToString().Trim();
                        ciudad = reader1.GetValue(1).ToString().Trim() + ", " + reader1.GetValue(2).ToString().Trim();
                        cp = reader1.GetValue(3).ToString().Trim();
                        telefono = reader1.GetValue(4).ToString().Trim();
                        rfc = reader1.GetValue(5).ToString().Trim();
                    }
                }
                reader1.Close();
                reader1.Dispose();
                thisConnection.Close();
            }
            catch (Exception ex)
            {
                enviarcorreo("El error se generó en la siguiente consulta: " + query);
                MessageBox.Show("Error de sistema", "SISEMP", MessageBoxButtons.OK, MessageBoxIcon.Error);
                if (thisConnection.State == ConnectionState.Open)
                    thisConnection.Close();
            }
        }

        public void sumatoria_ieps()
        {
            decimal ieps_suma = 0;
            foreach (DataRow rt in ordenes.Tables["detalle"].Select("numero_oc = '" + orden + "'"))
            {
                if (rt["ieps_oc"].ToString().Trim() != "")
                    ieps_suma = ieps_suma + Convert.ToDecimal(rt["ieps_oc"].ToString());
            }
            ieps = ieps_suma.ToString();
        }
        public void sumatoria_ieps2()
        {
            decimal ieps_suma = 0;
            foreach (DataRow rt in ordenes2.Tables["detalle"].Select("numero_oc = '" + orden + "'"))
            {
                ieps_suma = ieps_suma + Convert.ToDecimal(rt["ieps_oc"].ToString());
            }
            ieps = ieps_suma.ToString();
        }

        public void datoscfdimetodo()
        {
            thisConnection.Open();
            cmnd1 = thisConnection.CreateCommand();
            cmnd1.CommandText = "SELECT CatUsoCFDe FROM CAT_USOCFD WHERE CatUsoCFDI = '" + cfdi + "'";
            reader1 = cmnd1.ExecuteReader();
            if (reader1.HasRows)
            {
                reader1.Read();
                cfdi_desc = reader1["CatUsoCFDe"].ToString().Trim();
            }
            reader1.Close();
            reader1.Dispose();
            cmnd1.Dispose();

            cmnd1 = thisConnection.CreateCommand();
            cmnd1.CommandText = "SELECT CatMPagoId, CatMPagoDe FROM CAT_METODO WHERE CatMPagoId = '" + tipo + "'";
            reader1 = cmnd1.ExecuteReader();
            if (reader1.HasRows)
            {
                reader1.Read();
                tipo_desc = reader1["CatMPagoDe"].ToString().Trim();
            }
            reader1.Close();
            reader1.Dispose();
            cmnd1.Dispose();

            thisConnection.Close();
        }

        public void datosvehiculo()
        {
            try
            {
                thisConnection.Open();
                string qry = "";
                if (valor == 1)
                {
                    query = "SELECT cve_equipo, nom_equipo, marca_equipo, serie_equipo FROM tb_man_cat_equipos WHERE area_equipo = 'Camionetas' OR area_equipo = 'Vehiculos'  " +
                        "AND estatus_equipo = 'A' AND cve_equipo = '" + eq_clave + "' ORDER BY cve_equipo";
                }
                if (valor == 2)
                {
                    query = "SELECT clave, descripcion, marca, placas, chofer FROM tb_cat_vehiculos WHERE clave = '" + eq_clave + "' ORDER BY clave";
                }
                if (valor == 3)
                {
                    query = "SELECT cve_equipo, nom_equipo, marca_equipo, serie_equipo FROM tb_man_cat_equipos " +
                        "WHERE cve_equipo = '" + eq_clave + "' AND area_equipo = 'Montacargas' AND estatus_equipo = 'A' ORDER BY cve_equipo";
                }
                cmnd1 = thisConnection.CreateCommand();
                cmnd1.CommandText = query;
                reader1 = cmnd1.ExecuteReader();
                if (reader1.HasRows)
                {
                    while (reader1.Read())
                    {
                        eq_clave = reader1.GetValue(0).ToString().Trim();
                        eq_nombre = reader1.GetValue(1).ToString().Trim();
                        eq_marca = reader1.GetValue(2).ToString().Trim();
                        eq_placas = reader1.GetValue(3).ToString().Trim();
                        if (valor == 2)
                            eq_chofer = reader1.GetValue(4).ToString().Trim();
                        else
                            eq_chofer = "";
                    }
                }
                reader1.Close();
                reader1.Dispose();
                cmnd1.Dispose();
                thisConnection.Close();
            }
            catch (Exception ex)
            {
                enviarcorreo("El error se generó en la siguiente consulta: " + query);
                MessageBox.Show("Error de sistema", "SISEMP", MessageBoxButtons.OK, MessageBoxIcon.Error);
                if (thisConnection.State == ConnectionState.Open)
                    thisConnection.Close();
            }
        }


        private int posicion(string n)
        {
            if (n.Length == 13)
            {
                x = 171;
            }
            if (n.Length == 12)
            {
                x = 173;
            }
            if (n.Length == 11)
            {
                x = 175;
            }
            if (n.Length == 10)
            {
                x = 177;
            }
            if (n.Length == 9)
            {
                x = 179;
            }
            if (n.Length == 8)
            {
                x = 180 + 1;
            }
            if (n.Length == 7)
            {
                x = 180 + 3;
            }
            if (n.Length == 6)
            {
                x = 180 + 5;
            }
            if (n.Length == 5)
            {
                x = 180 + 7;
            }
            if (n.Length == 4)
            {
                x = 180 + 9;
            }
            return x;
        }

        private int posicion2(string n)
        {
            int lng = n.Length;
            int pos = 0;
            if (lng == 12)
            {
                pos = 8;
            }
            if (lng == 11)
            {
                pos = 5;
            }
            if (lng == 10)
            {
                pos = 7;
            }
            if (lng == 9)
            {
                pos = 9;
            }
            if (lng == 8)
            {
                pos = 11;
            }
            if (lng == 7)
            {
                pos = 12;
            }
            if (lng == 6)
            {
                pos = 14;
            }
            if (lng == 5)
            {
                pos = 16;
            }
            if (lng == 4)
            {
                pos = 18;
            }
            if (lng == 3)
            {
                pos = 15;
            }
            if (lng == 2)
            {
                pos = 17;
            }
            if (lng == 1)
            {
                pos = 19;
            }
            return pos;
        }


        private int posicion3(string n)
        {
            int lng = n.Length;
            int pos = 0;
            if (lng == 4)
            {
                pos = 170;
            }
            if (lng == 5)
            {
                pos = 168;
            }
            if (lng == 6)
            {
                pos = 166;
            }
            if (lng == 7)
            {
                pos = 164;
            }
            if (lng == 8)
            {
                pos = 162;
            }
            if (lng == 9)
            {
                pos = 161;
            }
            if (lng == 10)
            {
                pos = 160;
            }
            if (lng == 11)
            {
                pos = 156;
            }
            if (lng == 12)
            {
                pos = 154;
            }
            if (lng == 13)
            {
                pos = 152;
            }
            if (lng == 14)
            {
                pos = 150;
            }
            if (lng == 15)
            {
                pos = 150;
            }
            return pos;
        }

        private int posicion4(string n)
        {
            int lng = n.Length;
            int pos = 0;
            //if (lng == 12)
            //{
            //    pos = 176;
            //}
            //if (lng == 11)
            //{
            //    pos = 178;
            //}
            if (lng == 10)
            {
                pos = 180;
            }
            if (lng == 9)
            {
                pos = 182;
            }
            if (lng == 8)
            {
                pos = 184;
            }
            if (lng == 7)
            {
                pos = 186;
            }
            if (lng == 6)
            {
                pos = 188;
            }
            if (lng == 5)
            {
                pos = 190;
            }
            if (lng == 4)
            {
                pos = 192;
            }
            return pos;
        }

        private int posicion5a(string n)
        {
            int lng = n.Length;
            int pos = 0;

            if (lng == 15)
            {
                pos = 177;
            }
            if (lng == 14)
            {
                pos = 179;
            }
            if (lng == 13)
            {
                pos = 181;
            }
            if (lng == 12)
            {
                pos = 183;
            }
            if (lng == 11)
            {
                pos = 187;
            }
            if (lng == 10)
            {
                pos = 189;
            }
            if (lng == 9)
            {
                pos = 189;
            }
            if (lng == 8)
            {
                pos = 192;
            }
            if (lng == 7)
            {
                pos = 194;
            }
            if (lng == 6)
            {
                pos = 195;
            }
            if (lng == 5)
            {
                pos = 197;
            }
            if (lng == 4)
            {
                pos = 199;
            }
            return pos;
        }

        private int posicion5(string n)
        {
            int lng = n.Length;
            int pos = 0;
            if (lng == 15)
            {
                pos = 175;
            }
            if (lng == 14)
            {
                pos = 177;
            }
            if (lng == 13)
            {
                pos = 179;
            }
            if (lng == 12)
            {
                pos = 181;
            }
            if (lng == 11)
            {
                pos = 182;
            }
            if (lng == 10)
            {
                pos = 184;
            }
            if (lng == 9)
            {
                pos = 185;
            }
            if (lng == 8)
            {
                pos = 187;
            }
            if (lng == 7)
            {
                pos = 189;
            }
            if (lng == 6)
            {
                pos = 191;
            }
            if (lng == 5)
            {
                pos = 193;
            }
            if (lng == 4)
            {
                pos = 191;
            }
            return pos;
        }

        private int posicion2X(string n)
        {
            int lng = n.Length;
            int pos = 0;
            //if (lng == 12)
            //{
            //    pos = 1;
            //}
            //if (lng == 11)
            //{
            //    pos = 3;
            //}
            //if (lng == 10)
            //{
            //    pos = 5;
            //}
            //if (lng == 9)
            //{
            //    pos = 7;
            //}
            //if (lng == 8)
            //{
            //    pos = 9;
            //}
            //if (lng == 7)
            //{
            //    pos = 11;
            //}
            if (lng == 6)
            {
                pos = 9;
            }
            if (lng == 5)
            {
                pos = 11;
            }
            if (lng == 4)
            {
                pos = 13;
            }
            if (lng == 3)
            {
                pos = 15;
            }
            if (lng == 2)
            {
                pos = 17;
            }
            if (lng == 1)
            {
                pos = 19;
            }
            return pos;
        }

        private int posicion3X(string n)
        {
            int lng = n.Length;
            int pos = 0;
            if (lng == 3)
            {
                pos = 168;
            }
            if (lng == 4)
            {
                pos = 166;
            }
            if (lng == 5)
            {
                pos = 164;
            }
            if (lng == 6)
            {
                pos = 162;
            }
            if (lng == 7)
            {
                pos = 160;
            }
            if (lng == 8)
            {
                pos = 158;
            }
            if (lng == 9)
            {
                pos = 156;
            }
            if (lng == 10)
            {
                pos = 154;
            }
            if (lng == 11)
            {
                pos = 152;
            }
            if (lng == 12)
            {
                pos = 150;
            }
            if (lng == 13)
            {
                pos = 148;
            }
            return pos;
        }

        private int posicion4X(string n)
        {
            int lng = n.Length;
            int pos = 0;
            //if (lng == 12)
            //{
            //    pos = 176;
            //}
            //if (lng == 11)
            //{
            //    pos = 178;
            //}
            if (lng == 10)
            {
                pos = 180;
            }
            if (lng == 9)
            {
                pos = 182;
            }
            if (lng == 8)
            {
                pos = 184;
            }
            if (lng == 7)
            {
                pos = 186;
            }
            if (lng == 6)
            {
                pos = 188;
            }
            if (lng == 5)
            {
                pos = 190;
            }
            if (lng == 4)
            {
                pos = 192;
            }
            return pos;
        }

        private int posicion5X(string n)
        {
            int lng = n.Length;
            int pos = 0;
            //if (lng == 12)
            //{
            //    pos = 176;
            //}
            //if (lng == 11)
            //{
            //    pos = 178;
            //}
            if (lng == 10)
            {
                pos = 182;
            }
            if (lng == 9)
            {
                pos = 183;
            }
            if (lng == 8)
            {
                pos = 184;
            }
            if (lng == 7)
            {
                pos = 185;
            }
            if (lng == 6)
            {
                pos = 187;
            }
            if (lng == 5)
            {
                pos = 188;
            }
            if (lng == 4)
            {
                pos = 190;
            }
            return pos;
        }

        int counter = 1;
        bool hoja_nueva = false;
        private void printDocument1_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
            if (e.HasMorePages == false)
            {
                hoja_nueva = false;
            }

            e.Graphics.PageUnit = GraphicsUnit.Millimeter;
            Graphics g = e.Graphics;
            SolidBrush brsh = new SolidBrush(Color.Black);

            Font fuente1 = new System.Drawing.Font("Verdana", 9);
            Font fuente2 = new System.Drawing.Font("Verdana", 8);
            //Font fuente2 = new System.Drawing.Font("Verdana", 6);
            Font fuente3 = new System.Drawing.Font("Verdana", 14);
            Font fuente4 = new System.Drawing.Font("Verdana", 6);
            Font fuente5 = new System.Drawing.Font("Verdana", 28);
            Font fuente6 = new System.Drawing.Font("Verdana", 7);
            Font fuente7 = new System.Drawing.Font("Verdana", 6);
            g.DrawImage(autoriza_correo.Properties.Resources.orden_compra, 0, 0);
            g.DrawString("E", fuente3, brsh, 170, 25);
            g.DrawString(orden, fuente3, brsh, 180, 25);
            g.DrawString(fecha, fuente1, brsh, 120, 34);
            g.DrawString(proveedor, fuente1, brsh, 25, 34);
            //g.DrawString(DDLcuenta.SelectedItem.ToString(), fuente1, brsh, 125, 33);
            //g.DrawString(DDLCargo.SelectedItem.ToString(), fuente1, brsh, 125, 33);
            g.DrawString(cargo, fuente1, brsh, 130, 39);

            //SE AGREGA TIPO SI ES MP O PT
            string CadenaRecibosF = "";
            string CadenaRecibosP = "";
            string CadenaFechaReco = "";
            string CadenaFechaRece = "";
            if (factura != "ALMACEN" && factura != "EXTERNO")
            {
                if (factura == "MATERIAP")
                {
                    g.DrawString("MATERIA PRIMA", fuente1, brsh, 130, 44);
                    g.DrawString(grado, fuente1, brsh, 10, 240);
                    decimal t_o_t_g = 0;
                    foreach (DataRow rw in ordenes.Tables["detalle"].Select("numero_oc = '" + orden + "' "))//AND conse = '" + counter + "'
                    {
                        t_o_t_g = t_o_t_g + Convert.ToDecimal(rw["cantidad_oc"]);
                    }
                    g.DrawString(t_o_t_g.ToString("###,###,##0.00"), fuente1, brsh, posicion2(t_o_t_g.ToString("###,###,##0.00")), 235);
                }

                else
                    g.DrawString("PRODUCTO TERMINADO", fuente1, brsh, 130, 44);

                dtFacturas = con.ConsultarFacturas(int.Parse(orden));
                dtPedimentos = con.ConsultarPedimento(int.Parse(orden));

                CadenaFechaReco = con.ConsultarFechaRecoleccion(int.Parse(orden));
                CadenaFechaRece = con.ConsultarFechaRecepcion(int.Parse(orden));

                if (dtFacturas.Rows.Count > 0)
                {
                    foreach (DataRow dr in dtFacturas.Rows)
                    {
                        CadenaRecibosF += dr["Factura"].ToString() + ",";
                    }
                }
                if (dtPedimentos.Rows.Count > 0)
                {
                    foreach (DataRow dr in dtPedimentos.Rows)
                    {
                        CadenaRecibosP += dr["Pedimento"].ToString() + ",";
                    }
                }
            }

            datosproveedor();
            g.DrawString(domicilio + " " + cp, fuente1, brsh, 25, 44);
            g.DrawString(ciudad + " " + rfc + " " + telefono, fuente1, brsh, 25, 49);
            //datosvehiculo();
            //if (valor > 0)
            //{
            //    g.DrawString(eq_clave + " " + eq_nombre, fuente1, brsh, 120, 44);
            //    g.DrawString(eq_marca + " " + eq_placas + " " + eq_chofer, fuente1, brsh, 120, 49);
            //}

            valor = 0;

            int top = 61;
            string des = "";

            int top_iva = 0;

            string area = "";

            bool encontrado = false;
            foreach (DataRow rw in ordenes.Tables["detalle"].Select("numero_oc = '" + orden + "' "))//AND conse = '" + counter + "'
            {
                encontrado = true;
            }

            if (encontrado == true)
            {
                #region detalle
                foreach (DataRow rw in ordenes.Tables["detalle"].Select("numero_oc = '" + orden + "' "))//AND conse = '" + counter + "'
                {
                    if (Convert.ToInt32(rw["conse"].ToString().Trim()) == counter)
                    {
                        //if (cargo == "SERVICIO MEDICO")
                        //{
                        //    thisConnection.Open();
                        //    cmnd1 = thisConnection.CreateCommand();
                        //    cmnd1.CommandText = "SELECT emp_caja FROM tb_cat_empaqueS WHERE emp_clave = '" + rw["prod_clave"].ToString().Trim() + "'";
                        //    reader1 = cmnd1.ExecuteReader();
                        //    string cant_x_caja = "1";
                        //    if (reader1.HasRows)
                        //    {
                        //        reader1.Read();
                        //        cant_x_caja = (reader1["emp_caja"].ToString().Trim() == "") ? "1" : reader1["emp_caja"].ToString().Trim();
                        //    }
                        //    reader1.Close();
                        //    reader1.Dispose();
                        //    cmnd1.Dispose();
                        //    thisConnection.Close();
                        //    string cantidad = "";
                        //    if (rw["prod_clave"].ToString().Trim() != "")
                        //    {
                        //        cantidad = Math.Round(Convert.ToDecimal(rw["cantidad_oc"].ToString()) / Convert.ToDecimal(cant_x_caja), 2).ToString();
                        //    }
                        //    else
                        //        cantidad = Convert.ToDecimal(rw["cantidad_oc"]).ToString();
                        //    //g.DrawString(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00"), fuente2, brsh, posicion2(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00")), top);//cantidad
                        //    g.DrawString(Convert.ToDecimal(cantidad).ToString("###,###,###,##0.00"), fuente2, brsh, posicion2(Convert.ToDecimal(cantidad).ToString("###,###,###,##0.00")), top);//cantidad
                        //}
                        //else
                        g.DrawString(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00"), fuente2, brsh, posicion2(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00")), top);//cantidad

                        g.DrawString(rw["unidad_oc"].ToString(), fuente2, brsh, 33, top);//unidad
                        des = rw["nomprod_oc"].ToString().Trim();

                        top_iva = 0;
                        string cod = "";
                        if (rw["prod_clave"].ToString() != "")
                        {
                            cod = rw["prod_clave"].ToString().Trim() + " " + des;
                        }
                        else
                        {
                            cod = des;
                        }

                        des = cod;

                        //06/11/2020 carga de area
                        if (rw["cargo_oc"].ToString().Trim() != "")
                        {
                            area = rw["cargo_oc"].ToString().Trim();
                        }
                        if (rw["prod_clave"].ToString().Trim() != "")
                        {
                            if (rw["factura_oc"].ToString().Trim() != "ALMACEN" && rw["factura_oc"].ToString().Trim() != "EXTERNO")
                            {
                                //CUANDO LA ORDEN NO SE DE ALMACEN Y EXTERNO
                                area = "";
                            }
                            else
                            {
                                if (rw["prod_clave"].ToString().Trim() == "N3619")
                                {
                                }
                                string a_l_m = "";
                                thisConnection.Open();
                                cmnd1 = thisConnection.CreateCommand();
                                cmnd1.CommandText = "SELECT A.alm_clave FROM tb_cat_empaques A " +
                                    "WHERE A.emp_clave = '" + rw["prod_clave"].ToString().Trim() + "'";
                                reader1 = cmnd1.ExecuteReader();
                                if (reader1.HasRows)
                                {
                                    reader1.Read();
                                    a_l_m = reader1["alm_clave"].ToString().Trim();
                                }
                                reader1.Close();
                                reader1.Dispose();
                                cmnd1.Dispose();

                                cmnd1 = thisConnection.CreateCommand();
                                cmnd1.CommandText = "SELECT A.emp_area, B.cargo FROM tb_cat_empaques A JOIN tb_cat_cargos B ON A.emp_area = B.id " +
                                    "WHERE A.emp_clave = '" + rw["prod_clave"].ToString().Trim() + "'";
                                reader1 = cmnd1.ExecuteReader();
                                if (reader1.HasRows)
                                {
                                    reader1.Read();
                                    area += "\tEq:" + reader1["cargo"].ToString().Trim();//reader1["emp_area"].ToString().Trim();
                                }
                                reader1.Close();
                                reader1.Dispose();
                                cmnd1.Dispose();
                                thisConnection.Close();

                                if (a_l_m == "01")
                                {
                                    if (area == "")
                                        area += "\tEq:GENERAL";
                                }
                            }

                        }
                        //fin 06/11/2020


                        if (des.Contains('\n') == true)
                        {
                            top_iva = top;
                            string cad1 = des;
                            string newest = "";
                            int cad_length = cad1.Length;
                            if (cad_length <= 55)
                            {
                                g.DrawString(des, fuente2, brsh, 50, top);//descripcion
                                string[] dec2 = des.Split('\n');
                                top_iva = top_iva + ((dec2.Length * 3)) + 1;
                            }
                            else
                            {
                                string[] dec = cad1.Split('\n');
                                //06-11-2020top_iva = top_iva + (dec.Length * 3);
                                foreach (string d in dec)
                                {
                                    if (d.Length >= 55)
                                    {
                                        //for (int y = d.Length - 1; y >= 0; y--)
                                        //{
                                        //    if (d[y].ToString() == " ")
                                        //        d[y].ToString().Replace(" ", "\n");
                                        //}
                                        string sub1 = "";
                                        string sub2 = "";
                                        string sub3 = "";
                                        sub1 = d.Substring(0, 54) + "\n";
                                        sub2 = d.Substring(54);
                                        if (sub2.Length >= 55)
                                        {
                                            string sub1_a = "";
                                            string sub2_a = "";
                                            sub1_a = sub2.Substring(0, 54) + "\n";
                                            sub2_a = sub2.Substring(54);
                                            if (sub2_a.Length >= 55)
                                            {
                                                string sub1_b = "";
                                                string sub2_b = "";
                                                sub1_b = sub2_a.Substring(0, 54) + "\n";
                                                sub2_b = sub2_a.Substring(54);
                                                sub2_a = sub1_b + sub2_b;
                                            }
                                            else
                                                sub2_a += "\n";
                                            sub2 = sub1_a + sub2_a;
                                        }
                                        else
                                            sub2 += "\n";

                                        sub3 = sub1 + sub2;

                                        newest += sub3;
                                    }
                                    else
                                    {
                                        newest += d.ToString() + "\n";
                                    }
                                }
                                des = newest.TrimEnd('\n');

                                //06/11/2020
                                string[] dec2 = des.Split('\n');
                                top_iva = top_iva + ((dec2.Length * 3) + 3);
                                //fin 06/11/2020

                                g.DrawString(des, fuente2, brsh, 50, top);//descripcion
                            }
                        }
                        else
                        {
                            if (des.Length <= 55)
                            {
                                g.DrawString(des, fuente2, brsh, 50, top);//descripcion
                            }

                            else
                            {
                                int contador = 0;
                                int acumulado = 0;
                                contador = des.Length;
                                if (acumulado == 0)
                                {
                                    string cadA = des.Substring(0, 54);
                                    g.DrawString(cadA, fuente2, brsh, 50, top);//descripcion
                                    acumulado = acumulado + 54;
                                }

                                contador = des.Length - acumulado;
                                if (contador <= 54)
                                {
                                    top = top + 3;
                                    string cadB = des.Substring(acumulado, contador);
                                    g.DrawString(cadB, fuente2, brsh, 50, top);//descripcion
                                    acumulado = acumulado + 54;
                                }
                                else
                                {
                                    top = top + 3;
                                    string cad0 = des.Substring(acumulado, 54);
                                    g.DrawString(cad0, fuente2, brsh, 50, top);//descripcion
                                    acumulado = acumulado + 54;
                                    contador = des.Length - acumulado;
                                    if (contador <= 54)
                                    {
                                        top = top + 3;
                                        string cad1 = des.Substring(acumulado, contador);
                                        g.DrawString(cad1, fuente2, brsh, 50, top);//descripcion
                                        acumulado = acumulado + 54;
                                    }
                                    else
                                    {
                                        top = top + 3;
                                        string cad2 = des.Substring(acumulado, 54);
                                        g.DrawString(cad2, fuente2, brsh, 50, top);//descripcion
                                        acumulado = acumulado + 54;
                                        contador = des.Length - acumulado;
                                        if (contador <= 54)
                                        {
                                            top = top + 3;
                                            string cad3 = des.Substring(acumulado, contador);
                                            g.DrawString(cad3, fuente2, brsh, 50, top);//descripcion
                                            acumulado = acumulado + 54;
                                        }
                                        else
                                        {
                                            top = top + 3;
                                            string cad4 = des.Substring(acumulado, 54);
                                            g.DrawString(cad4, fuente2, brsh, 50, top);//descripcion
                                            acumulado = acumulado + 54;
                                            contador = des.Length - acumulado;
                                            if (contador <= 54)
                                            {
                                                top = top + 3;
                                                string cad5 = des.Substring(acumulado, contador);
                                                g.DrawString(cad5, fuente2, brsh, 50, top);//descripcion
                                                acumulado = acumulado + 54;
                                            }
                                        }
                                    }
                                }


                            }
                        }
                        g.DrawString(Convert.ToDecimal(rw["precio_oc"].ToString()).ToString("###,##0.0000"), fuente2, brsh, posicion3(Convert.ToDecimal(rw["precio_oc"].ToString()).ToString("###,##0.0000")), top);//precio unitario
                        //g.DrawString(Convert.ToDecimal(dt2.Rows[i][7].ToString()).ToString("###,##0.00"), fuente2, brsh, posicion5(dt2.Rows[i][7].ToString()), top);//importe
                        g.DrawString(Convert.ToDecimal(rw["importe_oc"].ToString()).ToString("###,##0.0000"), fuente2, brsh, posicion5a(Convert.ToDecimal(rw["importe_oc"].ToString()).ToString("###,##0.0000")), top);//importe

                        //06/11/2020dibujar la parte del iva por producto
                        //if (Convert.ToDecimal(rw["iva_oc"].ToString()) > 0)
                        //{
                        //    if (top_iva > 0)
                        //        g.DrawString("I.V.A.: " + Convert.ToDecimal(rw["iva_oc"].ToString()).ToString("###,##0.0000"), fuente7, brsh, 50, top_iva);
                        //    else
                        //        g.DrawString("I.V.A.: " + Convert.ToDecimal(rw["iva_oc"].ToString()).ToString("###,##0.0000"), fuente7, brsh, 50, top + 3);
                        //}
                        //fin 06/11/2020

                        //dibujar la parte del iva por producto
                        if (Convert.ToDecimal(rw["iva_oc"].ToString()) > 0)
                        {
                            if (top_iva > 0)
                            {
                                g.DrawString("I.V.A.: " + Convert.ToDecimal(rw["iva_oc"].ToString()).ToString("###,##0.0000"), fuente7, brsh, 50, top_iva);
                                //g.DrawString(area, fuente7, brsh, 100, top_iva);
                                g.DrawString(area, fuente7, brsh, 75, top_iva);
                            }

                            else
                            {
                                g.DrawString("I.V.A.: " + Convert.ToDecimal(rw["iva_oc"].ToString()).ToString("###,##0.0000"), fuente7, brsh, 50, top + 3);
                                //g.DrawString(area, fuente7, brsh, 100, top + 3);
                                g.DrawString(area, fuente7, brsh, 75, top + 3);
                            }

                        }
                        else
                        {
                            if (area != "")
                            {
                                if (top_iva > 0)
                                {
                                    g.DrawString(area, fuente7, brsh, 75, top_iva);
                                }

                                else
                                {
                                    g.DrawString(area, fuente7, brsh, 75, top + 3);
                                }
                            }
                        }

                        string[] cad = des.Split('\n');
                        if (cad.Length > 1)
                            top = ((cad.Length) * 3) + (top + 3);
                        else
                            top = top + 3;

                        if (top >= 200)//211
                        {
                            g.DrawString("CONTINUA EN LA SIGUIENTE PAGINA...  ", fuente1, brsh, 50, 230);//ieps
                            e.HasMorePages = true;
                            hoja_nueva = true;
                            top = 0;
                            //counter = 1;
                            //counter = counter + 1;

                            counter++;
                            break;
                        }
                        top = top + 3;
                        counter++;
                    }
                }
                #endregion
            }
            else
            {
                //decimal sumatoria_mp = 0;

                //DataTable dt_orden = new DataTable("detalle_mp");
                //dt_orden.Columns.Add("cveprod_oc", typeof(string));
                //dt_orden.Columns.Add("nomprod_oc", typeof(string));
                //dt_orden.Columns.Add("nomlin_oc", typeof(string));
                //dt_orden.Columns.Add("cantidad_oc", typeof(string));
                //dt_orden.Columns.Add("precio_oc", typeof(string));
                //dt_orden.Columns.Add("importe_oc", typeof(string));
                ////detalle de ordenes de compra de materia prima
                //cmnd1 = thisConnection.CreateCommand();
                //query = "SELECT A.cveprod_oc, A.nomprod_oc, A.nomlin_oc, A.cantidad_oc, A.precio_oc, A.importe_oc, " +
                //    "A.cveprod_oc1, A.nomprod_oc1, A.nomlin_oc1, A.cantidad_oc1, A.precio_oc1, A.importe_oc1, " +
                //    "A.cveprod_oc2, A.nomprod_oc2, A.nomlin_oc2, A.cantidad_oc2, A.precio_oc2, A.importe_oc2, " +
                //    "A.cveprod_oc3, A.nomprod_oc3, A.nomlin_oc3, A.cantidad_oc3, A.precio_oc3, A.importe_oc3, " +
                //    "A.cveprod_oc4, A.nomprod_oc4, A.nomlin_oc4, A.cantidad_oc4, A.precio_oc4, A.importe_oc4, " +
                //    "A.cveprod_oc5, A.nomprod_oc5, A.nomlin_oc5, A.cantidad_oc5, A.precio_oc5, A.importe_oc5, " +
                //    "A.cveprod_oc6, A.nomprod_oc6, A.nomlin_oc6, A.cantidad_oc6, A.precio_oc6, A.importe_oc6, " +
                //    "A.cveprod_oc7, A.nomprod_oc7, A.nomlin_oc7, A.cantidad_oc7, A.precio_oc7, A.importe_oc7, " +
                //    "A.cveprod_oc8, A.nomprod_oc8, A.nomlin_oc8, A.cantidad_oc8, A.precio_oc8, A.importe_oc8, " +
                //    "A.cveprod_oc9, A.nomprod_oc9, A.nomlin_oc9, A.cantidad_oc9, A.precio_oc9, A.importe_oc9, " +
                //    "A.cveprod_oc10, A.nomprod_oc10, A.nomlin_oc10, A.cantidad_oc10, A.precio_oc10, A.importe_oc10, " +
                //    "A.cveprod_oc11, A.nomprod_oc11, A.nomlin_oc11, A.cantidad_oc11, A.precio_oc11, A.importe_oc11, " +
                //    "A.cveprod_oc12, A.nomprod_oc12, A.nomlin_oc12, A.cantidad_oc12, A.precio_oc12, A.importe_oc12, " +
                //    "A.cveprod_oc13, A.nomprod_oc13, A.nomlin_oc13, A.cantidad_oc13, A.precio_oc13, A.importe_oc13, " +
                //    "A.cveprod_oc14, A.nomprod_oc14, A.nomlin_oc14, A.cantidad_oc14, A.precio_oc14, A.importe_oc14, " +
                //    "A.liquidacion, A.fecha_recoleccion, A.fecha_recepcion, B.cfdi, B.tipo " +
                //    "FROM tb_mstr_ordencompra A JOIN tb_oc_cfdi B ON A.numero_oc = B.numero_oc WHERE A.numero_oc = '" + or + "'";
                //cmnd1.CommandText = query;
                //reader1 = cmnd1.ExecuteReader();
                //if (reader1.HasRows)
                //{
                //    while (reader1.Read())
                //    {
                //        grado = reader1["liquidacion"].ToString().Trim();

                //        if (reader1["cveprod_oc"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc"].ToString().Trim(), reader1["nomprod_oc"].ToString().Trim(), reader1["nomlin_oc"].ToString().Trim(),
                //                reader1["cantidad_oc"].ToString().Trim(), reader1["precio_oc"].ToString().Trim(), reader1["importe_oc"].ToString().Trim());

                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc1"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc1"].ToString().Trim(), reader1["nomprod_oc1"].ToString().Trim(), reader1["nomlin_oc1"].ToString().Trim(),
                //                reader1["cantidad_oc1"].ToString().Trim(), reader1["precio_oc1"].ToString().Trim(), reader1["importe_oc1"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc1"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc2"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc2"].ToString().Trim(), reader1["nomprod_oc2"].ToString().Trim(), reader1["nomlin_oc2"].ToString().Trim(),
                //                reader1["cantidad_oc2"].ToString().Trim(), reader1["precio_oc2"].ToString().Trim(), reader1["importe_oc2"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc2"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc3"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc3"].ToString().Trim(), reader1["nomprod_oc3"].ToString().Trim(), reader1["nomlin_oc3"].ToString().Trim(),
                //                reader1["cantidad_oc3"].ToString().Trim(), reader1["precio_oc3"].ToString().Trim(), reader1["importe_oc3"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc3"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc4"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc4"].ToString().Trim(), reader1["nomprod_oc4"].ToString().Trim(), reader1["nomlin_oc4"].ToString().Trim(),
                //                reader1["cantidad_oc4"].ToString().Trim(), reader1["precio_oc4"].ToString().Trim(), reader1["importe_oc4"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc4"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc5"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc5"].ToString().Trim(), reader1["nomprod_oc5"].ToString().Trim(), reader1["nomlin_oc5"].ToString().Trim(),
                //                reader1["cantidad_oc5"].ToString().Trim(), reader1["precio_oc5"].ToString().Trim(), reader1["importe_oc5"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc5"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc6"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc6"].ToString().Trim(), reader1["nomprod_oc6"].ToString().Trim(), reader1["nomlin_oc6"].ToString().Trim(),
                //                reader1["cantidad_oc6"].ToString().Trim(), reader1["precio_oc6"].ToString().Trim(), reader1["importe_oc6"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc6"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc7"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc7"].ToString().Trim(), reader1["nomprod_oc7"].ToString().Trim(), reader1["nomlin_oc7"].ToString().Trim(),
                //                reader1["cantidad_oc7"].ToString().Trim(), reader1["precio_oc7"].ToString().Trim(), reader1["importe_oc7"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc7"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc8"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc8"].ToString().Trim(), reader1["nomprod_oc8"].ToString().Trim(), reader1["nomlin_oc8"].ToString().Trim(),
                //                reader1["cantidad_oc8"].ToString().Trim(), reader1["precio_oc8"].ToString().Trim(), reader1["importe_oc8"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc8"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc9"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc9"].ToString().Trim(), reader1["nomprod_oc9"].ToString().Trim(), reader1["nomlin_oc9"].ToString().Trim(),
                //                reader1["cantidad_oc9"].ToString().Trim(), reader1["precio_oc9"].ToString().Trim(), reader1["importe_oc9"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc9"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc10"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc10"].ToString().Trim(), reader1["nomprod_oc10"].ToString().Trim(), reader1["nomlin_oc10"].ToString().Trim(),
                //                reader1["cantidad_oc10"].ToString().Trim(), reader1["precio_oc10"].ToString().Trim(), reader1["importe_oc10"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc10"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc11"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc11"].ToString().Trim(), reader1["nomprod_oc11"].ToString().Trim(), reader1["nomlin_oc11"].ToString().Trim(),
                //                reader1["cantidad_oc11"].ToString().Trim(), reader1["precio_oc11"].ToString().Trim(), reader1["importe_oc11"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc11"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc12"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc12"].ToString().Trim(), reader1["nomprod_oc12"].ToString().Trim(), reader1["nomlin_oc12"].ToString().Trim(),
                //                reader1["cantidad_oc12"].ToString().Trim(), reader1["precio_oc12"].ToString().Trim(), reader1["importe_oc12"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc12"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc13"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc13"].ToString().Trim(), reader1["nomprod_oc13"].ToString().Trim(), reader1["nomlin_oc13"].ToString().Trim(),
                //                reader1["cantidad_oc13"].ToString().Trim(), reader1["precio_oc13"].ToString().Trim(), reader1["importe_oc13"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc13"].ToString().Trim());
                //        }
                //        if (reader1["cveprod_oc14"].ToString().Trim() != "")
                //        {
                //            dt_orden.Rows.Add(reader1["cveprod_oc14"].ToString().Trim(), reader1["nomprod_oc14"].ToString().Trim(), reader1["nomlin_oc14"].ToString().Trim(),
                //                reader1["cantidad_oc14"].ToString().Trim(), reader1["precio_oc14"].ToString().Trim(), reader1["importe_oc14"].ToString().Trim());
                //            sumatoria_mp = sumatoria_mp + Convert.ToDecimal(reader1["cantidad_oc14"].ToString().Trim());
                //        }

                //    }
                //}
                //reader1.Close();
                //reader1.Dispose();
                //cmnd1.Dispose();

                //ordenes.Tables.Add(dt_orden);
            }




            //DATOS SAT
            g.DrawString("DATOS DE FACTURACION:", fuente2, brsh, 50, 216);
            g.DrawString("Uso de CFDI: " + cfdi_desc, fuente2, brsh, 50, 219);
            g.DrawString("Forma de pago: " + pago_desc, fuente2, brsh, 50, 222);
            g.DrawString("Metodo de pago: " + tipo_desc, fuente2, brsh, 50, 225);
            //FIN DATOS SAT

            g.DrawString("SOLICITANTE", fuente2, brsh, 50, 235);//solicitante
            g.DrawString("REQUISICION", fuente2, brsh, 50, 240);//requisicion
            g.DrawString("ELABORO", fuente2, brsh, 50, 245);//requisicion
            g.DrawString(solicitante + " " + solicitante_desc, fuente2, brsh, 75, 235);//solicitante
            g.DrawString(requisicion, fuente2, brsh, 75, 240);//requisicion
            g.DrawString(elaboro, fuente2, brsh, 75, 245);//elaboro

            if (hoja_nueva == false)
            {
                g.DrawString("I.E.P.S. ", fuente1, brsh, 155, 210);
                g.DrawString("Sub-Total ", fuente1, brsh, 155, 215);
                string signo = "$";
                if (moneda == "E" && (factura == "EXTERNO" || factura == "ALMACEN"))
                    signo = "€";

                if (descuento == "")
                {
                    desc_importe = "0.00";
                    descuento = "0";
                }
                g.DrawString("Desc " + descuento + "%", fuente1, brsh, 155, 220);
                g.DrawString(signo + " " + Convert.ToDecimal(desc_importe).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(desc_importe).ToString("###,##0.0000")), 220);//descuento

                g.DrawString("I.V.A. 16%", fuente1, brsh, 155, 225);//iva
                g.DrawString(signo + " " + Convert.ToDecimal(iva).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(iva).ToString("###,##0.0000")), 225);//iva

                g.DrawString("Ret IVA ", fuente1, brsh, 155, 230);//retencion IVA
                g.DrawString(signo + " " + Convert.ToDecimal(retiva).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(retiva).ToString("###,##0.0000")), 230);//iva

                g.DrawString("Ret ISR ", fuente1, brsh, 155, 235);//retencion ISR
                g.DrawString(signo + " " + Convert.ToDecimal(retisr).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(retisr).ToString("###,##0.0000")), 235);//iva

                g.DrawString("Cedular ", fuente1, brsh, 155, 240);//Cedular
                g.DrawString(signo + " " + Convert.ToDecimal(cedula).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(cedula).ToString("###,##0.0000")), 240);//iva

                g.DrawString("Total     ", fuente1, brsh, 155, 245);//total
                g.DrawString(signo + " " + Convert.ToDecimal(ieps).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(ieps).ToString("###,##0.0000")), 210);//ieps
                g.DrawString(signo + " " + Convert.ToDecimal(subtotal).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(subtotal).ToString("###,##0.0000")), 215);//subtotal
                g.DrawString(signo + " " + Convert.ToDecimal(total).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(total).ToString("###,##0.0000")), 245);//total

                //g.DrawString("I.E.P.S.  ", fuente1, brsh, 155, 225);//ieps
                //g.DrawString("Sub-Total ", fuente1, brsh, 155, 230);//subtotal

                //string signo = "$";
                //if (moneda == "E")
                //    signo = "€";
                //g.DrawString("I.V.A. 16%", fuente1, brsh, 155, 235);//iva
                //g.DrawString(signo + " " + Convert.ToDecimal(iva).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(iva).ToString("###,##0.0000")), 235);//iva

                //if (descuento == "")
                //{
                //    desc_importe = "0.00";
                //    descuento = "0";
                //}
                //g.DrawString("Desc " + descuento + "%", fuente1, brsh, 155, 240);//descuento
                //g.DrawString(signo + " " + Convert.ToDecimal(desc_importe).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(desc_importe).ToString("###,##0.0000")), 240);//descuento


                //g.DrawString("Total     ", fuente1, brsh, 155, 245);//total
                //g.DrawString(signo + " " + Convert.ToDecimal(ieps).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(ieps).ToString("###,##0.0000")), 225);//ieps
                //g.DrawString(signo + " " + Convert.ToDecimal(subtotal).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(subtotal).ToString("###,##0.0000")), 230);//subtotal
                //g.DrawString(signo + " " + Convert.ToDecimal(total).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(total).ToString("###,##0.0000")), 245);//total

                if (moneda == "P" || moneda == "N")
                    g.DrawString("M.N.", fuente1, brsh, 165, 245);
                else if (moneda == "D")
                    g.DrawString("U.S.D.", fuente1, brsh, 165, 245);

                else if (moneda == "E" && (factura == "EXTERNO" || factura == "ALMACEN"))
                    g.DrawString("EUR.", fuente1, brsh, 165, 245);
                else
                    g.DrawString("U.S.D.", fuente1, brsh, 165, 245);


            }

            //string[] DATOS;
            //DATOS = lblAutorizado.Text.Split('*');
            string log = autorizo;//DATOS[0].ToString();
            //string fch = DATOS[1].ToString();
            if (log == "C")
            {
                g.DrawString("CLAUDIA MORENO", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.C;
                g.DrawImage(img, 135, 242, 50, 30);
            }
            if (log == "MDELRIO")
            {
                g.DrawString("MAURICIO DEL RIO", fuente1, brsh, 143, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.MDELRIO;
                g.DrawImage(img, 138, 246, 50, 30);
            }
            if (log == "OLIVIER")
            {
                g.DrawString("OLIVIER JARIEL", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.OLIVIER;
                g.DrawImage(img, 130, 251, 70, 17);
            }
            if (log == "RICO")
            {
                g.DrawString("LEOPOLDO RICO", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.RICO;
                g.DrawImage(img, 130, 247, 60, 25);
            }
            if (log == "ALDO")
            {
                g.DrawString("ALDO SOTO", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.ALDO;
                g.DrawImage(img, 130, 247, 60, 25);
            }
            if (log == "JAVIUSA")
            {
                g.DrawString("JAVIER USABIAGA", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.JavierUsabiaga;
                g.DrawImage(img, 130, 247, 60, 25);
            }
            if (log == "ADMINISTRA")
            {
                //leer archivo de texto
                string text = "aQBWAEIATwBSAHcAMABLAEcAZwBvAEEAQQBBAEEATgBTAFUAaABFAFUAZwBBAEEAQQBQAGcAQQBBAEEAQwBnAEMAQQBZAEEAQQBBAEEAaABEAEsARwBSAEEAQQBBAEEAQgBHAGQAQgBUAFUARQBBAEEATABHAFAAQwAvAHgAaABCAFEAQQBBAEEAQwBCAGoAUwBGAEoATgBBAEEAQgA2AEoAZwBBAEEAZwBJAFEAQQBBAFAAbwBBAEEAQQBDAEEANgBBAEEAQQBkAFQAQQBBAEEATwBwAGcAQQBBAEEANgBtAEEAQQBBAEYAMwBDAGMAdQBsAEUAOABBAEEAQQBBAEMAWABCAEkAVwBYAE0AQQBBAEEANwBEAEEAQQBBAE8AdwB3AEgASABiADYAaABrAEEAQQBBAHQAWABrAGwARQBRAFYAUgA0AFgAdQAyAGQAZABYAGQAVQAyAGIAcQB2ACsAMQB2AGMALwA2ADYATgBjAC8AYwA1AFcAMwB2AHYANwB0ADAATgBqAFQAZgBlAHUARgB2AGoATABzAEUAOQBCAE4AZgBHADMAZAAwAHQARQBEAFEAaABFAEIASwBTAFEAQwBCAEMAMwBKAE8ASwBsAGIAdAA3ADEAWABOAFgAZwBIAE8AQQAwADAAMQB2AEkARgBVAGgAZwBmAG0ATQBVAFMATgBoAEoAYQBtADEAVwBMAFYAKwA4ADUAWAA1AHoAbgBkACsASgBSAEEASQBCAEEASwBCAFEAQwBBAFEAQwBBAFEAQwBnAFUAQQBnAEUAQQBnAEUAQQBvAEYAQQA4AEcAVgBoAGMAZwBZAHgAdQAwAEYAbgA5AGEAQwB6AHUAZABGAGEAcABaAGYARgBqAGMAbABxADUAOQBXAHYAQwBBAFMAQwBwAG8AegBWAEgAVQBSAG4AOABhAEUAeQBlAEYARABvAGYAQwBqADAASABnAHgAMgA2AFoAZwB0AEkASQBuAFoASgB3AGsAOABpAE4ASABwAHgAKwBvAEoAQwBGAEUATABCAEUAMABGAHkAZQBCAGkAawBFAFMAcQBOAEgAbQBvAHEAWAA5AFoAZgBaAFMAYgBBAGgAVABwAGcAcABSAEwAUQBwAGIAcgB2AFMAOQBFAGIASABJAEcAcwBMAGkARQBlAEEAVwBDAEoAbwBkAEwAcwByAFIAbQBzAHgAKwBOAFAAawBCAHgAdABZAGwAeQBqAFkAOQA4AFIAWQBBAE0AbQBaAHUAYwBhAGkAKwBWAE8AagA5AGEASgAyACsASgAxACsAbAAyAEMAegBFAEwAQgBFADAAWgByAGMAcgBPADQAMABJADMAcwBkAGwATwBrAGcAcgB0ADUATgBaADYAcQBkAEkASABNAFUAbABXADIAKwBvAEMAaQArAFIAUwB2AC8AcABWAGcAVQBEAFEAMQBGAEYAYgBQAEIAUQBvAFAASwBTAFYAZQA3AGkAWAA1AFMAQwA1AE0ASQBCAE0ANgAwAE4AcgBFADAASQBXAEMASgBvAEYALwBvAEQAbAB2ADgAUwBxADAAMABKAGgAZQBaAEQAYgBxAFIAWgBpAEgAOQB0AEoAeQB2AFMAUgBWAFIAeQBrAFEAaABIAEUANgBnAGsASwBVAFEAcwBFAHoAUQBHAEMATAAwAFYAdABrAGQAegBxAFUAaQBVAGsANQBuAHUANQBuAG0ASABqAGYAcABtAFQAQQBtAE8AQQBuAE4AbwBnAHQAVgBZAHcAKwA0AFcAbABGAGcAaQBhAEYAUQA2AEgAZwA0AHcAQwBpAEgAdgBzAEoAQwA3AGQAUgBXAEsAQgBsADIAeQA1AG4AdwBxAHQAUwA0AGgAWgBJAEcAaQBPADYASwB5AFMAaQBDAHYAZABYAEkAaABYAGsAVgBEAGcASgA3AFAASwBRAHEAMwBaAEoAdwBRAHQARQBEAFIAbgBzAGkAcwBkAFgATAB4AHYANQBVAFMATQBsAHMAdwB5AEgAMQByAEoANwBYADcAMQBJADQARgBBADAAQgB5AFIANgA5AHkAawA1ADUAbAA1AG0ARwBiAG4AVQBhADYATgBQAEYAVQBBAHQAVgA4AEkAVwB5AEIAbwB0AGwAZwBzAGIAcwBxAHEAbgBTAFIAbQBtADMAbABjADQAYQBiAE8ANABzAGYAdQA4AFEAcABSAEMAdwBUAE4ARgBhAHMAcgBnAE0AcgBpAHAAVQBMAHYAbwA4AHIAawBSAGUAYwBTADAAMQBnAEMAUQBiAFAARwA1AHYASgBUAFoANQBJAEUAcgBYAFYAagBGAGwAVgBqAEEAcwBIAG4AZwBXAFMAZwBLAFYAYwA2AEsASgBRAFoAcwBEAGgARgA5AGwAcwBnAGEAUABiAFkAZwBoADcAVQA5AGcAQQB5AGsANQBOAFMAbgBRAGUARgBWAGIAagBnAEEAcwBGAG4AZwBkAEgAbQBKAFYAZABtAEoAYQAvAGUAWQB2AHUARQBzAEEAVwBDAHoAdwBLAHoAdwAwAGUAZAB4AHYAbQBpADQAYwBHAHIAUQB3AEsAQgA0AEgATgBBAGIALwBPAGcATgBZAHQAeQBVAFkASABnAHMAOABQAG0ARgBuAFAAVwBBAG8ARgBBAEkAQgBBAEkAQgBBAEsAQgBRAEMAQQBRAE4AQgBaAG0AdQAwAGYARQA0AFEASgBCAGMANgBPACsAYQA4AHEARgBhADkAbgBVAHQAeABOACsAZABlAGgAWABwAEQAdwBQAE0ARwArAEQAagBLAGMAeQBDADgANgBnAGEATwA0AHYARQBEAFEAYgB6AEUANQBZAHUATwB3AFUAVwB1AE8ANwBDADEAWQBXAHIAYQAvAGsANgA2ADYAcAByAEQAbABZADEAVwBqAGkATABpADEAMwBzAHYAZABrAEsAZgBrADEAZQBqAEcAZwBDAEEAUQBOAHcAZQBoADAALwBrAHAARQBRAFYANAAzAE8AeAB3ADcASgBaADQATwBBADIANwBRAHUAdAB1AE4AUgBoAEcAYgBCAHoATgB6AGwANQBmAHcAUAAvADYAYwB4AEoAdwBOAGgAVQBMAGcAQQBrAEUANAArAGEANwBsAFcAbgBvAE4AUAA4AC8AZgB2AGoAMgBOAHoAdgA1AGEAKwBPAEgAaQBYAGsAWQBGADMANwBkAEwAcAAwAFcAdgBTADMAVABvAG0AWQBMAEIASwA4AEkAQwBnAFMAQgBzAC8AUABXADcAMgBRAHkAZABGAHMAMwBYAEwAYQA1AHgAUAB5AFUAOQA3AEcASQBiAE8AZgBNAHEATABUAHYAbAA4AFcAMwBQAEcALwB6AFEATgBZAFUAbgBCAFQASQBoAGMASQBFAGcAWABLAHoAYgBtAFUATAB2AEMAZABGADgAMAB6AGEAVgBuAEQASgA1ADIATQBYADIAcAA3AGIASAArAFUAZQBYAHAANwBRAGQAOABVAGcASwBEAFQASwBKAHYAbABjAGkAQgBDADQAUQBoAEkAcwBEAFoAMABwAHAAMABmAGMASwBQADMAUQBwAHAAVQB4AGwARABLAHYAWQA2AHQAcwBtAC8ANgA5AC8AbgBxAGIAZABjAE0AbABGAEgAeAA1AEgAaAA2AEgAUAAyAEgARwBvAFEAQQBoAGMASQBBAGcAWAAyAHcANQBsADgAOAA5AHUATgAvAG0AKwA4AHkAUABrAHAAdgBEAE8AaAA5AHYAdABkAHYANwBjAE0AWQBhAE8AbwAwAHIAbwBNACsAZwB4ADMAdwA3AE4AWgBmAEUAdQBrAFcAZwBUAEMATQBMAEcAaQBTAHMAVgB0AE8AcAB6AG0AegArADIAaQBLAEYASwBhAHcAMgA3ADIATAA3AHAAZgBZADkAZQAwACsAVwBNAG4AbABKAE0ANgAzAEYAbAB6AE4AeQBZAEwAUQBRAHUARQBJAFMATAB4AEcAZABPAHUAbwAxAEkANABrADgAdABiADEARgBVAG8AdwAyADcAMgBBAFkAdgByAEsATAB2AFAAQwAyAEQAeAArAGYAUQBZAFYAbwB0AGsAZgB0AEwAaABjAEEARgBnAHYAOQBFAHIAVABLAEYAVgBCAEEAcABtAFMANQArADYASABXAGIAcgA5AHYAZABKACsAVgA1ACsASQB0AGQAZgBvADYAcwBGADcAaQBHAGMAVQB0AHEAKwBXAFoAbwBEAHAATwBXAFoAdwBxAEIAQwB3AFEAVgBNAGoAbgBWAE4AYQBxAFEAaQA2AEcANABBAGkAawBHAHYAOABqAC8AYgBYAG0AZABpADcAZQB6AHcAaQA2ADIAQwBVAHUAcQBhAFQAYwA4AGwAMwA0AEwAUwB1AGsAOABxAHAAVABGADYANAB1AEUAdwBBAFcAQwBjAEcARwB3ACsAVwBqAGIALwB4AHIALwAxAGoASwBXAGsAMQBlAGYAaABsADEAcwBzADkAZgBKAGEAVABzAHMAaAA5AEYAcgBWAFgAUQBZAFUAYwBTAEMATgBhAEgASgBvAGwAdQBEAG8AcABXAHoAUQBQAEEAcgBqAEUANAA3ADMAVQBmAGUANQBkAHUAdQBXAFIAdwA0AG4AUgBaADIAawBVAHkASgBVAHQASgA3AFcAagBVAEwARAAxAGwAbwBOADYAeQBBAGkATQBpAEcASgA5AGwAeQBhADEAeQBzAFAAYQBuAEcAWgBMAFEASgBrAFEAdQBhAEQANQBWAHkAZAA5AGcAZgBXAEoAUABMAFMAKwA5AHgARAAvAG0AbQBXAHgATABMADEAegAwAE8AKwAvAGsAbQBiADcATABTAGIAMQBZAEYAawB6AFoAbwA2AEQAVgBOAHgAWQBxAGQAdQBRADAAKwA1ADcAegAxAFoAYgBRAGEAVwBZAEMAOABUAHQATgBvAEEAdABmAFoAaABjAGMAZwBhAEEAQgBhAGEANQBBAHQAZQA2AE4AUgA2AFgANgA5AFcAQwBTAFUAMQBPAGcARAA5AEoANgBRAHoARgArADcAWAAyAGQAQgBaAEgAaABqADgARABxAFYAbABSAEcAUwB3AEkAYwB0AHEAbQBUAE8ATgBnAHUAOQBaAHgAbgBZAGQATwBKADUAZwA4ADgANQBLAHEASwBXAEgAOABlAFgAVQBGADkASQA4ACsAcABRAFcATQBrAHIAZABUAEYANAAzAEEATQBXAHIAcgAwAHQAUgBDADcANABjAE8AcgBYAGIANgB1AE4ARABtAHkAZQBRAE4AZwBmAG8AQgBxADkAagB5AEUAegBVAHYAaABmAHIAVQA4AHcAWgAwAG4ARAB4AGYAWgA3AFYATgBVAFoARwBSAGkAbABZAGQAeQB5AE8AaQBhAHYAcQBxAFAAdAB5AEMASwBPADMAQwB4AHUAOABEAG4ANwBqAHkAMQBtADMARgBwAGQAbwA0AG4AdABiAHEASwBEAGYAMwBaAE0ANQBZACsAdABUAGwATwBwAEUAVwAyAG0ALwB6AHQARwBaADUAQgBqAGwAeQBzAHAAawBZAFcALwByAHEASgBaAG8AdABEAFkAMABSAG8AYQB4AHgAcgBWADAAMgBmAFUAWgBmADYAdAAxAFEASAA2AEQAWQA0AE4ANgB6AG4AbABLAGcAdQBEAGwAMgBxAFkAcwA5ADcASQB6AC8AUAB5AGEAVABNADgAaAA1AE4AMwBHAHkAWgB3AG4AYwB2AE8AbQBOAG0AMQBUAFAANABsAHYARwBXADIATwBsAGMAQQB1AGUATABsAGcATAB2AC8AZgBCAFgALwAwAGUAWQBDAGYAMgBsADEAbgBxAGYAWgBJAHUANQAvAEUAegBjADIASABxAFQAWgArAFAAcgBIAHEAKwB3ADcAbQBTAC8AdQB6AFcAOQBoAHMAVABWAHUAZgBOAGUAeAB6AHoARQBwAEIAagA5AFAANgAvAFoAWAB3ADMAcgBlAFMAcgBtAFoAWABoAEcAVgByAE4AbABqAFkAZgBLAGEAVwBsAG8AUAB6AGUAYgB1AG8ANABZAHYATgBsAG0AMAB1AFkAcgB4AEcAegA1ADgAcQBXAHUARgA5AHYAMgB0ADcANgBIAHIANQBYAFEAZgA4AEoAagA3AGEAVgBhAHUAeABKAG4ANAA0AHcALwBSAC8ATABYAE4AWgBhAEwAdgBoAHIAOAA0AEsATAAvAFkAVABYAEoARwBBAEkAdQA3ADYAYgBmAFcAYwB1AEwAZwA1AEwAVQA2AC8AdABnAG0AaABpAFUAYgBFADUAcgA4ADkAVABZAGEAVABzAGUAbgA2ADAALwBlAHMAZgA4AEoAVwB2AGEASgA0AFUAOQAvAHUAUgBqAFcAYQB5AGkAcwBOAHYATABUADEAQQBvAGkAbwBoAFQAMABuAFYAdgBJAGoANgBNAHEAZQBKAHAAZQAwAGUAQgB6ADcAcgBwAFEAUQBzADkAWgBEAGsAcQByADcAZgBqADUAMQAyADUAaABjAFQAbABNAFgALwBhAFUAbgB5AGIARwBzAGYATgAwAHoAWAB1AGQAUAAyAHAAWABFAGYALwBzAGwAcwBxAE8ARQB5AFgAYwBUAE4AVAB6AEgAeQAwAHYAOABOAGMATwA5ADEAaQB4AEwAYgB4AGgAVABUADAARAB4ADkAegBsADcAOQAwAFMATwBSAHUAbgBDAFAAdQA1AFEAcwBIAE8ARQB6AEwAKwAvAGYAdgBiAEwARgBuADMAbwBGAGwAYwA3ADIAZgBQADQATQBrAHgAZgBQAFAAVABSAFQAcAAxAFMAZwB6AHIAQgA1AEoAZABhAG0ARABJAFUAaABNAHoAVgArAG4AcABQAGEAKwBFAGwAawBOAEsASwBDAGgAcQBlAE8AYgA3AGIAcgBxAGUAOQBtAE8AcgBTAGMANQA2AHYAegBnADgAYwBsADgATgAzAC8AUwAvAHgAMAA5AGoAUwAyAGoAVgBPAHcAMgA1AEYAQgBLADkAKwB0AEUANwBPAFgAaQAxAG4ARAArADEAdQBzAGUATwBZAHoASQBlAHAAbgB2ADQAYwA5AHMAcgB0AE8AbQBYAHkAZABRAGwAVAA4AEoANgB6ACsAcgBwAFAAZgBvAFIAZgArAHkAYQB4AG8ALwBEAEwAbQBDADEATgAvADMAOQA0AGsAYgBQAFMATwBCAHYAYgBSAE0ANABHAFoAMwBSADUASwArADEAVQBYAEIAOABvAHEANgBtAEQAcQBlAFgAagBBAEkAWABIAFkAYwBuADgASgBmAHUAZAAyAGoAZgArAFQANAB1AFgALwBoAGkAMgBRAGUAcABjAGcAWgBHADYAUgBpADkAdQBKAEoAKwBrAFcAWAAwAGoARgBCAFMATABXADkANAByAHUARgBwAHEAWQAyAGgAQwB6AFYAcwBQAC8AcQB2AEIAdwB1ADUAeABrAGUAbgA4AFkAOQBaAGYAVgBoAEcAYwBxAGEAUAByADcAdgBlADUAMQA3AEcAdgA0ADYAagBIACsAUQBvACsASwA1AEwAQQBxAGUAdQBHAFUAbgBNAGQATgBHAHkAZAB3AHkAdABCAHoAegBqADUANABoAEgAWQBmAC8AcwB6AHQAKwB1ADQAKwA4ADkAYgAvAEwAdgBMAGMANABSAEUAOQAzADAAMQA4ADgAdgBXAHAAZgBQADEAKwAzAHYAYwAvADYAMgBXAEUAagAwAGwAYQBNAEoAeABGAFUALwA5AHIAMQBFADIANABIADMAbQBEAEkAcgBQAEMATwB1AHoALwBkAFMAUQBOAGMAZgBxAEcAZwAvAHUAbwB6AFIANgA5AFIAMABuAC8AbQBVAEEAZQBPAFYAbABLAHMALwBQAHQATgBLADgASABWAGQALwBzAEgAagBoAGIAUwBjADgAcAB6AE0AdwBwAGMARABsAEMATgBvAHgAUgBQADQAdABYAEMAegB5AC8AMQAwAG4AMQBqAEIANwBoAGcAegBGAGsAZQBRAFkAYQBPAHoATwBYAFMAdAArAHEAMwBmAEEAegAyAEIATgA5ADYANwBuAHAAaQA0AEgATABwAE8AcQBXAFgATQB1AG0AZgBzAHUAVwBoAGsAMABMAFEAYQAvAHQARQA3AGkAMQA0AFQARwBxAGUAWAAzAGQAegBJAHgALwB5AGYAMQB1AGMAWgBNAGkATwBkAG8ATgBmAHcANABwAHcAVwBLAFMAQgA1ADgAYwBNAG0AeAB0AEkAdABoAGYAegBIADkANwBkADQAVgBpAEsANgA5AFgAeABsAGQAdwBaAEkAVABBAHAALwBxADYAVABmAG8ALwBWAFAAcAArAGsAdwA1AEEASABEAHgAbwBTADMAMABPAFgAYwB6AFYAcAArAG0AaQA2AEoAWgBMADIAYQBYAGgARQBGAEwARgBoAHYAUQBtAGsATwB6AFEAQwBYAFgANgBhAG0AMwBUAFEAdABNADUAYgBWAFkAWABhACsAKwB6ADAAcgBGAFQAQgBvAFIAaQBYAHIAegBpAHEAeABCAEkATABNAFgARgBiAEYAbABpAE4AdgBDAC8AeQAzAFcASABXAGcAZwBLADQAVAA4AHgAZwB3AHEANQBnAEoAUwA1AHcATQBuAGEAUABnAHgANQBIAEoALwBOAEQAegBBAG0AcgBqAHUAOQB0AFMAaAA0AHIAQwBjAGkAZgAvAHIAOQBVAGUAZQBvADEAOQBGAHYAWgB6AE4AWgBRAFoAVQBlAG4AOAB1AFcAVQA4AGUAZABYAGgAVAAwAEEAMgBhAGEAeQBPAHAAagBHAEgAKwBrAFAAWABFADcAUQBaAEUARQBlAHYAZwBmAEYAaAB2AFoANgByADkAMQBTAE0AWABtADIAbgA5ADkAdwBTAGUAawB5AFUAcwBXAEYALwBhAE4AMwBOAGkAOABrAG0AZQBvAHoAUgAvAFcAWQBMADYARQBEAHcAWgBaAGEAOQB2AHMAWgBnAFcAbABRAE8AcwA3AGIASQAwAEEAVgBnAHoAawBZADUAaAB5AC8AOQAvAG8AUAA0AEwARgB2AEQARAB5AE4AeQBPAFIAKwBuAFkATwA4ADUASQA3ADAAbgBTAFEAUABWADUARQBMAHAAWABJADkAcAAwAFMAVQBhAGgAVAA3ADgAQQBxADkAbgAvAEoAeQA3AHQATwBxAFQAZwBNAFUAZQAvAHYAcQBJAGgAagBCADQAVQBwAHcAVQBnADgAYwBqAHQAMwAvAEIARwAxAHUANgBYAEUAMQBuAHUAOQA1ADYAQwA5ADUAKwA4AEgAMABHAEQARQA4AEsANgB6AFYAZABpADkAYwB3AFoASgBtAFcAbgByAE8ATAA2AEQAZgBaAHcAUABXAGsAMABLADgAawAyADMAQwArAGgARQA0AFQAbgBLAFEAKwBmADMAZABzAG4ALwBEAGMASwBsAG4AZwBVAHUANAA4AEMAOQBCADcAVwBoAHAAUABTADkALwA5AFcAZABSAHEAUABJAHcAYQAvAFUAUQBLAEwAYQByAFEANgBIAFMAWQBmAFcAYQBpAEQAdABmAFMANwB1AGMAVQBPAHYAZgBQADUAdABzAGYAcgAxAEQAVABDAEEATAAzAGUAYQAyAGMAdgBhAHIAaABqADYAMQB2ADgAeQBpAHQATAB1AHoAbgBhAHcAZwA5AGYANAA3AGgAdQB5ADUAeABtAEcAbgA2AEMAYwBHAHcAbwBUAEQAWgBNAFQAZQBSAHgAUgBIAGYAZABUADEATwArADQANgBIAGEAZAB2ADcAYgB0AGkAdQB4ADQASwBUAGcANQBmADAAOQBJACsAbwBvAGQAMwBRAFMAbgA0AGMASwBnAG0AcgBKAEwAUgB0AG0AZwBPACsAbAArACsAMwBhAGEAKwBDAHkAVgBFAHEAcwB1AFEATwB6AFAANQBmAEMAOQAzAGcARABqAEIAcQBjAFQARgBkAHAAeQBxAFkAdQBxAG8AWQBpAC8AVwBsAFIAWABRAEgAMwA5ADYASQBRAGEAUAAzAFMAQgBZACsAbQB4AFkAagBUAGMAVABGAHYAVQA3AGcAeABTAFMANAArAGEAWgBYAEYAaQAyADYAcAAvAEYAOQAxAHcAdABrAFYAegBYAE8AZwB4AHgAMwBYADgAdgBYAFAAOQB4AGwAMQA2AFUAQwA2AFcANAAyADMAUQBLAGIAMwBoAE8AdQAwAG0AVgBRAGEAcABPADkAdgByAEIAagBrAFIANAB3AHIAZQBRAHIAYQB0AFUATgBiADkANQBnAGMAegBRAHMAaABuADMAMgAzAE0AWABmAE8AbAA2AGsAbgBmAFMAZwAvAHIAbABUAE4ARQBaADMAKwBCAEkAMwBXAHcANgByADYAVABLAHUAbABLADUAagBxAHgAaQAzAHUASQBSAEsAWABYAGoATwBWAFcAMwAwAE0AMwArAGoAaQBvAGwATAByAE8AeQA1AFoATwBWAFIAcwBaAE0AUwBoAGYAdABGAG8AWQBqAEcANwBDAFUAbABUADgAZQBDAEwAZQBXADAANgBsAGYAQwB3AGwAOQBrAHEAQwAxAHYAWAA0AGMAUABMAFYAbQAxAEgAbQBZAHMAVgA5AE4AOQBRAEQAbwBKAHEAVwA4AG4AQQBtACsAbgB1AE8AZwAwADgAVABuAHQAaAB6ADIAagAvAGEAQwBuAG4ATABuAHoATQB1AGsAVgBiAGkAcABxAG8ARQBYAG4ATwBBAGIAUABEAEcAOABvADEAUgBBAE0AVQBnAGoAVQBjAGMAaABWAE8AdgBTAFQAUQBvAGsAdgAxAFkATAByAEwAQQBHAHEAMQBRADIAMwBYAGwAcQA5AGwAZQB5AGMAaABzAFcAeAB0AFYAcABvADIAZgBjAG0ANwBYAHQAYwA1AC8AdQArAGEAUgBUAFgAaABjADgAeQBiAEQAbABzAG8AYwBOAG8AeQBZAFUAZQBsAGMAKwB5AG4AVwBWAFkALwBlAEYAeABiAGQAMABvAEsAVgBWAFoAVwBMAFoARgB4ACsAagA1AGEAaQBhAHQATQBqAEUAcQBTAHIATABXAEcALwBTAE0AaQBkAFQAUgBmAGEAeQBhAEUAWQBzAE0AUgBKADEAVwAwAFcAVgBxAEIAaABGAGIAVABSAHkANgBHAHUAVABVAGQAUgBzAEgAegAyAGkAWQBzAHIAaQBTAGoAaQBQAEwARwBiAG0AMABoAHMAUgBjAEoAdwA2AGYAQQB5AFMASAA4ADkAWABiAGYAMwBYADcAawBZACsAQgBpAHkAcgBwAE0AagBhAFgAVABzAE8ATABHAEQAbwByAGwAVwBKADUAKwBPAE4AaQBxAHgAZgBhADkATAA1AEQAdQAwAEUAUABVAFQAWgB5AHQAZQBQADcAOAB1AGkAWgBrADcALwAvAGUASgBVAEIARQA3ADcAUQBUAGoAMABtAHEAdwBlAHoATQAwAGgAdQBxAFEAcQByAHAAVwBuAEUANABkADEARwBSADkATwAyADIAeABXACsANwBwAHoARgByAFQARAAxAEsAZABkADYAdgBFAFIAdABOAHYATABqAG0AQQBwADYAVABNAHIAbgB5AHEAUABRAFoAMQBoADkAdwBkAGUAVwAxAGkAdQA1ADYAOAA2AGcAagBTAGYARgBBAGYAYgBIAGEARABsADYAeAA4AEwAaAA2ADIAcQBPAFgAcABkAHoANAA2AEcAZQBNAHYAbgBMADQAcABiADAAUQBnAC8ATAB0AHQAYwB3AFkAbwBHAGMAUAB2AFAAawBEAEYANQBtAFoAcwBMAHkAVwBpADcAZgAxAEsAQgBVAHYAeABiADEAbQA1AHkANwBZAFcAUABRAFAAQwBNADkAeAAxAFgAUgBkADAASQB4AGcAKwBkAFcATQBYAHAAUgBIAHUAVwBxADgATQBmAGkAWQB4AGYAbQAwADMAWgBBAFAAcAB2ADMAaAAzAC8AdAAvAHMAZAB3ADYAcgB5AEMANwB6AG8ALwBZAFAAagAwAG4AQwBaADUAZgBXAEcAbgBYAEIARwBhAHUATABPAGcAeQBvAFQAYQBGAEoAbwBGAEsAVgAwAGwAcQAvAEMAMwBMAG8AZABvADMAegBlAGUANQBaAHQAcQB3AC8ATABCAGwATwBoAGMAagBGAGkAcwBwAHMAMwBvAEQAQwBiAE8AZABWAEIAZQBGADkANwBGAEkAUgArAEMAeABXAHkAbgBXAHUAVwBoAHMATgBLAEUAUwB2AEkAeABYAHgAMQArAEoAKwBkAGkAUABmAFMATgBrAFAATgBkAG4AMAB4AFcAYgBpADMAaABXAG8AcQBUAFUAVQB0AGsAegBGADkAWABSAEUANQBwAGUARwBkAEcAOQBwADYAbwA0AGoAdgBKAHUANQBpADkAcwBXAG0AMgB1AGoAcAAwAFUAUwBOADUAUAB4AG0AUwBoADkAYgAwAEMAMwBKAEMAagB0ADcAdQBRAFcANABNAHoAZgBwAHUAbQB6AHQAMABEADEATABYAHYAcgBGADgAMAArAHMAawBmAGMAWQAvAFoALwBMAEMAUwBvAHkAMgAwAEQAWgAyAHIAQwBlAG4AMQBpAEoAWgBPAGkAWABmADkATQA3AGcAbAA4AFAATgB1AHcARABpAFIAcgBLAFAATAB1AE0ASwArAEUATwA3AG0AMQB5ADUAOAA5AEoAcgBLAEoAZABpAC8ATwBtAHIARgBBAHkAWgByADIAWABkAFkAUQAyAHEATQBPAFUAWAB6AGwAeQBXADgAYwAyAGcAUABLAFoARwA1AGoAWABKAGUALwBqAHoAMQBCAFMAKwA3AC8AVwBNAEgAUwBmAEsAbQB2AFYAbgAvAEYARQBvAEoASABHAGIAdgBVADEAdgBEAHIATgByAC8AMwB2ADgAYwA4AEEARgBmAGgAeQBSAHgAdABnAEYATQBtADcAZABEAC8AMAAwAHoASwBPADgATwBqAHEAUABMAHUATgBQAHIAYgBPAEkAegAyADcAZQBtAHgAMQBjAHYAbQBlAGgAMQBjAEIASAAvAEsATgBMAEQAUABtAGwAcgA0AFYAcwA4AFgAcQA1AG0AbQBTAGoAMwA0AHgASwBLAGQANgB2AHAAYwBZAFEAKwBuAG4AZwAyAHcAKwByACsAUAA3AG4AQQByAHEAUABDAG4AKwBKADcASQBkAGkAcwBMAGwAbwAyACsATQAyAEwAZgB1AG0AYwBlAHgAOABMAGYAVwAxAEIAdwBSAC8ATwA4AHoANQBXAE8AcgByAEcASwB4AGUAOQA0AHYAWABpADMAOQA3AGYAVgBnADgAUABzAHcAdQBQAHkAYQBuAEgANgBQAGQALwB5AEsAUgBLAGwATQA3AHkAYQArAFcAUABFAFcAVgBuADUASQBhAEYAOAA4AEwAdwByADgAdAAxADEAZABWADcANABqAHAAUABqAFUAZAArADkANgBrADkAYgBEADcAZgBOAGYAdgBCAHIAMwBHAFoAagBGADAAeABtAE0AcQBRAHQAegBJADQATgBEAGwAVwBrAGEAdAAwAE4ASgAxAFkAQQBrAHEAVAAyAGoAWAB1AGwAKwA0AFUAcwBHAE8ANAArAFcAWQBiAEkAMQBUAFcASABFADEAMwBzAEcAZwBxAFQASQBwAHAATABtAEQAeQBmAEYAcgBTADMAMwBqAGkAWgBPAHAAbQA4AHkATQBYADEAeABOAHQAaQB5ADAAYgBiAGYAdQBKAE0AcgBvAE8AcgBXAEcAcgA3AHQARwBOADgAcgAvADkAVQBNAG8AcgBuAEwAegBUAGIAdQByAHQATwA2AGYAeAB0AFgAWQA5ACsAOABBAGIAUABFAEUAcQBkAFYARABaAHAARwBMAHAARwBkADIAQwBtAFcAUQBVAGUAQQBnADkAYgBtAEYAUgA1AGsAMgBiAGoANAAwAGMAZQBCAHMARABZAGMAdgA2AHQAbAAwAFEATQA3AG8AUgBSAFYATQBpAEsAcABsADEAZwBhAEQAOQBMADEATQBlAGwAVQB4AGUAWQBXAGEASQBiAE4ASwBHAEQAQwB0AGcASwBHAFIAYwBrAFkAdABOAEQASgA2AGkAWQBKAHAAbQB3ADMAUwAvAGMAcgBqAGIAOQAzAFAAYwBTAFAANQA1AFcASQBrAGkAegBzAE0AegAwAG0AZAB6AG8AbgBLADEASABTAEsAVwA5ADYAawB5ADgARABiAEwANgB6ADMAbgBDADMAWgB6AEYAeABlAFIATQBjAEoAZABhAHcANQBHAEwAcABsAGsATABWAEsARAAxADAASABwADAAdgB2AFcAOABtADAAQgBRADEAMwAzAGQANQBjAEUAaQByAFgAMgB1AGcAMQA5AEEAbgAvAGsATQBLAE0AVwBhAHQASwB1AFoASgBnAG8AdABvAFkAMgBnAEcAawBIAHIAOQBrAGkAYgB3ACsARwAwAFcAMQBQAGkAYQB0AFMAcQBYAHQAcwBEAFIARwB6AFgAcAAzADIAZQBpAE4AQgB3ADUANgBUAHkAcABrADUARQBvADUARwBTAFcAaAA2AHoAYQBUAGwAbABYAE4AOQB3AE8AZQBNADMAQgBhADAALwBPAEMAWgBFAHAAbwAwAFQARwBHAEYAcgAyAGUAOABPAFQANQA2AHgAeQBMADIAZQBIAEcASQBGAG4AWABrAGoAbwAzAHQAeABLAE4AbgBMAHYAdQBaAHMATgBlAGgALwBTAHMAMQBUAEYAMwBnADQANQB4AGsAZABXAE0AVwBGAGoAQgA0AE4AbgBGAHQAQgAyAFMAUwBKADkAcABNAG4AcABNAFUAOQBOAGoAcQBwAEsATwBZADgAcwBaAHQAcwBqAEkAdwBEAGwASwBoAHMANQBYADAAVAArAGkAaQBwAEcAegB5AHgAawA1AHAANQB5AFoAcQA3AFMATQBtAGwAdgBLAGoASgBVAEsANQBtAC8AVQBNAFMAVgBLAHgAdgB4AE4ARwBoAGIAdQBMAFcARABQAGMAVAB2AEgATABsAHUASQAzAEYAZgBKADYATwBVAEsAdQBvAHoASQA1AE0AaABaADkAWQB0AHIAbQByAGMAOABsAFgATwB4AGIANABlAGgAOQBmAHYAVwB2AC8AcgAyADQAOABnAHQAYgBaAHAAMQB1AFcAWgBYAGcATQA3ADkANABtAGoAUgBNADUAYgBkAEYAMQBLADUAOQBiAEMAQwBkAGkAUABNAHQAQgBwADAAaQA5AHkANgBqADEAOABJAFUAawAvADkAbwBvADMANgByADQAYwBrAGQAKwAzAGIAYgBzAGwAOAAzADcAKwBZADMAVQBlAEwAYwBkAEMAdwBQAE0AUwBiAFUAMQBiAEgAcgArAFQAeQA3AC8AKwA0AFQAZgBlAHgAZAArAGsAMABPAFUAMQA2AFMAQwBxAFoAdgBxAFMAVwBqAEwAeQBYADkAUQBIACsAUQBHAGkAUwBlAFQAbgBWAGYAawA1AEgAbQB4AGcAMQBXADgAYgAzAHcAMQBKAHAATgBUAEsAYgB5AEcAMgAvAHYAMQBGAEUAYgBLAGIAMQB4AFQAUgBkAC8AKwBsAFYANwBEAGkAbgBSAHUAMQBvAGUASABpAFcAawBhAHYAZwBIADcAMwBUAEcAVABpADkANgBTAFgAWgBkAE4ATAAvAHIAMQBYADMAcQAvAHkAaAB6AFYAMQBTAHMAbQAwAFUAVgBsAHEANQBIAG0AOQBsADAAVQBZADUAVQB5AFQAdgBiAGUAQwBjAE8AdABwAEkANABVAFcAWABTAFgAWAAwAGoAUwBpAGoAbQB6AFEAQQBEAHAAaABkAHgAOABqAEYAUwBzAFkAdQBLAFcAUABwAGoAbQByADIAWABOAEEAUQBuAGUAegBnAHkARQAwAGwANQArADcAcgB1AFoASwBvADQANQBGAGsAegBkAFAATAAzAGUAVABYACsAYwBpAHYAZABhAE0AMgBCAHQAQQBZAFgAMwBxAFkATgBvADgAZgBpADAAdAB5ADAAMQAwAGUAcgBKADUAZgBlADAAdABtAGoAeABPAGQATQAwAEMAZABMAG8AagBOACsAZABMAEEAcgB0AHkAagBZAGYAdgA1AHQALwBVAG8ALwBmAFgASAAzADgALwA2AHUASwBHAGcAbwB1AGwAawBqAGYAOAA3AFAAWQBjADgANQBwADgAZABiADMATAB4AHoAawB1AEwAVgBEACsATgAxAFcAMQBzAEUAVwBNAFcAUABrAGYANQBxAHMAcgByAFkAdwBoAEsAUQBxAHcAMABlAE8AZwAxAEwAcAA4AE8ASQB6AFAAcABPAEQASwBYAHEAMwBmAEwAYwBCAE8AYQBKAEYANgBOAFcAZgBJAE0AaAB0ADcAaQB6ADkAKwBsAGMAUAB1AFoAawBnAEsAMQBqAGUAMABuAHEAKwBrADcAVABrAGIAZgBLAFQATAAyAFIAbAB2AEkAawBBAFYAUQBtAGoAOQBzACsAcwByAGgAZwBEAHAAbABrAE4AUgBNAE0AKwBkAHUAYQAxAGwAMwBvAEkAegB1AHMANAByADQAYQBXAFEAeABxAC8AZgBxAGkARgBnAHIAcAAvAGYAWQBPAGcANQBlAC8ATgBlAGYAYQBVADYAKwBrADkAbQAvAE8ASgBnAHUAVwBaAHMARgBHADYAdQA1ADgAYwBqAFMAbwBOAEwAVwBUAEUAbgBnAGYAKwAvADEAbABIAEYATABtAGwANgBpADAAaABiAHcATQBHAEoAYQBLAG4AOQBvAEgAYwB1AE8AaQAyAFoANgBqAEkAdQBqAFYAZgAvAEgARABKAHQAagBrAGwANgBTAHQAZgA2AGwAbAByADIAWABOAGQAeAA0AGIASwBhAGcAMABrAGgAWgBuAFYATwB5ADYAaAA2AHEATgBGAEwAYwBiAEcAbQBjAG8AaABpAEwARgBLAHQASABiAEsANQBpAHgAYgBIAEsAMABKADEAUABaAC8AVgBTAHAAVwBxAFkATgBRAHcAbgBQAFkAYQBuADgARwAyAG4AQgBHAEsAZgB2AEgAVABMAGsALwBOADAAdABPACsAZgBTAGIAOQBwAFIAawA3AGQAMABlAEIAdgBnAEMARAAzAG4ATgBWAEoAYgBwAGEAQwBiAHQATQBxAEoATgBlAHIAZwBJAFIAbgA3ADkAZABCADUAYgBlAHcAKwBpAFIAWAB6AC8AcABhAEgAQQAvAHkAMQBIAFEAYQBFAHMAKwBmAHYAcgAzAFAAawB4AEwAbABmAHgAMwBQAHEAdgBZAHcAYwA2AE4AYQBpAHMASABjAEQASQBwAFEATQAzAEcAWgBqAEIAVwBTAGQAZABoADEAVABNAFgAbABXAEMALwBYAEgALwBnADQAZgA4AHYARQBsAFQAZwByAGwAKwA1AFkATwBIADUAWgB6AGIAeAAxADUAVQBSAHQAVgA3AEQAeABxAEoAVwBJAGQAWgBXAFMASgA1AEQATgBRAE0AbgA5AEcAegBCAFAAVABwACsANQBHAGkAWgB1AFUAUgBGADkAMwA0AG4ASgBIAGUAQgBrAHQASgBuADIAdgBYAE8ANABjAE8ALwA5AFAAbABPAGQATQAwAGoATQBZAHcAMABSAHEAeQB2AHAATwAwAGIATABoAEsAVgBHAHoAcQBaADgAMwBEADIAdABkADkASAAvADAAdQBNAHgAawA1AGMAMwB2AEYAbgBsAG0AOQBRAGIASQBaADAAawBNAHIATQBMAGoASQA3AFgAbwBhAFQAQgBVAFcAOABkAFgANAB2AFAANgB2AHoAOQArAEQAVgBpADQAVwBQAEoAVABiADkAUAAvADQAbQAxAFQARgB0AGUAdwBLAGsAYgBkAFoAUQBxAEEAcwBqADEAVABTAE8ANQBYAEcAMABNADAAbgA3AGsATQB3ADUARgB2AC8AMwAvAGUASgA5AE8AUQBPADkARQBJAGMAWABlAGgAawAvAFkAawB1AG4AMwBxAEUAOABTAGQAUgB3AGMAUgA4AHYAZQB6ADAAbQB2AGUARAAyAHEASABiADEAYQBSAGQAcwBSAEMAdgByAFAAegBlAEwAaABzADQAKwBMAGEAZQBQAFQAVgBBAHkAYwBKAGMAVgBRAGEAMgBVAE0AVwA2ADYAbgA5AGMAQgB5AG4AcgB3AGgAYwBKAGYAYgBMAGwAbABLAEMAeQBsAFoAUgB1ADQAOAAwAFIATwBmAHIAaQBNAGwAMQAwAGgAeQBqAG8AMAA3AGoANAAyAGMAagBKAEYAegA4AEkASgBLAGkAdABjAHEATwBYAFQAZQBMAE0AVgBaAEMAbQBZAHMATQA3AE4AaQBtADQANwBWAHUANAAwAE0AagBuAGoASwA5ADEAMQBUACsAZgByAGIAWgBKAEsAeQB5AHQAKwA2AHgAbABxAEQAVgA3AEsAVwBEAGoAWQBlAFYAcgBKADQAcQA1AEoAUgBrAFQASwBtAGIAbgBFAHgAYQBIAEUAdAAzAGEAYwBYAFMAOABLAHQAcABhAGMAVQA2AHcAMgBkAGIAMgBUAEUAQQBpAHQAagBOADYAdgBvAE0AYQArAFkASABqAE0AcgA2AFQAKwByAGwAZwBtAFIAQwByAFkAZQBOAFgASAA1AGoAbwAzAHMAWQBsAEQAYQBYAGcAOABzAGEALwBkAFUAMABHAGwANABIAHYARgBaAEgANQBhAEkAVgBOAHUAQwBYAEwAcABtAFkAdgB5AEMATwBuADYAYQBrADgAKwB0AHoAQQA4AFgAZQBVAEoAcQBHAGYAKwB6AFEAegB6AGoAbABuADUAWQBQADMAbQByAE8AeQBoAFoAVABBAC8AbAA4AGkARABaAEoAVgA0AHkASgBNAC8AaQBkAEkAeQBlAFYAWABzAE4AVABGAHMAcAB4AGIAWAB6AEsANgBSAFgATgBSAE8AVwB5AEIAbQAvAHMASQByADUANgB3ADMATQBXAEsAdQBSAHoAbABQAEQANgBJAFUAeQA1AG0ANgAwAHMASABTADcAZwAzAGsAYgBOAFMAegBhAG8AbQBIAFYAYgBoAGsAWAA3AGgAaAA1AG0ATwBIAG0ANwBFADAARgA1ACsANwBVAEUAUwAzAEYAMQA4AE0AagBFAHYAbABiAHgAMgBzAE0AbgAxAEYAQwBaAGwAbAA0AFcAMwA1AC8ARABCAFcAUwBOADkAZAB5AHcAQQBQAHUASgBJAFcAdwBLAEsAbABBADEAbgBUAFgAeABkAGEAdgBaAGUANAA4ADUAQQBGAC8AYQBIAFcAZgBMAE4AbAByAGcAUgB1AGsAawBYAHoAdQB4AGkAegA2AFQAbABNAHcAZQBGAFkAbABXAFYAVQBmAEoAdgBKAGMAdQBaAE0AQgAwADUAVQBNAG0AcQAzAGoAYQBvADYAWgBpAEsAMAAxADkASgBsAHUAbwBkAGIAbQBKAEUARgA2AHMATABjAGUAVgBUAEoAegB1AFkANwB1AEkAMgBWADAAbgBWAEIARABiADAAbAB3AEgAYwBZAFgAMABuAEYATQBxAFIAUwByADYAUgBnAFQASgBmADMAOQBiAEMAMQA5AFoAaQBqAHAATwBWAFUAUwB4AEcAVABwAGQANgBUAEIAWQBzAGgAYwBPAFoATgBXAGwARABKADUAUgBUAFYAdABoAHkAWABSAHMAawBjAHUATABkAHMALwBsAHUASwB6AGQAeABmAG8AVwBPADEAUQBXAGgAZgBnAGMAWQBtAFAAKwAxAGwAVwA0AGoATQBzAEwAMQB6AGwAQwA3AEYANgA3AGoAMwB6AGMAegBuAGUAeAByAG0ANwBIAGgANQBtAEIAMABrAHIAawBtAEkAOQBtAFUAbQBLADgAMwA2ADcAWgBMAGQAQwBDAFcAUABuAGwAOQBQADUANQAzAFIAcABRAFAAcQB3AGQAUQBBACsATgBCAEIAVQBrAFYANQBrAG8AZAA5AE0ATgBTAFAAbQBGADAAdgBuACsAYgBEAEUANgArADIARQBTAGwAcQBQAEsAbQBmAE0AbwBuAGYAMwBzAEQAZABZAGcAeQAvAGMAMwByAGgARQBOAFEAawBwAFAAdABiAHMAcgBtAEwARwBoAGgAcQBHAFIAZABiAFEAVQA3AHEASAB2AGEAYQBYAFMAaQBIAFkAYwA3AHEATwBLADYAYgBiADUARgBvAEcATAAxAEEAdwBZAGsAawA1AG8ANQBZAFUATQBYAFoAcABDAFoATwBpAHEAcABpADIAUQBzAGsAUQBTAGYAUwBUADEAeAByADQAZQBiAEcAYwBVAFUAdABWAFQARgBvAHQAQwBYAGkAUgBUAEQAcABlAHcAdgBEAEYATgBkAEwAbgBJADIAZgBZAFEAcgBQADAATQB3AGUAOQBaADkAUgBLAE0AWABVAEoASABjAGIAawA4ADQAZABPAEQAMQBuADYAeQAwAHQAdgAwAFAAZQBxAE8AVQBWAFQANABZAGsAMABXAEgALwBkAFAAWgBhADAALwBCAEIANgBGAE0AVgBTADAAUABYAHEAMgB5AFoASABiAG0AbQBBADcANwB2AEYAMABLAFoAUABEAGcAYgBmADIAdwArAHMAMwBtAEoAbgA0AHkANABkAHcAeQBOAHIARwBiADkAQgBUAG8AWAAyAC8AWQBvADMAYQBuAFYAQgBSAGsAVgBsADAAMwBPAGkAbQBhAE0AWABOAFYATABNADYAVwBEAE4AWABnADAAZABwADEAWQB6AGQANgBlAFIATQBhAHQAMAA5AEoAMgBuAG8ATgBlAGMASwBqAHAAUAB6AG0ARABhAEcAagBtAHIAZABqAG0ASgAzAEcAUgBtAGkAZQBSAGEAcgA5AGkAbQBZAHMAcwBSAEgAVAB0AFAASwBqAGgAOABSAFMARgBaAGQAegBzADMAVQA0ADMAVQBiADEARwBrAHMAawBnAHUAcABOAGQAQgByAFQAMwBJAGwAcgBNAFYAdABPAG0AZgB4AHQALwBiAFAAQwBJACsATAAvAHgAWgBaAGEAcwBQAGoAbAAyAHoAMABHAGIAQQBMAGEASQBPAGwANQBNAHUAOQAxAE8AcwBDAGwAQgBRADYAeQBPADcAMABzACsAVABBAGgAZQAzAGsAdwAwAHYAUwBtAEYAdgBQAE4AUgB4AE8AbAByAEoAaABaAHQAYQBMAHQANgB1ADUAbQBLAEMAZwBZAGMANQBIAHAANwBrAHUAZABsADIAVgBrAC8ATABzAFYAVwBNAFgAbAA1AEYAZQBmAFcASABXAGYARgBqAEYAOAByAG8ASABxAEYAagB4AGIANwBYAFMAVABiAHAAagB2AHgAWABHAEgAWAB6AHYAbwBxADUAawBrAFUAZQB0ADEAaABKAHIANABtADUAOQBKAG4AMABuAEoANABUAG4AagBKAG0AUwBTAEUATAB0ADkAVwB3ADcANABxAEoAdgBSAGYAawBwAE8AVAA3AHkAUwB6ADMAawAxAFgAcQBwAFUAUwA2AC8AbgBwAFgAMwBPAGIAeABZAEgASwA2AE0AYgBrADgANgBPAHcAdQB0AEIAWQB2AGUAcgBzAFAAcABkAEcAUAAwAGgAUwBnAFUAdQBVAG0AVAAyAGEAZwB6AHUAUwBUADMARwA2AC8AWgBMADMAdABSAE0AZABiAEoARwAvAEwAegBVAFgAcAA2AC8AVQBrAEoAOABlAHUARwBsAG0AMQBwAFkAUwBVAHoASwBhAFoAYwB6AHAAMwAyADAAMgBYAFUAWABrAFUAUwBQAEgALwBxADAATQBOAFEAeQAyADUAaQBxAEUAcQBLAFEAMABIAHgAZABVAEIALwB0AG4AOQBEAG4ALwByAG4ASQBUADYAagBmAG4AQgB3AEsAdQBsAGsAMABhAHoAagB5AFgAcgB0AGYAdwAwAG8AZAA0AEsASwBNAG0AcABmAHYAZQBOAGsAWgA0AEoAWQBxAFEAUABlAHQAegBpAE0AcwBtADEAcgArAEwAUQAxAFoAZgBUAEUAdgBWAE0AbQBGAGYAQQBmAHcAeQBTAEIAbwBwAGwAaABXAHkANwBxAEcAZgBMAGEAUgAzAFgARQBnAFAAawBWAEEAVwB3AFMANABJAE4AQgBCADMANAAvAFMANQA4AGcAUQBCAGUAbgB4ACsAdgAzAHkAYwBkAEMAKwBEAHoAZQAvAEEASABmAFgAaQBEADkAYwBjAEMASQBEADIARQArAEwAUgBTAFgATwBoAG0AeQBNAHgAYgB0AE8AeABYAFMASgBkAEIAMgBkAFMAKwAwAFIAbgBHAEwASABrAEoAcgA3ADcAOQBxAHYASgBGAHcAWQBPAEgAVQBoAFUAOABrADEAegBUAHgAdwBWAGUANwBqADQAeABjAHkALwBEAHcAKwA3AHoAcwBoAGYAMQA2AGEAZgB2AEcAYgBuADAAMABNADcAbABSAEMAdgAzAG4AdwBlADUAawBtAEMAVwBQAEkAeABTAGEAWgBCAFIAcwBuAHkAcgBpAGcAVgByADEAYwB4AGMAOQBaAHkAeABzADMATQBZAE4ATAA2AEMASABxAE8ATABKAFEAOQBEAEMAagBzAFcARgB6AEYANABqAHUAVABtAFMAegBIADYAdwBOAG0AUwBwAHoATgBYAFMAYgBjAEoASgBTAC8AMgBYAHUAcwB5AHIAcABMAGUAVQAvAFQAMABuADIANgBsAG4AKwBTAEIAZABKAHUAZwBrAHIAdwBaAEMAMABOAG4ASwBSAG0AKwBRAE0AYQBDAC8AUwBvAHUAZgAwAFEAOQAvAHYAYQBUAFIAZgB6ADEAcAAwAG8AdQAzAFAAMwB0AFcAdQArAEwATQBVAFgAYwBTAGoAVAB6AEkATgBmAEwAdABXAFEARgBxAGYAbABXADYAcQBTADQAcwA5ADUARgBmAC8AVQByAFgAegBRAHIAZABpAHYAbwBOAHkATwBmAEcAbQAyAEkAQgBKADYAUgBaADgAQgBvAGEANQByAHoAMwAvAFYAVQBxAHQAMABNAG4AbABIAEIAMQA5ADIAUwBLAEYAVAA4ADkAcQBoAHIAZABkAG0AbAAwAFYAcgBQAFYATQBtAFMAagA1ADYAdgBZAHUATQB4AHYAVwBTAFIATABKAEkAWQBIAEMAUQA4ADkAMwBBADAAVwBzADMAYQBBAHkAcQBtAHIAMQBZAHcAYQBFAG8ARgBvACsAWgBVAGMAegBwAE8AaAArADAATgBqADIARAByAFEAUgBrAGoASQBwAFYAVQBTADEAYgBZAEUAMwBoADcAegB0AEYAcwBkAFoASgBiAFkAQwBJAHQAVQAwADkAcwBnAHAAeQA0AGgAMgBxAGkAYgA4AG0ASgBpAFQATgBJAEYAbABBAFMAMgA2AEYAYQBmAGoAbQBrAFoATQAwACsARgBTAHUAawArAEgAZgBmAEoAUQAwAGIAOQAyAHQAcAAyACsAcwB1AGYAMgAxADMALwBrAFUATwBJAFcASwBsAG4ASgBGAEwAcQBwAG0ANgBSAHMAMgBVAEYAYgBYAE0AVwBDADMARgBrAGwASABTADkAVQBhAHAARwBDAEcARgBBAGcAUABuAEsAYQBWAEIAcQBvAHcAQgBFAFgASQBtAHIAbgBRAHkAYgBMADYAVwA4AFMAdABzAFQARgA3AGoAawBGAHgAUQBGAFcATwBqAGEAcABnAGcALwBkADIARQA1AFQAVwBNAGkANgB4AGcAMQB2AHAAYQBGAG0ALwBYAFMAdgBGAHAASgBRAHQAKwBVAGIASgB3AHUAMABXAHkAaABqAGwAMABIAHAAYgBIAHoALwBNAHEAVwBiAFQAVgB3AGYAbwBqAEYAcgBhAGUATgBYAEkAOAB4AHMAeQBsAFcATwBtAGEASAAyAGgASQB5AFgAVwAvAEcARQBpAHUAMwBKAE4AegBUAHYAbwAvADMARQBtADIARQA1ACsAcQBJAFMAbABkAFQAMAA2AFoAZwA3AEkAYQBCAHkAYgBiAHgAeABjAFIAegBkACsAYQBSADQAYwBSAE8AawBxAHIAWAB5AGMAVgBCAGUAKwBIADAAZQBGAG0ANAB2AEkAeQBKAHEAMABLAHoAWQA2ADIAWAAyAGsAYwBYAHAANABYAE4AcwAzAHEAdABmACsAawBQAHYASABTAG8AawBkADkARABIADYATABqAEsATABmAHoAMwBDAGIASgBRAHQALwBOAFUAbQBLAHAAegBlAGIARwBMADIAaQBUAG4ASwAxAGoAUQB5AGEAWgA1AEwAaQBkAEMAMwB6AE4AdgBuAFkAYwBzAHIATgAxAFEAYwA2AHkAVwBQADUAYgBWAGYAZQBFAHYAagB0AGgAVABiAHIAOQA4AGwAbwAwAFQAdQBSADcAeQBYAEIAdAB1AHAAeABpACsAKwA2ADMAcQBEAEYAVAAzAEcAMAA3AFoALwB5AFkAcgAxADEAaAAwAEgAcABkAFAAOAA1AGwAMwA2AFQAcQB4AG0AeQBzAFAANQBWAFEALwBjAHgASgBiAFQAdABHAGMAdgAzAG4AWABiAHgAOAA4AHcANwB6AEYAeABUAFMAZABRAHUAQgBmAHMAdgArAGQAaAA3AHoAcwBIAEIAQwB4AGIATwAzADMARgB6ADgAcgBxAEQAUwAzAEUAKwBTAFgAaABlAEsAZgBiADEAOABMAFQAQQBUAG4AcQBoAGwAZAB3AHkATwA2AFUAMQBiAGkAbwBWAEgAcQBxAGsAbAA4ADQARwAxAFcAbwBmAHUAagBlAHkAOQBHAC8AaQB3AE0ANgBtAGYAZQBYADAASABwAFoATQBWAHYARwBuAEcANwBBADcAagBVAHgAawB5AEsASQB2AHMATQA0ADcAQgBKAFQASQBnADMAUQBjAGsAYwBqAFoAMgBCAEEAbAB2AE8AdQBNAE4AbABUAEcAbAA4AEYAOABnADkATAB3AFkAUwBRAHUAUwBjAFYAMwAzAGUATAA0AG8AVwBjAFMAMQB2AGUAcwBrADEAZABKAEEAMQBkAE0AbwBwAEsAegBkADgAMQBjAGYAbQBEAG4AYwBiADQARAB0AGYASABqAGIAcABvADcAYQBPAFgAVQBOAFIAcwA5AEoAdQBUAFQAYgBzAGcARABTAGEAegA1ADkAQgBuAC8AbQBJAGwATABDADUAbQA5AHYAcABpAFYAdQAwAHUANQBmAE0ALwBLADMAVQBjAE8AMABnAHIAYwBWAE0AbgBkAEYASgBmAGEASgBmAEgAVwAwAFcATABnAFAAZgA1ADMAeQAxAGkATwBuAFcAbQBjAEwAWABJAFcAcgBxADEAaQAyAEsAegBuADYATQBMAFkARgBPAFAAMwBxAEoAWQBGAGEARABYAGcAQwBaAHUAdgBOAFgAeQB6AGkAQwArAFIANQA1AFgAUQBaAGUAUQBUADQAdABKAEMAbABHAEQATABxAHIARwBoAHMAWQBTADIARgBqAG4AVQA1AEoAWgA3ACsAYgBwAFAASABEADAASABOAFgAdwBiADMANABhAGcAMQB6AGkAcAByAE4AUgBUAFcAVwAxAEEAYQAvAGoAWABGAGoASQB4AFgAYwBiAFgANwBSAFAANABSADYAZQBIAEgATAB2AFUATwBHAHUAagArADgAeQBSAFEAbwBXAEQAbgA4ADUANgBiAGoAMQBSAFMAYgB2AGgAQgBTAGoAMQBIAHoAZQBIAC8AcQBYAHoASwBCADkAYQBEADAAcgBpAFcAcgBJAFAAVQB5AEEARQBPAFkAbAA0AEsAYQBiAFUAVwBqAC8ATgBhAFAAKwArAFAATQAzAHoAMABuADUAMABHAGwAMwA2AE4AcQA4AE8ASABEAGMAZgA1AHYARwAzAGQAdgBIADgAcABmADEAZABFAGoATABDAFgAOQBWAGwAOQAzAGcAWQB2AE4AZwBnAHUAZgBzAGYATgBqAFUAVwBLAGkAcQBVAFAAdAByADMAVABXAFgAUgA1AG4ATABjAHcAYQBZADEAOQBkAFIAYwBPAEIASgBqAG8AZgAzAHcASgBEAEkAbABUACsAagBWAG8AWQBiAHgATQBNAGMAawB1AGIAMABoAG4ARgBBAFAAQQA3AEgASgBKAG4ANABZAG4AawB5ADMALwBzADkAcABDAHAAcwB3AHYAQwAvAHgAagA4AHQAcAAwAGYAVQBKAHIAZgBzADgASQBVAGMAVwAyAHUAYQBOADcANgBMAFgATABCAFcAWAA0AHoANQBOAHcAZABLAE8AaQB5AGEAKwA3AHAAegBHAHYAUgBRAGIAMwBvAEEAUQArAE0AYwB3AGYAMQBzAFYAQQB5AE8AZQBZADMAUwBGAHkASwB2AE8AawBEAFgAZAA3AFAAbAAvAGsAcABqAHUANQBzAGUAeAB6AHgAZwA3ADcAZQBOAEwAUwBEADgARgBaADYAOQBsADgAVgAyAG4AZABMADcAcABuAEUAeABSAFgAZQBPAEUAUQBkADIAbgAxADcARAB2AFQATwBOAG4AcgA3AE4ATABYAFgAdwAzAC8AQgA1AGQASgB6ADkAQgA4AFcAcABIAFYAQgArAE4ATQA2AGgAOQBUAGcAeABiAGsARQAvAFUAUABxAHYAawBBAFkAVwBnADcANgBEAEQANwBVAGEAbABhADcAcgAxADUALwA5AEoAdwBuAE0AegBQADQANABwAG8AVgB1AGYAKwA4ADMAbQBnAFgARQBIAHoAVQBSAHUAZgBNAG8ALwBlADkAUQBMAFAAQgBHAGwAdQBYAEUARQB2AG0AeQBiAGoASQBtAHIAUwBqAEEARQBHADgAOAByAEsANQBHAGIARwBUAEEAcABrADgANQBEAEMAOQBoADEALwBuAFgAcgBaAGsASwAwAFkATwBkAEwASQBiAGMAdQBTAEoAdABSAE8AVgB5ADYASAA2AEsAYQBGAEoAUABUAGcAOQBiAFUAOQBHAHAAeAAvAHoAcwB5AGsANABlAHUARQA4AHYAbwBNACsAUgBlAHMAMwBwAGcAUgBrADYANwB5ADUAOAA2AHgATgBGADUAVwBIAGkAMwBXADMAcQBUAEEAMQBjADAALwBMAHkAbwBoAEsAcAAzAFQASwBXAEYAaQBzAEMAcgBPAG8ASAA2AGoAcgBjAEQASgB6ADIAbAA1AHkAUQBaAGkAegBkAFgAbwBQAHAAdgA3AFoAMABGADcAOAArAFYASgBDADkAZABKACsAWAB3AHIAQwBSAEUAQgBUADkARgB0AFQAWgBxAGwAVQAxAC8AbABJADIAWABYAFAAVAAyAG8AMwBOAFkAdABUAGwARQBrAC8AKwBOAHgATABDAEoAOQAyAGoAVgBQADUAWABGADIAMABPADQANwBPADkAZgBjAFAARwBCAGwAbwA0AGoATQAzAG4AdwBQAFAAeABWAFkAUQBXADEASABxAGEAdABLAHEAZgA3AHUARwBvAGkAMQBsAFkAMQBhAE4AbQB1ADQASwB1AHYAMQBoAC8AVABNAG0AcABKAFcAZQBoADIAbwBZAGwANwBvAGsASABaAEQARgB6ADAAbQA4AGwAMgBPAG8ANwBQADQAZABDADUANQB5ADkANgBhAEwAMAA2ADMATwBUAHAATgB5AEsAZQAxAGcAUABTAG0ATAA4ADUAdABNAHMAbQBmADQAKwBuADUAUQBIADYAVABaAGUAegAvADMASgA5AGwAVgA3ADQAdwBvAEsAOAB3AGkAQQBEAHgANgBmAFQAWgBuAFEAUgBrADEAWgBYAFUAVgBEAFYAZgBKAEsAZgBUAFEARQByAGIANwB2AGgAZQBnADkATQBYAFYAdgBHAGwASgBYAGwANgBFAE8AMQB2AC8AcgBkAHQASwBiAGIANABPAEYATgBjAGsAcQBoADgANgBEAEgAWABFAHAAcwBQAHQAVgBSAFIAcQArAGIARgBnAE4AVAArAGYAYwBPAGEAVQBRADMAOABoADcAVQBrAGQAdgBsAC8ARABRADEAbgA4AFMAOAAwAFAAYQBzAHEAMABkAHYAQwBSAEMAVABxAEcATAAyAE8AagBrAGoAWgBwAGQAegBLAEYAcQBKAHoAaQBuAGMAOABvAGEAUwBWAE8AUwBoADAANQBpADgARgB3AHUARgBYAGgAMQBxAE8ARgBjAFQAbQBrADgAUwA1AEUARwBhAEQAbgBVAFQAMgBlAG4AMABmAGEAagBSAFcAMgBrADkATwBKACsALwAvADUAUgBOAFMAbQBiAGoAVgBuAFcAVgBxADkAeQBNAG4ARgBIAE0AcgBCAFYARwBzAGsATABZAFUAUABGAHkAcgBKAFYAQgBFAFcAVwAwAEcAVgA3AEcAOQBEAFUAcQA3AHEAWABhADgASABtAGIANwB2ADUAagB6AFkAbQBMAEMAVwA2ADYAagA4ADgAbABxAHkASwBFAGcAKwBXAHQAMQBOAEEAMQAyAGgATwA4AFQAWABhAEoAZwBxACsANwA1AC8AQgB0AHIAegB4AHkAeQB4AHQALwAyAGkAbwArADIAYwBYAFkAeQBCAHEAbQBiAEYAUgBRAFkALwByADQAMgBGAGgAcABnAFQAeAA1AGcATwBVADcASwB1AGsAMAByAEkAcAB1AFkAOAByAFoASgA3AG4ALwA4AGwAZgBsAHoAWQBMAFEATQBHADkARABGAFUATQBsAGoAMABoAHUARABlAEcAMABkAFgAegBHAHkANgAxAHgAQgBLAEUAbgBxAGIANgB6AGEARAA4ADUAYgBZAGIAawBVAGEAVgBxAGYARQAvAEoANQB2AFcAdwArAHEAQwBTAFkAVQB2AE0AcgBEAGgAbQBKAC8ANgBaAEgAZgBOADcAWgBOAFoANQBOAFgAZQB0AHQAZgBvADQAYwBxAFcAVwB5AGMAdABsAEQASgBtAG4AWQBlAEEATQBHAGMAdAAyAEcAWQBsAEoAMABXAEQAMwBOAC8AMwBhAGkAZQBaAEUAcQBkADUATAByAHkAawA1ADcARABrAGIAWQBqADEAZQBmAHkAZwBzAGUATABpADQAOAA2AFMARQBiAC8AdQBxAFgAbQBTADAAWAB4ADEAcQBkAEIAVABXAEkATQBmAHUANgB2AGgANQBXAFMAVwBEADUAcQBoAFoAcwBNAG4ASQBwAFgAZwByAHUAUgBWADIAZABKAFoAZgBQADAAdwAxAFcAZwBmAEoAMgBXAFoATwBYAEgAYwB5AGEAWABFAGQAbwArAGYAcgBKAEoAZABjAEoAdgAxAHQATQBYAEYAcABCAGkAeQArADUAaABNAGkATgBTAGYATwBwAHIAagBvAE0AcgBXAFEAMQBNAHcAUQBlADAAVQAzAEgAcgAxAC8ANAAzAGYAQgBoADMARQA3AHQAWQBDADIAdwA5AFUATQBuAHYAMwBwAGUAbwBNAEgAZwBtAFoAYwBrAGsAVQB1AHIAdgBGAHcANwBvAEcATABDAGUAcwBNADkASgAxAHEAWgBmAEEAcwBLADEAUABYAGEAaABpADUAcwBJAEEAWgBxADUAUQBzADMAaQA1AG4ALwBuAG8ATgA0ADUAYgBVADAAVwBkAEcARABWADAAbQBLAFYANgAwAG8AWgBxACsAdQBvAHIAWQBOAEQAdAAxAEoAdABHAEkASQBWAHcAWQBiAFQAQgAzAFoAegBWAGoAVgAwAHYAdQB1AFQAYgBFAHQAUQB2ADMAMABoAFgAaQBnAHcAcwBUAGMAVQA4AEsAKwBIADUAQQBNAGIAKwBjAGEAWQBUAHQAYQBOADYAVABjAHEAVwBYADYAdwBrAHUAMQB1AHkAMQBzAG4AQwByAGwAeQBsAHIAegBZAHgAWQBVAGkARgBaADYARAB4AEcAegB0AFEAVABzAFYASgBOADUATQA1AFMAZABwADAAdgBJAGwAdgBtAHAATAA2AEgAKwBLAHMALwBGAFkAUwBKADMAUABJAGcAZwB4AGMAVQBzACsAWgAwAGkARABmAFUAMQBIAGsARAB4AEsAZQBIAGYAbgA4AHYAdwBVAHQAaQBVAGsAcgA0AFkAWgBDAGMAMAAzAGMAYQBiAHcANwA4AFEAOQBIAGIAWAB5ADUASwAwAGEAbABCAHAAZwB1AGkAdABRAHQAQgBOAHgAYgArAHcATQB1ADgAegBJADUATABGAHYAcABJAEkAVgBCAFcAZABZAGoAdgAvAGUAMABNAEsAMABuAFAAeABXAEsAQQBjAEwASABqAGMAagByAGYAOQBhADAAbQBQAGYAOQBsAEcARwBRAE4ATgBQADIAUwBZAEUASABqAFkAcgBaAEQAMwA3AG0ARgBEAEYAOQBTAEUAUABxAFcANQBXAHMATwBWADMAQQB4ADkAdgBYAEMAQQBFAEYAbwB1AFoAcABTAHkAdABBADUAKwBTAGcAMQBMACsAZQBoADcAWQBqADUAWQBzAEgAYgBWAEsAcgA5AC8ARABTAHAAaABBAE4AWAB3AHQARABSAGUATQBXAGgASwBpADcAZQBGADYAdAA5AHcAbwBWAEIAQwBvAEYASwAzADYAZwBwAGQAaQBLAG0ASgBBAFYAdgBjAHoAZgBkAFMAYwBlAFIAegB5AGkAdQBDAFUATgBKADgAZQBTADEAdQBkAHgASwBGAGYAWABEAEEAcwBHAG4AUQBHAHQAMQBNAFQANgBxAGgAagAzAGgAcwBOADcAMQBMAEQAMQBZAHcAOQBVAEgAdwBvAEkATABCAEoAKwBDADYAUABSAHEAZgBwADYAagBvAGoAcABjAEsALwBDADIAWABiAFUAVAAvAGIAQgBwAHQAMABzAFcAQwBEADUASAA5AEEANABQAEMAOAA1AFkAMgBMAEwALwA5AGEAWQBiAEkAVwBmAGgAYgBnAFYASABMAGoAZQBkAE8AVgBxAEIANABFAHMAaABNAGIATwBXAHoAZwB1ADgANQBKAGEARQBzAFoASgAwAFQARQBRAFcAeAAyACsASwBVAGwAVwBCAG8ARABIAFIAVwBaAHoATQBrAEMAegAzADEARQBWADEANgBKADEAdgA1ADgAQQBDAG8AVwB4AHgAdABYAHEAdgBnAHIAVgBIAGgAQQBVAFgAQwBCAHEAVABjADcARQBhAFIAaQB4ADEAdgA5AGcAMgA2AHQAVwBoADgASABEADAAcgBvAFYAMQBaADAAUQBNAEwAaABBADAARgBnADkATAB6AFkAeQBPAHIARwBSADYAbABBAHEATABKADgAeQB0AHIAWQAvAEUAYQA0AGcANgBJAFkAbwB2AEIASQBKAHcANABYAHkAagB1AE0AbgBzADkATABQADYAcgBKAFAAZQBFAFYAVQA4AHkAbQB5AEUAMgBhAHQATAA5ADQAeABNAC8AVQBWAFkAYwBJAEcAZwBNAFgAaQBZAFcAOABmAFEAbABUAFkAMgBuAEQASQBUAHAAQgBGAHkAWAAwAG4AWgBYAHMAYQB1ADEAbQBGAHoATgBrADYALwBiAG8ASABnAFMAOABRAFYATgBGAEsAagA4ADcAQgA2AHUANQBOAHgAVQBVAHAAeQBsAFkAMgAwAEoAcQBHAHcAegBzAGYAUQBKAGQAVwBvAHQAYwBLAEsAQwB3AFQAaABRAHUAZgB3AHMAUAAyAEMAbABhAG4ATABYAGQAeABQAGEAOABUAEYAWABVAHEAegBuADgARgBMAFoASgBSAFUAaQB6ADIAawBCAEkASgB3AFkASABNAEUAMgBIAC8ARwB4AG8AVAAxAFQAawA0AGsAaAByAEcAbwA1AFYAMgBNAFgARgBuAEwAeABYAGcAMwBPAHcANgBsAEMANQBFAEwAQgBDAEgARQA1AEgAVgB6AFAAdABiAE8ANABoADEAKwBqAHQANwA1AFIASQAxAFYANQBtAHkAcgBZAGQAZABsAFAAYQBsADUAWQBxADIAeQBRAEIAQgBLADEAbAArAHQAWgB2AEkASwBEADEAdQBPAGEAegBGADcAUAA5AEYASwB3AGcAUABSAGEAcQBLAE8AVgA3AEQAegBmAEEANwBWAFMAbABIAFYASgBoAEMARQBnAHUAZABGAE4AaQBhAHUATgBSAE8ANQB1AHgAeABWAHEASABZAHAAKwBSAGoAaQBuADYAbQBaAHUAdABwAEMAUwBxAGwAbwBnAHkAcwBRAGgAQQBKAEwASQBNAGoAKwA4AHgAcgBtAHIAMQBhAFIAVgAvAHUASgA2ADAAdwBxAEYAQwBaAGEAOQBhAC8AbAA4AGwATQBOAE0AUQArAGIAegA3AFoAQQBBAGsARgBUADUAZABaAFQATgA1AE0AMwBxAEUAbgBKAGIAQQBMAHQAMABHAHgAdQBIAHcATQBYAFcAZABsAHoAMgA4AG0AWgAyADIAOQBmAGsATgBqAGIAVwBTAEQANABNAEoANgBWAE8AWgBpADEAMwBzAGkAQwBnADAAMABvADMARgAxADgAdgBJADUANQBHADEAdwA4AHoAQgBKAGwAcQB3AEwAQgB4ADUASgBUADQAMgBmAHAAYgBnAE0ATABOAGwAdgBKAHEAbQB4AEMASQBlACsAegBFAGcAMAA5ADUAMQBoADUAVgB2AEoANgBuAGcANQAvADgAOQBoADEAVgBDAEIAbwBDAGoAdwB1AHMARABGAHQAYQB5ADEAagBWAHEAbQBKAGUAOQByAEUAZABuACsAeAAyADMAeAAwAFgANgA3AGcAMQBOADAAYQBJAFcAcQBCADQAQQBOADUAawBPAE4AaQA4AFgANABGAFMALwBZAGIAaQBjADkAdQBvAGwAcwA3AHIAVAB0AFcAeABkAHkAOQAxAGEAagBzAFkAdQA4AHAAZwBlAEIAOQBTAFMAdgAyADAASAAxACsAQQBUAE4AMwBtAEUAbAByAHEAdQBLAHUAYgArAGQAYgBYAHUAUgBpADgAQQBZAEQAdAB6AEkALwBRAFQAbQBkAFEATgBBAE0AZQBaAFEAbgB1AGUAWAByAHkAegBoADAAeQBVAGkAWgBvAGgAbgBzAEMASABNADYAMgBzAG0AZwBOAFcAVgBVADYAMABSAFYAbQAwAEQAdwBMAGkAcQBVAGQAcQBiAHYAVQBqAEIAMgB2AFoAcQBFAFQAQwArAFcAUQBEAFAAWgA3AHEAbABNAFkAVwBIAE0AeQBsAEkAZQBGADQAbgA5AHEAUQBTAEMAMwB5AEwAbQBpAFoATgBSAEsAeABTAHMAMwBLAE0AbgBxADgAagBmAHYASABUAGkAOQBSAHUANABrAFcASgBtAHcAMwBrAEgAWgBZADIAMQBaAGwAVQBnAGEAQQBZAEUAQQB5AHAAcQBEAFQAYQA2AFQAUwA1AGgANQBXAGsAUABOAFkAWgBtAHEAZwArAHoARAB5AEsAdgBxAEQAbAB3ADIAaQBvAEUATABoAEIASQBCAFAAdwA2AHkAcQBwAGQAegBOAG0AdAA1ACsAQQBkAEsAMABaADMAaQBQAGYAdwBEAGoAZABlAFgAbwBzADUAZwBKAEkAaQBLAGMAWgBZAHUAVgBWAE4AbABTAG0ASQBFAHcAdQArAGcARwBnAEkASQBmAGoAeQA4AEEAYwAxAFcASQBJAE8AWQBsAEwAdABqAEYAMQBpAFkAZgBzAFoASQAxAHIAcgBKADEAdwA0AEUAawByAHUAcABPAGoAWQB2AHQAKwBFAHoAQgBLAGcAcgBFAHAAcwBtAGkAZgA0AGMAZwBqAHcAYwBpAFoASgBwAGYASwB6ADYAcABTAEoAdgB0AE0ATAAyAEgAeABTAFQANQAzAHgATQB3AHAAYgBEAGYAWQBBAHgAeQA3ADcAMgBCADIAagBZAGUATABjAGEAOQBSAHAAbQBsAGwAQwBRAFMARAA0AFMARQB3AGUARgAzAGUAZgBHAHAAbQA5AFcAcwBhAEUAbABTADcATwAzAEYAZABqAGQASAAxAG0AcQB5ADIAZABqAGcAQwBwAFYAWABvAFcASABqAFYAdwBLAHMANQBFAFkAWgAyAFoAVwB2AG4ATABqAGUAdwBGAGcAcwArAFYATwBvADIAVABmAGUAZQBNAEwAMQBvAGIAagA5ADEAcQA1ADMAbgBGAFoANwA3AGcAcQByAFQAYwB3AEwAcQByAEoAbQBhAHYAMABiAEQAdgBhAEsAWQBRAHUATwBDAHoANQBVAG0AaABoAGIARwBiAFYAQQB4AGMAWQBXAFgAZgBGAFMATQBXADgAeABjAHkAawAzAFMAcgB4AE0AdQBTAHYAWABvAHUASgA1AGgAUQBXAHMASwA4AEcANABOAEEAMABNAGkAbwBiAFgANwBPAEoAWABnAFoATQBOADMAQQBvAG8AMQBXAEgAdQBjADUAcwBmAHUALwBvAEEAWQBvAGMAcABPAEgAeQAwAGsAbQBkAGwAegBTAFUASwBZAFYAOAArAE8AQwB6ADQATgBhAGcANQAvAEwAOABRAFoAbQByAFoAYwB4AFoANAB1AEcAMgBFAHcANwBlAHYATQBYAG0AbABDADIATwBKADMAYwB5AC8ASgB4AFAARgBhAEgAegBpAGsAUwBiAG8ATABtAGkAOAA0AFgASQBDADQAWAB4AGsAVABLAG0AYgB4AE8AVABsAHkAMgBDADEATgB6AG0AOQBzAE8AQgAxAGwAVgBYAHMANgBrAHUARABsADIAVABlAHgASQBLAG0AaAArAG0ARgB3AHUASABtAGIAYgBXAGIAbgBQAHoANABCAHAAQwB0AFkAYwAwAFYATQBnAEYAOABiAHEAdgA3AEQANQAzAEYAUgBaADQASABpAE0AbQBTAE0AWAB0AFYAaAA5AEQAbgBGAHoAQgBNADIAQwByAEgASgBZAGMAOAB4AE8AbgB6AGsANQBMAE4AcAB0ADQAdgBwAEQASAB3AGEAeABOAFAAbwAxAFAAbAA1ADMAZQBFAGsAbwBDAHYARABMAFoAUwBPADMAawBrAFUAOABMAG0AagBhADEASwByADgAYgBEAG8AbwBaADgAUQBzAEYAYQBNAFgAMQBSAEcAZAA2AGsARABuAEUAbwBuAGkAMwB5AFYAUABFAGUARAAwAEkAeABNAGIAagBpAGcANQBmADEAMgBCADEAUwAxAFcAbgB3AG0AYQBGAGsAcQByAG4AKwBQAFIAZQBvAFoAUAB6ADIAWABtAEcAaAAxAG4ANwBqAHUAbwBOAEEAbAAzAC8ATAAxADUAVwBtAEEAbAArAHEARwBUAHEASgAxADEAbgBMAGkAbABvADgANABvAHkAbABrAEYAbgB4ADYANQBEAFkANQBkAHMAeABDAHgAWABNACsAMAAxAGUAWABzAHUAVgBoAEgAcABmAFoAbABBAHMAMwB6AHgAcABvAEwAdwBYAHUAZwAwAEgAcQA1AG0ARwBCAGkALwBUAGsAbgBxAC8AZABWAGsANQBMAFYAQgBQAHAAQQBDADcANQBJAFQASwA0AGcAdAA3AE0AYwBqAEYAbABkAFEANgA4AFoAYQBqAFkAYwBNAEsATQB5AGYAaQBZAEwAUQB6ADQAbABwAFgAVgArADEAaAAyAHQAWQBPAHMARgBLAHoAcwB2ADIAVABsADAAWABvAGYAUgA0AHMATQBYAEYASwAyAGYAQgBPAEUAaABHAEQAVABoAGwANgB5AHgAMQBlAE8AbgBXAHMATwBMAEkAcABWAEYATwAyAFEATQBtAHAAbgBKAC8ATQAwAGEAawBvAHUAOABXAEgAMABpAFAAeABRAHkAZABKAFkAQQAxAHgATwBzADcASQB0AFIAYwBpAEwAQgB3AFMAOQBIAEwAVgBTAG8AUgBJADkAMQBRAGYAaQBvADEAZwBmAFkAZgBMAHkARwBtAFIAcwBNAGoARgB2AHQAawBMADcAcQBpAFgAbgBrAFEAbQAwAFQAQwBiAFMAdwA4AFMAegBQAHcAdABZAFQAUgBuAGIAZABzAEwATAB4AHEASQBIAGsASABMAGUANAAyAFkASwBRADQAZgBDADQAZQBWAGIAcwBZAHYAMQArAFAAVgBOAFcARwBCAGkAOABvAEoAZwBOAGwAMgAwAGsANQAvAGwAUgBXAGsAVwBoAFMAcQBOAGcAdABBAGEANABjAGwAdgBMAHgAbABNADIAbABwACsAeABzAGUAMgBZAGoAbAB1AFAAdABkAFMAWQBSAEIASgBPADgATwBIAFkAMwBXADQASwBxAHEAMQBjAGUAVwBoAGwALwBoAFkAOQBvADUAZgBiAFcATAByAFAAUwBuAFMAaQBuAFQATABwAHUATgBzAHQAYQBqAEUAYQBCAFYALwBnADcAUQB5AGwAMAB1AGgAbgAzADYAVgBhADUAaAAxAFEAcwAvACsAbQBsADAAMgBIADYAawBoAE0ATQA0AGcAUABRAC8AQQB2ADAAWgBoAGMAUABDAHUAeQBzAFAAbABFAEgAZgBPADMAVwB4AGkAeQBzAEoAWQBKAHEAMgBvADUARgAyAGQARgBiAFIAWgBUAHMAawAyAEsAeABBAHcAWAB2AHgAeQB1AFkAOAA0AFcASABXAHYATwB1AHQAbAB3AFgAawAxAEMAagBoAEMANgA0AE4AZABrAFYAcgBqAFkAYwA5AHYASQB1AEEAMQBhAEIAcwB6AFQATQAyAGEAaABuAEgAMQBuAEwATwBTAFgAVwBuAEYAOQBiAGcAMABYAFAAaQBmADAATgBqADMAWABFACsAVwBzADMAQwBOAG4ANABYAFkATgAyADgANwA2AE8AWAB6AFQAUwBsAEsANQBIAG8AdQBvAEsAdgBxAGkASwBhAC8AeABjAHYASwAyAGcAbwBVADcAdABmAHcAOABTADgALwBZAG0AVwBaAFcAYgA5AE0AVAA5ADgAUwBHADMAQwB5AGUAagBXAGEARgB3AGUARQBpAE8AdAA1AE8AMQBHADQAVgBNADcAZQBwAG0AYgArAC8AZgBxAE4AMABNADgAbQA1AGIAdQBuAEQARgBIAFgAQgBYAHcASQBtAEIAKwBSAFYAQgA3AGkAWQBLAEEAbgA1AGgASQBIAHgARwA0ADIATQBYAEYAWABKAHAAdgBNAGEAWQByAFAAcwBsAE4AUgA1AHMARABxAEYARwA5ADYAcwAwAFQAcgBoADkASAAwAHIAWQAxAGUAVwBNAFgAbQB6AG4AcABWAEgAYgBWAEsAOABiAHUASgBSAHAAcABNAGEAaABSAGkAMQBQAHoAZQBVAFMAaQAwAHAARwBUAFoATwB4AFoAaQBJAE8AbQBCAGgAMQBDAG8AZABJADUAWQByAG0ATABPADEAaAB2AHYAUABwAE0ARgBkAEsAdwBUADkAMgBmAEwAcwB1AFkAdABsADIANgB1AFoAdQA4AE4ARwB4AEUANAAzAG0AeQArADUATwBIADUARABSADIAYQBlAEIAYgBQAFYASQB6ADcANABaAGsAcQBkAE8AawBCADAAZwBwAFYAMQB4ADQAeQBzAFAATwBaAGgAWQBLAFMATwBjAGEAdgBsADcATABxAGcASgBVADMANgBiAE4AVQA2AFUAUgBmACsAeABXAEIAMgB1AGMAaQBUACsAVABoADgAeABjAFMATQBsAFYAVQBzADIARwA1AG0AMQBRAGsAMwBlADIANgBiAHUAWgBGAHQASgA2AFgAWQBoAHQAbwBvAFIAdgBtAG0AaQBNAG4AdQBvAFUAcABqAEkANwBQAEUAUwBuAEoAMgBrAEMATgBYAEwAUwB6AFoASgBuADIATwBHACsAegBNADMAVwBsAG0AdgBSAFMAQwBuAFUAbAAxAGsAUwAvAEYAMgBuAFcAaQBkAFAAVABMAHgAdQAyADMASQA5AE0ANABpAEgAbABzAFkATwAwAHgASwA5AE0AMwA2AGEAVABSADMAOABhAEIARwBJAGgASgBnAGYAdABQAHYAWgBUAFYAKwB0AEQAYgB4AFkAUAB5AEsAYQBtAFcANAB1AFQAcwBZAGgAKwBuAGIAegBoAFoASwBvAGwANAA5AGwAWQBIADQANgBNAE0AegBOAHYAawBZAE0AVgArAEMAdwBkAHUAVwBFAG4ATQBkADYASwB6AGkAYgB5AEsANABIAGUAbwBWAG4AcQBJAFQAYgBPAHgANgBtAEEAVgBFADkAZQBWAHMAdgBxAGMAagAzADAAMwBBADUAeQA1ADYAKwBSADIAawBvAFAAeQB6ADcAMgBsAGIAUgBQAEIAcQBIAGQAUgBJAHoATgB3ADUASgBxAFgAVgBVAGQAYwBUAFAAbABGAHkANgBUAE4AVwBtAGIAdQAxAEwASABsAG8AbwBQAEQATgAxAHoAUwBBAEcAdwBqAHYAZABTAEcAMwBpAGsAcQB5AGcAUQBmAFEAVwAxAE4AawBMAHMASgBUAHUAWgB2AHIAbQBIAFcASABnAHQAVAA5AHQAaABZAGUAOQBqAEYAbQBYAHQAdQBDAHAAVgBRAHIAcgBBAGkAbAA2AHoALwBxADEAOABYAGYAQQBRADYAbQA1AC8AaQBhAGkAcwBaAHgAVQA2AHUAUABuAFMAeAArAG8AQwBKAGMAYwB2AFYAOQBKAGwAVAB4AGUAaQAxADAAagAxAGYAYgAyAFQATgBRAFQAMAAzAEgAbABvAG8AcQBuAEIAaQAvAGwAeQAyADgAUgBFADAATABYAFQAVwBBAEIAawBGAFYAawA3AEcAMgBkAGgAOABYAHMAdgBxAGsAdwA3AG0ANwAzAFUAegBhADcAdQBiAEYAYwBkAGMANwBMAGgAaQBKAGkAawAzAFMASABhAHAARAA1AGsANgBnAE8AawBMAG4AVwB1ADMAdQBiADIAbwBEAEQANwBLADYANwB5AFUAVgBIAHYASgBLAEgASAB5AEkATQB2AEoAcABYAHMAbQBUAHQAMgB3AHMAKwBPAGsAbgBhAFgAYgBKAFIAZABiAEMAbwBYAG0AUwBCAFoANQB5AHAAcgA2AHIAMgBwAFcANwBGAE4AegA2AEwASwBOAFUAMQBlAE4ASgBEADEAMQBVAEMAeAB6AFkATABBADUAcwBYAGwARgBZAGsAegB3AGkAVgBCAGIAegBNAGoAMAA5AGMATABXAGMAdgBLAEcAagBXAFcANwBiAEUAeABaAHEAMgBiADYAZQBoAFcAVABWADgAcABZAGYAOQBUAEsAOQByAE4ATwBkAHAAKwBUAFgATQBwAG8ATAAvAEUAWgBRAGIATABLAGYAWgBUAEkAQQA1AEoAYgAyAGYAdwBzAGsAYwAzAHYAUgB1AE4AdwBVAGEANQB5AGsAMQB2AGwANQBuAEcAKwBnADkAcwBwAEIAcwA3AGQATQA3AFAAMQBwAEkAbgBJAEgAVgBhAG0AcgBOAEQAUgBiADMAbwBGAGYAUwBOAGsARABGAHUAaQA0AHEAYwBwAE8AYwB6AGYAWQBXAGIAdQBaAGoAawByADkAOQBWAHgAOABZAEcARgB1ADAALwAwADAAbgB0ADQAcABYAHMAZwBwAGkAYwBGAHoAUQB5ADkAMwBZAGQASwBzAHYAYgA1AE4AUgBDAGIANABXAGYAagBLAFIAVwB6AHQAbABXAHoAYwBMACsAVgBCAFgAdQA5AFQARgBsAG4AWgA4ADUAMgBDAHgAdgBPADIAdABsADIAeABjAGoAWgBaAEQAZABuAEgAMQBrADUARQBxAGMAaQBMAHQAbABBAFQAcABrAGYAbQBRAG8AVQBCAHAAQgBMAEwANgBQAGoANAB3AGMAQwBtAHkAZgB3ADQAdQA4AE4AZAB1AGwAOQBwAEQAaQAxAFIAdQBOAEYAcgBnADkAUwByAFkAYQB5AFcAcwBnAHQARABaAEsAZQA1AHkATwA5AEcAQgA3AG0AdgByAHoAZQBzAC8AZQBNADMASAB6AHEANQAvAHcARABsAHgAVABuAFcAdABoADgAVQBrAFgAVQBBAFQAdQBSACsANgB3AHMAMwBXAHQAbAA2AGwAbwA1ADQANgBQAGsALwBMAHgASQB3AGIAaABJAEsAMABQAG4ANgBKAG0ANwB0AFkAeQBvAFAAWABVAGMAdgArAEgAbgBZAHEAeQBIAE8ANAAvAHMAcABCAGMANgBYADIAeABZAFUAVgAvAGoALwBlAHAAeQBCAEkATABQAG0AeABxAGQANQBPAGEAWABPAGsAbgBNAHQAbgBFAHoAMgBVADcAMABRADcAcwBrAEMAQgArADcAVABqAHIAWgBjAGsAUwBLAFAANAA5ADUAVwBiAHoASAB6AHIAUgAxAGsAaABlAHcAVgBzAGUAMAAxAFYAcABtAHIATgBFAHcAYgBaAFcAQwBhAFMAdABxAG0AYgA5AEoAeQAvAEwAZABkAGgAWgB1ADEAcgBOAEMAKwByADEANgBWADMAZgAxAGYAaQBmAHIARAByAG0AWgB2AFUASABIAHEAbwBNAEIANgBlADkAVQBSAE8ANQAxAE0AVwB1AFQAawBkAEYATABhADQAbgBZAGEARwBmAFMAYQBqAE8AVABsADUAcwBZAHQAVgBEAEoAaABFAGoATgBpADAAYQBBAGsANgBRADQAZAA1AHoAMAA4AHcAbQBTAFcASwBlAHQAMQBEAEIAdQBRAFIAVQB6AFYANgB1AFkARgBGAGwATwA1AEUANABUAGkANwBiAG8AVwBTAEMAOQB4ADYATABOAGQAdABiAHUATQBiAEgAcABnAEkARQBMAGQAOQB6AGMAUwAzAE8AVABsAEcAawBpAG8AOQBDAEUAMAB1AFQAQgA3AEIAWQBDAEYAZwBqAGUAQwA0AFAAZgBoAGQATAB1AHAAMABqAHUASgBiAFAATQBTAFYAcQBSAGsAKwBTADgAKwByADcAYQBEAHUANQBuADIAcgBtAGYANABaAFMAKwB1AHIAaQBSAGIATwBaADIAcQBvADEAYgBxAFIAYQB1AEoANQBrAGwAbAA5AGQAQgBkAEkAcQBWAGkAMABuAFMAZwBQAEgAUQB6AEwAbAA0AEUAegBHAHAAVgBtAEsAZgAyAGIAZwBoAGUAUQBlAHgAYQBRADcAaQAwAGgAMABrADUAYgBoAEkAeQBYAGYAegBwAE4AQgBCAHEAVwBUAEYANgA4AHgAUQBwAFkAZABhAG4AUgArAGoATABZAEQAVgBBAHoAYQBQAFMARwBJAEoAQgBBAEsAQgBRAEMAQQBRAEMAQQBRAEMAZwBVAEEAZwBFAEEAZwBFAEEAawBFAFkAKwBlAHEAcgAvAHcAKwBEADcAYwB1AG4AVgBuAHQAUwBmAFEAQQBBAEEAQQBCAEoAUgBVADUARQByAGsASgBnAGcAZwA9AD0A";//System.IO.File.ReadAllText(form_orden_compra.Properties.Resources.cripted);
                byte[] decrypted = Convert.FromBase64String(text);
                string result = System.Text.Encoding.Unicode.GetString(decrypted);
                byte[] imageBytes = Convert.FromBase64String(result);
                MemoryStream ms = new MemoryStream(imageBytes, 0, imageBytes.Length);
                ms.Write(imageBytes, 0, imageBytes.Length);
                Image img = Image.FromStream(ms, true);
                //convertirlo a imagen
                g.DrawString("ING. MIGUEL ANGEL USABIAGA", fuente1, brsh, 135, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                //Image img = form_orden_compra.Properties.Resources.ADMINISTRA;
                g.DrawImage(img, 136, 248, 50, 30);
            }

            if (factura != "ALMACEN" && factura != "EXTERNO")//fuente7
            {
                if (CadenaRecibosF.Length > 0)
                {
                    g.DrawString("Facturas:", fuente7, brsh, 50, 185);
                    g.DrawString(CadenaRecibosF, fuente7, brsh, 50, 188);
                }
                if (CadenaRecibosP.Length > 0)
                {
                    g.DrawString("Pedimentos:", fuente7, brsh, 50, 193);
                    g.DrawString(CadenaRecibosP, fuente7, brsh, 50, 196);
                }

                //fecha recoleccion
                g.DrawString("Recoleccion: ", fuente7, brsh, 50, 230);
                g.DrawString(CadenaFechaReco, fuente7, brsh, 65, 230);

                g.DrawString("Recepcion: ", fuente7, brsh, 100, 230);
                g.DrawString(CadenaFechaRece, fuente7, brsh, 113, 230);
            }

            string linea1 = "";
            string linea2 = "";
            string linea3 = "";
            List<string> r_e_c = new List<string>();
            if (factura != "ALMACEN" && factura != "EXTERNO")
            {
                if (factura == "MATERIAP") //traer recibos de mp del historico
                {
                    g.DrawString("Recibos:", fuente1, brsh, 33, 200);

                    thisConnection.Open();
                    cmnd1 = thisConnection.CreateCommand();
                    if (grado == "GRADO1")
                        cmnd1.CommandText = "SELECT hrp_recibo FROM tb_hist_recepcion WHERE hrp_numoc = '" + orden + "'";
                    else
                        cmnd1.CommandText = "SELECT hrp_recibo FROM tb_hist_recepcion WHERE hrp_numoc_g2 = '" + orden + "'";
                    reader1 = cmnd1.ExecuteReader();
                    if (reader1.HasRows)
                    {
                        while (reader1.Read())
                        {
                            r_e_c.Add(reader1["hrp_recibo"].ToString().Trim());
                        }
                    }
                    reader1.Close();
                    reader1.Dispose();
                    cmnd1.Dispose();
                    thisConnection.Close();

                    int renrec = 200;
                    string cad = "";
                    int v = 0;
                    if (r_e_c.Count < 9)
                    {
                        foreach (string s in r_e_c)
                        {
                            cad += s + ",";
                        }
                        g.DrawString(cad.TrimStart(','), fuente1, brsh, 50, renrec);
                    }
                    else
                    {
                        foreach (string s in r_e_c)
                        {
                            if (v == 9)
                            {
                                g.DrawString(cad.TrimStart(','), fuente1, brsh, 50, renrec);
                                cad = "";
                                renrec = renrec + 5;
                                v = 0;
                                cad += s + ",";
                                v++;
                            }
                            else
                            {
                                cad += s + ",";
                                v++;
                            }
                        }
                        g.DrawString(cad.TrimStart(','), fuente1, brsh, 50, renrec);

                    }

                }
                else //traer las liquidaciones
                {
                    thisConnection.Open();
                    cmnd1 = thisConnection.CreateCommand();
                    cmnd1.CommandText = "SELECT liq FROM tb_det_ordenescompra WHERE numero_oc = '" + orden + "'";
                    reader1 = cmnd1.ExecuteReader();
                    int contador = 0;
                    if (reader1.HasRows)
                    {
                        while (reader1.Read())
                        {
                            if (contador <= 7)
                                linea1 += reader1["liq"].ToString().Trim() + ",";
                            else if (contador > 7 && contador <= 14)
                                linea2 += reader1["liq"].ToString().Trim() + ",";
                            else
                                linea3 += reader1["liq"].ToString().Trim() + ",";
                            contador++;
                        }
                    }
                    reader1.Close();
                    reader1.Dispose();
                    cmnd1.Dispose();
                    thisConnection.Close();

                    g.DrawString(linea1, fuente6, brsh, 20, 259);
                    if (linea2 != "")
                        g.DrawString(linea2, fuente6, brsh, 20, 262);
                    if (linea3 != "")
                        g.DrawString(linea3, fuente6, brsh, 20, 265);
                }


            }
            else
            {
                if (observaciones.Length <= 70)
                {
                    linea1 = observaciones;
                    g.DrawString(linea1, fuente6, brsh, 20, 260);
                }

                else if (observaciones.Length >= 71 && observaciones.Length <= 140)
                {
                    linea1 = observaciones.Substring(0, 70);
                    linea2 = observaciones.Substring(70, (observaciones.Length - 70));

                    g.DrawString(linea1, fuente6, brsh, 20, 259);
                    g.DrawString(linea2, fuente6, brsh, 20, 262);
                }
                else
                {
                    linea1 = observaciones.Substring(0, 70);
                    linea2 = observaciones.Substring(71, 69);
                    linea3 = observaciones.Substring(140, (observaciones.Length - 140));

                    g.DrawString(linea1, fuente6, brsh, 20, 259);
                    g.DrawString(linea2, fuente6, brsh, 20, 262);
                    g.DrawString(linea3, fuente6, brsh, 20, 265);
                }
            }



        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            lap++;
            if (lap == 300)
            {
                carga_datos();
                button1_Click(null, null);
                lap = 0;
            }
        }

        public void enviarcorreo(string qry)
        {
            string str = qry;
            MailMessage message = new MailMessage();
            message.To.Add("aescamilla@mrlucky.com.mx");
            message.Subject = "Error de sistema";
            message.SubjectEncoding = Encoding.UTF8;
            message.Body = str;
            message.BodyEncoding = Encoding.UTF8;
            message.IsBodyHtml = true;
            message.From = new MailAddress("aescamilla@mrlucky.com.mx");
            SmtpClient smtpClient = new SmtpClient();
            smtpClient.Credentials = (ICredentialsByHost)new NetworkCredential("aescamilla", "atrejo");
            smtpClient.Port = 587;
            smtpClient.EnableSsl = true;
            smtpClient.Host = "mail1.mrlucky.com.mx";
            try
            {
                smtpClient.Send(message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Mensaje no enviado");
            }
        }

        private void btnVerificaPdf_Click(object sender, EventArgs e)
        {
            ordenes2.Clear();
            thisConnection.Open();//'" + DateTime.Now.AddDays(-31).ToShortDateString() + "'
            adapter1 = new SqlDataAdapter("SELECT A.numero_oc, A.cveprov_oc, A.nomprov_oc, A.fecha_oc, A.tipo_oc, A.aut_oc, B.correo, A.nombrecu_oc, A.subtotal_oc, A.iva_oc, A.total_oc, A.tipo_oc, A.solicito_oc, A.elaboro_oc, A.obser_oc, A.UsuLogin, A.Fecha_Autoriza, A.id_equipo, A.desc_oc, A.pordesc_oc, A.req_oc, B.cfdi, B.tipo, B.pago, B.direcciones, " +
                "B.retiva_oc, B.retisr_oc, B.cedular_oc FROM tb_mstr_ordencompra A JOIN tb_oc_cfdi B " +
                "ON A.numero_oc = B.numero_oc " +
                "WHERE A.aut_oc = '1' AND A.status_oc = 'A' AND A.fecha_oc > '05/08/2024' /*AND A.elaboro_oc in ('ARELI ROCHA') AND A.nombrecu_oc in ('SUBSIDIO ALIMENTOS', 'FLETES MATERIAL DE EMPAQUE', 'EQUIPO DE SEGURIDAD')*/ ORDER BY A.numero_oc", thisConnection);
            adapter1.Fill(ordenes2, "maestro");//AND A.numero_oc = '196457' AND A.fecha_oc < '16/03/2023'
            adapter1.Fill(ordenes2, "maestro2");

            adapter1 = new SqlDataAdapter("SELECT C.* FROM tb_mstr_ordencompra A JOIN tb_det_ordenescompra C ON A.numero_oc = C.numero_oc " +
                "WHERE A.aut_oc = '1' AND A.status_oc = 'A' AND A.fecha_oc > '05/08/2024' /*AND A.elaboro_oc in ('ARELI ROCHA') AND A.nombrecu_oc in ('SUBSIDIO ALIMENTOS', 'FLETES MATERIAL DE EMPAQUE', 'EQUIPO DE SEGURIDAD')*/ ORDER BY A.numero_oc, C.conse", thisConnection);
            adapter1.Fill(ordenes2, "detalle");//AND A.numero_oc = '196457' AND A.fecha_oc < '16/03/2023'

            string pdf = "";

            foreach (DataRow rt in ordenes2.Tables["maestro"].Rows)
            {
                string fecha_oc_data = Convert.ToDateTime(rt["fecha_oc"].ToString().Trim()).Year.ToString();
                //pdf = @"\\gabira1\OrdenCompra\OC_" + fecha_oc_data + "\\oc_" + rt["numero_oc"].ToString().Trim() + ".pdf";
                if (!File.Exists(pdf))
                {
                    //dataGridView2.Rows.Add(rt["numero_oc"].ToString().Trim());
                }
                else
                {
                    //borrar renglon de maestro2
                    foreach (DataRow rt2 in ordenes2.Tables["maestro2"].Select("numero_oc = '" + rt["numero_oc"] + "'"))
                    {

                        rt2.Delete();
                        rt2.AcceptChanges();
                    }
                }
            }
            dataGridView2.DataSource = ordenes2.Tables["maestro2"];
            thisConnection.Close();
        }

        private void btnGenerarPdf_Click(object sender, EventArgs e)
        {
            foreach (DataRow rt in ordenes2.Tables["maestro2"].Rows)
            {
                orden = rt["numero_oc"].ToString().Trim();
                prov = rt["cveprov_oc"].ToString().Trim();
                proveedor = rt["nomprov_oc"].ToString().Trim();
                fecha = Convert.ToDateTime(rt["fecha_oc"].ToString()).ToShortDateString();
                moneda = rt["tipo_oc"].ToString().Trim();
                autorizo = rt["UsuLogin"].ToString().Trim();
                fecha_autorizo = rt["Fecha_Autoriza"].ToString();
                cargo = rt["nombrecu_oc"].ToString().Trim();
                elaboro = rt["elaboro_oc"].ToString().Trim();
                solicitante = rt["solicito_oc"].ToString().Trim();
                observaciones = rt["obser_oc"].ToString().Trim();
                descuento = rt["pordesc_oc"].ToString().Trim();
                desc_importe = rt["desc_oc"].ToString().Trim();
                datosproveedor();
                sumatoria_ieps2();
                subtotal = rt["subtotal_oc"].ToString().Trim();
                iva = rt["iva_oc"].ToString().Trim();
                total = rt["total_oc"].ToString().Trim();
                cfdi = rt["cfdi"].ToString().Trim();
                tipo = rt["tipo"].ToString().Trim();
                pago = rt["pago"].ToString().Trim();
                requisicion = rt["req_oc"].ToString().Trim();

                eq_clave = rt["id_equipo"].ToString().Trim();

                retiva = rt["retiva_oc"].ToString().Trim();
                retisr = rt["retisr_oc"].ToString().Trim();
                cedula = rt["cedular_oc"].ToString().Trim();

                if (cargo == "GASTOS MANTENIMIENTO VEHICULOS")
                {
                    valor = 1;
                }
                if (cargo == "MANT.EQ.TRANSP. CAMIONETAS")
                {
                    valor = 2;
                }
                if (cargo == "MANT.EQ.TRANSP.AUTOS")
                {
                    valor = 1;
                }
                if (cargo == "MONTACARGAS")
                {
                    valor = 3;
                }
                if (valor > 0)
                    datosvehiculo();

                if (pago == "99")
                    pago_desc = "POR DEFINIR";
                else if (pago == "01")
                    pago_desc = "EFECTIVO";
                else if (pago == "02")
                    pago_desc = "CHEQUE";
                else
                    pago_desc = "TRANSFERENCIA";

                datoscfdimetodo();
                datoselaboro();

                printDocument2.PrinterSettings.PrinterName = "Foxit Reader PDF Printer";
                printDocument2.Print();
                printDocument2.Dispose();

                string pdfpattern = @"c:\\Reportes\document.pdf";
                string pdf = "";

                //if (thisConnection.ConnectionString.Contains("189.206.160.206"))
                //pdf = @"c:\\Reportes\oc_" + orden + ".pdf";
                //else
                //pdf = @"c:\\Reportes\OrdenCompra\oc_" + orden + ".pdf";
                pdf = @"\\gabira1\OrdenCompra\OC_" + DateTime.Now.Year.ToString() + "\\oc_" + orden + ".pdf";

                if (!File.Exists(pdfpattern))
                {
                    using (FileStream fs = File.Create(pdfpattern)) { }
                }
                if (File.Exists(pdf))
                    File.Delete(pdf);
                File.Copy(pdfpattern, pdf, true);

                ////SACAR CORREO ELECTRONICO DEL PROVEEDOR Y QUIEN ELABORO
                //string correos = "";
                //string correo_elaboro = "";
                //string usuari_elaboro = "";
                //string contra_elaboro = "";
                //thisConnection.Open();
                //cmnd1 = thisConnection.CreateCommand();
                //cmnd1.CommandText = "SELECT prov_email FROM tb_cat_proveedor WHERE prov_clave = '" + prov + "'";
                //reader1 = cmnd1.ExecuteReader();
                //if (reader1.HasRows)
                //{
                //    reader1.Read();
                //    correos = reader1["prov_email"].ToString().Trim();
                //}
                //reader1.Close();
                //reader1.Dispose();
                //cmnd1.Dispose();

                //cmnd1 = thisConnection.CreateCommand();
                //cmnd1.CommandText = "SELECT usu_mail, usu_usu, usu_pwd FROM tb_cat_usuarios_emp WHERE usu_nombre = '" + elaboro + "'";
                //reader1 = cmnd1.ExecuteReader();
                //if (reader1.HasRows)
                //{
                //    reader1.Read();
                //    correo_elaboro = reader1["usu_mail"].ToString().Trim();
                //    usuari_elaboro = reader1["usu_usu"].ToString().Trim();
                //    contra_elaboro = reader1["usu_pwd"].ToString().Trim();
                //}
                //reader1.Close();
                //reader1.Dispose();
                //cmnd1.Dispose();


                ////ENVIO DE ORDEN AL PROVEEDOR
                //MailMessage message = new MailMessage();
                //SmtpClient smtp = new SmtpClient();

                //string file = pdf;
                //Attachment data = new Attachment(file);
                //message.Attachments.Add(data);

                //if (correos != "")
                //{
                //    if (correos.Contains(";"))
                //    {
                //        string[] emails = correos.Split(';');
                //        foreach (string em in emails)
                //        {
                //            message.To.Add(em);
                //        }
                //    }
                //    else
                //        message.To.Add(correos);
                //    message.From = new MailAddress(correo_elaboro);
                //    //message.To.Add(new MailAddress(correos));
                //    message.Bcc.Add(new MailAddress("aescamilla@mrlucky.com.mx"));
                //    message.CC.Add(new MailAddress(correo_elaboro));
                //    string body = "<html><body><p>Hola buen dia</p><p>Se envia la orden de compra " + orden + " para pedido de material.</p><p>Gracias</p><p>Atentamente</p><p>" + elaboro + "</p><p>Si ya recibió la orden favor de hacer caso omiso al correo</p></body></html>";
                //    message.IsBodyHtml = true;
                //    message.SubjectEncoding = System.Text.Encoding.UTF8;
                //    message.BodyEncoding = System.Text.Encoding.UTF8;
                //    message.Subject = "Envio de Orden de Compra " + orden + ".";
                //    message.Body = body;
                //    message.From = new MailAddress(correo_elaboro, elaboro);
                //    smtp.Credentials = new System.Net.NetworkCredential(usuari_elaboro, contra_elaboro);
                //    smtp.Port = 587;
                //    smtp.Host = "mail1.mrlucky.com.mx";
                //    smtp.EnableSsl = true;

                //    smtp.Send(message);
                //}
                //else
                //{

                //    message.From = new MailAddress(correo_elaboro);
                //    message.To.Add(new MailAddress(correo_elaboro));
                //    message.Bcc.Add(new MailAddress("aescamilla@mrlucky.com.mx"));
                //    string body = "<html><body><p><h2>El Proveedor " + proveedor + "(" + prov + ")" + " no tiene correo electronico</h2></p><p>Hola buen dia</p><p>Se envia la orden de compra " + orden + " para pedido de material.</p><p>Gracias</p><p>Atentamente</p><p>" + elaboro + "</p><p>Si ya recibió la orden favor de hacer caso omiso al correo</p></body></html>";
                //    message.IsBodyHtml = true;
                //    message.SubjectEncoding = System.Text.Encoding.UTF8;
                //    message.BodyEncoding = System.Text.Encoding.UTF8;
                //    message.Subject = "Envio de Orden de Compra " + orden + ". Correo no enviado al proveedor: " + proveedor;
                //    message.Body = body;
                //    message.From = new MailAddress(correo_elaboro, elaboro);
                //    smtp.Credentials = new System.Net.NetworkCredential(usuari_elaboro, contra_elaboro);
                //    smtp.Port = 587;
                //    smtp.Host = "mail1.mrlucky.com.mx";
                //    smtp.EnableSsl = true;

                //    smtp.Send(message);
                //}

                //cmnd1 = thisConnection.CreateCommand();
                //cmnd1.CommandText = "UPDATE tb_oc_cfdi SET correo = '1' WHERE numero_oc = '" + orden + "'";
                //cmnd1.ExecuteNonQuery();
                //cmnd1.Dispose();

                //thisConnection.Close();

                //LIMPIAR CONTROLES
                orden = "";//
                prov = "";//
                proveedor = "";//
                domicilio = "";//
                ciudad = "";//
                cp = "";//
                telefono = "";//
                rfc = "";//

                fecha = "";//
                cargo = "";//
                ieps = "";//
                subtotal = "";//
                iva = "";//
                descuento = "";//
                desc_importe = "";//
                total = "";//
                moneda = "";//

                cfdi = "";//
                pago = "";//
                tipo = "";//

                cfdi_desc = "";//
                pago_desc = "";//
                tipo_desc = "";//

                solicitante = "";//
                requisicion = "";//
                elaboro = "";//
                solicitante_desc = "";//

                observaciones = "";//

                autorizo = "";//
                fecha_autorizo = "";//

                valor = 0;

                eq_clave = "";//
                eq_nombre = "";//
                eq_marca = "";//
                eq_placas = "";//
                eq_chofer = "";//

                retiva = "";
                retisr = "";
                cedula = "";

                counter2 = 1;
                hoja_nueva2 = false;
            }
        }

        int counter2 = 1;
        bool hoja_nueva2 = false;
        private void printDocument2_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
            if (e.HasMorePages == false)
            {
                hoja_nueva2 = false;
            }


            e.Graphics.PageUnit = GraphicsUnit.Millimeter;
            Graphics g = e.Graphics;
            SolidBrush brsh = new SolidBrush(Color.Black);

            Font fuente1 = new System.Drawing.Font("Verdana", 9);
            Font fuente2 = new System.Drawing.Font("Verdana", 8);
            //Font fuente2 = new System.Drawing.Font("Verdana", 6);
            Font fuente3 = new System.Drawing.Font("Verdana", 14);
            Font fuente4 = new System.Drawing.Font("Verdana", 6);
            Font fuente5 = new System.Drawing.Font("Verdana", 28);
            Font fuente6 = new System.Drawing.Font("Verdana", 7);
            Font fuente7 = new System.Drawing.Font("Verdana", 6);
            g.DrawImage(autoriza_correo.Properties.Resources.orden_compra, 0, 0);
            g.DrawString("E", fuente3, brsh, 170, 25);
            g.DrawString(orden, fuente3, brsh, 180, 25);
            g.DrawString(fecha, fuente1, brsh, 120, 34);
            g.DrawString(proveedor, fuente1, brsh, 25, 34);
            //g.DrawString(DDLcuenta.SelectedItem.ToString(), fuente1, brsh, 125, 33);
            //g.DrawString(DDLCargo.SelectedItem.ToString(), fuente1, brsh, 125, 33);
            g.DrawString(cargo, fuente1, brsh, 130, 39);
            datosproveedor();
            g.DrawString(domicilio + " " + cp, fuente1, brsh, 25, 44);
            g.DrawString(ciudad + " " + rfc + " " + telefono, fuente1, brsh, 25, 49);
            //datosvehiculo();
            //if (valor > 0)
            //{
            //    g.DrawString(eq_clave + " " + eq_nombre, fuente1, brsh, 120, 44);
            //    g.DrawString(eq_marca + " " + eq_placas + " " + eq_chofer, fuente1, brsh, 120, 49);
            //}

            valor = 0;

            int top = 61;
            string des = "";

            int top_iva = 0;
            foreach (DataRow rw in ordenes2.Tables["detalle"].Select("numero_oc = '" + orden + "' "))//AND conse = '" + counter + "'
            {
                if (Convert.ToInt32(rw["conse"].ToString().Trim()) == counter2)
                {
                    if (cargo == "SERVICIO MEDICO")
                    {
                        thisConnection.Open();
                        cmnd1 = thisConnection.CreateCommand();
                        cmnd1.CommandText = "SELECT emp_caja FROM tb_cat_empaqueS WHERE emp_clave = '" + rw["prod_clave"].ToString().Trim() + "'";
                        reader1 = cmnd1.ExecuteReader();
                        reader1.Read();
                        string cant_x_caja = reader1["emp_caja"].ToString().Trim();
                        reader1.Close();
                        reader1.Dispose();
                        cmnd1.Dispose();
                        thisConnection.Close();
                        string cantidad = "";
                        if (rw["prod_clave"].ToString().Trim() != "")
                            cantidad = Math.Round(Convert.ToDecimal(rw["cantidad_oc"].ToString()) / Convert.ToDecimal(cant_x_caja), 2).ToString();
                        else
                            cantidad = Convert.ToDecimal(rw["cantidad_oc"]).ToString();
                        //g.DrawString(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00"), fuente2, brsh, posicion2(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00")), top);//cantidad
                        g.DrawString(Convert.ToDecimal(cantidad).ToString("###,###,###,##0.00"), fuente2, brsh, posicion2(Convert.ToDecimal(cantidad).ToString("###,###,###,##0.00")), top);//cantidad
                    }
                    else
                        g.DrawString(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00"), fuente2, brsh, posicion2(Convert.ToDecimal(rw["cantidad_oc"].ToString()).ToString("###,###,###,##0.00")), top);//cantidad
                    g.DrawString(rw["unidad_oc"].ToString(), fuente2, brsh, 33, top);//unidad
                    des = rw["nomprod_oc"].ToString().Trim();

                    string cod = "";
                    if (rw["prod_clave"].ToString() != "")
                    {
                        cod = rw["prod_clave"].ToString().Trim() + " " + des;
                    }
                    else
                    {
                        cod = des;
                    }

                    des = cod;

                    if (des.Contains('\n') == true)
                    {
                        top_iva = top;
                        string cad1 = des;
                        string newest = "";
                        int cad_length = cad1.Length;
                        if (cad_length <= 55)
                            g.DrawString(des, fuente2, brsh, 50, top);//descripcion
                        else
                        {
                            string[] dec = cad1.Split('\n');
                            top_iva = top_iva + (dec.Length * 3);
                            foreach (string d in dec)
                            {
                                if (d.Length >= 55)
                                {
                                    //for (int y = d.Length - 1; y >= 0; y--)
                                    //{
                                    //    if (d[y].ToString() == " ")
                                    //        d[y].ToString().Replace(" ", "\n");
                                    //}
                                    string sub1 = "";
                                    string sub2 = "";
                                    string sub3 = "";
                                    sub1 = d.Substring(0, 54) + "\n";
                                    sub2 = d.Substring(54);
                                    if (sub2.Length >= 55)
                                    {
                                        string sub1_a = "";
                                        string sub2_a = "";
                                        sub1_a = sub2.Substring(0, 54) + "\n";
                                        sub2_a = sub2.Substring(54);
                                        if (sub2_a.Length >= 55)
                                        {
                                            string sub1_b = "";
                                            string sub2_b = "";
                                            sub1_b = sub2_a.Substring(0, 54) + "\n";
                                            sub2_b = sub2_a.Substring(54);
                                            sub2_a = sub1_b + sub2_b;
                                        }
                                        else
                                            sub2_a += "\n";
                                        sub2 = sub1_a + sub2_a;
                                    }
                                    else
                                        sub2 += "\n";
                                    sub3 = sub1 + sub2;

                                    newest += sub3;
                                }
                                else
                                {
                                    newest += d.ToString() + "\n";
                                }
                            }
                            des = newest.TrimEnd('\n');
                            g.DrawString(des, fuente2, brsh, 50, top);//descripcion
                        }
                    }
                    else
                    {
                        if (des.Length <= 55)
                        {
                            g.DrawString(des, fuente2, brsh, 50, top);//descripcion
                        }

                        else
                        {
                            int contador = 0;
                            int acumulado = 0;
                            contador = des.Length;
                            if (acumulado == 0)
                            {
                                string cadA = des.Substring(0, 54);
                                g.DrawString(cadA, fuente2, brsh, 50, top);//descripcion
                                acumulado = acumulado + 54;
                            }

                            contador = des.Length - acumulado;
                            if (contador <= 54)
                            {
                                top = top + 3;
                                string cadB = des.Substring(acumulado, contador);
                                g.DrawString(cadB, fuente2, brsh, 50, top);//descripcion
                                acumulado = acumulado + 54;
                            }
                            else
                            {
                                top = top + 3;
                                string cad0 = des.Substring(acumulado, 54);
                                g.DrawString(cad0, fuente2, brsh, 50, top);//descripcion
                                acumulado = acumulado + 54;
                                contador = des.Length - acumulado;
                                if (contador <= 54)
                                {
                                    top = top + 3;
                                    string cad1 = des.Substring(acumulado, contador);
                                    g.DrawString(cad1, fuente2, brsh, 50, top);//descripcion
                                    acumulado = acumulado + 54;
                                }
                                else
                                {
                                    top = top + 3;
                                    string cad2 = des.Substring(acumulado, 54);
                                    g.DrawString(cad2, fuente2, brsh, 50, top);//descripcion
                                    acumulado = acumulado + 54;
                                    contador = des.Length - acumulado;
                                    if (contador <= 54)
                                    {
                                        top = top + 3;
                                        string cad3 = des.Substring(acumulado, contador);
                                        g.DrawString(cad3, fuente2, brsh, 50, top);//descripcion
                                        acumulado = acumulado + 54;
                                    }
                                    else
                                    {
                                        top = top + 3;
                                        string cad4 = des.Substring(acumulado, 54);
                                        g.DrawString(cad4, fuente2, brsh, 50, top);//descripcion
                                        acumulado = acumulado + 54;
                                        contador = des.Length - acumulado;
                                        if (contador <= 54)
                                        {
                                            top = top + 3;
                                            string cad5 = des.Substring(acumulado, contador);
                                            g.DrawString(cad5, fuente2, brsh, 50, top);//descripcion
                                            acumulado = acumulado + 54;
                                        }
                                    }
                                }
                            }


                        }
                    }
                    g.DrawString(Convert.ToDecimal(rw["precio_oc"].ToString()).ToString("###,##0.0000"), fuente2, brsh, posicion3(Convert.ToDecimal(rw["precio_oc"].ToString()).ToString("###,##0.0000")), top);//precio unitario
                    //g.DrawString(Convert.ToDecimal(dt2.Rows[i][7].ToString()).ToString("###,##0.00"), fuente2, brsh, posicion5(dt2.Rows[i][7].ToString()), top);//importe
                    g.DrawString(Convert.ToDecimal(rw["importe_oc"].ToString()).ToString("###,##0.0000"), fuente2, brsh, posicion5a(Convert.ToDecimal(rw["importe_oc"].ToString()).ToString("###,##0.0000")), top);//importe

                    //dibujar la parte del iva por producto
                    if (Convert.ToDecimal(rw["iva_oc"].ToString()) > 0)
                    {
                        if (top_iva > 0)
                            g.DrawString("I.V.A.: " + Convert.ToDecimal(rw["iva_oc"].ToString()).ToString("###,##0.0000"), fuente7, brsh, 50, top_iva);
                        else
                            g.DrawString("I.V.A.: " + Convert.ToDecimal(rw["iva_oc"].ToString()).ToString("###,##0.0000"), fuente7, brsh, 50, top + 3);
                    }

                    string[] cad = des.Split('\n');
                    if (cad.Length > 1)
                        top = ((cad.Length) * 3) + (top + 3);
                    else
                        top = top + 3;

                    if (top >= 200)//211
                    {
                        g.DrawString("CONTINUA EN LA SIGUIENTE PAGINA...  ", fuente1, brsh, 50, 230);//ieps
                        e.HasMorePages = true;
                        hoja_nueva2 = true;
                        top = 0;
                        //counter = 1;
                        //counter = counter + 1;
                        counter2++;
                        break;
                    }
                    top = top + 3;
                    counter2++;
                }
            }

            //DATOS SAT
            g.DrawString("DATOS DE FACTURACION:", fuente2, brsh, 50, 216);
            g.DrawString("Uso de CFDI: " + cfdi_desc, fuente2, brsh, 50, 219);
            g.DrawString("Forma de pago: " + pago_desc, fuente2, brsh, 50, 222);
            g.DrawString("Metodo de pago: " + tipo_desc, fuente2, brsh, 50, 225);
            //FIN DATOS SAT

            g.DrawString("SOLICITANTE", fuente2, brsh, 50, 235);//solicitante
            g.DrawString("REQUISICION", fuente2, brsh, 50, 240);//requisicion
            g.DrawString("ELABORO", fuente2, brsh, 50, 245);//requisicion
            g.DrawString(solicitante + " " + solicitante_desc, fuente2, brsh, 75, 235);//solicitante
            g.DrawString(requisicion, fuente2, brsh, 75, 240);//requisicion
            g.DrawString(elaboro, fuente2, brsh, 75, 245);//elaboro

            if (hoja_nueva2 == false)
            {
                g.DrawString("I.E.P.S. ", fuente1, brsh, 155, 210);
                g.DrawString("Sub-Total ", fuente1, brsh, 155, 215);
                string signo = "$";
                if (moneda == "E")
                    signo = "€";

                if (descuento == "")
                {
                    desc_importe = "0.00";
                    descuento = "0";
                }
                g.DrawString("Desc " + descuento + "%", fuente1, brsh, 155, 220);
                g.DrawString(signo + " " + Convert.ToDecimal(desc_importe).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(desc_importe).ToString("###,##0.0000")), 220);//descuento

                g.DrawString("I.V.A. 16%", fuente1, brsh, 155, 225);//iva
                g.DrawString(signo + " " + Convert.ToDecimal(iva).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(iva).ToString("###,##0.0000")), 225);//iva

                g.DrawString("Ret IVA ", fuente1, brsh, 155, 230);//retencion IVA
                g.DrawString(signo + " " + Convert.ToDecimal(retiva).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(retiva).ToString("###,##0.0000")), 230);//iva

                g.DrawString("Ret ISR ", fuente1, brsh, 155, 235);//retencion ISR
                g.DrawString(signo + " " + Convert.ToDecimal(retisr).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(retisr).ToString("###,##0.0000")), 235);//iva

                g.DrawString("Cedular ", fuente1, brsh, 155, 240);//Cedular
                g.DrawString(signo + " " + Convert.ToDecimal(cedula).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(cedula).ToString("###,##0.0000")), 240);//iva

                g.DrawString("Total     ", fuente1, brsh, 155, 245);//total
                g.DrawString(signo + " " + Convert.ToDecimal(ieps).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(ieps).ToString("###,##0.0000")), 210);//ieps
                g.DrawString(signo + " " + Convert.ToDecimal(subtotal).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(subtotal).ToString("###,##0.0000")), 215);//subtotal
                g.DrawString(signo + " " + Convert.ToDecimal(total).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(total).ToString("###,##0.0000")), 245);//total

                if (moneda == "P")
                    g.DrawString("M.N.", fuente1, brsh, 165, 245);
                else if (moneda == "D")
                    g.DrawString("U.S.D.", fuente1, brsh, 165, 245);
                else
                    g.DrawString("EUR.", fuente1, brsh, 165, 245);

                //g.DrawString("I.E.P.S.  ", fuente1, brsh, 155, 225);//ieps
                //g.DrawString("Sub-Total ", fuente1, brsh, 155, 230);//subtotal

                //string signo = "$";
                //if (moneda == "E")
                //    signo = "€";
                //g.DrawString("I.V.A. 16%", fuente1, brsh, 155, 235);//iva
                //g.DrawString(signo + " " + Convert.ToDecimal(iva).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(iva).ToString("###,##0.0000")), 235);//iva

                //if (descuento == "")
                //{
                //    desc_importe = "0.00";
                //    descuento = "0";
                //}
                //g.DrawString("Desc " + descuento + "%", fuente1, brsh, 155, 240);//descuento
                //g.DrawString(signo + " " + Convert.ToDecimal(desc_importe).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(desc_importe).ToString("###,##0.0000")), 240);//descuento


                //g.DrawString("Total     ", fuente1, brsh, 155, 245);//total
                //g.DrawString(signo + " " + Convert.ToDecimal(ieps).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(ieps).ToString("###,##0.0000")), 225);//ieps
                //g.DrawString(signo + " " + Convert.ToDecimal(subtotal).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(subtotal).ToString("###,##0.0000")), 230);//subtotal
                //g.DrawString(signo + " " + Convert.ToDecimal(total).ToString("###,##0.0000"), fuente1, brsh, posicion5(Convert.ToDecimal(total).ToString("###,##0.0000")), 245);//total

                //if (moneda == "P")
                //    g.DrawString("M.N.", fuente1, brsh, 165, 245);
                //else if (moneda == "D")
                //    g.DrawString("U.S.D.", fuente1, brsh, 165, 245);
                //else
                //    g.DrawString("EUR.", fuente1, brsh, 165, 245);


            }

            //string[] DATOS;
            //DATOS = lblAutorizado.Text.Split('*');
            string log = autorizo;//DATOS[0].ToString();
            //string fch = DATOS[1].ToString();
            if (log == "C")
            {
                g.DrawString("CLAUDIA MORENO", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.C;
                g.DrawImage(img, 135, 242, 50, 30);
            }
            if (log == "MDELRIO")
            {
                g.DrawString("MAURICIO DEL RIO", fuente1, brsh, 143, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.MDELRIO;
                g.DrawImage(img, 138, 246, 50, 30);
            }
            if (log == "OLIVIER")
            {
                g.DrawString("OLIVIER JARIEL", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.OLIVIER;
                g.DrawImage(img, 130, 251, 70, 17);
            }
            if (log == "RICO")
            {
                g.DrawString("LEOPOLDO RICO", fuente1, brsh, 146, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                Image img = autoriza_correo.Properties.Resources.RICO;
                g.DrawImage(img, 130, 247, 60, 25);
            }
            if (log == "ADMINISTRA")
            {
                //leer archivo de texto
                string text = "aQBWAEIATwBSAHcAMABLAEcAZwBvAEEAQQBBAEEATgBTAFUAaABFAFUAZwBBAEEAQQBQAGcAQQBBAEEAQwBnAEMAQQBZAEEAQQBBAEEAaABEAEsARwBSAEEAQQBBAEEAQgBHAGQAQgBUAFUARQBBAEEATABHAFAAQwAvAHgAaABCAFEAQQBBAEEAQwBCAGoAUwBGAEoATgBBAEEAQgA2AEoAZwBBAEEAZwBJAFEAQQBBAFAAbwBBAEEAQQBDAEEANgBBAEEAQQBkAFQAQQBBAEEATwBwAGcAQQBBAEEANgBtAEEAQQBBAEYAMwBDAGMAdQBsAEUAOABBAEEAQQBBAEMAWABCAEkAVwBYAE0AQQBBAEEANwBEAEEAQQBBAE8AdwB3AEgASABiADYAaABrAEEAQQBBAHQAWABrAGwARQBRAFYAUgA0AFgAdQAyAGQAZABYAGQAVQAyAGIAcQB2ACsAMQB2AGMALwA2ADYATgBjAC8AYwA1AFcAMwB2AHYANwB0ADAATgBqAFQAZgBlAHUARgB2AGoATABzAEUAOQBCAE4AZgBHADMAZAAwAHQARQBEAFEAaABFAEIASwBTAFEAQwBCAEMAMwBKAE8ASwBsAGIAdAA3ADEAWABOAFgAZwBIAE8AQQAwADAAMQB2AEkARgBVAGgAZwBmAG0ATQBVAFMATgBoAEoAYQBtADEAVwBMAFYAKwA4ADUAWAA1AHoAbgBkACsASgBSAEEASQBCAEEASwBCAFEAQwBBAFEAQwBBAFEAQwBnAFUAQQBnAEUAQQBnAEUAQQBvAEYAQQA4AEcAVgBoAGMAZwBZAHgAdQAwAEYAbgA5AGEAQwB6AHUAZABGAGEAcABaAGYARgBqAGMAbABxADUAOQBXAHYAQwBBAFMAQwBwAG8AegBWAEgAVQBSAG4AOABhAEUAeQBlAEYARABvAGYAQwBqADAASABnAHgAMgA2AFoAZwB0AEkASQBuAFoASgB3AGsAOABpAE4ASABwAHgAKwBvAEoAQwBGAEUATABCAEUAMABGAHkAZQBCAGkAawBFAFMAcQBOAEgAbQBvAHEAWAA5AFoAZgBaAFMAYgBBAGgAVABwAGcAcABSAEwAUQBwAGIAcgB2AFMAOQBFAGIASABJAEcAcwBMAGkARQBlAEEAVwBDAEoAbwBkAEwAcwByAFIAbQBzAHgAKwBOAFAAawBCAHgAdABZAGwAeQBqAFkAOQA4AFIAWQBBAE0AbQBaAHUAYwBhAGkAKwBWAE8AagA5AGEASgAyACsASgAxACsAbAAyAEMAegBFAEwAQgBFADAAWgByAGMAcgBPADQAMABJADMAcwBkAGwATwBrAGcAcgB0ADUATgBaADYAcQBkAEkASABNAFUAbABXADIAKwBvAEMAaQArAFIAUwB2AC8AcABWAGcAVQBEAFEAMQBGAEYAYgBQAEIAUQBvAFAASwBTAFYAZQA3AGkAWAA1AFMAQwA1AE0ASQBCAE0ANgAwAE4AcgBFADAASQBXAEMASgBvAEYALwBvAEQAbAB2ADgAUwBxADAAMABKAGgAZQBaAEQAYgBxAFIAWgBpAEgAOQB0AEoAeQB2AFMAUgBWAFIAeQBrAFEAaABIAEUANgBnAGsASwBVAFEAcwBFAHoAUQBHAEMATAAwAFYAdABrAGQAegBxAFUAaQBVAGsANQBuAHUANQBuAG0ASABqAGYAcABtAFQAQQBtAE8AQQBuAE4AbwBnAHQAVgBZAHcAKwA0AFcAbABGAGcAaQBhAEYAUQA2AEgAZwA0AHcAQwBpAEgAdgBzAEoAQwA3AGQAUgBXAEsAQgBsADIAeQA1AG4AdwBxAHQAUwA0AGgAWgBJAEcAaQBPADYASwB5AFMAaQBDAHYAZABYAEkAaABYAGsAVgBEAGcASgA3AFAASwBRAHEAMwBaAEoAdwBRAHQARQBEAFIAbgBzAGkAcwBkAFgATAB4AHYANQBVAFMATQBsAHMAdwB5AEgAMQByAEoANwBYADcAMQBJADQARgBBADAAQgB5AFIANgA5AHkAawA1ADUAbAA1AG0ARwBiAG4AVQBhADYATgBQAEYAVQBBAHQAVgA4AEkAVwB5AEIAbwB0AGwAZwBzAGIAcwBxAHEAbgBTAFIAbQBtADMAbABjADQAYQBiAE8ANABzAGYAdQA4AFEAcABSAEMAdwBUAE4ARgBhAHMAcgBnAE0AcgBpAHAAVQBMAHYAbwA4AHIAawBSAGUAYwBTADAAMQBnAEMAUQBiAFAARwA1AHYASgBUAFoANQBJAEUAcgBYAFYAagBGAGwAVgBqAEEAcwBIAG4AZwBXAFMAZwBLAFYAYwA2AEsASgBRAFoAcwBEAGgARgA5AGwAcwBnAGEAUABiAFkAZwBoADcAVQA5AGcAQQB5AGsANQBOAFMAbgBRAGUARgBWAGIAagBnAEEAcwBGAG4AZwBkAEgAbQBKAFYAZABtAEoAYQAvAGUAWQB2AHUARQBzAEEAVwBDAHoAdwBLAHoAdwAwAGUAZAB4AHYAbQBpADQAYwBHAHIAUQB3AEsAQgA0AEgATgBBAGIALwBPAGcATgBZAHQAeQBVAFkASABnAHMAOABQAG0ARgBuAFAAVwBBAG8ARgBBAEkAQgBBAEkAQgBBAEsAQgBRAEMAQQBRAE4AQgBaAG0AdQAwAGYARQA0AFEASgBCAGMANgBPACsAYQA4AHEARgBhADkAbgBVAHQAeABOACsAZABlAGgAWABwAEQAdwBQAE0ARwArAEQAagBLAGMAeQBDADgANgBnAGEATwA0AHYARQBEAFEAYgB6AEUANQBZAHUATwB3AFUAVwB1AE8ANwBDADEAWQBXAHIAYQAvAGsANgA2ADYAcAByAEQAbABZADEAVwBqAGkATABpADEAMwBzAHYAZABrAEsAZgBrADEAZQBqAEcAZwBDAEEAUQBOAHcAZQBoADAALwBrAHAARQBRAFYANAAzAE8AeAB3ADcASgBaADQATwBBADIANwBRAHUAdAB1AE4AUgBoAEcAYgBCAHoATgB6AGwANQBmAHcAUAAvADYAYwB4AEoAdwBOAGgAVQBMAGcAQQBrAEUANAArAGEANwBsAFcAbgBvAE4AUAA4AC8AZgB2AGoAMgBOAHoAdgA1AGEAKwBPAEgAaQBYAGsAWQBGADMANwBkAEwAcAAwAFcAdgBTADMAVABvAG0AWQBMAEIASwA4AEkAQwBnAFMAQgBzAC8AUABXADcAMgBRAHkAZABGAHMAMwBYAEwAYQA1AHgAUAB5AFUAOQA3AEcASQBiAE8AZgBNAHEATABUAHYAbAA4AFcAMwBQAEcALwB6AFEATgBZAFUAbgBCAFQASQBoAGMASQBFAGcAWABLAHoAYgBtAFUATAB2AEMAZABGADgAMAB6AGEAVgBuAEQASgA1ADIATQBYADIAcAA3AGIASAArAFUAZQBYAHAANwBRAGQAOABVAGcASwBEAFQASwBKAHYAbABjAGkAQgBDADQAUQBoAEkAcwBEAFoAMABwAHAAMABmAGMASwBQADMAUQBwAHAAVQB4AGwARABLAHYAWQA2AHQAcwBtAC8ANgA5AC8AbgBxAGIAZABjAE0AbABGAEgAeAA1AEgAaAA2AEgAUAAyAEgARwBvAFEAQQBoAGMASQBBAGcAWAAyAHcANQBsADgAOAA5AHUATgAvAG0AKwA4AHkAUABrAHAAdgBEAE8AaAA5AHYAdABkAHYANwBjAE0AWQBhAE8AbwAwAHIAbwBNACsAZwB4ADMAdwA3AE4AWgBmAEUAdQBrAFcAZwBUAEMATQBMAEcAaQBTAHMAVgB0AE8AcAB6AG0AegArADIAaQBLAEYASwBhAHcAMgA3ADIATAA3AHAAZgBZADkAZQAwACsAVwBNAG4AbABKAE0ANgAzAEYAbAB6AE4AeQBZAEwAUQBRAHUARQBJAFMATAB4AEcAZABPAHUAbwAxAEkANABrADgAdABiADEARgBVAG8AdwAyADcAMgBBAFkAdgByAEsATAB2AFAAQwAyAEQAeAArAGYAUQBZAFYAbwB0AGsAZgB0AEwAaABjAEEARgBnAHYAOQBFAHIAVABLAEYAVgBCAEEAcABtAFMANQArADYASABXAGIAcgA5AHYAZABKACsAVgA1ACsASQB0AGQAZgBvADYAcwBGADcAaQBHAGMAVQB0AHEAKwBXAFoAbwBEAHAATwBXAFoAdwBxAEIAQwB3AFEAVgBNAGoAbgBWAE4AYQBxAFEAaQA2AEcANABBAGkAawBHAHYAOABqAC8AYgBYAG0AZABpADcAZQB6AHcAaQA2ADIAQwBVAHUAcQBhAFQAYwA4AGwAMwA0AEwAUwB1AGsAOABxAHAAVABGADYANAB1AEUAdwBBAFcAQwBjAEcARwB3ACsAVwBqAGIALwB4AHIALwAxAGoASwBXAGsAMQBlAGYAaABsADEAcwBzADkAZgBKAGEAVABzAHMAaAA5AEYAcgBWAFgAUQBZAFUAYwBTAEMATgBhAEgASgBvAGwAdQBEAG8AcABXAHoAUQBQAEEAcgBqAEUANAA3ADMAVQBmAGUANQBkAHUAdQBXAFIAdwA0AG4AUgBaADIAawBVAHkASgBVAHQASgA3AFcAagBVAEwARAAxAGwAbwBOADYAeQBBAGkATQBpAEcASgA5AGwAeQBhADEAeQBzAFAAYQBuAEcAWgBMAFEASgBrAFEAdQBhAEQANQBWAHkAZAA5AGcAZgBXAEoAUABMAFMAKwA5AHgARAAvAG0AbQBXAHgATABMADEAegAwAE8AKwAvAGsAbQBiADcATABTAGIAMQBZAEYAawB6AFoAbwA2AEQAVgBOAHgAWQBxAGQAdQBRADAAKwA1ADcAegAxAFoAYgBRAGEAVwBZAEMAOABUAHQATgBvAEEAdABmAFoAaABjAGMAZwBhAEEAQgBhAGEANQBBAHQAZQA2AE4AUgA2AFgANgA5AFcAQwBTAFUAMQBPAGcARAA5AEoANgBRAHoARgArADcAWAAyAGQAQgBaAEgAaABqADgARABxAFYAbABSAEcAUwB3AEkAYwB0AHEAbQBUAE8ATgBnAHUAOQBaAHgAbgBZAGQATwBKADUAZwA4ADgANQBLAHEASwBXAEgAOABlAFgAVQBGADkASQA4ACsAcABRAFcATQBrAHIAZABUAEYANAAzAEEATQBXAHIAcgAwAHQAUgBDADcANABjAE8AcgBYAGIANgB1AE4ARABtAHkAZQBRAE4AZwBmAG8AQgBxADkAagB5AEUAegBVAHYAaABmAHIAVQA4AHcAWgAwAG4ARAB4AGYAWgA3AFYATgBVAFoARwBSAGkAbABZAGQAeQB5AE8AaQBhAHYAcQBxAFAAdAB5AEMASwBPADMAQwB4AHUAOABEAG4ANwBqAHkAMQBtADMARgBwAGQAbwA0AG4AdABiAHEASwBEAGYAMwBaAE0ANQBZACsAdABUAGwATwBwAEUAVwAyAG0ALwB6AHQARwBaADUAQgBqAGwAeQBzAHAAawBZAFcALwByAHEASgBaAG8AdABEAFkAMABSAG8AYQB4AHgAcgBWADAAMgBmAFUAWgBmADYAdAAxAFEASAA2AEQAWQA0AE4ANgB6AG4AbABLAGcAdQBEAGwAMgBxAFkAcwA5ADcASQB6AC8AUAB5AGEAVABNADgAaAA1AE4AMwBHAHkAWgB3AG4AYwB2AE8AbQBOAG0AMQBUAFAANABsAHYARwBXADIATwBsAGMAQQB1AGUATABsAGcATAB2AC8AZgBCAFgALwAwAGUAWQBDAGYAMgBsADEAbgBxAGYAWgBJAHUANQAvAEUAegBjADIASABxAFQAWgArAFAAcgBIAHEAKwB3ADcAbQBTAC8AdQB6AFcAOQBoAHMAVABWAHUAZgBOAGUAeAB6AHoARQBwAEIAagA5AFAANgAvAFoAWAB3ADMAcgBlAFMAcgBtAFoAWABoAEcAVgByAE4AbABqAFkAZgBLAGEAVwBsAG8AUAB6AGUAYgB1AG8ANABZAHYATgBsAG0AMAB1AFkAcgB4AEcAegA1ADgAcQBXAHUARgA5AHYAMgB0ADcANgBIAHIANQBYAFEAZgA4AEoAagA3AGEAVgBhAHUAeABKAG4ANAA0AHcALwBSAC8ATABYAE4AWgBhAEwAdgBoAHIAOAA0AEsATAAvAFkAVABYAEoARwBBAEkAdQA3ADYAYgBmAFcAYwB1AEwAZwA1AEwAVQA2AC8AdABnAG0AaABpAFUAYgBFADUAcgA4ADkAVABZAGEAVABzAGUAbgA2ADAALwBlAHMAZgA4AEoAVwB2AGEASgA0AFUAOQAvAHUAUgBqAFcAYQB5AGkAcwBOAHYATABUADEAQQBvAGkAbwBoAFQAMABuAFYAdgBJAGoANgBNAHEAZQBKAHAAZQAwAGUAQgB6ADcAcgBwAFEAUQBzADkAWgBEAGsAcQByADcAZgBqADUAMQAyADUAaABjAFQAbABNAFgALwBhAFUAbgB5AGIARwBzAGYATgAwAHoAWAB1AGQAUAAyAHAAWABFAGYALwBzAGwAcwBxAE8ARQB5AFgAYwBUAE4AVAB6AEgAeQAwAHYAOABOAGMATwA5ADEAaQB4AEwAYgB4AGgAVABUADAARAB4ADkAegBsADcAOQAwAFMATwBSAHUAbgBDAFAAdQA1AFEAcwBIAE8ARQB6AEwAKwAvAGYAdgBiAEwARgBuADMAbwBGAGwAYwA3ADIAZgBQADQATQBrAHgAZgBQAFAAVABSAFQAcAAxAFMAZwB6AHIAQgA1AEoAZABhAG0ARABJAFUAaABNAHoAVgArAG4AcABQAGEAKwBFAGwAawBOAEsASwBDAGgAcQBlAE8AYgA3AGIAcgBxAGUAOQBtAE8AcgBTAGMANQA2AHYAegBnADgAYwBsADgATgAzAC8AUwAvAHgAMAA5AGoAUwAyAGoAVgBPAHcAMgA1AEYAQgBLADkAKwB0AEUANwBPAFgAaQAxAG4ARAArADEAdQBzAGUATwBZAHoASQBlAHAAbgB2ADQAYwA5AHMAcgB0AE8AbQBYAHkAZABRAGwAVAA4AEoANgB6ACsAcgBwAFAAZgBvAFIAZgArAHkAYQB4AG8ALwBEAEwAbQBDADEATgAvADMAOQA0AGsAYgBQAFMATwBCAHYAYgBSAE0ANABHAFoAMwBSADUASwArADEAVQBYAEIAOABvAHEANgBtAEQAcQBlAFgAagBBAEkAWABIAFkAYwBuADgASgBmAHUAZAAyAGoAZgArAFQANAB1AFgALwBoAGkAMgBRAGUAcABjAGcAWgBHADYAUgBpADkAdQBKAEoAKwBrAFcAWAAwAGoARgBCAFMATABXADkANAByAHUARgBwAHEAWQAyAGgAQwB6AFYAcwBQAC8AcQB2AEIAdwB1ADUAeABrAGUAbgA4AFkAOQBaAGYAVgBoAEcAYwBxAGEAUAByADcAdgBlADUAMQA3AEcAdgA0ADYAagBIACsAUQBvACsASwA1AEwAQQBxAGUAdQBHAFUAbgBNAGQATgBHAHkAZAB3AHkAdABCAHoAegBqADUANABoAEgAWQBmAC8AcwB6AHQAKwB1ADQAKwA4ADkAYgAvAEwAdgBMAGMANABSAEUAOQAzADAAMQA4ADgAdgBXAHAAZgBQADEAKwAzAHYAYwAvADYAMgBXAEUAagAwAGwAYQBNAEoAeABGAFUALwA5AHIAMQBFADIANABIADMAbQBEAEkAcgBQAEMATwB1AHoALwBkAFMAUQBOAGMAZgBxAEcAZwAvAHUAbwB6AFIANgA5AFIAMABuAC8AbQBVAEEAZQBPAFYAbABLAHMALwBQAHQATgBLADgASABWAGQALwBzAEgAagBoAGIAUwBjADgAcAB6AE0AdwBwAGMARABsAEMATgBvAHgAUgBQADQAdABYAEMAegB5AC8AMQAwAG4AMQBqAEIANwBoAGcAegBGAGsAZQBRAFkAYQBPAHoATwBYAFMAdAArAHEAMwBmAEEAegAyAEIATgA5ADYANwBuAHAAaQA0AEgATABwAE8AcQBXAFgATQB1AG0AZgBzAHUAVwBoAGsAMABMAFEAYQAvAHQARQA3AGkAMQA0AFQARwBxAGUAWAAzAGQAegBJAHgALwB5AGYAMQB1AGMAWgBNAGkATwBkAG8ATgBmAHcANABwAHcAVwBLAFMAQgA1ADgAYwBNAG0AeAB0AEkAdABoAGYAegBIADkANwBkADQAVgBpAEsANgA5AFgAeABsAGQAdwBaAEkAVABBAHAALwBxADYAVABmAG8ALwBWAFAAcAArAGsAdwA1AEEASABEAHgAbwBTADMAMABPAFgAYwB6AFYAcAArAG0AaQA2AEoAWgBMADIAYQBYAGgARQBGAEwARgBoAHYAUQBtAGsATwB6AFEAQwBYAFgANgBhAG0AMwBUAFEAdABNADUAYgBWAFkAWABhACsAKwB6ADAAcgBGAFQAQgBvAFIAaQBYAHIAegBpAHEAeABCAEkATABNAFgARgBiAEYAbABpAE4AdgBDAC8AeQAzAFcASABXAGcAZwBLADQAVAA4AHgAZwB3AHEANQBnAEoAUwA1AHcATQBuAGEAUABnAHgANQBIAEoALwBOAEQAegBBAG0AcgBqAHUAOQB0AFMAaAA0AHIAQwBjAGkAZgAvAHIAOQBVAGUAZQBvADEAOQBGAHYAWgB6AE4AWgBRAFoAVQBlAG4AOAB1AFcAVQA4AGUAZABYAGgAVAAwAEEAMgBhAGEAeQBPAHAAagBHAEgAKwBrAFAAWABFADcAUQBaAEUARQBlAHYAZwBmAEYAaAB2AFoANgByADkAMQBTAE0AWABtADIAbgA5ADkAdwBTAGUAawB5AFUAcwBXAEYALwBhAE4AMwBOAGkAOABrAG0AZQBvAHoAUgAvAFcAWQBMADYARQBEAHcAWgBaAGEAOQB2AHMAWgBnAFcAbABRAE8AcwA3AGIASQAwAEEAVgBnAHoAawBZADUAaAB5AC8AOQAvAG8AUAA0AEwARgB2AEQARAB5AE4AeQBPAFIAKwBuAFkATwA4ADUASQA3ADAAbgBTAFEAUABWADUARQBMAHAAWABJADkAcAAwAFMAVQBhAGgAVAA3ADgAQQBxADkAbgAvAEoAeQA3AHQATwBxAFQAZwBNAFUAZQAvAHYAcQBJAGgAagBCADQAVQBwAHcAVQBnADgAYwBqAHQAMwAvAEIARwAxAHUANgBYAEUAMQBuAHUAOQA1ADYAQwA5ADUAKwA4AEgAMABHAEQARQA4AEsANgB6AFYAZABpADkAYwB3AFoASgBtAFcAbgByAE8ATAA2AEQAZgBaAHcAUABXAGsAMABLADgAawAyADMAQwArAGgARQA0AFQAbgBLAFEAKwBmADMAZABzAG4ALwBEAGMASwBsAG4AZwBVAHUANAA4AEMAOQBCADcAVwBoAHAAUABTADkALwA5AFcAZABSAHEAUABJAHcAYQAvAFUAUQBLAEwAYQByAFEANgBIAFMAWQBmAFcAYQBpAEQAdABmAFMANwB1AGMAVQBPAHYAZgBQADUAdABzAGYAcgAxAEQAVABDAEEATAAzAGUAYQAyAGMAdgBhAHIAaABqADYAMQB2ADgAeQBpAHQATAB1AHoAbgBhAHcAZwA5AGYANAA3AGgAdQB5ADUAeABtAEcAbgA2AEMAYwBHAHcAbwBUAEQAWgBNAFQAZQBSAHgAUgBIAGYAZABUADEATwArADQANgBIAGEAZAB2ADcAYgB0AGkAdQB4ADQASwBUAGcANQBmADAAOQBJACsAbwBvAGQAMwBRAFMAbgA0AGMASwBnAG0AcgBKAEwAUgB0AG0AZwBPACsAbAArACsAMwBhAGEAKwBDAHkAVgBFAHEAcwB1AFEATwB6AFAANQBmAEMAOQAzAGcARABqAEIAcQBjAFQARgBkAHAAeQBxAFkAdQBxAG8AWQBpAC8AVwBsAFIAWABRAEgAMwA5ADYASQBRAGEAUAAzAFMAQgBZACsAbQB4AFkAagBUAGMAVABGAHYAVQA3AGcAeABTAFMANAArAGEAWgBYAEYAaQAyADYAcAAvAEYAOQAxAHcAdABrAFYAegBYAE8AZwB4AHgAMwBYADgAdgBYAFAAOQB4AGwAMQA2AFUAQwA2AFcANAAyADMAUQBLAGIAMwBoAE8AdQAwAG0AVgBRAGEAcABPADkAdgByAEIAagBrAFIANAB3AHIAZQBRAHIAYQB0AFUATgBiADkANQBnAGMAegBRAHMAaABuADMAMgAzAE0AWABmAE8AbAA2AGsAbgBmAFMAZwAvAHIAbABUAE4ARQBaADMAKwBCAEkAMwBXAHcANgByADYAVABLAHUAbABLADUAagBxAHgAaQAzAHUASQBSAEsAWABYAGoATwBWAFcAMwAwAE0AMwArAGoAaQBvAGwATAByAE8AeQA1AFoATwBWAFIAcwBaAE0AUwBoAGYAdABGAG8AWQBqAEcANwBDAFUAbABUADgAZQBDAEwAZQBXADAANgBsAGYAQwB3AGwAOQBrAHEAQwAxAHYAWAA0AGMAUABMAFYAbQAxAEgAbQBZAHMAVgA5AE4AOQBRAEQAbwBKAHEAVwA4AG4AQQBtACsAbgB1AE8AZwAwADgAVABuAHQAaAB6ADIAagAvAGEAQwBuAG4ATABuAHoATQB1AGsAVgBiAGkAcABxAG8ARQBYAG4ATwBBAGIAUABEAEcAOABvADEAUgBBAE0AVQBnAGoAVQBjAGMAaABWAE8AdgBTAFQAUQBvAGsAdgAxAFkATAByAEwAQQBHAHEAMQBRADIAMwBYAGwAcQA5AGwAZQB5AGMAaABzAFcAeAB0AFYAcABvADIAZgBjAG0ANwBYAHQAYwA1AC8AdQArAGEAUgBUAFgAaABjADgAeQBiAEQAbABzAG8AYwBOAG8AeQBZAFUAZQBsAGMAKwB5AG4AVwBWAFkALwBlAEYAeABiAGQAMABvAEsAVgBWAFoAVwBMAFoARgB4ACsAagA1AGEAaQBhAHQATQBqAEUAcQBTAHIATABXAEcALwBTAE0AaQBkAFQAUgBmAGEAeQBhAEUAWQBzAE0AUgBKADEAVwAwAFcAVgBxAEIAaABGAGIAVABSAHkANgBHAHUAVABVAGQAUgBzAEgAegAyAGkAWQBzAHIAaQBTAGoAaQBQAEwARwBiAG0AMABoAHMAUgBjAEoAdwA2AGYAQQB5AFMASAA4ADkAWABiAGYAMwBYADcAawBZACsAQgBpAHkAcgBwAE0AagBhAFgAVABzAE8ATABHAEQAbwByAGwAVwBKADUAKwBPAE4AaQBxAHgAZgBhADkATAA1AEQAdQAwAEUAUABVAFQAWgB5AHQAZQBQADcAOAB1AGkAWgBrADcALwAvAGUASgBVAEIARQA3ADcAUQBUAGoAMABtAHEAdwBlAHoATQAwAGgAdQBxAFEAcQByAHAAVwBuAEUANABkADEARwBSADkATwAyADIAeABXACsANwBwAHoARgByAFQARAAxAEsAZABkADYAdgBFAFIAdABOAHYATABqAG0AQQBwADYAVABNAHIAbgB5AHEAUABRAFoAMQBoADkAdwBkAGUAVwAxAGkAdQA1ADYAOAA2AGcAagBTAGYARgBBAGYAYgBIAGEARABsADYAeAA4AEwAaAA2ADIAcQBPAFgAcABkAHoANAA2AEcAZQBNAHYAbgBMADQAcABiADAAUQBnAC8ATAB0AHQAYwB3AFkAbwBHAGMAUAB2AFAAawBEAEYANQBtAFoAcwBMAHkAVwBpADcAZgAxAEsAQgBVAHYAeABiADEAbQA1AHkANwBZAFcAUABRAFAAQwBNADkAeAAxAFgAUgBkADAASQB4AGcAKwBkAFcATQBYAHAAUgBIAHUAVwBxADgATQBmAGkAWQB4AGYAbQAwADMAWgBBAFAAcAB2ADMAaAAzAC8AdAAvAHMAZAB3ADYAcgB5AEMANwB6AG8ALwBZAFAAagAwAG4AQwBaADUAZgBXAEcAbgBYAEIARwBhAHUATABPAGcAeQBvAFQAYQBGAEoAbwBGAEsAVgAwAGwAcQAvAEMAMwBMAG8AZABvADMAegBlAGUANQBaAHQAcQB3AC8ATABCAGwATwBoAGMAagBGAGkAcwBwAHMAMwBvAEQAQwBiAE8AZABWAEIAZQBGADkANwBGAEkAUgArAEMAeABXAHkAbgBXAHUAVwBoAHMATgBLAEUAUwB2AEkAeABYAHgAMQArAEoAKwBkAGkAUABmAFMATgBrAFAATgBkAG4AMAB4AFcAYgBpADMAaABXAG8AcQBUAFUAVQB0AGsAegBGADkAWABSAEUANQBwAGUARwBkAEcAOQBwADYAbwA0AGoAdgBKAHUANQBpADkAcwBXAG0AMgB1AGoAcAAwAFUAUwBOADUAUAB4AG0AUwBoADkAYgAwAEMAMwBKAEMAagB0ADcAdQBRAFcANABNAHoAZgBwAHUAbQB6AHQAMABEADEATABYAHYAcgBGADgAMAArAHMAawBmAGMAWQAvAFoALwBMAEMAUwBvAHkAMgAwAEQAWgAyAHIAQwBlAG4AMQBpAEoAWgBPAGkAWABmADkATQA3AGcAbAA4AFAATgB1AHcARABpAFIAcgBLAFAATAB1AE0ASwArAEUATwA3AG0AMQB5ADUAOAA5AEoAcgBLAEoAZABpAC8ATwBtAHIARgBBAHkAWgByADIAWABkAFkAUQAyAHEATQBPAFUAWAB6AGwAeQBXADgAYwAyAGcAUABLAFoARwA1AGoAWABKAGUALwBqAHoAMQBCAFMAKwA3AC8AVwBNAEgAUwBmAEsAbQB2AFYAbgAvAEYARQBvAEoASABHAGIAdgBVADEAdgBEAHIATgByAC8AMwB2ADgAYwA4AEEARgBmAGgAeQBSAHgAdABnAEYATQBtADcAZABEAC8AMAAwAHoASwBPADgATwBqAHEAUABMAHUATgBQAHIAYgBPAEkAegAyADcAZQBtAHgAMQBjAHYAbQBlAGgAMQBjAEIASAAvAEsATgBMAEQAUABtAGwAcgA0AFYAcwA4AFgAcQA1AG0AbQBTAGoAMwA0AHgASwBLAGQANgB2AHAAYwBZAFEAKwBuAG4AZwAyAHcAKwByACsAUAA3AG4AQQByAHEAUABDAG4AKwBKADcASQBkAGkAcwBMAGwAbwAyACsATQAyAEwAZgB1AG0AYwBlAHgAOABMAGYAVwAxAEIAdwBSAC8ATwA4AHoANQBXAE8AcgByAEcASwB4AGUAOQA0AHYAWABpADMAOQA3AGYAVgBnADgAUABzAHcAdQBQAHkAYQBuAEgANgBQAGQALwB5AEsAUgBLAGwATQA3AHkAYQArAFcAUABFAFcAVgBuADUASQBhAEYAOAA4AEwAdwByADgAdAAxADEAZABWADcANABqAHAAUABqAFUAZAArADkANgBrADkAYgBEADcAZgBOAGYAdgBCAHIAMwBHAFoAagBGADAAeABtAE0AcQBRAHQAegBJADQATgBEAGwAVwBrAGEAdAAwAE4ASgAxAFkAQQBrAHEAVAAyAGoAWAB1AGwAKwA0AFUAcwBHAE8ANAArAFcAWQBiAEkAMQBUAFcASABFADEAMwBzAEcAZwBxAFQASQBwAHAATABtAEQAeQBmAEYAcgBTADMAMwBqAGkAWgBPAHAAbQA4AHkATQBYADEAeABOAHQAaQB5ADAAYgBiAGYAdQBKAE0AcgBvAE8AcgBXAEcAcgA3AHQARwBOADgAcgAvADkAVQBNAG8AcgBuAEwAegBUAGIAdQByAHQATwA2AGYAeAB0AFgAWQA5ACsAOABBAGIAUABFAEUAcQBkAFYARABaAHAARwBMAHAARwBkADIAQwBtAFcAUQBVAGUAQQBnADkAYgBtAEYAUgA1AGsAMgBiAGoANAAwAGMAZQBCAHMARABZAGMAdgA2AHQAbAAwAFEATQA3AG8AUgBSAFYATQBpAEsAcABsADEAZwBhAEQAOQBMADEATQBlAGwAVQB4AGUAWQBXAGEASQBiAE4ASwBHAEQAQwB0AGcASwBHAFIAYwBrAFkAdABOAEQASgA2AGkAWQBKAHAAbQB3ADMAUwAvAGMAcgBqAGIAOQAzAFAAYwBTAFAANQA1AFcASQBrAGkAegBzAE0AegAwAG0AZAB6AG8AbgBLADEASABTAEsAVwA5ADYAawB5ADgARABiAEwANgB6ADMAbgBDADMAWgB6AEYAeABlAFIATQBjAEoAZABhAHcANQBHAEwAcABsAGsATABWAEsARAAxADAASABwADAAdgB2AFcAOABtADAAQgBRADEAMwAzAGQANQBjAEUAaQByAFgAMgB1AGcAMQA5AEEAbgAvAGsATQBLAE0AVwBhAHQASwB1AFoASgBnAG8AdABvAFkAMgBnAEcAawBIAHIAOQBrAGkAYgB3ACsARwAwAFcAMQBQAGkAYQB0AFMAcQBYAHQAcwBEAFIARwB6AFgAcAAzADIAZQBpAE4AQgB3ADUANgBUAHkAcABrADUARQBvADUARwBTAFcAaAA2AHoAYQBUAGwAbABYAE4AOQB3AE8AZQBNADMAQgBhADAALwBPAEMAWgBFAHAAbwAwAFQARwBHAEYAcgAyAGUAOABPAFQANQA2AHgAeQBMADIAZQBIAEcASQBGAG4AWABrAGoAbwAzAHQAeABLAE4AbgBMAHYAdQBaAHMATgBlAGgALwBTAHMAMQBUAEYAMwBnADQANQB4AGsAZABXAE0AVwBGAGoAQgA0AE4AbgBGAHQAQgAyAFMAUwBKADkAcABNAG4AcABNAFUAOQBOAGoAcQBwAEsATwBZADgAcwBaAHQAcwBqAEkAdwBEAGwASwBoAHMANQBYADAAVAArAGkAaQBwAEcAegB5AHgAawA1AHAANQB5AFoAcQA3AFMATQBtAGwAdgBLAGoASgBVAEsANQBtAC8AVQBNAFMAVgBLAHgAdgB4AE4ARwBoAGIAdQBMAFcARABQAGMAVAB2AEgATABsAHUASQAzAEYAZgBKADYATwBVAEsAdQBvAHoASQA1AE0AaABaADkAWQB0AHIAbQByAGMAOABsAFgATwB4AGIANABlAGgAOQBmAHYAVwB2AC8AcgAyADQAOABnAHQAYgBaAHAAMQB1AFcAWgBYAGcATQA3ADkANABtAGoAUgBNADUAYgBkAEYAMQBLADUAOQBiAEMAQwBkAGkAUABNAHQAQgBwADAAaQA5AHkANgBqADEAOABJAFUAawAvADkAbwBvADMANgByADQAYwBrAGQAKwAzAGIAYgBzAGwAOAAzADcAKwBZADMAVQBlAEwAYwBkAEMAdwBQAE0AUwBiAFUAMQBiAEgAcgArAFQAeQA3AC8AKwA0AFQAZgBlAHgAZAArAGsAMABPAFUAMQA2AFMAQwBxAFoAdgBxAFMAVwBqAEwAeQBYADkAUQBIACsAUQBHAGkAUwBlAFQAbgBWAGYAawA1AEgAbQB4AGcAMQBXADgAYgAzAHcAMQBKAHAATgBUAEsAYgB5AEcAMgAvAHYAMQBGAEUAYgBLAGIAMQB4AFQAUgBkAC8AKwBsAFYANwBEAGkAbgBSAHUAMQBvAGUASABpAFcAawBhAHYAZwBIADcAMwBUAEcAVABpADkANgBTAFgAWgBkAE4ATAAvAHIAMQBYADMAcQAvAHkAaAB6AFYAMQBTAHMAbQAwAFUAVgBsAHEANQBIAG0AOQBsADAAVQBZADUAVQB5AFQAdgBiAGUAQwBjAE8AdABwAEkANABVAFcAWABTAFgAWAAwAGoAUwBpAGoAbQB6AFEAQQBEAHAAaABkAHgAOABqAEYAUwBzAFkAdQBLAFcAUABwAGoAbQByADIAWABOAEEAUQBuAGUAegBnAHkARQAwAGwANQArADcAcgB1AFoASwBvADQANQBGAGsAegBkAFAATAAzAGUAVABYACsAYwBpAHYAZABhAE0AMgBCAHQAQQBZAFgAMwBxAFkATgBvADgAZgBpADAAdAB5ADAAMQAwAGUAcgBKADUAZgBlADAAdABtAGoAeABPAGQATQAwAEMAZABMAG8AagBOACsAZABMAEEAcgB0AHkAagBZAGYAdgA1AHQALwBVAG8ALwBmAFgASAAzADgALwA2AHUASwBHAGcAbwB1AGwAawBqAGYAOAA3AFAAWQBjADgANQBwADgAZABiADMATAB4AHoAawB1AEwAVgBEACsATgAxAFcAMQBzAEUAVwBNAFcAUABrAGYANQBxAHMAcgByAFkAdwBoAEsAUQBxAHcAMABlAE8AZwAxAEwAcAA4AE8ASQB6AFAAcABPAEQASwBYAHEAMwBmAEwAYwBCAE8AYQBKAEYANgBOAFcAZgBJAE0AaAB0ADcAaQB6ADkAKwBsAGMAUAB1AFoAawBnAEsAMQBqAGUAMABuAHEAKwBrADcAVABrAGIAZgBLAFQATAAyAFIAbAB2AEkAawBBAFYAUQBtAGoAOQBzACsAcwByAGgAZwBEAHAAbABrAE4AUgBNAE0AKwBkAHUAYQAxAGwAMwBvAEkAegB1AHMANAByADQAYQBXAFEAeABxAC8AZgBxAGkARgBnAHIAcAAvAGYAWQBPAGcANQBlAC8ATgBlAGYAYQBVADYAKwBrADkAbQAvAE8ASgBnAHUAVwBaAHMARgBHADYAdQA1ADgAYwBqAFMAbwBOAEwAVwBUAEUAbgBnAGYAKwAvADEAbABIAEYATABtAGwANgBpADAAaABiAHcATQBHAEoAYQBLAG4AOQBvAEgAYwB1AE8AaQAyAFoANgBqAEkAdQBqAFYAZgAvAEgARABKAHQAagBrAGwANgBTAHQAZgA2AGwAbAByADIAWABOAGQAeAA0AGIASwBhAGcAMABrAGgAWgBuAFYATwB5ADYAaAA2AHEATgBGAEwAYwBiAEcAbQBjAG8AaABpAEwARgBLAHQASABiAEsANQBpAHgAYgBIAEsAMABKADEAUABaAC8AVgBTAHAAVwBxAFkATgBRAHcAbgBQAFkAYQBuADgARwAyAG4AQgBHAEsAZgB2AEgAVABMAGsALwBOADAAdABPACsAZgBTAGIAOQBwAFIAawA3AGQAMABlAEIAdgBnAEMARAAzAG4ATgBWAEoAYgBwAGEAQwBiAHQATQBxAEoATgBlAHIAZwBJAFIAbgA3ADkAZABCADUAYgBlAHcAKwBpAFIAWAB6AC8AcABhAEgAQQAvAHkAMQBIAFEAYQBFAHMAKwBmAHYAcgAzAFAAawB4AEwAbABmAHgAMwBQAHEAdgBZAHcAYwA2AE4AYQBpAHMASABjAEQASQBwAFEATQAzAEcAWgBqAEIAVwBTAGQAZABoADEAVABNAFgAbABXAEMALwBYAEgALwBnADQAZgA4AHYARQBsAFQAZwByAGwAKwA1AFkATwBIADUAWgB6AGIAeAAxADUAVQBSAHQAVgA3AEQAeABxAEoAVwBJAGQAWgBXAFMASgA1AEQATgBRAE0AbgA5AEcAegBCAFAAVABwACsANQBHAGkAWgB1AFUAUgBGADkAMwA0AG4ASgBIAGUAQgBrAHQASgBuADIAdgBYAE8ANABjAE8ALwA5AFAAbABPAGQATQAwAGoATQBZAHcAMABSAHEAeQB2AHAATwAwAGIATABoAEsAVgBHAHoAcQBaADgAMwBEADIAdABkADkASAAvADAAdQBNAHgAawA1AGMAMwB2AEYAbgBsAG0AOQBRAGIASQBaADAAawBNAHIATQBMAGoASQA3AFgAbwBhAFQAQgBVAFcAOABkAFgANAB2AFAANgB2AHoAOQArAEQAVgBpADQAVwBQAEoAVABiADkAUAAvADQAbQAxAFQARgB0AGUAdwBLAGsAYgBkAFoAUQBxAEEAcwBqADEAVABTAE8ANQBYAEcAMABNADAAbgA3AGsATQB3ADUARgB2AC8AMwAvAGUASgA5AE8AUQBPADkARQBJAGMAWABlAGgAawAvAFkAawB1AG4AMwBxAEUAOABTAGQAUgB3AGMAUgA4AHYAZQB6ADAAbQB2AGUARAAyAHEASABiADEAYQBSAGQAcwBSAEMAdgByAFAAegBlAEwAaABzADQAKwBMAGEAZQBQAFQAVgBBAHkAYwBKAGMAVgBRAGEAMgBVAE0AVwA2ADYAbgA5AGMAQgB5AG4AcgB3AGgAYwBKAGYAYgBMAGwAbABLAEMAeQBsAFoAUgB1ADQAOAAwAFIATwBmAHIAaQBNAGwAMQAwAGgAeQBqAG8AMAA3AGoANAAyAGMAagBKAEYAegA4AEkASgBLAGkAdABjAHEATwBYAFQAZQBMAE0AVgBaAEMAbQBZAHMATQA3AE4AaQBtADQANwBWAHUANAAwAE0AagBuAGoASwA5ADEAMQBUACsAZgByAGIAWgBKAEsAeQB5AHQAKwA2AHgAbABxAEQAVgA3AEsAVwBEAGoAWQBlAFYAcgBKADQAcQA1AEoAUgBrAFQASwBtAGIAbgBFAHgAYQBIAEUAdAAzAGEAYwBYAFMAOABLAHQAcABhAGMAVQA2AHcAMgBkAGIAMgBUAEUAQQBpAHQAagBOADYAdgBvAE0AYQArAFkASABqAE0AcgA2AFQAKwByAGwAZwBtAFIAQwByAFkAZQBOAFgASAA1AGoAbwAzAHMAWQBsAEQAYQBYAGcAOABzAGEALwBkAFUAMABHAGwANABIAHYARgBaAEgANQBhAEkAVgBOAHUAQwBYAEwAcABtAFkAdgB5AEMATwBuADYAYQBrADgAKwB0AHoAQQA4AFgAZQBVAEoAcQBHAGYAKwB6AFEAegB6AGoAbABuADUAWQBQADMAbQByAE8AeQBoAFoAVABBAC8AbAA4AGkARABaAEoAVgA0AHkASgBNAC8AaQBkAEkAeQBlAFYAWABzAE4AVABGAHMAcAB4AGIAWAB6AEsANgBSAFgATgBSAE8AVwB5AEIAbQAvAHMASQByADUANgB3ADMATQBXAEsAdQBSAHoAbABQAEQANgBJAFUAeQA1AG0ANgAwAHMASABTADcAZwAzAGsAYgBOAFMAegBhAG8AbQBIAFYAYgBoAGsAWAA3AGgAaAA1AG0ATwBIAG0ANwBFADAARgA1ACsANwBVAEUAUwAzAEYAMQA4AE0AagBFAHYAbABiAHgAMgBzAE0AbgAxAEYAQwBaAGwAbAA0AFcAMwA1AC8ARABCAFcAUwBOADkAZAB5AHcAQQBQAHUASgBJAFcAdwBLAEsAbABBADEAbgBUAFgAeABkAGEAdgBaAGUANAA4ADUAQQBGAC8AYQBIAFcAZgBMAE4AbAByAGcAUgB1AGsAawBYAHoAdQB4AGkAegA2AFQAbABNAHcAZQBGAFkAbABXAFYAVQBmAEoAdgBKAGMAdQBaAE0AQgAwADUAVQBNAG0AcQAzAGoAYQBvADYAWgBpAEsAMAAxADkASgBsAHUAbwBkAGIAbQBKAEUARgA2AHMATABjAGUAVgBUAEoAegB1AFkANwB1AEkAMgBWADAAbgBWAEIARABiADAAbAB3AEgAYwBZAFgAMABuAEYATQBxAFIAUwByADYAUgBnAFQASgBmADMAOQBiAEMAMQA5AFoAaQBqAHAATwBWAFUAUwB4AEcAVABwAGQANgBUAEIAWQBzAGgAYwBPAFoATgBXAGwARABKADUAUgBUAFYAdABoAHkAWABSAHMAawBjAHUATABkAHMALwBsAHUASwB6AGQAeABmAG8AVwBPADEAUQBXAGgAZgBnAGMAWQBtAFAAKwAxAGwAVwA0AGoATQBzAEwAMQB6AGwAQwA3AEYANgA3AGoAMwB6AGMAegBuAGUAeAByAG0ANwBIAGgANQBtAEIAMABrAHIAawBtAEkAOQBtAFUAbQBLADgAMwA2ADcAWgBMAGQAQwBDAFcAUABuAGwAOQBQADUANQAzAFIAcABRAFAAcQB3AGQAUQBBACsATgBCAEIAVQBrAFYANQBrAG8AZAA5AE0ATgBTAFAAbQBGADAAdgBuACsAYgBEAEUANgArADIARQBTAGwAcQBQAEsAbQBmAE0AbwBuAGYAMwBzAEQAZABZAGcAeQAvAGMAMwByAGgARQBOAFEAawBwAFAAdABiAHMAcgBtAEwARwBoAGgAcQBHAFIAZABiAFEAVQA3AHEASAB2AGEAYQBYAFMAaQBIAFkAYwA3AHEATwBLADYAYgBiADUARgBvAEcATAAxAEEAdwBZAGsAawA1AG8ANQBZAFUATQBYAFoAcABDAFoATwBpAHEAcABpADIAUQBzAGsAUQBTAGYAUwBUADEAeAByADQAZQBiAEcAYwBVAFUAdABWAFQARgBvAHQAQwBYAGkAUgBUAEQAcABlAHcAdgBEAEYATgBkAEwAbgBJADIAZgBZAFEAcgBQADAATQB3AGUAOQBaADkAUgBLAE0AWABVAEoASABjAGIAawA4ADQAZABPAEQAMQBuADYAeQAwAHQAdgAwAFAAZQBxAE8AVQBWAFQANABZAGsAMABXAEgALwBkAFAAWgBhADAALwBCAEIANgBGAE0AVgBTADAAUABYAHEAMgB5AFoASABiAG0AbQBBADcANwB2AEYAMABLAFoAUABEAGcAYgBmADIAdwArAHMAMwBtAEoAbgA0AHkANABkAHcAeQBOAHIARwBiADkAQgBUAG8AWAAyAC8AWQBvADMAYQBuAFYAQgBSAGsAVgBsADAAMwBPAGkAbQBhAE0AWABOAFYATABNADYAVwBEAE4AWABnADAAZABwADEAWQB6AGQANgBlAFIATQBhAHQAMAA5AEoAMgBuAG8ATgBlAGMASwBqAHAAUAB6AG0ARABhAEcAagBtAHIAZABqAG0ASgAzAEcAUgBtAGkAZQBSAGEAcgA5AGkAbQBZAHMAcwBSAEgAVAB0AFAASwBqAGgAOABSAFMARgBaAGQAegBzADMAVQA0ADMAVQBiADEARwBrAHMAawBnAHUAcABOAGQAQgByAFQAMwBJAGwAcgBNAFYAdABPAG0AZgB4AHQALwBiAFAAQwBJACsATAAvAHgAWgBaAGEAcwBQAGoAbAAyAHoAMABHAGIAQQBMAGEASQBPAGwANQBNAHUAOQAxAE8AcwBDAGwAQgBRADYAeQBPADcAMABzACsAVABBAGgAZQAzAGsAdwAwAHYAUwBtAEYAdgBQAE4AUgB4AE8AbAByAEoAaABaAHQAYQBMAHQANgB1ADUAbQBLAEMAZwBZAGMANQBIAHAANwBrAHUAZABsADIAVgBrAC8ATABzAFYAVwBNAFgAbAA1AEYAZQBmAFcASABXAGYARgBqAEYAOAByAG8ASABxAEYAagB4AGIANwBYAFMAVABiAHAAagB2AHgAWABHAEgAWAB6AHYAbwBxADUAawBrAFUAZQB0ADEAaABKAHIANABtADUAOQBKAG4AMABuAEoANABUAG4AagBKAG0AUwBTAEUATAB0ADkAVwB3ADcANABxAEoAdgBSAGYAawBwAE8AVAA3AHkAUwB6ADMAawAxAFgAcQBwAFUAUwA2AC8AbgBwAFgAMwBPAGIAeABZAEgASwA2AE0AYgBrADgANgBPAHcAdQB0AEIAWQB2AGUAcgBzAFAAcABkAEcAUAAwAGgAUwBnAFUAdQBVAG0AVAAyAGEAZwB6AHUAUwBUADMARwA2AC8AWgBMADMAdABSAE0AZABiAEoARwAvAEwAegBVAFgAcAA2AC8AVQBrAEoAOABlAHUARwBsAG0AMQBwAFkAUwBVAHoASwBhAFoAYwB6AHAAMwAyADAAMgBYAFUAWABrAFUAUwBQAEgALwBxADAATQBOAFEAeQAyADUAaQBxAEUAcQBLAFEAMABIAHgAZABVAEIALwB0AG4AOQBEAG4ALwByAG4ASQBUADYAagBmAG4AQgB3AEsAdQBsAGsAMABhAHoAagB5AFgAcgB0AGYAdwAwAG8AZAA0AEsASwBNAG0AcABmAHYAZQBOAGsAWgA0AEoAWQBxAFEAUABlAHQAegBpAE0AcwBtADEAcgArAEwAUQAxAFoAZgBUAEUAdgBWAE0AbQBGAGYAQQBmAHcAeQBTAEIAbwBwAGwAaABXAHkANwBxAEcAZgBMAGEAUgAzAFgARQBnAFAAawBWAEEAVwB3AFMANABJAE4AQgBCADMANAAvAFMANQA4AGcAUQBCAGUAbgB4ACsAdgAzAHkAYwBkAEMAKwBEAHoAZQAvAEEASABmAFgAaQBEADkAYwBjAEMASQBEADIARQArAEwAUgBTAFgATwBoAG0AeQBNAHgAYgB0AE8AeABYAFMASgBkAEIAMgBkAFMAKwAwAFIAbgBHAEwASABrAEoAcgA3ADcAOQBxAHYASgBGAHcAWQBPAEgAVQBoAFUAOABrADEAegBUAHgAdwBWAGUANwBqADQAeABjAHkALwBEAHcAKwA3AHoAcwBoAGYAMQA2AGEAZgB2AEcAYgBuADAAMABNADcAbABSAEMAdgAzAG4AdwBlADUAawBtAEMAVwBQAEkAeABTAGEAWgBCAFIAcwBuAHkAcgBpAGcAVgByADEAYwB4AGMAOQBaAHkAeABzADMATQBZAE4ATAA2AEMASABxAE8ATABKAFEAOQBEAEMAagBzAFcARgB6AEYANABqAHUAVABtAFMAegBIADYAdwBOAG0AUwBwAHoATgBYAFMAYgBjAEoASgBTAC8AMgBYAHUAcwB5AHIAcABMAGUAVQAvAFQAMABuADIANgBsAG4AKwBTAEIAZABKAHUAZwBrAHIAdwBaAEMAMABOAG4ASwBSAG0AKwBRAE0AYQBDAC8AUwBvAHUAZgAwAFEAOQAvAHYAYQBUAFIAZgB6ADEAcAAwAG8AdQAzAFAAMwB0AFcAdQArAEwATQBVAFgAYwBTAGoAVAB6AEkATgBmAEwAdABXAFEARgBxAGYAbABXADYAcQBTADQAcwA5ADUARgBmAC8AVQByAFgAegBRAHIAZABpAHYAbwBOAHkATwBmAEcAbQAyAEkAQgBKADYAUgBaADgAQgBvAGEANQByAHoAMwAvAFYAVQBxAHQAMABNAG4AbABIAEIAMQA5ADIAUwBLAEYAVAA4ADkAcQBoAHIAZABkAG0AbAAwAFYAcgBQAFYATQBtAFMAagA1ADYAdgBZAHUATQB4AHYAVwBTAFIATABKAEkAWQBIAEMAUQA4ADkAMwBBADAAVwBzADMAYQBBAHkAcQBtAHIAMQBZAHcAYQBFAG8ARgBvACsAWgBVAGMAegBwAE8AaAArADAATgBqADIARAByAFEAUgBrAGoASQBwAFYAVQBTADEAYgBZAEUAMwBoADcAegB0AEYAcwBkAFoASgBiAFkAQwBJAHQAVQAwADkAcwBnAHAAeQA0AGgAMgBxAGkAYgA4AG0ASgBpAFQATgBJAEYAbABBAFMAMgA2AEYAYQBmAGoAbQBrAFoATQAwACsARgBTAHUAawArAEgAZgBmAEoAUQAwAGIAOQAyAHQAcAAyACsAcwB1AGYAMgAxADMALwBrAFUATwBJAFcASwBsAG4ASgBGAEwAcQBwAG0ANgBSAHMAMgBVAEYAYgBYAE0AVwBDADMARgBrAGwASABTADkAVQBhAHAARwBDAEcARgBBAGcAUABuAEsAYQBWAEIAcQBvAHcAQgBFAFgASQBtAHIAbgBRAHkAYgBMADYAVwA4AFMAdABzAFQARgA3AGoAawBGAHgAUQBGAFcATwBqAGEAcABnAGcALwBkADIARQA1AFQAVwBNAGkANgB4AGcAMQB2AHAAYQBGAG0ALwBYAFMAdgBGAHAASgBRAHQAKwBVAGIASgB3AHUAMABXAHkAaABqAGwAMABIAHAAYgBIAHoALwBNAHEAVwBiAFQAVgB3AGYAbwBqAEYAcgBhAGUATgBYAEkAOAB4AHMAeQBsAFcATwBtAGEASAAyAGgASQB5AFgAVwAvAEcARQBpAHUAMwBKAE4AegBUAHYAbwAvADMARQBtADIARQA1ACsAcQBJAFMAbABkAFQAMAA2AFoAZwA3AEkAYQBCAHkAYgBiAHgAeABjAFIAegBkACsAYQBSADQAYwBSAE8AawBxAHIAWAB5AGMAVgBCAGUAKwBIADAAZQBGAG0ANAB2AEkAeQBKAHEAMABLAHoAWQA2ADIAWAAyAGsAYwBYAHAANABYAE4AcwAzAHEAdABmACsAawBQAHYASABTAG8AawBkADkARABIADYATABqAEsATABmAHoAMwBDAGIASgBRAHQALwBOAFUAbQBLAHAAegBlAGIARwBMADIAaQBUAG4ASwAxAGoAUQB5AGEAWgA1AEwAaQBkAEMAMwB6AE4AdgBuAFkAYwBzAHIATgAxAFEAYwA2AHkAVwBQADUAYgBWAGYAZQBFAHYAagB0AGgAVABiAHIAOQA4AGwAbwAwAFQAdQBSADcAeQBYAEIAdAB1AHAAeABpACsAKwA2ADMAcQBEAEYAVAAzAEcAMAA3AFoALwB5AFkAcgAxADEAaAAwAEgAcABkAFAAOAA1AGwAMwA2AFQAcQB4AG0AeQBzAFAANQBWAFEALwBjAHgASgBiAFQAdABHAGMAdgAzAG4AWABiAHgAOAA4AHcANwB6AEYAeABUAFMAZABRAHUAQgBmAHMAdgArAGQAaAA3AHoAcwBIAEIAQwB4AGIATwAzADMARgB6ADgAcgBxAEQAUwAzAEUAKwBTAFgAaABlAEsAZgBiADEAOABMAFQAQQBUAG4AcQBoAGwAZAB3AHkATwA2AFUAMQBiAGkAbwBWAEgAcQBxAGsAbAA4ADQARwAxAFcAbwBmAHUAagBlAHkAOQBHAC8AaQB3AE0ANgBtAGYAZQBYADAASABwAFoATQBWAHYARwBuAEcANwBBADcAagBVAHgAawB5AEsASQB2AHMATQA0ADcAQgBKAFQASQBnADMAUQBjAGsAYwBqAFoAMgBCAEEAbAB2AE8AdQBNAE4AbABUAEcAbAA4AEYAOABnADkATAB3AFkAUwBRAHUAUwBjAFYAMwAzAGUATAA0AG8AVwBjAFMAMQB2AGUAcwBrADEAZABKAEEAMQBkAE0AbwBwAEsAegBkADgAMQBjAGYAbQBEAG4AYwBiADQARAB0AGYASABqAGIAcABvADcAYQBPAFgAVQBOAFIAcwA5AEoAdQBUAFQAYgBzAGcARABTAGEAegA1ADkAQgBuAC8AbQBJAGwATABDADUAbQA5AHYAcABpAFYAdQAwAHUANQBmAE0ALwBLADMAVQBjAE8AMABnAHIAYwBWAE0AbgBkAEYASgBmAGEASgBmAEgAVwAwAFcATABnAFAAZgA1ADMAeQAxAGkATwBuAFcAbQBjAEwAWABJAFcAcgBxADEAaQAyAEsAegBuADYATQBMAFkARgBPAFAAMwBxAEoAWQBGAGEARABYAGcAQwBaAHUAdgBOAFgAeQB6AGkAQwArAFIANQA1AFgAUQBaAGUAUQBUADQAdABKAEMAbABHAEQATABxAHIARwBoAHMAWQBTADIARgBqAG4AVQA1AEoAWgA3ACsAYgBwAFAASABEADAASABOAFgAdwBiADMANABhAGcAMQB6AGkAcAByAE4AUgBUAFcAVwAxAEEAYQAvAGoAWABGAGoASQB4AFgAYwBiAFgANwBSAFAANABSADYAZQBIAEgATAB2AFUATwBHAHUAagArADgAeQBSAFEAbwBXAEQAbgA4ADUANgBiAGoAMQBSAFMAYgB2AGgAQgBTAGoAMQBIAHoAZQBIAC8AcQBYAHoASwBCADkAYQBEADAAcgBpAFcAcgBJAFAAVQB5AEEARQBPAFkAbAA0AEsAYQBiAFUAVwBqAC8ATgBhAFAAKwArAFAATQAzAHoAMABuADUAMABHAGwAMwA2AE4AcQA4AE8ASABEAGMAZgA1AHYARwAzAGQAdgBIADgAcABmADEAZABFAGoATABDAFgAOQBWAGwAOQAzAGcAWQB2AE4AZwBnAHUAZgBzAGYATgBqAFUAVwBLAGkAcQBVAFAAdAByADMAVABXAFgAUgA1AG4ATABjAHcAYQBZADEAOQBkAFIAYwBPAEIASgBqAG8AZgAzAHcASgBEAEkAbABUACsAagBWAG8AWQBiAHgATQBNAGMAawB1AGIAMABoAG4ARgBBAFAAQQA3AEgASgBKAG4ANABZAG4AawB5ADMALwBzADkAcABDAHAAcwB3AHYAQwAvAHgAagA4AHQAcAAwAGYAVQBKAHIAZgBzADgASQBVAGMAVwAyAHUAYQBOADcANgBMAFgATABCAFcAWAA0AHoANQBOAHcAZABLAE8AaQB5AGEAKwA3AHAAegBHAHYAUgBRAGIAMwBvAEEAUQArAE0AYwB3AGYAMQBzAFYAQQB5AE8AZQBZADMAUwBGAHkASwB2AE8AawBEAFgAZAA3AFAAbAAvAGsAcABqAHUANQBzAGUAeAB6AHgAZwA3ADcAZQBOAEwAUwBEADgARgBaADYAOQBsADgAVgAyAG4AZABMADcAcABuAEUAeABSAFgAZQBPAEUAUQBkADIAbgAxADcARAB2AFQATwBOAG4AcgA3AE4ATABYAFgAdwAzAC8AQgA1AGQASgB6ADkAQgA4AFcAcABIAFYAQgArAE4ATQA2AGgAOQBUAGcAeABiAGsARQAvAFUAUABxAHYAawBBAFkAVwBnADcANgBEAEQANwBVAGEAbABhADcAcgAxADUALwA5AEoAdwBuAE0AegBQADQANABwAG8AVgB1AGYAKwA4ADMAbQBnAFgARQBIAHoAVQBSAHUAZgBNAG8ALwBlADkAUQBMAFAAQgBHAGwAdQBYAEUARQB2AG0AeQBiAGoASQBtAHIAUwBqAEEARQBHADgAOAByAEsANQBHAGIARwBUAEEAcABrADgANQBEAEMAOQBoADEALwBuAFgAcgBaAGsASwAwAFkATwBkAEwASQBiAGMAdQBTAEoAdABSAE8AVgB5ADYASAA2AEsAYQBGAEoAUABUAGcAOQBiAFUAOQBHAHAAeAAvAHoAcwB5AGsANABlAHUARQA4AHYAbwBNACsAUgBlAHMAMwBwAGcAUgBrADYANwB5ADUAOAA2AHgATgBGADUAVwBIAGkAMwBXADMAcQBUAEEAMQBjADAALwBMAHkAbwBoAEsAcAAzAFQASwBXAEYAaQBzAEMAcgBPAG8ASAA2AGoAcgBjAEQASgB6ADIAbAA1AHkAUQBaAGkAegBkAFgAbwBQAHAAdgA3AFoAMABGADcAOAArAFYASgBDADkAZABKACsAWAB3AHIAQwBSAEUAQgBUADkARgB0AFQAWgBxAGwAVQAxAC8AbABJADIAWABYAFAAVAAyAG8AMwBOAFkAdABUAGwARQBrAC8AKwBOAHgATABDAEoAOQAyAGoAVgBQADUAWABGADIAMABPADQANwBPADkAZgBjAFAARwBCAGwAbwA0AGoATQAzAG4AdwBQAFAAeABWAFkAUQBXADEASABxAGEAdABLAHEAZgA3AHUARwBvAGkAMQBsAFkAMQBhAE4AbQB1ADQASwB1AHYAMQBoAC8AVABNAG0AcABKAFcAZQBoADIAbwBZAGwANwBvAGsASABaAEQARgB6ADAAbQA4AGwAMgBPAG8ANwBQADQAZABDADUANQB5ADkANgBhAEwAMAA2ADMATwBUAHAATgB5AEsAZQAxAGcAUABTAG0ATAA4ADUAdABNAHMAbQBmADQAKwBuADUAUQBIADYAVABaAGUAegAvADMASgA5AGwAVgA3ADQAdwBvAEsAOAB3AGkAQQBEAHgANgBmAFQAWgBuAFEAUgBrADEAWgBYAFUAVgBEAFYAZgBKAEsAZgBUAFEARQByAGIANwB2AGgAZQBnADkATQBYAFYAdgBHAGwASgBYAGwANgBFAE8AMQB2AC8AcgBkAHQASwBiAGIANABPAEYATgBjAGsAcQBoADgANgBEAEgAWABFAHAAcwBQAHQAVgBSAFIAcQArAGIARgBnAE4AVAArAGYAYwBPAGEAVQBRADMAOABoADcAVQBrAGQAdgBsAC8ARABRADEAbgA4AFMAOAAwAFAAYQBzAHEAMABkAHYAQwBSAEMAVABxAEcATAAyAE8AagBrAGoAWgBwAGQAegBLAEYAcQBKAHoAaQBuAGMAOABvAGEAUwBWAE8AUwBoADAANQBpADgARgB3AHUARgBYAGgAMQBxAE8ARgBjAFQAbQBrADgAUwA1AEUARwBhAEQAbgBVAFQAMgBlAG4AMABmAGEAagBSAFcAMgBrADkATwBKACsALwAvADUAUgBOAFMAbQBiAGoAVgBuAFcAVgBxADkAeQBNAG4ARgBIAE0AcgBCAFYARwBzAGsATABZAFUAUABGAHkAcgBKAFYAQgBFAFcAVwAwAEcAVgA3AEcAOQBEAFUAcQA3AHEAWABhADgASABtAGIANwB2ADUAagB6AFkAbQBMAEMAVwA2ADYAagA4ADgAbABxAHkASwBFAGcAKwBXAHQAMQBOAEEAMQAyAGgATwA4AFQAWABhAEoAZwBxACsANwA1AC8AQgB0AHIAegB4AHkAeQB4AHQALwAyAGkAbwArADIAYwBYAFkAeQBCAHEAbQBiAEYAUgBRAFkALwByADQAMgBGAGgAcABnAFQAeAA1AGcATwBVADcASwB1AGsAMAByAEkAcAB1AFkAOAByAFoASgA3AG4ALwA4AGwAZgBsAHoAWQBMAFEATQBHADkARABGAFUATQBsAGoAMABoAHUARABlAEcAMABkAFgAegBHAHkANgAxAHgAQgBLAEUAbgBxAGIANgB6AGEARAA4ADUAYgBZAGIAawBVAGEAVgBxAGYARQAvAEoANQB2AFcAdwArAHEAQwBTAFkAVQB2AE0AcgBEAGgAbQBKAC8ANgBaAEgAZgBOADcAWgBOAFoANQBOAFgAZQB0AHQAZgBvADQAYwBxAFcAVwB5AGMAdABsAEQASgBtAG4AWQBlAEEATQBHAGMAdAAyAEcAWQBsAEoAMABXAEQAMwBOAC8AMwBhAGkAZQBaAEUAcQBkADUATAByAHkAawA1ADcARABrAGIAWQBqADEAZQBmAHkAZwBzAGUATABpADQAOAA2AFMARQBiAC8AdQBxAFgAbQBTADAAWAB4ADEAcQBkAEIAVABXAEkATQBmAHUANgB2AGgANQBXAFMAVwBEADUAcQBoAFoAcwBNAG4ASQBwAFgAZwByAHUAUgBWADIAZABKAFoAZgBQADAAdwAxAFcAZwBmAEoAMgBXAFoATwBYAEgAYwB5AGEAWABFAGQAbwArAGYAcgBKAEoAZABjAEoAdgAxAHQATQBYAEYAcABCAGkAeQArADUAaABNAGkATgBTAGYATwBwAHIAagBvAE0AcgBXAFEAMQBNAHcAUQBlADAAVQAzAEgAcgAxAC8ANAAzAGYAQgBoADMARQA3AHQAWQBDADIAdwA5AFUATQBuAHYAMwBwAGUAbwBNAEgAZwBtAFoAYwBrAGsAVQB1AHIAdgBGAHcANwBvAEcATABDAGUAcwBNADkASgAxAHEAWgBmAEEAcwBLADEAUABYAGEAaABpADUAcwBJAEEAWgBxADUAUQBzADMAaQA1AG4ALwBuAG8ATgA0ADUAYgBVADAAVwBkAEcARABWADAAbQBLAFYANgAwAG8AWgBxACsAdQBvAHIAWQBOAEQAdAAxAEoAdABHAEkASQBWAHcAWQBiAFQAQgAzAFoAegBWAGoAVgAwAHYAdQB1AFQAYgBFAHQAUQB2ADMAMABoAFgAaQBnAHcAcwBUAGMAVQA4AEsAKwBIADUAQQBNAGIAKwBjAGEAWQBUAHQAYQBOADYAVABjAHEAVwBYADYAdwBrAHUAMQB1AHkAMQBzAG4AQwByAGwAeQBsAHIAegBZAHgAWQBVAGkARgBaADYARAB4AEcAegB0AFEAVABzAFYASgBOADUATQA1AFMAZABwADAAdgBJAGwAdgBtAHAATAA2AEgAKwBLAHMALwBGAFkAUwBKADMAUABJAGcAZwB4AGMAVQBzACsAWgAwAGkARABmAFUAMQBIAGsARAB4AEsAZQBIAGYAbgA4AHYAdwBVAHQAaQBVAGsAcgA0AFkAWgBDAGMAMAAzAGMAYQBiAHcANwA4AFEAOQBIAGIAWAB5ADUASwAwAGEAbABCAHAAZwB1AGkAdABRAHQAQgBOAHgAYgArAHcATQB1ADgAegBJADUATABGAHYAcABJAEkAVgBCAFcAZABZAGoAdgAvAGUAMABNAEsAMABuAFAAeABXAEsAQQBjAEwASABqAGMAagByAGYAOQBhADAAbQBQAGYAOQBsAEcARwBRAE4ATgBQADIAUwBZAEUASABqAFkAcgBaAEQAMwA3AG0ARgBEAEYAOQBTAEUAUABxAFcANQBXAHMATwBWADMAQQB4ADkAdgBYAEMAQQBFAEYAbwB1AFoAcABTAHkAdABBADUAKwBTAGcAMQBMACsAZQBoADcAWQBqADUAWQBzAEgAYgBWAEsAcgA5AC8ARABTAHAAaABBAE4AWAB3AHQARABSAGUATQBXAGgASwBpADcAZQBGADYAdAA5AHcAbwBWAEIAQwBvAEYASwAzADYAZwBwAGQAaQBLAG0ASgBBAFYAdgBjAHoAZgBkAFMAYwBlAFIAegB5AGkAdQBDAFUATgBKADgAZQBTADEAdQBkAHgASwBGAGYAWABEAEEAcwBHAG4AUQBHAHQAMQBNAFQANgBxAGgAagAzAGgAcwBOADcAMQBMAEQAMQBZAHcAOQBVAEgAdwBvAEkATABCAEoAKwBDADYAUABSAHEAZgBwADYAagBvAGoAcABjAEsALwBDADIAWABiAFUAVAAvAGIAQgBwAHQAMABzAFcAQwBEADUASAA5AEEANABQAEMAOAA1AFkAMgBMAEwALwA5AGEAWQBiAEkAVwBmAGgAYgBnAFYASABMAGoAZQBkAE8AVgBxAEIANABFAHMAaABNAGIATwBXAHoAZwB1ADgANQBKAGEARQBzAFoASgAwAFQARQBRAFcAeAAyACsASwBVAGwAVwBCAG8ARABIAFIAVwBaAHoATQBrAEMAegAzADEARQBWADEANgBKADEAdgA1ADgAQQBDAG8AVwB4AHgAdABYAHEAdgBnAHIAVgBIAGgAQQBVAFgAQwBCAHEAVABjADcARQBhAFIAaQB4ADEAdgA5AGcAMgA2AHQAVwBoADgASABEADAAcgBvAFYAMQBaADAAUQBNAEwAaABBADAARgBnADkATAB6AFkAeQBPAHIARwBSADYAbABBAHEATABKADgAeQB0AHIAWQAvAEUAYQA0AGcANgBJAFkAbwB2AEIASQBKAHcANABYAHkAagB1AE0AbgBzADkATABQADYAcgBKAFAAZQBFAFYAVQA4AHkAbQB5AEUAMgBhAHQATAA5ADQAeABNAC8AVQBWAFkAYwBJAEcAZwBNAFgAaQBZAFcAOABmAFEAbABUAFkAMgBuAEQASQBUAHAAQgBGAHkAWAAwAG4AWgBYAHMAYQB1ADEAbQBGAHoATgBrADYALwBiAG8ASABnAFMAOABRAFYATgBGAEsAagA4ADcAQgA2AHUANQBOAHgAVQBVAHAAeQBsAFkAMgAwAEoAcQBHAHcAegBzAGYAUQBKAGQAVwBvAHQAYwBLAEsAQwB3AFQAaABRAHUAZgB3AHMAUAAyAEMAbABhAG4ATABYAGQAeABQAGEAOABUAEYAWABVAHEAegBuADgARgBMAFoASgBSAFUAaQB6ADIAawBCAEkASgB3AFkASABNAEUAMgBIAC8ARwB4AG8AVAAxAFQAawA0AGsAaAByAEcAbwA1AFYAMgBNAFgARgBuAEwAeABYAGcAMwBPAHcANgBsAEMANQBFAEwAQgBDAEgARQA1AEgAVgB6AFAAdABiAE8ANABoADEAKwBqAHQANwA1AFIASQAxAFYANQBtAHkAcgBZAGQAZABsAFAAYQBsADUAWQBxADIAeQBRAEIAQgBLADEAbAArAHQAWgB2AEkASwBEADEAdQBPAGEAegBGADcAUAA5AEYASwB3AGcAUABSAGEAcQBLAE8AVgA3AEQAegBmAEEANwBWAFMAbABIAFYASgBoAEMARQBnAHUAZABGAE4AaQBhAHUATgBSAE8ANQB1AHgAeABWAHEASABZAHAAKwBSAGoAaQBuADYAbQBaAHUAdABwAEMAUwBxAGwAbwBnAHkAcwBRAGgAQQBKAEwASQBNAGoAKwA4AHgAcgBtAHIAMQBhAFIAVgAvAHUASgA2ADAAdwBxAEYAQwBaAGEAOQBhAC8AbAA4AGwATQBOAE0AUQArAGIAegA3AFoAQQBBAGsARgBUADUAZABaAFQATgA1AE0AMwBxAEUAbgBKAGIAQQBMAHQAMABHAHgAdQBIAHcATQBYAFcAZABsAHoAMgA4AG0AWgAyADIAOQBmAGsATgBqAGIAVwBTAEQANABNAEoANgBWAE8AWgBpADEAMwBzAGkAQwBnADAAMABvADMARgAxADgAdgBJADUANQBHADEAdwA4AHoAQgBKAGwAcQB3AEwAQgB4ADUASgBUADQAMgBmAHAAYgBnAE0ATABOAGwAdgBKAHEAbQB4AEMASQBlACsAegBFAGcAMAA5ADUAMQBoADUAVgB2AEoANgBuAGcANQAvADgAOQBoADEAVgBDAEIAbwBDAGoAdwB1AHMARABGAHQAYQB5ADEAagBWAHEAbQBKAGUAOQByAEUAZABuACsAeAAyADMAeAAwAFgANgA3AGcAMQBOADAAYQBJAFcAcQBCADQAQQBOADUAawBPAE4AaQA4AFgANABGAFMALwBZAGIAaQBjADkAdQBvAGwAcwA3AHIAVAB0AFcAeABkAHkAOQAxAGEAagBzAFkAdQA4AHAAZwBlAEIAOQBTAFMAdgAyADAASAAxACsAQQBUAE4AMwBtAEUAbAByAHEAdQBLAHUAYgArAGQAYgBYAHUAUgBpADgAQQBZAEQAdAB6AEkALwBRAFQAbQBkAFEATgBBAE0AZQBaAFEAbgB1AGUAWAByAHkAegBoADAAeQBVAGkAWgBvAGgAbgBzAEMASABNADYAMgBzAG0AZwBOAFcAVgBVADYAMABSAFYAbQAwAEQAdwBMAGkAcQBVAGQAcQBiAHYAVQBqAEIAMgB2AFoAcQBFAFQAQwArAFcAUQBEAFAAWgA3AHEAbABNAFkAVwBIAE0AeQBsAEkAZQBGADQAbgA5AHEAUQBTAEMAMwB5AEwAbQBpAFoATgBSAEsAeABTAHMAMwBLAE0AbgBxADgAagBmAHYASABUAGkAOQBSAHUANABrAFcASgBtAHcAMwBrAEgAWgBZADIAMQBaAGwAVQBnAGEAQQBZAEUAQQB5AHAAcQBEAFQAYQA2AFQAUwA1AGgANQBXAGsAUABOAFkAWgBtAHEAZwArAHoARAB5AEsAdgBxAEQAbAB3ADIAaQBvAEUATABoAEIASQBCAFAAdwA2AHkAcQBwAGQAegBOAG0AdAA1ACsAQQBkAEsAMABaADMAaQBQAGYAdwBEAGoAZABlAFgAbwBzADUAZwBKAEkAaQBLAGMAWgBZAHUAVgBWAE4AbABTAG0ASQBFAHcAdQArAGcARwBnAEkASQBmAGoAeQA4AEEAYwAxAFcASQBJAE8AWQBsAEwAdABqAEYAMQBpAFkAZgBzAFoASQAxAHIAcgBKADEAdwA0AEUAawByAHUAcABPAGoAWQB2AHQAKwBFAHoAQgBLAGcAcgBFAHAAcwBtAGkAZgA0AGMAZwBqAHcAYwBpAFoASgBwAGYASwB6ADYAcABTAEoAdgB0AE0ATAAyAEgAeABTAFQANQAzAHgATQB3AHAAYgBEAGYAWQBBAHgAeQA3ADcAMgBCADIAagBZAGUATABjAGEAOQBSAHAAbQBsAGwAQwBRAFMARAA0AFMARQB3AGUARgAzAGUAZgBHAHAAbQA5AFcAcwBhAEUAbABTADcATwAzAEYAZABqAGQASAAxAG0AcQB5ADIAZABqAGcAQwBwAFYAWABvAFcASABqAFYAdwBLAHMANQBFAFkAWgAyAFoAVwB2AG4ATABqAGUAdwBGAGcAcwArAFYATwBvADIAVABmAGUAZQBNAEwAMQBvAGIAagA5ADEAcQA1ADMAbgBGAFoANwA3AGcAcQByAFQAYwB3AEwAcQByAEoAbQBhAHYAMABiAEQAdgBhAEsAWQBRAHUATwBDAHoANQBVAG0AaABoAGIARwBiAFYAQQB4AGMAWQBXAFgAZgBGAFMATQBXADgAeABjAHkAawAzAFMAcgB4AE0AdQBTAHYAWABvAHUASgA1AGgAUQBXAHMASwA4AEcANABOAEEAMABNAGkAbwBiAFgANwBPAEoAWABnAFoATQBOADMAQQBvAG8AMQBXAEgAdQBjADUAcwBmAHUALwBvAEEAWQBvAGMAcABPAEgAeQAwAGsAbQBkAGwAegBTAFUASwBZAFYAOAArAE8AQwB6ADQATgBhAGcANQAvAEwAOABRAFoAbQByAFoAYwB4AFoANAB1AEcAMgBFAHcANwBlAHYATQBYAG0AbABDADIATwBKADMAYwB5AC8ASgB4AFAARgBhAEgAegBpAGsAUwBiAG8ATABtAGkAOAA0AFgASQBDADQAWAB4AGsAVABLAG0AYgB4AE8AVABsAHkAMgBDADEATgB6AG0AOQBzAE8AQgAxAGwAVgBYAHMANgBrAHUARABsADIAVABlAHgASQBLAG0AaAArAG0ARgB3AHUASABtAGIAYgBXAGIAbgBQAHoANABCAHAAQwB0AFkAYwAwAFYATQBnAEYAOABiAHEAdgA3AEQANQAzAEYAUgBaADQASABpAE0AbQBTAE0AWAB0AFYAaAA5AEQAbgBGAHoAQgBNADIAQwByAEgASgBZAGMAOAB4AE8AbgB6AGsANQBMAE4AcAB0ADQAdgBwAEQASAB3AGEAeABOAFAAbwAxAFAAbAA1ADMAZQBFAGsAbwBDAHYARABMAFoAUwBPADMAawBrAFUAOABMAG0AagBhADEASwByADgAYgBEAG8AbwBaADgAUQBzAEYAYQBNAFgAMQBSAEcAZAA2AGsARABuAEUAbwBuAGkAMwB5AFYAUABFAGUARAAwAEkAeABNAGIAagBpAGcANQBmADEAMgBCADEAUwAxAFcAbgB3AG0AYQBGAGsAcQByAG4AKwBQAFIAZQBvAFoAUAB6ADIAWABtAEcAaAAxAG4ANwBqAHUAbwBOAEEAbAAzAC8ATAAxADUAVwBtAEEAbAArAHEARwBUAHEASgAxADEAbgBMAGkAbABvADgANABvAHkAbABrAEYAbgB4ADYANQBEAFkANQBkAHMAeABDAHgAWABNACsAMAAxAGUAWABzAHUAVgBoAEgAcABmAFoAbABBAHMAMwB6AHgAcABvAEwAdwBYAHUAZwAwAEgAcQA1AG0ARwBCAGkALwBUAGsAbgBxAC8AZABWAGsANQBMAFYAQgBQAHAAQQBDADcANQBJAFQASwA0AGcAdAA3AE0AYwBqAEYAbABkAFEANgA4AFoAYQBqAFkAYwBNAEsATQB5AGYAaQBZAEwAUQB6ADQAbABwAFgAVgArADEAaAAyAHQAWQBPAHMARgBLAHoAcwB2ADIAVABsADAAWABvAGYAUgA0AHMATQBYAEYASwAyAGYAQgBPAEUAaABHAEQAVABoAGwANgB5AHgAMQBlAE8AbgBXAHMATwBMAEkAcABWAEYATwAyAFEATQBtAHAAbgBKAC8ATQAwAGEAawBvAHUAOABXAEgAMABpAFAAeABRAHkAZABKAFkAQQAxAHgATwBzADcASQB0AFIAYwBpAEwAQgB3AFMAOQBIAEwAVgBTAG8AUgBJADkAMQBRAGYAaQBvADEAZwBmAFkAZgBMAHkARwBtAFIAcwBNAGoARgB2AHQAawBMADcAcQBpAFgAbgBrAFEAbQAwAFQAQwBiAFMAdwA4AFMAegBQAHcAdABZAFQAUgBuAGIAZABzAEwATAB4AHEASQBIAGsASABMAGUANAAyAFkASwBRADQAZgBDADQAZQBWAGIAcwBZAHYAMQArAFAAVgBOAFcARwBCAGkAOABvAEoAZwBOAGwAMgAwAGsANQAvAGwAUgBXAGsAVwBoAFMAcQBOAGcAdABBAGEANABjAGwAdgBMAHgAbABNADIAbABwACsAeABzAGUAMgBZAGoAbAB1AFAAdABkAFMAWQBSAEIASgBPADgATwBIAFkAMwBXADQASwBxAHEAMQBjAGUAVwBoAGwALwBoAFkAOQBvADUAZgBiAFcATAByAFAAUwBuAFMAaQBuAFQATABwAHUATgBzAHQAYQBqAEUAYQBCAFYALwBnADcAUQB5AGwAMAB1AGgAbgAzADYAVgBhADUAaAAxAFEAcwAvACsAbQBsADAAMgBIADYAawBoAE0ATQA0AGcAUABRAC8AQQB2ADAAWgBoAGMAUABDAHUAeQBzAFAAbABFAEgAZgBPADMAVwB4AGkAeQBzAEoAWQBKAHEAMgBvADUARgAyAGQARgBiAFIAWgBUAHMAawAyAEsAeABBAHcAWAB2AHgAeQB1AFkAOAA0AFcASABXAHYATwB1AHQAbAB3AFgAawAxAEMAagBoAEMANgA0AE4AZABrAFYAcgBqAFkAYwA5AHYASQB1AEEAMQBhAEIAcwB6AFQATQAyAGEAaABuAEgAMQBuAEwATwBTAFgAVwBuAEYAOQBiAGcAMABYAFAAaQBmADAATgBqADMAWABFACsAVwBzADMAQwBOAG4ANABYAFkATgAyADgANwA2AE8AWAB6AFQAUwBsAEsANQBIAG8AdQBvAEsAdgBxAGkASwBhAC8AeABjAHYASwAyAGcAbwBVADcAdABmAHcAOABTADgALwBZAG0AVwBaAFcAYgA5AE0AVAA5ADgAUwBHADMAQwB5AGUAagBXAGEARgB3AGUARQBpAE8AdAA1AE8AMQBHADQAVgBNADcAZQBwAG0AYgArAC8AZgBxAE4AMABNADgAbQA1AGIAdQBuAEQARgBIAFgAQgBYAHcASQBtAEIAKwBSAFYAQgA3AGkAWQBLAEEAbgA1AGgASQBIAHgARwA0ADIATQBYAEYAWABKAHAAdgBNAGEAWQByAFAAcwBsAE4AUgA1AHMARABxAEYARwA5ADYAcwAwAFQAcgBoADkASAAwAHIAWQAxAGUAVwBNAFgAbQB6AG4AcABWAEgAYgBWAEsAOABiAHUASgBSAHAAcABNAGEAaABSAGkAMQBQAHoAZQBVAFMAaQAwAHAARwBUAFoATwB4AFoAaQBJAE8AbQBCAGgAMQBDAG8AZABJADUAWQByAG0ATABPADEAaAB2AHYAUABwAE0ARgBkAEsAdwBUADkAMgBmAEwAcwB1AFkAdABsADIANgB1AFoAdQA4AE4ARwB4AEUANAAzAG0AeQArADUATwBIADUARABSADIAYQBlAEIAYgBQAFYASQB6ADcANABaAGsAcQBkAE8AawBCADAAZwBwAFYAMQB4ADQAeQBzAFAATwBaAGgAWQBLAFMATwBjAGEAdgBsADcATABxAGcASgBVADMANgBiAE4AVQA2AFUAUgBmACsAeABXAEIAMgB1AGMAaQBUACsAVABoADgAeABjAFMATQBsAFYAVQBzADIARwA1AG0AMQBRAGsAMwBlADIANgBiAHUAWgBGAHQASgA2AFgAWQBoAHQAbwBvAFIAdgBtAG0AaQBNAG4AdQBvAFUAcABqAEkANwBQAEUAUwBuAEoAMgBrAEMATgBYAEwAUwB6AFoASgBuADIATwBHACsAegBNADMAVwBsAG0AdgBSAFMAQwBuAFUAbAAxAGsAUwAvAEYAMgBuAFcAaQBkAFAAVABMAHgAdQAyADMASQA5AE0ANABpAEgAbABzAFkATwAwAHgASwA5AE0AMwA2AGEAVABSADMAOABhAEIARwBJAGgASgBnAGYAdABQAHYAWgBUAFYAKwB0AEQAYgB4AFkAUAB5AEsAYQBtAFcANAB1AFQAcwBZAGgAKwBuAGIAegBoAFoASwBvAGwANAA5AGwAWQBIADQANgBNAE0AegBOAHYAawBZAE0AVgArAEMAdwBkAHUAVwBFAG4ATQBkADYASwB6AGkAYgB5AEsANABIAGUAbwBWAG4AcQBJAFQAYgBPAHgANgBtAEEAVgBFADkAZQBWAHMAdgBxAGMAagAzADAAMwBBADUAeQA1ADYAKwBSADIAawBvAFAAeQB6ADcAMgBsAGIAUgBQAEIAcQBIAGQAUgBJAHoATgB3ADUASgBxAFgAVgBVAGQAYwBUAFAAbABGAHkANgBUAE4AVwBtAGIAdQAxAEwASABsAG8AbwBQAEQATgAxAHoAUwBBAEcAdwBqAHYAZABTAEcAMwBpAGsAcQB5AGcAUQBmAFEAVwAxAE4AawBMAHMASgBUAHUAWgB2AHIAbQBIAFcASABnAHQAVAA5AHQAaABZAGUAOQBqAEYAbQBYAHQAdQBDAHAAVgBRAHIAcgBBAGkAbAA2AHoALwBxADEAOABYAGYAQQBRADYAbQA1AC8AaQBhAGkAcwBaAHgAVQA2AHUAUABuAFMAeAArAG8AQwBKAGMAYwB2AFYAOQBKAGwAVAB4AGUAaQAxADAAagAxAGYAYgAyAFQATgBRAFQAMAAzAEgAbABvAG8AcQBuAEIAaQAvAGwAeQAyADgAUgBFADAATABYAFQAVwBBAEIAawBGAFYAawA3AEcAMgBkAGgAOABYAHMAdgBxAGsAdwA3AG0ANwAzAFUAegBhADcAdQBiAEYAYwBkAGMANwBMAGgAaQBKAGkAawAzAFMASABhAHAARAA1AGsANgBnAE8AawBMAG4AVwB1ADMAdQBiADIAbwBEAEQANwBLADYANwB5AFUAVgBIAHYASgBLAEgASAB5AEkATQB2AEoAcABYAHMAbQBUAHQAMgB3AHMAKwBPAGsAbgBhAFgAYgBKAFIAZABiAEMAbwBYAG0AUwBCAFoANQB5AHAAcgA2AHIAMgBwAFcANwBGAE4AegA2AEwASwBOAFUAMQBlAE4ASgBEADEAMQBVAEMAeAB6AFkATABBADUAcwBYAGwARgBZAGsAegB3AGkAVgBCAGIAegBNAGoAMAA5AGMATABXAGMAdgBLAEcAagBXAFcANwBiAEUAeABaAHEAMgBiADYAZQBoAFcAVABWADgAcABZAGYAOQBUAEsAOQByAE4ATwBkAHAAKwBUAFgATQBwAG8ATAAvAEUAWgBRAGIATABLAGYAWgBUAEkAQQA1AEoAYgAyAGYAdwBzAGsAYwAzAHYAUgB1AE4AdwBVAGEANQB5AGsAMQB2AGwANQBuAEcAKwBnADkAcwBwAEIAcwA3AGQATQA3AFAAMQBwAEkAbgBJAEgAVgBhAG0AcgBOAEQAUgBiADMAbwBGAGYAUwBOAGsARABGAHUAaQA0AHEAYwBwAE8AYwB6AGYAWQBXAGIAdQBaAGoAawByADkAOQBWAHgAOABZAEcARgB1ADAALwAwADAAbgB0ADQAcABYAHMAZwBwAGkAYwBGAHoAUQB5ADkAMwBZAGQASwBzAHYAYgA1AE4AUgBDAGIANABXAGYAagBLAFIAVwB6AHQAbABXAHoAYwBMACsAVgBCAFgAdQA5AFQARgBsAG4AWgA4ADUAMgBDAHgAdgBPADIAdABsADIAeABjAGoAWgBaAEQAZABuAEgAMQBrADUARQBxAGMAaQBMAHQAbABBAFQAcABrAGYAbQBRAG8AVQBCAHAAQgBMAEwANgBQAGoANAB3AGMAQwBtAHkAZgB3ADQAdQA4AE4AZAB1AGwAOQBwAEQAaQAxAFIAdQBOAEYAcgBnADkAUwByAFkAYQB5AFcAcwBnAHQARABaAEsAZQA1AHkATwA5AEcAQgA3AG0AdgByAHoAZQBzAC8AZQBNADMASAB6AHEANQAvAHcARABsAHgAVABuAFcAdABoADgAVQBrAFgAVQBBAFQAdQBSACsANgB3AHMAMwBXAHQAbAA2AGwAbwA1ADQANgBQAGsALwBMAHgASQB3AGIAaABJAEsAMABQAG4ANgBKAG0ANwB0AFkAeQBvAFAAWABVAGMAdgArAEgAbgBZAHEAeQBIAE8ANAAvAHMAcABCAGMANgBYADIAeABZAFUAVgAvAGoALwBlAHAAeQBCAEkATABQAG0AeABxAGQANQBPAGEAWABPAGsAbgBNAHQAbgBFAHoAMgBVADcAMABRADcAcwBrAEMAQgArADcAVABqAHIAWgBjAGsAUwBLAFAANAA5ADUAVwBiAHoASAB6AHIAUgAxAGsAaABlAHcAVgBzAGUAMAAxAFYAcABtAHIATgBFAHcAYgBaAFcAQwBhAFMAdABxAG0AYgA5AEoAeQAvAEwAZABkAGgAWgB1ADEAcgBOAEMAKwByADEANgBWADMAZgAxAGYAaQBmAHIARAByAG0AWgB2AFUASABIAHEAbwBNAEIANgBlADkAVQBSAE8ANQAxAE0AVwB1AFQAawBkAEYATABhADQAbgBZAGEARwBmAFMAYQBqAE8AVABsADUAcwBZAHQAVgBEAEoAaABFAGoATgBpADAAYQBBAGsANgBRADQAZAA1AHoAMAA4AHcAbQBTAFcASwBlAHQAMQBEAEIAdQBRAFIAVQB6AFYANgB1AFkARgBGAGwATwA1AEUANABUAGkANwBiAG8AVwBTAEMAOQB4ADYATABOAGQAdABiAHUATQBiAEgAcABnAEkARQBMAGQAOQB6AGMAUwAzAE8AVABsAEcAawBpAG8AOQBDAEUAMAB1AFQAQgA3AEIAWQBDAEYAZwBqAGUAQwA0AFAAZgBoAGQATAB1AHAAMABqAHUASgBiAFAATQBTAFYAcQBSAGsAKwBTADgAKwByADcAYQBEAHUANQBuADIAcgBtAGYANABaAFMAKwB1AHIAaQBSAGIATwBaADIAcQBvADEAYgBxAFIAYQB1AEoANQBrAGwAbAA5AGQAQgBkAEkAcQBWAGkAMABuAFMAZwBQAEgAUQB6AEwAbAA0AEUAegBHAHAAVgBtAEsAZgAyAGIAZwBoAGUAUQBlAHgAYQBRADcAaQAwAGgAMABrADUAYgBoAEkAeQBYAGYAegBwAE4AQgBCAHEAVwBUAEYANgA4AHgAUQBwAFkAZABhAG4AUgArAGoATABZAEQAVgBBAHoAYQBQAFMARwBJAEoAQgBBAEsAQgBRAEMAQQBRAEMAQQBRAEMAZwBVAEEAZwBFAEEAZwBFAEEAawBFAFkAKwBlAHEAcgAvAHcAKwBEADcAYwB1AG4AVgBuAHQAUwBmAFEAQQBBAEEAQQBCAEoAUgBVADUARQByAGsASgBnAGcAZwA9AD0A";//System.IO.File.ReadAllText(form_orden_compra.Properties.Resources.cripted);
                byte[] decrypted = Convert.FromBase64String(text);
                string result = System.Text.Encoding.Unicode.GetString(decrypted);
                byte[] imageBytes = Convert.FromBase64String(result);
                MemoryStream ms = new MemoryStream(imageBytes, 0, imageBytes.Length);
                ms.Write(imageBytes, 0, imageBytes.Length);
                Image img = Image.FromStream(ms, true);
                //convertirlo a imagen
                g.DrawString("ING. MIGUEL ANGEL USABIAGA", fuente1, brsh, 135, 265);
                g.DrawString("FECHA AUT:" + fecha_autorizo, fuente4, brsh, 139, 270);
                //Image img = form_orden_compra.Properties.Resources.ADMINISTRA;
                g.DrawImage(img, 136, 248, 50, 30);
            }

            string linea1 = "";
            string linea2 = "";
            string linea3 = "";

            if (observaciones.Length <= 70)
            {
                linea1 = observaciones;
                g.DrawString(linea1, fuente6, brsh, 20, 260);
            }

            else if (observaciones.Length >= 71 && observaciones.Length <= 140)
            {
                linea1 = observaciones.Substring(0, 70);
                linea2 = observaciones.Substring(70, (observaciones.Length - 70));

                g.DrawString(linea1, fuente6, brsh, 20, 259);
                g.DrawString(linea2, fuente6, brsh, 20, 262);
            }
            else
            {
                linea1 = observaciones.Substring(0, 70);
                linea2 = observaciones.Substring(71, 69);
                linea3 = observaciones.Substring(140, (observaciones.Length - 140));

                g.DrawString(linea1, fuente6, brsh, 20, 259);
                g.DrawString(linea2, fuente6, brsh, 20, 262);
                g.DrawString(linea3, fuente6, brsh, 20, 265);

            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {
            ajuste dlg = new ajuste();
            dlg.ShowDialog();
        }

        public void ImprimirPDF()
        {
            try
            {
                //iTextSharp.text.Document doc = new iTextSharp.text.Document(iTextSharp.text.PageSize.LETTER, 0, 0, 0, 0);
                //iTextSharp.text.pdf.PdfWriter write = iTextSharp.text.pdf.PdfWriter.GetInstance(doc, new FileStream(@"c:\\Reportes\OrdenCompra\oc_" + orden + ".pdf", FileMode.Create));
                //doc.Open();

                //iTextSharp.text.Paragraph title = new iTextSharp.text.Paragraph();
                //Image imagen = autoriza_correo.Properties.Resources.orden_compra_1;
                //iTextSharp.text.Image jpg = iTextSharp.text.Image.GetInstance(imagen, iTextSharp.text.BaseColor.WHITE);
                //jpg.ScaleToFit(doc.PageSize.Width, doc.PageSize.Height);
                //jpg.SetAbsolutePosition(0, 0);
                //doc.Add(jpg);

                //iTextSharp.text.pdf.PdfContentByte cb = write.DirectContent;
                //iTextSharp.text.pdf.BaseFont bfTimes = iTextSharp.text.pdf.BaseFont.CreateFont(iTextSharp.text.pdf.BaseFont.HELVETICA, iTextSharp.text.pdf.BaseFont.CP1252, false);
                //iTextSharp.text.Font fuente1 = new iTextSharp.text.Font(bfTimes, 10);

                //cb.BeginText();
                //cb.SetFontAndSize(bfTimes, 15);

                //cb.SetTextMatrix(500, 710);//TIPO DE ENTRADA
                //cb.ShowText("E " + orden);

                //cb.SetFontAndSize(bfTimes, 8);
                //cb.SetTextMatrix(380, 685);//TIPO DE ENTRADA
                //cb.ShowText(fecha + " " + cargo.ToString());

                //cb.SetTextMatrix(380, 673);//TIPO DE ENTRADA
                //cb.ShowText(DDL_Linea.SelectedItem.ToString());
            }
            catch (Exception ex)
            {
            }
        }
    }
}

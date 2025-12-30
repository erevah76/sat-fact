using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.Odbc;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace sat_fact
{
    public partial class Form1 : Form
    {
        string ruta = @"C:\FACTURASAT\";
        string rutacan = @"C:\DescargaCFDI\canceladas\";
        string status = "";
        string foliof = "";
        string serie = "";
        string nombre = "";
        string fecha = "";
        string rfcclie = "";
        string formaPago = "";
        string formadepago = "";
        double subtotal = 0;
        double total = 0;
        double iva = 0;
        char statusf = ' ';

        string folioc = "";
        string seriec = "";
        string nombrec = "";
        string fechac = "";
        string rfccliec = "";
        string formaPagoc = "";
        string formadepagoc = "";
        double subtotalc = 0;
        double totalc = 0;
        double ivac = 0;


        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            DataTable factura;
            OdbcConnection conexion = new OdbcConnection("DSN=sae8;UID=SYSDBA;PWD=masterkey;");
            OdbcDataAdapter adap1 = new OdbcDataAdapter("SELECT * FROM FACTF01 WHERE FOLIO='1'", conexion);
            adap1.Fill(dataSet3, "factf");
            factura = dataSet3.Tables["factf"].Clone();

            if (Directory.Exists(ruta))
            {
                string[] archivos = Directory.GetFiles(ruta, "*.XML");
                foreach (string archivo in archivos)
                {
                    listBox1.Items.Add(archivo);
                    dataSet1.ReadXml(archivo);
                }
            }

            if (Directory.Exists(rutacan))
            {
                string[] archivosc = Directory.GetFiles(rutacan, "*.XML");
                foreach (string archivo in archivosc)
                {
                    listBox2.Items.Add(archivo);
                    dataSet2.ReadXml(archivo);
                }
            }

            for (int i = 0; i < dataSet1.Tables["Comprobante"].Rows.Count; i++)
            {
                serie = dataSet1.Tables["Comprobante"].Rows[i]["Serie"].ToString();
                foliof = dataSet1.Tables["Comprobante"].Rows[i]["Folio"].ToString();
                fecha = dataSet1.Tables["Comprobante"].Rows[i]["Fecha"].ToString();
                formaPago = dataSet1.Tables["Comprobante"].Rows[i]["FormaPago"].ToString();

                switch (formaPago)
                {
                    case "01":
                        formadepago = "Efectivo";
                        break;
                    case "28":
                        formadepago = "Tarjeta de Debito";
                        break;
                    case "03":
                        formadepago = "Transferencia electrónica de fondos";
                        break;
                    case "04":
                        formadepago = "Tarjeta de crédito";
                        break;
                    case "99":
                        formadepago = "Por definir";
                        break;
                }
                ;

                subtotal = Convert.ToDouble(dataSet1.Tables["Comprobante"].Rows[i]["SubTotal"].ToString());
                iva = subtotal * 0.16;
                total = Convert.ToDouble(dataSet1.Tables["Comprobante"].Rows[i]["Total"].ToString());
                nombre = dataSet1.Tables["Receptor"].Rows[i]["Nombre"].ToString();
                rfcclie = dataSet1.Tables["Receptor"].Rows[i]["Rfc"].ToString();
                dataGridView1.Rows.Add(serie, foliof, nombre, rfcclie, subtotal.ToString("C2"), iva.ToString("C2"), total.ToString("C2"), fecha, formadepago);
            }

            for (int i = 0; i < dataSet2.Tables["Comprobante"].Rows.Count; i++)
            {
                seriec = dataSet2.Tables["Comprobante"].Rows[i]["Serie"].ToString();
                folioc = dataSet2.Tables["Comprobante"].Rows[i]["Folio"].ToString();
                fechac = dataSet2.Tables["Comprobante"].Rows[i]["Fecha"].ToString();
                formaPagoc = dataSet2.Tables["Comprobante"].Rows[i]["FormaPago"].ToString();

                switch (formaPagoc)
                {
                    case "01":
                        formadepagoc = "Efectivo";
                        break;
                    case "28":
                        formadepagoc = "Tarjeta de Debito";
                        break;
                    case "03":
                        formadepagoc = "Transferencia electrónica de fondos";
                        break;
                    case "04":
                        formadepagoc = "Tarjeta de crédito";
                        break;
                    case "99":
                        formadepagoc = "Por definir";
                        break;
                }
                ;

                subtotalc = Convert.ToDouble(dataSet2.Tables["Comprobante"].Rows[i]["SubTotal"].ToString());
                ivac = subtotalc * 0.16;
                totalc = Convert.ToDouble(dataSet2.Tables["Comprobante"].Rows[i]["Total"].ToString());
                nombrec = dataSet2.Tables["Receptor"].Rows[i]["Nombre"].ToString();
                rfccliec = dataSet2.Tables["Receptor"].Rows[i]["Rfc"].ToString();
                dataGridView2.Rows.Add(seriec, folioc, nombrec, rfccliec, subtotalc.ToString("C2"), ivac.ToString("C2"), totalc.ToString("C2"), fechac, formadepagoc);

                label1.Text="Facturas SAT: "+dataGridView1.Rows.Count.ToString();
                label2.Text="Facturas Canceladas: "+dataGridView2.Rows.Count.ToString();
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            string tipdoc = "F";
            string cvedoc = "F00000" + foliof;
            string clavecli = "";
            string status = "E";
            int datmos;
            string clavevend = "";
            string claveped = "";
            DateTime fechadoc = Convert.ToDateTime(fecha);
            DateTime fechaent = Convert.ToDateTime(fecha);
            DateTime fechacanc;
            DateTime fechaven = Convert.ToDateTime(fecha);
            double cantot = 0;
            double imp1 = 0;
            double imp2 = 0;
            double imp3 = 0;
            double imp4 = 0;
            double destot = 0;
            double desfin = 0;
            double comtot = 0;
            string condicion;
            int clavobs = 0;
            int numalma = 1;
            char cxc = 'S';
            char acnoi = 'N';
            char enlace = 'O';
            char tipdoce = 'O';
            int numon = 1;
            double tipcamb = 1.00;
            int numpag = 1;
            DateTime fechaelab = Convert.ToDateTime(fecha);
            double primerpago;
            string rfcclie = "";
            int ctlpol = 0;
            char escfd = 'T';
            int autoriza = 0;
            string serie = "F";
            int folioc;
            string autoanio;
            int datenvio;
            char contado = 'S';
            int cvebita;
            char bloq = 'N';
            char formaenv = 'C';
            double desfinpor = 0;
            double desfintot = 0;
            double importe;
            double comtorpor = 0;
            string metodopago = "PUE";
            string nunctapago;
            char tipdocant;
            string docant;
            char tipdocsig;
            string docsig;
            string uuid;
            DateTime versinc = Convert.ToDateTime(fecha);
            string formapagosat;
            string usocfdi;
            int almdes;
            char tiptras;






            DataTable cliente;
            OdbcConnection conexion = new OdbcConnection("DSN=sae8;UID=SYSDBA;PWD=masterkey;");

            OdbcDataAdapter adap2 = new OdbcDataAdapter("SELECT * FROM CLIE01", conexion);

            adap2.Fill(dataSet3, "clie");

            for (int j = 0; j < dataSet1.Tables["Comprobante"].Rows.Count; j++)
            {



            }
        }
    }
}

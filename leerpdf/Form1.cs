using Newtonsoft.Json.Linq;
using ClosedXML.Excel;
using System;
using System.IO;
using System.Windows.Forms;
using UglyToad.PdfPig;
using Excel = Microsoft.Office.Interop.Excel;
using System.Linq;

namespace leerpdf
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {

            label2.Visible = false;


            if (textBox1.Text == ""){
                MessageBox.Show("Debe seleccionar un archivo para procesar");
                return;
            }
            var document = PdfDocument.Open(textBox1.Text);
            
            bool encontro=false, iniciofaenaencontro=false, finfaenaencontro=false, nombrecomunencontro=false, nombrecientificoencontro=false, codigoproductoencontro=false, pesodesembarcadoencontro= false ;
            string certificado = "", textopagina="",iniciofaena="",finfaena="", nombrecomun="", nombrecientifico="", codigoproducto ="", pesodesembarcado="";
            int lastPage = 0, contador=0;
            bool encontrobl = false, seal1encontro = false, seal1encontro2 = false, seal1encontro3 = false, guarda=false, pesoexportadoencontro=false;
            string bl = "", seal1 = "", seal2 = "", seal3 = "", pesoexportado="";

            foreach (var page in document.GetPages())
            {
                lastPage =page.Number;
        }
            int skipPage = lastPage / 5;
            int leerpagina = 1, leerproxima=5;
            //string[,] datosextraidos = new string[skipPage,10];
            JArray certificados = new JArray();
            JObject Ocertificado = new JObject();

            foreach (var page in document.GetPages())
            {
                if (leerpagina == page.Number)
                {
                    if (guarda)
                    {
                        certificados.Add(Ocertificado);
                        Ocertificado = new JObject();
                    }
                    textopagina = page.Text.Replace("Inicio de faena:", "Inicio_de_faena:").Replace("Fin de faena:", "Fin_de_faena:").Replace("Nombre común:", "Nombre_común:").Replace("Nombre científico:", "Nombre_científico:").Replace("Código Alpha", "Código_Alpha").Replace("Product Code", "Product_Code").Replace("in kg) (3)", "in_kg)_(3)");
                    string[] palabras = textopagina.Split(' ');
                    leerpagina += 5;
                    foreach (string palabra in palabras)
                    {
                        if(palabra == "number" && certificado=="")
                        {
                            encontro = true;
                            continue;
                        }
                        if (encontro && !string.IsNullOrEmpty(palabra))
                        {
                            certificado = palabra;
                            Ocertificado["certificado"] =certificado;
                            encontro = false;
                        }
                        if (palabra == "Inicio_de_faena:" && iniciofaena == "")
                        {
                            iniciofaenaencontro = true;
                            continue;
                        }
                        if (iniciofaenaencontro && !string.IsNullOrEmpty(palabra))
                        {
                            iniciofaena = palabra;
                            Ocertificado["iniciofaena"] = DateTime.Parse(iniciofaena);
                            iniciofaenaencontro = false;
                        }
                        if (palabra == "Fin_de_faena:" && finfaena == "")
                        {
                            finfaenaencontro = true;
                            continue;
                        }
                        if (finfaenaencontro && !string.IsNullOrEmpty(palabra))
                        {
                            finfaena = palabra;
                            Ocertificado["finfaena"] = DateTime.Parse(finfaena);
                            finfaenaencontro = false;
                        }

                        if (palabra == "Product_Code" && codigoproducto == "")
                        {
                            codigoproductoencontro = true;
                            continue;
                        }
                        if (codigoproductoencontro && !string.IsNullOrEmpty(palabra))
                        {
                            codigoproducto = palabra;
                            Ocertificado["codigoproducto"] = codigoproducto;
                            codigoproductoencontro = false;
                        }

                        if (palabra == "in_kg)_(3)" && pesodesembarcado == "")
                        {
                            pesodesembarcadoencontro = true;
                            continue;
                        }
                        if (pesodesembarcadoencontro && !string.IsNullOrEmpty(palabra))
                        {
                            pesodesembarcado = palabra;
                            Ocertificado["pesodesembarcado"] = pesodesembarcado;
                            pesodesembarcadoencontro = false;
                        }


                        if (palabra == "Nombre_común:" && nombrecomun == "")
                        {
                            nombrecomunencontro = true;
                            continue;
                        }
                        if (nombrecomunencontro && !string.IsNullOrEmpty(palabra))
                        {
                            nombrecomun = palabra;
                            Ocertificado["nombrecomun"] = nombrecomun;
                            nombrecomunencontro = false;
                        }

                        if (palabra == "Nombre_científico:" && nombrecientifico == "")
                        {
                            nombrecientificoencontro = true;
                            continue;
                        }
                        if (palabra == "Código_Alpha:")
                        {
                            nombrecientificoencontro = false;
                        }
                        if (nombrecientificoencontro)
                        {
                            nombrecientifico += palabra+" ";
                            Ocertificado["nombrecientifico"] = nombrecientifico;
                        }

                       // Console.WriteLine(palabra); // Salida: Csharp, es, un, lenguaje
                    }          
                }

                encontro = false; iniciofaenaencontro = false; finfaenaencontro = false; nombrecomunencontro = false; nombrecientificoencontro = false; codigoproductoencontro=false; pesodesembarcadoencontro = false;
                certificado = ""; textopagina = ""; iniciofaena = ""; finfaena = ""; nombrecomun = ""; nombrecientifico = ""; codigoproducto=""; pesodesembarcado = "";



                if (leerproxima == page.Number)
                {
                    textopagina = page.Text.Replace("Export Weight", "Export_Weight");
                    string[] palabras = textopagina.Split(' ');
                    leerproxima += 5;
                    foreach (string palabra in palabras)
                    {
                        if (palabra == "Export_Weight" && pesoexportado == "")
                        {
                            pesoexportadoencontro = true;
                            continue;
                        }
                        if (pesoexportadoencontro && !string.IsNullOrEmpty(palabra))
                        {
                            pesoexportado = palabra;
                            Ocertificado["pesoexportado"] = pesoexportado;
                            pesoexportadoencontro = false;
                        }
                        if (palabra == "B/L:" && bl == "")
                        {
                            encontrobl = true;
                            continue;
                        }
                        if (encontrobl && !string.IsNullOrEmpty(palabra))
                        {
                            bl = palabra;
                            Ocertificado["bl"] = bl;
                            encontrobl = false;
                        }
                        if (palabra == "SEAL:" && seal1  == "")
                        {
                            seal1encontro = true;
                            continue;
                        }
                        if (seal1encontro && !string.IsNullOrEmpty(palabra))
                        {
                            seal1 = palabra;
                            Ocertificado["seal1"]  = seal1;
                            seal1encontro = false;
                        }

                        if (palabra == "SEAL:" &&  seal1.Length>0 && seal2 == "")
                        {
                            seal1encontro2 = true;
                            continue;
                        }
                        if (seal1encontro2 && !string.IsNullOrEmpty(palabra))
                        {
                            seal2 = palabra;
                            Ocertificado["seal2"] = seal2;
                            seal1encontro2 = false;
                        }

                        if (palabra == "SEAL:" && seal1.Length > 0 && seal2.Length > 0 && seal3 == "")
                        {
                            seal1encontro3 = true;
                            continue;
                        }
                        if (seal1encontro3 && !string.IsNullOrEmpty(palabra))
                        {
                            seal3 = palabra;
                            Ocertificado["seal3"] = seal3;
                            seal1encontro3 = false;
                        }
                        //Console.WriteLine(palabra); // Salida: Csharp, es, un, lenguaje
                    } 
                    guarda = true;
                    contador++;
                }


                encontrobl = false; seal1encontro = false; seal1encontro2 = false; seal1encontro3 = false; pesoexportadoencontro = false;
                bl = ""; seal1 = ""; seal2 = ""; seal3 = ""; pesoexportado = "";

            }

            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("NuevaHoja");

                // Ejemplo: Escribir la primera tabla leída en el nuevo archivo
                worksheet.Cell(1, 1).Value = "CERTIFICADO";
                worksheet.Cell(1, 2).Value = "NOMBRE COMUN";
                worksheet.Cell(1, 3).Value = "NOMBRE CIENTIFICO";
                worksheet.Cell(1, 4).Value = "CODIGO PRODUCTO";
                worksheet.Cell(1, 5).Value = "INCIO FAENA";
                worksheet.Cell(1, 6).Value = "FIN FAENA";
                worksheet.Cell(1, 7).Value = "BL";
                worksheet.Cell(1, 8).Value = "SEAL";
                worksheet.Cell(1, 9).Value = "SEAL";
                worksheet.Cell(1, 10).Value = "SEAL";
                worksheet.Cell(1, 11).Value = "PESO DESEMBARCADO";
                worksheet.Cell(1, 12).Value = "PESO EXPORTADO";
                worksheet.Cell(1, 13).Value = "OBSERVACION";

                int rowexcel = 2;
                foreach (var listcertificados in certificados)
                {
                    worksheet.Cell(rowexcel, 1).Value = listcertificados["certificado"].ToString();
                    worksheet.Cell(rowexcel, 2).Value = listcertificados["nombrecomun"].ToString();
                    worksheet.Cell(rowexcel, 3).Value = listcertificados["nombrecientifico"].ToString();
                    worksheet.Cell(rowexcel, 4).Value = listcertificados["codigoproducto"].ToString();
                    worksheet.Cell(rowexcel, 5).Value = DateTime.Parse(listcertificados["iniciofaena"].ToString());
                    worksheet.Cell(rowexcel, 6).Value = DateTime.Parse(listcertificados["finfaena"].ToString());
                    TimeSpan resultado = DateTime.Parse(listcertificados["finfaena"].ToString()).Subtract(DateTime.Parse(listcertificados["iniciofaena"].ToString()));
                    if(resultado.Days > 10) {
                        worksheet.Cell(rowexcel, 13).Value = resultado.Days.ToString();
                    }
                    worksheet.Cell(rowexcel, 7).Value = listcertificados["bl"].ToString();
                    worksheet.Cell(rowexcel, 8).Value = listcertificados["seal1"].ToString();
                    worksheet.Cell(rowexcel, 9).Value = listcertificados["seal2"].ToString();
                    worksheet.Cell(rowexcel, 10).Value = listcertificados["seal3"].ToString();
                    worksheet.Cell(rowexcel, 11).Value = listcertificados["pesodesembarcado"].ToString();
                    worksheet.Cell(rowexcel, 12).Value = listcertificados["pesoexportado"].ToString();
                    rowexcel++;
                }

                // Guardar cambios
                string nombreexcel = "contenedorconcertificados"+DateTime.Now.ToString().Replace("/","").Replace(" ","").Replace(":","")+ ".xlsx";
                workbook.SaveAs(nombreexcel);
                string rutaArchivo = Directory.GetCurrentDirectory()+@"\"+ nombreexcel;
               

                // ... dentro de una función
                Excel.Application excelApp = new Excel.Application();
                excelApp.Visible = true; // Hacer Excel visible

                //string rutaArchivo = @"C:\ruta\al\archivo.xlsx";
                Excel.Workbook workbooks = excelApp.Workbooks.Open(rutaArchivo);
            }




            label2.Visible = true;
        }

        private void textBox1_MouseClick(object sender, MouseEventArgs e)
        {
            label2.Visible = false;

            // Configurar el diálogo
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Filter = "Archivos de texto (*.pdf)|*.pdf|Todos los archivos (*.*)|*.*";
            openFileDialog.Title = "Seleccionar archivo";

            // Mostrar el diálogo
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                // Obtener la ruta del archivo seleccionado
                string rutaArchivo = openFileDialog.FileName;
                textBox1.Text = rutaArchivo;
//                MessageBox.Show("Archivo seleccionado: " + rutaArchivo);
                // Aquí puedes procesar el archivo, por ejemplo, leerlo.
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {

            label2.Visible = false;


            if (textBox1.Text == "")
            {
                MessageBox.Show("Debe seleccionar un archivo para procesar");
                return;
            }
            var document = PdfDocument.Open(textBox1.Text);

            bool encontro = false, iniciofaenaencontro = false, finfaenaencontro = false, nombrecomunencontro = false, nombrecientificoencontro = false, codigoproductoencontro = false;
            string certificado = "", textopagina = "", iniciofaena = "", finfaena = "", nombrecomun = "", nombrecientifico = "", codigoproducto = "";
            int lastPage = 0, contador = 0;
            bool encontrobl = false, seal1encontro = false, seal1encontro2 = false, seal1encontro3 = false, guarda = false;
            string bl = "", seal1 = "", seal2 = "", seal3 = "";

            foreach (var page in document.GetPages())
            {
                lastPage = page.Number;
            }
            int skipPage = lastPage / 5;
            int leerpagina = 1, leerproxima = 5;
            //string[,] datosextraidos = new string[skipPage,10];
            JArray certificados = new JArray();
            JObject Ocertificado = new JObject();
            //Ocertificado["certificado"] = "";
            //Ocertificado["iniciofaena"] = "";
            //Ocertificado["finfaena"] = "";
            //Ocertificado["codigoproducto"] = "";
            //Ocertificado["seal2"] = "";
            //Ocertificado["nombrecomun"] = "";
            //Ocertificado["nombrecientifico"] = "";
            //Ocertificado["seal1"] = "";
            //Ocertificado["bl"] = "";
            //Ocertificado["seal3"] = "";
            foreach (var page in document.GetPages())
            {
                if (leerpagina == page.Number)
                {
                    if (guarda)
                    {
                        certificados.Add(Ocertificado);
                        Ocertificado = new JObject();
                        //Ocertificado["certificado"] = "";
                        //Ocertificado["iniciofaena"] = "";
                        //Ocertificado["finfaena"] = "";
                        //Ocertificado["codigoproducto"] = "";
                        //Ocertificado["seal2"] = "";
                        //Ocertificado["nombrecomun"] = "";
                        //Ocertificado["nombrecientifico"] = "";
                        //Ocertificado["seal1"] = "";
                        //Ocertificado["bl"] = "";
                        //Ocertificado["seal3"] = "";
                    }
                    textopagina = page.Text.ToLower();
                    //textopagina = page.Text.Replace("ZEE del mar de Perú del", "ZEE_del_mar_de_Perú_del").Replace("ZEE del mar de Perú Del", "ZEE_del_mar_de_Perú_Del").Replace("ZEE del mar de Perú", "ZEE_del_mar_de_Perú").Replace("Description of producto", "Description_of_producto").Replace("Description of product", "Description_of_product").Replace("Nombre científico:", "Nombre_científico:").Replace("Código Alpha", "Código_Alpha").Replace("Product Code", "Product_Code").Replace("vessel name", "vessel_name").Replace("Tipo de", "Tipo_de").Replace("in kg) (3)","in_kg)_(3)");
                    textopagina = textopagina.Replace("zee del mar perú del", "zee_del_mar_perú_del").Replace("zee del mar de perú  del", "zee_del_mar_de_perú__del").Replace("zee del mar de perú del", "zee_del_mar_de_perú_del").Replace("zee del mar de perú", "zee_del_mar_de_perú").Replace("description of producto", "description_of_producto").Replace("description of product", "description_of_product").Replace("nombre científico:", "nombre_científico:").Replace("código alpha", "código_alpha").Replace("product code", "product_code").Replace("fishing vessel name", "fishing_vessel_name").Replace("tipo de", "tipo_de").Replace("in kg) (3)", "in_kg)_(3)");
                    Ocertificado["Pagina"]=leerpagina.ToString();
                    string[] palabras = textopagina.Split(' ');
                    leerpagina += 5;
                    foreach (string palabra in palabras)
                    {

                        if (palabra == "number" && certificado == "")
                        {
                            encontro = true;
                            continue;
                        }
                        if (encontro && !string.IsNullOrEmpty(palabra))
                        {
                            certificado = palabra;
                            Ocertificado["certificado"] = certificado;
                            encontro = false;
                        }
                        if ((palabra == "zee_del_mar_de_perú" || palabra == "zee_del_mar_de_perú__del" || palabra == "zee_del_mar_de_perú_del" || palabra == "zee_del_mar_perú_del") && iniciofaena == "")
                        {
                            iniciofaenaencontro = true;
                            continue;
                        }
                        if (iniciofaenaencontro && !string.IsNullOrEmpty(palabra) &&  palabra != "al" && !finfaenaencontro)
                        {
                            iniciofaena = palabra;
                            Ocertificado["iniciofaena"] = DateTime.Parse(iniciofaena);
                            //iniciofaenaencontro = false;
                            //finfaenaencontro = true;
                        }
                        if (iniciofaenaencontro && palabra == "al")
                        {
                            finfaenaencontro = true;
                            continue;
                        }
                        if (finfaenaencontro && !string.IsNullOrEmpty(palabra) && palabra != "al")
                        {
                            finfaena = palabra;
                            Ocertificado["finfaena"] = DateTime.Parse(finfaena);
                            finfaenaencontro = false;
                            iniciofaenaencontro = false;
                        }

                        if (palabra == "product_code" && codigoproducto == "")
                        {
                            codigoproductoencontro = true;
                            continue;
                        }
                        if (codigoproductoencontro && !string.IsNullOrEmpty(palabra))
                        {
                            codigoproducto = palabra;
                            Ocertificado["codigoproducto"] = codigoproducto;
                            codigoproductoencontro = false;
                        }

                        if (palabra == "fishing_vessel_name")
                        {
                            seal1encontro2 = true;
                            continue;
                        }
                        if (seal1encontro2 && !string.IsNullOrEmpty(palabra) && palabra != "bandera")
                        {
                            seal2 = seal2+palabra+" ";
                            Ocertificado["seal2"] = seal2;
                           // continue;
                        }

                        if (palabra == "bandera")
                        {
                            seal1encontro2 = false;
                            continue;
                        }

                        if ((palabra == "description_of_product" || palabra == "description_of_producto") && nombrecomun == "")
                        {
                            nombrecomunencontro = true;
                            continue;
                        }
                        if (nombrecomunencontro && !string.IsNullOrEmpty(palabra) && palabra != "tipo_de")
                        {
                            nombrecomun = nombrecomun + " "+palabra;
                            Ocertificado["nombrecomun"] = nombrecomun;
                            continue;
                        }

                        if (palabra == "tipo_de")
                        {
                            nombrecomunencontro = false;
                        }
                        if (palabra == "species" && nombrecientifico == "")
                        {
                            nombrecientificoencontro = true;
                            continue;
                        }
                        if (palabra == "(gis)")
                        {
                            nombrecientificoencontro = false;
                        }
                        if (nombrecientificoencontro)
                        {
                            nombrecientifico += palabra + " ";
                            Ocertificado["nombrecientifico"] = nombrecientifico;
                        }
                        
                        if (palabra == "in_kg)_(3)" && seal1 == "")
                        {
                            seal1encontro = true;
                            continue;
                        }
                        if (seal1encontro && !string.IsNullOrEmpty(palabra))
                        {
                            seal1 = palabra;
                            Ocertificado["seal1"] = seal1;
                            seal1encontro = false;
                        }

                        // Console.WriteLine(palabra); // Salida: Csharp, es, un, lenguaje
                    }
                    if(encontro == false); 
                    if(iniciofaenaencontro == false);
                    if(finfaenaencontro == false); 
                    if(nombrecomunencontro == false); 
                    if(nombrecientificoencontro == false); 
                    if(codigoproductoencontro == false);
                    Ocertificado["bl"] = "";
                    Ocertificado["seal3"] = "";
                    //guarda = true;
                    contador++;
                }
                encontro = false; iniciofaenaencontro = false; finfaenaencontro = false; nombrecomunencontro = false; nombrecientificoencontro = false; codigoproductoencontro = false;
                certificado = ""; textopagina = ""; iniciofaena = ""; finfaena = ""; nombrecomun = ""; nombrecientifico = ""; codigoproducto = "";
                seal1encontro = false; seal1encontro2 = false;
                seal1 = ""; seal2 = "";



                if (leerproxima == page.Number)
                {
                    Ocertificado["Pagina"] = Ocertificado["Pagina"].ToString() + ", " + leerpagina.ToString();
                    textopagina = page.Text;
                    string[] palabras = textopagina.Split(' ');
                    leerproxima += 5;
                    foreach (string palabra in palabras)
                    {
                        if (palabra == "B/L" && bl == "")
                        {
                            encontrobl = true;
                            continue;
                        }
                        if (encontrobl && !string.IsNullOrEmpty(palabra))
                        {
                            bl = palabra;
                            Ocertificado["bl"] = bl;
                            encontrobl = false;
                        }
                        if (palabra == "number(s)" && seal3 == "")
                        {
                            seal1encontro3 = true;
                            continue;
                        }
                        if (seal1encontro3 && !string.IsNullOrEmpty(palabra))
                        {
                            seal3 = palabra;
                            Ocertificado["seal3"] = seal3;
                            seal1encontro3 = false;
                        }
                        //Console.WriteLine(palabra); // Salida: Csharp, es, un, lenguaje
                    }
                    guarda = true;
                    contador++;
                    //if (encontrobl == false) Ocertificado["bl"] = ""; if (seal1encontro3 == false) Ocertificado["seal3"] = "";
                }
                //if (page.Number == 61)
                //{
                //    Ocertificado["bl"] = "";
                //    Ocertificado["seal3"] = "";
                //    Ocertificado["iniciofaena"] = "";
                //    Ocertificado["finfaena"] = "";
                //    Ocertificado["codigoproducto"] = "";
                //    Ocertificado["seal2"] = "";
                //    Ocertificado["nombrecomun"] = "";
                //    Ocertificado["nombrecientifico"] = "";
                //    Ocertificado["seal1"] = "";
                //}

                encontrobl = false; seal1encontro3 = false; 
                bl = "";seal3 = "";

            }

            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("NuevaHoja");

                // Ejemplo: Escribir la primera tabla leída en el nuevo archivo
                worksheet.Cell(1, 1).Value = "CERTIFICADO";
                worksheet.Cell(1, 2).Value = "NOMBRE COMUN";
                worksheet.Cell(1, 3).Value = "NOMBRE CIENTIFICO";
                worksheet.Cell(1, 4).Value = "CODIGO PRODUCTO";
                worksheet.Cell(1, 5).Value = "INCIO FAENA";
                worksheet.Cell(1, 6).Value = "FIN FAENA";
                worksheet.Cell(1, 7).Value = "BL";
                worksheet.Cell(1, 8).Value = "KG";
                worksheet.Cell(1, 9).Value = "EMBARCACION";
                worksheet.Cell(1, 10).Value = "CONTENEDOR";
                worksheet.Cell(1, 11).Value = "OBSERVACION";
                worksheet.Cell(1, 12).Value = "PAGINAS";

                int rowexcel = 2;
                foreach (var listcertificados in certificados)
                {
                        worksheet.Cell(rowexcel, 1).Value = listcertificados["certificado"].ToString();

                        worksheet.Cell(rowexcel, 2).Value = listcertificados["nombrecomun"].ToString();
                         worksheet.Cell(rowexcel, 3).Value = listcertificados["nombrecientifico"].ToString();

                         worksheet.Cell(rowexcel, 4).Value = listcertificados["codigoproducto"].ToString();
                    if(listcertificados["iniciofaena"].ToString().Length>0)
                         worksheet.Cell(rowexcel, 5).Value = DateTime.Parse(listcertificados["iniciofaena"].ToString());
                    if (listcertificados["finfaena"].ToString().Length > 0)
                        worksheet.Cell(rowexcel, 6).Value = DateTime.Parse(listcertificados["finfaena"].ToString());
                    if (listcertificados["finfaena"].ToString().Length > 0 && listcertificados["iniciofaena"].ToString().Length > 0)
                    {

                        TimeSpan resultado = DateTime.Parse(listcertificados["finfaena"].ToString()).Subtract(DateTime.Parse(listcertificados["iniciofaena"].ToString()));
                            if (resultado.Days > 10)
                            {
                                worksheet.Cell(rowexcel, 11).Value = resultado.Days.ToString();
                            }
                    }
                    worksheet.Cell(rowexcel, 7).Value = listcertificados["bl"].ToString();

                        worksheet.Cell(rowexcel, 8).Value = listcertificados["seal1"].ToString();
                        worksheet.Cell(rowexcel, 9).Value = listcertificados["seal2"].ToString();
                         worksheet.Cell(rowexcel, 10).Value = listcertificados["seal3"].ToString();

                      worksheet.Cell(rowexcel, 12).Value = listcertificados["Pagina"].ToString();
                    rowexcel++;
                }

                // Guardar cambios
                string nombreexcel = "contenedorconcertificados" + DateTime.Now.ToString().Replace("/", "").Replace(" ", "").Replace(":", "") + ".xlsx";
                workbook.SaveAs(nombreexcel);
                string rutaArchivo = Directory.GetCurrentDirectory() + @"\" + nombreexcel;


                // ... dentro de una función
                Excel.Application excelApp = new Excel.Application();
                excelApp.Visible = true; // Hacer Excel visible

                //string rutaArchivo = @"C:\ruta\al\archivo.xlsx";
                Excel.Workbook workbooks = excelApp.Workbooks.Open(rutaArchivo);
            }




            label2.Visible = true;

        }
    }
}

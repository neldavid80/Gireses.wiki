using System;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;
using Microsoft.Office.Interop;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Core;
using Microsoft.Office;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Diagnostics;
using System.Linq;
using System.IO;
using System.Text;


namespace Colpatria.Girese.ERGirese
{
    /// <summary>
    /// Eventos de elementos de lista
    /// </summary>
    ///       
    public class ERGirese : SPItemEventReceiver
    {
        /// <summary>
        /// Se agregó un elemento.
        /// </summary>
        /// 
        // Finaliza la instancia y el proceso de Excel localmente.
        private void KillSpecificExcelFileProcess(string excelFileName)
        {
            var processes = from p in Process.GetProcessesByName("EXCEL")
                            select p;

            foreach (var process in processes)
            {
                    process.Kill();
            }
        }
        // Valida si el archivo de Excel se encuentra abierto.
        bool IsFileOpen(string filePath)
        {
            bool rtnvalue = false;
            try
            {
                System.IO.FileStream fs = System.IO.File.OpenWrite(filePath);
                fs.Close();
            }
            catch (System.IO.IOException ex)
            {
                rtnvalue = true;
            }
            return rtnvalue;
        }
        // Busca en el archivo el usuario que tiene bloqueado el Excel
        public static string GetExcelFileOwner(string path)
        {
            string uspath = Path.Combine(Path.GetDirectoryName(path), "~$" + Path.GetFileName(path));
            if (!File.Exists(uspath)) return "";
            var sharing = FileShare.ReadWrite | FileShare.Delete;
            using (var fs = new FileStream(uspath, FileMode.Open, FileAccess.Read, sharing))
            using (var br = new BinaryReader(fs, Encoding.Default))
            {
                return br.ReadString();
            }
        }


        //Evento Sharepoint
        public override void ItemAdded(SPItemEventProperties properties)
        {            
            //Activar el usuario interactivo en Excel

            Excel.Workbook mWorkBook;
            Excel.Sheets mWorkSheets;
            Excel.Worksheet mWSheet1;
            Excel.Application oXL;

            oXL = new Microsoft.Office.Interop.Excel.Application();
            oXL.Visible = false;
            oXL.DisplayAlerts = false;

            string RutaExcel;
            string HojaExcel;
            string UsuarioOW;
            string Sitio;

            SPListItem currentItem = properties.ListItem;
            // Se realiza la ubicación del Archivo de Excel, el nombre de la hoja de Excel y la URL del Sitio
            RutaExcel = currentItem["Ruta Excel"].ToString();
            HojaExcel = currentItem["Hoja Excel"].ToString();
            Sitio = currentItem["URLSitio"].ToString();

            //Mientras el archivo de Excel se encuentra abierto se crea un log informando el usuario que lo tiene bloqueado. Consultar lista con nombre WorkGireses.
            while (IsFileOpen(RutaExcel).Equals(true))
            {
                UsuarioOW = GetExcelFileOwner(RutaExcel); 
                using (SPSite site = new SPSite(Sitio))
                         {
                            using (SPWeb web = site.OpenWeb())
                            {
                            SPList list = web.Lists["WorkGireses"];
                            SPListItem listItem = list.AddItem();
                            listItem["Nombre de tarea"] = currentItem["No Girese"].ToString() + " " + "No se enviaron los datos a la macro de excel, el archivo esta siendo usado por "+ UsuarioOW;
                            listItem["Fecha de inicio"] = DateTime.Now;
                            listItem["Fecha de vencimiento"] = DateTime.Now;
                            listItem["Asignado a"] = currentItem["Creado por"].ToString();
                            listItem.Update();
                            }
                            System.Threading.Thread.Sleep(5000);
                            using (SPWeb web = site.OpenWeb())
                            {
                                SPList list = web.Lists["WorkGireses"];
                                while (list.Items.Count > 5)
                                {
                                    list.Items[0].Delete();
                                }
                            }
                         }
               // KillSpecificExcelFileProcess(RutaExcel); 
            }                       
                             
            //Abre el archivo y valida el nombre de la Hoja de Excel 
            mWorkBook = oXL.Workbooks.Open(RutaExcel, 0, false, 5, "", "", false, Microsoft.Office.Interop.Excel.XlPlatform.xlWindows, "", true, false, 0, true, false, false);
            mWorkSheets = mWorkBook.Worksheets;
            mWSheet1 = (Excel.Worksheet)mWorkSheets.get_Item(HojaExcel);
            //Ubica la posición del cursor en la ultima fila para escribir en las celdas del archivo de Excel
            Excel.Range last = mWSheet1.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);
            Microsoft.Office.Interop.Excel.Range range = mWSheet1.get_Range("A1", last);
                       
            //"Datos de la lista"
            int colCount = range.Columns.Count;
            int rowCount = range.Rows.Count;
            string FP;
      
            FP = currentItem["Forma Pago"].ToString();

            //Forma de Pago FP = ABONO EN CUENTA
            if (FP == "ABONO EN CUENTA")
            {
                for (int index = 1; index < 2; index++)
                {
                    mWSheet1.Cells[rowCount + index, 1] = "1";
                    mWSheet1.Cells[rowCount + index, 2] = "1";
                    mWSheet1.Cells[rowCount + index, 3] = currentItem["No Girese"];
                    mWSheet1.Cells[rowCount + index, 4] = currentItem["Ciudad"];
                    mWSheet1.Cells[rowCount + index, 5] = currentItem["Fecha"];
                    mWSheet1.Cells[rowCount + index, 6] = currentItem["ValorGiro"];
                    mWSheet1.Cells[rowCount + index, 7] = currentItem["Centro Costos"];
                    mWSheet1.Cells[rowCount + index, 8] = currentItem["Nombre Centro Costos"];
                    mWSheet1.Cells[rowCount + index, 9] = currentItem["Cedula"];
                    mWSheet1.Cells[rowCount + index, 10] = currentItem["A Favor"];
                    mWSheet1.Cells[rowCount + index, 11] = currentItem["No Factura"];
                    mWSheet1.Cells[rowCount + index, 12] = currentItem["No Orden"];
                    mWSheet1.Cells[rowCount + index, 13] = currentItem["Acta"];
                    mWSheet1.Cells[rowCount + index, 14] = currentItem["Concepto"];
                    mWSheet1.Cells[rowCount + index, 15] = "x";
                    mWSheet1.Cells[rowCount + index, 16] = currentItem["Banco Proveedor"];
                    mWSheet1.Cells[rowCount + index, 17] = currentItem["Tipo Cuenta"];
                    mWSheet1.Cells[rowCount + index, 18] = currentItem["No Cuenta"];
                    mWSheet1.Cells[rowCount + index, 22] = currentItem["Cuenta Contable"];
                    mWSheet1.Cells[rowCount + index, 23] = currentItem["Centro Costos Afectar"];
                    mWSheet1.Cells[rowCount + index, 24] = currentItem["No Contrato Sourcing"];
                    mWSheet1.Cells[rowCount + index, 25] = currentItem["Observaciones"];
                    mWSheet1.Cells[rowCount + index, 26] = currentItem["RQ Service Manager"];
                    mWSheet1.Cells[rowCount + index, 27] = currentItem["Elaboro Nombre"];
                    mWSheet1.Cells[rowCount + index, 28] = currentItem["TipoMoneda"];
                }
            }
            //Forma de Pago FP = CHEQUE DE GERENCIA
            if (FP == "CHEQUE DE GERENCIA")
            {
                for (int index = 1; index < 2; index++)
                {
                    mWSheet1.Cells[rowCount + index, 1] = "1";
                    mWSheet1.Cells[rowCount + index, 2] = "1";
                    mWSheet1.Cells[rowCount + index, 3] = currentItem["No Girese"];
                    mWSheet1.Cells[rowCount + index, 4] = currentItem["Ciudad"];
                    mWSheet1.Cells[rowCount + index, 5] = currentItem["Fecha"];
                    mWSheet1.Cells[rowCount + index, 6] = currentItem["ValorGiro"];
                    mWSheet1.Cells[rowCount + index, 7] = currentItem["Centro Costos"];
                    mWSheet1.Cells[rowCount + index, 8] = currentItem["Nombre Centro Costos"];
                    mWSheet1.Cells[rowCount + index, 9] = currentItem["Cedula"];
                    mWSheet1.Cells[rowCount + index, 10] = currentItem["A Favor"];
                    mWSheet1.Cells[rowCount + index, 11] = currentItem["No Factura"];
                    mWSheet1.Cells[rowCount + index, 12] = currentItem["No Orden"];
                    mWSheet1.Cells[rowCount + index, 13] = currentItem["Acta"];
                    mWSheet1.Cells[rowCount + index, 14] = currentItem["Concepto"];
                    mWSheet1.Cells[rowCount + index, 19] = "x";
                    mWSheet1.Cells[rowCount + index, 20] = currentItem["Ciudad Departamento"];
                    mWSheet1.Cells[rowCount + index, 22] = currentItem["Cuenta Contable"];
                    mWSheet1.Cells[rowCount + index, 23] = currentItem["Centro Costos Afectar"];
                    mWSheet1.Cells[rowCount + index, 24] = currentItem["No Contrato Sourcing"];
                    mWSheet1.Cells[rowCount + index, 25] = currentItem["Observaciones"];
                    mWSheet1.Cells[rowCount + index, 26] = currentItem["RQ Service Manager"];
                    mWSheet1.Cells[rowCount + index, 27] = currentItem["Elaboro Nombre"];
                    mWSheet1.Cells[rowCount + index, 28] = currentItem["TipoMoneda"];
                }
            }
            //Forma de Pago FP = PAGO AL EXTERIOR
            if (FP == "PAGO AL EXTERIOR")
            {
                for (int index = 1; index < 2; index++)
                {
                    mWSheet1.Cells[rowCount + index, 1] = "1";
                    mWSheet1.Cells[rowCount + index, 2] = "1";
                    mWSheet1.Cells[rowCount + index, 3] = currentItem["No Girese"];
                    mWSheet1.Cells[rowCount + index, 4] = currentItem["Ciudad"];
                    mWSheet1.Cells[rowCount + index, 5] = currentItem["Fecha"];
                    mWSheet1.Cells[rowCount + index, 6] = currentItem["ValorGiro"];
                    mWSheet1.Cells[rowCount + index, 7] = currentItem["Centro Costos"];
                    mWSheet1.Cells[rowCount + index, 8] = currentItem["Nombre Centro Costos"];
                    mWSheet1.Cells[rowCount + index, 9] = currentItem["Cedula"];
                    mWSheet1.Cells[rowCount + index, 10] = currentItem["A Favor"];
                    mWSheet1.Cells[rowCount + index, 11] = currentItem["No Factura"];
                    mWSheet1.Cells[rowCount + index, 12] = currentItem["No Orden"];
                    mWSheet1.Cells[rowCount + index, 13] = currentItem["Acta"];
                    mWSheet1.Cells[rowCount + index, 14] = currentItem["Concepto"];
                    mWSheet1.Cells[rowCount + index, 21] = "x";
                    mWSheet1.Cells[rowCount + index, 22] = currentItem["Cuenta Contable"];
                    mWSheet1.Cells[rowCount + index, 23] = currentItem["Centro Costos Afectar"];
                    mWSheet1.Cells[rowCount + index, 24] = currentItem["No Contrato Sourcing"];
                    mWSheet1.Cells[rowCount + index, 25] = currentItem["Observaciones"];
                    mWSheet1.Cells[rowCount + index, 26] = currentItem["RQ Service Manager"];
                    mWSheet1.Cells[rowCount + index, 27] = currentItem["Elaboro Nombre"];
                    mWSheet1.Cells[rowCount + index, 28] = currentItem["TipoMoneda"];
                }
            } 
            //Guardar y Cerrar el archivo de Excel
            mWorkBook.Save();
            mWorkBook.Close(Microsoft.Office.Interop.Excel.XlSaveAction.xlSaveChanges, Type.Missing, Type.Missing);
            mWSheet1 = null;
            mWorkBook = null;
            oXL.Quit();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oXL);
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
    }
}
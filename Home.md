Code:

using System;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;
using Microsoft.Office.Interop;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Core;
using Microsoft.Office;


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
        static bool IsOpened(string wbook)
        {
            bool isOpened = true;
            Excel.Application exApp;
            exApp = (Excel.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Excel.Application");

            try
            {
                exApp.Workbooks.get_Item(wbook);
            }
            catch (Exception)
            {
                isOpened = false;
            }
            return isOpened;
        }
        public override void ItemAdded(SPItemEventProperties properties)
        { 
            
            //Activar el usuario intercativo en Excel

            Excel.Workbook mWorkBook;
            Excel.Sheets mWorkSheets;
            Excel.Worksheet mWSheet1;
            Excel.Application oXL;


            oXL = new Microsoft.Office.Interop.Excel.Application();
            oXL.Visible = false;
            oXL.DisplayAlerts = false;
            string path = @"E:\\Gireses_Forms_Templates\Girese.xlsx";

            //IsOpened(path);

            //Validar el nombre de la Hoja de Excel 
            mWorkBook = oXL.Workbooks.Open(path, 0, false, 5, "", "", false, Microsoft.Office.Interop.Excel.XlPlatform.xlWindows, "", true, false, 0, true, false, false);
            mWorkSheets = mWorkBook.Worksheets;
            mWSheet1 = (Excel.Worksheet)mWorkSheets.get_Item("Hoja1");
            Microsoft.Office.Interop.Excel.Range range = mWSheet1.UsedRange;
                       
            //"Datos de la lista"
            int colCount = range.Columns.Count;
            int rowCount = range.Rows.Count;

            for (int index = 1; index < 2; index++)
            {
                SPListItem currentItem = properties.ListItem;
                mWSheet1.Cells[rowCount + index, 1] = currentItem["Title"];
                mWSheet1.Cells[rowCount + index, 2] = currentItem["Title"]; 
            }

            //Guardar y Cerrar
            mWorkBook.Save();
            mWorkBook.Close(Microsoft.Office.Interop.Excel.XlSaveAction.xlSaveChanges, Type.Missing, Type.Missing);
            mWSheet1 = null;
            mWorkBook = null;
            oXL.Quit();
            GC.WaitForPendingFinalizers();
            GC.Collect();

        }
    }
}

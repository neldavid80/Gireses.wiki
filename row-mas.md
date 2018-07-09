using System;
using System.Collections;
using System.Configuration;
using System.Data;
using System.Linq;
using System.Web;
using System.Web.Security;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;

namespace OpenAndReadExcel
{
    public partial class _Default : System.Web.UI.Page
    {
        protected void Page_Load(object sender, EventArgs e)
        {
            if (!Page.IsPostBack)
            {
                Excel.Application appExl;
                Excel.Workbook workbook;
                Excel.Worksheet NwSheet;
                Excel.Range ShtRange1;
                appExl = new Excel.ApplicationClass();
                workbook = appExl.Workbooks.Open(Server.MapPath("myData.xlsx"), Missing.Value, Missing.Value,
                    Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                    Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
                NwSheet = (Excel.Worksheet)workbook.Sheets.get_Item(1);

                ShtRange1 = NwSheet.Range["A:A"];

                double result = appExl.WorksheetFunction.Max(ShtRange1);

                Excel.Range last = NwSheet.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);

                Microsoft.Office.Interop.Excel.Range range = NwSheet.get_Range("A1", last);

                int colCount = range.Columns.Count;
                int rowCount = range.Rows.Count;

                for (int index = 1; index < 2; index++)
                {
                    NwSheet.Cells[rowCount + index, 1] = "1";
                    NwSheet.Cells[rowCount + index, 2] = "1";
                    NwSheet.Cells[rowCount + 1 + index, 1] = result + 1;
                }
                workbook.Close(true, Missing.Value, Missing.Value);
                appExl.Quit();
            }
        }
    }
}

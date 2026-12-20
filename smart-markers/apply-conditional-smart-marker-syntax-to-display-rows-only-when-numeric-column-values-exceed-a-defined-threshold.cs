// Title: C# Aspose.Cells conditional smart marker to hide Excel rows when Amount is below a threshold
// Common Searches: how to use Aspose.Cells smart marker IF expression to hide rows with values below a threshold in C# | Aspose.Cells conditional smart marker example for filtering rows by numeric column in .NET | binding a variable to a smart marker condition in Aspose.Cells workbook designer | C# generate Excel report with Aspose.Cells and omit rows where amount <= 50 | Aspose.Cells smart marker syntax &IF to conditionally repeat rows based on DataTable values
// Tags: conditional smart marker row filtering | Aspose.Cells IF expression with variable | Excel row omission using smart markers | WorkbookDesigner bind threshold variable | C# smart marker conditional row generation

using System;
using System.Data;
using Aspose.Cells;

namespace ConditionalSmartMarkerDemo
{
    // The example builds a DataTable of sales items, defines a numeric threshold, creates an Excel template with a conditional smart marker using the &IF syntax, binds both the DataTable and the threshold variable to a WorkbookDesigner, processes the markers to generate rows only for records where Amount exceeds the threshold, and saves the filtered report as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -------------------- 1. Prepare the data source --------------------
                DataTable salesTable = new DataTable("Sales");
                salesTable.Columns.Add("Item", typeof(string));
                salesTable.Columns.Add("Amount", typeof(double));

                salesTable.Rows.Add("Apple", 30.0);
                salesTable.Rows.Add("Banana", 75.0);
                salesTable.Rows.Add("Cherry", 55.0);
                salesTable.Rows.Add("Date", 20.0);
                salesTable.Rows.Add("Elderberry", 120.0);

                // Define the threshold value that will be used in the conditional smart marker
                double amountThreshold = 50.0;

                // -------------------- 2. Build the template workbook --------------------
                // The template contains a header row and a single data row that will be
                // repeated for each record in the data source. The first cell of the data
                // row contains a conditional smart marker that hides the whole row when
                // the Amount does NOT exceed the threshold.
                Workbook templateWb = new Workbook();
                Worksheet sheet = templateWb.Worksheets[0];
                sheet.Name = "Report";

                // Header row
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Amount");

                // Data row (row 2) – this row will be repeated for each record.
                // Conditional smart marker syntax:
                //   &IF(Amount>$Threshold, "??", "") – if the condition is true the marker "??"
                //   is inserted which tells Aspose.Cells to keep the row; otherwise the row is
                //   omitted.
                //   The actual data markers follow the condition.
                //   $Threshold is a variable that we will bind later.
                sheet.Cells["A2"].PutValue("&=IF(Amount>$Threshold,\"??\",\"\")&=Item");
                sheet.Cells["B2"].PutValue("&=Amount");

                // -------------------- 3. Process the smart markers --------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWb);

                // Bind the data table. The name of the data source (\"Sales\") is optional
                // because we are using simple field names (Item, Amount) directly.
                designer.SetDataSource(salesTable);

                // Bind the threshold variable so it can be used inside the smart marker expression.
                designer.SetDataSource("Threshold", amountThreshold);

                // Process the smart markers – this expands the conditional row and fills data.
                designer.Process();

                // -------------------- 4. Save the result --------------------
                string outputPath = "ConditionalSmartMarkerResult.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook generated successfully: {outputPath}");
                Console.WriteLine("Rows with Amount <= {0} have been omitted.", amountThreshold);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}

// Title: How to protect an Excel worksheet after processing smart markers while keeping only unlocked cells editable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells protect worksheet after WorkbookDesigner.Process while keeping B2:B5 editable | C# unlock specific cell range before sheet protection using Aspose.Cells | How to set IsLocked false for cells then protect Excel sheet with password in Aspose.Cells .NET | Keep smart marker generated cells locked except user-editable range in Aspose.Cells | Protect Excel workbook with password after smart markers and allow only unlocked cells to be edited in C#
// Tags: WorkbookDesigner smart markers processing | worksheet protection password Aspose.Cells | unlock cell range IsLocked Aspose.Cells | protect sheet after smart markers C# | Excel Xlsx protection unlocked cells Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerProtectionDemo
{
    // The example loads or creates an Excel template containing smart markers, fills them using WorkbookDesigner, unlocks a defined cell range by setting IsLocked = false, then protects the worksheet with a password (ProtectionType.All) so only the unlocked cells remain editable, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the template and the output workbook
            string templatePath = "SmartMarkersTemplate.xlsx";
            string outputPath = "SmartMarkersProtected.xlsx";

            try
            {
                // Ensure the template exists; if not, create a minimal one with smart markers
                if (!File.Exists(templatePath))
                {
                    CreateSampleTemplate(templatePath);
                    Console.WriteLine($"Sample template created at '{templatePath}'.");
                }

                // Load the workbook containing smart markers
                Workbook workbook;
                try
                {
                    workbook = new Workbook(templatePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }

                Worksheet sheet = workbook.Worksheets[0];

                // Prepare a data source for smart markers
                DataTable data = GetSampleData();

                // Process smart markers using WorkbookDesigner
                try
                {
                    WorkbookDesigner designer = new WorkbookDesigner(workbook);
                    designer.SetDataSource(data);
                    designer.Process();
                    Console.WriteLine("Smart markers processed successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing smart markers: {ex.Message}");
                }

                // ------------------------------------------------------------
                // Unlock specific cells that should remain editable by end users
                // Example: unlock the range B2:B5 (you can adjust as needed)
                // ------------------------------------------------------------
                string unlockRange = "B2:B5";
                try
                {
                    // Fully qualify Aspose.Cells.Range to avoid ambiguity with System.Range
                    Aspose.Cells.Range range = sheet.Cells.CreateRange(unlockRange);
                    foreach (Cell cell in range)
                    {
                        Style style = cell.GetStyle();
                        style.IsLocked = false; // Unlocked cells can be edited even when sheet is protected
                        cell.SetStyle(style);
                    }
                    Console.WriteLine($"Cells in range '{unlockRange}' have been unlocked.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error unlocking range '{unlockRange}': {ex.Message}");
                }

                // ------------------------------------------------------------
                // Protect the worksheet, allowing only unlocked cells to be edited
                // ------------------------------------------------------------
                string password = "SecurePass123";
                try
                {
                    // Provide an empty old password as required by the overload
                    sheet.Protect(ProtectionType.All, password, string.Empty);
                    Console.WriteLine("Worksheet protected with password.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error protecting worksheet: {ex.Message}");
                }

                // Save the resulting workbook
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Protected workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void CreateSampleTemplate(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            // Smart marker row (will be repeated for each DataRow)
            ws.Cells["A2"].PutValue("&=Products.ProductName");
            ws.Cells["B2"].PutValue("&=Products.Quantity");
            ws.Cells["C2"].PutValue("&=Products.Price");

            // Add a total row that should stay locked (default)
            ws.Cells["A5"].PutValue("Total:");
            ws.Cells["C5"].Formula = "=SUM(C2:C4)";

            // Save the template
            wb.Save(path, SaveFormat.Xlsx);
        }

        private static DataTable GetSampleData()
        {
            DataTable dt = new DataTable("Products");
            dt.Columns.Add("ProductName", typeof(string));
            dt.Columns.Add("Quantity", typeof(int));
            dt.Columns.Add("Price", typeof(double));

            dt.Rows.Add("Apple", 10, 0.5);
            dt.Rows.Add("Banana", 20, 0.3);
            dt.Rows.Add("Cherry", 15, 0.8);

            return dt;
        }
    }
}

// Title: Generate an Excel age column with Aspose.Cells smart markers using DATEDIF in C#
// Common Searches: C# Aspose.Cells smart marker formula to calculate age from birthdate | How to use DATEDIF in Aspose.Cells smart markers for age calculation | Create Excel report with age column using Aspose.Cells WorkbookDesigner | Binding DataTable to smart markers for dynamic age calculation in C# | Aspose.Cells smart marker example for computing years between dates
// Tags: Aspose.Cells DATEDIF age formula | WorkbookDesigner smart marker binding | C# generate Excel age column | smart markers with date functions | Excel template age calculation Aspose

using System;
using System.Data;
using Aspose.Cells;

// The example creates a DataTable with Name and BirthDate fields, builds an Excel template, inserts smart markers for name, birthdate, and an age column that uses the DATEDIF function, binds the table to a WorkbookDesigner, processes the smart markers to populate data and formulas, and saves the resulting workbook.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Prepare sample data (Name and BirthDate)
            // ------------------------------------------------------------
            DataTable dt = new DataTable("People");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("BirthDate", typeof(DateTime));

            dt.Rows.Add("John Doe", new DateTime(1990, 5, 23));
            dt.Rows.Add("Jane Smith", new DateTime(1985, 12, 4));
            dt.Rows.Add("Bob Johnson", new DateTime(2000, 3, 15));

            // ------------------------------------------------------------
            // 2. Create a workbook template with smart markers
            // ------------------------------------------------------------
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Report";

            // Header row
            ws.Cells["A1"].PutValue("Name");
            ws.Cells["B1"].PutValue("BirthDate");
            ws.Cells["C1"].PutValue("Age");

            // Smart marker rows (repeated for each data record)
            ws.Cells["A2"].PutValue("&=Name");
            ws.Cells["B2"].PutValue("&=BirthDate");
            // Calculate age in years using Excel's DATEDIF function
            ws.Cells["C2"].PutValue("&=DATEDIF(&=BirthDate, TODAY(), \"Y\")");

            // ------------------------------------------------------------
            // 3. Bind the data source to the workbook designer and process
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(wb);
            designer.SetDataSource(dt);
            designer.Process(); // Smart markers are replaced with data and formulas

            // ------------------------------------------------------------
            // 4. Save the result
            // ------------------------------------------------------------
            string outputPath = "SmartMarker_Age.xlsx";

            // Ensure the directory exists
            string directory = System.IO.Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !System.IO.Directory.Exists(directory))
            {
                System.IO.Directory.CreateDirectory(directory);
            }

            wb.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}

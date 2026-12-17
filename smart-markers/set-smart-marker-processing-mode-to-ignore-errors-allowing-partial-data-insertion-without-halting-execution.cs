// Title: How to configure Aspose.Cells WorkbookDesigner to ignore missing smart‑marker fields and continue processing in C#
// Common Searches: Aspose.Cells WorkbookDesigner ignore missing smart marker fields during Process in C# | process smart markers without throwing errors when data source column is absent Aspose.Cells | partial data insertion with smart markers using WorkbookDesigner in .NET | continue Excel smart marker processing after missing field exception in C# | set smart marker processing mode to ignore errors in Aspose.Cells .NET
// Tags: WorkbookDesigner ignore missing smart markers | smart marker processing mode ignore errors | Aspose.Cells partial data insertion | C# handling smart marker data source mismatch | Excel smart markers error tolerance

using System;
using System.Data;
using Aspose.Cells;

// The example creates a template workbook containing smart markers, binds a DataTable that lacks the 'MissingField' column, and invokes WorkbookDesigner.Process(true) to preserve unrecognized markers, allowing processing to continue without exceptions before saving the resulting Excel file.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a template workbook containing smart markers.
            // ------------------------------------------------------------
            Workbook templateWorkbook = new Workbook();
            Worksheet templateSheet = templateWorkbook.Worksheets[0];
            templateSheet.Name = "Template";

            // Add some labels and smart markers.
            templateSheet.Cells["A1"].PutValue("Name:");
            templateSheet.Cells["B1"].PutValue("&=Name");               // valid marker
            templateSheet.Cells["A2"].PutValue("Age:");
            templateSheet.Cells["B2"].PutValue("&=Age");                // valid marker
            templateSheet.Cells["A3"].PutValue("Missing:");
            templateSheet.Cells["B3"].PutValue("&=MissingField");       // marker with no matching data

            // Save the template (optional, just for inspection).
            const string templatePath = "Template.xlsx";
            templateWorkbook.Save(templatePath, SaveFormat.Xlsx);
            Console.WriteLine($"Template workbook saved to {templatePath}");

            // ------------------------------------------------------------
            // 2. Prepare a data source (DataTable) that intentionally lacks
            //    the "MissingField" column to trigger an error.
            // ------------------------------------------------------------
            DataTable data = new DataTable("Employees");
            data.Columns.Add("Name", typeof(string));
            data.Columns.Add("Age", typeof(int));

            data.Rows.Add("John Doe", 30);
            data.Rows.Add("Jane Smith", 28);

            // ------------------------------------------------------------
            // 3. Configure WorkbookDesigner to ignore missing smart‑marker fields.
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);

            // Bind the data source.
            designer.SetDataSource(data);

            // Process the smart markers, preserving unrecognized markers (i.e., ignore errors).
            designer.Process(true);

            // ------------------------------------------------------------
            // 4. Save the resulting workbook.
            // ------------------------------------------------------------
            const string resultPath = "Result.xlsx";
            designer.Workbook.Save(resultPath, SaveFormat.Xlsx);
            Console.WriteLine($"Processing completed. Result saved to {resultPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
